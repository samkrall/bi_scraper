import io
import os
import tempfile

import streamlit as st
import pandas as pd
from pyvis.network import Network

from bi_scraper import (
    extract_pbit,
    parse_sources,
    parse_relationships,
    parse_columns,
    parse_measures,
    parse_visuals,
    parse_pages,
    parse_expressions,
    describe_m_query,
)

st.set_page_config(page_title="BI Scraper", layout="wide")
st.title("BI Scraper")

uploaded = st.file_uploader("Upload a .pbit file", type=["pbit"])

if not uploaded:
    st.info("Upload a .pbit file to get started.")
    st.stop()


@st.cache_data
def load_pbit(file_bytes: bytes):
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pbit")
    try:
        tmp.write(file_bytes)
        tmp.close()
        dms, layout = extract_pbit(tmp.name)
    finally:
        os.unlink(tmp.name)

    sources = parse_sources(dms)
    sources["Description"] = sources["Query"].apply(describe_m_query)

    return {
        "Sources": sources,
        "Relationships": parse_relationships(dms),
        "Columns": parse_columns(dms),
        "Measures": parse_measures(dms),
        "Visuals": parse_visuals(layout),
        "Pages": parse_pages(layout),
        "Expressions": parse_expressions(dms),
    }


data = load_pbit(uploaded.getvalue())

# --- Sidebar navigation ---
view = st.sidebar.radio("View", ["Data Tables", "Page Dependencies", "Lineage Graph"])

# --- Excel download ---
def to_excel_bytes(frames: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, df in frames.items():
            if not df.empty:
                df.to_excel(writer, sheet_name=name, index=False)
    return buf.getvalue()


st.sidebar.download_button(
    "Download Excel",
    data=to_excel_bytes(data),
    file_name="bi_scraper_output.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

# ======== Data Tables view ========
if view == "Data Tables":
    tabs = st.tabs(list(data.keys()))
    for tab, (name, df) in zip(tabs, data.items()):
        with tab:
            search = st.text_input(f"Search {name}", key=f"search_{name}")
            display_df = df
            if search:
                mask = df.apply(
                    lambda col: col.astype(str).str.contains(search, case=False, na=False)
                ).any(axis=1)
                display_df = df[mask]
            st.dataframe(display_df, use_container_width=True)

# ======== Page Dependencies view ========
elif view == "Page Dependencies":
    import re
    import streamlit.components.v1 as components

    visuals_df = data["Visuals"]
    columns_df = data["Columns"]
    measures_df = data["Measures"]
    sources_df = data["Sources"]
    pages_df = data["Pages"]

    # --- Build lookup dicts ---
    # measure key "Table.MeasureName" -> expression
    measure_exprs: dict[str, str] = {}
    measure_set: set[str] = set()
    if not measures_df.empty:
        for _, r in measures_df.iterrows():
            key = f"{r['Table']}.{r['MeasureName']}"
            measure_exprs[key] = r["Expression"]
            measure_set.add(key)

    # column key "Table.Column" -> expression (only calculated)
    column_exprs: dict[str, str] = {}
    column_set: set[str] = set()
    if not columns_df.empty:
        for _, r in columns_df.iterrows():
            key = f"{r['Table']}.{r['Column']}"
            column_set.add(key)
            if r["Type"] == "calculated" and r["Expression"]:
                column_exprs[key] = r["Expression"]

    # all table names
    all_table_names = set(sources_df["Table"].unique()) if not sources_df.empty else set()

    def classify_ref(ref: str) -> str:
        """Return 'measure', 'column', or 'table'."""
        if ref in measure_set:
            return "measure"
        if ref in column_set:
            return "column"
        if ref in all_table_names:
            return "table"
        return "column"

    def parse_dax_refs(expression: str, context_table: str = "") -> list[str]:
        """Extract Table[Field] references from a DAX expression.
        Returns list of 'Table.Field' strings."""
        refs = []
        # Match Table[Field]
        for m in re.finditer(r"(?:'([^']+)'|(\b\w+))\[([^\]]+)\]", expression):
            tbl = m.group(1) or m.group(2)
            field = m.group(3)
            refs.append(f"{tbl}.{field}")
        # Match bare [Field] — resolve against known measures first, then context table
        for m in re.finditer(r"(?<!\w)\[([^\]]+)\]", expression):
            field = m.group(1)
            full = expression[max(0, m.start() - 1):m.start()]
            # Skip if preceded by a table name (already matched above)
            if full and (full[-1].isalnum() or full[-1] == "'"):
                continue
            # Try to resolve: check all measures, then context_table columns
            resolved = None
            for key in measure_set:
                if key.endswith(f".{field}"):
                    resolved = key
                    break
            if not resolved and context_table:
                candidate = f"{context_table}.{field}"
                if candidate in column_set:
                    resolved = candidate
            if resolved:
                refs.append(resolved)
        return list(dict.fromkeys(refs))  # dedupe preserving order

    def get_dependencies(ref: str) -> list[str]:
        """Get direct dependencies of a measure or calculated column."""
        tbl = ref.split(".", 1)[0] if "." in ref else ""
        if ref in measure_exprs:
            return parse_dax_refs(measure_exprs[ref], tbl)
        if ref in column_exprs:
            return parse_dax_refs(column_exprs[ref], tbl)
        return []

    def get_all_dependencies(ref: str, visited: set[str] | None = None) -> list[tuple[str, str]]:
        """Recursively get all (parent, child) dependency edges."""
        if visited is None:
            visited = set()
        if ref in visited:
            return []
        visited.add(ref)
        edges = []
        for dep in get_dependencies(ref):
            edges.append((ref, dep))
            edges.extend(get_all_dependencies(dep, visited))
        return edges

    # --- UI ---
    all_pages = sorted(pages_df["DisplayName"].unique()) if not pages_df.empty else []
    selected_page = st.selectbox("Select a page", all_pages)

    if not selected_page or visuals_df.empty:
        st.info("No visuals found for this page.")
        st.stop()

    page_visuals = visuals_df[visuals_df["Page"] == selected_page]
    unique_visuals = sorted(page_visuals["Visual"].unique())

    if not unique_visuals:
        st.info("This page has no visuals.")
        st.stop()

    # Level 1: Visuals
    st.subheader("Visuals on this page")
    selected_visual = st.selectbox("Select a visual", unique_visuals)

    if not selected_visual:
        st.stop()

    # Level 2: Columns/Measures used by this visual
    vis_refs = (
        page_visuals[page_visuals["Visual"] == selected_visual]["Table.Column"]
        .dropna()
        .unique()
        .tolist()
    )

    if not vis_refs:
        st.info("This visual has no field references.")
        st.stop()

    st.subheader(f"Fields used by: {selected_visual}")
    fields_list = []
    for ref in sorted(vis_refs):
        kind = classify_ref(ref)
        parts = ref.split(".", 1)
        tbl = parts[0] if len(parts) == 2 else ""
        field = parts[1] if len(parts) == 2 else ref
        fields_list.append({"Reference": ref, "Table": tbl, "Field": field, "Type": kind.title()})
    st.dataframe(pd.DataFrame(fields_list), use_container_width=True)

    # Level 3: Select a field to drill into
    drillable = [ref for ref in vis_refs if get_dependencies(ref)]
    base_refs = [ref for ref in vis_refs if not get_dependencies(ref)]

    if drillable:
        selected_field = st.selectbox(
            "Select a measure/calculated column to drill into",
            sorted(drillable),
        )

        if selected_field:
            # Show cascading levels
            st.subheader(f"Dependency chain for: {selected_field}")

            # Walk the chain level by level
            current_level = [selected_field]
            visited: set[str] = set()
            level_num = 0
            all_edges: list[tuple[str, str]] = []
            all_refs_found: set[str] = set()

            while current_level:
                level_num += 1
                next_level = []
                level_data = []
                for ref in current_level:
                    if ref in visited:
                        continue
                    visited.add(ref)
                    deps = get_dependencies(ref)
                    for dep in deps:
                        all_edges.append((ref, dep))
                        all_refs_found.add(dep)
                        kind = classify_ref(dep)
                        parts = dep.split(".", 1)
                        tbl = parts[0] if len(parts) == 2 else ""
                        field = parts[1] if len(parts) == 2 else dep
                        has_deeper = bool(get_dependencies(dep))
                        level_data.append({
                            "Reference": dep,
                            "Table": tbl,
                            "Field": field,
                            "Type": kind.title(),
                            "Has dependencies": "Yes" if has_deeper else "No",
                        })
                        if has_deeper and dep not in visited:
                            next_level.append(dep)
                if level_data:
                    st.markdown(f"**Level {level_num}** — dependencies of `{', '.join(current_level)}`")
                    st.dataframe(pd.DataFrame(level_data), use_container_width=True)
                current_level = next_level
                if level_num > 20:  # safety limit
                    break

            # Show base tables
            tables_hit = set()
            for ref in all_refs_found | set(vis_refs):
                parts = ref.split(".", 1)
                if len(parts) == 2 and parts[0] in all_table_names:
                    tables_hit.add(parts[0])

            if tables_hit:
                st.subheader("Base tables")
                table_info = sources_df[sources_df["Table"].isin(tables_hit)]
                st.dataframe(table_info, use_container_width=True)

            # Dependency graph for selected field
            st.subheader("Dependency graph")
            colors = {
                "table": "#4e79a7",
                "column": "#59a14f",
                "measure": "#e15759",
                "visual": "#f28e2b",
                "page": "#b07aa1",
            }
            net = Network(height="500px", width="100%", directed=True, bgcolor="#ffffff")
            net.barnes_hut(gravity=-2000, spring_length=120)

            added = set()

            def add(nid, label, kind):
                if nid not in added:
                    net.add_node(nid, label=label, color=colors[kind], title=f"{kind}: {label}")
                    added.add(nid)

            # Add the selected field as root
            root_kind = classify_ref(selected_field)
            root_label = selected_field.split(".", 1)[-1]
            add(selected_field, root_label, root_kind)

            for parent, child in all_edges:
                p_kind = classify_ref(parent)
                c_kind = classify_ref(child)
                add(parent, parent.split(".", 1)[-1], p_kind)
                add(child, child.split(".", 1)[-1], c_kind)
                net.add_edge(parent, child)

            # Add table nodes for base columns
            for ref in all_refs_found | {selected_field}:
                parts = ref.split(".", 1)
                if len(parts) == 2 and parts[0] in all_table_names:
                    tbl = parts[0]
                    tid = f"table:{tbl}"
                    add(tid, tbl, "table")
                    if not get_dependencies(ref):  # leaf node → connect to table
                        net.add_edge(ref, tid)

            html = net.generate_html()
            components.html(html, height=520, scrolling=True)

            legend_md = " | ".join(
                f'<span style="color:{c}">&#9679;</span> {k.title()}' for k, c in colors.items()
            )
            st.markdown(legend_md, unsafe_allow_html=True)

    if base_refs:
        st.subheader("Base columns (no further dependencies)")
        base_data = []
        for ref in sorted(base_refs):
            parts = ref.split(".", 1)
            tbl = parts[0] if len(parts) == 2 else ""
            field = parts[1] if len(parts) == 2 else ref
            base_data.append({"Reference": ref, "Table": tbl, "Field": field})
        st.dataframe(pd.DataFrame(base_data), use_container_width=True)

# ======== Lineage Graph view ========
elif view == "Lineage Graph":
    sources_df = data["Sources"]
    columns_df = data["Columns"]
    measures_df = data["Measures"]
    visuals_df = data["Visuals"]
    pages_df = data["Pages"]
    relationships_df = data["Relationships"]

    all_tables = sorted(sources_df["Table"].unique()) if not sources_df.empty else []
    all_pages = sorted(pages_df["DisplayName"].unique()) if not pages_df.empty else []

    col1, col2 = st.columns(2)
    with col1:
        selected_tables = st.multiselect("Filter by tables", all_tables, default=all_tables)
    with col2:
        selected_pages = st.multiselect("Filter by pages", all_pages, default=all_pages)

    net = Network(height="700px", width="100%", directed=True, bgcolor="#ffffff")
    net.barnes_hut(gravity=-3000, spring_length=150)

    colors = {
        "table": "#4e79a7",
        "column": "#59a14f",
        "measure": "#e15759",
        "visual": "#f28e2b",
        "page": "#b07aa1",
    }

    added_nodes: set[str] = set()

    def add_node(node_id: str, label: str, kind: str):
        if node_id not in added_nodes:
            net.add_node(node_id, label=label, color=colors[kind], title=f"{kind}: {label}")
            added_nodes.add(node_id)

    # Tables
    for table in selected_tables:
        add_node(f"table:{table}", table, "table")

    # Columns
    if not columns_df.empty:
        for _, row in columns_df[columns_df["Table"].isin(selected_tables)].iterrows():
            cid = f"col:{row['Table']}.{row['Column']}"
            add_node(cid, row["Column"], "column")
            net.add_edge(f"table:{row['Table']}", cid)

    # Measures
    if not measures_df.empty:
        for _, row in measures_df[measures_df["Table"].isin(selected_tables)].iterrows():
            mid = f"measure:{row['Table']}.{row['MeasureName']}"
            add_node(mid, row["MeasureName"], "measure")
            net.add_edge(f"table:{row['Table']}", mid)

    # Visuals & Pages
    if not visuals_df.empty:
        filtered_visuals = visuals_df[visuals_df["Page"].isin(selected_pages)]
        for _, row in filtered_visuals.iterrows():
            page_id = f"page:{row['Page']}"
            add_node(page_id, row["Page"], "page")

            vis_id = f"visual:{row['Page']}:{row['Visual']}"
            add_node(vis_id, row["Visual"], "visual")
            net.add_edge(page_id, vis_id)

            # Link visual to columns/measures via queryRef
            query_ref = row.get("Table.Column", "")
            if query_ref:
                col_id = f"col:{query_ref}"
                measure_id = f"measure:{query_ref}"
                if col_id in added_nodes:
                    net.add_edge(col_id, vis_id)
                elif measure_id in added_nodes:
                    net.add_edge(measure_id, vis_id)

    # Relationships
    if not relationships_df.empty:
        for _, row in relationships_df.iterrows():
            from_ref = row["From"]
            to_ref = row["To"]
            from_id = f"col:{from_ref}"
            to_id = f"col:{to_ref}"
            if from_id in added_nodes and to_id in added_nodes:
                net.add_edge(from_id, to_id, title=row.get("Cardinality", ""), dashes=True)

    html = net.generate_html()
    # pyvis generates an HTML file that tries to load lib from CDN; inject into component
    import streamlit.components.v1 as components

    components.html(html, height=720, scrolling=True)

    # Legend
    legend_md = " | ".join(
        f'<span style="color:{c}">&#9679;</span> {k.title()}' for k, c in colors.items()
    )
    st.markdown(legend_md, unsafe_allow_html=True)
