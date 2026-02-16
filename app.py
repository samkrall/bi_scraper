import io
import os
import re
import tempfile

import streamlit as st
import streamlit.components.v1 as components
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
    parse_visual_filters,
    parse_page_filters,
    parse_conditional_formatting,
    parse_rls_roles,
    describe_m_query,
    _parse_dax_refs_standalone,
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
    return {
        "Sources": sources,
        "Relationships": parse_relationships(dms),
        "Columns": parse_columns(dms),
        "Measures": parse_measures(dms),
        "Visuals": parse_visuals(layout),
        "Pages": parse_pages(layout),
        "Expressions": parse_expressions(dms),
        "Visual Filters": parse_visual_filters(layout),
        "Page Filters": parse_page_filters(layout),
        "Conditional Formatting": parse_conditional_formatting(layout),
        "RLS Roles": parse_rls_roles(dms),
    }


data = load_pbit(uploaded.getvalue())

# --- Sidebar navigation ---
view = st.sidebar.radio(
    "View",
    ["Overview", "Page Dependencies", "Column/Measure Dependencies"],
)

# --- Excel download ---
def to_excel_bytes(frames: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, df in frames.items():
            if not df.empty:
                sheet = name[:31]  # Excel sheet name limit
                df.to_excel(writer, sheet_name=sheet, index=False)
    return buf.getvalue()


st.sidebar.download_button(
    "Download Excel",
    data=to_excel_bytes({k: v for k, v in data.items() if k not in {"Visual Filters", "Page Filters", "Conditional Formatting"}}),
    file_name="bi_scraper_output.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

# ======== Shared helpers (used by Page Dependencies & Bottom-Up Explorer) ========
visuals_df = data["Visuals"]
columns_df = data["Columns"]
measures_df = data["Measures"]
sources_df = data["Sources"]
pages_df = data["Pages"]
relationships_df = data["Relationships"]
visual_filters_df = data["Visual Filters"]
page_filters_df = data["Page Filters"]
cond_fmt_df = data["Conditional Formatting"]
rls_df = data["RLS Roles"]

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
    """Extract Table[Field] references from a DAX expression."""
    refs = []
    for m in re.finditer(r"(?:'([^']+)'|(\b\w+))\[([^\]]+)\]", expression):
        tbl = m.group(1) or m.group(2)
        field = m.group(3)
        refs.append(f"{tbl}.{field}")
    for m in re.finditer(r"(?<!\w)\[([^\]]+)\]", expression):
        field = m.group(1)
        full = expression[max(0, m.start() - 1):m.start()]
        if full and (full[-1].isalnum() or full[-1] == "'"):
            continue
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
    return list(dict.fromkeys(refs))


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


colors = {
    "table": "#4e79a7",
    "column": "#59a14f",
    "measure": "#e15759",
    "visual": "#f28e2b",
    "page": "#b07aa1",
}

# ======== Data Tables view ========
if view == "Overview":
    overview_hidden = {"Visual Filters", "Page Filters", "Conditional Formatting"}
    overview_data = {k: v for k, v in data.items() if k not in overview_hidden}
    tabs = st.tabs(list(overview_data.keys()))
    for tab, (name, df) in zip(tabs, overview_data.items()):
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
            st.subheader(f"Dependency chain for: {selected_field}")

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
                if level_num > 20:
                    break

            tables_hit = set()
            for ref in all_refs_found | set(vis_refs):
                parts = ref.split(".", 1)
                if len(parts) == 2 and parts[0] in all_table_names:
                    tables_hit.add(parts[0])

            if tables_hit:
                st.subheader("Base tables")
                table_info = sources_df[sources_df["Table"].isin(tables_hit)]
                st.dataframe(table_info, use_container_width=True)

            # Dependency graph at the bottom
            st.subheader("Dependency graph")
            net = Network(height="500px", width="100%", directed=True, bgcolor="#ffffff")
            net.barnes_hut(gravity=-2000, spring_length=120)

            added = set()

            def add(nid, label, kind):
                if nid not in added:
                    net.add_node(nid, label=label, color=colors[kind], title=f"{kind}: {label}")
                    added.add(nid)

            root_kind = classify_ref(selected_field)
            root_label = selected_field.split(".", 1)[-1]
            add(selected_field, root_label, root_kind)

            for parent, child in all_edges:
                p_kind = classify_ref(parent)
                c_kind = classify_ref(child)
                add(parent, parent.split(".", 1)[-1], p_kind)
                add(child, child.split(".", 1)[-1], c_kind)
                net.add_edge(parent, child)

            for ref in all_refs_found | {selected_field}:
                parts = ref.split(".", 1)
                if len(parts) == 2 and parts[0] in all_table_names:
                    tbl = parts[0]
                    tid = f"table:{tbl}"
                    add(tid, tbl, "table")
                    if not get_dependencies(ref):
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

# ======== Column/Measure Dependencies view ========
elif view == "Column/Measure Dependencies":
    st.subheader("Column/Measure Dependencies")
    st.caption("Select a column or measure to see everything that depends on it.")

    # --- Build a list of all selectable items ---
    items = []  # (table, name, type, ref_key)
    if not columns_df.empty:
        for _, r in columns_df.iterrows():
            ref = f"{r['Table']}.{r['Column']}"
            items.append((r["Table"], r["Column"], r["Type"], ref))
    if not measures_df.empty:
        for _, r in measures_df.iterrows():
            ref = f"{r['Table']}.{r['MeasureName']}"
            items.append((r["Table"], r["MeasureName"], "measure", ref))

    if not items:
        st.info("No columns or measures found.")
        st.stop()

    all_item_tables = sorted(set(t for t, _, _, _ in items))
    all_item_types = sorted(set(tp for _, _, tp, _ in items))

    col1, col2 = st.columns(2)
    with col1:
        filter_table = st.selectbox("Table", ["All"] + all_item_tables, key="bu_table")
    with col2:
        filter_type = st.selectbox("Type", ["All"] + all_item_types, key="bu_type")

    filtered_items = items
    if filter_table != "All":
        filtered_items = [i for i in filtered_items if i[0] == filter_table]
    if filter_type != "All":
        filtered_items = [i for i in filtered_items if i[2] == filter_type]

    item_labels = [f"{ref} ({tp})" for _, _, tp, ref in filtered_items]
    if not item_labels:
        st.info("No items match the filters.")
        st.stop()

    selected_idx = st.selectbox("Select column/measure", range(len(item_labels)),
                                format_func=lambda i: item_labels[i], key="bu_item")
    selected_table, selected_name, selected_type, selected_ref = filtered_items[selected_idx]

    st.markdown(f"**Selected:** `{selected_ref}` (type: {selected_type})")

    # --- Build reverse DAX index ---
    # For every measure/calc column, find what it references, and build child->parent mapping
    reverse_dax: dict[str, set[str]] = {}  # ref -> set of items that reference it
    all_dax_items = {}  # ref -> (type, expression)
    for ref, expr in measure_exprs.items():
        deps = parse_dax_refs(expr, ref.split(".", 1)[0])
        all_dax_items[ref] = ("measure", expr)
        for dep in deps:
            reverse_dax.setdefault(dep, set()).add(ref)
    for ref, expr in column_exprs.items():
        deps = parse_dax_refs(expr, ref.split(".", 1)[0])
        all_dax_items[ref] = ("calculated column", expr)
        for dep in deps:
            reverse_dax.setdefault(dep, set()).add(ref)

    def get_reverse_dependents(ref: str, visited: set[str] | None = None) -> set[str]:
        """Recursively find all items that depend on ref (upstream)."""
        if visited is None:
            visited = set()
        if ref in visited:
            return set()
        visited.add(ref)
        direct = reverse_dax.get(ref, set())
        all_deps = set(direct)
        for d in direct:
            all_deps |= get_reverse_dependents(d, visited)
        return all_deps

    all_reverse_deps = get_reverse_dependents(selected_ref)

    # --- Compute vis_rows early (needed for graph and expanders) ---
    check_refs = {selected_ref} | all_reverse_deps
    vis_rows = []
    if not visuals_df.empty:
        for _, r in visuals_df.iterrows():
            if r["Table.Column"] in check_refs:
                vis_rows.append({
                    "Page": r["Page"],
                    "Visual": r["Visual"],
                    "Reference": r["Table.Column"],
                    "Usage": "field",
                })
    if not visual_filters_df.empty:
        for _, r in visual_filters_df.iterrows():
            if r["Table.Column"] in check_refs:
                vis_rows.append({
                    "Page": r["Page"],
                    "Visual": r["Visual"],
                    "Reference": r["Table.Column"],
                    "Usage": "filter",
                })
    if not cond_fmt_df.empty:
        for _, r in cond_fmt_df.iterrows():
            if r["Table.Column"] in check_refs:
                vis_rows.append({
                    "Page": r["Page"],
                    "Visual": r["Visual"],
                    "Reference": r["Table.Column"],
                    "Usage": "conditional formatting",
                })

    # --- 1. DAX Dependencies ---
    with st.expander("DAX Dependencies", expanded=True):
        if not reverse_dax.get(selected_ref):
            st.info("No DAX expressions reference this item.")
        else:
            # Show level by level (BFS upward)
            current = {selected_ref}
            visited_rev: set[str] = set()
            level = 0
            while current:
                level += 1
                next_level_set: set[str] = set()
                level_rows = []
                for ref in current:
                    if ref in visited_rev:
                        continue
                    visited_rev.add(ref)
                    parents = reverse_dax.get(ref, set())
                    for p in parents:
                        if p not in visited_rev:
                            ptype, pexpr = all_dax_items.get(p, ("unknown", ""))
                            snippet = pexpr[:120] + "..." if len(pexpr) > 120 else pexpr
                            level_rows.append({
                                "Dependent": p,
                                "Type": ptype,
                                "Expression": snippet,
                            })
                            next_level_set.add(p)
                if level_rows:
                    st.markdown(f"**Level {level}** — items referencing `{', '.join(sorted(current))}`")
                    st.dataframe(pd.DataFrame(level_rows), use_container_width=True)
                current = next_level_set - visited_rev
                if level > 20:
                    break

    # --- 2. Visual Dependencies ---
    with st.expander("Visual Dependencies", expanded=True):
        if vis_rows:
            st.dataframe(pd.DataFrame(vis_rows).drop_duplicates(), use_container_width=True)
        else:
            st.info("No visuals reference this item or its dependents.")

    # --- 3. Page Dependencies ---
    with st.expander("Page Dependencies", expanded=True):
        page_set = set()
        # Pages from visual dependencies
        for row in vis_rows:
            page_set.add(row["Page"])
        # Pages from page-level filters
        if not page_filters_df.empty:
            for _, r in page_filters_df.iterrows():
                if r["Table.Column"] in check_refs:
                    page_set.add(r["Page"])
        if page_set:
            page_rows = [{"Page": p} for p in sorted(page_set)]
            st.dataframe(pd.DataFrame(page_rows), use_container_width=True)
        else:
            st.info("No pages reference this item or its dependents.")

    # --- 4. Relationship Dependencies ---
    with st.expander("Relationship Dependencies", expanded=True):
        rel_rows = []
        if not relationships_df.empty:
            for _, r in relationships_df.iterrows():
                if r["From"] == selected_ref or r["To"] == selected_ref:
                    rel_rows.append({
                        "From": r["From"],
                        "To": r["To"],
                        "Cardinality": r["Cardinality"],
                        "CrossFiltering": r["CrossFiltering"],
                    })
        if rel_rows:
            st.dataframe(pd.DataFrame(rel_rows), use_container_width=True)
        else:
            st.info("No relationships reference this item.")

    # --- 5. RLS Dependencies ---
    with st.expander("RLS Dependencies", expanded=True):
        rls_rows = []
        if not rls_df.empty:
            for _, r in rls_df.iterrows():
                expr = r.get("FilterExpression", "")
                # Check if filter expression references the selected item
                refs_in_expr = _parse_dax_refs_standalone(expr)
                if selected_ref in refs_in_expr or r["Table"] == selected_table:
                    rls_rows.append({
                        "Role": r["Role"],
                        "Table": r["Table"],
                        "FilterExpression": expr,
                    })
        if rls_rows:
            st.dataframe(pd.DataFrame(rls_rows), use_container_width=True)
        else:
            st.info("No RLS roles reference this item.")

    # --- Reverse dependency graph at the bottom ---
    st.subheader("Reverse Dependency Graph")
    net = Network(height="500px", width="100%", directed=True, bgcolor="#ffffff")
    net.barnes_hut(gravity=-2000, spring_length=120)

    added = set()

    def add_node(nid, label, kind):
        if nid not in added:
            net.add_node(nid, label=label, color=colors.get(kind, "#999"),
                         title=f"{kind}: {label}")
            added.add(nid)

    root_kind = classify_ref(selected_ref)
    add_node(selected_ref, selected_name, root_kind)

    if selected_table in all_table_names:
        tid = f"table:{selected_table}"
        add_node(tid, selected_table, "table")
        net.add_edge(tid, selected_ref)

    for dep in all_reverse_deps:
        dep_kind = classify_ref(dep)
        dep_label = dep.split(".", 1)[-1]
        add_node(dep, dep_label, dep_kind)
        deps_of_dep = parse_dax_refs(
            all_dax_items[dep][1] if dep in all_dax_items else "",
            dep.split(".", 1)[0],
        )
        for d in deps_of_dep:
            if d in ({selected_ref} | all_reverse_deps):
                if d in added:
                    net.add_edge(d, dep)

    pages_added = set()
    for row in vis_rows:
        page_id = f"page:{row['Page']}"
        vis_id = f"visual:{row['Page']}:{row['Visual']}"
        if row["Page"] not in pages_added:
            add_node(page_id, row["Page"], "page")
            pages_added.add(row["Page"])
        add_node(vis_id, row["Visual"], "visual")
        net.add_edge(vis_id, page_id)
        ref = row["Reference"]
        if ref in added:
            net.add_edge(ref, vis_id)

    html = net.generate_html()
    components.html(html, height=520, scrolling=True)

    legend_md = " | ".join(
        f'<span style="color:{c}">&#9679;</span> {k.title()}' for k, c in colors.items()
    )
    st.markdown(legend_md, unsafe_allow_html=True)

