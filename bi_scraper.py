import re
import sys
import os
import json
import tempfile
import shutil
from zipfile import ZipFile

import pandas as pd


def _join_expression(value):
    """Join an expression that may be a list of lines or a single string."""
    if isinstance(value, list):
        return '\n'.join(value)
    if isinstance(value, str):
        return value
    return ''


def extract_pbit(pbit_path):
    """Extract a .pbit file and return parsed DataModelSchema and Layout JSON."""
    pbit_path = os.path.abspath(pbit_path)
    if not os.path.isfile(pbit_path):
        print(f"Error: File not found: {pbit_path}")
        sys.exit(1)

    temp_dir = tempfile.mkdtemp()
    try:
        with ZipFile(pbit_path, 'r') as zf:
            zf.extractall(temp_dir)

        dms_file = os.path.join(temp_dir, 'DataModelSchema')
        layout_file = os.path.join(temp_dir, 'Report', 'Layout')

        with open(dms_file, 'r', encoding='utf-16 le') as f:
            dms = json.load(f)

        with open(layout_file, 'r', encoding='utf-16 le') as f:
            layout = json.load(f)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    return dms, layout


def parse_sources(dms):
    """Extract tables and their Power Query (M code) expressions."""
    rows = []
    for table in dms['model']['tables']:
        partitions = table.get('partitions', [])
        if not partitions:
            continue
        name = partitions[0].get('name', table.get('name', ''))
        expression_lines = partitions[0].get('source', {}).get('expression', '')
        query = _join_expression(expression_lines)
        rows.append([name, query])
    return pd.DataFrame(rows, columns=['Table', 'Query'])


def parse_relationships(dms):
    """Extract relationships between tables."""
    rows = []
    for rel in dms['model'].get('relationships', []):
        from_col = f"{rel['fromTable']}.{rel['fromColumn']}"
        to_col = f"{rel['toTable']}.{rel['toColumn']}"
        cardinality = rel.get('fromCardinality', 'Many-to-One')
        if cardinality == 'one':
            cardinality = 'One-to-One'
        cross_filter = rel.get('crossFilteringBehavior', 'Single')
        rows.append([from_col, to_col, cardinality, cross_filter])
    return pd.DataFrame(rows, columns=['From', 'To', 'Cardinality', 'CrossFiltering'])


def parse_columns(dms):
    """Extract columns from all tables, distinguishing calculated columns."""
    rows = []
    for table in dms['model']['tables']:
        for column in table.get('columns', []):
            col_type = column.get('type', 'regular')
            expression_raw = column.get('expression', '')
            expression = _join_expression(expression_raw) if expression_raw else ''
            if col_type == 'calculated' or expression:
                col_type = 'calculated'
            else:
                col_type = 'regular'
            rows.append([table['name'], column['name'], col_type, expression])
    return pd.DataFrame(rows, columns=['Table', 'Column', 'Type', 'Expression'])


def parse_measures(dms):
    """Extract DAX measures from all tables."""
    rows = []
    for table in dms['model']['tables']:
        for measure in table.get('measures', []):
            expression_raw = measure.get('expression', '')
            expression = _join_expression(expression_raw)
            rows.append([table['name'], measure['name'], expression])
    return pd.DataFrame(rows, columns=['Table', 'MeasureName', 'Expression'])


def parse_visuals(layout):
    """Extract visuals and their field references from each page."""
    ignore_list = {'actionButton', 'basicShape', 'image', 'textbox'}
    rows = []
    for page in layout.get('sections', []):
        page_name = page.get('displayName', '')
        for container in page.get('visualContainers', []):
            config = json.loads(container.get('config', '{}'))
            single_visual = config.get('singleVisual', {})
            visual_type = single_visual.get('visualType', '')
            if visual_type in ignore_list:
                continue
            projections = single_visual.get('projections', {})
            for _role, fields in projections.items():
                for field in fields:
                    query_ref = field.get('queryRef', '')
                    rows.append([page_name, visual_type, query_ref])
    return pd.DataFrame(rows, columns=['Page', 'Visual', 'Table.Column'])


def parse_pages(layout):
    """Extract a summary of all pages with ordinal and display name."""
    rows = []
    for page in layout.get('sections', []):
        ordinal = page.get('ordinal', '')
        display_name = page.get('displayName', '')
        rows.append([ordinal, display_name])
    df = pd.DataFrame(rows, columns=['Ordinal', 'DisplayName'])
    return df.sort_values('Ordinal').reset_index(drop=True)


def parse_expressions(dms):
    """Extract model-level expressions (Power Query parameters)."""
    rows = []
    for expr in dms['model'].get('expressions', []):
        name = expr.get('name', '')
        expression_raw = expr.get('expression', '')
        expression = _join_expression(expression_raw)
        rows.append([name, expression])
    return pd.DataFrame(rows, columns=['Name', 'Expression'])


# --- M code step translators ---
# Maps M function names to a callable(step_name, args_text) -> English string.

def _extract_source_description(args: str) -> str:
    """Describe a data source from the first step."""
    if 'Folder.Files' in args:
        m = re.search(r'Folder\.Files\(([^)]*)\)', args)
        path = m.group(1).strip('"\'') if m else '?'
        return f"Load files from folder: {path}"
    if 'Excel.Workbook' in args:
        m = re.search(r'File\.Contents\("([^"]*)"\)', args)
        path = m.group(1) if m else '?'
        return f"Load Excel workbook: {path}"
    if 'Csv.Document' in args:
        m = re.search(r'File\.Contents\("([^"]*)"\)', args)
        path = m.group(1) if m else '?'
        return f"Load CSV file: {path}"
    if 'Sql.Database' in args:
        m = re.search(r'Sql\.Database\("([^"]*)"', args)
        server = m.group(1) if m else '?'
        return f"Connect to SQL Server: {server}"
    if 'Web.Contents' in args:
        m = re.search(r'Web\.Contents\("([^"]*)"', args)
        url = m.group(1) if m else '?'
        return f"Fetch data from web: {url}"
    if 'OData.Feed' in args:
        m = re.search(r'OData\.Feed\("([^"]*)"', args)
        url = m.group(1) if m else '?'
        return f"Connect to OData feed: {url}"
    if 'SharePoint' in args:
        return "Connect to SharePoint"
    if 'Table.FromRows' in args:
        return "Create table from inline data"
    if 'Json.Document' in args:
        return "Parse JSON data"
    return f"Load data source"


def _extract_columns_list(args: str) -> str:
    """Pull column names from braces like {"Col1", "Col2"}."""
    m = re.search(r'\{([^}]+)\}', args)
    if m:
        cols = re.findall(r'"([^"]*)"', m.group(1))
        if cols:
            return ', '.join(cols)
    return '?'


def _describe_step(step_name: str, expression: str) -> str:
    """Translate a single M code step into English."""
    expr = expression.strip()

    # Table.RemoveColumns
    if 'Table.RemoveColumns' in expr:
        cols = _extract_columns_list(expr)
        return f"Remove columns: {cols}"

    # Table.SelectColumns
    if 'Table.SelectColumns' in expr:
        cols = _extract_columns_list(expr)
        return f"Keep only columns: {cols}"

    # Table.SelectRows
    if 'Table.SelectRows' in expr:
        m = re.search(r'each\s+(.+)\)', expr)
        condition = m.group(1).strip().rstrip(')') if m else '?'
        return f"Filter rows where {condition}"

    # Table.AddColumn
    if 'Table.AddColumn' in expr:
        m = re.search(r'Table\.AddColumn\([^,]+,\s*"([^"]*)"', expr)
        col = m.group(1) if m else '?'
        return f'Add calculated column: "{col}"'

    # Table.RenameColumns
    if 'Table.RenameColumns' in expr:
        pairs = re.findall(r'\{"([^"]*)",\s*"([^"]*)"\}', expr)
        if pairs:
            renames = ', '.join(f'{old} -> {new}' for old, new in pairs)
            return f"Rename columns: {renames}"
        return "Rename columns"

    # Table.TransformColumnTypes / Changed Type
    if 'Table.TransformColumnTypes' in expr:
        type_pairs = re.findall(r'\{"([^"]*)",\s*([\w.]+)', expr)
        if type_pairs:
            types = ', '.join(f'{col} ({typ})' for col, typ in type_pairs)
            return f"Set column types: {types}"
        return "Set column data types"

    # Table.TransformColumns (e.g. multiply)
    if 'Table.TransformColumns' in expr:
        # Pattern: Table.TransformColumns(prev, {{"ColName", each expr, type}})
        m = re.search(r'\{\{"([^"]*)".*?each\s+(.+?)(,\s*type|\}\})', expr)
        if m:
            return f'Transform column "{m.group(1)}": {m.group(2).strip()}'
        return "Transform column values"

    # Table.Pivot
    if 'Table.Pivot' in expr:
        # The pivoted column name and value column are the 2nd and 3rd quoted strings
        # Pattern: Table.Pivot(prev, List.Distinct(prev[Col]), "PivotCol", "ValueCol", ...)
        strings = re.findall(r'"([^"]*)"', expr)
        if len(strings) >= 2:
            return f'Pivot column "{strings[-2]}" with values from "{strings[-1]}"'
        return "Pivot table"

    # Table.Unpivot
    if 'Table.Unpivot' in expr or 'Table.UnpivotOtherColumns' in expr:
        return "Unpivot columns into rows"

    # Table.ReplaceValue
    if 'Table.ReplaceValue' in expr:
        cols = re.findall(r'\{"([^"]*)"\}', expr)
        col_str = f' in column "{cols[0]}"' if cols else ''
        # Parse args: Table.ReplaceValue(prev_step, old, new, replacer, {cols})
        # Skip everything up to the first comma (the prev step reference)
        after_first = re.search(r'Table\.ReplaceValue\([^,]+,\s*(.*)', expr, re.DOTALL)
        if after_first:
            rest = after_first.group(1)
            # Check for null as old value
            if rest.startswith('null'):
                # null,new_val,...
                m2 = re.match(r'null\s*,\s*("?)([^,]*?)\1\s*,', rest)
                new_val = m2.group(2) if m2 else '0'
                return f'Replace null with {new_val}{col_str}'
            # "old","new",...
            strings_in_rest = re.findall(r'"([^"]*)"', rest)
            if len(strings_in_rest) >= 2:
                return f'Replace "{strings_in_rest[0]}" with "{strings_in_rest[1]}"{col_str}'
        return f"Replace values{col_str}"

    # Table.ExpandTableColumn
    if 'Table.ExpandTableColumn' in expr:
        # Second arg is the column name to expand
        m = re.search(r'Table\.ExpandTableColumn\([^,]+,\s*"([^"]*)"', expr)
        col = m.group(1) if m else '?'
        expanded = re.findall(r'\{"([^"]*)"', expr)
        if expanded:
            return f'Expand column "{col}": {", ".join(expanded)}'
        return f'Expand nested table column: "{col}"'

    # Table.NestedJoin / Table.Join
    if 'Table.NestedJoin' in expr:
        join_kind = 'left outer'
        if 'JoinKind.Inner' in expr:
            join_kind = 'inner'
        elif 'JoinKind.RightOuter' in expr:
            join_kind = 'right outer'
        elif 'JoinKind.FullOuter' in expr:
            join_kind = 'full outer'
        elif 'JoinKind.LeftAnti' in expr:
            join_kind = 'left anti'
        elif 'JoinKind.RightAnti' in expr:
            join_kind = 'right anti'
        return f"Merge/join tables ({join_kind})"

    # Table.Group
    if 'Table.Group' in expr:
        return "Group rows and aggregate"

    # Table.Sort
    if 'Table.Sort' in expr:
        return "Sort rows"

    # Table.ReorderColumns
    if 'Table.ReorderColumns' in expr:
        return "Reorder columns"

    # Table.PromoteHeaders
    if 'Table.PromoteHeaders' in expr:
        return "Promote first row to column headers"

    # Table.Skip / Table.FirstN
    if 'Table.Skip' in expr:
        return "Skip rows from top"
    if 'Table.FirstN' in expr:
        return "Keep first N rows"

    # Table.Distinct
    if 'Table.Distinct' in expr:
        return "Remove duplicate rows"

    # Table.Combine
    if 'Table.Combine' in expr:
        return "Append/combine tables"

    # Table.FillDown / Table.FillUp
    if 'Table.FillDown' in expr:
        return "Fill down null values"
    if 'Table.FillUp' in expr:
        return "Fill up null values"

    # Table.SplitColumn
    if 'Table.SplitColumn' in expr:
        return "Split column"

    # Navigation step like Source{[Item="Sheet1"]}[Data]
    if re.search(r'\{.*\[.*\].*\}\s*\[Data\]', expr):
        m = re.search(r'Item="([^"]*)"', expr)
        if m:
            return f'Navigate to sheet/table: "{m.group(1)}"'
        return "Navigate to data"

    # Source references (first step)
    if step_name.lower() == 'source' or re.match(r'^Source\b', expr):
        return _extract_source_description(expr)

    # Fallback: use step name cleaned up
    clean = step_name.replace('#"', '').replace('"', '').strip()
    return clean


def describe_m_query(m_code: str) -> str:
    """Translate an M code query into a plain English description of each step."""
    if not m_code or not m_code.strip():
        return ''

    code = m_code.strip()

    # Handle non-let expressions (DAX calculated tables, Calendar, etc.)
    if not code.lower().startswith('let'):
        if 'CALENDAR' in code.upper() or 'Calendar(' in code:
            return 'Generate a date calendar table'
        if 'ADDCOLUMNS' in code.upper():
            return 'Create a calculated table with additional columns'
        return 'Computed expression'

    # Parse let...in steps
    # Extract the body between 'let' and final 'in'
    m = re.match(r'let\s+(.*)', code, re.DOTALL | re.IGNORECASE)
    if not m:
        return 'M query (could not parse steps)'

    body = m.group(1)
    # Remove trailing 'in <result>' — find the last top-level 'in'
    # Walk backwards to find 'in' at top level
    depth_paren = 0
    depth_bracket = 0
    depth_brace = 0
    last_in_pos = None
    for i in range(len(body) - 1, 0, -1):
        c = body[i]
        # Count brackets in reverse (so opening = closing when walking back)
        if c == ')': depth_paren += 1
        elif c == '(': depth_paren -= 1
        elif c == ']': depth_bracket += 1
        elif c == '[': depth_bracket -= 1
        elif c == '}': depth_brace += 1
        elif c == '{': depth_brace -= 1
        if depth_paren == 0 and depth_bracket == 0 and depth_brace == 0:
            if body[i:i+2] == 'in' and (i == 0 or not body[i-1].isalnum()):
                if i + 2 >= len(body) or not body[i+2].isalnum():
                    last_in_pos = i
                    break
    if last_in_pos:
        body = body[:last_in_pos]

    # Split into steps by finding top-level commas
    # Each step is:  #"Name" = expr  or  Name = expr
    steps = []
    # First, split body on top-level commas
    parts = []
    current = []
    depth_p = 0
    depth_b = 0
    depth_br = 0
    in_string = False
    i = 0
    while i < len(body):
        c = body[i]
        if c == '"' and not in_string:
            in_string = True
        elif c == '"' and in_string:
            in_string = False
        elif not in_string:
            if c == '(': depth_p += 1
            elif c == ')': depth_p -= 1
            elif c == '[': depth_b += 1
            elif c == ']': depth_b -= 1
            elif c == '{': depth_br += 1
            elif c == '}': depth_br -= 1
            elif c == ',' and depth_p == 0 and depth_b == 0 and depth_br == 0:
                parts.append(''.join(current).strip())
                current = []
                i += 1
                continue
        current.append(c)
        i += 1
    if current:
        parts.append(''.join(current).strip())

    for part in parts:
        # Match step name = expression
        sm = re.match(r'\s*(#"[^"]*"|\b[A-Za-z_]\w*)\s*=\s*(.*)', part, re.DOTALL)
        if sm:
            name = sm.group(1).replace('#"', '').replace('"', '')
            expr_text = sm.group(2).strip()
            steps.append((name, expr_text))

    if not steps:
        return 'M query (no steps found)'

    descriptions = []
    for i, (name, expr) in enumerate(steps):
        desc = _describe_step(name, expr)
        descriptions.append(f"{i + 1}. {desc}")

    return '\n'.join(descriptions)


def _extract_filter_column_refs(obj):
    """Recursively walk a nested dict/list looking for Power BI Column and
    Measure JSON nodes (containing Expression.SourceRef.Entity + Property)
    and return a set of 'Table.Column' strings."""
    refs = set()
    if isinstance(obj, dict):
        # Check for Column node: {"Expression": {"SourceRef": {"Entity": "Table"}}, "Property": "Col"}
        if 'Property' in obj and 'Expression' in obj:
            expr = obj['Expression']
            source_ref = None
            if isinstance(expr, dict):
                source_ref = expr.get('SourceRef', expr.get('Column', {}).get('Expression', {}).get('SourceRef'))
                # Also handle Measure nodes
                if source_ref is None and 'Measure' in expr:
                    measure = expr['Measure']
                    if isinstance(measure, dict) and 'Expression' in measure and 'Property' in measure:
                        inner_ref = measure['Expression'].get('SourceRef')
                        if inner_ref and 'Entity' in inner_ref:
                            refs.add(f"{inner_ref['Entity']}.{measure['Property']}")
            if source_ref and isinstance(source_ref, dict) and 'Entity' in source_ref:
                refs.add(f"{source_ref['Entity']}.{obj['Property']}")
        # Check for direct Column or Measure references
        for key in ('Column', 'Measure'):
            node = obj.get(key)
            if isinstance(node, dict) and 'Expression' in node and 'Property' in node:
                sr = node['Expression'].get('SourceRef')
                if sr and isinstance(sr, dict) and 'Entity' in sr:
                    refs.add(f"{sr['Entity']}.{node['Property']}")
        # Recurse into all values
        for v in obj.values():
            refs |= _extract_filter_column_refs(v)
    elif isinstance(obj, list):
        for item in obj:
            refs |= _extract_filter_column_refs(item)
    return refs


def _parse_dax_refs_standalone(expression):
    """Extract Table[Field] references from a DAX expression without needing
    runtime context. Returns a list of 'Table.Field' strings."""
    if not expression:
        return []
    refs = []
    for m in re.finditer(r"(?:'([^']+)'|(\b\w+))\[([^\]]+)\]", expression):
        tbl = m.group(1) or m.group(2)
        field = m.group(3)
        refs.append(f"{tbl}.{field}")
    return list(dict.fromkeys(refs))


def parse_visual_filters(layout):
    """Extract column refs from each visual container's filters JSON string.
    Returns DataFrame ['Page', 'Visual', 'Table.Column']."""
    rows = []
    for page in layout.get('sections', []):
        page_name = page.get('displayName', '')
        for container in page.get('visualContainers', []):
            config = json.loads(container.get('config', '{}'))
            visual_type = config.get('singleVisual', {}).get('visualType', '')
            filters_str = container.get('filters', '[]')
            try:
                filters = json.loads(filters_str) if isinstance(filters_str, str) else filters_str
            except (json.JSONDecodeError, TypeError):
                continue
            refs = _extract_filter_column_refs(filters)
            for ref in refs:
                rows.append([page_name, visual_type, ref])
    return pd.DataFrame(rows, columns=['Page', 'Visual', 'Table.Column'])


def parse_page_filters(layout):
    """Extract column refs from each page section's filters JSON string.
    Returns DataFrame ['Page', 'Table.Column']."""
    rows = []
    for page in layout.get('sections', []):
        page_name = page.get('displayName', '')
        filters_str = page.get('filters', '[]')
        try:
            filters = json.loads(filters_str) if isinstance(filters_str, str) else filters_str
        except (json.JSONDecodeError, TypeError):
            continue
        refs = _extract_filter_column_refs(filters)
        for ref in refs:
            rows.append([page_name, ref])
    return pd.DataFrame(rows, columns=['Page', 'Table.Column'])


def parse_conditional_formatting(layout):
    """Extract column/measure refs from singleVisual.objects (formatting rules).
    Returns DataFrame ['Page', 'Visual', 'Table.Column']."""
    rows = []
    for page in layout.get('sections', []):
        page_name = page.get('displayName', '')
        for container in page.get('visualContainers', []):
            config = json.loads(container.get('config', '{}'))
            single_visual = config.get('singleVisual', {})
            visual_type = single_visual.get('visualType', '')
            objects = single_visual.get('objects', {})
            if not objects:
                continue
            refs = _extract_filter_column_refs(objects)
            for ref in refs:
                rows.append([page_name, visual_type, ref])
    return pd.DataFrame(rows, columns=['Page', 'Visual', 'Table.Column'])


def parse_rls_roles(dms):
    """Extract RLS roles from dms['model']['roles'] with their filter expressions.
    Returns DataFrame ['Role', 'Table', 'FilterExpression']."""
    rows = []
    for role in dms['model'].get('roles', []):
        role_name = role.get('name', '')
        for perm in role.get('tablePermissions', []):
            table = perm.get('name', '')
            filter_expr = perm.get('filterExpression', '')
            if isinstance(filter_expr, list):
                filter_expr = '\n'.join(filter_expr)
            rows.append([role_name, table, filter_expr])
    return pd.DataFrame(rows, columns=['Role', 'Table', 'FilterExpression'])


def main():
    if len(sys.argv) < 2:
        print(f"Usage: python {os.path.basename(__file__)} <path_to.pbit>")
        sys.exit(1)

    pbit_path = sys.argv[1]
    pbit_dir = os.path.dirname(os.path.abspath(pbit_path))
    base_name = os.path.splitext(os.path.basename(pbit_path))[0]
    output_path = os.path.join(pbit_dir, f"{base_name}_output.xlsx")

    dms, layout = extract_pbit(pbit_path)

    sources_df = parse_sources(dms)
    relationships_df = parse_relationships(dms)
    columns_df = parse_columns(dms)
    measures_df = parse_measures(dms)
    visuals_df = parse_visuals(layout)
    pages_df = parse_pages(layout)
    expressions_df = parse_expressions(dms)

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        sources_df.to_excel(writer, sheet_name='Sources', index=False)
        relationships_df.to_excel(writer, sheet_name='Relationships', index=False)
        columns_df.to_excel(writer, sheet_name='Columns', index=False)
        measures_df.to_excel(writer, sheet_name='Measures', index=False)
        visuals_df.to_excel(writer, sheet_name='Visuals', index=False)
        pages_df.to_excel(writer, sheet_name='Pages', index=False)
        if not expressions_df.empty:
            expressions_df.to_excel(writer, sheet_name='Expressions', index=False)

    print(f"Output written to: {output_path}")


if __name__ == '__main__':
    main()
