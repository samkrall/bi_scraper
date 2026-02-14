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
