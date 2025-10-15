import argparse
import os

import openpyxl
from docxtpl import DocxTemplate


# Requires: pip install docxtpl openpyxl

def read_names_from_excel(path):
    """
    Read names from the first column of an Excel file, skipping empty cells and header.
    """
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    if ws is None:
        raise ValueError(f"No active sheet found in Excel file: {path}")
    names = []
    for cell in ws['A']:
        val = cell.value
        if not val:
            continue
        # Skip header if named "name"
        if isinstance(val, str) and val.strip().lower() == 'name':
            continue
        names.append(str(val).strip())
    return names


def generate_documents(template_path, names, output_dir):
    """
    Generate documents for each name using the given template.
    """
    os.makedirs(output_dir, exist_ok=True)
    tpl = DocxTemplate(template_path)
    for name in names:
        context = {'name': name}
        tpl.render(context)
        output_path = os.path.join(output_dir, f"{name}.docx")
        tpl.save(output_path)
        print(f"Generated document: {output_path}")


def main():
    parser = argparse.ArgumentParser(
        description='Generate Word documents from a template by replacing {{name}} with provided names.'
    )
    parser.add_argument('--template', '-t', default='template.docx',
                        help='Path to the .docx template file (default: template.docx)')
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument('--excel', '-e',
                       help='Path to an Excel file (.xlsx) containing names in the first column')
    group.add_argument('--name', '-n',
                       help='Single name to generate a document for')
    group.add_argument('--names', nargs='+',
                       help='List of names to generate documents for')
    parser.add_argument('--output-dir', '-o', default='output',
                        help='Directory to save generated documents (default: output)')
    args = parser.parse_args()

    # Collect names based on input method
    if args.excel:
        if not os.path.isfile(args.excel):
            print(f"Excel file not found: {args.excel}")
            return
        names = read_names_from_excel(args.excel)
    elif args.name:
        names = [args.name]
    else:
        names = args.names

    if not names:
        print("No valid names provided.")
        return

    generate_documents(args.template, names, args.output_dir)


if __name__ == '__main__':
    main()
