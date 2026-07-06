"""Command-line entry point for docx-diff."""
from __future__ import annotations
import argparse
from docx_diff import compare_documents_to, compare_documents

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Compare two .docx documents and produce tracked changes output."
    )
    parser.add_argument("old_doc", help="Path to the original document")
    parser.add_argument("new_doc", help="Path to the modified document")
    parser.add_argument("-o", "--output", help="Output path (default: <old>.compared.docx)")
    parser.add_argument(
        "--author", default="Diff Tool",
        help='Author name for tracked changes (default: "Diff Tool")',
    )
    args = parser.parse_args()
    if args.output:
        compare_documents_to(args.old_doc, args.new_doc, args.output, author=args.author)
        print(f"Saved compared document to {args.output}")
    else:
        out = compare_documents(args.old_doc, args.new_doc, author=args.author)
        print(f"Saved compared document to {out}")

if __name__ == "__main__":
    main()
