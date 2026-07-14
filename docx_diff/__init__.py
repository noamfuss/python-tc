"""docx-diff -- Compare two .docx documents with tracked changes output."""
from docx_diff.comparer import compare_documents, compare_documents_to, collect_document_changes
__all__ = ["compare_documents", "compare_documents_to", "collect_document_changes"]
