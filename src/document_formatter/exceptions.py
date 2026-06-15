"""Custom exception types for predictable document processing failures."""


class DocumentFormatterError(Exception):
    """Base exception for this project."""


class TemplateError(DocumentFormatterError):
    """Raised when a template file or template path is invalid."""
