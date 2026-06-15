"""Custom exception types for predictable document processing failures."""


class DocumentFormatterError(Exception):
    """Base exception for this project."""


class TemplateError(DocumentFormatterError):
    """Raised when a template file or template path is invalid."""


class FileValidationError(DocumentFormatterError):
    """Raised when an input file is not safe or supported."""


class BackupError(DocumentFormatterError):
    """Raised when an input file cannot be copied to the backup directory."""


class OutputPathError(DocumentFormatterError):
    """Raised when an output path is unsafe or cannot be prepared."""


class DocumentScanError(DocumentFormatterError):
    """Raised when a Word document cannot be scanned."""


class FormattingSafetyError(DocumentFormatterError):
    """Raised when formatting unexpectedly changes protected document structure."""


class IntegrityCheckError(DocumentFormatterError):
    """Raised when output integrity verification detects dangerous differences."""
