"""Domain errors. The server layer turns these into readable MCP tool errors."""


class OfficeError(Exception):
    """Base class for every anticipated error raised by this package."""


class UnsupportedFormatError(OfficeError):
    """The file extension or operation is not supported for this format."""


class NotFoundError(OfficeError):
    """A file, sheet, paragraph, table, row, column or value was not found."""


class InvalidReferenceError(OfficeError):
    """A cell, range, row, column or index reference is malformed or out of range."""


class FileExistsError_(OfficeError):
    """Refusing to overwrite an existing file without ``overwrite=True``."""
