"""Exception types for mergemill.

Every error a user can plausibly cause carries a short, actionable message.
Internal bugs are allowed to raise normally so they surface a traceback.
"""


class MergemillError(Exception):
    """Base class for all errors intended to be shown to a user."""

    #: Process exit code associated with this error class.
    exit_code = 2


class DataError(MergemillError):
    """The spreadsheet or CSV could not be read or is structurally invalid."""


class TemplateError(MergemillError):
    """The .docx template could not be read or contains invalid syntax."""


class NamingError(MergemillError):
    """The output filename pattern could not be resolved for a row."""


class RenderError(MergemillError):
    """A document failed to render or could not be written."""


class PdfUnavailableError(MergemillError):
    """PDF export was requested but the optional PDF backend is not installed."""

    def __init__(self, detail=""):
        message = (
            "PDF export requires the optional PDF backend.\n"
            "  Install it with:  pip install 'mergemill[pdf]'"
        )
        if detail:
            message += "\n  Underlying error: {0}".format(detail)
        super(PdfUnavailableError, self).__init__(message)
