class SharePointToolManagerError(Exception):
    """Base error for the project."""


class ConfigurationError(SharePointToolManagerError):
    """Raised when required configuration is missing or invalid."""


class WorkbookError(SharePointToolManagerError):
    """Raised when a workbook cannot be read or validated."""


class SharePointApiError(SharePointToolManagerError):
    """Raised when Microsoft Graph or SharePoint returns an error."""
