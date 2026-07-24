from typing import Any

from dify_plugin import ToolProvider
from dify_plugin.errors.tool import ToolProviderCredentialValidationError


class ExcelRowsToMarkdownProvider(ToolProvider):
    def _validate_credentials(self, credentials: dict[str, Any]) -> None:
        if credentials:
            raise ToolProviderCredentialValidationError("This plugin does not use credentials")
