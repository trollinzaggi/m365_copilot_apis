"""
Microsoft 365 Copilot API Explorer Package
"""

from .copilot_client import M365CopilotClient
from .config import config
from .utils import (
    SearchResultProcessor,
    DataAnalyzer,
    InsightsProcessor,
    CopilotDataExporter
)

__version__ = "1.0.0"
__all__ = [
    "M365CopilotClient",
    "config",
    "SearchResultProcessor",
    "DataAnalyzer",
    "InsightsProcessor",
    "CopilotDataExporter"
]
