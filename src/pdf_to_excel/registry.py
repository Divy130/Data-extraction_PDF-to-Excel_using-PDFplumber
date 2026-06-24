"""Registry mapping source IDs to their Extractor + ExcelWriter classes.

Each new PDF source appends exactly one entry to REGISTRY. The CLI and
tests look up classes by source ID — do not import source modules directly.
"""

from __future__ import annotations

from .base import Extractor, ExcelWriter

from .global_fund_2022_afr import GlobalFund2022AfrExcelWriter, GlobalFund2022AfrExtractor
from .archive_2025_annual_financial_june_2025_report_en import (
    Archive2025AnnualFinancialJune2025ReportEnExtractor,
    Archive2025AnnualFinancialJune2025ReportEnExcelWriter,
)
from .my_test_report import FinalAnnualReportExtractor, FinalAnnualReportExcelWriter
from .pdf_solutions_typeset_proxy_v2_host import ProxyStatementPdfsExtractor, ProxyStatementPdfsExcelWriter

REGISTRY: dict[str, tuple[type[Extractor], type[ExcelWriter]]] = {
    "global_fund_2022_afr": (GlobalFund2022AfrExtractor, GlobalFund2022AfrExcelWriter),
    "archive_2025_annual_financial_june_2025_report_en": (Archive2025AnnualFinancialJune2025ReportEnExtractor, Archive2025AnnualFinancialJune2025ReportEnExcelWriter),
    "my_test_report": (FinalAnnualReportExtractor, FinalAnnualReportExcelWriter),
    "pdf_solutions_typeset_proxy_v2_host": (ProxyStatementPdfsExtractor, ProxyStatementPdfsExcelWriter),
}
