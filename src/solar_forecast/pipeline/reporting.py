"""기존 파이프라인 HTML 보고서 호출을 유지한다."""

from .html_report_adapter import HtmlReportWriter, build_html_report

__all__ = ["HtmlReportWriter", "build_html_report"]
