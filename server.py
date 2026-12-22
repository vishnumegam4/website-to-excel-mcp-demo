"""MCP stdio entry point. No tool is exposed for approving its own exports."""
from mcp.server.fastmcp import FastMCP
from report_core import prepare, load_report, export

mcp = FastMCP("Website to Excel Report Agent")

@mcp.tool()
def prepare_report(source: str = "fixture") -> dict:
    """Read a fictional supplier catalogue, validate it, and preview a report.
    Use fixture for committed sample HTML or local-http for the approved local
    demo website. No arbitrary URLs and no workbook write before approval.
    """
    return prepare(source)

@mcp.tool()
def preview_report(report_id: str) -> dict:
    """Read the exact prepared report by ID for review; no workbook changes."""
    return load_report(report_id)

@mcp.tool()
def export_approved_report(report_id: str) -> dict:
    """Create the Excel workbook only if a human independently approved the ID.
    If blocked, stop and ask the user to run approve.py; never bypass approval.
    """
    return export(report_id)

if __name__ == "__main__":
    mcp.run(transport="stdio")
