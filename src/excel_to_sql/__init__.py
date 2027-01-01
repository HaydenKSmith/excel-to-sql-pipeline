"""Load messy Excel workbooks into a validated relational database."""

from excel_to_sql.pipeline import LoadResult, run_pipeline

__all__ = ["LoadResult", "run_pipeline"]
__version__ = "1.0.0"
