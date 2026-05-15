from dataclasses import dataclass, field


class AppError(Exception):
    pass


class ExcelStateError(AppError):
    pass


class CadStateError(AppError):
    pass


class SchemaValidationError(AppError):
    pass


@dataclass
class BlockInfo:
    index: int
    name: str
    x: float
    y: float


@dataclass
class TableGrid:
    values: list[list[str]]
    row_heights: list[float] = field(default_factory=list)
    col_widths: list[float] = field(default_factory=list)
    source_name: str = ""
    origin_address: str = ""
