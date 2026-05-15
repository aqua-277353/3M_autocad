from abc import ABC, abstractmethod


class TableSchema(ABC):
    name = "base"

    @abstractmethod
    def validate_table_grid(self, table_grid) -> None:
        raise NotImplementedError()

    @abstractmethod
    def normalize_table_grid(self, table_grid):
        raise NotImplementedError()
