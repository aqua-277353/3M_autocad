from excel2cad.models.types import SchemaValidationError
from excel2cad.schemas.schema_1 import Schema1


_SCHEMA_CLASSES = {
    "schema_1": Schema1,
}


def get_available_schema_names() -> list[str]:
    return sorted(_SCHEMA_CLASSES.keys())


def get_schema(schema_name: str, options: dict | None = None):
    key = str(schema_name or "").strip().lower()
    schema_cls = _SCHEMA_CLASSES.get(key)
    if not schema_cls:
        available = ", ".join(sorted(_SCHEMA_CLASSES.keys()))
        raise SchemaValidationError(
            f"Unknown schema '{schema_name}'. Available schemas: {available}."
        )
    return schema_cls(options)
