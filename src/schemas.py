from pydantic import BaseModel, field_validator, Field, create_model
from typing import List, Optional
from enum import Enum


class ConfidenceLevel(str, Enum):
    TRES_BASSE = "très basse"
    BASSE = "basse"
    HAUTE = "haute"
    TRES_HAUTE = "très haute"


def create_enum_from_dict(enum_name, elements):
    # Case with both code, label
    if isinstance(elements, dict):
        return Enum(enum_name, elements)
    # Case with only label
    elif isinstance(elements, list):
        return Enum(enum_name, {v: v for v in elements})
    else:
        raise ValueError("elements must be dict or list")


def create_pydantic_schema(enum_class, multi_value=False):
    """
    Create Pydantic schema returning structured dicts:
    - {'code', 'label'} if Enum has codes
    - {'label'} if Enum is label-only
    - Works for single-value or multi-value fields
    """

    # Auto-detect if Enum has codes
    has_code = any(member.name != member.value and str(
        member.value) != member.name for member in enum_class)

    # Helper functions
    def enum_to_dict(v):
        return {"code": v.name, "label": v.value} if has_code else {"label": v.value}

    def enum_to_dict_multi(values):
        return [enum_to_dict(v) for v in values]

    # Multi-value schema
    if not isinstance(multi_value, float) and multi_value == True:

        class Schema(BaseModel):
            value: List[enum_class]
            # If we want to output the codes in the csv

            @field_validator("value")
            def convert_to_enum_names(cls, values):
                return enum_to_dict_multi(values)
        return Schema

    # Single-value schema
    else:
        class Schema(BaseModel):
            value: enum_class

            @field_validator("value")
            def convert_to_enum_name(cls, v):
                return enum_to_dict(v)
        return Schema


def create_simple_pydantic(var_name, meta, include_confidence=True):
    is_multi = str(meta.get("multi_value", "")).strip().upper() in [
        "OUI", "YES", "TRUE", "1", "VRAI"]
    possible_values = meta.get("possible_values", [])

    if is_multi:
        if possible_values:
            VarEnum = Enum(f"{var_name}_Enum", {v: v for v in possible_values})
            val_field = (List[VarEnum], Field(
                default_factory=list, description="Liste des valeurs trouvées. Retourne [] si aucune."))
        else:
            val_field = (List[str], Field(
                default_factory=list, description="Liste des termes trouvés. Retourne [] si aucun."))
    else:
        if possible_values:
            # Simple case with a fixed list of possible values -> Enum (e.g., Yes/No)
            VarEnum = Enum(f"{var_name}_Enum", {v: v for v in possible_values})
            val_field = (
                VarEnum,
                Field(description="Valeur extraite parmi les choix possibles.")
            )
        else:
            val_field = (
                Optional[str],
                Field(default=None, description="Valeur extraite. None si absente.")
            )
    fields = {"value": val_field}
    if include_confidence:
        fields["confidence"] = (
            ConfidenceLevel, Field(description="Certitude"))

    return create_model(f"Extraction_{var_name}", **fields)
