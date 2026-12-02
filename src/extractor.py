from langchain_core.prompts import ChatPromptTemplate, MessagesPlaceholder
from langchain_ollama import ChatOllama
import json
from json_repair import repair_json
from pydantic import ValidationError as PydanticValidationError
import logging
import typing
from typing import get_origin, get_args


class Extractor:
    def __init__(self, config):
        self.config = config['llm']
        self.api_key = self.config['api_key']
        self.api_base = self.config['api_base']
        self.system_instruction = config['prompts']['system_message']

        self.llm = ChatOllama(
            model=self.config['model_name'],
            temperature=self.config['temperature'],
            top_p=self.config['top_p'],
            api_key=self.api_key,
            base_url=self.api_base,
            num_predict=self.config['max_tokens'],
            max_retries=self.config['max_retries'],
            timeout=self.config['timeout'],
            timeout=self.config['reasoning']
        )

    def build_chain(self, prompt_template: str, schema):
        safe_prompt = prompt_template.replace("{", "{{").replace("}", "}}")
        chat_prompt = ChatPromptTemplate.from_messages([
            ("system", self.system_instruction),
            MessagesPlaceholder(variable_name="history"),
            f"{safe_prompt}\n\nTexte clinique :\n{{text}}"
        ])
        structured_llm = self.llm.with_structured_output(
            schema, method="json_schema", include_raw=True)
        return chat_prompt | structured_llm

    def extract(self, text: str, prompt_template: str, history: list, schema):
        chain = self.build_chain(prompt_template, schema)
        try:
            result = chain.invoke({
                "history": history,
                "text": text})
        except PydanticValidationError as e:
            raw_text = self._extract_raw_from_pydantic_error(e)
            logging.info(
                f"DEBUG Early PydanticValidationError, raw_text extracted: {raw_text!r}")
            repaired, was_partial = self._try_repair(raw_text, schema)
            logging.info(
                f"DEBUG _try_repair result: repaired={repaired is not None}, was_partial={was_partial}")
            if repaired is not None:
                repaired._was_partial_repair = was_partial
                return repaired
            raise ParsingError(
                f"Invalid JSON returned by the model: {e}", raw_text=raw_text
            ) from e
        except Exception as e:
            raise APIError(
                f"Unexpected error during LLM call: {e}", raw_text=None) from e

        if result["parsed"] is not None:
            result["parsed"]._was_partial_repair = False
            return result["parsed"]

        raw_content = getattr(result["raw"], "content", "") or ""
        tool_calls = getattr(result["raw"], "tool_calls", None)
        raw_text = json.dumps(
            tool_calls[0]["args"]) if tool_calls else raw_content
        logging.info(f"DEBUG raw_text before repair: {raw_text!r}")

        if not raw_text:
            raise ParsingError(
                "Empty answer, no content to repair", raw_text=None)

        repaired, was_partial = self._try_repair(raw_text, schema)
        logging.info(
            f"DEBUG _try_repair result: repaired={repaired is not None}, was_partial={was_partial}")
        if repaired is not None:
            repaired._was_partial_repair = was_partial
            return repaired

        # --- No repair succeeded: distinguish between Parsing and Validation errors ---
        try:
            data = json.loads(repair_json(raw_text))
        except Exception as e:
            raise ParsingError(
                f"Unrepairable JSON | raw={raw_text[:500]} | err={e}",
                raw_text=raw_text
            ) from e

        try:
            instance = schema.model_validate(data)
            instance._was_partial_repair = False
            return instance
        except PydanticValidationError as e:
            raise ValidationError(
                f"Valid JSON but does not comply with the schema | data={data} | err={e}",
                raw_text=raw_text
            ) from e

    def _is_list_field(self, schema, field_name="value") -> bool:
        field_info = schema.model_fields.get(field_name)
        if field_info is None:
            return False
        annotation = field_info.annotation
        origin = get_origin(annotation)
        if origin is list:
            return True
        if origin is typing.Union:
            return any(get_origin(a) is list for a in get_args(annotation))
        return False

    def _get_confidence_placeholder(self, schema):
        field_info = schema.model_fields.get("confidence")
        if field_info is None:
            return None
        annotation = field_info.annotation
        try:
            return list(annotation)[0]
        except (TypeError, IndexError):
            return None

    def _extract_raw_from_pydantic_error(self, e: PydanticValidationError):
        try:
            errors = e.errors()
            if errors and "input" in errors[0]:
                return str(errors[0]["input"])
        except Exception:
            pass
        return None

    def _try_repair(self, raw_text: str, schema):
        """
        Attempts to recover a valid schema instance from malformed raw text.
        Returns (instance, was_partial_repair) or (None, False) if all attempts fail.
        was_partial_repair=True means that 'confidence' could not be provided
        by the model -> treated as JSON_ERROR by run_extraction, never an invented value.
        """
        if not raw_text:
            return None, False

        # Strategy 1: Standard JSON repair (complete but malformed structure)
        try:
            from json_repair import repair_json
            fixed = repair_json(raw_text)
            data = json.loads(fixed)
            if isinstance(data, dict):
                return schema.model_validate(data), False
        except Exception:
            pass

        # Strategy 2: Plain text (no braces) -> manually reconstruct the 'value' field only
        stripped = raw_text.strip().strip('"').strip("'")
        if not stripped or "{" in raw_text:
            return None, False

        is_list = self._is_list_field(schema, "value")
        if is_list:
            import re
            parts = [p.strip()
                     for p in re.split(r'[,;]|\bet\b', stripped) if p.strip()]
            value_data = parts if parts else [stripped]
        else:
            value_data = stripped

        # Direct attempt (works if confidence has a default -> case where include_confidence=False
        # or schema without mandatory confidence field)
        try:
            return schema.model_validate({"value": value_data}), True
        except PydanticValidationError:
            pass

        # Fallback : confidence is required with no default -> construct WITHOUT validation
        # (model_construct), with confidence explicitly set to "JSON_ERROR".
        try:
            instance = schema.model_construct(
                value=value_data, confidence="ERREUR_JSON")
            return instance, True
        except Exception:
            pass

        return None, False


class ExtractionError(Exception):
    """Base for all extraction errors."""

    def __init__(self, message, raw_text=None):
        super().__init__(message)
        self.raw_text = raw_text


class ParsingError(ExtractionError):
    """Invalid JSON and not repairable with json_repair."""
    pass


class ValidationError(ExtractionError):
    """Valid JSON but doesn't respect Pydantic scheme."""
    pass


class APIError(ExtractionError):
    """Timeout, rate limit, API errors"""
    pass
