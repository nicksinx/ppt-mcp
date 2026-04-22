# -*- coding: utf-8 -*-
"""Standardised tool result format used across all tools."""
from typing import Any, Optional


def ok(data: dict) -> dict:
    """Return a successful result."""
    return {"ok": True, **data}


def err(code: str, message: str, details: Any = None) -> dict:
    """Return a standardised error result."""
    result = {"ok": False, "error_code": code, "error": message}
    if details is not None:
        result["details"] = details
    return result


# Error codes
NOT_LOADED       = "PRESENTATION_NOT_LOADED"
NOT_FOUND        = "PRESENTATION_NOT_FOUND"
SLIDE_OOB        = "SLIDE_OUT_OF_BOUNDS"
SHAPE_OOB        = "SHAPE_OUT_OF_BOUNDS"
INVALID_PARAM    = "INVALID_PARAMETER"
IO_ERROR         = "IO_ERROR"
UNSUPPORTED      = "UNSUPPORTED_OPERATION"
INTERNAL         = "INTERNAL_ERROR"
THEME_NOT_DEFINED = "THEME_NOT_DEFINED"
