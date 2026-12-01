"""Bounded diagnostic metadata only: never serialize exception text or host data."""
from contextlib import contextmanager
import re
from .models import ExcelSavedReviewFormatDiagnostic

STAGES = {'native-initialize', 'owner-selection', 'owner-recheck', 'document-binding',
          'saved-state-before', 'worksheet-binding', 'saved-file-read', 'live-range-read', 'saved-state-after', 'unknown'}


@contextmanager
def format_stage(stage):
    try:
        yield
    except Exception as exc:
        # Preserve the existing refusal, adding only its first failing phase.
        if not getattr(exc, 'format_stage', None):
            exc.format_stage = stage
        raise


def safe_format_diagnostic(exc, request_id):
    stage = getattr(exc, 'format_stage', getattr(exc, 'stage', 'unknown'))
    cause = exc.__cause__ if exc.__cause__ is not None else exc
    def number(*names):
        for name in names:
            try:
                value = getattr(cause, name, None)
            except Exception:
                continue
            if type(value) is int and -(2**31) <= value <= 2**32-1:
                return value
        return None
    name = type(cause).__name__
    return ExcelSavedReviewFormatDiagnostic(requestId=request_id,
        stage=stage if stage in STAGES else 'unknown',
        exceptionType=name if re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]{0,63}', name) else 'Exception',
        errorCode=number('winerror', 'errno'), hresult=number('hresult'))
