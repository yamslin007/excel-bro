"""Safe first-failure metadata for sheet selection and parking a review pair."""
from contextlib import contextmanager
from .excel_review_format_diagnostic import safe_format_diagnostic
from .models import ExcelReviewLayoutDiagnostic

STAGES = {'native-initialize', 'owner-selection', 'owner-recheck', 'sheet-selection',
          'copy-document-binding', 'original-document-binding', 'sheet-activation',
          'original-activation', 'selected-sheet-recheck', 'viewport-binding',
          'viewport-identity', 'viewport-topology', 'viewport-sync-disable',
          'viewport-selection', 'viewport-zoom', 'viewport-scroll',
          'viewport-sync-restore', 'viewport-readback', 'viewport-rebalance', 'viewport-final-recheck', 'unknown',
          'suspend-document-binding', 'suspend-link-check', 'suspend-break', 'suspend-window-restore'}
CODES = {'LAYOUT_SELECT_UNAVAILABLE', 'LAYOUT_UNAVAILABLE', 'LAYOUT_WINDOWS_ONLY',
         'LAYOUT_DEPENDENCY_MISSING', 'LAYOUT_WINDOW_CHANGED', 'LAYOUT_COPY_CHANGED',
         'LAYOUT_COPY_AMBIGUOUS', 'LAYOUT_COMPARISON_AMBIGUOUS', 'LAYOUT_DOCUMENT_UNAVAILABLE',
         'LAYOUT_VIEWPORT_UNAVAILABLE', 'LAYOUT_VIEWPORT_UNVERIFIED', 'LAYOUT_VIEWPORT_SPLIT_UNSUPPORTED',
         'LAYOUT_VIEWPORT_TARGET_MISSING', 'LAYOUT_VIEWPORT_TARGET_DUPLICATE',
         'LAYOUT_VIEWPORT_TOPOLOGY_CHANGED', 'LAYOUT_VIEWPORT_SYNC_UNVERIFIED', 'LAYOUT_POSITION_FAILED'}
SUSPEND_CODES = {'LAYOUT_SUSPEND_UNAVAILABLE', 'LAYOUT_ORIGINAL_PLACEMENT_MISSING', 'LAYOUT_UNAVAILABLE', 'LAYOUT_DOCUMENT_UNAVAILABLE',
                 'LAYOUT_COPY_AMBIGUOUS', 'LAYOUT_WINDOW_CHANGED', 'LAYOUT_COMPARISON_AMBIGUOUS',
                 'LAYOUT_DPI_UNAVAILABLE', 'LAYOUT_POSITION_UNVERIFIED', 'LAYOUT_WINDOWS_ONLY',
                 'LAYOUT_DEPENDENCY_MISSING', 'LAYOUT_VIEWPORT_TARGET_DUPLICATE', 'LAYOUT_VIEWPORT_TARGET_MISSING'}


@contextmanager
def layout_stage(stage):
    try:
        yield
    except Exception as exc:
        if not getattr(exc, 'layout_stage', None):
            exc.layout_stage = stage
        raise


def safe_layout_diagnostic(exc, request_id):
    # Reuse bounded type/number projection. Never expose exception text, arguments,
    # paths, workbook names, cell contents, native handles or stacks.
    metadata = safe_format_diagnostic(exc, request_id).model_dump()
    stage = getattr(exc, 'layout_stage', 'unknown')
    metadata['stage'] = stage if stage in STAGES else 'unknown'
    return ExcelReviewLayoutDiagnostic(**metadata)
