"""Temporary conditional formatting on connection-owned original ranges only.

No cell Interior writes, persisted identities, client formulas or name rebinding.
An ambiguous Add is never retried; its exact nonce can still be cleaned in this
same live authorization. Lost sessions deliberately cannot clean by sheet name.
"""
import re
import uuid
from .capabilities import capabilities


_NON_FORMULA_RULE_TYPES = frozenset((3, 4, 5, 6, 7, 9, 10, 11, 12, 13, 14))
_EXPRESSION_RULE_TYPE = 2


class SessionReviewMarks:
    def _mark_cells(self):
        targets = getattr(self, 'targets', ())
        return [target.cell for target in targets] if targets else [self.cell]

    def _mark_error(self, code):
        # Lazy import: the session class also inherits this fixed adapter.
        from .wps_native_session import NativeSessionError
        return NativeSessionError(code)

    def _mark_guard(self):
        self.verify()
        if self.state not in ('verified', 'restored'):
            raise self._mark_error('SESSION_MARK_STATE')

    def _mark_rules(self, cell):
        self._mark_guard()
        conditions = cell.FormatConditions
        count = conditions.Count
        if type(count) is not int or count < 0:
            raise self._mark_error('SESSION_MARK_CHANGED')
        owned = []
        for i in range(1, count + 1):
            rule = conditions.Item(i)
            kind = getattr(rule, 'Type', None)
            if type(kind) is not int:
                raise self._mark_error('SESSION_MARK_CHANGED')
            if kind in _NON_FORMULA_RULE_TYPES:
                continue
            if kind not in (1, _EXPRESSION_RULE_TYPE, 8):
                raise self._mark_error('SESSION_MARK_CHANGED')
            formula = getattr(rule, 'Formula1', None)
            if not isinstance(formula, str) or not formula.strip():
                raise self._mark_error('SESSION_MARK_CHANGED')
            if formula == self.mark_formula:
                if kind != _EXPRESSION_RULE_TYPE:
                    raise self._mark_error('SESSION_MARK_CHANGED')
                owned.append(rule)
        self._mark_guard()
        return owned

    def _owned_mark(self, cell):
        # WPS returns different IUnknown wrappers for Add and Item of the SAME
        # CF rule. Rule ownership is the unique, server-generated exact nonce
        # inside the retained authorized range, never a workbook/sheet identity.
        rules = self._mark_rules(cell)
        if len(rules) != 1:
            raise self._mark_error('SESSION_MARK_CHANGED')
        self._mark_guard()
        return rules[0]

    def _mark_set(self, cell, edge, key, value):
        rule = self._owned_mark(cell)
        obj = rule.Interior if edge is None else rule.Borders.Item(edge)
        self._mark_guard()
        setattr(obj, key, value)
        self._owned_mark(cell)
        if getattr(obj, key) != value:
            raise self._mark_error('SESSION_MARK_READBACK')

    def mark_review(self):
        self._mark_guard()
        if self.state != 'verified':
            raise self._mark_error('SESSION_MARK_STATE')
        self.inspect()
        if getattr(self, 'mark_formula', None):
            # No replay after a lost acknowledgement or partially successful Add.
            if not getattr(self, 'marks_complete', False):
                raise self._mark_error('SESSION_MARK_INCOMPLETE')
            return self._mark_receipt('marked')
        colors = capabilities()['reviewMarkColors']
        def color(key):
            text = colors[key]
            if not re.fullmatch(r'#[0-9a-fA-F]{6}', text):
                raise self._mark_error('SESSION_MARK_CONFIG')
            return int.from_bytes(bytes.fromhex(text[1:]), 'little')
        fill, border = color('fill'), color('border')
        cells = self._mark_cells()
        # Check interface availability for all held ranges before the first Add.
        for cell in cells:
            self._mark_guard()
            if not callable(cell.FormatConditions.Add):
                raise self._mark_error('SESSION_MARK_UNAVAILABLE')
        self.mark_formula = '=N("EB_REVIEW_' + uuid.uuid4().hex + '")=0'
        self.marks_complete = False
        for cell in cells:
            self._mark_guard()
            conditions = cell.FormatConditions
            self._mark_guard()
            # Operator is ignored for xlExpression. No second Add on null/throw.
            conditions.Add(_EXPRESSION_RULE_TYPE, 0, self.mark_formula)
            matches = self._mark_rules(cell)
            if len(matches) != 1:
                raise self._mark_error('SESSION_MARK_CHANGED')
            self._mark_set(cell, None, 'Pattern', 1)
            self._mark_set(cell, None, 'Color', fill)
            for edge in (7, 8, 9, 10):
                self._mark_set(cell, edge, 'Color', border)
                self._mark_set(cell, edge, 'LineStyle', 1)
                self._mark_set(cell, edge, 'Weight', 2)
        self.inspect()
        self.marks_complete = True
        return self._mark_receipt('marked')

    def _mark_receipt(self, state):
        counts = [len(self._mark_rules(cell)) for cell in self._mark_cells()]
        expected = 1 if state == 'marked' else 0
        if any(count != expected for count in counts):
            raise self._mark_error('SESSION_MARK_INCOMPLETE')
        return {'state': state, 'markerCount': sum(counts), 'writeCalls': self.write_calls,
                'restoreCalls': self.restore_calls, 'persistence': 'session'}

    def clear_review_marks(self):
        self._mark_guard()
        if not getattr(self, 'mark_formula', None):
            return {'state': 'marks_cleared', 'markerCount': 0}
        # Check all ranges first. Never touch rules merely sharing a prefix.
        marked_cells = []
        for cell in self._mark_cells():
            count = len(self._mark_rules(cell))
            if count > 1:
                raise self._mark_error('SESSION_MARK_CHANGED')
            if count == 1:
                marked_cells.append(cell)
        for cell in marked_cells:
            self._owned_mark(cell).Delete()
            self._mark_guard()
        result = self._mark_receipt('marks_cleared')
        self.marks_complete = False
        return result
