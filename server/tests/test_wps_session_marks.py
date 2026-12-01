from types import SimpleNamespace as NS
import pytest
from server.tests.test_wps_native_session import setup, Collection, Sheet
from server.tests.test_wps_multisheet_session import fixture
from server.app.wps_native_session import NativeSessionError


class Conditions(Collection):
    def __init__(self):
        super().__init__()
        self.adds = 0
        self.hook = None
        self.fail_after_add = False
    def Add(self, kind, operator, formula):
        self.adds += 1
        rule = NS(Type=kind, Formula1=formula, Interior=NS(Pattern=0, Color=0))
        borders = {edge: NS(Color=0, LineStyle=0, Weight=0) for edge in (7,8,9,10)}
        rule.Borders = NS(Item=lambda edge:borders[edge])
        rule.Delete = lambda:self.items.remove(rule)
        self.items.append(rule)
        if self.hook:self.hook()
        if self.fail_after_add:raise RuntimeError('ambiguous host Add')
        return rule


def attach(cell):
    cell.Interior = NS(Color=123, Pattern=0)
    cell.FormatConditions = Conditions()
    user = cell.FormatConditions.Add(2, 0, '=1=0')
    return cell.FormatConditions, user


@pytest.mark.parametrize('settlement', ['confirm', 'discard'])
def test_real_marker_is_temporary_and_never_replays_values_or_overwrites_user_format(settlement):
    s,p,_,_,sheet,_ = setup();conditions,user = attach(sheet.cell)
    s.prepare(p,True);s.commit()
    assert s.mark_review()['markerCount'] == 1
    rule=conditions.items[-1]
    assert rule.Interior.Color == 0xB0F3FF and rule.Interior.Pattern == 1
    assert sheet.cell.Interior.Color == 123 and sheet.cell.Interior.Pattern == 0
    assert s.mark_review()['markerCount'] == 1 and conditions.adds == 2
    if settlement == 'discard':s.discard()
    assert s.clear_review_marks()['markerCount'] == 0
    assert s.clear_review_marks()['markerCount'] == 0
    assert conditions.items == [user]
    assert sheet.lookups == 1 and sheet.cell.writes == (2 if settlement=='discard' else 1)
    assert sheet.cell.Value2 == (None if settlement=='discard' else 1)


def test_rule_ownership_does_not_require_stable_cf_iunknown_but_requires_unique_exact_nonce():
    s,p,_,_,sheet,_=setup();conditions,user=attach(sheet.cell)
    s.prepare(p,True);s.commit()
    s.same=lambda a,b: False if hasattr(a,'Formula1') else a is b
    assert s.mark_review()['markerCount']==1
    conditions.Add(2,0,s.mark_formula)
    with pytest.raises(NativeSessionError):s.clear_review_marks()
    assert len(conditions.items)==3 and conditions.items[0] is user


def test_ambiguous_partial_add_is_cleanable_without_adding_again():
    s,p,_,_,sheet,_=setup();conditions,user=attach(sheet.cell)
    s.prepare(p,True);s.commit();conditions.fail_after_add=True
    with pytest.raises(RuntimeError):s.mark_review()
    with pytest.raises(NativeSessionError,match='SESSION_MARK_INCOMPLETE'):s.mark_review()
    assert conditions.adds==2 and sheet.cell.writes==1
    assert s.clear_review_marks()['markerCount']==0 and conditions.items==[user]


def test_add_that_returns_null_uses_the_created_rule_and_keeps_other_rules():
    session, plan, _, _, sheet, _ = setup()
    conditions, user_rule = attach(sheet.cell)
    peer_rule = conditions.Add(2, 0, '=N("EB_REVIEW_other")=0')
    color_scale = NS(Type=3)
    conditions.items.append(color_scale)
    add = conditions.Add

    def add_without_handle(*args):
        add(*args)
        return None

    conditions.Add = add_without_handle
    session.prepare(plan, True)
    session.commit()
    assert session.mark_review()['markerCount'] == 1
    assert conditions.adds == 3 and sheet.cell.writes == 1
    assert session.clear_review_marks()['markerCount'] == 0
    assert conditions.items == [user_rule, peer_rule, color_scale]


@pytest.mark.parametrize('fault', ['no_count', 'negative_count', 'text_count', 'fractional_count',
                                  'null_item', 'unknown_type', 'missing_formula', 'empty_formula', 'duplicate'])
def test_unverifiable_range_blocks_all_deletion_and_can_retry_without_rewriting(fault):
    session, plan, *_ = fixture()
    session.prepare(plan, True)
    for target in session.targets:
        attach(target.cell)
    session.commit()
    assert session.mark_review()['markerCount'] == 3
    collections = [target.cell.FormatConditions for target in session.targets]
    last = session.targets[-1].cell
    actual = collections[-1]
    rule = actual.items[-1]
    count = {'no_count': None, 'negative_count': -1, 'text_count': '2', 'fractional_count': 2.5}
    if fault in count:
        last.FormatConditions = NS(Count=count[fault], Item=actual.Item)
    elif fault == 'null_item':
        last.FormatConditions = NS(Count=actual.Count, Item=lambda i: actual.Item(i) if i == 1 else None)
    elif fault == 'unknown_type':
        rule.Type = 99
    elif fault in ('missing_formula', 'empty_formula'):
        rule.Formula1 = None if fault == 'missing_formula' else ''
    elif fault == 'duplicate':
        actual.Add(2, 0, session.mark_formula)

    with pytest.raises(NativeSessionError, match='SESSION_MARK_CHANGED'):
        session.clear_review_marks()
    assert [len(collection.items) for collection in collections] == [2, 2, 3 if fault == 'duplicate' else 2]
    assert [target.cell.writes for target in session.targets] == [1, 1, 1]

    last.FormatConditions = actual
    rule.Type = 2
    rule.Formula1 = session.mark_formula
    if fault == 'duplicate':
        actual.items[-1].Delete()
    assert session.clear_review_marks()['markerCount'] == 0
    assert [len(collection.items) for collection in collections] == [1, 1, 1]
    assert [target.cell.writes for target in session.targets] == [1, 1, 1]


@pytest.mark.parametrize('operation', ['mark_review', 'clear_review_marks'])
@pytest.mark.parametrize('loss', ['replace', 'disconnect', 'reopen'])
def test_identity_loss_rejects_all_marker_mutations_and_never_touches_replacement(operation,loss):
    s,p,app,book,sheet,alive=setup();conditions,_=attach(sheet.cell)
    s.prepare(p,True);s.commit()
    if operation=='clear_review_marks':s.mark_review()
    replacement=Sheet(book);replacement_conditions,_=attach(replacement.cell)
    if loss=='replace':book.Worksheets.items=[replacement]
    elif loss=='disconnect':alive.clear()
    else:app.Workbooks.items=[NS(Worksheets=Collection(replacement))]
    counts=(conditions.adds,len(conditions.items))
    with pytest.raises(NativeSessionError):getattr(s,operation)()
    assert (conditions.adds,len(conditions.items))==counts
    assert replacement_conditions.adds==1 and replacement.cell.writes==0


def test_replacement_during_add_stops_style_setters_and_leaves_replacement_untouched():
    s,p,_,book,sheet,_=setup();conditions,_=attach(sheet.cell)
    s.prepare(p,True);s.commit();replacement=Sheet(book);other,_=attach(replacement.cell)
    conditions.hook=lambda:setattr(book.Worksheets,'items',[replacement])
    with pytest.raises(NativeSessionError):s.mark_review()
    assert conditions.items[-1].Interior.Color==0 and other.adds==1 and replacement.cell.writes==0


def test_multi_target_markers_use_each_original_once_and_leave_real_before_copy_untouched():
    s,p,_,_,_,_=fixture();s.prepare(p,True)
    for t in s.targets:attach(t.cell);attach(t.copy_cell)
    s.commit();assert s.mark_review()['markerCount']==3
    assert all(len(t.cell.FormatConditions.items)==2 and len(t.copy_cell.FormatConditions.items)==1 for t in s.targets)
    s.discard();assert s.clear_review_marks()['markerCount']==0
    assert all(t.sheet.lookups==1 and t.cell.writes==2 and len(t.cell.FormatConditions.items)==1 for t in s.targets)


def test_marker_wire_commands_accept_no_target_formula_color_or_handle():
    from server.app.models import WpsNativeSessionCommand
    for operation in ('mark','clearMarks'):
        command={'requestId':'12345678-1234-1234-1234-123456789abc','operation':operation}
        assert WpsNativeSessionCommand.model_validate(command).operation==operation
        for field,value in [('sheet','Selected'),('formula','=1'),('color',0),('handle',123),('range','C1')]:
            with pytest.raises(ValueError):WpsNativeSessionCommand.model_validate(command|{field:value})
