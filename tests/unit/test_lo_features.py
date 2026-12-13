"""Regression checks for LibreOffice routing, validation and rendered audits."""
from types import SimpleNamespace

import pytest
from PIL import Image

from office_mcp.adapters.lo_adapters import CalcAdapter, ImpressAdapter
from office_mcp.adapters.lo_features import calc_conditional_format, calc_pivot, impress_effects, impress_render
from office_mcp.capabilities import get_app_capabilities
from office_mcp.contracts import AppName, Suite, OfficeOperationError


@pytest.mark.parametrize("animation,shape_id", [("fade", None), ("appear", -1), ("fly_in", 2)])
def test_invalid_animation_does_not_change_transition(monkeypatch, animation, shape_id):
    monkeypatch.setitem(__import__('sys').modules, 'uno', SimpleNamespace())
    page = SimpleNamespace(getCount=lambda: 2, TransitionType=99)
    doc = SimpleNamespace(getDrawPages=lambda: SimpleNamespace(getCount=lambda: 1, getByIndex=lambda i: page))
    result = impress_effects(doc, dict(slide_id=1, transition='fade', entrance_animation=animation, shape_id=shape_id))
    assert result['error_code'] == 'INVALID_RANGE'
    assert page.TransitionType == 99


@pytest.mark.parametrize("value1,value2", [(None, '2'), ('1', None)])
def test_between_requires_both_bounds_before_mutation(monkeypatch, value1, value2):
    monkeypatch.setitem(__import__('sys').modules, 'uno', SimpleNamespace())
    assert calc_conditional_format(None, dict(rule_type='between', value1=value1, value2=value2))['error_code'] == 'INVALID_RANGE'


def test_audit_measures_actual_image_and_preserves_geometry(tmp_path):
    path = tmp_path / 'slide.png'
    Image.new('RGB', (320, 180), 'white').save(path)
    adapter = ImpressAdapter()
    adapter.bridge = SimpleNamespace(call=lambda *a, **kw: {'audited_count': 1, 'slides': [
        {'rendered_png': str(path), 'out_of_bounds_shapes': [2], 'overlapping_shapes': [[1, 2]]}]})
    result = adapter.audit_slide_visuals(SimpleNamespace(headed=False), 'impress:2003:test', output_dir=str(tmp_path))
    slide = result['slides'][0]
    assert slide['pixel_size'] == [320, 180]
    assert slide['mean_luminance'] == 255
    assert slide['low_contrast_warning'] is True
    assert slide['out_of_bounds_shapes'] == [2]


def test_new_mutation_blocks_unsafe_undo_but_listing_does_not():
    adapter = CalcAdapter()
    adapter.bridge = SimpleNamespace(call=lambda *a, **kw: {'ok': True})
    target = SimpleNamespace(target_id='calc', headed=False)
    adapter.manage_comments_and_changes(target, 'calc:2003:test', operation='list')
    assert not adapter._last_undo_region
    adapter.create_pivot_table(target, 'calc:2003:test')
    with pytest.raises(OfficeOperationError, match='reliable undo fingerprint'):
        adapter.undo_last(target, 'calc:2003:test')


@pytest.mark.parametrize('app,operations', [
    (AppName.CALC, ['manage_comments_and_changes', 'add_conditional_formatting', 'create_pivot_table']),
    (AppName.IMPRESS, ['set_slide_effects', 'audit_slide_visuals'])])
def test_capabilities_match_adapter_methods(app, operations):
    capabilities = get_app_capabilities(Suite.LIBREOFFICE, app)
    adapter = CalcAdapter if app == AppName.CALC else ImpressAdapter
    for operation in operations:
        assert operation in capabilities['supported_operations']
        assert operation not in capabilities['unsupported_operations']
        assert callable(getattr(adapter, operation))


def test_calc_pivot_rejects_active_record_changes():
    doc = SimpleNamespace(RecordChanges=True)
    res = calc_pivot(doc, dict(source_sheet='Sheet1', source_range='A1:B4', dest_sheet='PivotOut', dest_cell='A3', row_fields=['A'], data_field='B', agg_func='sum', table_name='T1'))
    assert res['error_code'] == 'USER_ACTION_REQUIRED'
