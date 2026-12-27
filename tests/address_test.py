import sys
from pathlib import Path
from unittest.mock import Mock

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from pygsheets import GridRange, InvalidArgumentValue, Worksheet


@pytest.fixture
def worksheet():
    return Worksheet(Mock(), {'properties': {
        'sheetId': 7, 'title': 'Data',
        'gridProperties': {'rowCount': 50, 'columnCount': 20},
    }})


def test_apply_format_skips_header(worksheet):
    worksheet.apply_format(['G:G', 'G2:G'], 'TEXT')
    requests = worksheet.client.sheet.batch_update.call_args[0][1]
    column = {'sheetId': 7, 'startColumnIndex': 6, 'endColumnIndex': 7}
    assert requests[0]['repeatCell']['range'] == column
    assert requests[1]['repeatCell']['range'] == dict(column, startRowIndex=1)


def test_get_values_preserves_start_row(worksheet):
    worksheet.client.get_range.return_value = [['data']]
    worksheet.get_values('D2', 'D')
    assert worksheet.client.get_range.call_args[0][1] == "'Data'!D2:D"


def test_setting_both_indexes_preserves_the_explicit_bound(worksheet):
    grange = GridRange.create('A:B', worksheet)
    grange.indexes = ('A5', 'B')
    assert grange.label == "'Data'!A5:B"
    assert grange.height == 46
    assert GridRange.create(grange.to_json(), worksheet) == grange


def test_open_ended_row(worksheet):
    grange = GridRange.create('C4:4', worksheet)
    assert grange.label == "'Data'!C4:4"
    assert grange.to_json() == {
        'sheetId': 7, 'startRowIndex': 3, 'endRowIndex': 4, 'startColumnIndex': 2,
    }
    assert grange.width == 18


def test_incompatible_axes_still_rejected(worksheet):
    with pytest.raises(InvalidArgumentValue):
        GridRange.create('A:1', worksheet)


def test_changing_one_endpoint_still_unbounds_the_axis(worksheet):
    grange = GridRange.create('A2:D4', worksheet)
    grange.end = 'D'
    assert grange.label == "'Data'!A:D"
