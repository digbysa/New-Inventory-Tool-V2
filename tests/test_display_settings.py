from pathlib import Path
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
NS = '{http://schemas.microsoft.com/winfx/2006/xaml/presentation}'
XNAME = '{http://schemas.microsoft.com/winfx/2006/xaml}Name'
SCRIPT = (ROOT / 'NewAssetTool.Wpf.matching.v14.ps1').read_text(encoding='utf-8-sig')


def test_settings_gear_is_at_right_of_toolbar_and_registered():
    root = ET.parse(ROOT / 'NewAssetTool.matching.v14.xaml').getroot()
    gear = next(e for e in root.iter() if e.get(XNAME) == 'SettingsButton')
    assert gear.get('Grid.Column') == '7'
    assert gear.get('HorizontalAlignment') == 'Right'
    assert 'Display settings' == gear.get('AutomationProperties.Name')
    assert "'SettingsButton'" in SCRIPT.split('$ui = Get-NamedControls', 1)[1].split('$ui.Window', 1)[0]
    assert '$ui.SettingsButton.Add_Click({ Show-DisplaySettings -Ui $ui })' in SCRIPT


def test_settings_dialog_xaml_has_scale_control_and_preview_save_cancel_reset():
    body = SCRIPT.split('function Show-DisplaySettings', 1)[1].split('function Update-SystemPageFit', 1)[0]
    markup = body.split("::Parse(@'", 1)[1].split("'@)", 1)[0]
    root = ET.fromstring(markup)
    slider = next(e for e in root.iter() if e.get(XNAME) == 'ScaleSlider')
    assert slider.get('Minimum') == '100'
    assert slider.get('Maximum') == '150'
    assert slider.get('IsSnapToTickEnabled') == 'True'
    assert any(e.get('IsCancel') == 'True' for e in root.iter(f'{NS}Button'))
    assert 'Set-SystemDisplayScale -Ui $sender.Tag.Ui' in body
    assert 'Save-DisplayScale -Percent' in body
    assert 'Set-SystemDisplayScale -Ui $Ui -Percent $previous' in body
    assert '$sender.Tag.Value = 100' in body


def test_associated_table_generated_headers_and_cells_follow_grid_font_size():
    root = ET.parse(ROOT / 'NewAssetTool.matching.v14.xaml').getroot()
    grid = next(e for e in root.iter() if e.get(XNAME) == 'AssociatedDevicesDataGrid')
    resources = grid.find(f'{NS}DataGrid.Resources')
    for target in ('{x:Type DataGridColumnHeader}', '{x:Type DataGridCell}'):
        style = next(e for e in resources if e.get('TargetType') == target)
        font = next(e for e in style if e.get('Property') == 'FontSize')
        assert 'Binding FontSize' in font.get('Value')
        assert 'AncestorType={x:Type DataGrid}' in font.get('Value')


def test_associated_table_scale_keeps_original_twelve_point_baseline():
    capture = SCRIPT.split('function Add-SystemDisplayEntries', 1)[1].split('function Set-SystemDisplayScale', 1)[0]
    table = capture.split('if ($Root -is [System.Windows.Controls.DataGrid])', 1)[1].split('[void]$script:SystemDisplayEntries.Add', 1)[0]
    assert '$entry.FontSize = 12' in table
