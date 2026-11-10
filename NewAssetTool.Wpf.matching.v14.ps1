[CmdletBinding()]
param(
    [string]$XamlPath = $(if ($PSScriptRoot) { Join-Path $PSScriptRoot 'NewAssetTool.matching.v14.xaml' } else { 'NewAssetTool.matching.v3.xaml' })
)

Set-StrictMode -Version 3
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms

function Show-StartupError {
    param(
        [Parameter(Mandatory=$true)]
        [System.Exception]$Exception,
        [string]$ScriptPath
    )
    $baseFolder = if ($ScriptPath) { Split-Path -Parent $ScriptPath } else { [Environment]::GetFolderPath('Desktop') }
    $logPath = Join-Path $baseFolder 'NewAssetTool.startup-error.log'
    $message = @"
NewAssetTool.Wpf.matching.v14.ps1 failed to start.

Error:
$($Exception.ToString())

Log file:
$logPath
"@
    try { $message | Set-Content -LiteralPath $logPath -Encoding UTF8 } catch {}
    try { [System.Windows.MessageBox]::Show($message, 'New Inventory Tool startup error') | Out-Null } catch { Write-Host $message }
}

try {
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
        throw "This WPF script must be run in STA mode."
    }

    function ConvertFrom-XamlFile {
        param([Parameter(Mandatory=$true)][string]$Path)
        if (-not (Test-Path -LiteralPath $Path)) { throw "XAML file not found: $Path" }
        $rawXaml = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
        $xml = [xml]$rawXaml
        $reader = New-Object System.Xml.XmlNodeReader $xml
        return [Windows.Markup.XamlReader]::Load($reader)
    }

    function Find-ControlByName {
        param(
            [Parameter(Mandatory=$true)][System.Object]$Root,
            [Parameter(Mandatory=$true)][string]$Name
        )

        if ($null -eq $Root) { return $null }

        if ($Root -is [System.Windows.FrameworkElement] -and $Root.Name -eq $Name) {
            return $Root
        }

        if ($Root -is [System.Windows.FrameworkElement]) {
            $named = $Root.FindName($Name)
            if ($null -ne $named) { return $named }
        }

        if ($Root -is [System.Windows.Controls.Control]) {
            $Root.ApplyTemplate()
            if ($Root.Template) {
                $templated = $Root.Template.FindName($Name, $Root)
                if ($null -ne $templated) { return $templated }
            }
        }

        foreach ($child in [System.Windows.LogicalTreeHelper]::GetChildren($Root)) {
            $found = Find-ControlByName -Root $child -Name $Name
            if ($null -ne $found) { return $found }
        }

        if ($Root -is [System.Windows.Media.Visual] -or $Root -is [System.Windows.Media.Media3D.Visual3D]) {
            $count = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root)
            for ($i = 0; $i -lt $count; $i++) {
                $found = Find-ControlByName -Root ([System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) -Name $Name
                if ($null -ne $found) { return $found }
            }
        }

        return $null
    }

    function Find-VisualChildByType {
        param(
            [Parameter(Mandatory=$true)][System.Object]$Root,
            [Parameter(Mandatory=$true)][Type]$Type
        )

        if ($null -eq $Root) { return $null }
        if ($Root -is $Type) { return $Root }
        if (-not ($Root -is [System.Windows.Media.Visual] -or $Root -is [System.Windows.Media.Media3D.Visual3D])) { return $null }

        $count = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root)
        for ($i = 0; $i -lt $count; $i++) {
            $found = Find-VisualChildByType -Root ([System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) -Type $Type
            if ($null -ne $found) { return $found }
        }
        return $null
    }

    function Get-NamedControls {
        param(
            [Parameter(Mandatory=$true)][System.Windows.Window]$Window,
            [Parameter(Mandatory=$true)][string[]]$Names
        )
        $controls = @{}
        foreach ($name in $Names) {
            $control = Find-ControlByName -Root $Window -Name $name
            if ($null -eq $control) { throw "Required control '$name' was not found in the XAML." }
            $controls[$name] = $control
        }
        return $controls
    }

    function New-Brush {
        param([Parameter(Mandatory=$true)][string]$Hex)
        $converter = New-Object System.Windows.Media.BrushConverter
        return $converter.ConvertFromString($Hex)
    }

    function Set-BadgeText {
        param([System.Windows.Controls.Border]$Border,[string]$Text)
        if ($Border.Child -is [System.Windows.Controls.TextBlock]) { $Border.Child.Text = $Text }
    }

    function Set-BadgeStyle {
        param([System.Windows.Controls.Border]$Border,[string]$BackgroundHex,[string]$ForegroundHex)
        $Border.Background = New-Brush $BackgroundHex
        if ($Border.Child -is [System.Windows.Controls.TextBlock]) { $Border.Child.Foreground = New-Brush $ForegroundHex }
    }

    function Set-StatusMessage {
        param([hashtable]$Ui,[ValidateSet('Ready','Found','NotFound','Saved','Pinging','PingComplete','Working','Warning')][string]$Mode,[string]$CustomText)
        # A Nearby batch ping owns the shared status badge until it completes.
        # Other UI events (including bubbled SelectionChanged events) must not
        # replace its progress with the normal Ready/Found message mid-run.
        if ($script:AppState -and
            ($script:AppState.PSObject.Properties.Name -contains 'NearbyPingInProgress') -and
            [bool]$script:AppState.NearbyPingInProgress -and
            $Mode -notin @('Pinging','PingComplete','Warning')) { return }
        switch ($Mode) {
            'Ready' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Ready - enter a device and click Query.' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D'
            }
            'Found' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Computer Found' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D'
            }
            'NotFound' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Computer Not Found' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#FCE3E5' -ForegroundHex '#BE123C'
            }
            'Saved' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Event Saved to File - Ready' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D'
            }
            'Pinging' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Pinging 0 of 0 devices' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#FEE7C3' -ForegroundHex '#B45309'
            }
            'PingComplete' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Ping Complete' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D'
            }
            'Working' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Working...' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#DCEEFF' -ForegroundHex '#0F5EA8'
            }
            'Warning' {
                Set-BadgeText -Border $Ui.StatusMessageBadge -Text $(if ($CustomText) { $CustomText } else { 'Warning' })
                Set-BadgeStyle -Border $Ui.StatusMessageBadge -BackgroundHex '#FEE7C3' -ForegroundHex '#B45309'
            }
        }
        $script:AppState.LastStatusMode = $Mode
    }



    function Set-WindowIconFromFile {
        param(
            [Parameter(Mandatory=$true)][System.Windows.Window]$Window,
            [Parameter(Mandatory=$true)][string]$ResolvedXamlPath
        )

        $iconPath = Join-Path (Split-Path -Parent $ResolvedXamlPath) 'icon.ico'
        if (-not (Test-Path -LiteralPath $iconPath)) { return }

        $iconUri = New-Object System.Uri($iconPath, [System.UriKind]::Absolute)
        $Window.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create($iconUri)
    }

    function New-CalendarWindowIcon {
        $group = New-Object System.Windows.Media.DrawingGroup
        $outline = New-Object System.Windows.Media.GeometryDrawing
        $outline.Brush = New-Brush '#FFFFFF'
        $outline.Pen = New-Object System.Windows.Media.Pen((New-Brush '#0F5EA8'), 1.4)
        $outline.Geometry = [System.Windows.Media.Geometry]::Parse('M 4,5 L 12,5 L 12,13 L 4,13 Z')
        $group.Children.Add($outline) | Out-Null

        $header = New-Object System.Windows.Media.GeometryDrawing
        $header.Brush = New-Brush '#0EA5E9'
        $header.Geometry = [System.Windows.Media.Geometry]::Parse('M 4,5 L 12,5 L 12,7.2 L 4,7.2 Z')
        $group.Children.Add($header) | Out-Null

        $rings = New-Object System.Windows.Media.GeometryDrawing
        $rings.Brush = New-Brush '#1F2A44'
        $rings.Geometry = [System.Windows.Media.Geometry]::Parse('M 5.5,3.5 L 5.5,6 M 10.5,3.5 L 10.5,6')
        $rings.Pen = New-Object System.Windows.Media.Pen((New-Brush '#1F2A44'), 1.2)
        $group.Children.Add($rings) | Out-Null

        $dots = New-Object System.Windows.Media.GeometryDrawing
        $dots.Brush = New-Brush '#16A34A'
        $dots.Geometry = [System.Windows.Media.Geometry]::Parse('M 5.5,8.4 L 6.8,8.4 L 6.8,9.7 L 5.5,9.7 Z M 8.8,8.4 L 10.1,8.4 L 10.1,9.7 L 8.8,9.7 Z M 5.5,10.7 L 6.8,10.7 L 6.8,12 L 5.5,12 Z M 8.8,10.7 L 10.1,10.7 L 10.1,12 L 8.8,12 Z')
        $group.Children.Add($dots) | Out-Null

        $image = New-Object System.Windows.Media.DrawingImage($group)
        $image.Freeze()
        return $image
    }

    function Set-RoundedButtonTemplate {
        param([System.Windows.Controls.Button]$Button,[double]$CornerRadius = 8)
        $template = New-Object System.Windows.Controls.ControlTemplate([System.Windows.Controls.Button])
        $border = New-Object System.Windows.FrameworkElementFactory([System.Windows.Controls.Border])
        $border.SetValue([System.Windows.Controls.Border]::BackgroundProperty, (New-Object System.Windows.TemplateBindingExtension([System.Windows.Controls.Button]::BackgroundProperty)))
        $border.SetValue([System.Windows.Controls.Border]::BorderBrushProperty, (New-Object System.Windows.TemplateBindingExtension([System.Windows.Controls.Button]::BorderBrushProperty)))
        $border.SetValue([System.Windows.Controls.Border]::BorderThicknessProperty, (New-Object System.Windows.TemplateBindingExtension([System.Windows.Controls.Button]::BorderThicknessProperty)))
        $border.SetValue([System.Windows.Controls.Border]::CornerRadiusProperty, (New-Object System.Windows.CornerRadius($CornerRadius)))
        $border.SetValue([System.Windows.Controls.Border]::PaddingProperty, (New-Object System.Windows.TemplateBindingExtension([System.Windows.Controls.Button]::PaddingProperty)))
        $presenter = New-Object System.Windows.FrameworkElementFactory([System.Windows.Controls.ContentPresenter])
        $presenter.SetValue([System.Windows.Controls.ContentPresenter]::HorizontalAlignmentProperty, [System.Windows.HorizontalAlignment]::Center)
        $presenter.SetValue([System.Windows.Controls.ContentPresenter]::VerticalAlignmentProperty, [System.Windows.VerticalAlignment]::Center)
        $border.AppendChild($presenter)
        $template.VisualTree = $border
        $Button.Template = $template
    }

    function Get-OutputFolder { param([string]$ResolvedXamlPath) Join-Path (Split-Path -Parent $ResolvedXamlPath) 'Output' }
    function Get-RoundingEventsPath { param([string]$ResolvedXamlPath) Join-Path (Get-OutputFolder -ResolvedXamlPath $ResolvedXamlPath) 'RoundingEvents.csv' }



    function Show-RoundingEventsFileEditor {
        param([hashtable]$Ui,[string]$ResolvedXamlPath)

        Ensure-OutputFolder -ResolvedXamlPath $ResolvedXamlPath
        $csvPath = Get-RoundingEventsPath -ResolvedXamlPath $ResolvedXamlPath
        $columns = @($script:RoundingEventColumns)
        $rows = @()
        if (Test-Path -LiteralPath $csvPath) {
            try {
                $imported = @(Import-Csv -LiteralPath $csvPath)
                $rows = $imported
            } catch {
                [System.Windows.MessageBox]::Show("Unable to open RoundingEvents.csv:`n$($_.Exception.Message)", 'File Editor') | Out-Null
                return
            }
        }

        $state = [pscustomobject]@{ IsDirty=$false; IsSaving=$false }
        $nearbyStatusOptions = @('-','Complete','Inaccessible - Asset not found','Inaccessible - In storage','Inaccessible - In use by Customer','Inaccessible - Laptop is not onsite','Inaccessible - Other','Inaccessible - Restricted area','Inaccessible - Room locked - Card Swipe','Inaccessible - Room locked - Key Lock','Inaccessible - Under renovation','Inaccessible - User working at home')
        $yesNoOptions = @('Yes','No')
        $yesNoColumns = @('CableMgmnOk','CableMgmtOK','CablingNeeded','LabelOK','CartOK','PeripheralsOK','Rounded','NearbyAdded')
        $maintenanceTypeOptions = @('Mobile Cart','General Rounding','Critical Clinical','Excluded')
        $table = New-Object System.Data.DataTable
        foreach ($column in $columns) { [void]$table.Columns.Add([string]$column, [string]) }
        foreach ($row in $rows) {
            $dataRow = $table.NewRow()
            foreach ($column in $columns) { $dataRow[$column] = if ($row.PSObject.Properties.Name -contains $column) { [string]$row.$column } else { '' } }
            [void]$table.Rows.Add($dataRow)
        }
        $table.AcceptChanges()
        $table.Add_ColumnChanged({ if (-not $state.IsSaving) { $state.IsDirty = $true } }.GetNewClosure())
        $table.Add_RowDeleted({ if (-not $state.IsSaving) { $state.IsDirty = $true } }.GetNewClosure())
        $table.Add_RowChanged({ if (-not $state.IsSaving) { $state.IsDirty = $true } }.GetNewClosure())

        $editor = New-Object System.Windows.Window
        $editor.Title = 'File Editor - RoundingEvents.csv'
        $editor.Width = 1200; $editor.Height = 720; $editor.MinWidth = 900; $editor.MinHeight = 520
        $editor.WindowStartupLocation = 'CenterOwner'; $editor.ResizeMode = 'CanResize'
        $editor.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#F3F5F7')
        if ($Ui.Window) { $editor.Owner = $Ui.Window }
        Set-WindowIconFromFile -Window $editor -ResolvedXamlPath $ResolvedXamlPath

        $root = New-Object System.Windows.Controls.Grid
        $root.Margin = New-Object System.Windows.Thickness(12)
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' }))
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='*' }))
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' }))

        $header = New-Object System.Windows.Controls.TextBlock
        $header.Text = "Editing: $csvPath"; $header.FontSize = 13; $header.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#374151'); $header.Margin = New-Object System.Windows.Thickness(0,0,0,8)
        [System.Windows.Controls.Grid]::SetRow($header, 0); $root.Children.Add($header) | Out-Null

        $grid = New-Object System.Windows.Controls.DataGrid
        $grid.AutoGenerateColumns = $false; $grid.CanUserAddRows = $false; $grid.CanUserDeleteRows = $false; $grid.IsReadOnly = $false
        $grid.SelectionMode = 'Extended'; $grid.SelectionUnit = 'FullRow'; $grid.GridLinesVisibility = 'All'; $grid.HeadersVisibility = 'All'; $grid.EnableColumnVirtualization = $true; $grid.EnableRowVirtualization = $true
        $grid.Background = [System.Windows.Media.Brushes]::White; $grid.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#D1D8E0')
        $blankBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#FCE3E5')
        foreach ($column in $columns) {
            # NearbyAdded remains part of the backing table and export schema, but
            # it is an internal event flag and should not be editable in this view.
            if ([string]$column -eq 'NearbyAdded') { continue }
            $binding = New-Object System.Windows.Data.Binding("[$column]"); $binding.Mode = 'TwoWay'; $binding.UpdateSourceTrigger = 'PropertyChanged'
            if ([string]$column -eq 'CheckStatus') {
                $comboColumn = New-Object System.Windows.Controls.DataGridComboBoxColumn
                $comboColumn.Header = $column
                $comboColumn.SortMemberPath = [string]$column
                $comboColumn.ItemsSource = $nearbyStatusOptions
                $comboColumn.SelectedItemBinding = $binding
                [void]$grid.Columns.Add($comboColumn)
                continue
            }
            if ($yesNoColumns -contains [string]$column) {
                $comboColumn = New-Object System.Windows.Controls.DataGridComboBoxColumn
                $comboColumn.Header = $column
                $comboColumn.SortMemberPath = [string]$column
                $comboColumn.ItemsSource = $yesNoOptions
                $comboColumn.SelectedItemBinding = $binding
                [void]$grid.Columns.Add($comboColumn)
                continue
            }
            if ([string]$column -eq 'MaintenanceType') {
                $comboColumn = New-Object System.Windows.Controls.DataGridComboBoxColumn
                $comboColumn.Header = $column
                $comboColumn.SortMemberPath = [string]$column
                $comboColumn.ItemsSource = $maintenanceTypeOptions
                $comboColumn.SelectedItemBinding = $binding
                [void]$grid.Columns.Add($comboColumn)
                continue
            }

            $textColumn = New-Object System.Windows.Controls.DataGridTextColumn
            $textColumn.Header = $column
            $textColumn.SortMemberPath = [string]$column
            $textColumn.Binding = $binding
            $elementStyle = New-Object System.Windows.Style([System.Windows.Controls.TextBlock])
            $elementStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBlock]::PaddingProperty, (New-Object System.Windows.Thickness(4,2,4,2)))))
            $editingStyle = New-Object System.Windows.Style([System.Windows.Controls.TextBox])
            $editingStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBox]::PaddingProperty, (New-Object System.Windows.Thickness(4,2,4,2)))))
            if ([string]$column -ne 'Comments') {
                $trigger = New-Object System.Windows.DataTrigger; $trigger.Binding = (New-Object System.Windows.Data.Binding("[$column]")); $trigger.Value = ''
                $trigger.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBlock]::BackgroundProperty, $blankBrush)))
                $elementStyle.Triggers.Add($trigger)
                $editTrigger = New-Object System.Windows.DataTrigger; $editTrigger.Binding = (New-Object System.Windows.Data.Binding("[$column]")); $editTrigger.Value = ''
                $editTrigger.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBox]::BackgroundProperty, $blankBrush)))
                $editingStyle.Triggers.Add($editTrigger)
            }
            $textColumn.ElementStyle = $elementStyle; $textColumn.EditingElementStyle = $editingStyle
            [void]$grid.Columns.Add($textColumn)
        }
        $deleteColumn = New-Object System.Windows.Controls.DataGridTemplateColumn; $deleteColumn.Header = '' ; $deleteColumn.Width = 44
        $factory = New-Object System.Windows.FrameworkElementFactory([System.Windows.Controls.Button])
        $factory.SetValue([System.Windows.Controls.Button]::ContentProperty, 'X')
        $factory.SetValue([System.Windows.Controls.Button]::ToolTipProperty, 'Delete row')
        $factory.SetValue([System.Windows.Controls.Button]::ForegroundProperty, [System.Windows.Media.BrushConverter]::new().ConvertFromString('#DC2626'))
        $factory.SetValue([System.Windows.Controls.Button]::BackgroundProperty, [System.Windows.Media.Brushes]::Transparent)
        $factory.SetValue([System.Windows.Controls.Button]::BorderBrushProperty, [System.Windows.Media.Brushes]::Transparent)
        $factory.SetValue([System.Windows.Controls.Button]::FontWeightProperty, [System.Windows.FontWeights]::Bold)
        $factory.SetValue([System.Windows.Controls.Button]::TagProperty, $state)
        $factory.AddHandler([System.Windows.Controls.Button]::ClickEvent, [System.Windows.RoutedEventHandler]{ param($sender,$e)
            $view = $sender.DataContext
            $editorState = $sender.Tag
            if (-not $view) { return }
            $answer = [System.Windows.MessageBox]::Show('Delete this row from RoundingEvents.csv when you save?', 'Confirm Delete', [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
            if ($answer -eq [System.Windows.MessageBoxResult]::Yes) {
                $view.Row.Delete()
                if ($editorState) { $editorState.IsDirty = $true }
            }
        }.GetNewClosure())
        $template = New-Object System.Windows.DataTemplate; $template.VisualTree = $factory; $deleteColumn.CellTemplate = $template
        [void]$grid.Columns.Add($deleteColumn)
        $grid.ItemsSource = $table.DefaultView

        # Match the Nearby table's multi-row context-menu behavior. Right-clicking
        # an already selected row keeps the full selection; right-clicking a new
        # row makes that row the selection before opening the menu.
        $deleteSelectedRows = {
            $selectedRows = @($grid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] })
            if ($selectedRows.Count -eq 0) { return }
            $rowLabel = if ($selectedRows.Count -eq 1) { 'this row' } else { "these $($selectedRows.Count) rows" }
            $answer = [System.Windows.MessageBox]::Show("Delete $rowLabel from RoundingEvents.csv when you save?", 'Confirm Delete', [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
            if ($answer -ne [System.Windows.MessageBoxResult]::Yes) { return }
            foreach ($selectedRow in $selectedRows) { $selectedRow.Row.Delete() }
            $state.IsDirty = $true
        }.GetNewClosure()
        $deleteMenu = New-Object System.Windows.Controls.ContextMenu
        $deleteSelectedItem = New-Object System.Windows.Controls.MenuItem -Property @{ Header='Delete selected row(s)' }
        $deleteSelectedItem.Add_Click({ & $deleteSelectedRows }.GetNewClosure())
        [void]$deleteMenu.Items.Add($deleteSelectedItem)
        $grid.ContextMenu = $deleteMenu
        $grid.Add_PreviewMouseRightButtonDown({
            param($sender,$e)
            $source = $e.OriginalSource -as [System.Windows.DependencyObject]
            while ($source -and -not ($source -is [System.Windows.Controls.DataGridRow])) {
                try { $source = [System.Windows.Media.VisualTreeHelper]::GetParent($source) } catch { $source = $null }
            }
            if (-not $source) { return }
            $clickedRow = $source.Item
            if (-not $sender.SelectedItems.Contains($clickedRow)) {
                $sender.SelectedItems.Clear()
                [void]$sender.SelectedItems.Add($clickedRow)
            }
            $sender.CurrentItem = $clickedRow
        })

        # WPF does not promote precision-touchpad WM_MOUSEHWHEEL input to a
        # routed event. Bridge it to this grid's ScrollViewer, and retain Shift +
        # vertical-wheel horizontal scrolling for conventional mouse hardware.
        $editor.Add_SourceInitialized({
            $source = [System.Windows.Interop.HwndSource]::FromVisual($editor)
            if (-not $source) { return }
            $editorHorizontalWheelHook = [System.Windows.Interop.HwndSourceHook]{
                param($hwnd, $msg, $wParam, $lParam, [ref]$handled)
                if ($msg -ne 0x020E -or -not $grid.IsMouseOver) { return [IntPtr]::Zero }
                $scrollViewer = Find-VisualChildByType -Root $grid -Type ([System.Windows.Controls.ScrollViewer])
                if (-not $scrollViewer) { return [IntPtr]::Zero }
                $delta = ([int64]$wParam -shr 16) -band 0xFFFF
                if ($delta -ge 0x8000) { $delta -= 0x10000 }
                if ($delta -gt 0) { $scrollViewer.LineRight() } else { $scrollViewer.LineLeft() }
                $handled.Value = $true
                return [IntPtr]::Zero
            }.GetNewClosure()
            $source.AddHook($editorHorizontalWheelHook)
        }.GetNewClosure())
        $editorWheelHandler = [System.Windows.Input.MouseWheelEventHandler]{
            param($sender,$e)
            if (([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -eq 0) { return }
            $scrollViewer = Find-VisualChildByType -Root $grid -Type ([System.Windows.Controls.ScrollViewer])
            if (-not $scrollViewer) { return }
            if ($e.Delta -lt 0) { $scrollViewer.LineRight() } else { $scrollViewer.LineLeft() }
            $e.Handled = $true
        }.GetNewClosure()
        $grid.AddHandler([System.Windows.UIElement]::PreviewMouseWheelEvent, $editorWheelHandler, $true)
        [System.Windows.Controls.Grid]::SetRow($grid, 1); $root.Children.Add($grid) | Out-Null

        $buttons = New-Object System.Windows.Controls.StackPanel; $buttons.Orientation = 'Horizontal'; $buttons.HorizontalAlignment = 'Right'; $buttons.Margin = New-Object System.Windows.Thickness(0,10,0,0)
        $save = New-Object System.Windows.Controls.Button; $save.Content = 'Save & Close'; $save.MinWidth = 128; $save.Height = 32
        $save.Foreground = [System.Windows.Media.Brushes]::White; $save.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#16A34A'); $save.BorderBrush = $save.Background; $save.FontWeight = 'SemiBold'; $save.Padding = New-Object System.Windows.Thickness(12,6,12,6); Set-RoundedButtonTemplate -Button $save -CornerRadius 8
        $saveAction = {
            $grid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null; $grid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null
            $state.IsSaving = $true
            try {
                $outRows = @($table.Select('', '', [System.Data.DataViewRowState]::CurrentRows) | ForEach-Object { $obj=[ordered]@{}; foreach($c in $columns){ $obj[$c] = [string]$_[$c] }; [pscustomobject]$obj })
                if ($outRows.Count -gt 0) { $outRows | Export-Csv -LiteralPath $csvPath -NoTypeInformation } else { ($columns | ForEach-Object { '"' + ($_ -replace '"','""') + '"' }) -join ',' | Set-Content -LiteralPath $csvPath -Encoding UTF8 }
                $table.AcceptChanges(); $state.IsDirty = $false; Set-StatusMessage -Ui $Ui -Mode 'Saved' -CustomText 'File Saved'
                if ($script:RoundingPlan) { Update-RoundingPlanBadges -Ui $Ui -ResolvedXamlPath $ResolvedXamlPath -Plan $script:RoundingPlan }
                Load-NearbyRoundingEvents -ResolvedXamlPath $ResolvedXamlPath
                if ($script:AppState -and $script:AppState.Inventory -and $Ui.NearbyDataGrid) {
                    Update-NearbyRows -Ui $Ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $ResolvedXamlPath
                }
            } finally { $state.IsSaving = $false }
            return $true
        }.GetNewClosure()
        $save.Add_Click({ if (& $saveAction) { $editor.Close() } }.GetNewClosure())
        $buttons.Children.Add($save) | Out-Null
        [System.Windows.Controls.Grid]::SetRow($buttons, 2); $root.Children.Add($buttons) | Out-Null
        $editor.Content = $root
        $editor.Add_Closing({ param($sender,$e)
            if (-not $state.IsDirty) { return }
            $choice = [System.Windows.MessageBox]::Show('Save changes before closing the File Editor?', 'Unsaved Changes', [System.Windows.MessageBoxButton]::YesNoCancel, [System.Windows.MessageBoxImage]::Question)
            if ($choice -eq [System.Windows.MessageBoxResult]::Cancel) { $e.Cancel = $true; return }
            if ($choice -eq [System.Windows.MessageBoxResult]::Yes) { if (-not (& $saveAction)) { $e.Cancel = $true } }
        }.GetNewClosure())
        $editor.Show() | Out-Null
    }

    function Test-RoundingEventMarkedRounded {
        param([object]$Row)
        if (-not $Row -or -not ($Row.PSObject.Properties.Name -contains 'Rounded')) { return $false }
        $rounded = ([string]$Row.Rounded).Trim()
        return $rounded -match '^(?i)(Yes|True|1|Rounded)$'
    }

    function Test-RoundingEventAddedNearby {
        param([object]$Row)
        if (-not $Row -or -not ($Row.PSObject.Properties.Name -contains 'NearbyAdded')) { return $false }
        return ([string]$Row.NearbyAdded).Trim() -match '^(?i)Yes$'
    }

    function Get-RoundingPlanDateKeys {
        $keys = @{}
        if ($script:RoundingPlan -and $script:RoundingPlan.Dates) {
            foreach ($date in @($script:RoundingPlan.Dates)) { $keys[$date.Date.ToString('yyyy-MM-dd')] = $true }
        }
        if ($keys.Count -eq 0) { $keys[(Get-Date).Date.ToString('yyyy-MM-dd')] = $true }
        return $keys
    }

    function Load-NearbyRoundingEvents {
        param([string]$ResolvedXamlPath)
        if (-not $script:AppState) { return }
        Ensure-NearbyState
        $script:AppState.NearbyRoundedTodayAssetTags.Clear()
        $script:AppState.NearbyRoundedEventsByAsset.Clear()
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyLastRoundedEventsByAsset') -or -not $script:AppState.NearbyLastRoundedEventsByAsset) {
            $script:AppState | Add-Member -NotePropertyName NearbyLastRoundedEventsByAsset -NotePropertyValue (New-Object 'System.Collections.Generic.Dictionary[string,object]') -Force
        }
        $script:AppState.NearbyLastRoundedEventsByAsset.Clear()
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyRoundedWeekEventsByAsset') -or -not $script:AppState.NearbyRoundedWeekEventsByAsset) {
            $script:AppState | Add-Member -NotePropertyName NearbyRoundedWeekEventsByAsset -NotePropertyValue (New-Object 'System.Collections.Generic.Dictionary[string,object]') -Force
        }
        $script:AppState.NearbyRoundedWeekEventsByAsset.Clear()
        $path = Get-RoundingEventsPath -ResolvedXamlPath $ResolvedXamlPath
        if (-not (Test-Path -LiteralPath $path)) { return }
        $today = (Get-Date).Date
        $weekDateKeys = Get-RoundingPlanDateKeys
        $events = @()
        try { $events = @(Import-Csv -LiteralPath $path -ErrorAction Stop) } catch { return }
        foreach ($row in $events) {
            $assetKey = [string]$row.AssetTag
            if ([string]::IsNullOrWhiteSpace($assetKey)) { continue }
            $assetKey = $assetKey.Trim().ToUpperInvariant()
            $dt = [DateTime]::MinValue
            if (-not [DateTime]::TryParse([string]$row.Timestamp, [ref]$dt)) { continue }
            $event = [pscustomobject]@{ Timestamp=$dt; Row=$row }
            # A Nearby save represents a completed round for the Nearby view even
            # though Rounded remains No until the external processor handles it.
            # Use either signal when calculating the displayed last-round date and
            # today's row styling, and keep the newest event for repeated devices.
            $countsAsNearbyRound = (Test-RoundingEventMarkedRounded -Row $row) -or (Test-RoundingEventAddedNearby -Row $row)
            if ($countsAsNearbyRound) {
                $roundedExisting = $null
                if ($script:AppState.NearbyLastRoundedEventsByAsset.ContainsKey($assetKey)) { $roundedExisting = $script:AppState.NearbyLastRoundedEventsByAsset[$assetKey] }
                if (-not $roundedExisting -or $dt -gt $roundedExisting.Timestamp) { $script:AppState.NearbyLastRoundedEventsByAsset[$assetKey] = $event }
                if ($dt.Date -eq $today) { [void]$script:AppState.NearbyRoundedTodayAssetTags.Add($assetKey) }
            }
            if (-not (Test-RoundingEventAddedNearby -Row $row)) { continue }
            $existing = $null
            if ($script:AppState.NearbyRoundedEventsByAsset.ContainsKey($assetKey)) { $existing = $script:AppState.NearbyRoundedEventsByAsset[$assetKey] }
            if (-not $existing -or $dt -gt $existing.Timestamp) { $script:AppState.NearbyRoundedEventsByAsset[$assetKey] = $event }
            if ($weekDateKeys.ContainsKey($dt.Date.ToString('yyyy-MM-dd'))) {
                $weekExisting = $null
                if ($script:AppState.NearbyRoundedWeekEventsByAsset.ContainsKey($assetKey)) { $weekExisting = $script:AppState.NearbyRoundedWeekEventsByAsset[$assetKey] }
                if (-not $weekExisting -or $dt -gt $weekExisting.Timestamp) { $script:AppState.NearbyRoundedWeekEventsByAsset[$assetKey] = $event }
            }
        }
    }

    function Get-NearbyQualifyingRoundedEvent {
        param([string]$AssetKey,[bool]$IsCriticalClinical)
        if ([string]::IsNullOrWhiteSpace($AssetKey) -or -not $script:AppState) { return $null }
        $key = $AssetKey.Trim().ToUpperInvariant()
        if ($IsCriticalClinical) {
            if ($script:AppState.NearbyRoundedEventsByAsset -and $script:AppState.NearbyRoundedEventsByAsset.ContainsKey($key)) {
                $event = $script:AppState.NearbyRoundedEventsByAsset[$key]
                if ($event -and $event.Timestamp.Date -eq (Get-Date).Date -and (Test-RoundingEventAddedNearby -Row $event.Row)) { return $event }
            }
            return $null
        }
        if ($script:AppState.NearbyRoundedWeekEventsByAsset -and $script:AppState.NearbyRoundedWeekEventsByAsset.ContainsKey($key)) {
            $event = $script:AppState.NearbyRoundedWeekEventsByAsset[$key]
            if ($event -and (Test-RoundingEventAddedNearby -Row $event.Row)) { return $event }
        }
        return $null
    }

    function Get-RoundingPlanPath { param([string]$ResolvedXamlPath) Join-Path (Get-OutputFolder -ResolvedXamlPath $ResolvedXamlPath) 'RoundingPlan.json' }

    function Read-RoundingPlan {
        param([string]$ResolvedXamlPath)
        $path = Get-RoundingPlanPath -ResolvedXamlPath $ResolvedXamlPath
        if (-not (Test-Path -LiteralPath $path)) { return $null }
        try {
            $plan = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
            $dates = @($plan.Dates | ForEach-Object { [DateTime]::ParseExact([string]$_, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture).Date })
            if ($dates.Count -eq 0) { return $null }
            return [pscustomobject]@{ Dates=($dates | Sort-Object); DailyTarget=30 }
        } catch { return $null }
    }

    function Save-RoundingPlan {
        param([string]$ResolvedXamlPath,[DateTime[]]$Dates)
        Ensure-OutputFolder -ResolvedXamlPath $ResolvedXamlPath
        $path = Get-RoundingPlanPath -ResolvedXamlPath $ResolvedXamlPath
        [pscustomobject]@{ Dates=@($Dates | Sort-Object | ForEach-Object { $_.ToString('yyyy-MM-dd') }); DailyTarget=30 } |
            ConvertTo-Json | Set-Content -LiteralPath $path -Encoding UTF8
    }

    function Show-RoundingPlanDialog {
        param([System.Windows.Window]$Owner,[DateTime[]]$SelectedDates)
        $dialog = New-Object System.Windows.Window
        $dialog.Title = 'Choose rounding days'
        $dialog.Width = 660; $dialog.Height = 440; $dialog.WindowStartupLocation = 'CenterOwner'; $dialog.ResizeMode = 'NoResize'
        $dialog.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#F3F5F7')
        $dialog.Icon = New-CalendarWindowIcon
        if ($Owner) { $dialog.Owner = $Owner }

        $root = New-Object System.Windows.Controls.Grid
        $root.Margin = New-Object System.Windows.Thickness(16)
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' }))
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='*' }))
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' }))
        $text = New-Object System.Windows.Controls.TextBlock
        $text.Text = 'Select each day you plan to round devices for this work period. Target is 30 devices per selected day.'
        $text.TextWrapping = 'Wrap'; $text.Margin = New-Object System.Windows.Thickness(0,0,0,14)
        $text.FontSize = 13
        [System.Windows.Controls.Grid]::SetRow($text, 0); $root.Children.Add($text) | Out-Null

        $content = New-Object System.Windows.Controls.Grid
        $content.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='360' }))
        $content.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='18' }))
        $content.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='*' }))
        [System.Windows.Controls.Grid]::SetRow($content, 1); $root.Children.Add($content) | Out-Null

        $calendarHost = New-Object System.Windows.Controls.Border
        $calendarHost.Background = [System.Windows.Media.Brushes]::White
        $calendarHost.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#D1D8E0')
        $calendarHost.BorderThickness = New-Object System.Windows.Thickness(1)
        $calendarHost.CornerRadius = New-Object System.Windows.CornerRadius(4)
        $calendarHost.Padding = New-Object System.Windows.Thickness(14)
        $calendarHost.HorizontalAlignment = 'Left'; $calendarHost.VerticalAlignment = 'Top'
        $calendar = New-Object System.Windows.Controls.Calendar
        $calendar.SelectionMode = 'MultipleRange'; $calendar.DisplayDate = Get-Date
        $calendar.LayoutTransform = New-Object System.Windows.Media.ScaleTransform(1.42, 1.42)
        foreach ($d in @($SelectedDates)) { if ($d) { $calendar.SelectedDates.Add($d.Date) } }
        $calendarHost.Child = $calendar
        [System.Windows.Controls.Grid]::SetColumn($calendarHost, 0); $content.Children.Add($calendarHost) | Out-Null

        $summary = New-Object System.Windows.Controls.Border
        $summary.Background = [System.Windows.Media.Brushes]::White
        $summary.BorderBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#D1D8E0')
        $summary.BorderThickness = New-Object System.Windows.Thickness(1)
        $summary.CornerRadius = New-Object System.Windows.CornerRadius(4)
        $summary.Padding = New-Object System.Windows.Thickness(16)
        $summary.VerticalAlignment = 'Top'
        $summaryPanel = New-Object System.Windows.Controls.StackPanel
        $summaryTitle = New-Object System.Windows.Controls.TextBlock
        $summaryTitle.Text = 'Adjusting Targets'; $summaryTitle.FontSize = 14; $summaryTitle.FontWeight = 'SemiBold'; $summaryTitle.Margin = New-Object System.Windows.Thickness(0,0,0,14)
        $daysText = New-Object System.Windows.Controls.TextBlock
        $daysText.FontSize = 13; $daysText.Margin = New-Object System.Windows.Thickness(0,0,0,10)
        $devicesText = New-Object System.Windows.Controls.TextBlock
        $devicesText.FontSize = 13; $devicesText.TextWrapping = 'Wrap'
        $summaryPanel.Children.Add($summaryTitle) | Out-Null; $summaryPanel.Children.Add($daysText) | Out-Null; $summaryPanel.Children.Add($devicesText) | Out-Null
        $summary.Child = $summaryPanel
        [System.Windows.Controls.Grid]::SetColumn($summary, 2); $content.Children.Add($summary) | Out-Null

        $updateTargets = { $days = $calendar.SelectedDates.Count; $daysText.Text = "Days selected: $days"; $devicesText.Text = "Devices needed to round: $($days * 30)" }
        $calendar.Add_SelectedDatesChanged($updateTargets); & $updateTargets

        $buttons = New-Object System.Windows.Controls.StackPanel
        $buttons.Orientation = 'Horizontal'; $buttons.HorizontalAlignment = 'Right'; $buttons.Margin = New-Object System.Windows.Thickness(0,14,0,0)
        $ok = New-Object System.Windows.Controls.Button; $ok.Content = 'Save'; $ok.MinWidth = 104; $ok.Height = 32; $ok.Margin = New-Object System.Windows.Thickness(0,0,8,0)
        $ok.Foreground = [System.Windows.Media.Brushes]::White; $ok.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#16A34A'); $ok.BorderBrush = $ok.Background; $ok.FontWeight = 'SemiBold'; $ok.FontSize = 11; $ok.Padding = New-Object System.Windows.Thickness(12,6,12,6); Set-RoundedButtonTemplate -Button $ok -CornerRadius 8
        $cancel = New-Object System.Windows.Controls.Button; $cancel.Content = 'Cancel'; $cancel.MinWidth = 104; $cancel.Height = 32
        $cancel.Foreground = [System.Windows.Media.Brushes]::White; $cancel.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#1F2A44'); $cancel.BorderBrush = $cancel.Background; $cancel.FontWeight = 'SemiBold'; $cancel.FontSize = 11; $cancel.Padding = New-Object System.Windows.Thickness(12,6,12,6); Set-RoundedButtonTemplate -Button $cancel -CornerRadius 8
        $ok.Add_Click({ if ($calendar.SelectedDates.Count -eq 0) { [System.Windows.MessageBox]::Show('Choose at least one rounding day.', 'Rounding days') | Out-Null; return }; $dialog.DialogResult = $true })
        $cancel.Add_Click({ $dialog.DialogResult = $false })
        $buttons.Children.Add($ok) | Out-Null; $buttons.Children.Add($cancel) | Out-Null
        [System.Windows.Controls.Grid]::SetRow($buttons, 2); $root.Children.Add($buttons) | Out-Null
        $dialog.Content = $root
        if ($dialog.ShowDialog()) { return @($calendar.SelectedDates | ForEach-Object { $_.Date } | Sort-Object) }
        return $null
    }

    function Get-RoundingEventCounts {
        param([string]$ResolvedXamlPath,[DateTime[]]$Dates)
        $today = (Get-Date).Date
        $selected = @{}
        foreach ($d in @($Dates)) { $selected[$d.ToString('yyyy-MM-dd')] = $true }
        $todayCount = 0; $weekCount = 0
        $path = Get-RoundingEventsPath -ResolvedXamlPath $ResolvedXamlPath
        if (Test-Path -LiteralPath $path) {
            foreach ($row in @(Import-Csv -LiteralPath $path)) {
                $dt = [DateTime]::MinValue
                if ([DateTime]::TryParse([string]$row.Timestamp, [ref]$dt)) {
                    $key = $dt.Date.ToString('yyyy-MM-dd')
                    if ($selected.ContainsKey($key)) { $weekCount++ }
                    if ($dt.Date -eq $today) { $todayCount++ }
                }
            }
        }
        return [pscustomobject]@{ Today=$todayCount; Week=$weekCount }
    }

    function Get-RemainingRoundingDays {
        param([DateTime[]]$Dates,[DateTime]$Today)
        return @($Dates | Where-Object { $_.Date -ge $Today.Date }).Count
    }

    function Get-TodayRoundingTarget {
        param([int]$WeekRemaining,[int]$RemainingDays)
        if ($WeekRemaining -le 0 -or $RemainingDays -le 0) { return 0 }
        return [int][Math]::Ceiling($WeekRemaining / [double]$RemainingDays)
    }

    function Update-RoundingPlanBadges {
        param([hashtable]$Ui,[string]$ResolvedXamlPath,[pscustomobject]$Plan)
        $days = @($Plan.Dates)
        $today = (Get-Date).Date
        $dailyTarget = 30
        $weekTarget = $dailyTarget * $days.Count
        $counts = Get-RoundingEventCounts -ResolvedXamlPath $ResolvedXamlPath -Dates $days
        $weekRemaining = [Math]::Max(0, $weekTarget - $counts.Week)
        $remainingDays = Get-RemainingRoundingDays -Dates $days -Today $today
        $todayTarget = Get-TodayRoundingTarget -WeekRemaining $weekRemaining -RemainingDays $remainingDays
        Set-ControlText -Control $Ui.DaysPerWeekBadgeText -Value "Days/week $($days.Count)"
        Set-ControlText -Control $Ui.TodayBadgeText -Value "Today $($counts.Today) / $todayTarget"
        Set-ControlText -Control $Ui.ThisWeekBadgeText -Value "This week $($counts.Week) / $weekTarget"
        Set-ControlText -Control $Ui.RemainingPerDayBadgeText -Value "Week remaining $weekRemaining"

        if ($counts.Today -gt 75) { Set-BadgeStyle -Border $Ui.TodayBadge -BackgroundHex '#FCE3E5' -ForegroundHex '#BE123C' }
        else { Set-BadgeStyle -Border $Ui.TodayBadge -BackgroundHex '#FEE7C3' -ForegroundHex '#B45309' }

        if ($counts.Week -ge 150) { Set-BadgeStyle -Border $Ui.ThisWeekBadge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D' }
        else { Set-BadgeStyle -Border $Ui.ThisWeekBadge -BackgroundHex '#FEE7C3' -ForegroundHex '#B45309' }

        if ($todayTarget -le 35) { Set-BadgeStyle -Border $Ui.RemainingPerDayBadge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D' }
        elseif ($todayTarget -le 75) { Set-BadgeStyle -Border $Ui.RemainingPerDayBadge -BackgroundHex '#FEE7C3' -ForegroundHex '#B45309' }
        else { Set-BadgeStyle -Border $Ui.RemainingPerDayBadge -BackgroundHex '#FCE3E5' -ForegroundHex '#BE123C' }
    }

    function Ensure-RoundingPlan {
        param([hashtable]$Ui,[System.Windows.Window]$Window,[string]$ResolvedXamlPath,[bool]$Force)
        $plan = Read-RoundingPlan -ResolvedXamlPath $ResolvedXamlPath
        $today = (Get-Date).Date
        $needsPrompt = $Force -or -not $plan -or $today -lt @($plan.Dates)[0].Date -or $today -gt @($plan.Dates)[@($plan.Dates).Count - 1].Date
        if ($needsPrompt) {
            $existing = if ($plan) { @($plan.Dates) } else { @($today) }
            $chosen = Show-RoundingPlanDialog -Owner $Window -SelectedDates $existing
            if ($chosen) { Save-RoundingPlan -ResolvedXamlPath $ResolvedXamlPath -Dates $chosen; $plan = Read-RoundingPlan -ResolvedXamlPath $ResolvedXamlPath }
        }
        if (-not $plan) { $plan = [pscustomobject]@{ Dates=@($today); DailyTarget=30 } }
        $script:RoundingPlan = $plan
        Update-RoundingPlanBadges -Ui $Ui -ResolvedXamlPath $ResolvedXamlPath -Plan $plan
    }
    function Get-CmdbUpdatesPath { param([string]$ResolvedXamlPath) Join-Path (Get-OutputFolder -ResolvedXamlPath $ResolvedXamlPath) 'CMDBUpdates.csv' }
    function Get-RoundingMapPath { param([string]$ResolvedXamlPath) Join-Path (Split-Path -Parent $ResolvedXamlPath) 'Data/Rounding.csv' }

    function Ensure-OutputFolder {
        param([string]$ResolvedXamlPath)
        $folder = Get-OutputFolder -ResolvedXamlPath $ResolvedXamlPath
        if (-not (Test-Path -LiteralPath $folder)) { $null = New-Item -ItemType Directory -Path $folder -Force }
    }

    function Add-CsvRow {
        param([string]$Path,[psobject]$Row)
        if (Test-Path -LiteralPath $Path) { $Row | Export-Csv -LiteralPath $Path -NoTypeInformation -Append }
        else { $Row | Export-Csv -LiteralPath $Path -NoTypeInformation }
    }

    $script:RoundingEventColumns = @(
        'Timestamp','AssetTag','Name','Serial','City','Location','Building','Floor','Room',
        'CheckStatus','RoundingMinutes','CableMgmtOK','CablingNeeded','LabelOK','CartOK',
        'PeripheralsOK','MaintenanceType','Department','RoundingUrl','Comments','Rounded','NearbyAdded'
    )

    function Convert-ToRoundingEventRecord {
        param([psobject]$Row)
        $record = [ordered]@{}
        foreach ($column in $script:RoundingEventColumns) {
            $value = ''
            if ($Row -and ($Row.PSObject.Properties.Name -contains $column)) { $value = $Row.$column }
            if ($column -eq 'NearbyAdded') {
                $value = if (([string]$value).Trim() -match '^(?i)Yes$') { 'Yes' } else { 'No' }
            }
            $record[$column] = $value
        }
        return [pscustomobject]$record
    }

    function Add-RoundingCsvRow {
        param([string]$Path,[psobject]$Row)
        $rows = @()
        if (Test-Path -LiteralPath $Path) {
            try { $rows = @(Import-Csv -LiteralPath $Path) } catch { $rows = @() }
        }
        $rows += $Row
        $rows | ForEach-Object { Convert-ToRoundingEventRecord -Row $_ } | Export-Csv -LiteralPath $Path -NoTypeInformation
    }

    function Set-RowFieldValue {
        param([object]$Row,[string]$Name,[object]$Value)
        if (-not $Row -or [string]::IsNullOrWhiteSpace($Name)) { return }
        if ($Row.PSObject.Properties.Name -contains $Name) { $Row.$Name = $Value }
        else { $Row | Add-Member -NotePropertyName $Name -NotePropertyValue $Value -Force }
    }

    function Set-DisplayText {
        param([hashtable]$Ui,[string]$BaseName,[string]$Value)
        $display = $Ui["${BaseName}Display"]
        if ($display) { Set-ControlText -Control $display -Value $Value }
        $textbox = $Ui["${BaseName}TextBox"]
        if ($textbox) { Set-ControlText -Control $textbox -Value $Value }
    }

    function Show-CopiedClipboardToast {
        param([object]$Control)
        if (-not $Control) { return }

        $toastText = New-Object System.Windows.Controls.TextBlock
        $toastText.Text = 'Copied to clipboard'
        $toastText.Foreground = [System.Windows.Media.Brushes]::White
        $toastText.FontSize = 12
        $toastText.FontWeight = [System.Windows.FontWeights]::SemiBold
        $toastText.Margin = New-Object System.Windows.Thickness(10,5,10,5)
        $toastText.IsHitTestVisible = $false

        $toastBorder = New-Object System.Windows.Controls.Border
        $toastBorder.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.Color]::FromArgb(235, 31, 42, 68))
        $toastBorder.CornerRadius = New-Object System.Windows.CornerRadius(4)
        $toastBorder.Child = $toastText
        $toastBorder.IsHitTestVisible = $false

        $popup = New-Object System.Windows.Controls.Primitives.Popup
        $popup.AllowsTransparency = $true
        $popup.Child = $toastBorder
        $popup.HorizontalOffset = 14
        $popup.VerticalOffset = 16
        $popup.Placement = [System.Windows.Controls.Primitives.PlacementMode]::MousePoint
        $popup.PlacementTarget = $Control
        $popup.IsOpen = $true

        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(1500)
        $timer.Tag = $popup
        $timer.Add_Tick({
            param($sender,$eventArgs)
            $sender.Stop()
            if ($sender.Tag) { $sender.Tag.IsOpen = $false }
        })
        $timer.Start()
    }

    function Copy-SummaryValueToClipboard {
        param([hashtable]$Ui,[object]$Control,[string]$FieldName)
        if (-not $Control) { return }
        $value = ''
        try { $value = [string]$Control.Text } catch {}
        if ([string]::IsNullOrWhiteSpace($value)) { return }
        try {
            [System.Windows.Clipboard]::SetText($value.Trim())
            Show-CopiedClipboardToast -Control $Control
            Set-StatusMessage -Ui $Ui -Mode 'Found' -CustomText "Copied $FieldName to clipboard."
        } catch {
            Set-StatusMessage -Ui $Ui -Mode 'Warning' -CustomText "Unable to copy $FieldName to clipboard."
        }
    }

    function Register-SummaryClipboardCopy {
        param([hashtable]$Ui)
        $summaryCopyFields = @(
            @{ Control = $Ui.HostNameDisplay; FieldName = 'Name' },
            @{ Control = $Ui.AssetTagDisplay; FieldName = 'Asset Tag' },
            @{ Control = $Ui.SerialDisplay; FieldName = 'Serial' },
            @{ Control = $Ui.ParentDisplay; FieldName = 'Parent' },
            @{ Control = $Ui.RitmDisplay; FieldName = 'PO/RITM' }
        )
        foreach ($field in $summaryCopyFields) {
            $control = $field.Control
            $fieldName = $field.FieldName
            if (-not $control) { continue }
            $control.Cursor = [System.Windows.Input.Cursors]::Hand
            $control.ToolTip = "Double-click to copy $fieldName to the clipboard."
            $control.Add_MouseLeftButtonDown({
                param($sender,$eventArgs)
                if ($eventArgs.ClickCount -eq 2) {
                    Copy-SummaryValueToClipboard -Ui $sender.Tag.Ui -Control $sender -FieldName $sender.Tag.FieldName
                    $eventArgs.Handled = $true
                }
            })
            $control.Tag = [pscustomobject]@{ Ui = $Ui; FieldName = $fieldName }
        }
    }

    function Set-ControlText {
        param([object]$Control,[string]$Value)
        if ($null -eq $Control) { return }
        if ($Control.PSObject.Properties.Name -contains 'Text') { $Control.Text = $Value; return }
        if ($Control.PSObject.Properties.Name -contains 'Content') { $Control.Content = $Value; return }
    }

    function Parse-DateLoose {
        param([string]$Value)
        if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
        $formats = @('yyyy-MM-dd','yyyy/MM/dd','MM/dd/yyyy','MM-dd-yyyy','dd/MM/yyyy','dd-MM-yyyy','d/M/yyyy','M/d/yyyy','dd MMMM yyyy','d MMMM yyyy','dd MMM yyyy','d MMM yyyy')
        foreach ($format in $formats) {
            try {
                return [datetime]::ParseExact($Value, $format, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeLocal)
            } catch {}
        }
        try { return (Get-Date -Date $Value) } catch { return $null }
    }

    function Format-DateLong {
        param([string]$Value)
        $dt = Parse-DateLoose -Value $Value
        if (-not $dt) { return $Value }
        return $dt.ToString('dd MMMM yyyy')
    }


    function Update-InventoryComputerLastRoundedDate {
        param([pscustomobject]$Inventory,[string]$AssetTag,[datetime]$RoundedDate)
        if (-not $Inventory -or -not $Inventory.Computers -or [string]::IsNullOrWhiteSpace($AssetTag)) { return $false }
        $assetKey = $AssetTag.Trim().ToUpperInvariant()
        $dateText = $RoundedDate.ToString('dd MMMM yyyy')
        $updatedRows = @()
        foreach ($row in @($Inventory.Computers)) {
            $rowAssetKey = (Get-FieldValue -Row $row -Names @('asset_tag','AssetTag')).Trim().ToUpperInvariant()
            if ($rowAssetKey -ne $assetKey) { continue }
            $targetProperty = $null
            foreach ($name in @('u_last_rounded_date','LastRounded')) {
                $prop = $row.PSObject.Properties[$name]
                if ($prop) { $targetProperty = $prop; break }
            }
            if (-not $targetProperty) {
                $row | Add-Member -NotePropertyName 'u_last_rounded_date' -NotePropertyValue $dateText -Force
            } else {
                $targetProperty.Value = $dateText
            }
            $updatedRows += $row
        }
        if ($updatedRows.Count -eq 0) { return $false }

        $sourcePaths = @($updatedRows | ForEach-Object { $_.__SourceCsvPath } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
        foreach ($sourcePath in $sourcePaths) {
            $rowsForFile = @($Inventory.Computers | Where-Object { $_.__SourceCsvPath -eq $sourcePath })
            if ($rowsForFile.Count -eq 0) { continue }
            $exportRows = @($rowsForFile | Select-Object -Property * -ExcludeProperty __SourceCsvPath)
            $exportRows | Export-Csv -LiteralPath $sourcePath -NoTypeInformation
        }
        Build-InventoryIndices -Inventory $Inventory
        return $true
    }

    function Extract-Ritm {
        param([string]$Value)
        if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
        $trimmed = $Value.Trim()
        $ritm = [regex]::Match($trimmed, '(RITM\d+)')
        if ($ritm.Success) { return $ritm.Groups[1].Value }
        $trpEight = [regex]::Match($trimmed, 'TRP(?<date>\d{8})')
        if ($trpEight.Success) {
            try {
                $dt = [datetime]::ParseExact($trpEight.Groups['date'].Value, 'yyyyMMdd', [System.Globalization.CultureInfo]::InvariantCulture)
                return ('TRP - {0}' -f $dt.ToString('dd MMMM yyyy'))
            } catch {}
        }
        $trpSix = [regex]::Match($trimmed, 'TRP(?<date>\d{6})(?!\d)')
        if ($trpSix.Success) {
            try {
                $digits = $trpSix.Groups['date'].Value
                $month = [int]$digits.Substring(0,2)
                $day = [int]$digits.Substring(2,2)
                $year = 2000 + [int]$digits.Substring(4,2)
                $dt = [datetime]::new($year, $month, $day)
                return ('TRP - {0}' -f $dt.ToString('dd MMMM yyyy'))
            } catch {}
        }
        return $trimmed
    }

    function Get-RoundingStatus {
        param([Nullable[datetime]]$RoundedDate)
        if (-not $RoundedDate) { return 'Red' }
        $today = (Get-Date).Date
        $dayOfWeek = [int](Get-Date $today -UFormat %u)
        $monday = $today.AddDays(-($dayOfWeek - 1))
        if ($RoundedDate.Date -ge $monday) { return 'Green' }
        if ($RoundedDate.Date -ge $today.AddDays(-35)) { return 'Yellow' }
        return 'Red'
    }

    function Get-RoundingStatusBackground {
        param([Nullable[datetime]]$RoundedDate)
        switch (Get-RoundingStatus -RoundedDate $RoundedDate) {
            'Green' { return 'PaleGreen' }
            'Yellow' { return 'LightYellow' }
            default { return 'MistyRose' }
        }
    }

    function Set-LastRoundedDisplay {
        param([hashtable]$Ui,[string]$LastRoundedRaw)
        $dt = Parse-DateLoose -Value $LastRoundedRaw
        if (-not $dt) {
            Set-ControlText -Control $Ui.LastRoundedText -Value ''
            $Ui.LastRoundedText.Foreground = New-Brush '#BE123C'
            $Ui.LastRoundedContainer.Background = New-Brush '#FDF0F1'
            $Ui.LastRoundedContainer.BorderBrush = New-Brush '#F5C2C7'
            return
        }
        $dateText = $dt.ToString('dd MMMM yyyy')
        $daysAgo = [int](((Get-Date).Date - $dt.Date).TotalDays)
        if ($daysAgo -le 0) { $Ui.LastRoundedText.Text = "$dateText - Today" }
        else {
            $plural = if ($daysAgo -eq 1) { '' } else { 's' }
            $Ui.LastRoundedText.Text = ("{0} - {1} day{2} ago" -f $dateText, $daysAgo, $plural)
        }
        $status = Get-RoundingStatus -RoundedDate $dt
        switch ($status) {
            'Green' {
                $Ui.LastRoundedText.Foreground = New-Brush '#15803D'
                $Ui.LastRoundedLabelText.Foreground = New-Brush '#15803D'
                $Ui.LastRoundedContainer.Background = New-Brush '#ECFDF3'
                $Ui.LastRoundedContainer.BorderBrush = New-Brush '#BBF7D0'
                $Ui.LastRoundedAttentionBadge.Visibility = 'Collapsed'
            }
            'Yellow' {
                $Ui.LastRoundedText.Foreground = New-Brush '#B45309'
                $Ui.LastRoundedLabelText.Foreground = New-Brush '#B45309'
                $Ui.LastRoundedContainer.Background = New-Brush '#FEE7C3'
                $Ui.LastRoundedContainer.BorderBrush = New-Brush '#FCD49B'
                $Ui.LastRoundedAttentionBadge.Visibility = 'Collapsed'
            }
            default {
                $Ui.LastRoundedText.Foreground = New-Brush '#BE123C'
                $Ui.LastRoundedLabelText.Foreground = New-Brush '#BE123C'
                $Ui.LastRoundedContainer.Background = New-Brush '#FDF0F1'
                $Ui.LastRoundedContainer.BorderBrush = New-Brush '#F5C2C7'
                $Ui.LastRoundedAttentionBadge.Visibility = 'Visible'
                $Ui.LastRoundedAttentionText.Text = 'Attention needed'
            }
        }
    }


    function Get-FieldValue {
        param([object]$Row,[string[]]$Names)
        if (-not $Row) { return '' }
        foreach ($name in @($Names)) {
            if ([string]::IsNullOrWhiteSpace($name)) { continue }
            # PSObject's named lookup is case-insensitive and avoids scanning every
            # CSV column for every field of every inventory record.
            $property = $Row.PSObject.Properties[$name]
            if ($null -eq $property) { continue }
            $value = $property.Value
            if (-not [string]::IsNullOrWhiteSpace([string]$value)) { return [string]$value }
        }
        return ''
    }

    function Import-InventoryCsv {
        param([string]$Path)
        try {
            $rows = @(Import-Csv -LiteralPath $Path -ErrorAction Stop)
            foreach ($row in $rows) {
                $row | Add-Member -NotePropertyName __SourceCsvPath -NotePropertyValue $Path -Force
            }
            return $rows
        } catch { return @() }
    }

    function Get-InventorySites {
        param([string]$DataRoot)
        if (-not (Test-Path -LiteralPath $DataRoot)) { return @() }
        $sites = @()
        foreach ($dir in Get-ChildItem -LiteralPath $DataRoot -Directory) {
            $hasComputers = @(Get-ChildItem -LiteralPath $dir.FullName -File -Filter 'Computers - *.csv' -ErrorAction SilentlyContinue).Count -gt 0
            $hasMonitors = @(Get-ChildItem -LiteralPath $dir.FullName -File -Filter 'Monitors - *.csv' -ErrorAction SilentlyContinue).Count -gt 0
            if ($hasComputers -or $hasMonitors) {
                $sites += [pscustomobject]@{ Name = $dir.Name; FolderPath = $dir.FullName }
            }
        }
        return @($sites | Sort-Object Name)
    }

    function Select-InventorySite {
        param([object[]]$Sites)
        if (-not $Sites -or $Sites.Count -eq 0) { return $null }
        if ($Sites.Count -eq 1) { return $Sites[0] }

        $dialog = New-Object System.Windows.Forms.Form
        $dialog.Text = 'Choose your site'
        $dialog.Width = 420
        $dialog.Height = 170
        $dialog.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
        $dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
        $dialog.MinimizeBox = $false
        $dialog.MaximizeBox = $false
        $dialog.TopMost = $true

        $label = New-Object System.Windows.Forms.Label
        $label.Text = 'Choose your site:'
        $label.AutoSize = $true
        $label.Left = 16
        $label.Top = 20

        $combo = New-Object System.Windows.Forms.ComboBox
        $combo.Left = 16
        $combo.Top = 46
        $combo.Width = 370
        $combo.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
        [void]$combo.Items.AddRange(@($Sites.Name))
        $combo.SelectedIndex = 0

        $ok = New-Object System.Windows.Forms.Button
        $ok.Text = 'OK'
        $ok.Left = 230
        $ok.Top = 84
        $ok.Width = 75
        $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $dialog.AcceptButton = $ok

        $cancel = New-Object System.Windows.Forms.Button
        $cancel.Text = 'Cancel'
        $cancel.Left = 311
        $cancel.Top = 84
        $cancel.Width = 75
        $cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $dialog.CancelButton = $cancel

        $dialog.Controls.AddRange(@($label,$combo,$ok,$cancel))
        $result = $dialog.ShowDialog()
        if ($result -ne [System.Windows.Forms.DialogResult]::OK -or $combo.SelectedIndex -lt 0) { return $null }
        return $Sites[$combo.SelectedIndex]
    }

    function Load-InventoryData {
        param([string]$ResolvedXamlPath,[string]$SiteFolderPath)
        $dataRoot = Join-Path (Split-Path -Parent $ResolvedXamlPath) 'Data'
        $computers = @(); $monitors = @(); $locations = @(); $carts = @(); $mics = @(); $scanners = @()
        $pathsToLoad = @($dataRoot)
        if (-not [string]::IsNullOrWhiteSpace($SiteFolderPath) -and (Test-Path -LiteralPath $SiteFolderPath)) {
            $pathsToLoad = @($SiteFolderPath)
        }
        if (Test-Path -LiteralPath $dataRoot) {
            foreach ($file in Get-ChildItem -LiteralPath $dataRoot -File -Filter '*.csv') {
                if ($file.Name -eq 'Carts.csv') { $carts += Import-InventoryCsv -Path $file.FullName }
                elseif ($file.Name -eq 'Mics.csv') { $mics += Import-InventoryCsv -Path $file.FullName }
                elseif ($file.Name -eq 'Scanners.csv') { $scanners += Import-InventoryCsv -Path $file.FullName }
            }
            foreach ($path in $pathsToLoad) {
                foreach ($file in Get-ChildItem -LiteralPath $path -Recurse -File -Filter '*.csv') {
                    if ($file.Name -like 'Computers - *.csv') { $computers += Import-InventoryCsv -Path $file.FullName }
                    elseif ($file.Name -like 'Monitors - *.csv') { $monitors += Import-InventoryCsv -Path $file.FullName }
                    elseif ($file.Name -like 'LocationMaster*.csv') { $locations += Import-InventoryCsv -Path $file.FullName }
                }
            }
        }
        $inventory = [pscustomobject]@{
            DataRoot=$dataRoot; SiteFolderPath=$SiteFolderPath
            Computers=$computers; Monitors=$monitors; Carts=$carts; Mics=$mics; Scanners=$scanners; Locations=$locations
        }
        Build-InventoryIndices -Inventory $inventory
        return $inventory
    }



    function Get-DataFileInfo {
        param([string]$ResolvedXamlPath,[string]$SiteFolderPath)
        $dataRoot = Join-Path (Split-Path -Parent $ResolvedXamlPath) 'Data'
        $useSiteFolder = -not [string]::IsNullOrWhiteSpace($SiteFolderPath) -and (Test-Path -LiteralPath $SiteFolderPath)
        $sitePath = if ($useSiteFolder) { $SiteFolderPath } else { $dataRoot }
        $definitions = @(
            @{ Label='Computers'; Path=$sitePath; Filter='Computers - *.csv'; Recurse=(-not $useSiteFolder) },
            @{ Label='Monitors'; Path=$sitePath; Filter='Monitors - *.csv'; Recurse=(-not $useSiteFolder) },
            @{ Label='Mics'; Path=$dataRoot; Filter='Mics.csv' },
            @{ Label='Scanners'; Path=$dataRoot; Filter='Scanners.csv' },
            @{ Label='Carts'; Path=$dataRoot; Filter='Carts.csv' },
            @{ Label='Rounding'; Path=$dataRoot; Filter='Rounding.csv' }
        )
        $files = @()
        foreach ($definition in $definitions) {
            if (-not (Test-Path -LiteralPath $definition.Path)) {
                $files += [pscustomobject]@{ Label=$definition.Label; Name=$definition.Filter; Path=''; LastWriteTime=$null; Age=$null; Missing=$true }
                continue
            }
            $getChildItemParams = @{ LiteralPath=$definition.Path; File=$true; Filter=$definition.Filter; ErrorAction='SilentlyContinue' }
            if ($definition.ContainsKey('Recurse') -and $definition.Recurse) { $getChildItemParams.Recurse = $true }
            $matches = @(Get-ChildItem @getChildItemParams | Sort-Object FullName)
            if ($matches.Count -eq 0) {
                $files += [pscustomobject]@{ Label=$definition.Label; Name=$definition.Filter; Path=''; LastWriteTime=$null; Age=$null; Missing=$true }
                continue
            }
            foreach ($file in $matches) {
                $age = (Get-Date) - $file.LastWriteTime
                $files += [pscustomobject]@{ Label=$definition.Label; Name=$file.Name; Path=$file.FullName; LastWriteTime=$file.LastWriteTime; Age=$age; Missing=$false }
            }
        }
        return @($files)
    }

    function Format-DataFileAge {
        param([TimeSpan]$Age)
        if ($null -eq $Age) { return 'missing' }

        $units = @(
            @{ Name='year'; Value=($Age.TotalDays / 365) },
            @{ Name='week'; Value=($Age.TotalDays / 7) },
            @{ Name='day'; Value=$Age.TotalDays },
            @{ Name='hour'; Value=$Age.TotalHours }
        )
        $unit = $units | Where-Object { $_.Value -ge 1 } | Select-Object -First 1
        if ($null -eq $unit) { $unit = @{ Name='hour'; Value=0 } }

        $value = [Math]::Round([double]$unit.Value, 1)
        $displayValue = if ($value -eq [Math]::Truncate($value)) { [int]$value } else { $value.ToString('0.0') }
        $plural = if ($value -eq 1) { '' } else { 's' }
        return "$displayValue $($unit.Name)$plural old"
    }

    function Add-DataFileInfoLine {
        param(
            [System.Windows.Controls.Panel]$Panel,
            [string]$Label,
            [string]$Name,
            [string]$StatusText,
            [System.Windows.Media.Brush]$StatusBrush
        )

        $textBlock = New-Object System.Windows.Controls.TextBlock
        $textBlock.FontSize = 13
        $textBlock.Margin = New-Object System.Windows.Thickness(0,0,0,6)
        $textBlock.TextWrapping = 'Wrap'

        $labelRun = New-Object System.Windows.Documents.Run("$Label`n")
        $labelRun.FontWeight = [System.Windows.FontWeights]::Bold
        $labelRun.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#1F2937')
        $null = $textBlock.Inlines.Add($labelRun)
        $null = $textBlock.Inlines.Add((New-Object System.Windows.Documents.Run("$Name - ")))
        $statusRun = New-Object System.Windows.Documents.Run($StatusText)
        $statusRun.Foreground = $StatusBrush
        $null = $textBlock.Inlines.Add($statusRun)
        $null = $Panel.Children.Add($textBlock)
    }

    function Show-DataFileInfo {
        param([hashtable]$Ui)
        $files = @($script:AppState.DataFiles)
        if ($files.Count -eq 0) { [System.Windows.MessageBox]::Show('No data files were found.', 'Data File') | Out-Null; return }

        $dialog = New-Object System.Windows.Window
        $dialog.Title = 'Data File Ages'
        $dialog.SizeToContent = 'WidthAndHeight'
        $dialog.MinWidth = 360
        $dialog.MaxWidth = 560
        $dialog.WindowStartupLocation = 'CenterOwner'
        $dialog.ResizeMode = 'NoResize'
        $dialog.Background = [System.Windows.Media.Brushes]::White
        if ($Ui.ContainsKey('Window') -and $Ui.Window) { $dialog.Owner = $Ui.Window }

        $panel = New-Object System.Windows.Controls.StackPanel
        $panel.Margin = New-Object System.Windows.Thickness(18)

        $title = New-Object System.Windows.Controls.TextBlock
        $title.Text = 'Data File Ages'
        $title.FontSize = 16
        $title.FontWeight = [System.Windows.FontWeights]::SemiBold
        $title.Margin = New-Object System.Windows.Thickness(0,0,0,12)
        $null = $panel.Children.Add($title)

        foreach ($file in $files) {
            if ($file.Missing) {
                Add-DataFileInfoLine -Panel $panel -Label $file.Label -Name $file.Name -StatusText 'missing' -StatusBrush ([System.Windows.Media.BrushConverter]::new().ConvertFromString('#BE123C'))
            }
            else {
                Add-DataFileInfoLine -Panel $panel -Label $file.Label -Name $file.Name -StatusText (Format-DataFileAge -Age $file.Age) -StatusBrush ([System.Windows.Media.BrushConverter]::new().ConvertFromString('#374151'))
            }
        }

        $ok = New-Object System.Windows.Controls.Button
        $ok.Content = 'OK'
        $ok.Width = 78
        $ok.Margin = New-Object System.Windows.Thickness(0,10,0,0)
        $ok.HorizontalAlignment = 'Right'
        $ok.IsDefault = $true
        $ok.Add_Click({ $dialog.Close() })
        $null = $panel.Children.Add($ok)

        $dialog.Content = $panel
        $dialog.ShowDialog() | Out-Null
    }

    function Update-DataFileBadge {
        param([hashtable]$Ui,[object[]]$DataFiles)
        Set-BadgeText -Border $Ui.DataFileBadge -Text 'Data File'
        $computerFiles = @($DataFiles | Where-Object { $_.Label -eq 'Computers' -and -not $_.Missing })
        if ($computerFiles.Count -eq 0) {
            Set-BadgeStyle -Border $Ui.DataFileBadge -BackgroundHex '#FCE3E5' -ForegroundHex '#BE123C'
            return
        }
        $computerAgeDays = (($computerFiles | Sort-Object LastWriteTime -Descending | Select-Object -First 1).Age).TotalDays
        if ($computerAgeDays -lt 1) { Set-BadgeStyle -Border $Ui.DataFileBadge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D' }
        elseif ($computerAgeDays -le 3) { Set-BadgeStyle -Border $Ui.DataFileBadge -BackgroundHex '#FEE7C3' -ForegroundHex '#B45309' }
        else { Set-BadgeStyle -Border $Ui.DataFileBadge -BackgroundHex '#FCE3E5' -ForegroundHex '#BE123C' }
    }

    function ConvertTo-DeviceRecord {
        param([object]$Row,[string]$DetectedType='Computer')
        $name = Get-FieldValue -Row $Row -Names @('name','HostName')
        $parent = Get-FieldValue -Row $Row -Names @('u_parent_asset','Parent')
        if ([string]::IsNullOrWhiteSpace($parent)) { $parent = '(n/a)' }
        return [pscustomobject]@{
            SearchKeys=@($name,(Get-FieldValue -Row $Row -Names @('asset_tag','AssetTag')),(Get-FieldValue -Row $Row -Names @('serial_number','Serial')))
            DetectedType=$DetectedType; Name=$name
            AssetTag=Get-FieldValue -Row $Row -Names @('asset_tag','AssetTag')
            Serial=Get-FieldValue -Row $Row -Names @('serial_number','Serial')
            Model=Get-FieldValue -Row $Row -Names @('model_id','Model')
            Parent=$parent; RITM=Extract-Ritm (Get-FieldValue -Row $Row -Names @('po_number','RITM'))
            RetireDate=Format-DateLong (Get-FieldValue -Row $Row -Names @('u_scheduled_retirement','u_retired_date','RetireDate'))
            LastRounded=Get-FieldValue -Row $Row -Names @('u_last_rounded_date','LastRounded')
            MaintenanceType=Get-FieldValue -Row $Row -Names @('u_device_rounding','MaintenanceType')
            City=Get-FieldValue -Row $Row -Names @('location.city','City')
            Location=Get-FieldValue -Row $Row -Names @('location','Location')
            Building=Get-FieldValue -Row $Row -Names @('u_building','Building')
            Floor=Get-FieldValue -Row $Row -Names @('u_floor','Floor')
            Room=Get-FieldValue -Row $Row -Names @('u_room','Room')
            Department=Get-FieldValue -Row $Row -Names @('u_department_location','Department')
        }
    }

    function Add-IndexKey {
        param([hashtable]$Index,[string]$Key,[pscustomobject]$Value)
        if (-not $Index -or -not $Value) { return }
        if ([string]::IsNullOrWhiteSpace($Key)) { return }
        $normalized = $Key.Trim().ToUpper()
        if ([string]::IsNullOrWhiteSpace($normalized)) { return }
        # Computer host names are also commonly copied into the name field of
        # their monitors. Keep the computer record authoritative for collisions
        # so a host-name query retains its location and rounding fields.
        if (-not $Index.ContainsKey($normalized) -or $Value.DetectedType -eq 'Computer' -or $Index[$normalized].DetectedType -ne 'Computer') {
            $Index[$normalized] = $Value
        }
        $compact = ($normalized -replace '[-\s]','')
        if (-not [string]::IsNullOrWhiteSpace($compact) -and
            (-not $Index.ContainsKey($compact) -or $Value.DetectedType -eq 'Computer' -or $Index[$compact].DetectedType -ne 'Computer')) {
            $Index[$compact] = $Value
        }
    }

    function Build-InventoryIndices {
        param([pscustomobject]$Inventory)
        if (-not $Inventory) { return }
        $indexByName = @{}
        $indexByAsset = @{}
        $indexBySerial = @{}
        $childrenByParent = @{}

        foreach ($set in @(
            @{Rows=$Inventory.Computers; Type='Computer'},
            @{Rows=$Inventory.Monitors; Type='Monitor'},
            @{Rows=$Inventory.Carts; Type='Cart'},
            @{Rows=$Inventory.Mics; Type='Mic'},
            @{Rows=$Inventory.Scanners; Type='Scanner'}
        )) {
            foreach ($row in $set.Rows) {
                $record = ConvertTo-DeviceRecord -Row $row -DetectedType $set.Type
                Add-IndexKey -Index $indexByName -Key $record.Name -Value $record
                Add-IndexKey -Index $indexByAsset -Key $record.AssetTag -Value $record
                Add-IndexKey -Index $indexBySerial -Key $record.Serial -Value $record
                if ($set.Type -ne 'Computer') {
                    $parentToken = Get-FieldValue -Row $row -Names @('u_parent_asset','Parent')
                    foreach ($key in (Get-AssociationTokenVariants -Token $parentToken)) {
                        if (-not $childrenByParent.ContainsKey($key)) { $childrenByParent[$key] = New-Object System.Collections.ArrayList }
                        [void]$childrenByParent[$key].Add([pscustomobject]@{ Row=$row; Type=$set.Type })
                    }
                }
            }
        }

        $Inventory | Add-Member -NotePropertyName IndexByName -NotePropertyValue $indexByName -Force
        $Inventory | Add-Member -NotePropertyName IndexByAsset -NotePropertyValue $indexByAsset -Force
        $Inventory | Add-Member -NotePropertyName IndexBySerial -NotePropertyValue $indexBySerial -Force
        $Inventory | Add-Member -NotePropertyName ChildrenByParent -NotePropertyValue $childrenByParent -Force
    }

    function Find-InventoryMatch {
        param([string]$SearchTerm,[pscustomobject]$Inventory)
        $term = $SearchTerm.Trim().ToUpper()
        if ([string]::IsNullOrWhiteSpace($term)) { return $null }

        $isComputerName = $term -match '^(PC|LD|TD|AO|WT)'
        $isAssetTag = $term -match '^(HSS|C)'
        $isHssAssetTag = $term -match '^HSS-'

        if ($isComputerName) {
            $match = $Inventory.IndexByName[$term]
            if ($match) { return $match }
        }

        if ($isAssetTag) {
            if ($isHssAssetTag) {
                $match = $Inventory.IndexByAsset[$term]
                if ($match -and $match.DetectedType -in @('Monitor','Computer','Cart')) { return $match }
            }
            else {
                $match = $Inventory.IndexByAsset[$term]
                if ($match) { return $match }
            }
        }

        $match = $Inventory.IndexByName[$term]
        if ($match) { return $match }
        $match = $Inventory.IndexByAsset[$term]
        if ($match) { return $match }
        $match = $Inventory.IndexBySerial[$term]
        if ($match) { return $match }

        $compactTerm = ($term -replace '[-\s]','')
        if ($compactTerm -and $compactTerm -ne $term) {
            $match = $Inventory.IndexByName[$compactTerm]
            if ($match) { return $match }
            $match = $Inventory.IndexByAsset[$compactTerm]
            if ($match) { return $match }
            $match = $Inventory.IndexBySerial[$compactTerm]
            if ($match) { return $match }
        }
        return $null
    }


    function Resolve-ParentDevice {
        param([pscustomobject]$Device,[pscustomobject]$Inventory)
        if (-not $Device) { return $null }
        if ($Device.DetectedType -eq 'Computer' -and $Device.Name -match '^(LD|PC|TD|AO|WT)') { return $Device }

        $tokens = @(@($Device.Parent) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim().ToUpper() })
        if (-not $tokens -or $tokens.Count -eq 0) { return $null }

        foreach ($token in $tokens) {
            foreach ($key in (Get-AssociationTokenVariants -Token $token)) {
                foreach ($index in @($Inventory.IndexByName,$Inventory.IndexByAsset,$Inventory.IndexBySerial)) {
                    if ($index -and $index.ContainsKey($key)) {
                        $record = $index[$key]
                        if ($record.DetectedType -eq 'Computer' -and $record.Name -match '^(?i)(LD|PC|TD|AO|WT)') { return $record }
                        # Tangent peripherals are attached to the medical cart, so
                        # follow that intermediate parent back to the AO computer.
                        if ($record.DetectedType -eq 'Cart' -and $record.Parent) {
                            foreach ($parentKey in (Get-AssociationTokenVariants -Token $record.Parent)) {
                                foreach ($parentIndex in @($Inventory.IndexByName,$Inventory.IndexByAsset,$Inventory.IndexBySerial)) {
                                    if (-not $parentIndex -or -not $parentIndex.ContainsKey($parentKey)) { continue }
                                    $computer = $parentIndex[$parentKey]
                                    if ($computer.DetectedType -eq 'Computer' -and $computer.Name -match '^(?i)(LD|PC|TD|AO|WT)') { return $computer }
                                }
                            }
                        }
                    }
                }
            }
        }
        return $null
    }
    function Get-ImmediateParentDisplayName {
        param([pscustomobject]$Device,[pscustomobject]$Inventory)
        if (-not $Device -or [string]::IsNullOrWhiteSpace($Device.Parent)) { return '(n/a)' }

        $parentToken = $Device.Parent.Trim()
        if ($parentToken -eq '(n/a)' -or -not $Inventory) { return $parentToken }

        foreach ($key in (Get-AssociationTokenVariants -Token $parentToken)) {
            foreach ($index in @($Inventory.IndexByAsset,$Inventory.IndexByName,$Inventory.IndexBySerial)) {
                if (-not $index -or -not $index.ContainsKey($key)) { continue }
                $immediateParent = $index[$key]
                if ($immediateParent -and -not [string]::IsNullOrWhiteSpace($immediateParent.Name)) {
                    return $immediateParent.Name
                }
            }
        }
        return $parentToken
    }
    function Get-AssociationTokenVariants {
        param([string]$Token)
        $variants = New-Object System.Collections.ArrayList
        if ([string]::IsNullOrWhiteSpace($Token)) { return ,@() }
        $upper = $Token.Trim().ToUpper()
        if ([string]::IsNullOrWhiteSpace($upper)) { return ,@() }
        [void]$variants.Add($upper)
        $compact = ($upper -replace '[-\s]','')
        if (-not [string]::IsNullOrWhiteSpace($compact) -and -not $variants.Contains($compact)) { [void]$variants.Add($compact) }
        $baseHost = ($upper -replace '-MIC$','' -replace '-SCN$','')
        if (-not [string]::IsNullOrWhiteSpace($baseHost) -and -not $variants.Contains($baseHost)) { [void]$variants.Add($baseHost) }
        $baseCompact = ($baseHost -replace '[-\s]','')
        if (-not [string]::IsNullOrWhiteSpace($baseCompact) -and -not $variants.Contains($baseCompact)) { [void]$variants.Add($baseCompact) }
        return ,$variants
    }
    function Get-ComputerTypeFromName {
        param([string]$Name,[string]$FallbackType='Computer')
        if ([string]::IsNullOrWhiteSpace($Name)) { return $FallbackType }
        switch -Regex ($Name.Trim()) {
            '(?i)^LD' { return 'Laptop' }
            '(?i)^PC' { return 'Desktop' }
            '(?i)^AO' { return 'Tangent' }
            '(?i)^WT' { return 'Thin Client' }
            '(?i)^TD' { return 'Tablet' }
            default { return $FallbackType }
        }
    }

    function Get-AssociatedDeviceDisplayType {
        param([pscustomobject]$Device)
        if (-not $Device) { return '' }
        if ($Device.DetectedType -eq 'Computer') {
            return Get-ComputerTypeFromName -Name $Device.Name -FallbackType $Device.DetectedType
        }
        return $Device.DetectedType
    }

    function Build-AssociatedDevices {
        param([pscustomobject]$Device,[pscustomobject]$Inventory)
        $parentDevice = Resolve-ParentDevice -Device $Device -Inventory $Inventory
        $effectiveParent = if ($parentDevice) { $parentDevice } else { $Device }
        $queryRole = if ($parentDevice) { 'Child' } else { 'Parent' }

        $parentType = Get-AssociatedDeviceDisplayType -Device $effectiveParent
        $results = @([pscustomobject]@{ Role='Parent'; Type=$parentType; Name=$effectiveParent.Name; AssetTag=$effectiveParent.AssetTag; Serial=$effectiveParent.Serial; Model=$effectiveParent.Model; SerialForeground='#1F2937'; SerialToolTip=''; RITM=$effectiveParent.RITM; Retire=(Format-DateLong $effectiveParent.RetireDate); CmdbUrl=(Get-CmdbLink -DeviceType $effectiveParent.DetectedType -AssetTag $effectiveParent.AssetTag); Device=$effectiveParent })
        $childrenByParent = $Inventory.ChildrenByParent

        $parentTokens = New-Object System.Collections.ArrayList
        foreach ($candidate in @($effectiveParent.AssetTag,$effectiveParent.Name,$effectiveParent.Serial)) {
            foreach ($variant in (Get-AssociationTokenVariants -Token $candidate)) {
                if (-not $parentTokens.Contains($variant)) { [void]$parentTokens.Add($variant) }
            }
        }

        $addedChildAssetTags = @{}
        $directChildren = New-Object System.Collections.ArrayList
        foreach ($token in $parentTokens) {
            if (-not $childrenByParent.ContainsKey($token)) { continue }
            foreach ($entry in $childrenByParent[$token]) {
                $row = $entry.Row
                $childAssetTag = (Get-FieldValue -Row $row -Names @('asset_tag')).Trim().ToUpper()
                if (-not [string]::IsNullOrWhiteSpace($childAssetTag) -and $addedChildAssetTags.ContainsKey($childAssetTag)) { continue }
                $type = $entry.Type
                $role = if ($Device.AssetTag -and ($childAssetTag -eq $Device.AssetTag.Trim().ToUpper())) { $queryRole } else { 'Child' }
                $childDevice = ConvertTo-DeviceRecord -Row $row -DetectedType $type
                $record = [pscustomobject]@{ Role=$role; Type=$type; Name=$childDevice.Name; AssetTag=$childDevice.AssetTag; Serial=$childDevice.Serial; Model=$childDevice.Model; SerialForeground='#1F2937'; SerialToolTip=''; RITM=$childDevice.RITM; Retire=(Format-DateLong $childDevice.RetireDate); CmdbUrl=(Get-CmdbLink -DeviceType $type -AssetTag $childDevice.AssetTag); Device=$childDevice }
                $results += $record
                [void]$directChildren.Add($childDevice)
                if (-not [string]::IsNullOrWhiteSpace($childAssetTag)) { $addedChildAssetTags[$childAssetTag] = $true }
            }
        }

        # A Tangent's medical cart is its child; peripherals attached to that cart
        # are displayed one level below it.
        foreach ($child in $directChildren) {
            if ($child.DetectedType -ne 'Cart') { continue }
            foreach ($candidate in @($child.AssetTag,$child.Name,$child.Serial)) {
                foreach ($variant in (Get-AssociationTokenVariants -Token $candidate)) {
                    if (-not $childrenByParent.ContainsKey($variant)) { continue }
                    foreach ($entry in $childrenByParent[$variant]) {
                        $grandchild = ConvertTo-DeviceRecord -Row $entry.Row -DetectedType $entry.Type
                        $grandchildAssetTag = if ($grandchild.AssetTag) { $grandchild.AssetTag.Trim().ToUpper() } else { '' }
                        if ($grandchildAssetTag -and $addedChildAssetTags.ContainsKey($grandchildAssetTag)) { continue }
                        $results += [pscustomobject]@{ Role='Grandchild'; Type=$entry.Type; Name=$grandchild.Name; AssetTag=$grandchild.AssetTag; Serial=$grandchild.Serial; Model=$grandchild.Model; SerialForeground='#1F2937'; SerialToolTip=''; RITM=$grandchild.RITM; Retire=(Format-DateLong $grandchild.RetireDate); CmdbUrl=(Get-CmdbLink -DeviceType $entry.Type -AssetTag $grandchild.AssetTag); Device=$grandchild }
                        if ($grandchildAssetTag) { $addedChildAssetTags[$grandchildAssetTag] = $true }
                    }
                }
            }
        }
        return ,$results
    }

    function Normalize-AssocSearch {
        param([string]$Raw)
        if ([string]::IsNullOrWhiteSpace($Raw)) { return $null }
        return (($Raw.Trim().ToUpper() -replace '\s','') -replace '-','')
    }

    function ConvertFrom-AddPeripheralScan {
        param([string]$Raw)
        if ([string]::IsNullOrWhiteSpace($Raw)) { return $Raw }
        $trimmed = $Raw.Trim()
        if ($trimmed.Length -gt 2 -and $trimmed.StartsWith('C0',[System.StringComparison]::OrdinalIgnoreCase)) {
            return $trimmed.Substring(0,$trimmed.Length - 1)
        }
        return $Raw
    }

    function Resolve-AssociatedPeripheralLookup {
        param([string]$Query,[pscustomobject]$Inventory)
        $normalized = Normalize-AssocSearch -Raw $Query
        $rawUpper = if ([string]::IsNullOrWhiteSpace($Query)) { $null } else { $Query.Trim().ToUpper() }
        if ([string]::IsNullOrWhiteSpace($normalized) -and [string]::IsNullOrWhiteSpace($rawUpper)) {
            return [pscustomobject]@{ NormalizedInput=$null; Candidate=$null }
        }

        $keys = New-Object System.Collections.ArrayList
        $addKey = {
            param([string]$Candidate)
            if ([string]::IsNullOrWhiteSpace($Candidate)) { return }
            $u = $Candidate.Trim().ToUpper()
            if (-not [string]::IsNullOrWhiteSpace($u) -and -not $keys.Contains($u)) { [void]$keys.Add($u) }
            $compact = ($u -replace '[-\s]','')
            if (-not [string]::IsNullOrWhiteSpace($compact) -and -not $keys.Contains($compact)) { [void]$keys.Add($compact) }
        }
        & $addKey $normalized
        & $addKey $rawUpper

        foreach ($set in @(
            @{ Rows=$Inventory.Monitors; Type='Monitor' },
            @{ Rows=$Inventory.Carts; Type='Cart' },
            @{ Rows=$Inventory.Mics; Type='Mic' },
            @{ Rows=$Inventory.Scanners; Type='Scanner' }
        )) {
            foreach ($row in $set.Rows) {
                $record = ConvertTo-DeviceRecord -Row $row -DetectedType $set.Type
                $candidates = @($record.Name,$record.AssetTag,$record.Serial) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
                foreach ($candidate in $candidates) {
                    $candKey = (($candidate.Trim().ToUpper() -replace '\s','') -replace '-','')
                    if ($keys -contains $candKey -or $keys -contains $candidate.Trim().ToUpper()) {
                        $record | Add-Member -NotePropertyName Kind -NotePropertyValue 'Peripheral' -Force
                        return [pscustomobject]@{ NormalizedInput=if($normalized){$normalized}else{$rawUpper}; Candidate=$record }
                    }
                }
            }
        }
        return [pscustomobject]@{ NormalizedInput=if($normalized){$normalized}else{$rawUpper}; Candidate=$null }
    }

    function Get-ProposedPeripheralName {
        param([pscustomobject]$Candidate,[pscustomobject]$ParentDevice)
        if (-not $Candidate -or -not $ParentDevice) { return $null }
        switch ($Candidate.DetectedType) {
            'Monitor' { return $ParentDevice.Name }
            'Mic' { return "$($ParentDevice.Name)-Mic" }
            'Scanner' { return "$($ParentDevice.Name)-SCN" }
            'Cart' { return "$($ParentDevice.Name)-CRT" }
            default { return $Candidate.Name }
        }
    }

    function Get-PeripheralAssociationParent {
        param([pscustomobject]$ParentDevice,[pscustomobject]$Inventory)
        if (-not $ParentDevice -or -not $Inventory) { return $ParentDevice }
        if ($ParentDevice.DetectedType -ne 'Computer' -or $ParentDevice.Name -notmatch '^(?i)AO') { return $ParentDevice }

        $cartName = "$($ParentDevice.Name)-CRT"
        foreach ($key in (Get-AssociationTokenVariants -Token $cartName)) {
            if ($Inventory.IndexByName -and $Inventory.IndexByName.ContainsKey($key)) {
                $cart = $Inventory.IndexByName[$key]
                if ($cart.DetectedType -eq 'Cart') { return $cart }
            }
        }
        return $ParentDevice
    }

    function Get-ParentPreviewDisplay {
        param([string]$Token,[pscustomobject]$FallbackParent,[pscustomobject]$Inventory)
        if ([string]::IsNullOrWhiteSpace($Token)) { return '(none)' }
        $trimmed = $Token.Trim()
        if ($FallbackParent -and $FallbackParent.AssetTag -and $trimmed.ToUpper() -eq $FallbackParent.AssetTag.Trim().ToUpper()) { return $FallbackParent.Name }
        if ($Inventory) {
            foreach ($key in (Get-AssociationTokenVariants -Token $trimmed)) {
                if ($Inventory.IndexByAsset -and $Inventory.IndexByAsset.ContainsKey($key)) { return $Inventory.IndexByAsset[$key].Name }
                if ($Inventory.IndexByName -and $Inventory.IndexByName.ContainsKey($key)) { return $Inventory.IndexByName[$key].Name }
            }
        }
        return $trimmed
    }

    function Resolve-ParentAssetTag {
        param([string]$Token,[pscustomobject]$Inventory)
        if ([string]::IsNullOrWhiteSpace($Token)) { return '' }
        $trimmed = $Token.Trim()
        if (-not $Inventory) { return $trimmed }
        foreach ($key in (Get-AssociationTokenVariants -Token $trimmed)) {
            if ($Inventory.IndexByAsset -and $Inventory.IndexByAsset.ContainsKey($key)) { return $Inventory.IndexByAsset[$key].AssetTag }
            if ($Inventory.IndexByName -and $Inventory.IndexByName.ContainsKey($key)) { return $Inventory.IndexByName[$key].AssetTag }
        }
        return $trimmed
    }

    function Add-CmdbAssociationUpdate {
        param(
            [string]$ResolvedXamlPath,
            [pscustomobject]$Candidate,
            [string]$OldParent,
            [string]$NewParent,
            [string]$OldName,
            [string]$NewName,
            [string]$Action = 'Link',
            [pscustomobject]$Inventory
        )
        Ensure-OutputFolder -ResolvedXamlPath $ResolvedXamlPath
        $cmdbLink = Get-CmdbLink -DeviceType $Candidate.DetectedType -AssetTag $Candidate.AssetTag
        $cmdbHyperlink = if ([string]::IsNullOrWhiteSpace($cmdbLink)) { '' } else { "=HYPERLINK(`"$cmdbLink`",`"$($Candidate.AssetTag)`")" }
        Add-CsvRow -Path (Get-CmdbUpdatesPath -ResolvedXamlPath $ResolvedXamlPath) -Row ([pscustomobject]@{
            Timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            Action = $Action
            DeviceType = $Candidate.DetectedType
            AssetTag = $Candidate.AssetTag
            OldParent = Resolve-ParentAssetTag -Token $OldParent -Inventory $Inventory
            NewParent = Resolve-ParentAssetTag -Token $NewParent -Inventory $Inventory
            OldName = $OldName
            NewName = $NewName
            CMDBLink = $cmdbHyperlink
        })
    }

    function Convert-WmiIdToString {
        param([UInt16[]]$Id)
        if (-not $Id) { return $null }
        $chars = @()
        foreach ($code in $Id) {
            if ($code -le 0) { break }
            if ($code -gt 0 -and $code -lt 256) { $chars += [char]$code }
        }
        if ($chars.Count -eq 0) { return $null }
        return (-join $chars).Trim()
    }

    function Invoke-PingOnce {
        param([string]$ComputerName,[int]$TimeoutMilliseconds=1000)
        if ([string]::IsNullOrWhiteSpace($ComputerName)) { return $null }
        $ping = $null
        try {
            $ping = New-Object System.Net.NetworkInformation.Ping
            return $ping.Send($ComputerName, $TimeoutMilliseconds)
        } catch {
            return $null
        } finally {
            try { if ($ping) { $ping.Dispose() } } catch {}
        }
    }

    function Test-ComputerPingable {
        param([string]$ComputerName)
        $reply = Invoke-PingOnce -ComputerName $ComputerName -TimeoutMilliseconds 1000
        return ($reply -and $reply.Status -eq [System.Net.NetworkInformation.IPStatus]::Success)
    }

    function ConvertTo-IPv4Bytes {
        param([string]$IpAddress)
        if ([string]::IsNullOrWhiteSpace($IpAddress)) { return $null }
        try {
            $parsed = [System.Net.IPAddress]::Parse($IpAddress.Trim())
            $bytes = $parsed.GetAddressBytes()
            if ($bytes.Length -ne 4) { return $null }
            return $bytes
        } catch {
            return $null
        }
    }

    function Resolve-SubnetName {
        param([string]$IpAddress,[string]$DataRoot)
        if ([string]::IsNullOrWhiteSpace($IpAddress)) { return 'Unknown' }
        $ip = $IpAddress.Trim()
        if ($ip -match '^10\.64\.') { return 'VPN' }

        $subnetPath = Join-Path $DataRoot 'SiteSubnets.csv'
        if (-not (Test-Path -LiteralPath $subnetPath)) { return 'Unknown' }

        $ipBytes = ConvertTo-IPv4Bytes -IpAddress $ip
        if (-not $ipBytes) { return 'Unknown' }

        $subnets = @(Get-Content -LiteralPath $subnetPath | ConvertFrom-Csv -Header 'Cidr','SubnetName','Notes')
        foreach ($subnet in $subnets) {
            $cidr = ([string]$subnet.Cidr).Trim()
            $subnetName = ([string]$subnet.SubnetName).Trim()
            if ([string]::IsNullOrWhiteSpace($cidr) -or [string]::IsNullOrWhiteSpace($subnetName)) { continue }
            $cidrParts = $cidr.Split('/')
            if ($cidrParts.Count -ne 2) { continue }

            $networkBytes = ConvertTo-IPv4Bytes -IpAddress $cidrParts[0]
            if (-not $networkBytes) { continue }
            try { $prefix = [int]$cidrParts[1] } catch { continue }
            if ($prefix -lt 0 -or $prefix -gt 32) { continue }

            $matches = $true
            for ($i = 0; $i -lt 4; $i++) {
                $bits = [Math]::Min([Math]::Max($prefix - (8 * $i), 0), 8)
                $mask = if ($bits -ge 8) { [byte]255 } elseif ($bits -le 0) { [byte]0 } else { [byte]((0xFF -shl (8 - $bits)) -band 0xFF) }
                if (($ipBytes[$i] -band $mask) -ne ($networkBytes[$i] -band $mask)) { $matches = $false; break }
            }
            if ($matches) { return $subnetName }
        }
        return 'Unknown'
    }

    function Test-IPv4Cidr {
        param([string]$Cidr)
        if ([string]::IsNullOrWhiteSpace($Cidr)) { return $false }
        $parts = $Cidr.Trim().Split('/')
        if ($parts.Count -ne 2 -or -not (ConvertTo-IPv4Bytes -IpAddress $parts[0])) { return $false }
        $prefix = 0
        return ([int]::TryParse($parts[1], [ref]$prefix) -and $prefix -ge 0 -and $prefix -le 32)
    }

    function Show-SubnetFileEditor {
        param([hashtable]$Ui,[string]$DataRoot)

        $csvPath = Join-Path $DataRoot 'SiteSubnets.csv'
        $rows = @()
        try {
            if (Test-Path -LiteralPath $csvPath) {
                $rows = @(Get-Content -LiteralPath $csvPath | ConvertFrom-Csv -Header 'Cidr','SubnetName','Notes')
            }
        } catch {
            [System.Windows.MessageBox]::Show("Unable to open SiteSubnets.csv:`n$($_.Exception.Message)", 'Edit Subnet') | Out-Null
            return
        }

        $state = [pscustomobject]@{ IsDirty=$false; IsSaving=$false }
        $table = New-Object System.Data.DataTable
        foreach ($column in @('Cidr','SubnetName','Notes')) { [void]$table.Columns.Add($column, [string]) }
        foreach ($row in $rows) {
            $dataRow = $table.NewRow()
            $dataRow['Cidr'] = [string]$row.Cidr
            $dataRow['SubnetName'] = [string]$row.SubnetName
            $dataRow['Notes'] = [string]$row.Notes
            [void]$table.Rows.Add($dataRow)
        }
        $table.AcceptChanges()
        $table.Add_ColumnChanged({ if (-not $state.IsSaving) { $state.IsDirty = $true } }.GetNewClosure())
        $table.Add_RowDeleted({ if (-not $state.IsSaving) { $state.IsDirty = $true } }.GetNewClosure())
        $table.Add_RowChanged({ if (-not $state.IsSaving) { $state.IsDirty = $true } }.GetNewClosure())

        $editor = New-Object System.Windows.Window
        $editor.Title = 'Subnet Editor - SiteSubnets.csv'
        $editor.Width = 850; $editor.Height = 650; $editor.MinWidth = 650; $editor.MinHeight = 450
        $editor.WindowStartupLocation = 'CenterOwner'; $editor.ResizeMode = 'CanResize'
        $editor.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#F3F5F7')
        if ($Ui.Window) { $editor.Owner = $Ui.Window }
        if ($Ui.Window -and $Ui.Window.Icon) { $editor.Icon = $Ui.Window.Icon }

        $root = New-Object System.Windows.Controls.Grid -Property @{ Margin='12' }
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' }))
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='*' }))
        $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' }))

        $addPanel = New-Object System.Windows.Controls.Grid -Property @{ Margin='0,0,0,10' }
        foreach ($width in @('180','220','*','Auto')) { $addPanel.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width=$width })) }
        $cidrBox = New-Object System.Windows.Controls.TextBox -Property @{ Padding='6,4'; Margin='0,0,8,0'; ToolTip='CIDR range, for example 10.20.30.0/24' }
        $nameBox = New-Object System.Windows.Controls.TextBox -Property @{ Padding='6,4'; Margin='0,0,8,0'; ToolTip='Subnet name' }
        $notesBox = New-Object System.Windows.Controls.TextBox -Property @{ Padding='6,4'; Margin='0,0,8,0'; ToolTip='Optional notes' }
        $addButton = New-Object System.Windows.Controls.Button -Property @{ Content='Add Range'; MinWidth=100; Padding='12,5' }
        [System.Windows.Controls.Grid]::SetColumn($nameBox, 1); [System.Windows.Controls.Grid]::SetColumn($notesBox, 2); [System.Windows.Controls.Grid]::SetColumn($addButton, 3)
        $addPanel.Children.Add($cidrBox) | Out-Null; $addPanel.Children.Add($nameBox) | Out-Null; $addPanel.Children.Add($notesBox) | Out-Null; $addPanel.Children.Add($addButton) | Out-Null
        $root.Children.Add($addPanel) | Out-Null

        $grid = New-Object System.Windows.Controls.DataGrid
        $grid.AutoGenerateColumns = $false; $grid.CanUserAddRows = $false; $grid.CanUserDeleteRows = $true; $grid.IsReadOnly = $false
        $grid.SelectionMode = 'Extended'; $grid.SelectionUnit = 'FullRow'; $grid.GridLinesVisibility = 'All'; $grid.Background = [System.Windows.Media.Brushes]::White
        foreach ($definition in @(@('CIDR Range','Cidr',180), @('Subnet Name','SubnetName',260), @('Notes','Notes','*'))) {
            $column = New-Object System.Windows.Controls.DataGridTextColumn
            $column.Header = $definition[0]; $column.Width = $definition[2]
            $binding = New-Object System.Windows.Data.Binding("[$($definition[1])]"); $binding.Mode = 'TwoWay'; $binding.UpdateSourceTrigger = 'PropertyChanged'
            $column.Binding = $binding; [void]$grid.Columns.Add($column)
        }
        $grid.ItemsSource = $table.DefaultView
        [System.Windows.Controls.Grid]::SetRow($grid, 1); $root.Children.Add($grid) | Out-Null

        $addButton.Add_Click({
            $cidr = $cidrBox.Text.Trim(); $name = $nameBox.Text.Trim()
            if (-not (Test-IPv4Cidr -Cidr $cidr)) { [System.Windows.MessageBox]::Show('Enter a valid IPv4 CIDR range, such as 10.20.30.0/24.', 'Edit Subnet') | Out-Null; return }
            if ([string]::IsNullOrWhiteSpace($name)) { [System.Windows.MessageBox]::Show('Enter a subnet name.', 'Edit Subnet') | Out-Null; return }
            if (@($table.Select("Cidr = '$($cidr.Replace("'", "''"))'", '', [System.Data.DataViewRowState]::CurrentRows)).Count -gt 0) { [System.Windows.MessageBox]::Show("The range $cidr already exists.", 'Edit Subnet') | Out-Null; return }
            $newRow = $table.NewRow(); $newRow['Cidr'] = $cidr; $newRow['SubnetName'] = $name; $newRow['Notes'] = $notesBox.Text.Trim(); [void]$table.Rows.Add($newRow)
            $cidrBox.Clear(); $nameBox.Clear(); $notesBox.Clear(); $cidrBox.Focus() | Out-Null
        }.GetNewClosure())

        $buttons = New-Object System.Windows.Controls.StackPanel -Property @{ Orientation='Horizontal'; HorizontalAlignment='Right'; Margin='0,10,0,0' }
        $save = New-Object System.Windows.Controls.Button -Property @{ Content='Save & Close'; MinWidth=128; Height=32; Padding='12,6'; Foreground='White'; Background='#16A34A'; FontWeight='SemiBold' }
        $saveAction = {
            $grid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null; $grid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null
            foreach ($row in @($table.Rows | Where-Object { $_.RowState -in @([System.Data.DataRowState]::Added, [System.Data.DataRowState]::Modified) })) {
                if (-not (Test-IPv4Cidr -Cidr ([string]$row['Cidr'])) -or [string]::IsNullOrWhiteSpace([string]$row['SubnetName'])) {
                    [System.Windows.MessageBox]::Show('Each new or edited row must have a valid IPv4 CIDR range and subnet name.', 'Edit Subnet') | Out-Null; return $false
                }
            }
            $state.IsSaving = $true
            try {
                $outRows = @($table.Select('', '', [System.Data.DataViewRowState]::CurrentRows) | ForEach-Object { [pscustomobject][ordered]@{ Cidr=([string]$_['Cidr']).Trim(); SubnetName=([string]$_['SubnetName']).Trim(); Notes=([string]$_['Notes']).Trim() } })
                $csvLines = @($outRows | ConvertTo-Csv -NoTypeInformation | Select-Object -Skip 1)
                $csvLines | Set-Content -LiteralPath $csvPath -Encoding UTF8
                $table.AcceptChanges(); $state.IsDirty = $false
                Set-StatusMessage -Ui $Ui -Mode 'Saved' -CustomText 'Subnet Range Saved'
                return $true
            } catch {
                [System.Windows.MessageBox]::Show("Unable to save SiteSubnets.csv:`n$($_.Exception.Message)", 'Edit Subnet') | Out-Null
                return $false
            } finally { $state.IsSaving = $false }
        }.GetNewClosure()
        $save.Add_Click({ if (& $saveAction) { $editor.Close() } }.GetNewClosure()); $buttons.Children.Add($save) | Out-Null
        [System.Windows.Controls.Grid]::SetRow($buttons, 2); $root.Children.Add($buttons) | Out-Null
        $editor.Content = $root
        $editor.Add_Closing({ param($sender,$e)
            if (-not $state.IsDirty) { return }
            $choice = [System.Windows.MessageBox]::Show('Save subnet changes before closing?', 'Unsaved Changes', [System.Windows.MessageBoxButton]::YesNoCancel, [System.Windows.MessageBoxImage]::Question)
            if ($choice -eq [System.Windows.MessageBoxResult]::Cancel) { $e.Cancel = $true; return }
            if ($choice -eq [System.Windows.MessageBoxResult]::Yes -and -not (& $saveAction)) { $e.Cancel = $true }
        }.GetNewClosure())
        # The editor is modeless, so this function returns before WPF necessarily
        # raises ContentRendered. Capture the textbox in the event handler rather
        # than relying on the function's local scope still being available.
        $editor.Add_ContentRendered({ $cidrBox.Focus() | Out-Null }.GetNewClosure())
        $editor.Show() | Out-Null
    }

    function Show-SubnetLookupDialog {
        param([hashtable]$Ui,[string]$DataRoot)

        $window = New-Object System.Windows.Window
        $window.Title = 'Lookup Subnet'
        $window.Width = 420
        $window.SizeToContent = 'Height'
        $window.WindowStartupLocation = 'CenterOwner'
        $window.ResizeMode = 'NoResize'
        $window.ShowInTaskbar = $false
        $window.Owner = [System.Windows.Window]::GetWindow($Ui.MainTabControl)

        $panel = New-Object System.Windows.Controls.StackPanel -Property @{ Margin='18' }
        $window.Content = $panel
        $prompt = New-Object System.Windows.Controls.TextBlock -Property @{ Text='Enter an IPv4 address:'; Margin='0,0,0,6' }
        $ipTextBox = New-Object System.Windows.Controls.TextBox -Property @{ MinWidth=360; Padding='6,4'; Margin='0,0,0,12' }
        $resultText = New-Object System.Windows.Controls.TextBlock -Property @{ Text=''; FontWeight='SemiBold'; TextWrapping='Wrap'; MinHeight=24; Margin='0,0,0,14' }
        $panel.Children.Add($prompt) | Out-Null
        $panel.Children.Add($ipTextBox) | Out-Null
        $panel.Children.Add($resultText) | Out-Null

        $buttonPanel = New-Object System.Windows.Controls.StackPanel -Property @{ Orientation='Horizontal'; HorizontalAlignment='Right' }
        $lookupButton = New-Object System.Windows.Controls.Button -Property @{ Content='Lookup'; MinWidth=86; Padding='14,6'; Margin='0,0,8,0'; IsDefault=$true }
        $closeButton = New-Object System.Windows.Controls.Button -Property @{ Content='Close'; MinWidth=86; Padding='14,6'; IsCancel=$true }
        $lookupButton.Add_Click({
            $ipAddress = $ipTextBox.Text.Trim()
            if (-not (ConvertTo-IPv4Bytes -IpAddress $ipAddress)) {
                $resultText.Text = 'Enter a valid IPv4 address.'
                $resultText.Foreground = [System.Windows.Media.Brushes]::Firebrick
                return
            }
            $subnetName = Resolve-SubnetName -IpAddress $ipAddress -DataRoot $DataRoot
            $resultText.Text = if ($subnetName -eq 'Unknown') { "No subnet was found for $ipAddress." } else { "Subnet: $subnetName" }
            $resultText.Foreground = if ($subnetName -eq 'Unknown') { [System.Windows.Media.Brushes]::Firebrick } else { [System.Windows.Media.Brushes]::DarkGreen }
        })
        $closeButton.Add_Click({ $window.Close() })
        $buttonPanel.Children.Add($lookupButton) | Out-Null
        $buttonPanel.Children.Add($closeButton) | Out-Null
        $panel.Children.Add($buttonPanel) | Out-Null

        $window.Add_ContentRendered({ $ipTextBox.Focus() | Out-Null })
        $window.ShowDialog() | Out-Null
    }

    function Resolve-HostIPv4Address {
        param([string]$HostName)
        if ([string]::IsNullOrWhiteSpace($HostName)) { return '' }
        try {
            $addresses = [System.Net.Dns]::GetHostAddresses($HostName.Trim()) | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork }
            if ($addresses) { return [string]$addresses[0] }
        } catch {}
        return ''
    }

    function Get-IPv4AddressFromPingReply {
        param([object]$Reply,[string]$ComputerName)
        foreach ($name in @('IPV4Address','ProtocolAddress','Address')) {
            $value = Get-FieldValue -Row $Reply -Names @($name)
            if ($value -match '^\d{1,3}(\.\d{1,3}){3}$') { return $value }
        }
        return (Resolve-HostIPv4Address -HostName $ComputerName)
    }

    function Start-ContinuousPingWindow {
        param([string]$Target)
        if ([string]::IsNullOrWhiteSpace($Target)) { return }
        try {
            if ([Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT) {
                Start-Process -FilePath 'cmd.exe' -ArgumentList @('/k','ping','-t',$Target) | Out-Null
            }
        } catch {}
    }

    function Invoke-DevicePing {
        param([string]$ComputerName,[string]$DataRoot)
        if ([string]::IsNullOrWhiteSpace($ComputerName)) { throw 'Enter or query a device before using Ping.' }

        $reply = Invoke-PingOnce -ComputerName $ComputerName -TimeoutMilliseconds 1000
        if (-not $reply -or $reply.Status -ne [System.Net.NetworkInformation.IPStatus]::Success) {
            $errorMessage = if ($reply) { [string]$reply.Status } else { 'Timed out' }
            $ipAddress = Resolve-HostIPv4Address -HostName $ComputerName
            $subnet = if (-not [string]::IsNullOrWhiteSpace($ipAddress)) { Resolve-SubnetName -IpAddress $ipAddress -DataRoot $DataRoot } else { 'Unknown' }
            $displayIpAddress = if ([string]::IsNullOrWhiteSpace($ipAddress)) { 'Unknown' } else { $ipAddress }
            return [pscustomobject]@{ HostName=$ComputerName; Success=$false; IpAddress=$displayIpAddress; ResponseTime='Timed out'; Subnet=$subnet; ErrorMessage=$errorMessage }
        }

        $ipAddress = Get-IPv4AddressFromPingReply -Reply $reply -ComputerName $ComputerName
        if ([string]::IsNullOrWhiteSpace($ipAddress)) { $ipAddress = 'Unknown' }

        $responseMs = Get-FieldValue -Row $reply -Names @('RoundtripTime','ResponseTime','Latency')
        if ([string]::IsNullOrWhiteSpace($responseMs)) { $responseMs = 'Unknown' } else { $responseMs = "$responseMs ms" }

        return [pscustomobject]@{ HostName=$ComputerName; Success=$true; IpAddress=$ipAddress; ResponseTime=$responseMs; Subnet=(Resolve-SubnetName -IpAddress $ipAddress -DataRoot $DataRoot); ErrorMessage='' }
    }

    function Show-MonitorLabelDialog {
        param([hashtable]$Ui,[pscustomobject]$ParentDevice)
        if (-not $ParentDevice) { return }

        $assetTag = ''
        $hostName = ''
        try { if ($ParentDevice.AssetTag) { $assetTag = ('' + $ParentDevice.AssetTag).Trim() } } catch {}
        try { if ($ParentDevice.Name) { $hostName = ('' + $ParentDevice.Name).Trim() } } catch {}
        if ([string]::IsNullOrWhiteSpace($assetTag)) { $assetTag = '(blank)' }
        if ([string]::IsNullOrWhiteSpace($hostName)) { $hostName = '(blank)' }

        $window = New-Object System.Windows.Window
        $window.Title = 'Monitor Label'
        $window.SizeToContent = 'WidthAndHeight'
        $window.WindowStartupLocation = 'CenterOwner'
        $window.ResizeMode = 'NoResize'
        $window.ShowInTaskbar = $false
        $window.Owner = [System.Windows.Window]::GetWindow($Ui.MainTabControl)

        $panel = New-Object System.Windows.Controls.StackPanel
        $panel.Margin = '16'
        $window.Content = $panel

        $grid = New-Object System.Windows.Controls.Grid
        $grid.Margin = '0,0,0,18'
        $grid.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='Auto' })) | Out-Null
        $grid.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='Auto' })) | Out-Null
        $grid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' })) | Out-Null
        $grid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' })) | Out-Null
        $panel.Children.Add($grid) | Out-Null

        $labelFontSize = 30
        $valueFontSize = 30
        $labelMargin = New-Object System.Windows.Thickness(0,0,14,10)
        $valueMargin = New-Object System.Windows.Thickness(0,0,0,10)

        $assetLabel = New-Object System.Windows.Controls.TextBlock -Property @{ Text='Asset:'; FontSize=$labelFontSize; Margin=$labelMargin; VerticalAlignment='Center' }
        $assetValue = New-Object System.Windows.Controls.TextBlock -Property @{ Text=$assetTag; FontSize=$valueFontSize; FontWeight='Bold'; Margin=$valueMargin; VerticalAlignment='Center' }
        $hostLabel = New-Object System.Windows.Controls.TextBlock -Property @{ Text='Hostname:'; FontSize=$labelFontSize; Margin=$labelMargin; VerticalAlignment='Center' }
        $hostValue = New-Object System.Windows.Controls.TextBlock -Property @{ Text=$hostName; FontSize=$valueFontSize; FontWeight='Bold'; Margin=$valueMargin; VerticalAlignment='Center' }

        [System.Windows.Controls.Grid]::SetRow($assetLabel, 0); [System.Windows.Controls.Grid]::SetColumn($assetLabel, 0)
        [System.Windows.Controls.Grid]::SetRow($assetValue, 0); [System.Windows.Controls.Grid]::SetColumn($assetValue, 1)
        [System.Windows.Controls.Grid]::SetRow($hostLabel, 1); [System.Windows.Controls.Grid]::SetColumn($hostLabel, 0)
        [System.Windows.Controls.Grid]::SetRow($hostValue, 1); [System.Windows.Controls.Grid]::SetColumn($hostValue, 1)
        $grid.Children.Add($assetLabel) | Out-Null
        $grid.Children.Add($assetValue) | Out-Null
        $grid.Children.Add($hostLabel) | Out-Null
        $grid.Children.Add($hostValue) | Out-Null

        $buttonPanel = New-Object System.Windows.Controls.StackPanel -Property @{ Orientation='Horizontal'; HorizontalAlignment='Right' }
        $closeButton = New-Object System.Windows.Controls.Button -Property @{ Content='Close'; MinWidth=86; Padding='14,6'; IsCancel=$true }
        $closeButton.Add_Click({ $window.Close() })
        $buttonPanel.Children.Add($closeButton) | Out-Null
        $panel.Children.Add($buttonPanel) | Out-Null

        $window.Add_ContentRendered({ $closeButton.Focus() | Out-Null })
        $window.ShowDialog() | Out-Null
    }

    function Get-RemoteDeviceSerials {
        param([string]$ComputerName,[Nullable[bool]]$PingSucceeded=$null)
        $result = [pscustomobject]@{ ComputerSerial=$null; MonitorSerials=@(); MonitorDetails=@(); Offline=$false }
        if ([string]::IsNullOrWhiteSpace($ComputerName)) { return $result }
        $online = if ($null -ne $PingSucceeded) { [bool]$PingSucceeded } else { Test-ComputerPingable -ComputerName $ComputerName }
        if (-not $online) { $result.Offline = $true; return $result }
        try {
            $bios = Get-CimInstance -ClassName Win32_BIOS -ComputerName $ComputerName -ErrorAction Stop
            if ($bios -and $bios.SerialNumber) { $result.ComputerSerial = $bios.SerialNumber.Trim() }
        } catch {}
        if (-not $result.ComputerSerial) {
            try {
                $csprod = Get-CimInstance -ClassName Win32_ComputerSystemProduct -ComputerName $ComputerName -ErrorAction Stop
                if ($csprod -and $csprod.IdentifyingNumber) { $result.ComputerSerial = $csprod.IdentifyingNumber.Trim() }
            } catch {}
        }
        try {
            # WmiMonitorID includes built-in laptop panels as well as peripherals.
            # WmiMonitorConnectionParams identifies those panels with the INTERNAL
            # video-output technology, so do not ask technicians to inventory them.
            $internalMonitorInstances = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            try {
                $connections = Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorConnectionParams -ComputerName $ComputerName -ErrorAction Stop
                foreach ($connection in @($connections)) {
                    $technology = [int64]$connection.VideoOutputTechnology
                    if (($technology -eq 2147483648 -or $technology -eq -2147483648) -and -not [string]::IsNullOrWhiteSpace($connection.InstanceName)) {
                        [void]$internalMonitorInstances.Add($connection.InstanceName.Trim())
                    }
                }
            } catch {}
            $monitorData = Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ComputerName $ComputerName -ErrorAction Stop
            foreach ($m in $monitorData) {
                if (-not [string]::IsNullOrWhiteSpace($m.InstanceName) -and $internalMonitorInstances.Contains($m.InstanceName.Trim())) { continue }
                $serial = Convert-WmiIdToString -Id $m.SerialNumberID
                $name = Convert-WmiIdToString -Id $m.UserFriendlyName
                $manufacturer = Convert-WmiIdToString -Id $m.ManufacturerName
                $productCode = Convert-WmiIdToString -Id $m.ProductCodeID
                $serialText = if ([string]::IsNullOrWhiteSpace($serial)) { '' } else { $serial.Trim() }
                # A zero/placeholder EDID serial cannot be matched reliably and is
                # commonly exposed by internal panels when connection data is absent.
                $hasTrackableSerial = -not [string]::IsNullOrWhiteSpace($serialText) -and $serialText -notmatch '^(?i:0+|unknown|none|n/?a)$'
                if ($hasTrackableSerial) { $result.MonitorSerials += $serialText }
                $detail = [pscustomobject]@{
                    Type='Monitor'; Name=$name; Manufacturer=$manufacturer; ProductCode=$productCode; Serial=$serialText
                    ManufactureWeek=$m.WeekOfManufacture; ManufactureYear=$m.YearOfManufacture; InstanceName=$m.InstanceName; Active=$m.Active
                }
                if ($hasTrackableSerial) { $result.MonitorDetails += $detail }
            }
        } catch {}
        return $result
    }

    function Reset-AssociatedSerialValidation {
        param([object[]]$Items)
        foreach ($item in @($Items)) {
            if (-not $item) { continue }
            $item.SerialForeground = '#1F2937'
            $item.SerialToolTip = ''
        }
    }

    function Apply-AssociatedDeviceValidation {
        param([object[]]$Items,[pscustomobject]$WmiData)
        if (-not $WmiData) { return }
        $computerTypes = @('COMPUTER','DESKTOP','LAPTOP','TABLET','THIN CLIENT','TANGENT')
        $monitorSerials = @()
        try { if ($WmiData.MonitorSerials) { $monitorSerials = @($WmiData.MonitorSerials) } } catch {}
        $computerSerial = ''
        try { if ($WmiData.ComputerSerial) { $computerSerial = $WmiData.ComputerSerial.Trim() } } catch {}
        Reset-AssociatedSerialValidation -Items $Items
        foreach ($item in @($Items)) {
            if (-not $item -or [string]::IsNullOrWhiteSpace($item.Serial)) { continue }
            $targets = @()
            $tooltip = ''
            $type = if ($item.Type) { $item.Type.Trim().ToUpper() } else { '' }
            if ($computerTypes -contains $type) {
                if ($computerSerial) { $targets = @($computerSerial.Trim().ToUpper()); $tooltip = "Detected computer serial: $computerSerial" }
                else { $tooltip = 'No computer serial retrieved from WMI.' }
            } elseif ($type -eq 'MONITOR') {
                foreach ($m in $monitorSerials) { if ($m) { $targets += $m.Trim().ToUpper() } }
                if ($targets.Count -gt 0) { $tooltip = 'Detected monitor serials: ' + ($monitorSerials -join ', ') }
                else { $tooltip = 'No monitor serials retrieved from WMI/EDID.' }
            } else { continue }
            $isMatch = $false
            foreach ($target in $targets) { if ($item.Serial.Trim().ToUpper() -eq $target) { $isMatch = $true; break } }
            $item.SerialForeground = if ($isMatch) { '#228B22' } else { '#CD5C5C' }
            $item.SerialToolTip = $tooltip
        }
    }

    function Get-ConnectedMonitorDetailBySerial {
        param([object[]]$MonitorDetails,[string]$Serial)
        if ([string]::IsNullOrWhiteSpace($Serial)) { return $null }
        $target = $Serial.Trim().ToUpper()
        $compactTarget = ($target -replace '[-\s]','')
        foreach ($detail in @($MonitorDetails)) {
            if (-not $detail -or [string]::IsNullOrWhiteSpace($detail.Serial)) { continue }
            $detailSerial = $detail.Serial.Trim().ToUpper()
            $compactDetailSerial = ($detailSerial -replace '[-\s]','')
            if ($detailSerial -eq $target -or $compactDetailSerial -eq $compactTarget) { return $detail }
        }
        return $null
    }

    function Get-UnlinkedMonitorSerials {
        param([object[]]$Items,[object[]]$MonitorSerials)
        $linked = New-Object System.Collections.ArrayList
        foreach ($item in @($Items)) {
            if (-not $item -or $item.Type -ne 'Monitor' -or [string]::IsNullOrWhiteSpace($item.Serial)) { continue }
            $normalized = $item.Serial.Trim().ToUpper()
            if (-not $linked.Contains($normalized)) { [void]$linked.Add($normalized) }
        }
        $missing = New-Object System.Collections.ArrayList
        foreach ($serial in @($MonitorSerials)) {
            if ([string]::IsNullOrWhiteSpace($serial)) { continue }
            $normalized = $serial.Trim().ToUpper()
            if (-not $linked.Contains($normalized) -and -not $missing.Contains($normalized)) { [void]$missing.Add($normalized) }
        }
        return $missing
    }

    function Validate-AssociatedDevices {
        param([hashtable]$Ui,[pscustomobject]$ParentDevice,[pscustomobject]$Inventory,[string]$ResolvedXamlPath)
        if (-not $ParentDevice -or [string]::IsNullOrWhiteSpace($ParentDevice.Name)) { [System.Windows.MessageBox]::Show('Enter a device name before validating.','Validate Devices') | Out-Null; return }
        $pingable = Test-ComputerPingable -ComputerName $ParentDevice.Name
        if (-not $pingable) { [System.Windows.MessageBox]::Show('Device is not pingable.','Validate Devices') | Out-Null; return }
        $wmiData = Get-RemoteDeviceSerials -ComputerName $ParentDevice.Name -PingSucceeded $pingable
        if ($wmiData.Offline) { [System.Windows.MessageBox]::Show('Device is not pingable.','Validate Devices') | Out-Null; return }
        $items = @($Ui.AssociatedDevicesDataGrid.ItemsSource)
        Apply-AssociatedDeviceValidation -Items $items -WmiData $wmiData
        $Ui.AssociatedDevicesDataGrid.Items.Refresh()
        $missingMonitors = @(Get-UnlinkedMonitorSerials -Items $items -MonitorSerials @($wmiData.MonitorSerials))
        if ($missingMonitors.Count -gt 0) {
            $serialToLink = $missingMonitors | Select-Object -First 1
            $changed = Show-AddPeripheralDialog -Ui $Ui -ParentDevice $ParentDevice -Inventory $Inventory -ResolvedXamlPath $ResolvedXamlPath -DefaultSearchText $serialToLink -InfoMessage 'This monitor is connected but not linked. Click Add to link if it is found in inventory.' -ConnectedMonitorDetails @($wmiData.MonitorDetails)
            if ($changed) { $Ui.AssociatedDevicesDataGrid.ItemsSource = Build-AssociatedDevices -Device $ParentDevice -Inventory $Inventory }
        }
    }

    function Show-AddPeripheralDialog {
        param([hashtable]$Ui,[pscustomobject]$ParentDevice,[pscustomobject]$Inventory,[string]$ResolvedXamlPath,[string]$DefaultSearchText='',[string]$InfoMessage='',[object[]]$ConnectedMonitorDetails=@())
        if (-not $ParentDevice) { return $false }
        $associationParent = Get-PeripheralAssociationParent -ParentDevice $ParentDevice -Inventory $Inventory
        $window = New-Object System.Windows.Window
        $window.Title = 'Add Peripheral (Name/Asset/Serial)'
        $window.SizeToContent = 'WidthAndHeight'
        $window.WindowStartupLocation = 'CenterOwner'
        $window.ResizeMode = 'NoResize'
        $window.Owner = [System.Windows.Window]::GetWindow($Ui.MainTabControl)

        $panel = New-Object System.Windows.Controls.StackPanel
        $panel.Margin = '12'
        $window.Content = $panel
        $panel.Children.Add((New-Object System.Windows.Controls.TextBlock -Property @{ Text='Universal Search (name / asset / serial):'; Margin='0,0,0,4' })) | Out-Null
        if (-not [string]::IsNullOrWhiteSpace($InfoMessage)) { $panel.Children.Add((New-Object System.Windows.Controls.TextBlock -Property @{ Text=$InfoMessage; Foreground='#B45309'; TextWrapping='Wrap'; Margin='0,0,0,8' })) | Out-Null }
        $txt = New-Object System.Windows.Controls.TextBox
        $txt.MinWidth = 320
        $txt.Text = $DefaultSearchText
        $txt.Margin = '0,0,0,6'
        $panel.Children.Add($txt) | Out-Null
        $hint = New-Object System.Windows.Controls.TextBlock -Property @{ Text='Press Enter to search by cart name, asset tag, or serial number.'; Foreground='#64748B'; Margin='0,0,0,8' }
        $panel.Children.Add($hint) | Out-Null
        $previewGroup = New-Object System.Windows.Controls.GroupBox -Property @{ Header='Peripheral Preview'; Margin='0,0,0,10'; Padding='10' }
        $previewGrid = New-Object System.Windows.Controls.Grid
        $previewGrid.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='Auto' })) | Out-Null
        $previewGrid.ColumnDefinitions.Add((New-Object System.Windows.Controls.ColumnDefinition -Property @{ Width='*' })) | Out-Null
        $previewGroup.Content = $previewGrid
        $panel.Children.Add($previewGroup) | Out-Null

        $previewValues = @{}
        $addPreviewRow = {
            param([int]$Row,[string]$Label,[string]$Key)
            $previewGrid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition -Property @{ Height='Auto' })) | Out-Null
            $lbl = New-Object System.Windows.Controls.TextBlock -Property @{ Text=$Label; Margin='0,0,28,4' }
            [System.Windows.Controls.Grid]::SetRow($lbl,$Row); [System.Windows.Controls.Grid]::SetColumn($lbl,0)
            $previewGrid.Children.Add($lbl) | Out-Null
            $val = New-Object System.Windows.Controls.TextBlock -Property @{ Text=''; Margin='0,0,0,4' }
            [System.Windows.Controls.Grid]::SetRow($val,$Row); [System.Windows.Controls.Grid]::SetColumn($val,1)
            $previewGrid.Children.Add($val) | Out-Null
            $previewValues[$Key] = $val
        }
        & $addPreviewRow 0 'Type:' 'Type'
        & $addPreviewRow 1 'Name:' 'Name'
        & $addPreviewRow 2 'Parent:' 'Parent'
        & $addPreviewRow 3 'Asset Tag:' 'AssetTag'
        & $addPreviewRow 4 'Serial Number:' 'Serial'
        & $addPreviewRow 5 'RITM:' 'RITM'
        & $addPreviewRow 6 'Retire:' 'Retire'
        & $addPreviewRow 7 'Manufacturer:' 'Manufacturer'
        & $addPreviewRow 8 'Product Code:' 'ProductCode'
        & $addPreviewRow 9 'Manufactured:' 'Manufactured'
        & $addPreviewRow 10 'WMI Instance:' 'InstanceName'
        & $addPreviewRow 11 'Active:' 'Active'
        $buttons = New-Object System.Windows.Controls.StackPanel -Property @{ Orientation='Horizontal'; HorizontalAlignment='Right' }
        $addButton = New-Object System.Windows.Controls.Button -Property @{ Content='Add'; IsEnabled=$false; Margin='0,0,8,0'; MinWidth=90 }
        $cancelButton = New-Object System.Windows.Controls.Button -Property @{ Content='Cancel'; MinWidth=90 }
        $buttons.Children.Add($addButton) | Out-Null
        $buttons.Children.Add($cancelButton) | Out-Null
        $panel.Children.Add($buttons) | Out-Null

        $lookupResult = $null
        $updatePreview = {
            param($result)
            $lookupResult = $result
            foreach ($value in $previewValues.Values) { $value.Text = '' }
            if (-not $result -or -not $result.Candidate) {
                $previewValues.Type.Text = if ($result -and $result.NormalizedInput) { '(not found in inventory)' } else { '' }
                $detail = $null
                if ($result -and $result.NormalizedInput) { $detail = Get-ConnectedMonitorDetailBySerial -MonitorDetails $ConnectedMonitorDetails -Serial $result.NormalizedInput }
                if (-not $detail) { $detail = Get-ConnectedMonitorDetailBySerial -MonitorDetails $ConnectedMonitorDetails -Serial $txt.Text }
                if ($detail) {
                    $previewValues.Type.Text = 'Connected monitor (not in inventory)'
                    $previewValues.Name.Text = $detail.Name
                    $previewValues.Serial.Text = $detail.Serial
                    $previewValues.Manufacturer.Text = $detail.Manufacturer
                    $previewValues.ProductCode.Text = $detail.ProductCode
                    $previewValues.Manufactured.Text = if ($detail.ManufactureYear) { "Week $($detail.ManufactureWeek), $($detail.ManufactureYear)" } else { '' }
                    $previewValues.InstanceName.Text = $detail.InstanceName
                    $previewValues.Active.Text = $detail.Active
                }
                $addButton.IsEnabled = $false
                return
            }
            $c = $result.Candidate
            $proposedName = Get-ProposedPeripheralName -Candidate $c -ParentDevice $ParentDevice
            if ([string]::IsNullOrWhiteSpace($proposedName)) { $proposedName = $c.Name }
            $proposedParent = $associationParent.AssetTag
            $currentParentDisplay = Get-ParentPreviewDisplay -Token $c.Parent -FallbackParent $ParentDevice -Inventory $Inventory
            $proposedParentDisplay = Get-ParentPreviewDisplay -Token $proposedParent -FallbackParent $ParentDevice -Inventory $Inventory
            $previewValues.Type.Text = $c.DetectedType
            $previewValues.Name.Text = if ($c.Name -ne $proposedName) { "$($c.Name)     ---->     $proposedName" } else { $c.Name }
            $previewValues.Parent.Text = if ($currentParentDisplay -ne $proposedParentDisplay) { "$currentParentDisplay     ---->     $proposedParentDisplay" } else { $currentParentDisplay }
            $previewValues.AssetTag.Text = $c.AssetTag
            $previewValues.Serial.Text = $c.Serial
            $previewValues.RITM.Text = $c.RITM
            $previewValues.Retire.Text = $c.RetireDate
            $detail = Get-ConnectedMonitorDetailBySerial -MonitorDetails $ConnectedMonitorDetails -Serial $c.Serial
            if ($detail) {
                $previewValues.Manufacturer.Text = $detail.Manufacturer
                $previewValues.ProductCode.Text = $detail.ProductCode
                $previewValues.Manufactured.Text = if ($detail.ManufactureYear) { "Week $($detail.ManufactureWeek), $($detail.ManufactureYear)" } else { '' }
                $previewValues.InstanceName.Text = $detail.InstanceName
                $previewValues.Active.Text = $detail.Active
            }
            $addButton.IsEnabled = $true
        }

        $txt.Add_TextChanged({ $lookupResult = $null; foreach ($value in $previewValues.Values) { $value.Text = '' }; $addButton.IsEnabled = $false })
        $txt.Add_KeyDown({
            if ($_.Key -eq [System.Windows.Input.Key]::Enter -or $_.Key -eq [System.Windows.Input.Key]::Return) {
                $_.Handled = $true
                $query = ConvertFrom-AddPeripheralScan -Raw $txt.Text
                if ($query -cne $txt.Text) {
                    $txt.Text = $query
                    $txt.CaretIndex = $txt.Text.Length
                }
                $result = Resolve-AssociatedPeripheralLookup -Query $query -Inventory $Inventory
                & $updatePreview $result
            }
        })
        $cancelButton.Add_Click({ $window.DialogResult = $false; $window.Close() })
        $addButton.Add_Click({
            $result = $lookupResult
            if (-not $result) { $result = Resolve-AssociatedPeripheralLookup -Query $txt.Text -Inventory $Inventory; & $updatePreview $result }
            if (-not $result -or -not $result.Candidate) { return }
            $target = $result.Candidate
            $oldParent = $target.Parent
            $oldName = $target.Name
            $newName = Get-ProposedPeripheralName -Candidate $target -ParentDevice $ParentDevice
            if ([string]::IsNullOrWhiteSpace($newName)) { $newName = $target.Name }
            foreach ($collectionName in @('Monitors','Carts','Mics','Scanners')) {
                foreach ($row in $Inventory.$collectionName) {
                    $at = Get-FieldValue -Row $row -Names @('asset_tag')
                    if ($at -and $target.AssetTag -and $at.Trim().ToUpper() -eq $target.AssetTag.Trim().ToUpper()) {
                        Set-RowFieldValue -Row $row -Name 'u_parent_asset' -Value $associationParent.AssetTag
                        Set-RowFieldValue -Row $row -Name 'name' -Value $newName
                    }
                }
            }
            Add-CmdbAssociationUpdate -ResolvedXamlPath $ResolvedXamlPath -Candidate $target -OldParent $oldParent -NewParent $associationParent.AssetTag -OldName $oldName -NewName $newName -Action 'Link' -Inventory $Inventory
            Build-InventoryIndices -Inventory $Inventory
            $window.DialogResult = $true
            $window.Close()
        })
        if (-not [string]::IsNullOrWhiteSpace($DefaultSearchText)) { $result = Resolve-AssociatedPeripheralLookup -Query $DefaultSearchText -Inventory $Inventory; & $updatePreview $result }
        $window.Add_ContentRendered({
            $txt.Focus() | Out-Null
            $txt.CaretIndex = $txt.Text.Length
        })
        $null = $window.ShowDialog()
        return [bool]$window.DialogResult
    }

    function Get-CmdbLink {
        param([string]$DeviceType,[string]$AssetTag)
        if ([string]::IsNullOrWhiteSpace($AssetTag)) { return '' }

        $assetValue = $AssetTag.Trim()
        $innerPath = $null
        $peripheralTypes = @('Monitor','Mic','Scanner','Microphone')
        $computerTypes = @('Computer','Tangent','Desktop','Laptop','Thin Client')

        if ($peripheralTypes -contains $DeviceType) {
            $innerPath = 'cmdb_ci_peripheral_list.do?sysparm_first_row=1&sysparm_query=GOTOasset_tagLIKE{0}&sysparm_query_encoded=GOTOasset_tagLIKE{0}&sysparm_view='
        } elseif ($computerTypes -contains $DeviceType) {
            $innerPath = 'cmdb_ci_computer_list.do?sysparm_first_row=1&sysparm_query=companyINjavascript:new inccompanysearchChange().getFilter();^GOTOasset_tagLIKE{0}&sysparm_query_encoded=companyINjavascript:new inccompanysearchChange().getFilter();^GOTOasset_tagLIKE{0}&sysparm_view='
        } elseif ($DeviceType -eq 'Cart') {
            $innerPath = 'u_cmdb_ci_mobile_carts_list.do?sysparm_first_row=1&sysparm_query=companyINjavascript:new inccompanysearchChange().getFilter();^operational_status!=6^GOTOasset_tagLIKE{0}&sysparm_query_encoded=companyINjavascript:new inccompanysearchChange().getFilter();^operational_status!=6^GOTOasset_tagLIKE{0}&sysparm_view='
        }

        if (-not $innerPath) { return '' }
        $expandedInnerPath = [string]::Format($innerPath,$assetValue)
        $encodedInnerPath = [System.Uri]::EscapeDataString($expandedInnerPath)
        return "https://healthbc.service-now.com/nav_to.do?uri=$encodedInnerPath"
    }

    function Build-QueryData {
        param([pscustomobject]$Device,[pscustomobject]$Inventory)
        return [pscustomobject]@{ Device=$Device; Associated=(Build-AssociatedDevices -Device $Device -Inventory $Inventory); Nearby=(Build-NearbyDevices -Device $Device -Inventory $Inventory) }
    }

    function Get-NearbyScopeKey {
        param([string]$Location)
        $normalized = Normalize-LocationValue -Value $Location
        if ([string]::IsNullOrWhiteSpace($normalized)) { return $null }
        return $normalized
    }

    function Ensure-NearbyState {
        if (-not $script:AppState) { return }
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'ActiveNearbyScopes') -or -not $script:AppState.ActiveNearbyScopes) {
            $script:AppState | Add-Member -NotePropertyName ActiveNearbyScopes -NotePropertyValue (New-Object 'System.Collections.Generic.HashSet[string]') -Force
        }
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyIpCache') -or -not $script:AppState.NearbyIpCache) {
            $script:AppState | Add-Member -NotePropertyName NearbyIpCache -NotePropertyValue (New-Object 'System.Collections.Generic.Dictionary[string,string]') -Force
        }
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyHostColorCache') -or -not $script:AppState.NearbyHostColorCache) {
            $script:AppState | Add-Member -NotePropertyName NearbyHostColorCache -NotePropertyValue (New-Object 'System.Collections.Generic.Dictionary[string,string]') -Force
        }
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyRoundedTodayAssetTags') -or -not $script:AppState.NearbyRoundedTodayAssetTags) {
            $script:AppState | Add-Member -NotePropertyName NearbyRoundedTodayAssetTags -NotePropertyValue (New-Object 'System.Collections.Generic.HashSet[string]') -Force
        }
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyRoundedEventsByAsset') -or -not $script:AppState.NearbyRoundedEventsByAsset) {
            $script:AppState | Add-Member -NotePropertyName NearbyRoundedEventsByAsset -NotePropertyValue (New-Object 'System.Collections.Generic.Dictionary[string,object]') -Force
        }
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyLastRoundedEventsByAsset') -or -not $script:AppState.NearbyLastRoundedEventsByAsset) {
            $script:AppState | Add-Member -NotePropertyName NearbyLastRoundedEventsByAsset -NotePropertyValue (New-Object 'System.Collections.Generic.Dictionary[string,object]') -Force
        }
        if (-not ($script:AppState.PSObject.Properties.Name -contains 'NearbyRoundedWeekEventsByAsset') -or -not $script:AppState.NearbyRoundedWeekEventsByAsset) {
            $script:AppState | Add-Member -NotePropertyName NearbyRoundedWeekEventsByAsset -NotePropertyValue (New-Object 'System.Collections.Generic.Dictionary[string,object]') -Force
        }
    }

    function Get-NearbyPingCacheKey {
        param([string]$HostName)
        if ([string]::IsNullOrWhiteSpace($HostName)) { return $null }
        return $HostName.Trim().ToUpperInvariant()
    }

    function Get-NearbyCachedValue {
        param([string]$HostName,[string]$CacheName)
        Ensure-NearbyState
        $key = Get-NearbyPingCacheKey -HostName $HostName
        if (-not $key -or -not $script:AppState -or -not ($script:AppState.PSObject.Properties.Name -contains $CacheName)) { return '' }
        $cache = $script:AppState.PSObject.Properties[$CacheName].Value
        if (-not $cache) { return '' }
        if ($cache.ContainsKey($key)) { return [string]$cache[$key] }
        return ''
    }

    function Set-NearbyCachedValue {
        param([string]$HostName,[string]$CacheName,[string]$Value)
        Ensure-NearbyState
        $key = Get-NearbyPingCacheKey -HostName $HostName
        if (-not $key -or -not $script:AppState -or -not ($script:AppState.PSObject.Properties.Name -contains $CacheName)) { return }
        $cache = $script:AppState.PSObject.Properties[$CacheName].Value
        if (-not $cache) { return }
        if ($cache.ContainsKey($key)) { $cache[$key] = $Value }
        else { $cache.Add($key, $Value) }
    }

    function Get-NearbySubnetValue {
        param([string]$IpAddress,[string]$DataRoot)
        if ([string]::IsNullOrWhiteSpace($IpAddress)) { return '' }
        try { return Resolve-SubnetName -IpAddress $IpAddress -DataRoot $DataRoot } catch { return 'Unknown' }
    }

    function Add-NearbyScope {
        param([pscustomobject]$Device)
        if (-not $Device) { return $false }
        Ensure-NearbyState
        if (-not $script:AppState -or -not $script:AppState.ActiveNearbyScopes) { return $false }
        $key = Get-NearbyScopeKey -Location $Device.Location
        if (-not $key) { return $false }
        return $script:AppState.ActiveNearbyScopes.Add($key)
    }

    function Test-DeviceInNearbyScope {
        param([pscustomobject]$Device)
        if (-not $Device) { return $false }
        Ensure-NearbyState
        if (-not $script:AppState -or -not $script:AppState.ActiveNearbyScopes -or $script:AppState.ActiveNearbyScopes.Count -eq 0) { return $false }
        $key = Get-NearbyScopeKey -Location $Device.Location
        if (-not $key) { return $false }
        return $script:AppState.ActiveNearbyScopes.Contains($key)
    }

    function Build-NearbyDevices {
        param([pscustomobject]$Device,[pscustomobject]$Inventory)
        if (-not $Inventory -or -not $Inventory.Computers) { return @() }
        Ensure-NearbyState
        $rows = @()
        $seenAssetTags = @{}
        foreach ($row in @($Inventory.Computers)) {
            $computer = ConvertTo-DeviceRecord -Row $row -DetectedType 'Computer'
            if (-not (Test-DeviceInNearbyScope -Device $computer)) { continue }
            $assetKey = if ($computer.AssetTag) { $computer.AssetTag.Trim().ToUpperInvariant() } else { '' }
            if (-not [string]::IsNullOrWhiteSpace($assetKey)) {
                if ($seenAssetTags.ContainsKey($assetKey)) { continue }
                $seenAssetTags[$assetKey] = $true
            }
            $csvRoundedEvent = $null
            if (-not [string]::IsNullOrWhiteSpace($assetKey) -and $script:AppState.NearbyLastRoundedEventsByAsset -and $script:AppState.NearbyLastRoundedEventsByAsset.ContainsKey($assetKey)) {
                $csvRoundedEvent = $script:AppState.NearbyLastRoundedEventsByAsset[$assetKey]
            }
            $lastRoundedDate = if ($csvRoundedEvent) { $csvRoundedEvent.Timestamp } else { Parse-DateLoose -Value $computer.LastRounded }
            $lastRoundedText = if ($csvRoundedEvent) { $csvRoundedEvent.Timestamp.ToString('dd MMMM yyyy') } else { Format-DateLong $computer.LastRounded }
            $daysAgo = ''
            if ($lastRoundedDate) {
                $daysAgo = [int]((Get-Date).Date - $lastRoundedDate.Date).TotalDays
            }
            $lastRoundedBackground = Get-RoundingStatusBackground -RoundedDate $lastRoundedDate
            $maintenanceType = Get-FieldValue -Row $row -Names @('u_device_rounding','MaintenanceType')
            $roundingFlag = ([string]$maintenanceType).Trim()
            $isToday = (-not [string]::IsNullOrWhiteSpace($assetKey)) -and $script:AppState.NearbyRoundedTodayAssetTags -and $script:AppState.NearbyRoundedTodayAssetTags.Contains($assetKey)
            $isExcluded = $roundingFlag -match '^(?i)Excluded$'
            $isCriticalClinical = $roundingFlag -match '^(?i)Critical Clinical$'
            $isRecent = $false
            if ($lastRoundedDate -and $daysAgo -is [int]) { $isRecent = ($daysAgo -ge 1 -and $daysAgo -le 35) }
            $qualifyingRoundedEvent = Get-NearbyQualifyingRoundedEvent -AssetKey $assetKey -IsCriticalClinical:$isCriticalClinical
            $csvRoundedRow = if ($qualifyingRoundedEvent) { $qualifyingRoundedEvent.Row } else { $null }
            $isNearbyAdded = Test-RoundingEventAddedNearby -Row $csvRoundedRow
            $csvStatus = if ($csvRoundedRow -and $csvRoundedRow.PSObject.Properties.Name -contains 'CheckStatus' -and -not [string]::IsNullOrWhiteSpace([string]$csvRoundedRow.CheckStatus)) { [string]$csvRoundedRow.CheckStatus } else { 'Complete' }
            # RoundingEvents is authoritative after a location edit because the
            # inventory export remains unchanged until its next refresh.
            $nearbyLocation = if ($isNearbyAdded -and -not [string]::IsNullOrWhiteSpace([string]$csvRoundedRow.Location)) { [string]$csvRoundedRow.Location } else { $computer.Location }
            $nearbyBuilding = if ($isNearbyAdded -and -not [string]::IsNullOrWhiteSpace([string]$csvRoundedRow.Building)) { [string]$csvRoundedRow.Building } else { $computer.Building }
            $nearbyFloor = if ($isNearbyAdded -and -not [string]::IsNullOrWhiteSpace([string]$csvRoundedRow.Floor)) { [string]$csvRoundedRow.Floor } else { $computer.Floor }
            $nearbyRoom = if ($isNearbyAdded -and -not [string]::IsNullOrWhiteSpace([string]$csvRoundedRow.Room)) { [string]$csvRoundedRow.Room } else { $computer.Room }
            $nearbyDepartment = if ($isNearbyAdded -and -not [string]::IsNullOrWhiteSpace([string]$csvRoundedRow.Department)) { [string]$csvRoundedRow.Department } else { $computer.Department }
            $status = '-'
            $isStatusEditable = $true
            if ($isNearbyAdded) {
                $status = $csvStatus
                $isStatusEditable = $false
            }
            $rows += [pscustomobject]@{
                HostName=$computer.Name
                IPAddress=(Get-NearbyCachedValue -HostName $computer.Name -CacheName 'NearbyIpCache')
                Subnet=(Get-NearbySubnetValue -IpAddress (Get-NearbyCachedValue -HostName $computer.Name -CacheName 'NearbyIpCache') -DataRoot $script:AppState.DataRoot)
                AssetTag=$computer.AssetTag
                Serial=$computer.Serial
                Location=$nearbyLocation
                Building=$nearbyBuilding
                Floor=$nearbyFloor
                Room=$nearbyRoom
                Department=$nearbyDepartment
                MaintenanceType=(Get-MaintenanceTypeOrDefault -MaintenanceType $maintenanceType -DeviceName $computer.Name)
                LastRounded=$lastRoundedText
                # Keep the display text user-friendly while exposing strongly typed
                # values for WPF's column sorter. Sorting the formatted date (or a
                # mixture of integer and empty-string DaysAgo values) is lexical.
                LastRoundedSort=$(if ($lastRoundedDate) { [datetime]$lastRoundedDate } else { [datetime]::MinValue })
                LastRoundedBackground=$lastRoundedBackground
                LastRoundedForeground=$(if ($isToday -or (Get-RoundingStatus -RoundedDate $lastRoundedDate) -eq 'Green') { '#15803D' } else { '#000000' })
                DaysAgo=$daysAgo
                DaysAgoSort=$(if ($lastRoundedDate) { [int]$daysAgo } else { [int]::MaxValue })
                IsRoundedToday=$isToday
                IsExcluded=$isExcluded
                IsCriticalClinical=$isCriticalClinical
                IsRecentlyRounded=$isRecent
                RowForeground=$(if ($isToday) { '#808080' } else { '#000000' })
                Status=$status
                StatusOptions=@('-','Inaccessible - Asset not found','Inaccessible - In storage','Inaccessible - In use by Customer','Inaccessible - Laptop is not onsite','Inaccessible - Other','Inaccessible - Restricted area','Inaccessible - Room locked - Card Swipe','Inaccessible - Room locked - Key Lock','Inaccessible - Under renovation','Inaccessible - User working at home')
                IsStatusEditable=$isStatusEditable
                PingStatus=(Get-NearbyCachedValue -HostName $computer.Name -CacheName 'NearbyHostColorCache')
                Device=$computer
            }
        }
        return @($rows | Sort-Object Location,Building,Floor,Room,HostName)
    }

    function Update-NearbySummary {
        param([hashtable]$Ui)
        Ensure-NearbyState
        $scopeCount = if ($script:AppState -and $script:AppState.ActiveNearbyScopes) { $script:AppState.ActiveNearbyScopes.Count } else { 0 }
        $rowCount = 0
        try { $rowCount = @($Ui.NearbyDataGrid.ItemsSource).Count } catch {}
        $text = "Nearby Scope (Location): $scopeCount"
        if ($rowCount -gt 0) { $text += " - Showing $rowCount" }
        Set-ControlText -Control $Ui.NearbyScopeSummaryText -Value $text
        if ($Ui.ShowAllNearbyButton) {
            $isIsolated = $script:AppState -and $script:AppState.NearbyIsolatedHostNames -and $script:AppState.NearbyIsolatedHostNames.Count -gt 0
            $Ui.ShowAllNearbyButton.Content = if ($isIsolated) { 'Restore' } else { 'Show All' }
        }
    }

    function Update-NearbyCheckboxLabels {
        param([hashtable]$Ui,[object[]]$Rows)
        if (-not $Ui) { return }
        $allRows = @($Rows | Where-Object { $_ })
        if ($Ui.TodaysRoundedCheckBox) { Set-ControlText -Control $Ui.TodaysRoundedCheckBox -Value ("Rounded Today ({0})" -f @($allRows | Where-Object { $_.IsRoundedToday }).Count) }
        if ($Ui.ExcludedCheckBox) { Set-ControlText -Control $Ui.ExcludedCheckBox -Value ("Excluded ({0})" -f @($allRows | Where-Object { $_.IsExcluded }).Count) }
        if ($Ui.RecentlyRoundedCheckBox) { Set-ControlText -Control $Ui.RecentlyRoundedCheckBox -Value ("Recently Rounded ({0})" -f @($allRows | Where-Object { $_.IsRecentlyRounded }).Count) }
        if ($Ui.CriticalClinicalCheckBox) { Set-ControlText -Control $Ui.CriticalClinicalCheckBox -Value ("Critical Clinical ({0})" -f @($allRows | Where-Object { $_.IsCriticalClinical }).Count) }
        if ($Ui.ShowAllNearbyCheckBox) { Set-ControlText -Control $Ui.ShowAllNearbyCheckBox -Value ("Show All ({0})" -f $allRows.Count) }
    }

    function Test-NearbyRowVisible {
        param([hashtable]$Ui,[object]$Row)
        if (-not $Row) { return $false }
        if ($script:AppState -and $script:AppState.NearbyIsolatedHostNames -and $script:AppState.NearbyIsolatedHostNames.Count -gt 0) {
            $hostKey = ([string]$Row.HostName).Trim().ToUpperInvariant()
            if ([string]::IsNullOrWhiteSpace($hostKey) -or -not $script:AppState.NearbyIsolatedHostNames.Contains($hostKey)) { return $false }
        }
        if ($Row.IsRoundedToday -and $Ui.TodaysRoundedCheckBox -and -not [bool]$Ui.TodaysRoundedCheckBox.IsChecked) { return $false }
        if ($Row.IsExcluded -and $Ui.ExcludedCheckBox -and -not [bool]$Ui.ExcludedCheckBox.IsChecked) { return $false }
        if ($Row.IsCriticalClinical -and $Ui.CriticalClinicalCheckBox -and -not [bool]$Ui.CriticalClinicalCheckBox.IsChecked) { return $false }
        $criticalOverride = $Row.IsCriticalClinical -and $Ui.CriticalClinicalCheckBox -and [bool]$Ui.CriticalClinicalCheckBox.IsChecked
        if ($Row.IsRecentlyRounded -and -not $criticalOverride -and $Ui.RecentlyRoundedCheckBox -and -not [bool]$Ui.RecentlyRoundedCheckBox.IsChecked) { return $false }
        return $true
    }

    function Request-NearbyColumnLayout {
        param([hashtable]$Ui)
        $script:AppState.NearbyColumnsAutoFitPending = $true
        if ($Ui.NearbyDataGrid.IsVisible -and $script:NearbyColumnLayoutTimer) {
            # Coalesce refresh and resize notifications; let input and rendering run first.
            $script:NearbyColumnLayoutTimer.Stop()
            $script:NearbyColumnLayoutTimer.Start()
        }
    }

    function AutoFit-NearbyColumns {
        param([hashtable]$Ui)
        if (-not $Ui -or -not $Ui.NearbyDataGrid) { return }

        $grid = $Ui.NearbyDataGrid
        # A hidden tab has no usable viewport. Leave the request pending until shown.
        if (-not $grid.IsVisible -or $grid.ActualWidth -le 0) { return }
        $script:AppState.NearbyColumnsAutoFitPending = $false
        $viewer = Find-VisualChildByType -Root $grid -Type ([System.Windows.Controls.ScrollViewer])
        $available = if ($viewer -and $viewer.ViewportWidth -gt 0) { $viewer.ViewportWidth } else { $grid.ActualWidth - 17 }
        $available = [Math]::Max(0, $available - 2)

        if (-not $script:NearbyNaturalColumnWidths) {
            # Measure all bound values, including rows outside the virtualized viewport.
            $measure = New-Object System.Windows.Controls.TextBlock
            $measure.FontFamily = $grid.FontFamily
            $measure.FontSize = 13
            $infinite = New-Object System.Windows.Size -ArgumentList ([double]::PositiveInfinity), ([double]::PositiveInfinity)
            $widths = @{}
            foreach ($column in @($grid.Columns)) {
                if ([string]$column.Header -eq 'Status') {
                    # Reserve enough space for the longest option even before it is selected.
                    $measure.Text = 'Inaccessible - Room locked - Card Swipe'
                    $measure.Measure($infinite)
                    $desired = [Math]::Max($column.MinWidth, [Math]::Ceiling($measure.DesiredSize.Width + 32))
                } elseif ([string]$column.Header -eq 'Location') {
                    $desired = $column.MinWidth
                } else {
                    $measure.Text = [string]$column.Header
                    $measure.Measure($infinite)
                    $desired = [Math]::Max($column.MinWidth, $measure.DesiredSize.Width + 14)
                    $property = if ($column -is [System.Windows.Controls.DataGridBoundColumn]) { [string]$column.Binding.Path.Path } else { 'Status' }
                    $seenValues = New-Object 'System.Collections.Generic.HashSet[string]'
                    foreach ($row in $script:NearbyAllRows) {
                        $value = [string]$row.$property
                        if (-not $seenValues.Add($value)) { continue }
                        $measure.Text = $value
                        $measure.Measure($infinite)
                        $padding = if ($property -eq 'Status') { 32 } else { 14 }
                        $desired = [Math]::Max($desired, $measure.DesiredSize.Width + $padding)
                    }
                }
                $widths[$column] = $desired
            }
            $script:NearbyNaturalColumnWidths = $widths
        }
        $widths = $script:NearbyNaturalColumnWidths
        $minimumTotal = 0.0
        $desiredTotal = 0.0
        foreach ($column in @($grid.Columns)) {
            $desiredTotal += $widths[$column]
            $minimumTotal += $(if ([string]$column.Header -eq 'Status') { $widths[$column] } else { $column.MinWidth })
        }
        # Share the available width; wrapped cells retain full values on narrow windows.
        $ratio = if ($desiredTotal -gt $available -and $desiredTotal -gt $minimumTotal) {
            [Math]::Max(0, ($available - $minimumTotal) / ($desiredTotal - $minimumTotal))
        } else { 1.0 }
        foreach ($column in @($grid.Columns)) {
            if ([string]$column.Header -eq 'Location') {
                # Location absorbs viewport changes; Status keeps its measured pixel width.
                $column.Width = New-Object System.Windows.Controls.DataGridLength -ArgumentList 1, ([System.Windows.Controls.DataGridLengthUnitType]::Star)
            } elseif ([string]$column.Header -eq 'Status') {
                $column.Width = New-Object System.Windows.Controls.DataGridLength $widths[$column]
            } else {
                $target = $column.MinWidth + ($widths[$column] - $column.MinWidth) * $ratio
                $column.Width = New-Object System.Windows.Controls.DataGridLength $target
            }
        }
    }

    function Get-NearbySortState {
        param([hashtable]$Ui)
        if (-not $Ui -or -not $Ui.NearbyDataGrid) { return @() }
        $sortState = @()
        try {
            $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($Ui.NearbyDataGrid.ItemsSource)
            if ($view) {
                foreach ($sort in @($view.SortDescriptions)) {
                    if (-not [string]::IsNullOrWhiteSpace([string]$sort.PropertyName)) {
                        $sortState += [pscustomobject]@{ PropertyName=[string]$sort.PropertyName; Direction=$sort.Direction }
                    }
                }
            }
        } catch {}
        return $sortState
    }

    function Get-NearbyColumnSortPropertyName {
        param([object]$Column)
        if (-not $Column) { return '' }
        if (-not [string]::IsNullOrWhiteSpace([string]$Column.SortMemberPath)) { return [string]$Column.SortMemberPath }
        try {
            if ($Column -is [System.Windows.Controls.DataGridBoundColumn] -and $Column.Binding -and $Column.Binding.Path) {
                return [string]$Column.Binding.Path.Path
            }
        } catch {}
        return ''
    }

    function Restore-NearbySortState {
        param([hashtable]$Ui,[object[]]$SortState)
        if (-not $Ui -or -not $Ui.NearbyDataGrid -or -not $SortState -or $SortState.Count -eq 0) { return }
        try {
            $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($Ui.NearbyDataGrid.ItemsSource)
            if (-not $view) { return }
            $view.SortDescriptions.Clear()
            foreach ($sort in @($SortState)) {
                if (-not $sort -or [string]::IsNullOrWhiteSpace([string]$sort.PropertyName)) { continue }
                $view.SortDescriptions.Add((New-Object System.ComponentModel.SortDescription -ArgumentList @([string]$sort.PropertyName, $sort.Direction)))
            }
            $view.Refresh()
            foreach ($column in @($Ui.NearbyDataGrid.Columns)) {
                $column.SortDirection = $null
                $propertyName = Get-NearbyColumnSortPropertyName -Column $column
                $matchingSort = @($SortState | Where-Object { $_.PropertyName -eq $propertyName } | Select-Object -First 1)
                if ($matchingSort.Count -gt 0) { $column.SortDirection = $matchingSort[0].Direction }
            }
        } catch {}
    }

    function Update-NearbyRows {
        param([hashtable]$Ui,[pscustomobject]$Inventory,[string]$ResolvedXamlPath='',[switch]$FilterOnly)
        $sortState = @(Get-NearbySortState -Ui $Ui)
        if ($FilterOnly -and $null -ne $script:NearbyAllRows) {
            $allRows = $script:NearbyAllRows
        } else {
            if (-not [string]::IsNullOrWhiteSpace($ResolvedXamlPath)) { Load-NearbyRoundingEvents -ResolvedXamlPath $ResolvedXamlPath }
            $allRows = @(Build-NearbyDevices -Device $script:AppState.CurrentDevice -Inventory $Inventory)
            $script:NearbyAllRows = $allRows
            $script:NearbyNaturalColumnWidths = $null
            Update-NearbyCheckboxLabels -Ui $Ui -Rows $allRows
        }
        $rows = @($allRows | Where-Object { Test-NearbyRowVisible -Ui $Ui -Row $_ })
        $Ui.NearbyDataGrid.ItemsSource = $rows
        Restore-NearbySortState -Ui $Ui -SortState $sortState
        Request-NearbyColumnLayout -Ui $Ui
        if ($script:AppState) {
            $associated = @()
            try { $associated = @($Ui.AssociatedDevicesDataGrid.ItemsSource) } catch {}
            $script:AppState.SampleData = [pscustomobject]@{ Device=$script:AppState.CurrentDevice; Associated=$associated; Nearby=$rows }
        }
        Update-NearbySummary -Ui $Ui
    }



    function Get-NearbySelectedRows {
        param([hashtable]$Ui)
        if (-not $Ui -or -not $Ui.NearbyDataGrid) { return @() }
        $selected = @($Ui.NearbyDataGrid.SelectedItems | Where-Object { $_ })
        if ($selected.Count -gt 0) { return $selected }
        if ($Ui.NearbyDataGrid.SelectedItem) { return @($Ui.NearbyDataGrid.SelectedItem) }
        return @()
    }

    function Set-NearbySelectedStatus {
        param([hashtable]$Ui,[string]$Status)
        $selected = @(Get-NearbySelectedRows -Ui $Ui)
        if ($selected.Count -eq 0) {
            [System.Windows.MessageBox]::Show('Select one or more Nearby devices first.', 'Nearby Status') | Out-Null
            return
        }
        foreach ($row in $selected) {
            if (-not $row) { continue }
            if ($row.PSObject.Properties.Name -contains 'IsStatusEditable' -and -not [bool]$row.IsStatusEditable) { continue }
            $row.Status = $Status
        }
        try { $Ui.NearbyDataGrid.Items.Refresh() } catch {}
        Update-NearbySummary -Ui $Ui
    }

    function Update-NearbyRowWithPingResult {
        param([object]$Row,[object]$Result)
        if (-not $Row) { return }
        $resolved = $Result -and $Result.Success -and -not [string]::IsNullOrWhiteSpace([string]$Result.IpAddress)
        $Row.IPAddress = if ($resolved) { [string]$Result.IpAddress } else { '' }
        $Row.Subnet = if ($resolved -and $Result.Subnet) { [string]$Result.Subnet } else { '' }
        $Row.PingStatus = if ($resolved) { 'Success' } else { 'Fail' }
        Set-NearbyCachedValue -HostName $Row.HostName -CacheName 'NearbyIpCache' -Value $Row.IPAddress
        Set-NearbyCachedValue -HostName $Row.HostName -CacheName 'NearbyHostColorCache' -Value $Row.PingStatus
    }

    function Start-NearbyRowsPingAsync {
        param(
            [hashtable]$Ui,
            [object[]]$Rows,
            [string]$DataRoot,
            [string]$ScopeLabel='Nearby host(s)'
        )
        $pingRows = @($Rows | Where-Object { $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.HostName) })
        $total = $pingRows.Count
        if ($total -eq 0) { return }

        if ($Ui.PingAllButton) { $Ui.PingAllButton.IsEnabled = $false }
        if ($script:AppState) { $script:AppState.NearbyPingInProgress = $true }
        Set-StatusMessage -Ui $Ui -Mode 'Pinging' -CustomText "Pinging 0 of $total devices"

        # Keep ping work on the WPF dispatcher instead of a raw .NET worker thread.
        # PowerShell event scriptblocks invoked on BackgroundWorker/Task threads can run
        # without a DefaultRunspace, which surfaces as "There is no Runspace available"
        # when the scriptblock calls helper functions.  The dispatcher timer avoids that
        # runspace error and still lets the UI repaint between host pings.
        $state = [pscustomobject]@{
            Rows = $pingRows
            Total = $total
            Index = 0
            Updated = 0
            HadError = $false
            ErrorMessage = ''
        }
        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(25)
        $timer.Tag = $state
        $timer.Add_Tick({
            param($sender,$eventArgs)
            $s = $sender.Tag
            if (-not $s -or $s.Index -ge $s.Total) {
                $sender.Stop()
                $script:NearbyNaturalColumnWidths = $null
                Request-NearbyColumnLayout -Ui $Ui
                try { $Ui.NearbyDataGrid.Items.Refresh() } catch {}
                if ($Ui.PingAllButton) { $Ui.PingAllButton.IsEnabled = $true }
                if ($script:AppState) { $script:AppState.NearbyPingInProgress = $false }
                if ($s -and $s.HadError) {
                    Set-StatusMessage -Ui $Ui -Mode 'Warning' -CustomText "Ping failed: $($s.ErrorMessage)"
                } else {
                    $updated = if ($s) { [int]$s.Updated } else { 0 }
                    Update-NearbySummary -Ui $Ui
                    Set-StatusMessage -Ui $Ui -Mode 'PingComplete'
                }
                return
            }

            $row = $s.Rows[$s.Index]
            $s.Index++
            $hostName = ([string]$row.HostName).Trim()
            $result = [pscustomobject]@{ IpAddress=''; Subnet=''; Success=$false }
            $ping = $null
            try {
                $ping = New-Object System.Net.NetworkInformation.Ping
                $reply = $ping.Send($hostName, 2000)
                $ipAddress = ''
                $subnet = ''
                if ($reply -and $reply.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) {
                    $ipAddress = if ($reply.Address) { [string]$reply.Address } else { '' }
                    if ([string]::IsNullOrWhiteSpace($ipAddress)) { $ipAddress = Resolve-HostIPv4Address -HostName $hostName }
                    try { $subnet = Get-NearbySubnetValue -IpAddress $ipAddress -DataRoot $DataRoot } catch {}
                    $result = [pscustomobject]@{ IpAddress=$ipAddress; Subnet=$subnet; Success=$true }
                } else {
                    # DNS can retain an address for an offline or reassigned host. Only
                    # publish network details when this ping received an ICMP response.
                    $result = [pscustomobject]@{ IpAddress=''; Subnet=''; Success=$false }
                }
            } catch {
                $pingErrorMessage = $_.Exception.Message
                $s.HadError = $true
                $s.ErrorMessage = $pingErrorMessage
                $result = [pscustomobject]@{ IpAddress=''; Subnet=''; Success=$false }
            } finally {
                try { if ($ping) { $ping.Dispose() } } catch {}
            }

            $s.Updated++
            Update-NearbyRowWithPingResult -Row $row -Result $result
            try { $Ui.NearbyDataGrid.Items.Refresh() } catch {}
            Set-StatusMessage -Ui $Ui -Mode 'Pinging' -CustomText "Pinging $($s.Updated) of $($s.Total) devices"
        }.GetNewClosure())
        $timer.Start()
    }

    function Invoke-IsolateSelectedNearbyRows {
        param([hashtable]$Ui,[pscustomobject]$Inventory,[string]$ResolvedXamlPath='')
        $selected = @(Get-NearbySelectedRows -Ui $Ui)
        # Opening a WPF ContextMenu moves focus into a separate visual tree.  On
        # some systems that clears the DataGrid selection before the menu item's
        # Click handler runs, so prefer the selection captured on right-click.
        if ($script:AppState -and $script:AppState.NearbyContextSelectedRows) {
            $selected = @($script:AppState.NearbyContextSelectedRows | Where-Object { $_ })
        }
        if ($selected.Count -eq 0) {
            [System.Windows.MessageBox]::Show('Select one or more Nearby devices first.', 'Isolate') | Out-Null
            return
        }
        if ($script:AppState) {
            if (-not $script:AppState.NearbyIsolatedHostNames) {
                $script:AppState.NearbyIsolatedHostNames = New-Object 'System.Collections.Generic.HashSet[string]'
            }
            $script:AppState.NearbyIsolatedHostNames.Clear()
            foreach ($row in $selected) {
                $hostKey = ([string]$row.HostName).Trim().ToUpperInvariant()
                if (-not [string]::IsNullOrWhiteSpace($hostKey)) { [void]$script:AppState.NearbyIsolatedHostNames.Add($hostKey) }
            }
            $script:AppState.NearbyContextSelectedRows = @()
        }
        Update-NearbyRows -Ui $Ui -Inventory $Inventory -ResolvedXamlPath $ResolvedXamlPath -FilterOnly
    }

    function Invoke-SelectedNearbyPing {
        param([hashtable]$Ui,[string]$DataRoot)
        $selected = @(Get-NearbySelectedRows -Ui $Ui)
        if ($selected.Count -eq 0) {
            [System.Windows.MessageBox]::Show('Select one or more Nearby devices first.', 'Ping selected host(s)') | Out-Null
            return
        }
        Start-NearbyRowsPingAsync -Ui $Ui -Rows $selected -DataRoot $DataRoot -ScopeLabel 'selected Nearby host(s)'
    }

    function Invoke-AllVisibleNearbyPing {
        param([hashtable]$Ui,[string]$DataRoot)
        if (-not $Ui -or -not $Ui.NearbyDataGrid) { return }
        $rows = @($Ui.NearbyDataGrid.Items | Where-Object {
            $_ -and $_ -ne [System.Windows.Data.CollectionView]::NewItemPlaceholder
        })
        if ($rows.Count -eq 0) {
            [System.Windows.MessageBox]::Show('There are no visible Nearby devices to ping.', 'Ping All') | Out-Null
            return
        }
        Start-NearbyRowsPingAsync -Ui $Ui -Rows $rows -DataRoot $DataRoot -ScopeLabel 'visible Nearby host(s)'
    }
    function Get-NearbyRowSearchText {
        param([object]$Row)
        if (-not $Row) { return '' }
        foreach ($propertyName in @('AssetTag','HostName','Serial')) {
            if ($Row.PSObject.Properties.Name -contains $propertyName) {
                $value = [string]$Row.$propertyName
                if (-not [string]::IsNullOrWhiteSpace($value) -and $value -ne '-') { return $value.Trim() }
            }
        }
        if ($Row.PSObject.Properties.Name -contains 'Device' -and $Row.Device) {
            foreach ($propertyName in @('AssetTag','Name','Serial')) {
                if ($Row.Device.PSObject.Properties.Name -contains $propertyName) {
                    $value = [string]$Row.Device.$propertyName
                    if (-not [string]::IsNullOrWhiteSpace($value) -and $value -ne '-') { return $value.Trim() }
                }
            }
        }
        return ''
    }

    function Get-NearbyRowStateKey {
        param([object]$Row)
        if (-not $Row) { return '' }
        $assetTag = if ($Row.PSObject.Properties.Name -contains 'AssetTag') { [string]$Row.AssetTag } else { '' }
        $hostName = if ($Row.PSObject.Properties.Name -contains 'HostName') { [string]$Row.HostName } else { '' }
        if (-not [string]::IsNullOrWhiteSpace($assetTag)) { return ('AssetTag|' + $assetTag.Trim().ToUpperInvariant()) }
        if (-not [string]::IsNullOrWhiteSpace($hostName)) { return ('HostName|' + $hostName.Trim().ToUpperInvariant()) }
        return ''
    }

    function Get-NearbyReturnState {
        param([hashtable]$Ui,[object]$Row)
        if (-not $Ui -or -not $Ui.NearbyDataGrid) { return $null }
        $scrollViewer = Find-VisualChildByType -Root $Ui.NearbyDataGrid -Type ([System.Windows.Controls.ScrollViewer])
        $selectedKeys = @($Ui.NearbyDataGrid.SelectedItems | Where-Object { $_ } | ForEach-Object { Get-NearbyRowStateKey -Row $_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        $rowKey = Get-NearbyRowStateKey -Row $Row
        if ($selectedKeys.Count -eq 0 -and -not [string]::IsNullOrWhiteSpace($rowKey)) { $selectedKeys = @($rowKey) }
        return [pscustomobject]@{
            SelectedKeys=$selectedKeys
            CurrentKey=$rowKey
            VerticalOffset=$(if ($scrollViewer) { $scrollViewer.VerticalOffset } else { 0 })
            HorizontalOffset=$(if ($scrollViewer) { $scrollViewer.HorizontalOffset } else { 0 })
        }
    }

    function Restore-NearbyReturnState {
        param([hashtable]$Ui,[object]$State)
        if (-not $Ui -or -not $Ui.NearbyDataGrid -or -not $State) { return }
        $Ui.NearbyDataGrid.Dispatcher.BeginInvoke([Action]{
            try {
                $Ui.MainTabControl.SelectedItem = $Ui.NearbyTab
                $Ui.MainTabControl.SelectedIndex = $Ui.MainTabControl.Items.IndexOf($Ui.NearbyTab)
            } catch {}
            try {
                $Ui.NearbyDataGrid.SelectedItems.Clear()
                $currentItem = $null
                $keys = @($State.SelectedKeys)
                foreach ($item in @($Ui.NearbyDataGrid.ItemsSource)) {
                    $key = Get-NearbyRowStateKey -Row $item
                    if ($keys -contains $key) {
                        [void]$Ui.NearbyDataGrid.SelectedItems.Add($item)
                        if (-not $currentItem -or $key -eq $State.CurrentKey) { $currentItem = $item }
                    }
                }
                if ($currentItem) {
                    $Ui.NearbyDataGrid.SelectedItem = $currentItem
                    $Ui.NearbyDataGrid.CurrentItem = $currentItem
                    $Ui.NearbyDataGrid.ScrollIntoView($currentItem)
                }
            } catch {}
            try {
                $Ui.NearbyDataGrid.UpdateLayout()
                $scrollViewer = Find-VisualChildByType -Root $Ui.NearbyDataGrid -Type ([System.Windows.Controls.ScrollViewer])
                if ($scrollViewer) {
                    $scrollViewer.ScrollToVerticalOffset([double]$State.VerticalOffset)
                    $scrollViewer.ScrollToHorizontalOffset([double]$State.HorizontalOffset)
                }
            } catch {}
            Set-StatusMessage -Ui $Ui -Mode 'Saved'
        }, [System.Windows.Threading.DispatcherPriority]::Loaded) | Out-Null
    }

    function Restore-NearbySelectionByKey {
        param([hashtable]$Ui,[string[]]$Keys,[string]$CurrentKey='')
        if (-not $Ui -or -not $Ui.NearbyDataGrid -or -not $Keys -or $Keys.Count -eq 0) { return }
        $keySet = @()
        foreach ($key in @($Keys)) {
            if (-not [string]::IsNullOrWhiteSpace($key) -and $keySet -inotcontains $key) { $keySet += $key }
        }
        if ($keySet.Count -eq 0) { return }

        $Ui.NearbyDataGrid.Dispatcher.BeginInvoke([Action]{
            try {
                $Ui.NearbyDataGrid.SelectedItems.Clear()
                $currentItem = $null
                foreach ($item in @($Ui.NearbyDataGrid.ItemsSource)) {
                    if (-not $item) { continue }
                    $key = Get-NearbyRowStateKey -Row $item
                    if (-not [string]::IsNullOrWhiteSpace($key) -and $keySet -icontains $key) {
                        [void]$Ui.NearbyDataGrid.SelectedItems.Add($item)
                        if (-not $currentItem -or (-not [string]::IsNullOrWhiteSpace($CurrentKey) -and $key -ieq $CurrentKey)) {
                            $currentItem = $item
                        }
                    }
                }
                if ($currentItem) {
                    $Ui.NearbyDataGrid.SelectedItem = $currentItem
                    $Ui.NearbyDataGrid.CurrentItem = $currentItem
                    $Ui.NearbyDataGrid.ScrollIntoView($currentItem)
                    $Ui.NearbyDataGrid.UpdateLayout()
                    $Ui.NearbyDataGrid.Focus() | Out-Null
                    [System.Windows.Input.Keyboard]::Focus($Ui.NearbyDataGrid) | Out-Null
                }
            } catch {}
        }, [System.Windows.Threading.DispatcherPriority]::Loaded) | Out-Null
    }

    function Invoke-NearbyRowQuery {
        param([hashtable]$Ui,[object]$Row)
        if (-not $Ui -or -not $Row) { return }
        $searchText = Get-NearbyRowSearchText -Row $Row
        if ([string]::IsNullOrWhiteSpace($searchText)) { return }
        if ($script:AppState) {
            $script:AppState.NearbyReturnState = Get-NearbyReturnState -Ui $Ui -Row $Row
            $script:AppState.QueryStartedFromNearby = $true
        }
        if ($Ui.MainTabControl -and $Ui.SystemTab) {
            $Ui.MainTabControl.SelectedItem = $Ui.SystemTab
            $Ui.MainTabControl.SelectedIndex = $Ui.MainTabControl.Items.IndexOf($Ui.SystemTab)
        }
        Set-ControlText -Control $Ui.SearchTextBox -Value $searchText
        if ($Ui.SearchTextBox) {
            $Ui.SearchTextBox.Focus() | Out-Null
            $Ui.SearchTextBox.CaretIndex = $Ui.SearchTextBox.Text.Length
        }
        if ($Ui.QueryButton) { $Ui.QueryButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent))) }
        if ($Ui.MainTabControl -and $Ui.SystemTab) {
            $Ui.MainTabControl.Dispatcher.BeginInvoke([Action]{ $Ui.MainTabControl.SelectedItem = $Ui.SystemTab }, [System.Windows.Threading.DispatcherPriority]::Background) | Out-Null
        }
    }

    function Get-NearbyRowFromMouseEvent {
        param([object]$OriginalSource)
        $current = $OriginalSource -as [System.Windows.DependencyObject]
        while ($current) {
            if ($current -is [System.Windows.Controls.DataGridRow]) { return $current.Item }
            try { $current = [System.Windows.Media.VisualTreeHelper]::GetParent($current) } catch { return $null }
        }
        return $null
    }

    function Initialize-NearbyContextMenu {
        param([hashtable]$Ui,[string]$DataRoot,[string]$ResolvedXamlPath='')
        if (-not $Ui -or -not $Ui.NearbyDataGrid) { return }
        $contextDataRoot = $DataRoot
        $contextResolvedXamlPath = $ResolvedXamlPath
        $menu = New-Object System.Windows.Controls.ContextMenu
        $isolateItem = New-Object System.Windows.Controls.MenuItem -Property @{ Header='Isolate' }
        $isolateItem.Tag = @{ Ui=$Ui; ResolvedXamlPath=$ResolvedXamlPath }
        $isolateItem.Add_Click({
            param($sender,$e)
            Invoke-IsolateSelectedNearbyRows -Ui $sender.Tag.Ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $sender.Tag.ResolvedXamlPath
        })
        [void]$menu.Items.Add($isolateItem)
        $pingItem = New-Object System.Windows.Controls.MenuItem -Property @{ Header='Ping selected host(s)' }
        $pingItem.Add_Click({ param($sender,$e) Invoke-SelectedNearbyPing -Ui $ui -DataRoot $contextDataRoot }.GetNewClosure())
        [void]$menu.Items.Add($pingItem)
        [void]$menu.Items.Add((New-Object System.Windows.Controls.Separator))
        foreach ($status in @('-','Inaccessible - Asset not found','Inaccessible - In storage','Inaccessible - In use by Customer','Inaccessible - Laptop is not onsite','Inaccessible - Other','Inaccessible - Restricted area','Inaccessible - Room locked - Card Swipe','Inaccessible - Room locked - Key Lock','Inaccessible - Under renovation','Inaccessible - User working at home')) {
            $item = New-Object System.Windows.Controls.MenuItem -Property @{ Header=$status; Tag=$status }
            $item.Add_Click({ param($sender,$e) Set-NearbySelectedStatus -Ui $ui -Status ([string]$sender.Tag) })
            [void]$menu.Items.Add($item)
        }
        $Ui.NearbyDataGrid.ContextMenu = $menu
        $Ui.NearbyDataGrid.Add_PreviewMouseRightButtonDown({
            param($sender,$e)
            $row = Get-NearbyRowFromMouseEvent -OriginalSource $e.OriginalSource
            if ($row) {
                if (-not $sender.SelectedItems.Contains($row)) {
                    $sender.SelectedItem = $row
                }
                $sender.CurrentItem = $row
                if ($script:AppState) {
                    $script:AppState.NearbyContextSelectedRows = @(Get-NearbySelectedRows -Ui $Ui)
                }
            }
        })
        $Ui.NearbyDataGrid.Add_MouseDoubleClick({
            param($sender,$e)
            $source = $e.OriginalSource -as [System.Windows.DependencyObject]
            while ($source) {
                if ($source -is [System.Windows.Controls.ComboBox]) { return }
                try { $source = [System.Windows.Media.VisualTreeHelper]::GetParent($source) } catch { $source = $null }
            }
            $row = Get-NearbyRowFromMouseEvent -OriginalSource $e.OriginalSource
            if (-not $row) { $row = $sender.SelectedItem }
            Invoke-NearbyRowQuery -Ui $ui -Row $row
        })
    }



    function Get-ExpectedDeviceName {
        param([pscustomobject]$Device,[pscustomobject]$ParentDevice)
        if (-not $Device -or -not $ParentDevice) { return $null }
        switch ($Device.DetectedType) {
            'Monitor' { return $ParentDevice.Name }
            'Mic' { return "$($ParentDevice.Name)-Mic" }
            'Scanner' { return "$($ParentDevice.Name)-SCN" }
            'Cart' { return "$($ParentDevice.Name)-CRT" }
            default { return $null }
        }
    }

    function Test-DeviceNameNeedsFix {
        param([pscustomobject]$Device,[pscustomobject]$ParentDevice)
        $expected = Get-ExpectedDeviceName -Device $Device -ParentDevice $ParentDevice
        if ([string]::IsNullOrWhiteSpace($expected) -or [string]::IsNullOrWhiteSpace($Device.Name)) { return $false }
        return ($Device.Name.Trim().ToUpper() -ne $expected.Trim().ToUpper())
    }

    function Update-FixNameButtonState {
        param([hashtable]$Ui,[pscustomobject]$Device,[pscustomobject]$ParentDevice)
        if (-not $Ui.FixNameButton) { return }
        if (Test-DeviceNameNeedsFix -Device $Device -ParentDevice $ParentDevice) {
            $Ui.FixNameButton.Visibility = 'Visible'
            $Ui.FixNameButton.IsEnabled = $true
        }
        else {
            $Ui.FixNameButton.Visibility = 'Collapsed'
            $Ui.FixNameButton.IsEnabled = $false
        }
    }

    function Update-InventoryDeviceName {
        param([pscustomobject]$Inventory,[pscustomobject]$Device,[string]$NewName)
        if (-not $Inventory -or -not $Device -or [string]::IsNullOrWhiteSpace($Device.AssetTag)) { return }
        foreach ($collectionName in @('Monitors','Carts','Mics','Scanners')) {
            foreach ($row in $Inventory.$collectionName) {
                $assetTag = Get-FieldValue -Row $row -Names @('asset_tag','AssetTag')
                if ($assetTag -and $assetTag.Trim().ToUpper() -eq $Device.AssetTag.Trim().ToUpper()) {
                    Set-RowFieldValue -Row $row -Name 'name' -Value $NewName
                    return
                }
            }
        }
    }

    function Remove-SelectedPeripheralAssociations {
        param([hashtable]$Ui,[pscustomobject]$Inventory,[string]$ResolvedXamlPath)
        if (-not $Ui.AssociatedDevicesDataGrid -or -not $Inventory) { return $false }
        $selectedRows = @($Ui.AssociatedDevicesDataGrid.SelectedItems)
        if ($selectedRows.Count -eq 0) { return $false }

        $changed = $false
        foreach ($selected in $selectedRows) {
            if (-not $selected) { continue }
            $role = [string]$selected.Role
            if (($role -ne 'Child') -and ($role -ne 'Grandchild')) { continue }
            if ([string]::IsNullOrWhiteSpace($selected.AssetTag)) { continue }

            $found = $false
            foreach ($collectionName in @('Monitors','Carts','Mics','Scanners')) {
                foreach ($row in $Inventory.$collectionName) {
                    $assetTag = Get-FieldValue -Row $row -Names @('asset_tag','AssetTag')
                    if ([string]::IsNullOrWhiteSpace($assetTag) -or $assetTag.Trim().ToUpper() -ne $selected.AssetTag.Trim().ToUpper()) { continue }

                    $deviceType = if ($collectionName -eq 'Carts') { 'Cart' } elseif ($collectionName -eq 'Mics') { 'Mic' } elseif ($collectionName -eq 'Scanners') { 'Scanner' } else { 'Monitor' }
                    $device = ConvertTo-DeviceRecord -Row $row -DetectedType $deviceType
                    $oldParent = $device.Parent
                    $oldName = $device.Name
                    $newName = if ([string]::IsNullOrWhiteSpace($device.Serial)) { $device.Name } else { $device.Serial }

                    Set-RowFieldValue -Row $row -Name 'u_parent_asset' -Value $null
                    Set-RowFieldValue -Row $row -Name 'name' -Value $newName
                    $device.Parent = $null
                    $device.Name = $newName

                    Add-CmdbAssociationUpdate -ResolvedXamlPath $ResolvedXamlPath -Candidate $device -OldParent $oldParent -NewParent $null -OldName $oldName -NewName $newName -Action 'Unlink' -Inventory $Inventory
                    $changed = $true
                    $found = $true
                    break
                }
                if ($found) { break }
            }
        }

        if ($changed) { Build-InventoryIndices -Inventory $Inventory }
        return $changed
    }


    function Normalize-LocationValue {
        param([string]$Value)
        if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
        return (($Value -replace ([char]0xFEFF), '').Trim().ToUpperInvariant())
    }

    function Sort-LocationFloors {
        param([object[]]$Floors)
        return @($Floors | Sort-Object { if ($_ -match '^-?\d+$') { '{0:D8}' -f [int]$_ } else { [string]$_ } } -Unique)
    }

    function Get-LocationFieldValue {
        param([object]$Row,[string]$Name)
        return Get-FieldValue -Row $Row -Names @($Name,(([char]0xFEFF) + $Name))
    }

    function Get-LocationHierarchyFieldValue {
        param([object]$Row,[string]$Name)
        return Get-LocationFieldValue -Row $Row -Name $Name
    }

    function New-LocationHierarchyRow {
        param([string]$City,[string]$Location,[string]$Building,[string]$Floor,[string]$Room,[string]$Department)
        return [pscustomobject]@{ City=[string]$City; Location=[string]$Location; Building=[string]$Building; Floor=[string]$Floor; Room=[string]$Room; Department=[string]$Department }
    }

    function Add-LocationHierarchyRow {
        param([System.Collections.Generic.List[object]]$Rows,[hashtable]$Seen,[object]$Row)
        # An empty List evaluates to $false in PowerShell.  Check for null explicitly so
        # the first hierarchy row can be added to the newly-created collection.
        if ($null -eq $Rows -or $null -eq $Seen -or $null -eq $Row) { return }
        $city = Get-LocationFieldValue $Row 'City'
        if ([string]::IsNullOrWhiteSpace($city)) { $city = Get-FieldValue -Row $Row -Names @('location.city','u_city') }
        $location = Get-LocationFieldValue $Row 'Location'
        if ([string]::IsNullOrWhiteSpace($location)) { $location = Get-FieldValue -Row $Row -Names @('location') }
        $building = Get-LocationFieldValue $Row 'Building'
        if ([string]::IsNullOrWhiteSpace($building)) { $building = Get-FieldValue -Row $Row -Names @('u_building') }
        $floor = Get-LocationFieldValue $Row 'Floor'
        if ([string]::IsNullOrWhiteSpace($floor)) { $floor = Get-FieldValue -Row $Row -Names @('u_floor') }
        $room = Get-LocationFieldValue $Row 'Room'
        if ([string]::IsNullOrWhiteSpace($room)) { $room = Get-FieldValue -Row $Row -Names @('u_room') }
        $department = Get-LocationFieldValue $Row 'Department'
        if ([string]::IsNullOrWhiteSpace($department)) { $department = Get-FieldValue -Row $Row -Names @('u_department_location') }
        $key = '{0}|{1}|{2}|{3}|{4}|{5}' -f (Normalize-LocationValue $city),(Normalize-LocationValue $location),(Normalize-LocationValue $building),(Normalize-LocationValue $floor),(Normalize-LocationValue $room),(Normalize-LocationValue $department)
        if ($Seen.ContainsKey($key)) { return }
        $Seen[$key] = $true
        [void]$Rows.Add((New-LocationHierarchyRow -City $city -Location $location -Building $building -Floor $floor -Room $room -Department $department))
    }

    function Get-LocationHierarchyRows {
        param([pscustomobject]$Inventory)
        if ($Inventory -and $Inventory.PSObject.Properties.Name -contains 'LocationHierarchyRows') {
            return @($Inventory.LocationHierarchyRows)
        }
        $rows = New-Object System.Collections.Generic.List[object]
        $seen = @{}
        if (-not $Inventory) { return @() }
        # LocationMaster is a set of independent column-wide value lists: values on
        # the same CSV line do not describe one City/Location/Building hierarchy.
        # The computer export contains the real relationships used by the cascading
        # dropdowns.  Saved user additions are complete relationships and can safely
        # augment it, but treating ordinary LocationMaster rows as relationships can
        # pair (for example) Ladysmith with an unrelated CDH location.
        foreach ($row in @($Inventory.Computers)) { Add-LocationHierarchyRow -Rows $rows -Seen $seen -Row $row }
        foreach ($row in @($Inventory.Locations)) {
            $sourcePath = Get-FieldValue -Row $row -Names @('__SourceCsvPath')
            if (-not [string]::IsNullOrWhiteSpace($sourcePath) -and (Split-Path -Leaf $sourcePath) -like 'LocationMaster-UserAdds*.csv') {
                Add-LocationHierarchyRow -Rows $rows -Seen $seen -Row $row
            }
        }
        $result = @($rows.ToArray())
        $Inventory | Add-Member -NotePropertyName LocationHierarchyRows -NotePropertyValue $result -Force
        return $result
    }

    function Test-LocationColumnValue {
        param([pscustomobject]$Inventory,[string]$Value,[string]$Column)
        if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
        $n = Normalize-LocationValue $Value
        foreach ($row in @(Get-LocationHierarchyRows -Inventory $Inventory)) {
            if ((Normalize-LocationValue $row.$Column) -eq $n) { return $true }
        }
        return $false
    }

    function Extract-RoomCode {
        param([string]$Value)
        $n = Normalize-LocationValue $Value
        $m = [regex]::Match($n, '^[A-Z0-9]+')
        if ($m.Success) { return $m.Value }
        return ''
    }

    function Test-LocationRoomValue {
        param([pscustomobject]$Inventory,[string]$Value)
        if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
        $n = Normalize-LocationValue $Value
        $code = Extract-RoomCode $Value
        foreach ($row in @(Get-LocationHierarchyRows -Inventory $Inventory)) {
            $room = $row.Room
            if ((Normalize-LocationValue $room) -eq $n) { return $true }
            if ($code -and (Extract-RoomCode $room) -eq $code) { return $true }
        }
        return $false
    }

    function Set-LocationValidationStyle {
        param([hashtable]$Ui,[pscustomobject]$Inventory)
        $validBrush = New-Brush '#CCF2D3'; $validBorder = New-Brush '#7CE0A6'
        $badBrush = New-Brush '#FCE3E5'; $badBorder = New-Brush '#F5A3AA'
        $rows = @(Get-LocationHierarchyRows -Inventory $Inventory)
        if ($rows.Count -eq 0) {
            foreach ($box in @($Ui.CityTextBox,$Ui.LocationTextBox,$Ui.BuildingTextBox,$Ui.FloorTextBox,$Ui.RoomTextBox,$Ui.DepartmentTextBox)) {
                if (-not $box) { continue }
                $box.Background = $validBrush
                $box.BorderBrush = $validBorder
            }
            return
        }
        $checks = @(
            [pscustomobject]@{ Box=$Ui.CityTextBox;       IsValid=(Test-LocationColumnValue $Inventory $Ui.CityTextBox.Text 'City') },
            [pscustomobject]@{ Box=$Ui.LocationTextBox;   IsValid=(Test-LocationColumnValue $Inventory $Ui.LocationTextBox.Text 'Location') },
            [pscustomobject]@{ Box=$Ui.BuildingTextBox;   IsValid=(Test-LocationColumnValue $Inventory $Ui.BuildingTextBox.Text 'Building') },
            [pscustomobject]@{ Box=$Ui.FloorTextBox;      IsValid=(Test-LocationColumnValue $Inventory $Ui.FloorTextBox.Text 'Floor') },
            [pscustomobject]@{ Box=$Ui.RoomTextBox;       IsValid=(Test-LocationRoomValue $Inventory $Ui.RoomTextBox.Text) },
            [pscustomobject]@{ Box=$Ui.DepartmentTextBox; IsValid=(Test-LocationColumnValue $Inventory $Ui.DepartmentTextBox.Text 'Department') }
        )
        foreach ($item in $checks) {
            if (-not $item.Box) { continue }
            $item.Box.Background = if ([bool]$item.IsValid) { $validBrush } else { $badBrush }
            $item.Box.BorderBrush = if ([bool]$item.IsValid) { $validBorder } else { $badBorder }
        }
    }

    function Get-ValidLocationSelection {
        param([string]$Value,[object[]]$Items)
        $n = Normalize-LocationValue $Value
        if (-not $n) { return $null }
        foreach ($item in @($Items)) { if ((Normalize-LocationValue $item) -eq $n) { return [string]$item } }
        return $null
    }

    function Update-CheckCompleteButtonState {
        param([hashtable]$Ui)
        if (-not $Ui -or -not $Ui.CheckCompleteButton) { return }
        $isEditingLocation = $Ui.CityComboBox -and $Ui.CityComboBox.Visibility -eq [System.Windows.Visibility]::Visible
        if ($isEditingLocation) {
            $locationControls = @($Ui.CityComboBox,$Ui.LocationComboBox,$Ui.BuildingComboBox,$Ui.FloorComboBox,$Ui.RoomComboBox,$Ui.DepartmentComboBox)
        } else {
            $locationControls = @($Ui.CityTextBox,$Ui.LocationTextBox,$Ui.BuildingTextBox,$Ui.FloorTextBox,$Ui.RoomTextBox,$Ui.DepartmentTextBox)
        }
        $hasCompleteLocation = (@($locationControls | Where-Object {
            -not $_ -or [string]::IsNullOrWhiteSpace([string]$_.Text)
        }).Count -eq 0)
        $requiredControls = @($Ui.MaintenanceTypeComboBox,$Ui.CheckStatusComboBox) + $locationControls
        $Ui.CheckCompleteButton.IsEnabled = $hasCompleteLocation -and (@($requiredControls | Where-Object {
            -not $_ -or [string]::IsNullOrWhiteSpace([string]$_.Text)
        }).Count -eq 0)
        if ($Ui.SaveEventButton) { $Ui.SaveEventButton.IsEnabled = $hasCompleteLocation }
    }

    function Set-ComboItems {
        param([System.Windows.Controls.ComboBox]$Combo,[object[]]$Items,[string]$Text)
        if (-not $Combo) { return }
        $targetText = if ($null -ne $Text) { [string]$Text } else { '' }
        $values = New-Object System.Collections.Generic.List[string]
        foreach ($item in @($Items)) {
            if ($null -eq $item) { continue }
            $itemText = [string]$item
            if ([string]::IsNullOrWhiteSpace($itemText)) { continue }
            [void]$values.Add($itemText)
        }
        $Combo.ItemsSource = $null
        $Combo.Items.Clear()
        foreach ($value in $values) { [void]$Combo.Items.Add($value) }
        if ($Combo.Text -ne $targetText) { $Combo.Text = $targetText }
        if ([string]::IsNullOrWhiteSpace($targetText)) {
            $Combo.SelectedIndex = -1
            return
        }
        try {
            $matchIndex = -1
            for ($i = 0; $i -lt $Combo.Items.Count; $i++) {
                if ((Normalize-LocationValue $Combo.Items[$i]) -eq (Normalize-LocationValue $targetText)) {
                    $matchIndex = $i
                    break
                }
            }
            $Combo.SelectedIndex = $matchIndex
        } catch {
            $Combo.SelectedIndex = -1
        }
    }

    function Test-LocationHierarchyRowMatch {
        param([object]$Row,[string]$Name,[string]$Expected)
        if ([string]::IsNullOrWhiteSpace($Expected)) { return $true }
        return ((Normalize-LocationValue (Get-LocationHierarchyFieldValue $Row $Name)) -eq (Normalize-LocationValue $Expected))
    }

    function Filter-LocationRows {
        param([object[]]$Rows,[string]$City,[string]$Location,[string]$Building,[string]$Floor,[string]$Room)
        $filtered = @($Rows)
        if (-not [string]::IsNullOrWhiteSpace($City)) {
            $nCity = Normalize-LocationValue $City
            $filtered = @($filtered | Where-Object { (Normalize-LocationValue (Get-LocationHierarchyFieldValue $_ 'City')) -eq $nCity })
        }
        if (-not [string]::IsNullOrWhiteSpace($Location)) {
            $nLocation = Normalize-LocationValue $Location
            $filtered = @($filtered | Where-Object { (Normalize-LocationValue (Get-LocationHierarchyFieldValue $_ 'Location')) -eq $nLocation })
        }
        if (-not [string]::IsNullOrWhiteSpace($Building)) {
            $nBuilding = Normalize-LocationValue $Building
            $filtered = @($filtered | Where-Object { (Normalize-LocationValue (Get-LocationHierarchyFieldValue $_ 'Building')) -eq $nBuilding })
        }
        if (-not [string]::IsNullOrWhiteSpace($Floor)) {
            $nFloor = Normalize-LocationValue $Floor
            $filtered = @($filtered | Where-Object { (Normalize-LocationValue (Get-LocationHierarchyFieldValue $_ 'Floor')) -eq $nFloor })
        }
        if (-not [string]::IsNullOrWhiteSpace($Room)) {
            $nRoom = Normalize-LocationValue $Room
            $filtered = @($filtered | Where-Object { (Normalize-LocationValue (Get-LocationHierarchyFieldValue $_ 'Room')) -eq $nRoom })
        }
        return @($filtered)
    }

    function Get-UniqueLocationValues {
        param([object[]]$Rows,[string]$Property,[switch]$Floor)
        $values = @($Rows | ForEach-Object { Get-LocationHierarchyFieldValue $_ $Property } | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        if ($Floor) { return @(Sort-LocationFloors -Floors $values) }
        return @($values | Sort-Object -Unique)
    }

    function Populate-LocationCombos {
        param([hashtable]$Ui,[pscustomobject]$Inventory,[string]$ChangedLevel='',[string]$ChangedValue,[hashtable]$InitialValues=$null)
        if (-not $Ui -or -not $Inventory) { return }
        $script:IsPopulatingLocationCombos = $true
        try {
            $rows = @(Get-LocationHierarchyRows -Inventory $Inventory)

            $cities = @(Get-UniqueLocationValues -Rows $rows -Property 'City')
            if ($ChangedLevel -eq 'City') {
                Set-ControlText -Control $Ui.LocationComboBox -Value ''
                Set-ControlText -Control $Ui.BuildingComboBox -Value ''
                Set-ControlText -Control $Ui.FloorComboBox -Value ''
                Set-ControlText -Control $Ui.RoomComboBox -Value ''
            } elseif ($ChangedLevel -eq 'Location') {
                Set-ControlText -Control $Ui.BuildingComboBox -Value ''
                Set-ControlText -Control $Ui.FloorComboBox -Value ''
                Set-ControlText -Control $Ui.RoomComboBox -Value ''
            } elseif ($ChangedLevel -eq 'Building') {
                Set-ControlText -Control $Ui.FloorComboBox -Value ''
                Set-ControlText -Control $Ui.RoomComboBox -Value ''
            } elseif ($ChangedLevel -eq 'Floor') {
                Set-ControlText -Control $Ui.RoomComboBox -Value ''
            }
            $cityText = if ($ChangedLevel -eq 'City' -and $PSBoundParameters.ContainsKey('ChangedValue')) { $ChangedValue } elseif ($InitialValues -and $InitialValues.ContainsKey('City')) { [string]$InitialValues.City } else { [string]$Ui.CityComboBox.Text }
            Set-ComboItems -Combo $Ui.CityComboBox -Items $cities -Text $cityText
            $validCity = Get-ValidLocationSelection -Value ([string]$Ui.CityComboBox.Text) -Items $cities

            $locationRows = if ($validCity) { @(Filter-LocationRows -Rows $rows -City $validCity) } else { @($rows) }
            $locations = @(Get-UniqueLocationValues -Rows $locationRows -Property 'Location')
            $locationText = if ($ChangedLevel -eq 'Location' -and $PSBoundParameters.ContainsKey('ChangedValue')) { $ChangedValue } elseif ($InitialValues -and $InitialValues.ContainsKey('Location')) { [string]$InitialValues.Location } else { [string]$Ui.LocationComboBox.Text }
            if (-not $InitialValues -and -not (Get-ValidLocationSelection -Value $locationText -Items $locations)) { $locationText = '' }
            Set-ComboItems -Combo $Ui.LocationComboBox -Items $locations -Text $locationText
            $validLocation = Get-ValidLocationSelection -Value ([string]$Ui.LocationComboBox.Text) -Items $locations

            $buildingRows = if ($validLocation) { @(Filter-LocationRows -Rows $locationRows -Location $validLocation) } else { @($locationRows) }
            $buildings = @(Get-UniqueLocationValues -Rows $buildingRows -Property 'Building')
            $buildingText = if ($ChangedLevel -eq 'Building' -and $PSBoundParameters.ContainsKey('ChangedValue')) { $ChangedValue } elseif ($InitialValues -and $InitialValues.ContainsKey('Building')) { [string]$InitialValues.Building } else { [string]$Ui.BuildingComboBox.Text }
            if (-not $InitialValues -and -not (Get-ValidLocationSelection -Value $buildingText -Items $buildings)) { $buildingText = '' }
            Set-ComboItems -Combo $Ui.BuildingComboBox -Items $buildings -Text $buildingText
            $validBuilding = Get-ValidLocationSelection -Value ([string]$Ui.BuildingComboBox.Text) -Items $buildings

            $floorRows = if ($validBuilding) { @(Filter-LocationRows -Rows $buildingRows -Building $validBuilding) } else { @($buildingRows) }
            $floors = @(Get-UniqueLocationValues -Rows $floorRows -Property 'Floor' -Floor)
            $floorText = if ($ChangedLevel -eq 'Floor' -and $PSBoundParameters.ContainsKey('ChangedValue')) { $ChangedValue } elseif ($InitialValues -and $InitialValues.ContainsKey('Floor')) { [string]$InitialValues.Floor } else { [string]$Ui.FloorComboBox.Text }
            if (-not $InitialValues -and -not (Get-ValidLocationSelection -Value $floorText -Items $floors)) { $floorText = '' }
            Set-ComboItems -Combo $Ui.FloorComboBox -Items $floors -Text $floorText
            $validFloor = Get-ValidLocationSelection -Value ([string]$Ui.FloorComboBox.Text) -Items $floors

            $roomRows = if ($validFloor) { @(Filter-LocationRows -Rows $floorRows -Floor $validFloor) } else { @($floorRows) }
            $rooms = @(Get-UniqueLocationValues -Rows $roomRows -Property 'Room')
            $roomText = if ($ChangedLevel -eq 'Room' -and $PSBoundParameters.ContainsKey('ChangedValue')) { $ChangedValue } elseif ($InitialValues -and $InitialValues.ContainsKey('Room')) { [string]$InitialValues.Room } else { [string]$Ui.RoomComboBox.Text }
            if (-not $InitialValues -and -not (Get-ValidLocationSelection -Value $roomText -Items $rooms)) { $roomText = '' }
            Set-ComboItems -Combo $Ui.RoomComboBox -Items $rooms -Text $roomText
            $validRoom = Get-ValidLocationSelection -Value ([string]$Ui.RoomComboBox.Text) -Items $rooms

            # The legacy tool intentionally treats Department as a global master list,
            # not as a child of Room. A department may be valid even when that exact
            # room/department pairing has not appeared in LocationMaster yet.
            $departments = @(Get-UniqueLocationValues -Rows $rows -Property 'Department')
            $departmentText = if ($InitialValues -and $InitialValues.ContainsKey('Department')) { [string]$InitialValues.Department } else { [string]$Ui.DepartmentComboBox.Text }
            if (-not $InitialValues -and -not (Get-ValidLocationSelection -Value $departmentText -Items $departments)) { $departmentText = '' }
            Set-ComboItems -Combo $Ui.DepartmentComboBox -Items $departments -Text $departmentText
        } finally { $script:IsPopulatingLocationCombos = $false }
    }

    function Set-SelectedSummaryDevice {
        param([hashtable]$Ui,[pscustomobject]$Device,[pscustomobject]$Inventory)
        if (-not $Device) { return }
        # A location edited in the Device Location panel belongs only to the
        # currently displayed device. Navigating to another device abandons it.
        if ($script:AppState) { $script:AppState.PendingLocation = $null }
        $parentDevice = Resolve-ParentDevice -Device $Device -Inventory $Inventory
        $locationDevice = if ($parentDevice) { $parentDevice } else { $Device }
        $Ui.SelectedDeviceText.Text = $Device.Name
        Set-DisplayText -Ui $Ui -BaseName 'DetectedType' -Value $Device.DetectedType
        Set-DisplayText -Ui $Ui -BaseName 'HostName' -Value $Device.Name
        Set-DisplayText -Ui $Ui -BaseName 'AssetTag' -Value $Device.AssetTag
        Set-DisplayText -Ui $Ui -BaseName 'Serial' -Value $Device.Serial
        Set-DisplayText -Ui $Ui -BaseName 'Parent' -Value (Get-ImmediateParentDisplayName -Device $Device -Inventory $Inventory)
        Set-DisplayText -Ui $Ui -BaseName 'Ritm' -Value $Device.RITM
        Set-DisplayText -Ui $Ui -BaseName 'Retire' -Value (Format-DateLong $Device.RetireDate)
        Set-LastRoundedDisplay -Ui $Ui -LastRoundedRaw $locationDevice.LastRounded
        $Ui.CityTextBox.Text = $locationDevice.City
        $Ui.LocationTextBox.Text = $locationDevice.Location
        $Ui.BuildingTextBox.Text = $locationDevice.Building
        $Ui.FloorTextBox.Text = $locationDevice.Floor
        $Ui.RoomTextBox.Text = $locationDevice.Room
        $Ui.DepartmentTextBox.Text = $locationDevice.Department
        # Refresh this only when the selected device changes. The source record
        # remains unchanged, so subsequent UI activity cannot overwrite a
        # maintenance type that the technician manually selects in the card.
        Update-MaintenanceTypeSelection -Ui $Ui -Device $Device -Inventory $Inventory
        Set-LocationValidationStyle -Ui $Ui -Inventory $Inventory
        Update-CheckCompleteButtonState -Ui $Ui
        $script:AppState.SelectedSummaryDevice = $Device
        $script:AppState.SelectedSummaryParent = $parentDevice
        Update-FixNameButtonState -Ui $Ui -Device $Device -ParentDevice $parentDevice
    }

    function Set-PrimaryDeviceBindings {
        param([hashtable]$Ui,[pscustomobject]$Device,[pscustomobject]$Inventory)
        Set-SelectedSummaryDevice -Ui $Ui -Device $Device -Inventory $Inventory
    }

    function Start-QueryDataPopulationAsync {
        param([hashtable]$Ui,[pscustomobject]$Device,[pscustomobject]$Inventory,[string]$QueryToken)
        [System.Threading.Tasks.Task]::Run([Action]{
            $associated = Build-AssociatedDevices -Device $Device -Inventory $Inventory
            $Ui.MainTabControl.Dispatcher.BeginInvoke([Action]{
                if ($script:AppState.CurrentQueryToken -ne $QueryToken) { return }
                $Ui.AssociatedDevicesDataGrid.ItemsSource = $associated
                $script:NearbyAllRows = $null; $script:NearbyNaturalColumnWidths = $null; $Ui.NearbyDataGrid.ItemsSource = @()
                Update-NearbySummary -Ui $Ui
                $script:AppState.SampleData = [pscustomobject]@{ Device=$Device; Associated=$associated; Nearby=@() }
            }) | Out-Null
        }) | Out-Null
    }

    function New-SampleData {
        # fallback sample data when CSV sources are unavailable
        $device = [pscustomobject]@{
            SearchKeys   = @('AO400568', 'HSS-8093577', 'C24102M031')
            DetectedType = 'Tangent'
            Name         = 'AO400568'
            AssetTag     = 'HSS-8093577'
            Serial       = 'C24102M031'
            Model        = 'Dell OptiPlex'
            Parent       = '(n/a)'
            RITM         = 'TRP - 26 May 2025'
            RetireDate   = '31 May 2028'
            LastRounded  = '12 March 2026 - 39 days ago'
            City         = 'Duncan'
            Location     = 'VIHA-CDH-Cowichan District Hospital'
            Building     = 'Main Building'
            Floor        = '1'
            Room         = '1068 (PACU)'
            Department   = 'Medical Device Reprocessing Department (MDRD)'
        }

        $associated = @(
            [pscustomobject]@{ Role='Parent'; Type='Tangent'; Name='AO400568'; AssetTag='HSS-8093577'; Serial='C24102M031'; Model='Dell OptiPlex'; SerialForeground='#1F2937'; SerialToolTip=''; RITM='TRP - 26 May 2025'; Retire='31 May 2028' },
            [pscustomobject]@{ Role='Child'; Type='Cart'; Name='AO400568-CRT'; AssetTag='CO09167'; Serial='1896875-0016'; Model='Capsa Cart'; SerialForeground='#1F2937'; SerialToolTip=''; RITM='-'; Retire='-' }
        )

        $nearbyStatusOptions = @('-','Inaccessible - Asset not found','Inaccessible - In storage','Inaccessible - In use by Customer','Inaccessible - Laptop is not onsite','Inaccessible - Other','Inaccessible - Restricted area','Inaccessible - Room locked - Card Swipe','Inaccessible - Room locked - Key Lock','Inaccessible - Under renovation','Inaccessible - User working at home')
        $nearby = @(
            [pscustomobject]@{ HostName='LD065898'; IPAddress='';             Subnet='';       AssetTag='HSS-8077199'; Location='VIHA-DNDR-Duncan Norcr...'; Building='Main Building'; Floor='1'; Room='101 (#6 Charge Cabinet)'; Department='CHS - Community Health Se...'; MaintenanceType='General Rounding'; LastRounded='20 April 2026'; LastRoundedBackground='PaleGreen'; DaysAgo='0';   Status='Inaccessible - Asset not found' },
            [pscustomobject]@{ HostName='LD065911'; IPAddress='10.64.45.232'; Subnet='VPN';    AssetTag='HSS-8077204'; Location='VIHA-DNDR-Duncan Norcr...'; Building='Main Building'; Floor='1'; Room='101 (#7 Charge Cabinet)'; Department='CHS - Community Health Se...'; MaintenanceType='General Rounding'; LastRounded='20 April 2026'; LastRoundedBackground='PaleGreen'; DaysAgo='0';   Status='Inaccessible - Laptop is not onsite' },
            [pscustomobject]@{ HostName='LD062047'; IPAddress='10.64.47.15';  Subnet='VPN';    AssetTag='HSS-1037495'; Location='VIHA-DNDR-Duncan Norcr...'; Building='Main Building'; Floor='1'; Room='101 (#8 Charge Cabinet)'; Department='CHS (Reception)'; MaintenanceType='General Rounding'; LastRounded='20 April 2026'; LastRoundedBackground='PaleGreen'; DaysAgo='0'; Status='Inaccessible - Laptop is not onsite' },
            [pscustomobject]@{ HostName='PC077708'; IPAddress='10.209.233.167';Subnet='Unknown';AssetTag='HSS-1037501'; Location='VIHA-DNDR-Duncan Norcr...'; Building='Main Building'; Floor='1'; Room='102'; Department='CHS - Community Health Se...'; MaintenanceType='General Rounding'; LastRounded='06 March 2026'; LastRoundedBackground='MistyRose'; DaysAgo='45'; Status='-' },
            [pscustomobject]@{ HostName='LD072236'; IPAddress='10.209.233.47'; Subnet='Unknown';AssetTag='HSS-1037488'; Location='VIHA-DNDR-Duncan Norcr...'; Building='Main Building'; Floor='1'; Room='104 (Chart Room)'; Department='Charting'; MaintenanceType='General Rounding'; LastRounded='20 April 2026'; LastRoundedBackground='PaleGreen'; DaysAgo='0'; Status='-' }
        )
        foreach ($nearbyRow in $nearby) {
            $nearbyRow | Add-Member -NotePropertyName StatusOptions -NotePropertyValue $nearbyStatusOptions -Force
            $nearbyRow | Add-Member -NotePropertyName IsStatusEditable -NotePropertyValue $true -Force
        }

        return [pscustomobject]@{ Device=$device; Associated=$associated; Nearby=$nearby }
    }

    function Set-WindowDataBindings {
        param([hashtable]$Ui,[pscustomobject]$SampleData)
        $device = $SampleData.Device
        $Ui.SelectedDeviceText.Text = $device.Name
        Set-DisplayText -Ui $Ui -BaseName 'DetectedType' -Value $device.DetectedType
        Set-DisplayText -Ui $Ui -BaseName 'HostName' -Value $device.Name
        Set-DisplayText -Ui $Ui -BaseName 'AssetTag' -Value $device.AssetTag
        Set-DisplayText -Ui $Ui -BaseName 'Serial' -Value $device.Serial
        Set-DisplayText -Ui $Ui -BaseName 'Parent' -Value $device.Parent
        Set-DisplayText -Ui $Ui -BaseName 'Ritm' -Value $device.RITM
        Set-DisplayText -Ui $Ui -BaseName 'Retire' -Value (Format-DateLong $device.RetireDate)
        Set-LastRoundedDisplay -Ui $Ui -LastRoundedRaw $device.LastRounded
        $Ui.CityTextBox.Text = $device.City
        $Ui.LocationTextBox.Text = $device.Location
        $Ui.BuildingTextBox.Text = $device.Building
        $Ui.FloorTextBox.Text = $device.Floor
        $Ui.RoomTextBox.Text = $device.Room
        $Ui.DepartmentTextBox.Text = $device.Department
        if ($script:AppState -and $script:AppState.Inventory) { Set-LocationValidationStyle -Ui $Ui -Inventory $script:AppState.Inventory }
        $Ui.LastQueryBadgeText.Text = "Queried $(Get-Date -Format 'HH:mm')"
        Update-NearbySummary -Ui $Ui
        $Ui.AssociatedDevicesDataGrid.ItemsSource = $SampleData.Associated
        $Ui.NearbyDataGrid.ItemsSource = $SampleData.Nearby
    }

    
    function Update-OnlineStatus {
        param([hashtable]$Ui,[string]$HostName)
        $isOnline = $false
        $latencyMs = $null
        try {
            $result = Test-Connection -ComputerName $HostName -Count 1 -ErrorAction Stop
            if ($result) {
                $isOnline = $true
                $latencyMs = [int][Math]::Round(($result | Select-Object -First 1).ResponseTime)
            }
        } catch {}

        if ($isOnline) {
            $Ui.DeviceOnlineText.Text = 'Online'
            $Ui.DeviceOnlineText.Foreground = New-Brush '#16A34A'
            $Ui.DeviceOnlineDot.Fill = New-Brush '#16A34A'
            $Ui.DeviceResponseTimeText.Text = "($latencyMs ms)"
        }
        else {
            $Ui.DeviceOnlineText.Text = 'Offline'
            $Ui.DeviceOnlineText.Foreground = New-Brush '#BE123C'
            $Ui.DeviceOnlineDot.Fill = New-Brush '#BE123C'
            $Ui.DeviceResponseTimeText.Text = '(No response)'
        }

        $Ui.LastQueryBadgeText.Text = "Queried $(Get-Date -Format 'HH:mm:ss')"
    }

    function Set-ConnectivityBadgeUi {
        param([System.Windows.Controls.Border]$Badge,[bool]$IsAvailable)
        if (-not $Badge) { return }
        if ($IsAvailable) { Set-BadgeStyle -Border $Badge -BackgroundHex '#DDF7E5' -ForegroundHex '#15803D' }
        else { Set-BadgeStyle -Border $Badge -BackgroundHex '#FEE2E2' -ForegroundHex '#BE123C' }
    }

    function Set-DeviceNetworkVisibility {
        param([hashtable]$Ui,[bool]$IsVisible)
        $visibility = if ($IsVisible) { 'Visible' } else { 'Collapsed' }
        if ($Ui.DeviceIpText) { $Ui.DeviceIpText.Visibility = $visibility }
        if ($Ui.DeviceSubnetText) { $Ui.DeviceSubnetText.Visibility = $visibility }
        if ($Ui.DeviceUptimeText) { $Ui.DeviceUptimeText.Visibility = $visibility }
        if ($Ui.DevicePendingRebootText) { $Ui.DevicePendingRebootText.Visibility = $visibility }
    }

    function Get-RemoteRestartStatus {
        param([Parameter(Mandatory=$true)][string]$ComputerName)

        $status = [pscustomobject]@{ Uptime='Unavailable'; PendingReboot='Unavailable' }
        $session = $null
        try {
            $sessionOption = New-CimSessionOption -Protocol Dcom
            $session = New-CimSession -ComputerName $ComputerName -SessionOption $sessionOption -OperationTimeoutSec 3 -ErrorAction Stop
            $os = Get-CimInstance -CimSession $session -ClassName Win32_OperatingSystem -OperationTimeoutSec 3 -ErrorAction Stop
            $boot = if ($os.LastBootUpTime -is [datetime]) { [datetime]$os.LastBootUpTime } else { [Management.ManagementDateTimeConverter]::ToDateTime([string]$os.LastBootUpTime) }
            $uptime = (Get-Date) - $boot
            $status.Uptime = '{0}d {1}h {2}m' -f [int][Math]::Floor($uptime.TotalDays),$uptime.Hours,$uptime.Minutes

            $pendingReboot = $false
            foreach ($key in @(
                'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending',
                'SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
            )) {
                try {
                    $regResult = Invoke-CimMethod -CimSession $session -Namespace root/default -ClassName StdRegProv -MethodName EnumKey -Arguments @{ hDefKey=[uint32]2147483650; sSubKeyName=$key } -OperationTimeoutSec 3 -ErrorAction SilentlyContinue
                    if ($regResult.ReturnValue -eq 0) { $pendingReboot = $true }
                } catch {}
            }
            $status.PendingReboot = if ($pendingReboot) { 'Yes' } else { 'No' }
        }
        catch {}
        finally {
            if ($session) { Remove-CimSession -CimSession $session -ErrorAction SilentlyContinue }
        }
        return $status
    }

    function Set-OnlineStatusUi {
        param(
            [hashtable]$Ui,
            [bool]$IsOnline,
            [Nullable[int]]$LatencyMs,
            [string]$IpAddress='',
            [string]$Subnet='Unknown',
            [string]$CheckedHost='',
            [string]$Uptime='Unavailable',
            [string]$PendingReboot='Unavailable'
        )
        if ($IsOnline) {
            $Ui.DeviceOnlineText.Text = 'Online'
            $Ui.DeviceOnlineText.Foreground = New-Brush '#16A34A'
            $Ui.DeviceOnlineDot.Fill = New-Brush '#16A34A'
            if ($Ui.DeviceStatusIcon) { $Ui.DeviceStatusIcon.Background = New-Brush '#16A34A' }
        }
        else {
            $Ui.DeviceOnlineText.Text = 'Offline'
            $Ui.DeviceOnlineText.Foreground = New-Brush '#BE123C'
            $Ui.DeviceOnlineDot.Fill = New-Brush '#BE123C'
            if ($Ui.DeviceStatusIcon) { $Ui.DeviceStatusIcon.Background = New-Brush '#BE123C' }
        }
        if ($IsOnline -and $LatencyMs -ne $null) { $Ui.DeviceResponseTimeText.Text = "($LatencyMs ms)" }
        elseif (-not [string]::IsNullOrWhiteSpace($CheckedHost)) { $Ui.DeviceResponseTimeText.Text = "($CheckedHost)" }
        else { $Ui.DeviceResponseTimeText.Text = '(No response)' }
        Set-DeviceNetworkVisibility -Ui $Ui -IsVisible:$IsOnline
        if ($script:AppState) { $script:AppState.LiveDetailsAvailable = $IsOnline }
        if ($Ui.LiveDetailsButton) { $Ui.LiveDetailsButton.IsEnabled = $IsOnline }
        if ($IsOnline) {
            if ($Ui.DeviceIpText) { $Ui.DeviceIpText.Text = "IP: $(if ([string]::IsNullOrWhiteSpace($IpAddress)) { 'Unknown' } else { $IpAddress })" }
            if ($Ui.DeviceSubnetText) { $Ui.DeviceSubnetText.Text = "Subnet: $(if ([string]::IsNullOrWhiteSpace($Subnet)) { 'Unknown' } else { $Subnet })" }
            if ($Ui.DeviceUptimeText) {
                $Ui.DeviceUptimeText.Text = "Uptime: $Uptime"
                $uptimeDays = if ($Uptime -match '^(\d+)d(?:\s|$)') { [int]$Matches[1] } else { $null }
                $Ui.DeviceUptimeText.Foreground = New-Brush $(
                    if ($null -eq $uptimeDays) { '#64748B' }
                    elseif ($uptimeDays -lt 3) { '#15803D' }
                    elseif ($uptimeDays -lt 5) { '#B45309' }
                    else { '#BE123C' }
                )
            }
            if ($Ui.DevicePendingRebootText) {
                $Ui.DevicePendingRebootText.Text = "Pending reboot: $PendingReboot"
                $Ui.DevicePendingRebootText.Foreground = New-Brush $(if ($PendingReboot -eq 'Yes') { '#BE123C' } elseif ($PendingReboot -eq 'No') { '#15803D' } else { '#64748B' })
            }
        }
        $Ui.LastQueryBadgeText.Text = "Queried $(Get-Date -Format 'HH:mm:ss')"
    }

    function Test-RemoteConnectivity {
        param([string]$HostName,[object]$KnownPingResult=$null,[string]$DataRoot='')
        $result = [pscustomobject]@{ HostName=$HostName; IsOnline=$false; LatencyMs=$null; IpAddress=''; Subnet='Unknown' }
        if ([string]::IsNullOrWhiteSpace($HostName)) { return $result }
        if ($KnownPingResult) {
            $result.IsOnline = [bool]$KnownPingResult.Success
            if ($KnownPingResult.IpAddress -and $KnownPingResult.IpAddress -ne 'Unknown') { $result.IpAddress = [string]$KnownPingResult.IpAddress }
            if ($KnownPingResult.ResponseTime -match '^(\d+(?:\.\d+)?)') { $result.LatencyMs = [int][Math]::Round([double]$Matches[1]) }
            if ($KnownPingResult.Subnet) { $result.Subnet = [string]$KnownPingResult.Subnet }
        }
        if (-not $KnownPingResult) {
            try {
                $reply = Invoke-PingOnce -ComputerName $HostName -TimeoutMilliseconds 1000
                if ($reply -and $reply.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) {
                    $result.IsOnline = $true
                    $latencyValue = Get-FieldValue -Row $reply -Names @('RoundtripTime','ResponseTime','Latency')
                    if (-not [string]::IsNullOrWhiteSpace($latencyValue)) { $result.LatencyMs = [int][Math]::Round([double]$latencyValue) }
                    $result.IpAddress = Get-IPv4AddressFromPingReply -Reply $reply -ComputerName $HostName
                }
            } catch {}
            if ([string]::IsNullOrWhiteSpace($result.IpAddress)) { $result.IpAddress = Resolve-HostIPv4Address -HostName $HostName }
            if (-not [string]::IsNullOrWhiteSpace($result.IpAddress) -and -not [string]::IsNullOrWhiteSpace($DataRoot)) { $result.Subnet = Resolve-SubnetName -IpAddress $result.IpAddress -DataRoot $DataRoot }
        }
        return $result
    }

    function Start-OnlineStatusUpdateAsync {
        param([hashtable]$Ui,[string]$HostName,[string]$QueryToken,[int]$DelayMilliseconds=0)
        if ([string]::IsNullOrWhiteSpace($HostName)) {
            Set-OnlineStatusUi -Ui $Ui -IsOnline:$false -LatencyMs $null
            return
        }
        [System.Threading.Tasks.Task]::Run([Action]{
            try {
                if ($DelayMilliseconds -gt 0) {
                    [System.Threading.Thread]::Sleep($DelayMilliseconds)
                    if (-not [string]::IsNullOrWhiteSpace($QueryToken) -and $script:AppState.CurrentQueryToken -ne $QueryToken) { return }
                }
                $pingResult = Invoke-DevicePing -ComputerName $HostName -DataRoot $script:AppState.DataRoot
                $connectivity = Test-RemoteConnectivity -HostName $HostName -KnownPingResult $pingResult -DataRoot $script:AppState.DataRoot
            }
            catch { $connectivity = [pscustomobject]@{ HostName=$HostName; IsOnline=$false; LatencyMs=$null; IpAddress=''; Subnet='Unknown' } }
            $Ui.MainTabControl.Dispatcher.BeginInvoke([Action]{
                if (-not [string]::IsNullOrWhiteSpace($QueryToken) -and $script:AppState.CurrentQueryToken -ne $QueryToken) { return }
                Set-OnlineStatusUi -Ui $Ui -IsOnline:$connectivity.IsOnline -LatencyMs $connectivity.LatencyMs -IpAddress $connectivity.IpAddress -Subnet $connectivity.Subnet -CheckedHost $connectivity.HostName
                if ($script:AppState.LastStatusMode -ne 'Saved' -and $script:AppState.CurrentDevice) { Set-StatusMessage -Ui $Ui -Mode 'Found' }
            }) | Out-Null
        }) | Out-Null
    }

    function Resolve-CurrentPingTarget {
        param([hashtable]$Ui,[object]$Inventory)
        $device = $script:AppState.CurrentDevice
        if (-not $device -and -not [string]::IsNullOrWhiteSpace($Ui.SearchTextBox.Text)) { $device = Find-InventoryMatch -SearchTerm $Ui.SearchTextBox.Text -Inventory $Inventory }
        $parent = if ($device) { Resolve-ParentDevice -Device $device -Inventory $Inventory } else { $null }
        if ($parent -and -not [string]::IsNullOrWhiteSpace($parent.Name)) { return $parent.Name }
        if ($device -and -not [string]::IsNullOrWhiteSpace($device.Name)) { return $device.Name }
        if (-not [string]::IsNullOrWhiteSpace($Ui.SearchTextBox.Text)) { return $Ui.SearchTextBox.Text.Trim() }
        return $null
    }

    function Invoke-CurrentDevicePing {
        param([hashtable]$Ui,[object]$Inventory,[string]$DataRoot,[switch]$StartContinuous)
        $target = Resolve-CurrentPingTarget -Ui $Ui -Inventory $Inventory
        if ([string]::IsNullOrWhiteSpace($target)) { throw 'Enter or query a device before using Ping.' }

        # Each worker has a PowerShell runspace; raw Task scriptblocks cannot safely
        # call PowerShell helpers. Only the dispatcher timer touches WPF controls.
        foreach ($pendingTimer in @($script:SystemPingTimers)) {
            $pendingState = $pendingTimer.Tag
            if (-not $pendingState.Handle.IsCompleted -and -not $pendingState.Cancelling) {
                $pendingState.Cancelling = $true
                [void]$pendingState.Worker.BeginStop($null,$null)
            }
        }
        $requestId = [guid]::NewGuid().ToString('N')
        $script:CurrentSystemPingRequest = $requestId
        $queryToken = $script:AppState.CurrentQueryToken
        $shared = [hashtable]::Synchronized(@{ Connectivity=$null; Restart=$null })
        $initialState = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
        foreach ($name in @('Invoke-PingOnce','Invoke-DevicePing','Test-RemoteConnectivity','Get-RemoteRestartStatus',
            'Get-FieldValue','Get-IPv4AddressFromPingReply','Resolve-HostIPv4Address','Resolve-SubnetName','ConvertTo-IPv4Bytes')) {
            $definition = (Get-Command $name -CommandType Function).Definition
            $initialState.Commands.Add((New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry -ArgumentList $name,$definition))
        }
        $runspace = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($initialState)
        $runspace.Open()
        $worker = [PowerShell]::Create()
        $worker.Runspace = $runspace
        [void]$worker.AddScript({
            param($target,$dataRoot,$shared)
            $ErrorActionPreference = 'Stop'
            $pingResult = Invoke-DevicePing -ComputerName $target -DataRoot $dataRoot
            $connectivity = Test-RemoteConnectivity -HostName $target -KnownPingResult $pingResult -DataRoot $dataRoot
            # Publish connectivity first, before potentially slow remote management calls.
            $shared.Connectivity = $connectivity
            $shared.Restart = if ($connectivity.IsOnline) { Get-RemoteRestartStatus -ComputerName $target } else { [pscustomobject]@{ Uptime='Unavailable'; PendingReboot='Unavailable' } }
        }.ToString()).AddArgument($target).AddArgument($DataRoot).AddArgument($shared)
        try { $handle = $worker.BeginInvoke() }
        catch { $worker.Dispose(); $runspace.Dispose(); throw }
        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(100)
        $timer.Tag = [pscustomobject]@{
            Ui=$Ui; Worker=$worker; Runspace=$runspace; Handle=$handle; Shared=$shared
            QueryToken=$queryToken; RequestId=$requestId; Target=$target
            StartContinuous=[bool]$StartContinuous; Published=$false; Cancelling=$false
        }
        $timer.Add_Tick({
            param($sender,$eventArgs)
            $state = $sender.Tag
            $current = $script:AppState.CurrentQueryToken -eq $state.QueryToken -and $script:CurrentSystemPingRequest -eq $state.RequestId
            $connectivity = $state.Shared.Connectivity
            $restartStatus = $state.Shared.Restart
            if ($current -and $connectivity -and (-not $state.Published -or $restartStatus)) {
                $uptime = if ($restartStatus) { $restartStatus.Uptime } else { 'Checking...' }
                $pending = if ($restartStatus) { $restartStatus.PendingReboot } else { 'Checking...' }
                Set-OnlineStatusUi -Ui $state.Ui -IsOnline:$connectivity.IsOnline -LatencyMs $connectivity.LatencyMs -IpAddress $connectivity.IpAddress -Subnet $connectivity.Subnet -CheckedHost $connectivity.HostName -Uptime $uptime -PendingReboot $pending
                if (-not $state.Published -and $state.StartContinuous) {
                    Start-ContinuousPingWindow -Target $(if ($connectivity.IpAddress) { $connectivity.IpAddress } else { $state.Target })
                }
                $state.Published = $true
            }
            if (-not $state.Handle.IsCompleted) { return }
            $sender.Stop()
            try {
                [void]$state.Worker.EndInvoke($state.Handle)
                if ($current) {
                    if ($state.Worker.HadErrors) { Set-StatusMessage -Ui $state.Ui -Mode 'Warning' -CustomText 'Network check failed. Try Ping again.' }
                    else { Set-StatusMessage -Ui $state.Ui -Mode 'PingComplete' }
                }
            } catch {
                if ($current) { Set-StatusMessage -Ui $state.Ui -Mode 'Warning' -CustomText 'Network check failed. Try Ping again.' }
            } finally {
                $state.Worker.Dispose()
                $state.Runspace.Dispose()
                [void]$script:SystemPingTimers.Remove($sender)
                $sender.Tag = $null
            }
        })
        [void]$script:SystemPingTimers.Add($timer)
        $timer.Start()
    }

    function Start-DelayedQueryPing {
        param([hashtable]$Ui,[string]$QueryToken,[int]$DelayMilliseconds=2000)
        if (-not $Ui.PingButton -or [string]::IsNullOrWhiteSpace($QueryToken)) { return }

        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds($DelayMilliseconds)
        $timer.Tag = [pscustomobject]@{ Ui=$Ui; QueryToken=$QueryToken }
        $timer.Add_Tick({
            param($sender,$eventArgs)
            $sender.Stop()
            $state = $sender.Tag
            if (-not $state -or -not $script:AppState -or $script:AppState.CurrentQueryToken -ne $state.QueryToken) { return }

            # Route the delayed check through the same button without treating it as
            # an explicit request for a persistent cmd.exe ping window.
            $script:AppState.AutomatedPingClick = $true
            try {
                $state.Ui.PingButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
            }
            finally {
                $script:AppState.AutomatedPingClick = $false
            }
        })
        $timer.Start()
    }

    function Get-DisplaySettingsPath {
        return (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'NewInventoryTool/display-settings.json')
    }

    function Read-DisplayScale {
        param([string]$Path=(Get-DisplaySettingsPath))
        try {
            if (Test-Path -LiteralPath $Path) {
                $settings = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
                return [Math]::Max(100, [Math]::Min(150, [int]$settings.SystemScalePercent))
            }
        } catch {}
        return 100
    }

    function Save-DisplayScale {
        param([int]$Percent,[string]$Path=(Get-DisplaySettingsPath))
        $folder = Split-Path -Parent $Path
        if (-not (Test-Path -LiteralPath $folder)) { [void](New-Item -ItemType Directory -Path $folder -Force) }
        @{ SystemScalePercent=[Math]::Max(100, [Math]::Min(150, $Percent)) } | ConvertTo-Json | Set-Content -LiteralPath $Path -Encoding UTF8
    }

    function Add-SystemDisplayEntries {
        param([System.Windows.DependencyObject]$Root)
        if ($Root -is [System.Windows.FrameworkElement]) {
            $entry = [pscustomobject]@{ Element=$Root; FontSize=$null; Height=$Root.Height; MinHeight=$Root.MinHeight; Margin=$Root.Margin; Rows=@(); Columns=@(); TableMetrics=$null }
            if ($Root -is [System.Windows.Controls.Control] -or $Root -is [System.Windows.Controls.TextBlock]) { $entry.FontSize=$Root.FontSize }
            if ($Root -is [System.Windows.Controls.Grid]) {
                $entry.Rows = @($Root.RowDefinitions | ForEach-Object { [pscustomobject]@{ Row=$_; Height=$_.Height } })
                $entry.Columns = @($Root.ColumnDefinitions | ForEach-Object { [pscustomobject]@{ Column=$_; Width=$_.Width } })
            }
            if ($Root -is [System.Windows.Controls.DataGrid]) {
                # The original table's cell/header styles used 12, independently of
                # the larger inherited DataGrid font. Preserve that 100% baseline.
                $entry.FontSize = 12
                $entry.TableMetrics = [pscustomobject]@{ RowHeight=$Root.RowHeight; HeaderHeight=$Root.ColumnHeaderHeight }
            }
            [void]$script:SystemDisplayEntries.Add($entry)
        }
        foreach ($child in [System.Windows.LogicalTreeHelper]::GetChildren($Root)) {
            if ($child -is [System.Windows.DependencyObject]) { Add-SystemDisplayEntries -Root $child }
        }
    }

    function Set-SystemDisplayScale {
        param([hashtable]$Ui,[int]$Percent)
        $script:SystemDisplayScale = [Math]::Max(100, [Math]::Min(150, $Percent))
        $factor = $script:SystemDisplayScale / 100.0
        $compact = $factor -gt 1
        foreach ($entry in $script:SystemDisplayEntries) {
            $element = $entry.Element
            if ($null -ne $entry.FontSize) { $element.FontSize = $entry.FontSize * $factor }
            if ($entry.TableMetrics) {
                # Generated rows and headers are outside the logical tree captured above.
                $element.RowHeight = $entry.TableMetrics.RowHeight * $factor
                $element.ColumnHeaderHeight = $entry.TableMetrics.HeaderHeight * $factor
            }
            # Recover unused card space and vertical gaps to make room for larger text.
            $gap = if ($compact) { 1.0 / ($factor * $factor) } else { 1.0 }
            $m = $entry.Margin
            $element.Margin = New-Object System.Windows.Thickness -ArgumentList $m.Left,($m.Top * $gap),$m.Right,($m.Bottom * $gap)
            if ($compact -and $entry.Height -ge 350) { $element.Height = [double]::NaN }
            elseif (-not [double]::IsNaN($entry.Height)) { $element.Height = $entry.Height * $factor }
            else { $element.Height = $entry.Height }
            $element.MinHeight = if ($compact -and $entry.MinHeight -ge 350) { 0 } else { $entry.MinHeight * $factor }
            foreach ($row in $entry.Rows) {
                if ($compact -and $row.Height.IsAbsolute) {
                    # Header and card rows follow their contents rather than fixed heights.
                    $row.Row.Height = [System.Windows.GridLength]::Auto
                } else { $row.Row.Height = $row.Height }
            }
            foreach ($column in $entry.Columns) {
                if ($column.Width.IsAbsolute -and $column.Width.Value -ge 80) {
                    $column.Column.Width = New-Object System.Windows.GridLength ($column.Width.Value * $factor)
                } else { $column.Column.Width = $column.Width }
            }
        }
        # Keep a usable comments editor when compact cards follow their contents.
        $Ui.CommentsTextBox.MinHeight = if ($compact) { 50 } else { 0 }
        $Ui.SystemPageHost.Dispatcher.BeginInvoke([Action]{ Update-SystemPageFit -Ui $Ui }.GetNewClosure(), [System.Windows.Threading.DispatcherPriority]::Loaded) | Out-Null
    }

    function Show-DisplaySettings {
        param([hashtable]$Ui)
        $dialog = [System.Windows.Markup.XamlReader]::Parse(@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="Display settings" Width="460" SizeToContent="Height" ResizeMode="NoResize" WindowStartupLocation="CenterOwner" Background="#F4F6F8" ShowInTaskbar="False">
    <StackPanel Margin="24">
        <TextBlock Text="System page size" FontSize="20" FontWeight="SemiBold" Margin="0,0,0,12"/>
        <TextBlock Text="Increase text and control sizes for a smaller laptop screen." TextWrapping="Wrap" FontSize="14" Margin="0,0,0,16"/>
        <DockPanel Margin="0,0,0,8">
            <TextBlock Text="Display size" FontSize="14"/>
            <TextBlock x:Name="ScaleLabel" Text="100%" HorizontalAlignment="Right" FontSize="14" FontWeight="SemiBold"/>
        </DockPanel>
        <Slider x:Name="ScaleSlider" Minimum="100" Maximum="150" TickFrequency="5" IsSnapToTickEnabled="True" TickPlacement="BottomRight" AutoToolTipPlacement="TopLeft"/>
        <TextBlock Text="Spacing adjusts to make room. The page always fits the window; on small windows the size is limited by the available space." TextWrapping="Wrap" FontSize="13" Foreground="#64748B" Margin="0,14,0,18"/>
        <Grid>
            <Button x:Name="ResetButton" Content="Reset to 100%" HorizontalAlignment="Left" Padding="12,6"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button Content="Cancel" IsCancel="True" Padding="12,6" Margin="0,0,8,0"/>
                <Button x:Name="SaveButton" Content="Save" IsDefault="True" Padding="16,6"/>
            </StackPanel>
        </Grid>
    </StackPanel>
</Window>
'@)
        $dialog.Owner = $Ui.Window
        $slider = $dialog.FindName('ScaleSlider')
        $label = $dialog.FindName('ScaleLabel')
        $previous = $script:SystemDisplayScale
        $slider.Value = $previous
        $label.Text = "$previous%"
        $slider.Tag = @{ Ui=$Ui; Label=$label }
        $slider.Add_ValueChanged({
            param($sender,$e)
            $sender.Tag.Label.Text = ('{0:0}%' -f $sender.Value)
            Set-SystemDisplayScale -Ui $sender.Tag.Ui -Percent ([int]$sender.Value)
        })
        $reset = $dialog.FindName('ResetButton')
        $reset.Tag = $slider
        $reset.Add_Click({ param($sender,$e) $sender.Tag.Value = 100 })
        $save = $dialog.FindName('SaveButton')
        $save.Tag = @{ Slider=$slider; Dialog=$dialog }
        $save.Add_Click({
            param($sender,$e)
            try {
                Save-DisplayScale -Percent ([int]$sender.Tag.Slider.Value)
                $sender.Tag.Dialog.DialogResult = $true
            } catch { [void][System.Windows.MessageBox]::Show('The display setting could not be saved. Please try again.', 'Display settings') }
        })
        if ($dialog.ShowDialog() -ne $true) { Set-SystemDisplayScale -Ui $Ui -Percent $previous }
    }

    function Update-SystemPageFit {
        param([hashtable]$Ui)
        $hostPanel = $Ui.SystemPageHost
        $content = $Ui.SystemPageContent
        if (-not $hostPanel.IsVisible -or $hostPanel.ActualWidth -le 0 -or $hostPanel.ActualHeight -le 0) { return }
        $naturalHeight = $content.ActualHeight
        if ($naturalHeight -le 0) { return }
        # Expand the logical canvas before uniformly shrinking it to fit the height.
        # Its rendered width then equals the host width, with undistorted text.
        $scale = [Math]::Min(1.0, [Math]::Min($hostPanel.ActualHeight / $naturalHeight, $hostPanel.ActualWidth / $content.MinWidth))
        $targetWidth = [Math]::Max($content.MinWidth, $hostPanel.ActualWidth / $scale)
        if ([Math]::Abs($content.Width - $targetWidth) -gt 0.5) { $content.Width = $targetWidth }
    }

    function Increment-Fonts {
        param([System.Windows.DependencyObject]$Root)
        if ($null -eq $Root) { return }
        if ($Root -is [System.Windows.Controls.Control] -or $Root -is [System.Windows.Controls.TextBlock]) {
            $skip = ($Root -is [System.Windows.Controls.TextBlock]) -and ($Root.Text -in @('System','Nearby'))
            if (-not $skip) { $Root.FontSize = [Math]::Max(1, $Root.FontSize + 1) }
        }
        $count = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root)
        for ($i=0; $i -lt $count; $i++) {
            Increment-Fonts -Root ([System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i))
        }
    }

    function Clear-WindowData {
        param([hashtable]$Ui,[bool]$ClearNearby=$true)
        foreach ($name in @('DetectedType','HostName','AssetTag','Serial','Parent','Ritm','Retire')) { Set-DisplayText -Ui $Ui -BaseName $name -Value '' }
        Set-ControlText -Control $Ui.SelectedDeviceText -Value ''
        $Ui.LastRoundedLabelText.Foreground = New-Brush '#64748B'
        Set-ControlText -Control $Ui.LastRoundedText -Value ''
        $Ui.LastRoundedText.Foreground = New-Brush '#64748B'
        $Ui.LastRoundedContainer.Background = New-Brush '#F8FAFC'
        $Ui.LastRoundedContainer.BorderBrush = New-Brush '#D9E1EA'
        $Ui.LastRoundedAttentionBadge.Visibility = 'Collapsed'
        foreach ($box in @($Ui.CityTextBox,$Ui.LocationTextBox,$Ui.BuildingTextBox,$Ui.FloorTextBox,$Ui.RoomTextBox,$Ui.DepartmentTextBox)) { Set-ControlText -Control $box -Value ''; $box.Background = New-Brush '#CCF2D3'; $box.BorderBrush = New-Brush '#7CE0A6' }
        $Ui.AssociatedDevicesDataGrid.ItemsSource = @()
        if ($ClearNearby) {
            Update-NearbySummary -Ui $Ui
            $script:NearbyAllRows = $null; $script:NearbyNaturalColumnWidths = $null; $Ui.NearbyDataGrid.ItemsSource = @()
        } else {
            Update-NearbySummary -Ui $Ui
        }
        Set-ControlText -Control $Ui.DeviceOnlineText -Value 'Ready'
        $Ui.DeviceOnlineText.Foreground = New-Brush '#64748B'
        $Ui.DeviceOnlineDot.Fill = New-Brush '#94A3B8'
        Set-ControlText -Control $Ui.DeviceResponseTimeText -Value ''
        Set-ControlText -Control $Ui.LastQueryBadgeText -Value 'Awaiting query'
        Set-ControlText -Control $Ui.DeviceIpText -Value 'IP: Unknown'
        Set-ControlText -Control $Ui.DeviceSubnetText -Value 'Subnet: Unknown'
        Set-ControlText -Control $Ui.DeviceUptimeText -Value 'Uptime: Unknown'
        Set-ControlText -Control $Ui.DevicePendingRebootText -Value 'Pending reboot: Unknown'
        Set-DeviceNetworkVisibility -Ui $Ui -IsVisible:$false
        if ($script:AppState) { $script:AppState.LiveDetailsAvailable = $false }
        if ($Ui.LiveDetailsButton) { $Ui.LiveDetailsButton.IsEnabled = $false }
        Update-FixNameButtonState -Ui $Ui -Device $null -ParentDevice $null
    }
function Find-SampleDevice {
        param([string]$SearchTerm,[pscustomobject]$SampleData)
        $term = $SearchTerm.Trim()
        if ([string]::IsNullOrWhiteSpace($term)) { return $null }
        foreach ($key in $SampleData.Device.SearchKeys) {
            if ($key -like "*$term*" -or $term -like "*$key*") { return $SampleData.Device }
        }
        return $null
    }

    function Get-RoundingMinutes {
        param([hashtable]$Ui)
        $minutes = 0
        if (-not [int]::TryParse($Ui.RoundingTimeTextBox.Text, [ref]$minutes)) { return 0 }
        return [Math]::Min(120, [Math]::Max(1, $minutes))
    }

    function Set-RoundingMinutes {
        param([hashtable]$Ui,[int]$Minutes)
        $Ui.RoundingTimeTextBox.Text = [Math]::Min(120, [Math]::Max(1, $Minutes)).ToString()
    }

    function Get-MaintenanceTypeOrDefault {
        param([string]$MaintenanceType,[string]$DeviceName)
        if (-not [string]::IsNullOrWhiteSpace($MaintenanceType)) { return $MaintenanceType.Trim() }
        if (-not [string]::IsNullOrWhiteSpace($DeviceName) -and $DeviceName.Trim() -match '(?i)^AO') { return 'Mobile Cart' }
        return 'General Rounding'
    }

    function Update-MaintenanceTypeSelection {
        param([hashtable]$Ui,[pscustomobject]$Device,[pscustomobject]$Inventory)
        if (-not $Ui -or -not $Ui.MaintenanceTypeComboBox -or -not $Device) { return }
        $parentDevice = Resolve-ParentDevice -Device $Device -Inventory $Inventory
        $sourceDevice = if ($parentDevice) { $parentDevice } else { $Device }
        $maintenanceType = Get-MaintenanceTypeOrDefault -MaintenanceType ([string]$sourceDevice.MaintenanceType) -DeviceName ([string]$sourceDevice.Name)
        Set-ControlText -Control $Ui.MaintenanceTypeComboBox -Value $maintenanceType
    }

    function Get-RoundingUrlForDevice {
        param([pscustomobject]$CurrentDevice,[hashtable]$RoundingByAssetTag)
        # Rounding is supported only for the four parent-computer families.  Do
        # not allow a peripheral asset tag (or a WT computer) to produce a URL
        # even if it happens to exist in Rounding.csv.
        if (-not $CurrentDevice -or $CurrentDevice.DetectedType -ne 'Computer' -or
            [string]::IsNullOrWhiteSpace([string]$CurrentDevice.Name) -or
            $CurrentDevice.Name.Trim() -notmatch '^(?i)(AO|PC|LD|TD)' -or
            [string]::IsNullOrWhiteSpace([string]$CurrentDevice.AssetTag)) { return $null }
        $key = $CurrentDevice.AssetTag.Trim().ToUpper()
        if ($RoundingByAssetTag.ContainsKey($key)) {
            return "https://devicerounding.nttdatanucleus.com/DeviceMaintenance/Index?DeviceId=$($RoundingByAssetTag[$key])"
        }
        return $null
    }

    function Load-RoundingAssetMap {
        param([string]$ResolvedXamlPath)
        $map = @{}
        $roundingMapPath = Get-RoundingMapPath -ResolvedXamlPath $ResolvedXamlPath
        if (-not (Test-Path -LiteralPath $roundingMapPath)) { return $map }
        try {
            foreach ($r in (Import-Csv -LiteralPath $roundingMapPath)) {
                $assetTag = [string]$r.'Asset Tag'
                $deviceId = [string]$r.SlNo
                if ([string]::IsNullOrWhiteSpace($assetTag) -or [string]::IsNullOrWhiteSpace($deviceId)) { continue }
                $map[$assetTag.Trim().ToUpper()] = $deviceId.Trim()
            }
        } catch {}
        return $map
    }

    function Update-ManualRoundButtonState {
        param([hashtable]$Ui,[pscustomobject]$CurrentDevice,[pscustomobject]$Inventory,[hashtable]$RoundingByAssetTag)
        $roundingDevice = Resolve-ParentDevice -Device $CurrentDevice -Inventory $Inventory
        $url = Get-RoundingUrlForDevice -CurrentDevice $roundingDevice -RoundingByAssetTag $RoundingByAssetTag
        $Ui.ManualRoundButton.Tag = $url
        if (-not [string]::IsNullOrWhiteSpace($url)) {
            $Ui.ManualRoundButton.IsEnabled = $true
            $Ui.ManualRoundButton.ToolTip = $null
            return
        }

        $reason = if (-not $CurrentDevice) {
            'Manual Round is unavailable until a device is selected.'
        } elseif (-not $roundingDevice) {
            'Manual Round is unavailable because no roundable AO, PC, LD, or TD parent device was found.'
        } elseif ([string]::IsNullOrWhiteSpace([string]$roundingDevice.AssetTag)) {
            'Manual Round is unavailable because the selected device has no asset tag.'
        } else {
            "Manual Round is unavailable because no rounding URL was found for asset tag $($roundingDevice.AssetTag) on the parent device."
        }
        $Ui.ManualRoundButton.IsEnabled = $false
        $Ui.ManualRoundButton.ToolTip = $reason
    }

    function Save-RoundingEvent {
        param([hashtable]$Ui,[pscustomobject]$CurrentDevice,[pscustomobject]$Inventory,[hashtable]$RoundingByAssetTag,[string]$ResolvedXamlPath)
        $parentDevice = Resolve-ParentDevice -Device $CurrentDevice -Inventory $Inventory
        if (-not $parentDevice -or $parentDevice.DetectedType -ne 'Computer') {
            [System.Windows.MessageBox]::Show('No parent computer was found in the Computers CSV data. RoundingEvents.csv only accepts parent computer records.', 'Save Event') | Out-Null
            return $false
        }

        $eventLocation = $null
        if ($script:AppState -and $script:AppState.PendingLocation -and $script:AppState.PendingLocation.Device -eq $parentDevice) {
            $eventLocation = $script:AppState.PendingLocation
        }
        $city = if ($eventLocation) { $eventLocation.City } else { $parentDevice.City }
        $location = if ($eventLocation) { $eventLocation.Location } else { $parentDevice.Location }
        $building = if ($eventLocation) { $eventLocation.Building } else { $parentDevice.Building }
        $floor = if ($eventLocation) { $eventLocation.Floor } else { $parentDevice.Floor }
        $room = if ($eventLocation) { $eventLocation.Room } else { $parentDevice.Room }
        $department = if ($eventLocation) { $eventLocation.Department } else { $parentDevice.Department }

        Ensure-OutputFolder -ResolvedXamlPath $ResolvedXamlPath
        $csvPath = Get-RoundingEventsPath -ResolvedXamlPath $ResolvedXamlPath
        $row = [pscustomobject]([ordered]@{
            Timestamp=(Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            AssetTag=$parentDevice.AssetTag; Name=$parentDevice.Name; Serial=$parentDevice.Serial
            City=$city; Location=$location; Building=$building
            Floor=$floor; Room=$room; CheckStatus=$Ui.CheckStatusComboBox.Text
            RoundingMinutes=(Get-RoundingMinutes -Ui $Ui); CableMgmtOK=$(if($Ui.ValidateCableCheckBox.IsChecked){'Yes'}else{'No'})
            CablingNeeded=$(if($Ui.CablingNeededCheckBox.IsChecked){'Yes'}else{'No'})
            LabelOK=$(if($Ui.LabelMonitorCheckBox.IsChecked){'Yes'}else{'No'}); CartOK=$(if($Ui.PhysicalCartCheckBox.IsChecked){'Yes'}else{'No'})
            PeripheralsOK=$(if($Ui.ValidatePeripheralsCheckBox.IsChecked){'Yes'}else{'No'})
            MaintenanceType=$Ui.MaintenanceTypeComboBox.Text; Department=$department
            RoundingUrl=(Get-RoundingUrlForDevice -CurrentDevice $parentDevice -RoundingByAssetTag $RoundingByAssetTag); Comments=$Ui.CommentsTextBox.Text
            # New events remain pending for the external rounding processor.  The
            # only exception is a manual round whose URL was successfully opened.
            Rounded=$(if ($script:ManualRoundUsed) { 'Yes' } else { 'No' })
            NearbyAdded='Yes'
        })
        Add-RoundingCsvRow -Path $csvPath -Row $row
        if ($eventLocation) {
            foreach ($target in @($parentDevice,$CurrentDevice) | Where-Object { $_ } | Select-Object -Unique) {
                $target.City = $city
                $target.Location = $location
                $target.Building = $building
                $target.Floor = $floor
                $target.Room = $room
                $target.Department = $department
            }
            Add-LocationUserAddRow -Inventory $Inventory -City $city -Location $location -Building $building -Floor $floor -Room $room -Department $department
            $script:AppState.PendingLocation = $null
        }
        if ($script:RoundingPlan) { Update-RoundingPlanBadges -Ui $Ui -ResolvedXamlPath $ResolvedXamlPath -Plan $script:RoundingPlan }
        $script:ManualRoundUsed = $false
        Set-StatusMessage -Ui $Ui -Mode 'Saved'
        return $true
    }

    function Save-NearbyEvents {
        param([hashtable]$Ui,[pscustomobject]$Inventory,[hashtable]$RoundingByAssetTag,[string]$ResolvedXamlPath)
        if (-not $Ui -or -not $Ui.NearbyDataGrid) { return }
        Ensure-OutputFolder -ResolvedXamlPath $ResolvedXamlPath
        $csvPath = Get-RoundingEventsPath -ResolvedXamlPath $ResolvedXamlPath
        Load-NearbyRoundingEvents -ResolvedXamlPath $ResolvedXamlPath

        $nearbyRows = @($Ui.NearbyDataGrid.ItemsSource)
        if ($nearbyRows.Count -eq 0) {
            [System.Windows.MessageBox]::Show('There are no Nearby rows to save.', 'Nearby Save') | Out-Null
            return
        }

        $saved = 0
        $savedNearbyKeys = @()
        $savedCurrentKey = ''
        foreach ($item in $nearbyRows) {
            if (-not $item) { continue }
            if ($item.PSObject.Properties.Name -contains 'IsStatusEditable' -and -not [bool]$item.IsStatusEditable) { continue }
            $status = [string]$item.Status
            if ([string]::IsNullOrWhiteSpace($status) -or $status -eq '-') { continue }

            $assetKey = if ($item.AssetTag) { $item.AssetTag.Trim().ToUpperInvariant() } else { '' }
            $isCriticalClinical = ($item.PSObject.Properties.Name -contains 'IsCriticalClinical') -and [bool]$item.IsCriticalClinical
            if (Get-NearbyQualifyingRoundedEvent -AssetKey $assetKey -IsCriticalClinical:$isCriticalClinical) { continue }

            $device = $null
            if ($item.PSObject.Properties.Name -contains 'Device') { $device = $item.Device }
            if (-not $device -and $Inventory -and -not [string]::IsNullOrWhiteSpace($assetKey) -and $Inventory.IndexByAsset -and $Inventory.IndexByAsset.ContainsKey($assetKey)) {
                $device = $Inventory.IndexByAsset[$assetKey]
            }
            if (-not $device) {
                $device = [pscustomobject]@{
                    Name=$item.HostName; AssetTag=$item.AssetTag; Serial=$item.Serial; City=''
                    Location=$item.Location; Building=$item.Building; Floor=$item.Floor; Room=$item.Room
                    Department=$item.Department; DetectedType='Computer'
                }
            }
            $serial = ''
            if ($item.PSObject.Properties.Name -contains 'Serial' -and -not [string]::IsNullOrWhiteSpace([string]$item.Serial)) {
                $serial = [string]$item.Serial
            } elseif ($device -and $device.PSObject.Properties.Name -contains 'Serial') {
                $serial = [string]$device.Serial
            }
            $city = if ($device -and $device.PSObject.Properties.Name -contains 'City' -and -not [string]::IsNullOrWhiteSpace([string]$device.City)) { [string]$device.City } else { '' }

            $row = [pscustomobject]([ordered]@{
                Timestamp=(Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                AssetTag=$item.AssetTag; Name=$item.HostName; Serial=$serial; City=$city; Location=$item.Location; Building=$item.Building; Floor=$item.Floor; Room=$item.Room
                CheckStatus=$(if ([string]::IsNullOrWhiteSpace($item.Status) -or $item.Status -eq '-') { 'Complete' } else { $item.Status })
                RoundingMinutes=3; CableMgmtOK='No'; CablingNeeded='No'; LabelOK='No'; CartOK='No'; PeripheralsOK='No'
                MaintenanceType=$item.MaintenanceType; Department=$item.Department
                RoundingUrl=(Get-RoundingUrlForDevice -CurrentDevice $device -RoundingByAssetTag $RoundingByAssetTag)
                Comments=''; Rounded='No'; NearbyAdded='Yes'
            })
            Add-RoundingCsvRow -Path $csvPath -Row $row
            $saved++
            $nearbyKey = Get-NearbyRowStateKey -Row $item
            if (-not [string]::IsNullOrWhiteSpace($nearbyKey)) {
                $savedNearbyKeys += $nearbyKey
                if ([string]::IsNullOrWhiteSpace($savedCurrentKey)) { $savedCurrentKey = $nearbyKey }
            }
        }

        if ($saved -gt 0) {
            $restoreSavedNearbySelection = $Ui.TodaysRoundedCheckBox -and [bool]$Ui.TodaysRoundedCheckBox.IsChecked -and $savedNearbyKeys.Count -gt 0
            if ($script:RoundingPlan) { Update-RoundingPlanBadges -Ui $Ui -ResolvedXamlPath $ResolvedXamlPath -Plan $script:RoundingPlan }
            Load-NearbyRoundingEvents -ResolvedXamlPath $ResolvedXamlPath
            Update-NearbyRows -Ui $Ui -Inventory $Inventory -ResolvedXamlPath $ResolvedXamlPath
            if ($restoreSavedNearbySelection) {
                Restore-NearbySelectionByKey -Ui $Ui -Keys $savedNearbyKeys -CurrentKey $savedCurrentKey
            }
            Set-StatusMessage -Ui $Ui -Mode 'Saved'
            [System.Windows.MessageBox]::Show("Saved $saved nearby rounding event(s) to:`n$csvPath", 'Nearby Save') | Out-Null
        } else {
            [System.Windows.MessageBox]::Show('Nothing to save. Pick a Nearby status first.', 'Nearby Save') | Out-Null
        }
    }

    function Get-LiveComputerDetails {
        param([Parameter(Mandatory=$true)][string]$ComputerName,[string]$DataRoot='')

        $session = $null
        try {
            # DCOM works with the same remote-management path as the existing WMI
            # features and does not require PowerShell remoting/WinRM to be enabled.
            # Keep each individual remote query short so Live Details remains a
            # quick diagnostic rather than blocking the UI for tens of seconds.
            $sessionOption = New-CimSessionOption -Protocol Dcom
            # OperationTimeoutSec belongs to New-CimSession (not
            # New-CimSessionOption) in Windows PowerShell 5.1.
            $session = New-CimSession -ComputerName $ComputerName -SessionOption $sessionOption -OperationTimeoutSec 3 -ErrorAction Stop

            $os = Get-CimInstance -CimSession $session -ClassName Win32_OperatingSystem -ErrorAction Stop
            $computer = Get-CimInstance -CimSession $session -ClassName Win32_ComputerSystem -ErrorAction Stop
            $bios = Get-CimInstance -CimSession $session -ClassName Win32_BIOS -ErrorAction SilentlyContinue
            $processor = @(Get-CimInstance -CimSession $session -ClassName Win32_Processor -ErrorAction SilentlyContinue | Select-Object -First 1)
            $video = @(Get-CimInstance -CimSession $session -ClassName Win32_VideoController -ErrorAction SilentlyContinue | Where-Object { $_.Name } | Select-Object -ExpandProperty Name -Unique)
            $disk = @(Get-CimInstance -CimSession $session -ClassName Win32_LogicalDisk -Filter "DriveType=3" -ErrorAction SilentlyContinue | Sort-Object DeviceID)
            $network = @(Get-CimInstance -CimSession $session -ClassName Win32_NetworkAdapterConfiguration -Filter "IPEnabled=True" -ErrorAction SilentlyContinue |
                Where-Object { $_.DefaultIPGateway -and @($_.IPAddress | Where-Object { $_ -match '^\d{1,3}(\.\d{1,3}){3}$' }).Length -gt 0 } |
                Select-Object -First 1)
            $enclosure = @(Get-CimInstance -CimSession $session -ClassName Win32_SystemEnclosure -ErrorAction SilentlyContinue | Select-Object -First 1)
            $battery = @(Get-CimInstance -CimSession $session -ClassName Win32_Battery -ErrorAction SilentlyContinue)
            $dockDevices = @(Get-CimInstance -CimSession $session -ClassName Win32_PnPEntity -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -match '(?i)\bdock(?:ing)?\b' -and $_.ConfigManagerErrorCode -eq 0 } |
                Select-Object -Property Name,Manufacturer -Unique)
            $profiles = @(Get-CimInstance -CimSession $session -ClassName Win32_UserProfile -Filter "Special=False" -ErrorAction SilentlyContinue)

            # Win32_ComputerSystem.UserName identifies the interactive user, but
            # WMI does not expose that session's idle time.  Query User uses the
            # Terminal Services RPC endpoint and reports both pieces of data
            # without requiring WinRM/PowerShell remoting on the target.
            $activeUser = if ($computer.UserName) { [string]$computer.UserName } else { 'None' }
            $lastActive = if ($computer.UserName) { 'Unavailable (session idle time could not be read)' } else { 'No signed-in user' }
            try {
                $sessionLines = @(& "$env:SystemRoot\System32\quser.exe" "/server:$ComputerName" 2>$null)
                $header = @($sessionLines | Select-Object -First 1)
                if ($header.Length -gt 0) {
                    $idColumn = ([string]$header[0]).IndexOf(' ID ')
                    $stateColumn = ([string]$header[0]).IndexOf(' STATE ')
                    $idleColumn = ([string]$header[0]).IndexOf(' IDLE TIME ')
                    $logonColumn = ([string]$header[0]).IndexOf(' LOGON TIME ')
                    $userLeaf = if ($computer.UserName) { ([string]$computer.UserName -split '\\')[-1] } else { '' }
                    $sessionRows = @($sessionLines | Select-Object -Skip 1 | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
                    $selectedSession = @()
                    if ($userLeaf) {
                        $selectedSession = @($sessionRows | Where-Object {
                            ([string]$_).TrimStart('>',' ') -match ('^(?i)' + [regex]::Escape($userLeaf) + '\s')
                        } | Select-Object -First 1)
                    }
                    if ($selectedSession.Length -eq 0 -and $stateColumn -ge 0) {
                        $selectedSession = @($sessionRows | Where-Object {
                            ([string]$_).Length -gt $stateColumn -and ([string]$_).Substring($stateColumn) -match '^\s*Active\b'
                        } | Select-Object -First 1)
                    }
                    if ($selectedSession.Length -eq 0) { $selectedSession = @($sessionRows | Select-Object -First 1) }
                    if ($selectedSession.Length -gt 0 -and $idColumn -gt 0 -and $idleColumn -gt $idColumn -and $logonColumn -gt $idleColumn) {
                        $sessionLine = ([string]$selectedSession[0]).PadRight($logonColumn)
                        $sessionUser = @($sessionLine.Substring(0,$idColumn).Trim('>',' ') -split '\s+' | Select-Object -First 1)
                        $sessionUser = if ($sessionUser.Length -gt 0) { [string]$sessionUser[0] } else { '' }
                        if ($sessionUser) {
                            $activeUser = if ($computer.UserName -and ([string]$computer.UserName -match '\\')) {
                                '{0}\{1}' -f (([string]$computer.UserName -split '\\')[0]),$sessionUser
                            } else { $sessionUser }
                        }
                        $idleText = $sessionLine.Substring($idleColumn,$logonColumn-$idleColumn).Trim()
                        $idleSpan = $null
                        if ($idleText -in @('none','.')) { $idleSpan = [TimeSpan]::Zero }
                        elseif ($idleText -match '^(\d+)\+(\d+):(\d+)$') { $idleSpan = New-TimeSpan -Days ([int]$Matches[1]) -Hours ([int]$Matches[2]) -Minutes ([int]$Matches[3]) }
                        elseif ($idleText -match '^(\d+):(\d+)$') { $idleSpan = New-TimeSpan -Hours ([int]$Matches[1]) -Minutes ([int]$Matches[2]) }
                        elseif ($idleText -match '^\d+$') { $idleSpan = New-TimeSpan -Minutes ([int]$idleText) }
                        if ($null -ne $idleSpan) {
                            $lastInputTime = (Get-Date).Subtract($idleSpan)
                            $idleDescription = if ($idleSpan.TotalMinutes -lt 1) { 'active now' } elseif ($idleSpan.TotalDays -ge 1) { '{0}d {1}h idle' -f [int][Math]::Floor($idleSpan.TotalDays),$idleSpan.Hours } elseif ($idleSpan.TotalHours -ge 1) { '{0}h {1}m idle' -f [int][Math]::Floor($idleSpan.TotalHours),$idleSpan.Minutes } else { '{0}m idle' -f [int][Math]::Floor($idleSpan.TotalMinutes) }
                            $lastActive = if ($idleSpan.TotalMinutes -lt 1) { 'Active now' } else { '{0} ({1})' -f $lastInputTime.ToString('dd-MMM-yyyy h:mm tt'),$idleDescription }
                        } else { $lastActive = "Idle time unavailable (Query User reported '$idleText')" }
                    }
                }
            } catch {}

            $monitorIds = @(Get-CimInstance -CimSession $session -Namespace root/wmi -ClassName WmiMonitorID -ErrorAction SilentlyContinue | Where-Object { $_.Active })
            $monitorConnections = @(Get-CimInstance -CimSession $session -Namespace root/wmi -ClassName WmiMonitorConnectionParams -ErrorAction SilentlyContinue)
            $monitorModes = @(Get-CimInstance -CimSession $session -Namespace root/wmi -ClassName WmiMonitorListedSupportedSourceModes -ErrorAction SilentlyContinue)

            $boot = if ($os.LastBootUpTime -is [datetime]) { [datetime]$os.LastBootUpTime } else { [Management.ManagementDateTimeConverter]::ToDateTime([string]$os.LastBootUpTime) }
            $install = if ($os.InstallDate -is [datetime]) { [datetime]$os.InstallDate } else { [Management.ManagementDateTimeConverter]::ToDateTime([string]$os.InstallDate) }
            $uptime = (Get-Date) - $boot
            $totalRam = [double]$computer.TotalPhysicalMemory
            $freeRam = [double]$os.FreePhysicalMemory * 1KB

            $pendingReboot = $false
            foreach ($key in @(
                'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending',
                'SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
            )) {
                try {
                    $regResult = Invoke-CimMethod -CimSession $session -Namespace root/default -ClassName StdRegProv -MethodName EnumKey -Arguments @{ hDefKey=[uint32]2147483650; sSubKeyName=$key } -ErrorAction SilentlyContinue
                    if ($regResult.ReturnValue -eq 0) { $pendingReboot = $true }
                } catch {}
            }

            $bitLocker = 'Unavailable'
            try {
                $encryptedVolumes = @(Get-CimInstance -CimSession $session -Namespace root/cimv2/Security/MicrosoftVolumeEncryption -ClassName Win32_EncryptableVolume -ErrorAction Stop)
                $systemVolume = @($encryptedVolumes | Where-Object { $_.DriveLetter -eq $os.SystemDrive } | Select-Object -First 1)
                if ($systemVolume.Length -gt 0) {
                    $status = Invoke-CimMethod -InputObject $systemVolume[0] -MethodName GetProtectionStatus -ErrorAction Stop
                    $bitLocker = if ($status.ProtectionStatus -eq 1) { 'On' } else { 'Off' }
                }
            } catch {}

            $isLaptop = $false
            if ($enclosure.Length -gt 0) {
                $isLaptop = @($enclosure[0].ChassisTypes | Where-Object { [int]$_ -in @(8,9,10,11,12,14,18,21,30,31,32) }).Length -gt 0
            }
            if ($battery.Length -gt 0) { $isLaptop = $true }
            $powerStatus = if ($battery.Length -gt 0) {
                $pluggedIn = @($battery | Where-Object { [int]$_.BatteryStatus -in @(2,3,6,7,8,9,11) }).Length -gt 0
                if ($pluggedIn) { 'Plugged in' } else {
                    $charges = @($battery | ForEach-Object { if ($null -ne $_.EstimatedChargeRemaining) { "$([int]$_.EstimatedChargeRemaining)%" } else { 'Unknown' } })
                    if ($ComputerName -match '^(?i)AO\d*') { "On battery - Batteries: $($charges -join ', ')" }
                    elseif ($charges.Length -gt 0) { "On battery - $($charges -join ', ')" } else { 'On battery' }
                }
            } elseif ($isLaptop) { 'Battery information unavailable' } else { 'Plugged in (desktop)' }
            $dockInfo = if (-not $isLaptop) { 'Not applicable (desktop)' } elseif ($dockDevices.Length -gt 0) {
                @($dockDevices | ForEach-Object { if ($_.Manufacturer) { "{0} ({1})" -f $_.Name,$_.Manufacturer } else { [string]$_.Name } }) -join '; '
            } else { 'No docking station detected' }

            $ou = 'Unavailable'
            try {
                if (Get-Command Get-ADComputer -ErrorAction SilentlyContinue) {
                    $distinguishedName = [string](Get-ADComputer -Identity $ComputerName -Properties DistinguishedName -ErrorAction Stop).DistinguishedName
                    $ou = ($distinguishedName -replace '^CN=[^,]+,','')
                }
            } catch {}

            $diskTotal = [double](@($disk | Measure-Object -Property Size -Sum).Sum)
            $diskFree = [double](@($disk | Measure-Object -Property FreeSpace -Sum).Sum)
            $ipv4 = ''
            $subnet = ''
            if ($network.Length -gt 0) {
                $addresses = @($network[0].IPAddress)
                for ($i = 0; $i -lt $addresses.Length; $i++) {
                    if ([string]$addresses[$i] -match '^\d{1,3}(\.\d{1,3}){3}$') {
                        $ipv4 = [string]$addresses[$i]
                        break
                    }
                }
            }
            $adapterName = if ($network.Length -gt 0) { [string]$network[0].Description } else { '' }
            $connectionType = if ($adapterName -match '(?i)wi-?fi|wireless|wlan|802\.11') { 'Wi-Fi' } elseif ($adapterName) { 'LAN' } else { 'Not connected' }

            $connectionNames = @{ -2='Internal'; 5='HDMI'; 10='DisplayPort'; 11='DisplayPort'; 12='DisplayPort'; 2147483648='Internal' }
            $monitorLines = @()
            foreach ($monitor in $monitorIds) {
                $instance = [string]$monitor.InstanceName
                $decode = { param($value) -join @($value | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ }) }
                $manufacturer = (& $decode $monitor.ManufacturerName).Trim()
                $model = (& $decode $monitor.UserFriendlyName).Trim()
                $serial = (& $decode $monitor.SerialNumberID).Trim()
                $connection = @($monitorConnections | Where-Object { [string]$_.InstanceName -eq $instance } | Select-Object -First 1)
                $technology = if ($connection.Length -gt 0) { [long]$connection[0].VideoOutputTechnology } else { -1 }
                $connectionName = if ($connectionNames.ContainsKey($technology)) { $connectionNames[$technology] } else { 'Connected' }
                $modeRecord = @($monitorModes | Where-Object { [string]$_.InstanceName -eq $instance } | Select-Object -First 1)
                $resolution = 'Resolution unavailable'
                if ($modeRecord.Length -gt 0 -and $modeRecord[0].MonitorSourceModes) {
                    $preferred = [int]$modeRecord[0].PreferredMonitorSourceModeIndex
                    $modes = @($modeRecord[0].MonitorSourceModes)
                    if ($preferred -ge 0 -and $preferred -lt $modes.Length) { $resolution = "{0}x{1}" -f $modes[$preferred].HorizontalActivePixels,$modes[$preferred].VerticalActivePixels }
                }
                $displayName = (@($manufacturer,$model) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join ' '
                if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = 'Unknown monitor' }
                $serialSuffix = if ($serial) { " SN#$serial" } else { '' }
                $monitorLines += "$displayName [$connectionName] $resolution$serialSuffix"
            }
            $systemDpi = 96
            try {
                $dpiResult = Invoke-CimMethod -CimSession $session -Namespace root/default -ClassName StdRegProv -MethodName GetDWORDValue -Arguments @{ hDefKey=[uint32]2147483649; sSubKeyName='Control Panel\Desktop'; sValueName='LogPixels' } -ErrorAction Stop
                if ($dpiResult.ReturnValue -eq 0 -and [int]$dpiResult.uValue -gt 0) { $systemDpi = [int]$dpiResult.uValue }
            } catch {}
            $dpiPercent = [int][Math]::Round(100 * $systemDpi / 96)
            $monitorLines = @($monitorLines | ForEach-Object {
                if ($_ -match ' SN#') { $_ -replace ' SN#', " @ $dpiPercent% SN#" } else { "$_ @ $dpiPercent%" }
            })
            $monitorLines += "System DPI: $dpiPercent% ($systemDpi DPI)"

            return [pscustomobject]@{
                ComputerName=[string]$computer.Name; OU=$ou; OS=("{0} ({1})" -f $os.Caption,$os.OSArchitecture); Build=[string]$os.BuildNumber
                Uptime=$uptime; InstallDate=$install; DiskTotal=$diskTotal; DiskFree=$diskFree; RamTotal=$totalRam; RamFree=$freeRam
                BitLocker=$bitLocker; PendingReboot=$pendingReboot; ActiveUser=$activeUser; LastActive=$lastActive; PowerStatus=$powerStatus
                Manufacturer=[string]$computer.Manufacturer; Model=[string]$computer.Model; Serial=$(if ($bios) { [string]$bios.SerialNumber } else { 'Unavailable' })
                Bios=$(if ($bios) { [string]$bios.SMBIOSBIOSVersion } else { 'Unavailable' }); Processor=$(if ($processor.Length -gt 0) { [string]$processor[0].Name } else { 'Unavailable' })
                GPU=$(if ($video.Length -gt 0) { $video -join '; ' } else { 'Unavailable' }); ConnectionType=$connectionType
                IP=$(if ($ipv4) { $ipv4 } else { 'Unavailable' }); Subnet=$(if ($ipv4 -and $DataRoot) { Resolve-SubnetName -IpAddress $ipv4 -DataRoot $DataRoot } else { 'Unknown' }); Adapter=$(if ($adapterName) { $adapterName } else { 'Unavailable' })
                IsLaptop=$isLaptop; Dock=$dockInfo; ShowDock=($isLaptop -and $dockDevices.Length -gt 0)
                Monitors=($monitorLines -join "`n"); UserProfileCount=$profiles.Length
            }
        } finally {
            if ($session) { Remove-CimSession -CimSession $session -ErrorAction SilentlyContinue }
        }
    }

    function Show-LiveDetailsDialog {
        param([Parameter(Mandatory=$true)][pscustomobject]$Details,[System.Windows.Window]$Owner)

        $dialogXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
 Title="Live computer details" Width="920" Height="690" MinWidth="760" MinHeight="560" WindowStartupLocation="CenterOwner" Background="#F3F5F7" FontFamily="Segoe UI" FontSize="13">
 <Window.Resources>
  <Style x:Key="Card" TargetType="Border"><Setter Property="Background" Value="White"/><Setter Property="BorderBrush" Value="#D1D8E0"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="6"/><Setter Property="Padding" Value="16"/><Setter Property="Margin" Value="0,0,12,12"/></Style>
  <Style x:Key="Label" TargetType="TextBlock"><Setter Property="Foreground" Value="#64748B"/><Setter Property="Margin" Value="0,5,10,5"/></Style>
  <Style x:Key="Value" TargetType="TextBlock"><Setter Property="Foreground" Value="#0F172A"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="Margin" Value="0,5,0,5"/></Style>
 </Window.Resources>
 <DockPanel Margin="20">
  <Grid DockPanel.Dock="Top" Margin="0,0,0,15"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><StackPanel><TextBlock x:Name="TitleText" FontSize="22" FontWeight="SemiBold" Foreground="#0F172A"/><TextBlock Text="Live data from the computer" Foreground="#64748B" Margin="0,3,0,0"/></StackPanel><Border x:Name="UptimeBadge" Grid.Column="1" CornerRadius="5" Padding="12,7" VerticalAlignment="Center"><TextBlock x:Name="UptimeText" FontWeight="SemiBold"/></Border></Grid>
  <ScrollViewer VerticalScrollBarVisibility="Auto"><Grid><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
   <StackPanel Grid.Column="0">
    <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="SYSTEM" Foreground="#0F5EA8" FontWeight="Bold" Margin="0,0,0,8"/><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="115"/><ColumnDefinition/></Grid.ColumnDefinitions><Grid.RowDefinitions><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/></Grid.RowDefinitions><TextBlock Style="{StaticResource Label}" Text="OU"/><TextBlock x:Name="OUValue" Grid.Column="1" Style="{StaticResource Value}"/><TextBlock Grid.Row="1" Style="{StaticResource Label}" Text="Operating system"/><TextBlock x:Name="OSValue" Grid.Row="1" Grid.Column="1" Style="{StaticResource Value}"/><TextBlock Grid.Row="2" Style="{StaticResource Label}" Text="Install date"/><TextBlock x:Name="InstallValue" Grid.Row="2" Grid.Column="1" Style="{StaticResource Value}"/><TextBlock Grid.Row="3" Style="{StaticResource Label}" Text="BitLocker"/><TextBlock x:Name="BitLockerValue" Grid.Row="3" Grid.Column="1" Style="{StaticResource Value}"/><TextBlock Grid.Row="4" Style="{StaticResource Label}" Text="Pending reboot"/><Border x:Name="RebootBadge" Grid.Row="4" Grid.Column="1" CornerRadius="4" Padding="8,3" HorizontalAlignment="Left"><TextBlock x:Name="RebootValue" FontWeight="SemiBold"/></Border><TextBlock Grid.Row="5" Style="{StaticResource Label}" Text="User profiles"/><TextBlock x:Name="ProfilesValue" Grid.Row="5" Grid.Column="1" Style="{StaticResource Value}"/></Grid></StackPanel></Border>
    <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="STORAGE &amp; MEMORY" Foreground="#0F5EA8" FontWeight="Bold" Margin="0,0,0,10"/><TextBlock x:Name="DiskText"/><ProgressBar x:Name="DiskBar" Height="8" Margin="0,7,0,14" Background="#E2E8F0" Foreground="#22C55E"/><TextBlock x:Name="RamText"/><ProgressBar x:Name="RamBar" Height="8" Margin="0,7,0,0" Background="#E2E8F0" Foreground="#D59B20"/></StackPanel></Border>
    <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="USER &amp; POWER" Foreground="#0F5EA8" FontWeight="Bold" Margin="0,0,0,8"/><TextBlock Text="Signed-in user" Style="{StaticResource Label}"/><TextBlock x:Name="UserValue" Style="{StaticResource Value}"/><TextBlock Text="Last active" Style="{StaticResource Label}"/><TextBlock x:Name="LastActiveValue" Style="{StaticResource Value}"/><TextBlock Text="Power status" Style="{StaticResource Label}"/><TextBlock x:Name="PowerValue" Style="{StaticResource Value}"/><StackPanel x:Name="DockPanel"><TextBlock Text="Docking station" Style="{StaticResource Label}"/><TextBlock x:Name="DockValue" Style="{StaticResource Value}"/></StackPanel></StackPanel></Border>
   </StackPanel>
   <StackPanel Grid.Column="1">
    <Border Style="{StaticResource Card}" Margin="0,0,0,12"><StackPanel><TextBlock Text="HARDWARE" Foreground="#0F5EA8" FontWeight="Bold" Margin="0,0,0,8"/><TextBlock Text="Manufacturer / model" Style="{StaticResource Label}"/><TextBlock x:Name="ModelValue" Style="{StaticResource Value}"/><TextBlock Text="Serial number" Style="{StaticResource Label}"/><TextBlock x:Name="SerialValue" Style="{StaticResource Value}"/><TextBlock Text="BIOS" Style="{StaticResource Label}"/><TextBlock x:Name="BiosValue" Style="{StaticResource Value}"/><TextBlock Text="Processor" Style="{StaticResource Label}"/><TextBlock x:Name="ProcessorValue" Style="{StaticResource Value}"/><TextBlock Text="Graphics" Style="{StaticResource Label}"/><TextBlock x:Name="GpuValue" Style="{StaticResource Value}"/><TextBlock Text="Monitors" Style="{StaticResource Label}"/><TextBlock x:Name="MonitorsValue" Style="{StaticResource Value}"/></StackPanel></Border>
    <Border Style="{StaticResource Card}" Margin="0"><StackPanel><TextBlock Text="ACTIVE NETWORK" Foreground="#0F5EA8" FontWeight="Bold" Margin="0,0,0,8"/><Border Background="#DCEEFF" CornerRadius="4" Padding="9,5" HorizontalAlignment="Left" Margin="0,0,0,8"><TextBlock x:Name="ConnectionValue" Foreground="#0F5EA8" FontWeight="SemiBold"/></Border><TextBlock Text="IP address" Style="{StaticResource Label}"/><TextBlock x:Name="IpValue" Style="{StaticResource Value}"/><TextBlock Text="Subnet" Style="{StaticResource Label}"/><TextBlock x:Name="SubnetValue" Style="{StaticResource Value}"/><TextBlock Text="Adapter" Style="{StaticResource Label}"/><TextBlock x:Name="AdapterValue" Style="{StaticResource Value}"/></StackPanel></Border>
   </StackPanel>
  </Grid></ScrollViewer>
 </DockPanel>
</Window>
'@
        $reader = New-Object System.Xml.XmlNodeReader ([xml]$dialogXaml)
        $dialog = [Windows.Markup.XamlReader]::Load($reader)
        if ($Owner) { $dialog.Owner = $Owner }
        $setText = { param($name,$value) $dialog.FindName($name).Text = [string]$value }
        & $setText 'TitleText' $Details.ComputerName
        & $setText 'OUValue' $Details.OU
        & $setText 'OSValue' ("{0}  Build {1}" -f $Details.OS,$Details.Build)
        & $setText 'InstallValue' $Details.InstallDate.ToString('dd-MMM-yyyy h:mm tt')
        & $setText 'BitLockerValue' $Details.BitLocker
        & $setText 'RebootValue' $(if ($Details.PendingReboot) { 'Yes' } else { 'No' })
        & $setText 'ProfilesValue' $Details.UserProfileCount
        & $setText 'UserValue' $Details.ActiveUser; & $setText 'LastActiveValue' $Details.LastActive; & $setText 'PowerValue' $Details.PowerStatus; & $setText 'DockValue' $Details.Dock
        $dialog.FindName('DockPanel').Visibility = if ($Details.ShowDock) { 'Visible' } else { 'Collapsed' }
        & $setText 'ModelValue' ("{0} {1}" -f $Details.Manufacturer,$Details.Model)
        & $setText 'SerialValue' $Details.Serial; & $setText 'BiosValue' $Details.Bios; & $setText 'ProcessorValue' $Details.Processor; & $setText 'GpuValue' $Details.GPU; & $setText 'MonitorsValue' $Details.Monitors
        & $setText 'ConnectionValue' $Details.ConnectionType; & $setText 'IpValue' $Details.IP; & $setText 'SubnetValue' $Details.Subnet; & $setText 'AdapterValue' $Details.Adapter

        $days = [int][Math]::Floor($Details.Uptime.TotalDays); $hours = $Details.Uptime.Hours
        & $setText 'UptimeText' ("Uptime  {0} days, {1} hours" -f $days,$hours)
        $uptimeBadge = $dialog.FindName('UptimeBadge'); $uptimeText = $dialog.FindName('UptimeText')
        if ($Details.Uptime.TotalDays -ge 3) { $uptimeBadge.Background=New-Brush '#FCE3E5'; $uptimeText.Foreground=New-Brush '#BE123C' }
        elseif ($Details.Uptime.TotalDays -gt 2) { $uptimeBadge.Background=New-Brush '#FEE7C3'; $uptimeText.Foreground=New-Brush '#B45309' }
        else { $uptimeBadge.Background=New-Brush '#DDF7E5'; $uptimeText.Foreground=New-Brush '#15803D' }
        $rebootBadge=$dialog.FindName('RebootBadge'); $rebootText=$dialog.FindName('RebootValue')
        if ($Details.PendingReboot) { $rebootBadge.Background=New-Brush '#FCE3E5'; $rebootText.Foreground=New-Brush '#BE123C' } else { $rebootBadge.Background=New-Brush '#DDF7E5'; $rebootText.Foreground=New-Brush '#15803D' }

        $gb=1GB; $diskUsed=[Math]::Max([double]0, [double]$Details.DiskTotal-[double]$Details.DiskFree); $ramUsed=[Math]::Max([double]0, [double]$Details.RamTotal-[double]$Details.RamFree)
        & $setText 'DiskText' ("Fixed disks   {0:N0} GB used, {1:N0} GB free, {2:N0} GB total" -f ($diskUsed/$gb),($Details.DiskFree/$gb),($Details.DiskTotal/$gb))
        & $setText 'RamText' ("RAM   {0:N1} GB used, {1:N1} GB free, {2:N1} GB total" -f ($ramUsed/$gb),($Details.RamFree/$gb),($Details.RamTotal/$gb))
        $dialog.FindName('DiskBar').Value=if($Details.DiskTotal -gt 0){100*$diskUsed/$Details.DiskTotal}else{0}
        $dialog.FindName('RamBar').Value=if($Details.RamTotal -gt 0){100*$ramUsed/$Details.RamTotal}else{0}
        $dialog.ShowDialog() | Out-Null
    }

    function Toggle-LocationEditMode {
        param([hashtable]$Ui,[bool]$IsEditing,[pscustomobject]$Inventory)
        $readOnlyControls = @($Ui.CityTextBox,$Ui.LocationTextBox,$Ui.BuildingTextBox,$Ui.FloorTextBox,$Ui.RoomTextBox,$Ui.DepartmentTextBox)
        $comboControls = @($Ui.CityComboBox,$Ui.LocationComboBox,$Ui.BuildingComboBox,$Ui.FloorComboBox,$Ui.RoomComboBox,$Ui.DepartmentComboBox)
        $visible = [System.Windows.Visibility]::Visible
        $collapsed = [System.Windows.Visibility]::Collapsed
        foreach ($control in $readOnlyControls) { if ($control) { $control.Visibility = if ($IsEditing) { $collapsed } else { $visible } } }
        foreach ($control in $comboControls) { if ($control) { $control.Visibility = if ($IsEditing) { $visible } else { $collapsed } } }
        $Ui.CancelEditLocationButton.Visibility = if ($IsEditing) { $visible } else { $collapsed }
        $Ui.EditLocationButton.Content = if ($IsEditing) { 'Save' } else { 'Edit Location' }
        if ($IsEditing -and $Inventory) {
            $editablePairs = @(
                [pscustomobject]@{ Combo=$Ui.CityComboBox; TextBox=$Ui.CityTextBox },
                [pscustomobject]@{ Combo=$Ui.LocationComboBox; TextBox=$Ui.LocationTextBox },
                [pscustomobject]@{ Combo=$Ui.BuildingComboBox; TextBox=$Ui.BuildingTextBox },
                [pscustomobject]@{ Combo=$Ui.FloorComboBox; TextBox=$Ui.FloorTextBox },
                [pscustomobject]@{ Combo=$Ui.RoomComboBox; TextBox=$Ui.RoomTextBox },
                [pscustomobject]@{ Combo=$Ui.DepartmentComboBox; TextBox=$Ui.DepartmentTextBox }
            )
            foreach ($pair in $editablePairs) {
                if (-not $pair.Combo -or -not $pair.TextBox) { continue }
                $pair.Combo.IsEditable = $true
                $pair.Combo.Text = $pair.TextBox.Text
            }
            $initialValues = @{
                City = [string]$Ui.CityTextBox.Text
                Location = [string]$Ui.LocationTextBox.Text
                Building = [string]$Ui.BuildingTextBox.Text
                Floor = [string]$Ui.FloorTextBox.Text
                Room = [string]$Ui.RoomTextBox.Text
                Department = [string]$Ui.DepartmentTextBox.Text
            }
            Populate-LocationCombos -Ui $Ui -Inventory $Inventory -InitialValues $initialValues
        }
        Update-CheckCompleteButtonState -Ui $Ui
    }

    function Get-LocationUserAddsPath {
        param([pscustomobject]$Inventory)
        $folder = if ($Inventory -and -not [string]::IsNullOrWhiteSpace($Inventory.SiteFolderPath) -and (Test-Path -LiteralPath $Inventory.SiteFolderPath)) { $Inventory.SiteFolderPath } elseif ($Inventory) { $Inventory.DataRoot } else { $null }
        if ([string]::IsNullOrWhiteSpace($folder)) { return $null }
        $existing = @(Get-ChildItem -LiteralPath $folder -File -Filter 'LocationMaster-UserAdds*.csv' -ErrorAction SilentlyContinue | Sort-Object Name | Select-Object -First 1)
        if ($existing.Count -gt 0) { return $existing[0].FullName }
        $suffix = if ($Inventory -and -not [string]::IsNullOrWhiteSpace($Inventory.SiteFolderPath)) { ' - ' + (Split-Path -Leaf $Inventory.SiteFolderPath) } else { '' }
        return (Join-Path $folder ("LocationMaster-UserAdds$suffix.csv"))
    }

    function Add-LocationUserAddRow {
        param([pscustomobject]$Inventory,[string]$City,[string]$Location,[string]$Building,[string]$Floor,[string]$Room,[string]$Department)
        if (-not $Inventory) { return }
        if ([string]::IsNullOrWhiteSpace($City) -and [string]::IsNullOrWhiteSpace($Location) -and [string]::IsNullOrWhiteSpace($Building) -and [string]::IsNullOrWhiteSpace($Floor) -and [string]::IsNullOrWhiteSpace($Room) -and [string]::IsNullOrWhiteSpace($Department)) { return }
        $newRow = New-LocationHierarchyRow -City $City -Location $Location -Building $Building -Floor $Floor -Room $Room -Department $Department
        $newKey = '{0}|{1}|{2}|{3}|{4}|{5}' -f (Normalize-LocationValue $City),(Normalize-LocationValue $Location),(Normalize-LocationValue $Building),(Normalize-LocationValue $Floor),(Normalize-LocationValue $Room),(Normalize-LocationValue $Department)
        foreach ($row in @(Get-LocationHierarchyRows -Inventory $Inventory)) {
            $key = '{0}|{1}|{2}|{3}|{4}|{5}' -f (Normalize-LocationValue $row.City),(Normalize-LocationValue $row.Location),(Normalize-LocationValue $row.Building),(Normalize-LocationValue $row.Floor),(Normalize-LocationValue $row.Room),(Normalize-LocationValue $row.Department)
            if ($key -eq $newKey) { return }
        }
        $path = Get-LocationUserAddsPath -Inventory $Inventory
        if (-not [string]::IsNullOrWhiteSpace($path)) {
            $dir = Split-Path -Path $path -Parent
            if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
            @($newRow) | Export-Csv -Path $path -NoTypeInformation -Append:((Test-Path -LiteralPath $path)) -Force
        }
        $Inventory.Locations = @($Inventory.Locations) + $newRow
        if ($Inventory.PSObject.Properties.Name -contains 'LocationHierarchyRows') {
            $Inventory.LocationHierarchyRows = @($Inventory.LocationHierarchyRows) + $newRow
        }
    }

    function Save-LocationValues {
        param([hashtable]$Ui)

        Set-ControlText -Control $Ui.CityTextBox -Value $Ui.CityComboBox.Text
        Set-ControlText -Control $Ui.LocationTextBox -Value $Ui.LocationComboBox.Text
        Set-ControlText -Control $Ui.BuildingTextBox -Value $Ui.BuildingComboBox.Text
        Set-ControlText -Control $Ui.FloorTextBox -Value $Ui.FloorComboBox.Text
        Set-ControlText -Control $Ui.RoomTextBox -Value $Ui.RoomComboBox.Text
        Set-ControlText -Control $Ui.DepartmentTextBox -Value $Ui.DepartmentComboBox.Text
        Update-CheckCompleteButtonState -Ui $Ui
        if ($script:AppState) {
            $locationDevice = if ($script:AppState.SelectedSummaryParent) { $script:AppState.SelectedSummaryParent } else { $script:AppState.SelectedSummaryDevice }
            $script:AppState.PendingLocation = [pscustomobject]@{
                Device = $locationDevice
                City = [string]$Ui.CityTextBox.Text
                Location = [string]$Ui.LocationTextBox.Text
                Building = [string]$Ui.BuildingTextBox.Text
                Floor = [string]$Ui.FloorTextBox.Text
                Room = [string]$Ui.RoomTextBox.Text
                Department = [string]$Ui.DepartmentTextBox.Text
            }
            if ($script:AppState.Inventory) {
                Set-LocationValidationStyle -Ui $Ui -Inventory $script:AppState.Inventory
            }
        }
    }

    $resolvedXamlPath = (Resolve-Path -LiteralPath $XamlPath).Path
    $window = ConvertFrom-XamlFile -Path $resolvedXamlPath
    Set-WindowIconFromFile -Window $window -ResolvedXamlPath $resolvedXamlPath

    $ui = Get-NamedControls -Window $window -Names @(
        'SearchTextBox','QueryButton','PingButton','LiveDetailsButton','MonitorLabelButton','LookupSubnetButton','EditSubnetButton',
        'SettingsButton','MainTabControl','SystemTab','SystemPageHost','SystemPageContent','NearbyTab','SelectedDeviceText','DeviceStatusIcon','DeviceOnlineText','DeviceOnlineDot','DeviceResponseTimeText','LastQueryBadgeText',
        'DetectedTypeDisplay','HostNameDisplay','AssetTagDisplay','SerialDisplay','ParentDisplay','RitmDisplay','RetireDisplay',
        'DetectedTypeTextBox','HostNameTextBox','AssetTagTextBox','SerialNumberTextBox','ParentTextBox','RitmTextBox','RetireDateTextBox','LastRoundedContainer','LastRoundedLabelText','LastRoundedText','LastRoundedAttentionBadge','LastRoundedAttentionText',
        'AssociatedDevicesDataGrid','FixNameButton',
        'AddPeripheralButton','RemovePeripheralButton','ValidateAssociatedButton',
        'CityTextBox','LocationTextBox','BuildingTextBox','FloorTextBox','RoomTextBox','DepartmentTextBox',
        'CityComboBox','LocationComboBox','BuildingComboBox','FloorComboBox','RoomComboBox','DepartmentComboBox',
        'EditLocationButton','CancelEditLocationButton',
        'MaintenanceTypeComboBox','CheckStatusComboBox','RoundingTimeTextBox',
        'RoundingTimeUpButton','RoundingTimeDownButton',
        'ValidateCableCheckBox','LabelMonitorCheckBox','ValidatePeripheralsCheckBox',
        'CablingNeededCheckBox','PhysicalCartCheckBox','AddDeviceToTrackerCheckBox',
        'CheckCompleteButton','SaveEventButton','ManualRoundButton','CommentsTextBox',
        'NearbyScopeSummaryText','FileEditorButton','RebuildNearbyButton','PingAllButton','IsolateNearbyButton','ClearNearbyButton',
        'NearbyDataGrid','NearbySaveButton','ShowAllNearbyButton',
        'ShowAllNearbyCheckBox','TodaysRoundedCheckBox','ExcludedCheckBox','RecentlyRoundedCheckBox','CriticalClinicalCheckBox',
        'DataPathText','OutputPathText','DaysPerWeekBadge','DaysPerWeekBadgeText','TodayBadge','TodayBadgeText','ThisWeekBadge','ThisWeekBadgeText','RemainingPerDayBadge','RemainingPerDayBadgeText','StatusMessageBadge','DataFileBadge','DataFileBadgeText','DeviceIpText','DeviceSubnetText','DeviceUptimeText','DevicePendingRebootText'
    )
    $ui.Window = $window
    $ui.SystemPageHost.Add_SizeChanged({ Update-SystemPageFit -Ui $ui })
    $ui.SystemPageContent.Add_Loaded({ Update-SystemPageFit -Ui $ui })
    $ui.SystemPageContent.Add_SizeChanged({
        param($sender,$e)
        if ($e.HeightChanged) { Update-SystemPageFit -Ui $ui }
    })

    $dataRoot = Join-Path (Split-Path -Parent $resolvedXamlPath) 'Data'
    $availableSites = Get-InventorySites -DataRoot $dataRoot
    $selectedSite = Select-InventorySite -Sites $availableSites
    if ($availableSites.Count -gt 0 -and $null -eq $selectedSite) { return }

    $siteFolderPath = if ($selectedSite) { $selectedSite.FolderPath } else { $null }
    $siteName = if ($selectedSite) { $selectedSite.Name } else { 'All Sites' }
    $inventory = Load-InventoryData -ResolvedXamlPath $resolvedXamlPath -SiteFolderPath $siteFolderPath
    $roundingByAssetTag = Load-RoundingAssetMap -ResolvedXamlPath $resolvedXamlPath
    $script:ManualRoundUsed = $false
    $roundingTimer = New-Object System.Windows.Threading.DispatcherTimer
    $roundingTimer.Interval = [TimeSpan]::FromSeconds(1)
    $script:RoundingStartTimeUtc = $null
    $script:RoundingBaseMinutes = 3
    $roundingTimer.Add_Tick({
        if (-not $script:RoundingStartTimeUtc) { return }
        $elapsed = [DateTime]::UtcNow - $script:RoundingStartTimeUtc
        $elapsedMinutes = [int][Math]::Floor($elapsed.TotalMinutes)
        $target = $script:RoundingBaseMinutes
        if ($elapsedMinutes -ge $script:RoundingBaseMinutes) { $target = [Math]::Min(120, $elapsedMinutes) }
        if ((Get-RoundingMinutes -Ui $ui) -lt $target) { Set-RoundingMinutes -Ui $ui -Minutes $target }
    })
    $dataFiles = Get-DataFileInfo -ResolvedXamlPath $resolvedXamlPath -SiteFolderPath $siteFolderPath
    $script:AppState = [pscustomobject]@{ LastStatusMode='Ready'; SampleData=$null; CurrentDevice=$null; CurrentQueryToken=''; Inventory=$inventory; SelectedSiteName=$siteName; SelectedSummaryDevice=$null; SelectedSummaryParent=$null; PendingLocation=$null; DataRoot=$dataRoot; DataFiles=$dataFiles; ActiveNearbyScopes=(New-Object 'System.Collections.Generic.HashSet[string]'); NearbyIsolatedHostNames=(New-Object 'System.Collections.Generic.HashSet[string]'); NearbyContextSelectedRows=@(); NearbyRoundedTodayAssetTags=(New-Object 'System.Collections.Generic.HashSet[string]'); NearbyRoundedWeekEventsByAsset=(New-Object 'System.Collections.Generic.Dictionary[string,object]'); NearbyRoundedEventsByAsset=(New-Object 'System.Collections.Generic.Dictionary[string,object]'); NearbyReturnState=$null; QueryStartedFromNearby=$false; AutomatedPingClick=$false; NearbyPingInProgress=$false; LiveDetailsAvailable=$false }

    Clear-WindowData -Ui $ui
    Set-RoundingMinutes -Ui $ui -Minutes 3
    Increment-Fonts -Root $window
    Set-StatusMessage -Ui $ui -Mode 'Ready'
    Update-DataFileBadge -Ui $ui -DataFiles $dataFiles
    Toggle-LocationEditMode -Ui $ui -IsEditing:$false
    Register-SummaryClipboardCopy -Ui $ui
    if ($ui.NearbyDataGrid) {
        # WPF exposes vertical wheel input as a routed event, but precision
        # touchpads send native WM_MOUSEHWHEEL messages for a two-finger
        # horizontal gesture.  Bridge those messages to the Nearby grid's
        # ScrollViewer so the gesture works without dragging the scrollbar.
        $window.Add_SourceInitialized({
            $source = [System.Windows.Interop.HwndSource]::FromVisual($window)
            if (-not $source) { return }
            $script:NearbyHorizontalWheelHook = [System.Windows.Interop.HwndSourceHook]{
                param($hwnd, $msg, $wParam, $lParam, [ref]$handled)
                if ($msg -ne 0x020E -or -not $ui.NearbyDataGrid.IsMouseOver) { return [IntPtr]::Zero }
                $scrollViewer = Find-VisualChildByType -Root $ui.NearbyDataGrid -Type ([System.Windows.Controls.ScrollViewer])
                if (-not $scrollViewer) { return [IntPtr]::Zero }
                $delta = ([int64]$wParam -shr 16) -band 0xFFFF
                if ($delta -ge 0x8000) { $delta -= 0x10000 }
                if ($delta -gt 0) { $scrollViewer.LineRight() } else { $scrollViewer.LineLeft() }
                $handled.Value = $true
                return [IntPtr]::Zero
            }
            $source.AddHook($script:NearbyHorizontalWheelHook)
        })
        $nearbyWheelHandler = [System.Windows.Input.MouseWheelEventHandler]{
            param($sender, $e)
            $scrollViewer = Find-VisualChildByType -Root $ui.NearbyDataGrid -Type ([System.Windows.Controls.ScrollViewer])
            if ($null -eq $scrollViewer) { return }
            if (([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0) {
                if ($e.Delta -lt 0) { $scrollViewer.LineRight() } else { $scrollViewer.LineLeft() }
            } else {
                if ($e.Delta -lt 0) { $scrollViewer.LineDown() } else { $scrollViewer.LineUp() }
            }
            $e.Handled = $true
        }
        $ui.NearbyDataGrid.AddHandler([System.Windows.UIElement]::PreviewMouseWheelEvent, $nearbyWheelHandler, $true)
        $ui.NearbyDataGrid.AddHandler([System.Windows.UIElement]::MouseWheelEvent, $nearbyWheelHandler, $true)
        Initialize-NearbyContextMenu -Ui $ui -DataRoot $dataRoot -ResolvedXamlPath $resolvedXamlPath
    }

    $window.Title = "New Inventory Tool - $siteName"
    Set-ControlText -Control $ui.DataPathText -Value "Data: $dataRoot (Site: $siteName)"
    Set-ControlText -Control $ui.OutputPathText -Value "Output: $(Get-OutputFolder -ResolvedXamlPath $resolvedXamlPath)"
    $ui.DaysPerWeekBadge.Add_MouseLeftButtonUp({ Ensure-RoundingPlan -Ui $ui -Window $window -ResolvedXamlPath $resolvedXamlPath -Force:$true })
    $ui.DataFileBadge.Add_MouseLeftButtonUp({ Show-DataFileInfo -Ui $ui })

    foreach ($combo in @($ui.CityComboBox,$ui.LocationComboBox,$ui.BuildingComboBox,$ui.FloorComboBox,$ui.RoomComboBox,$ui.DepartmentComboBox)) {
        $combo.Items.Clear()
        Set-ControlText -Control $combo -Value ''
    }
    foreach ($control in @($ui.MaintenanceTypeComboBox,$ui.CheckStatusComboBox,$ui.CityComboBox,$ui.LocationComboBox,$ui.BuildingComboBox,$ui.FloorComboBox,$ui.RoomComboBox,$ui.DepartmentComboBox)) {
        if ($control) { $control.Add_SelectionChanged({ Update-CheckCompleteButtonState -Ui $ui }) }
    }
    foreach ($combo in @($ui.CityComboBox,$ui.LocationComboBox,$ui.BuildingComboBox,$ui.FloorComboBox,$ui.RoomComboBox,$ui.DepartmentComboBox)) {
        if ($combo) { $combo.AddHandler([System.Windows.Controls.TextBox]::TextChangedEvent, [System.Windows.Controls.TextChangedEventHandler]{ Update-CheckCompleteButtonState -Ui $ui }) }
    }
    foreach ($box in @($ui.CityTextBox,$ui.LocationTextBox,$ui.BuildingTextBox,$ui.FloorTextBox,$ui.RoomTextBox,$ui.DepartmentTextBox)) {
        if ($box) { $box.Add_TextChanged({ Update-CheckCompleteButtonState -Ui $ui }) }
    }

    $script:CurrentSystemPingRequest = ''
    $script:SystemPingTimers = New-Object System.Collections.ArrayList
    $window.Add_Closed({
        foreach ($timer in @($script:SystemPingTimers)) {
            $timer.Stop()
            $state = $timer.Tag
            if ($state.Handle.IsCompleted) {
                $state.Worker.Dispose()
                $state.Runspace.Dispose()
            } else {
                # Request cancellation without waiting for a slow network operation on exit.
                [void]$state.Worker.BeginStop($null,$null)
            }
        }
        $script:SystemPingTimers.Clear()
    })
    $script:NearbyAllRows = $null
    $script:NearbyNaturalColumnWidths = $null
    $script:NearbyColumnLayoutTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:NearbyColumnLayoutTimer.Interval = [TimeSpan]::FromMilliseconds(100)
    $script:NearbyColumnLayoutTimer.Add_Tick({
        $script:NearbyColumnLayoutTimer.Stop()
        AutoFit-NearbyColumns -Ui $ui
    })
    $window.Add_Closed({ $script:NearbyColumnLayoutTimer.Stop() })
    if ($script:AppState -and -not ($script:AppState.PSObject.Properties.Name -contains 'NearbyColumnsAutoFitPending')) {
        $script:AppState | Add-Member -NotePropertyName NearbyColumnsAutoFitPending -NotePropertyValue $true -Force
    }
    if ($ui.MainTabControl -and $ui.NearbyTab) {
        $ui.MainTabControl.Add_SelectionChanged({
            param($sender,$e)
            if ($sender.SelectedItem -eq $ui.NearbyTab -and $script:AppState.NearbyColumnsAutoFitPending) {
                Request-NearbyColumnLayout -Ui $ui
            }
        })
    }

    $ui.NearbyDataGrid.Add_SizeChanged({
        param($sender,$e)
        if ($e.WidthChanged -and $sender.IsVisible) { Request-NearbyColumnLayout -Ui $ui }
    })

    $script:IsUpdatingNearbyFilters = $false
    $refreshNearbyFromFilters = {
        if ($script:IsUpdatingNearbyFilters) { return }
        Update-NearbyRows -Ui $ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath -FilterOnly
    }
    foreach ($checkBox in @($ui.TodaysRoundedCheckBox,$ui.ExcludedCheckBox,$ui.RecentlyRoundedCheckBox,$ui.CriticalClinicalCheckBox)) {
        $checkBox.Add_Click($refreshNearbyFromFilters)
    }
    if ($ui.ShowAllNearbyButton) {
        $ui.ShowAllNearbyButton.Add_Click({
            if ($script:AppState -and $script:AppState.NearbyIsolatedHostNames -and $script:AppState.NearbyIsolatedHostNames.Count -gt 0) {
                # Restore the filtered view without changing any checkbox selections.
                $script:AppState.NearbyIsolatedHostNames.Clear()
                $script:AppState.NearbyContextSelectedRows = @()
                Update-NearbyRows -Ui $ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath -FilterOnly
                return
            }
            if ($ui.ShowAllNearbyCheckBox) {
                $ui.ShowAllNearbyCheckBox.IsChecked = $true
                $ui.ShowAllNearbyCheckBox.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            }
        })
    }

    $ui.ShowAllNearbyCheckBox.Add_Click({
        try {
            $script:IsUpdatingNearbyFilters = $true
            if ($ui.ShowAllNearbyCheckBox.IsChecked) {
                $ui.TodaysRoundedCheckBox.IsChecked = $true
                $ui.ExcludedCheckBox.IsChecked = $true
                $ui.RecentlyRoundedCheckBox.IsChecked = $true
                $ui.CriticalClinicalCheckBox.IsChecked = $true
            } else {
                $ui.TodaysRoundedCheckBox.IsChecked = $false
                $ui.ExcludedCheckBox.IsChecked = $false
                $ui.RecentlyRoundedCheckBox.IsChecked = $true
                $ui.CriticalClinicalCheckBox.IsChecked = $false
            }
        } finally {
            $script:IsUpdatingNearbyFilters = $false
        }
        Update-NearbyRows -Ui $ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath -FilterOnly
    })

    $ui.CityComboBox.Add_SelectionChanged({ if (-not $script:IsPopulatingLocationCombos -and $null -ne $ui.CityComboBox.SelectedItem) { Populate-LocationCombos -Ui $ui -Inventory $script:AppState.Inventory -ChangedLevel 'City' -ChangedValue ([string]$ui.CityComboBox.SelectedItem) } })
    $ui.LocationComboBox.Add_SelectionChanged({ if (-not $script:IsPopulatingLocationCombos -and $null -ne $ui.LocationComboBox.SelectedItem) { Populate-LocationCombos -Ui $ui -Inventory $script:AppState.Inventory -ChangedLevel 'Location' -ChangedValue ([string]$ui.LocationComboBox.SelectedItem) } })
    $ui.BuildingComboBox.Add_SelectionChanged({ if (-not $script:IsPopulatingLocationCombos -and $null -ne $ui.BuildingComboBox.SelectedItem) { Populate-LocationCombos -Ui $ui -Inventory $script:AppState.Inventory -ChangedLevel 'Building' -ChangedValue ([string]$ui.BuildingComboBox.SelectedItem) } })
    $ui.FloorComboBox.Add_SelectionChanged({ if (-not $script:IsPopulatingLocationCombos -and $null -ne $ui.FloorComboBox.SelectedItem) { Populate-LocationCombos -Ui $ui -Inventory $script:AppState.Inventory -ChangedLevel 'Floor' -ChangedValue ([string]$ui.FloorComboBox.SelectedItem) } })
    $ui.RoomComboBox.Add_SelectionChanged({ if (-not $script:IsPopulatingLocationCombos -and $null -ne $ui.RoomComboBox.SelectedItem) { Populate-LocationCombos -Ui $ui -Inventory $script:AppState.Inventory -ChangedLevel 'Room' -ChangedValue ([string]$ui.RoomComboBox.SelectedItem) } })

    $ui.QueryButton.Add_Click({
        $queryStartedFromNearby = ($script:AppState -and $script:AppState.QueryStartedFromNearby)
        $queryInvokedWhileViewingNearby = ($ui.MainTabControl -and $ui.NearbyTab -and $ui.MainTabControl.SelectedItem -eq $ui.NearbyTab)
        if ($script:AppState) { $script:AppState.QueryStartedFromNearby = $false }
        if ($queryInvokedWhileViewingNearby -and $ui.SystemTab) { $ui.MainTabControl.SelectedItem = $ui.SystemTab }
        $searchTerm = $ui.SearchTextBox.Text
        $match = Find-InventoryMatch -SearchTerm $searchTerm -Inventory $script:AppState.Inventory
        if ($null -eq $match) {
            if (-not $queryStartedFromNearby -and $script:AppState) { $script:AppState.NearbyReturnState = $null }
            $script:AppState.CurrentDevice = $null
            $script:ManualRoundUsed = $false
            Update-ManualRoundButtonState -Ui $ui -CurrentDevice $null -Inventory $script:AppState.Inventory -RoundingByAssetTag $roundingByAssetTag
            Set-StatusMessage -Ui $ui -Mode 'NotFound'
            if (-not [string]::IsNullOrWhiteSpace($searchTerm)) {
                [System.Windows.MessageBox]::Show("No device was found for:`n$searchTerm", 'Device Not Found') | Out-Null
            }
            return
        }
        if (-not $queryStartedFromNearby -and $script:AppState) { $script:AppState.NearbyReturnState = $null }
        $script:AppState.CurrentDevice = $match
        $script:ManualRoundUsed = $false
        Update-ManualRoundButtonState -Ui $ui -CurrentDevice $match -Inventory $script:AppState.Inventory -RoundingByAssetTag $roundingByAssetTag
        $script:RoundingBaseMinutes = 3
        Set-RoundingMinutes -Ui $ui -Minutes $script:RoundingBaseMinutes
        $script:RoundingStartTimeUtc = [DateTime]::UtcNow
        $roundingTimer.Start()
        $associated = Build-AssociatedDevices -Device $match -Inventory $script:AppState.Inventory
        $existingNearby = @()
        try { $existingNearby = @($ui.NearbyDataGrid.ItemsSource) } catch {}
        $script:AppState.SampleData = [pscustomobject]@{ Device=$match; Associated=$associated; Nearby=$existingNearby }
        $script:AppState.CurrentQueryToken = [guid]::NewGuid().ToString('N')
        Set-PrimaryDeviceBindings -Ui $ui -Device $match -Inventory $inventory
        $ui.AssociatedDevicesDataGrid.ItemsSource = $associated
        Set-ControlText -Control $ui.DeviceOnlineText -Value 'Checking...'
        $ui.DeviceOnlineText.Foreground = New-Brush '#64748B'
        $ui.DeviceOnlineDot.Fill = New-Brush '#94A3B8'
        if ($ui.DeviceStatusIcon) { $ui.DeviceStatusIcon.Background = New-Brush '#94A3B8' }
        Set-ControlText -Control $ui.DeviceResponseTimeText -Value ''
        Set-ControlText -Control $ui.DeviceIpText -Value 'IP: Checking...'
        Set-ControlText -Control $ui.DeviceSubnetText -Value 'Subnet: Checking...'
        Set-DeviceNetworkVisibility -Ui $ui -IsVisible:$false
        $script:AppState.LiveDetailsAvailable = $false
        $ui.LiveDetailsButton.IsEnabled = $false
        Set-ControlText -Control $ui.LastQueryBadgeText -Value "Queried $(Get-Date -Format 'HH:mm:ss')"
        Set-StatusMessage -Ui $ui -Mode 'Found'
        Start-DelayedQueryPing -Ui $ui -QueryToken $script:AppState.CurrentQueryToken
    })

    function Reset-RoundingFormForNextScan {
        param([hashtable]$Ui)
        foreach ($cb in @($Ui.ValidateCableCheckBox,$Ui.LabelMonitorCheckBox,$Ui.ValidatePeripheralsCheckBox,$Ui.CablingNeededCheckBox,$Ui.PhysicalCartCheckBox,$Ui.AddDeviceToTrackerCheckBox)) { $cb.IsChecked = $false }
        Set-ControlText -Control $Ui.CheckStatusComboBox -Value 'Complete'
        Set-ControlText -Control $Ui.MaintenanceTypeComboBox -Value 'General Rounding'
        Set-ControlText -Control $Ui.CommentsTextBox -Value ''
        Set-ControlText -Control $Ui.SearchTextBox -Value ''
        Set-RoundingMinutes -Ui $Ui -Minutes 3
        $Ui.SearchTextBox.Focus() | Out-Null
        $Ui.SearchTextBox.CaretIndex = $Ui.SearchTextBox.Text.Length
    }

    $ui.SearchTextBox.Add_TextChanged({
        if ([string]::IsNullOrWhiteSpace($ui.SearchTextBox.Text)) {
            $roundingTimer.Stop()
            $script:RoundingStartTimeUtc = $null
            $script:AppState.CurrentDevice = $null
            $script:AppState.SampleData = $null
            $script:AppState.CurrentQueryToken = ''
            $script:AppState.SelectedSummaryDevice = $null
            $script:AppState.SelectedSummaryParent = $null
            Clear-WindowData -Ui $ui -ClearNearby:$false
            Set-RoundingMinutes -Ui $ui -Minutes 3
            Update-ManualRoundButtonState -Ui $ui -CurrentDevice $null -Inventory $script:AppState.Inventory -RoundingByAssetTag $roundingByAssetTag
            Set-StatusMessage -Ui $ui -Mode 'Ready'
        }
    })

    $ui.SearchTextBox.Add_KeyDown({
        if ($_.Key -eq 'Return') {
            $ui.QueryButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
        }
    })

    $ui.AddPeripheralButton.Add_Click({
        if (-not $script:AppState.CurrentDevice) { return }
        $parent = Resolve-ParentDevice -Device $script:AppState.CurrentDevice -Inventory $script:AppState.Inventory
        if (-not $parent) { $parent = $script:AppState.CurrentDevice }
        $changed = Show-AddPeripheralDialog -Ui $ui -ParentDevice $parent -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath
        if ($changed) {
            $associated = Build-AssociatedDevices -Device $script:AppState.CurrentDevice -Inventory $script:AppState.Inventory
            $ui.AssociatedDevicesDataGrid.ItemsSource = $associated
            $script:AppState.SampleData = [pscustomobject]@{ Device=$script:AppState.CurrentDevice; Associated=$associated; Nearby=@() }
        }
    })
    $ui.RemovePeripheralButton.Add_Click({
        if (-not $script:AppState.CurrentDevice) { return }
        $changed = Remove-SelectedPeripheralAssociations -Ui $ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath
        if ($changed) {
            $associated = Build-AssociatedDevices -Device $script:AppState.CurrentDevice -Inventory $script:AppState.Inventory
            $ui.AssociatedDevicesDataGrid.ItemsSource = $associated
            $script:AppState.SampleData = [pscustomobject]@{ Device=$script:AppState.CurrentDevice; Associated=$associated; Nearby=@() }
            Set-SelectedSummaryDevice -Ui $ui -Device $script:AppState.CurrentDevice -Inventory $script:AppState.Inventory
        }
    })
    $ui.ValidateAssociatedButton.Add_Click({
        if (-not $script:AppState.CurrentDevice) { return }
        $parent = Resolve-ParentDevice -Device $script:AppState.CurrentDevice -Inventory $script:AppState.Inventory
        if (-not $parent) { $parent = $script:AppState.CurrentDevice }
        Validate-AssociatedDevices -Ui $ui -ParentDevice $parent -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath
    })
    $ui.PingButton.Add_Click({
        try {
            if ($script:AppState.AutomatedPingClick) {
                Invoke-CurrentDevicePing -Ui $ui -Inventory $script:AppState.Inventory -DataRoot $dataRoot
            }
            else {
                Invoke-CurrentDevicePing -Ui $ui -Inventory $script:AppState.Inventory -DataRoot $dataRoot -StartContinuous
            }
        } catch {
            [System.Windows.MessageBox]::Show($_.Exception.Message, 'Ping') | Out-Null
        }
    })
    $ui.LiveDetailsButton.Add_Click({
        $device = $script:AppState.CurrentDevice
        if (-not $device -and -not [string]::IsNullOrWhiteSpace($ui.SearchTextBox.Text)) { $device = Find-InventoryMatch -SearchTerm $ui.SearchTextBox.Text -Inventory $script:AppState.Inventory }
        $computerName = if ($device -and $device.Name) { [string]$device.Name } else { [string]$ui.SearchTextBox.Text }
        if ([string]::IsNullOrWhiteSpace($computerName)) { [System.Windows.MessageBox]::Show('Query or enter a computer name first.', 'Live Details') | Out-Null; return }
        $originalContent = $ui.LiveDetailsButton.Content
        try {
            $ui.LiveDetailsButton.IsEnabled = $false; $ui.LiveDetailsButton.Content = 'Loading...'; $ui.Window.Cursor = [System.Windows.Input.Cursors]::Wait
            Set-StatusMessage -Ui $ui -Mode 'Working' -CustomText "Retrieving live details from $($computerName.Trim())..."
            # The lookup is synchronous, so explicitly let WPF paint the status
            # change before remote CIM calls begin.
            $ui.Window.Dispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::Background)
            $details = Get-LiveComputerDetails -ComputerName $computerName.Trim() -DataRoot $script:AppState.DataRoot
            Set-StatusMessage -Ui $ui -Mode 'Found' -CustomText "Live details retrieved from $($computerName.Trim())"
            Show-LiveDetailsDialog -Details $details -Owner $ui.Window
        } catch {
            Set-StatusMessage -Ui $ui -Mode 'Warning' -CustomText "Live details unavailable for $($computerName.Trim())"
            [System.Windows.MessageBox]::Show(("Could not retrieve live details from {0}.`n`nConfirm the computer is online and that you have remote WMI/CIM access.`n`n{1}" -f $computerName,$_.Exception.Message), 'Live Details') | Out-Null
        } finally {
            $ui.LiveDetailsButton.IsEnabled = [bool]$script:AppState.LiveDetailsAvailable; $ui.LiveDetailsButton.Content = $originalContent; $ui.Window.Cursor = $null
        }
    })
    $ui.MonitorLabelButton.Add_Click({
        $device = $script:AppState.CurrentDevice
        if (-not $device -and -not [string]::IsNullOrWhiteSpace($ui.SearchTextBox.Text)) {
            $device = Find-InventoryMatch -SearchTerm $ui.SearchTextBox.Text -Inventory $script:AppState.Inventory
        }
        $parent = if ($device) { Resolve-ParentDevice -Device $device -Inventory $script:AppState.Inventory } else { $null }
        if (-not $parent) { $parent = $device }
        if (-not $parent) {
            [System.Windows.MessageBox]::Show('No parent device available to show.', 'Monitor Label') | Out-Null
            return
        }
        Show-MonitorLabelDialog -Ui $ui -ParentDevice $parent
    })
    $ui.LookupSubnetButton.Add_Click({
        Show-SubnetLookupDialog -Ui $ui -DataRoot $script:AppState.DataRoot
    })
    $ui.EditSubnetButton.Add_Click({
        Show-SubnetFileEditor -Ui $ui -DataRoot $script:AppState.DataRoot
    })
    $ui.FixNameButton.Add_Click({
        $device = $script:AppState.SelectedSummaryDevice
        $parent = $script:AppState.SelectedSummaryParent
        if (-not $device) { return }
        if (-not $parent) { [System.Windows.MessageBox]::Show('No parent computer found for this device. Scan a device with a valid parent first.', 'Fix Name') | Out-Null; return }
        $expected = Get-ExpectedDeviceName -Device $device -ParentDevice $parent
        if ([string]::IsNullOrWhiteSpace($expected)) { [System.Windows.MessageBox]::Show('Could not compute the expected name for this device type.', 'Fix Name') | Out-Null; return }
        if ($device.Name -and $device.Name.Trim().ToUpper() -eq $expected.Trim().ToUpper()) {
            Update-FixNameButtonState -Ui $ui -Device $device -ParentDevice $parent
            return
        }
        $oldName = $device.Name
        $device.Name = $expected
        Update-InventoryDeviceName -Inventory $script:AppState.Inventory -Device $device -NewName $expected
        Add-CmdbAssociationUpdate -ResolvedXamlPath $resolvedXamlPath -Candidate $device -OldParent $device.Parent -NewParent $device.Parent -OldName $oldName -NewName $expected -Action 'Link' -Inventory $script:AppState.Inventory
        Build-InventoryIndices -Inventory $script:AppState.Inventory
        Set-SelectedSummaryDevice -Ui $ui -Device $device -Inventory $script:AppState.Inventory
        if ($script:AppState.CurrentDevice) {
            $associated = Build-AssociatedDevices -Device $script:AppState.CurrentDevice -Inventory $script:AppState.Inventory
            $ui.AssociatedDevicesDataGrid.ItemsSource = $associated
            $script:AppState.SampleData = [pscustomobject]@{ Device=$script:AppState.CurrentDevice; Associated=$associated; Nearby=@() }
        }
    })
    $ui.EditLocationButton.Add_Click({
        param($sender,$e)
        try {
            if ([string]$ui.EditLocationButton.Content -eq 'Save') {
                Save-LocationValues -Ui $ui
                Toggle-LocationEditMode -Ui $ui -IsEditing:$false
            }
            else {
                Toggle-LocationEditMode -Ui $ui -IsEditing:$true -Inventory $script:AppState.Inventory
            }
        } catch {
            [System.Windows.MessageBox]::Show(("{0}`n`n{1}" -f $_.Exception.Message, $_.ScriptStackTrace), 'Edit Location') | Out-Null
        }
    })
    $ui.CancelEditLocationButton.Add_Click({
        param($sender,$e)
        try {
            Toggle-LocationEditMode -Ui $ui -IsEditing:$false
            Set-LocationValidationStyle -Ui $ui -Inventory $script:AppState.Inventory
        } catch {
            [System.Windows.MessageBox]::Show(("{0}`n`n{1}" -f $_.Exception.Message, $_.ScriptStackTrace), 'Edit Location') | Out-Null
        }
    })
    $ui.RoundingTimeUpButton.Add_Click({ Set-RoundingMinutes -Ui $ui -Minutes ((Get-RoundingMinutes -Ui $ui) + 1); $script:RoundingBaseMinutes = (Get-RoundingMinutes -Ui $ui); $roundingTimer.Stop(); $script:RoundingStartTimeUtc = $null })
    $ui.RoundingTimeDownButton.Add_Click({ Set-RoundingMinutes -Ui $ui -Minutes ((Get-RoundingMinutes -Ui $ui) - 1); $script:RoundingBaseMinutes = (Get-RoundingMinutes -Ui $ui); $roundingTimer.Stop(); $script:RoundingStartTimeUtc = $null })
    $ui.CheckCompleteButton.Add_Click({
        Update-CheckCompleteButtonState -Ui $ui
        if (-not $ui.CheckCompleteButton.IsEnabled) { return }
        $checkBoxes = @($ui.ValidateCableCheckBox,$ui.LabelMonitorCheckBox,$ui.ValidatePeripheralsCheckBox,$ui.PhysicalCartCheckBox)
        $enabled = @($checkBoxes | Where-Object { $_.IsEnabled })
        $allChecked = $enabled.Count -gt 0 -and (@($enabled | Where-Object { -not $_.IsChecked }).Count -eq 0)
        if ($allChecked) {
            foreach ($cb in $checkBoxes) { $cb.IsChecked = $false }
        } else {
            foreach ($cb in $enabled) { $cb.IsChecked = $true }
        }
        Set-ControlText -Control $ui.CheckStatusComboBox -Value 'Complete'
    })
    $ui.SaveEventButton.Add_Click({
        if (-not $script:AppState.CurrentDevice) { return }
        $roundingTimer.Stop()
        $script:RoundingStartTimeUtc = $null
        if ($ui.MaintenanceTypeComboBox.Text -eq 'Excluded') {
            [System.Windows.MessageBox]::Show("This device is marked as Excluded. Enable 'Excluded' to log rounding.","Save Event") | Out-Null
            return
        }
        $saved = Save-RoundingEvent -Ui $ui -CurrentDevice $script:AppState.CurrentDevice -Inventory $script:AppState.Inventory -RoundingByAssetTag $roundingByAssetTag -ResolvedXamlPath $resolvedXamlPath
        if (-not $saved) { return }
        # Scope Nearby from the Location value that was visible on the System tab
        # at the instant this event was saved, rather than inferring it from CSV
        # rounding state or from another device record.
        $nearbyScopeDevice = [pscustomobject]@{ Location=[string]$ui.LocationTextBox.Text }
        [void](Add-NearbyScope -Device $nearbyScopeDevice)
        Update-NearbyRows -Ui $ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath
        $returnState = $script:AppState.NearbyReturnState
        $script:AppState.NearbyReturnState = $null
        if ($returnState) { Restore-NearbyReturnState -Ui $ui -State $returnState }
        $script:RoundingBaseMinutes = 3
        Reset-RoundingFormForNextScan -Ui $ui
    })
    $ui.ManualRoundButton.Add_Click({
        if ([string]::IsNullOrWhiteSpace($ui.ManualRoundButton.Tag)) {
            [System.Windows.MessageBox]::Show("No rounding URL found for this device.","Manual Round") | Out-Null
            return
        }
        $script:ManualRoundUsed = $false
        try {
            Start-Process -FilePath $ui.ManualRoundButton.Tag -ErrorAction Stop
            $script:ManualRoundUsed = $true
        } catch {
            $ui.ManualRoundButton.IsEnabled = $false
            $ui.ManualRoundButton.ToolTip = "Manual Round is unavailable because the rounding webpage could not be opened: $($_.Exception.Message)"
            [System.Windows.MessageBox]::Show("Unable to open the rounding webpage:`n$($_.Exception.Message)","Manual Round") | Out-Null
        }
    })
    $ui.FileEditorButton.Add_Click({ Show-RoundingEventsFileEditor -Ui $ui -ResolvedXamlPath $resolvedXamlPath })
    $ui.RebuildNearbyButton.Add_Click({ Update-NearbyRows -Ui $ui -Inventory $script:AppState.Inventory -ResolvedXamlPath $resolvedXamlPath })
    $ui.ClearNearbyButton.Add_Click({ Ensure-NearbyState; $script:AppState.ActiveNearbyScopes.Clear(); $script:NearbyAllRows = $null; $script:NearbyNaturalColumnWidths = $null; $ui.NearbyDataGrid.ItemsSource = @(); Update-NearbySummary -Ui $ui })
    $ui.PingAllButton.Add_Click({ Invoke-AllVisibleNearbyPing -Ui $ui -DataRoot $dataRoot })
    $ui.NearbySaveButton.Add_Click({ Save-NearbyEvents -Ui $ui -Inventory $script:AppState.Inventory -RoundingByAssetTag $roundingByAssetTag -ResolvedXamlPath $resolvedXamlPath })
    $ui.AssociatedDevicesDataGrid.Add_MouseDoubleClick({
        $row = $ui.AssociatedDevicesDataGrid.SelectedItem
        if (-not $row) { return }
        $device = $null
        if ($row.PSObject.Properties.Name -contains 'Device') { $device = $row.Device }
        if (-not $device) {
            $device = [pscustomobject]@{
                DetectedType=$row.Type; Name=$row.Name; AssetTag=$row.AssetTag; Serial=$row.Serial; Model=$row.Model; Parent='(n/a)'; RITM=$row.RITM; RetireDate=$row.Retire
                LastRounded=''; City=''; Location=''; Building=''; Floor=''; Room=''; Department=''
            }
        }
        Set-SelectedSummaryDevice -Ui $ui -Device $device -Inventory $script:AppState.Inventory
    })

    $ui.AssociatedDevicesDataGrid.AddHandler([System.Windows.Documents.Hyperlink]::RequestNavigateEvent, [System.Windows.Navigation.RequestNavigateEventHandler]{
        param($sender,$e)
        if ($e.Uri) { Start-Process $e.Uri.AbsoluteUri }
        $e.Handled = $true
    })

    $ui.MainTabControl.Add_SelectionChanged({
        if ($window.IsLoaded) {
            if ($script:AppState.LastStatusMode -eq 'Saved') { return }
            if ($script:AppState.LastStatusMode -eq 'PingComplete') { Set-StatusMessage -Ui $ui -Mode 'PingComplete' }
            elseif ($script:AppState.CurrentDevice -and $ui.MainTabControl.SelectedItem -eq $ui.SystemTab) { Set-StatusMessage -Ui $ui -Mode 'Found' }
            elseif (-not $script:AppState.CurrentDevice) { Set-StatusMessage -Ui $ui -Mode 'Ready' }
        }
    })

    $ui.ValidatePeripheralsCheckBox.IsChecked = $false
    $ui.LabelMonitorCheckBox.IsChecked = $false
    $ui.ValidateCableCheckBox.IsChecked = $false
    $ui.CablingNeededCheckBox.IsChecked = $false
    $ui.PhysicalCartCheckBox.IsChecked = $false
    $ui.AddDeviceToTrackerCheckBox.IsChecked = $false
    Update-ManualRoundButtonState -Ui $ui -CurrentDevice $null -Inventory $script:AppState.Inventory -RoundingByAssetTag $roundingByAssetTag
    $script:SystemDisplayScale = 100
    $script:SystemDisplayEntries = New-Object System.Collections.ArrayList
    $window.Add_Loaded({
        if ($script:SystemDisplayEntries.Count -eq 0) { Add-SystemDisplayEntries -Root $ui.SystemPageContent }
        Set-SystemDisplayScale -Ui $ui -Percent (Read-DisplayScale)
    })
    $ui.SettingsButton.Add_Click({ Show-DisplaySettings -Ui $ui })
    $window.Add_Loaded({ Ensure-RoundingPlan -Ui $ui -Window $window -ResolvedXamlPath $resolvedXamlPath -Force:$false })

    [void]$window.ShowDialog()
}
catch {
    Show-StartupError -Exception $_.Exception -ScriptPath $PSCommandPath
    throw
}
