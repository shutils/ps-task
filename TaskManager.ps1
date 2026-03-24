Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

$script:AppRoot = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
$script:DataDir = Join-Path $script:AppRoot 'data'
$script:DataFile = Join-Path $script:DataDir 'tasks.json'
$script:Tasks = New-Object System.Collections.ArrayList

function Set-StatusMessage {
    param(
        [System.Windows.Forms.Label]$Label,
        [string]$Message,
        [System.Drawing.Color]$Color = [System.Drawing.Color]::Black
    )

    $Label.Text = $Message
    $Label.ForeColor = $Color
}

function Ensure-Storage {
    if (-not (Test-Path -LiteralPath $script:DataDir)) {
        New-Item -ItemType Directory -Path $script:DataDir | Out-Null
    }

    if (-not (Test-Path -LiteralPath $script:DataFile)) {
        [System.IO.File]::WriteAllText(
            $script:DataFile,
            '[]',
            [System.Text.UTF8Encoding]::new($false)
        )
    }
}

function New-TaskObject {
    param(
        [string]$Title,
        [bool]$Completed = $false,
        [string]$CreatedAt = ([DateTime]::Now.ToString('s'))
    )

    return [PSCustomObject]@{
        Id = [guid]::NewGuid().Guid
        Title = $Title.Trim()
        Completed = $Completed
        CreatedAt = $CreatedAt
    }
}

function Load-Tasks {
    Ensure-Storage
    $script:Tasks.Clear()

    $raw = Get-Content -LiteralPath $script:DataFile -Raw -Encoding UTF8
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return
    }

    $items = $raw | ConvertFrom-Json
    if ($null -eq $items) {
        return
    }

    foreach ($item in @($items)) {
        [void]$script:Tasks.Add([PSCustomObject]@{
            Id = if ($item.Id) { [string]$item.Id } else { [guid]::NewGuid().Guid }
            Title = [string]$item.Title
            Completed = [bool]$item.Completed
            CreatedAt = if ($item.CreatedAt) { [string]$item.CreatedAt } else { [DateTime]::Now.ToString('s') }
        })
    }
}

function Save-Tasks {
    Ensure-Storage
    $json = @($script:Tasks) | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText(
        $script:DataFile,
        $json,
        [System.Text.UTF8Encoding]::new($false)
    )
}

function Refresh-TaskList {
    param([System.Windows.Forms.ListView]$ListView)

    $ListView.BeginUpdate()
    $ListView.Items.Clear()

    foreach ($task in $script:Tasks) {
        $status = if ($task.Completed) { '完了' } else { '未完了' }
        $item = New-Object System.Windows.Forms.ListViewItem($status)
        [void]$item.SubItems.Add($task.Title)
        [void]$item.SubItems.Add($task.CreatedAt)
        $item.Tag = $task.Id
        if ($task.Completed) {
            $item.ForeColor = [System.Drawing.Color]::DimGray
        }
        [void]$ListView.Items.Add($item)
    }

    $ListView.EndUpdate()
}

function Get-SelectedTask {
    param([System.Windows.Forms.ListView]$ListView)

    if ($ListView.SelectedItems.Count -eq 0) {
        return $null
    }

    $selectedId = [string]$ListView.SelectedItems[0].Tag
    return @($script:Tasks | Where-Object { $_.Id -eq $selectedId })[0]
}

function Get-OllamaModels {
    param([string]$Endpoint = 'http://localhost:11434')

    $uri = "$($Endpoint.TrimEnd('/'))/api/tags"
    $response = Invoke-RestMethod -Method Get -Uri $uri
    return @($response.models | ForEach-Object { $_.name })
}

function Invoke-OllamaTaskExtraction {
    param(
        [string]$PromptText,
        [string]$Model,
        [string]$Endpoint = 'http://localhost:11434'
    )

    if ([string]::IsNullOrWhiteSpace($PromptText)) {
        throw 'AIに渡すテキストを入力してください。'
    }

    if ([string]::IsNullOrWhiteSpace($Model)) {
        throw 'Ollamaモデル名を入力してください。'
    }

    $body = @{
        model = $Model.Trim()
        stream = $false
        prompt = "あなたはタスク管理アシスタントです。次のテキストから、実行すべきタスクをすべて抽出し、1行に1つずつ「- 」で始まる箇条書きで列挙してください。各タスクは40文字以内の日本語で、動作が明確な短文にしてください。タスク以外の説明文は一切不要です。テキスト:`n$($PromptText.Trim())"
    } | ConvertTo-Json -Depth 4

    $uri = "$($Endpoint.TrimEnd('/'))/api/generate"
    $response = Invoke-RestMethod -Method Post -Uri $uri -ContentType 'application/json; charset=utf-8' -Body $body
    $text = [string]$response.response

    $tasks = $text -split "`r?`n" |
        ForEach-Object { $_.Trim() } |
        Where-Object { $_ -match '^[-・\*\d]' } |
        ForEach-Object { $_ -replace '^[-・\*]\s*', '' -replace '^\d+[.\)]\s*', '' } |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
        ForEach-Object { $_.Trim('"').Trim() }

    if ($tasks.Count -eq 0) {
        throw 'Ollamaからタスクを抽出できませんでした。'
    }

    return $tasks
}

function Show-TaskImportDialog {
    param([string[]]$TaskTitles)

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'タスクをインポート'
    $dlg.StartPosition = 'CenterParent'
    $dlg.Size = New-Object System.Drawing.Size(500, 460)
    $dlg.MinimumSize = New-Object System.Drawing.Size(500, 460)
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false

    $label = New-Object System.Windows.Forms.Label
    $label.Text = 'インポートするタスクを選択してください。'
    $label.Location = New-Object System.Drawing.Point(12, 12)
    $label.AutoSize = $true
    $dlg.Controls.Add($label)

    $checkedList = New-Object System.Windows.Forms.CheckedListBox
    $checkedList.Location = New-Object System.Drawing.Point(12, 36)
    $checkedList.Size = New-Object System.Drawing.Size(460, 310)
    $checkedList.CheckOnClick = $true
    foreach ($t in $TaskTitles) {
        [void]$checkedList.Items.Add($t, $true)
    }
    $dlg.Controls.Add($checkedList)

    $toggleAllButton = New-Object System.Windows.Forms.Button
    $toggleAllButton.Text = '全解除'
    $toggleAllButton.Location = New-Object System.Drawing.Point(12, 358)
    $toggleAllButton.Size = New-Object System.Drawing.Size(90, 30)
    $dlg.Controls.Add($toggleAllButton)

    $importButton = New-Object System.Windows.Forms.Button
    $importButton.Text = 'インポート'
    $importButton.Location = New-Object System.Drawing.Point(282, 358)
    $importButton.Size = New-Object System.Drawing.Size(90, 30)
    $importButton.DialogResult = 'OK'
    $dlg.AcceptButton = $importButton
    $dlg.Controls.Add($importButton)

    $cancelButton = New-Object System.Windows.Forms.Button
    $cancelButton.Text = 'キャンセル'
    $cancelButton.Location = New-Object System.Drawing.Point(382, 358)
    $cancelButton.Size = New-Object System.Drawing.Size(90, 30)
    $cancelButton.DialogResult = 'Cancel'
    $dlg.CancelButton = $cancelButton
    $dlg.Controls.Add($cancelButton)

    $allChecked = $true
    $toggleAllButton.Add_Click({
        $allChecked = -not $allChecked
        for ($i = 0; $i -lt $checkedList.Items.Count; $i++) {
            $checkedList.SetItemChecked($i, $allChecked)
        }
        $toggleAllButton.Text = if ($allChecked) { '全解除' } else { '全選択' }
    })

    $result = $dlg.ShowDialog()
    if ($result -ne 'OK') { return @() }

    return @(0..($checkedList.Items.Count - 1) |
        Where-Object { $checkedList.GetItemChecked($_) } |
        ForEach-Object { [string]$checkedList.Items[$_] })
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Ollama Task Manager'
$form.StartPosition = 'CenterScreen'
$form.Size = New-Object System.Drawing.Size(820, 700)
$form.MinimumSize = New-Object System.Drawing.Size(820, 700)

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = 'タスク名'
$titleLabel.Location = New-Object System.Drawing.Point(20, 20)
$titleLabel.AutoSize = $true
$form.Controls.Add($titleLabel)

$taskTextBox = New-Object System.Windows.Forms.TextBox
$taskTextBox.Location = New-Object System.Drawing.Point(20, 45)
$taskTextBox.Size = New-Object System.Drawing.Size(500, 28)
$form.Controls.Add($taskTextBox)

$addButton = New-Object System.Windows.Forms.Button
$addButton.Text = '追加'
$addButton.Location = New-Object System.Drawing.Point(540, 42)
$addButton.Size = New-Object System.Drawing.Size(110, 30)
$form.Controls.Add($addButton)

$saveButton = New-Object System.Windows.Forms.Button
$saveButton.Text = '保存'
$saveButton.Location = New-Object System.Drawing.Point(665, 42)
$saveButton.Size = New-Object System.Drawing.Size(110, 30)
$form.Controls.Add($saveButton)

$listView = New-Object System.Windows.Forms.ListView
$listView.Location = New-Object System.Drawing.Point(20, 90)
$listView.Size = New-Object System.Drawing.Size(755, 260)
$listView.View = 'Details'
$listView.FullRowSelect = $true
$listView.GridLines = $true
$listView.HideSelection = $false
[void]$listView.Columns.Add('状態', 90)
[void]$listView.Columns.Add('タスク', 430)
[void]$listView.Columns.Add('作成日時', 210)
$form.Controls.Add($listView)

$toggleButton = New-Object System.Windows.Forms.Button
$toggleButton.Text = '完了切替'
$toggleButton.Location = New-Object System.Drawing.Point(20, 365)
$toggleButton.Size = New-Object System.Drawing.Size(120, 32)
$form.Controls.Add($toggleButton)

$deleteButton = New-Object System.Windows.Forms.Button
$deleteButton.Text = '削除'
$deleteButton.Location = New-Object System.Drawing.Point(150, 365)
$deleteButton.Size = New-Object System.Drawing.Size(120, 32)
$form.Controls.Add($deleteButton)

$endpointLabel = New-Object System.Windows.Forms.Label
$endpointLabel.Text = 'Ollamaエンドポイント'
$endpointLabel.Location = New-Object System.Drawing.Point(20, 415)
$endpointLabel.AutoSize = $true
$form.Controls.Add($endpointLabel)

$endpointTextBox = New-Object System.Windows.Forms.TextBox
$endpointTextBox.Location = New-Object System.Drawing.Point(20, 438)
$endpointTextBox.Size = New-Object System.Drawing.Size(290, 28)
$endpointTextBox.Text = 'http://localhost:11434'
$form.Controls.Add($endpointTextBox)

$modelLabel = New-Object System.Windows.Forms.Label
$modelLabel.Text = 'モデル'
$modelLabel.Location = New-Object System.Drawing.Point(325, 415)
$modelLabel.AutoSize = $true
$form.Controls.Add($modelLabel)

$fetchModelsButton = New-Object System.Windows.Forms.Button
$fetchModelsButton.Text = '一覧取得'
$fetchModelsButton.Location = New-Object System.Drawing.Point(325, 436)
$fetchModelsButton.Size = New-Object System.Drawing.Size(75, 28)
$form.Controls.Add($fetchModelsButton)

$modelComboBox = New-Object System.Windows.Forms.ComboBox
$modelComboBox.Location = New-Object System.Drawing.Point(410, 436)
$modelComboBox.Size = New-Object System.Drawing.Size(225, 28)
$modelComboBox.DropDownStyle = 'DropDown'
$form.Controls.Add($modelComboBox)

$ideaLabel = New-Object System.Windows.Forms.Label
$ideaLabel.Text = 'AI補助用メモ（複数行入力可）'
$ideaLabel.Location = New-Object System.Drawing.Point(20, 478)
$ideaLabel.AutoSize = $true
$form.Controls.Add($ideaLabel)

$ideaTextBox = New-Object System.Windows.Forms.TextBox
$ideaTextBox.Location = New-Object System.Drawing.Point(20, 500)
$ideaTextBox.Size = New-Object System.Drawing.Size(755, 85)
$ideaTextBox.Multiline = $true
$ideaTextBox.ScrollBars = 'Vertical'
$ideaTextBox.AcceptsReturn = $true
$form.Controls.Add($ideaTextBox)

$extractButton = New-Object System.Windows.Forms.Button
$extractButton.Text = 'タスク抽出'
$extractButton.Location = New-Object System.Drawing.Point(645, 595)
$extractButton.Size = New-Object System.Drawing.Size(130, 30)
$form.Controls.Add($extractButton)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Location = New-Object System.Drawing.Point(20, 638)
$statusLabel.Size = New-Object System.Drawing.Size(755, 30)
$statusLabel.Text = '準備完了'
$form.Controls.Add($statusLabel)

$addButton.Add_Click({
    $title = $taskTextBox.Text
    if ([string]::IsNullOrWhiteSpace($title)) {
        [System.Windows.Forms.MessageBox]::Show('タスク名を入力してください。', '入力不足', 'OK', 'Warning') | Out-Null
        return
    }

    [void]$script:Tasks.Add((New-TaskObject -Title $title))
    Refresh-TaskList -ListView $listView
    Save-Tasks
    $taskTextBox.Clear()
    Set-StatusMessage -Label $statusLabel -Message 'タスクを追加しました。' -Color ([System.Drawing.Color]::DarkGreen)
})

$saveButton.Add_Click({
    Save-Tasks
    Set-StatusMessage -Label $statusLabel -Message '保存しました。' -Color ([System.Drawing.Color]::DarkGreen)
})

$toggleButton.Add_Click({
    $task = Get-SelectedTask -ListView $listView
    if ($null -eq $task) {
        [System.Windows.Forms.MessageBox]::Show('一覧からタスクを選択してください。', '未選択', 'OK', 'Warning') | Out-Null
        return
    }

    $task.Completed = -not $task.Completed
    Refresh-TaskList -ListView $listView
    Save-Tasks
    Set-StatusMessage -Label $statusLabel -Message 'タスク状態を更新しました。' -Color ([System.Drawing.Color]::DarkGreen)
})

$deleteButton.Add_Click({
    $task = Get-SelectedTask -ListView $listView
    if ($null -eq $task) {
        [System.Windows.Forms.MessageBox]::Show('削除するタスクを選択してください。', '未選択', 'OK', 'Warning') | Out-Null
        return
    }

    [void]$script:Tasks.Remove($task)
    Refresh-TaskList -ListView $listView
    Save-Tasks
    Set-StatusMessage -Label $statusLabel -Message 'タスクを削除しました。' -Color ([System.Drawing.Color]::DarkGreen)
})

$fetchModelsButton.Add_Click({
    try {
        Set-StatusMessage -Label $statusLabel -Message 'Ollamaからモデル一覧を取得中...' -Color ([System.Drawing.Color]::DarkBlue)
        $models = Get-OllamaModels -Endpoint $endpointTextBox.Text
        $currentText = $modelComboBox.Text
        $modelComboBox.Items.Clear()
        foreach ($m in $models) { [void]$modelComboBox.Items.Add($m) }
        if ($models.Count -gt 0) {
            $modelComboBox.Text = if ($currentText -and $models -contains $currentText) { $currentText } else { $models[0] }
            Set-StatusMessage -Label $statusLabel -Message "モデル一覧を取得しました。($($models.Count)件)" -Color ([System.Drawing.Color]::DarkGreen)
        } else {
            Set-StatusMessage -Label $statusLabel -Message 'モデルが見つかりませんでした。' -Color ([System.Drawing.Color]::DarkOrange)
        }
    }
    catch {
        $message = $_.Exception.Message
        [System.Windows.Forms.MessageBox]::Show("モデル一覧の取得に失敗しました。`r`n$message", 'Ollamaエラー', 'OK', 'Error') | Out-Null
        Set-StatusMessage -Label $statusLabel -Message 'Ollama連携に失敗しました。' -Color ([System.Drawing.Color]::DarkRed)
    }
})

$extractButton.Add_Click({
    try {
        Set-StatusMessage -Label $statusLabel -Message 'Ollamaでタスクを抽出中です...' -Color ([System.Drawing.Color]::DarkBlue)
        $form.Enabled = $false
        $extracted = Invoke-OllamaTaskExtraction -PromptText $ideaTextBox.Text -Model $modelComboBox.Text -Endpoint $endpointTextBox.Text
        $form.Enabled = $true
        $selected = Show-TaskImportDialog -TaskTitles $extracted
        if ($selected.Count -gt 0) {
            foreach ($title in $selected) {
                [void]$script:Tasks.Add((New-TaskObject -Title $title))
            }
            Refresh-TaskList -ListView $listView
            Save-Tasks
            Set-StatusMessage -Label $statusLabel -Message "$($selected.Count)件のタスクをインポートしました。" -Color ([System.Drawing.Color]::DarkGreen)
        } else {
            Set-StatusMessage -Label $statusLabel -Message 'インポートをキャンセルしました。' -Color ([System.Drawing.Color]::Black)
        }
    }
    catch {
        $form.Enabled = $true
        $message = $_.Exception.Message
        [System.Windows.Forms.MessageBox]::Show("タスク抽出に失敗しました。`r`n$message", 'Ollamaエラー', 'OK', 'Error') | Out-Null
        Set-StatusMessage -Label $statusLabel -Message 'タスク抽出に失敗しました。' -Color ([System.Drawing.Color]::DarkRed)
    }
})

$listView.Add_DoubleClick({
    if ($listView.SelectedItems.Count -gt 0) {
        $toggleButton.PerformClick()
    }
})

$form.Add_Shown({
    Load-Tasks
    Refresh-TaskList -ListView $listView
    $taskTextBox.Focus()
})

[void]$form.ShowDialog()
