Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

$script:AppName = '바탕화면 파일 자동 정리기'
$script:AppDir = Join-Path $env:APPDATA 'DesktopFileOrganizer'
$script:HistoryPath = Join-Path $script:AppDir 'history.json'
$script:ConfigPath = Join-Path $script:AppDir 'config.json'
$script:DesktopPath = [Environment]::GetFolderPath('Desktop')
$script:DefaultTargetRoot = Join-Path $script:DesktopPath '정리된파일'
$script:CurrentConfig = $null
$script:KeywordRules = @(
    [pscustomobject]@{ Category = '회의자료'; Keywords = @('회의','회의록','협의','간담회','협의회','토의','의결') },
    [pscustomobject]@{ Category = '예산자료'; Keywords = @('예산','정산','지출','수입','결산','회계','품의') },
    [pscustomobject]@{ Category = '공문서';   Keywords = @('공문','시행','발송','접수','문서') },
    [pscustomobject]@{ Category = '보고자료'; Keywords = @('보고','보고서','결과','실적','성과','계획') },
    [pscustomobject]@{ Category = '수업자료'; Keywords = @('수업','학습','지도안','평가','교육과정','알림장') },
    [pscustomobject]@{ Category = '연수자료'; Keywords = @('연수','강의','발표','세미나','워크숍') },
    [pscustomobject]@{ Category = '사진자료'; Keywords = @('사진','이미지','캡처','스크린샷') }
)
$script:ExtensionRules = @{
    '.hwp'   = '한글문서'
    '.hwpx'  = '한글문서'
    '.xls'   = '엑셀문서'
    '.xlsx'  = '엑셀문서'
    '.xlsm'  = '엑셀문서'
    '.xlsb'  = '엑셀문서'
    '.csv'   = '엑셀문서'
    '.pdf'   = 'PDF'
    '.doc'   = '워드문서'
    '.docx'  = '워드문서'
    '.ppt'   = '프레젠테이션'
    '.pptx'  = '프레젠테이션'
    '.jpg'   = '이미지'
    '.jpeg'  = '이미지'
    '.png'   = '이미지'
    '.gif'   = '이미지'
    '.bmp'   = '이미지'
    '.webp'  = '이미지'
    '.zip'   = '압축파일'
    '.7z'    = '압축파일'
    '.rar'   = '압축파일'
    '.txt'   = '텍스트'
}

function Ensure-AppDir {
    if (-not (Test-Path $script:AppDir)) {
        New-Item -ItemType Directory -Path $script:AppDir -Force | Out-Null
    }
}

function Load-Config {
    Ensure-AppDir
    if (Test-Path $script:ConfigPath) {
        try {
            return (Get-Content -Path $script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json)
        }
        catch {
        }
    }

    return [pscustomobject]@{
        TargetRoot = $script:DefaultTargetRoot
        GroupByDate = $true
    }
}

function Save-Config([string]$TargetRoot, [bool]$GroupByDate) {
    Ensure-AppDir
    $config = [pscustomobject]@{
        TargetRoot = $TargetRoot
        GroupByDate = $GroupByDate
    }
    $config | ConvertTo-Json -Depth 5 | Set-Content -Path $script:ConfigPath -Encoding UTF8
    $script:CurrentConfig = $config
}

function Load-History {
    Ensure-AppDir
    if (Test-Path $script:HistoryPath) {
        try {
            $raw = Get-Content -Path $script:HistoryPath -Raw -Encoding UTF8
            if ([string]::IsNullOrWhiteSpace($raw)) {
                return @()
            }
            $data = $raw | ConvertFrom-Json
            if ($data -is [System.Array]) {
                return @($data)
            }
            elseif ($null -ne $data) {
                return @($data)
            }
        }
        catch {
        }
    }
    return @()
}

function Save-History($History) {
    Ensure-AppDir
    @($History) | ConvertTo-Json -Depth 10 | Set-Content -Path $script:HistoryPath -Encoding UTF8
}

function Get-UniquePath([string]$Path) {
    if (-not (Test-Path $Path)) {
        return $Path
    }

    $dir = Split-Path -Parent $Path
    $name = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $ext = [System.IO.Path]::GetExtension($Path)
    $index = 1

    do {
        $candidate = Join-Path $dir ("{0}_{1}{2}" -f $name, $index, $ext)
        $index++
    } while (Test-Path $candidate)

    return $candidate
}

function Get-TopicCategory([System.IO.FileInfo]$File) {
    $name = $File.BaseName.ToLowerInvariant()
    foreach ($rule in $script:KeywordRules) {
        foreach ($keyword in $rule.Keywords) {
            if ($name.Contains($keyword.ToLowerInvariant())) {
                return $rule.Category
            }
        }
    }
    return '기본분류'
}

function Get-TypeCategory([System.IO.FileInfo]$File) {
    $ext = $File.Extension.ToLowerInvariant()
    if ($script:ExtensionRules.ContainsKey($ext)) {
        return $script:ExtensionRules[$ext]
    }
    return '기타'
}

function Get-DestinationInfo([System.IO.FileInfo]$File, [string]$Root, [bool]$GroupByDate) {
    $topic = Get-TopicCategory -File $File
    $type = Get-TypeCategory -File $File

    $date = $File.LastWriteTime
    $folder = Join-Path $Root $topic
    $folder = Join-Path $folder $type

    if ($GroupByDate) {
        $folder = Join-Path $folder $date.ToString('yyyy')
        $folder = Join-Path $folder $date.ToString('MM')
    }

    return [pscustomobject]@{
        Topic = $topic
        Type = $type
        Folder = $folder
    }
}

function Expand-InputPaths([string[]]$Paths) {
    $files = New-Object System.Collections.Generic.List[System.IO.FileInfo]
    foreach ($path in $Paths) {
        if (-not (Test-Path $path)) { continue }
        $item = Get-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
        if ($null -eq $item) { continue }

        if ($item.PSIsContainer) {
            Get-ChildItem -LiteralPath $item.FullName -File -Recurse -Force -ErrorAction SilentlyContinue |
                ForEach-Object { [void]$files.Add($_) }
        }
        else {
            [void]$files.Add($item)
        }
    }
    return @($files | Sort-Object FullName -Unique)
}

function Add-ListViewRow {
    param(
        [System.Windows.Forms.ListView]$ListView,
        [string]$Time,
        [string]$OriginalName,
        [string]$Topic,
        [string]$Type,
        [string]$Result,
        [string]$Destination,
        [string]$TagPath
    )

    $item = New-Object System.Windows.Forms.ListViewItem($Time)
    [void]$item.SubItems.Add($OriginalName)
    [void]$item.SubItems.Add($Topic)
    [void]$item.SubItems.Add($Type)
    [void]$item.SubItems.Add($Result)
    [void]$item.SubItems.Add($Destination)
    $item.Tag = $TagPath
    [void]$ListView.Items.Add($item)
}

function Set-Status([string]$Message) {
    $script:statusLabel.Text = $Message
}

function Refresh-RecentResults {
    $script:listView.Items.Clear()
    $history = Load-History
    $items = @()
    foreach ($batch in ($history | Sort-Object Timestamp -Descending)) {
        foreach ($entry in @($batch.Items)) {
            $items += [pscustomobject]@{
                Time = $entry.Timestamp
                OriginalName = $entry.OriginalName
                Topic = $entry.Topic
                Type = $entry.Type
                Result = if ($batch.UndoneAt) { '되돌림 완료' } else { $entry.Result }
                Destination = if ($batch.UndoneAt) { $entry.Source } else { $entry.Destination }
                TagPath = if ($batch.UndoneAt) { $entry.Source } else { $entry.Destination }
            }
        }
    }

    foreach ($row in ($items | Sort-Object Time -Descending | Select-Object -First 200)) {
        Add-ListViewRow -ListView $script:listView -Time $row.Time -OriginalName $row.OriginalName -Topic $row.Topic -Type $row.Type -Result $row.Result -Destination $row.Destination -TagPath $row.TagPath
    }
    Set-Status ('최근 기록 {0}건 표시' -f $script:listView.Items.Count)
}

function Process-InputPaths([string[]]$InputPaths) {
    $targetRoot = $script:txtTargetRoot.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($targetRoot)) {
        [System.Windows.Forms.MessageBox]::Show('저장 위치를 먼저 지정해주세요.', $script:AppName, 'OK', 'Warning') | Out-Null
        return
    }

    if (-not (Test-Path $targetRoot)) {
        New-Item -ItemType Directory -Path $targetRoot -Force | Out-Null
    }

    $files = Expand-InputPaths -Paths $InputPaths
    if ($files.Count -eq 0) {
        Set-Status '처리할 파일이 없습니다.'
        return
    }

    Save-Config -TargetRoot $targetRoot -GroupByDate $script:chkGroupByDate.Checked

    $batchId = [guid]::NewGuid().ToString()
    $batch = [pscustomobject]@{
        BatchId = $batchId
        Timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        UndoneAt = $null
        Items = @()
    }

    $script:listView.Items.Clear()
    $successCount = 0
    $skipCount = 0

    foreach ($file in $files) {
        try {
            $destInfo = Get-DestinationInfo -File $file -Root $targetRoot -GroupByDate $script:chkGroupByDate.Checked
            if (-not (Test-Path $destInfo.Folder)) {
                New-Item -ItemType Directory -Path $destInfo.Folder -Force | Out-Null
            }

            $destPath = Join-Path $destInfo.Folder $file.Name
            $destPath = Get-UniquePath -Path $destPath
            Move-Item -LiteralPath $file.FullName -Destination $destPath -Force -ErrorAction Stop

            $entry = [pscustomobject]@{
                Timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                OriginalName = $file.Name
                Source = $file.FullName
                Destination = $destPath
                Topic = $destInfo.Topic
                Type = $destInfo.Type
                Result = '정리 완료'
            }
            $batch.Items += $entry
            Add-ListViewRow -ListView $script:listView -Time $entry.Timestamp -OriginalName $entry.OriginalName -Topic $entry.Topic -Type $entry.Type -Result $entry.Result -Destination $entry.Destination -TagPath $entry.Destination
            $successCount++
        }
        catch {
            $entry = [pscustomobject]@{
                Timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                OriginalName = $file.Name
                Source = $file.FullName
                Destination = ''
                Topic = ''
                Type = ''
                Result = ('실패: ' + $_.Exception.Message)
            }
            $batch.Items += $entry
            Add-ListViewRow -ListView $script:listView -Time $entry.Timestamp -OriginalName $entry.OriginalName -Topic '' -Type '' -Result $entry.Result -Destination '' -TagPath $file.DirectoryName
            $skipCount++
        }
    }

    $history = Load-History
    $history = @($history) + @($batch)
    Save-History -History $history

    Set-Status ("정리 완료: 성공 {0}건 / 실패 {1}건" -f $successCount, $skipCount)
    [System.Windows.Forms.MessageBox]::Show(("정리 완료`n성공: {0}건`n실패: {1}건" -f $successCount, $skipCount), $script:AppName, 'OK', 'Information') | Out-Null
}

function Undo-LastBatch {
    $history = Load-History
    $targetBatch = $history | Sort-Object Timestamp -Descending | Where-Object { -not $_.UndoneAt } | Select-Object -First 1

    if ($null -eq $targetBatch) {
        [System.Windows.Forms.MessageBox]::Show('되돌릴 정리 기록이 없습니다.', $script:AppName, 'OK', 'Information') | Out-Null
        return
    }

    $restored = 0
    $skipped = 0
    $script:listView.Items.Clear()

    foreach ($entry in @($targetBatch.Items)) {
        if ([string]::IsNullOrWhiteSpace($entry.Destination)) {
            continue
        }

        try {
            if (-not (Test-Path $entry.Destination)) {
                Add-ListViewRow -ListView $script:listView -Time (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') -OriginalName $entry.OriginalName -Topic $entry.Topic -Type $entry.Type -Result '건너뜀: 정리된 파일 없음' -Destination $entry.Source -TagPath $entry.Source
                $skipped++
                continue
            }

            $sourceDir = Split-Path -Parent $entry.Source
            if (-not (Test-Path $sourceDir)) {
                New-Item -ItemType Directory -Path $sourceDir -Force | Out-Null
            }

            $restorePath = Get-UniquePath -Path $entry.Source
            Move-Item -LiteralPath $entry.Destination -Destination $restorePath -Force -ErrorAction Stop
            Add-ListViewRow -ListView $script:listView -Time (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') -OriginalName $entry.OriginalName -Topic $entry.Topic -Type $entry.Type -Result '되돌림 완료' -Destination $restorePath -TagPath $restorePath
            $restored++
        }
        catch {
            Add-ListViewRow -ListView $script:listView -Time (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') -OriginalName $entry.OriginalName -Topic $entry.Topic -Type $entry.Type -Result ('되돌림 실패: ' + $_.Exception.Message) -Destination $entry.Source -TagPath $entry.Source
            $skipped++
        }
    }

    foreach ($batch in $history) {
        if ($batch.BatchId -eq $targetBatch.BatchId) {
            $batch.UndoneAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        }
    }
    Save-History -History $history
    Set-Status ("되돌림 완료: 성공 {0}건 / 건너뜀 {1}건" -f $restored, $skipped)
}

function Search-OrganizedFiles([string]$Query) {
    $script:listView.Items.Clear()
    $targetRoot = $script:txtTargetRoot.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($targetRoot) -or -not (Test-Path $targetRoot)) {
        [System.Windows.Forms.MessageBox]::Show('검색할 저장 위치가 없습니다.', $script:AppName, 'OK', 'Warning') | Out-Null
        return
    }

    $queryValue = $Query.Trim()
    if ([string]::IsNullOrWhiteSpace($queryValue)) {
        Refresh-RecentResults
        return
    }

    $tokens = $queryValue.Split(' ', [System.StringSplitOptions]::RemoveEmptyEntries)
    $results = Get-ChildItem -LiteralPath $targetRoot -File -Recurse -ErrorAction SilentlyContinue | Where-Object {
        $name = $_.Name.ToLowerInvariant()
        $match = $true
        foreach ($token in $tokens) {
            $normalized = $token.ToLowerInvariant()
            if (-not $name.Contains($normalized)) {
                $match = $false
                break
            }
        }
        $match
    } | Sort-Object LastWriteTime -Descending | Select-Object -First 300

    foreach ($file in $results) {
        $parentParts = $file.DirectoryName.Substring($targetRoot.Length).TrimStart('\\').Split('\\')
        $topic = if ($parentParts.Length -ge 1 -and -not [string]::IsNullOrWhiteSpace($parentParts[0])) { $parentParts[0] } else { '' }
        $type = if ($parentParts.Length -ge 2 -and -not [string]::IsNullOrWhiteSpace($parentParts[1])) { $parentParts[1] } else { '' }
        Add-ListViewRow -ListView $script:listView -Time $file.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss') -OriginalName $file.Name -Topic $topic -Type $type -Result '검색결과' -Destination $file.FullName -TagPath $file.FullName
    }

    Set-Status ("검색 결과 {0}건" -f $script:listView.Items.Count)
}

$form = New-Object System.Windows.Forms.Form
$form.Text = $script:AppName
$form.StartPosition = 'CenterScreen'
$form.Size = New-Object System.Drawing.Size(1200, 780)
$form.MinimumSize = New-Object System.Drawing.Size(1100, 700)
$form.Font = New-Object System.Drawing.Font('Malgun Gothic', 9)
$form.BackColor = [System.Drawing.Color]::FromArgb(245, 248, 252)

$lblTarget = New-Object System.Windows.Forms.Label
$lblTarget.Text = '저장 위치'
$lblTarget.Location = New-Object System.Drawing.Point(18, 18)
$lblTarget.AutoSize = $true
$form.Controls.Add($lblTarget)

$script:txtTargetRoot = New-Object System.Windows.Forms.TextBox
$script:txtTargetRoot.Location = New-Object System.Drawing.Point(84, 14)
$script:txtTargetRoot.Size = New-Object System.Drawing.Size(760, 30)
$form.Controls.Add($script:txtTargetRoot)

$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Text = '찾아보기'
$btnBrowse.Location = New-Object System.Drawing.Point(854, 12)
$btnBrowse.Size = New-Object System.Drawing.Size(90, 30)
$form.Controls.Add($btnBrowse)

$btnOpenTarget = New-Object System.Windows.Forms.Button
$btnOpenTarget.Text = '저장폴더 열기'
$btnOpenTarget.Location = New-Object System.Drawing.Point(950, 12)
$btnOpenTarget.Size = New-Object System.Drawing.Size(100, 30)
$form.Controls.Add($btnOpenTarget)

$btnUndo = New-Object System.Windows.Forms.Button
$btnUndo.Text = '마지막 정리 되돌리기'
$btnUndo.Location = New-Object System.Drawing.Point(1056, 12)
$btnUndo.Size = New-Object System.Drawing.Size(120, 30)
$form.Controls.Add($btnUndo)

$script:chkGroupByDate = New-Object System.Windows.Forms.CheckBox
$script:chkGroupByDate.Text = '연도/월 폴더 자동 생성'
$script:chkGroupByDate.Location = New-Object System.Drawing.Point(84, 46)
$script:chkGroupByDate.AutoSize = $true
$form.Controls.Add($script:chkGroupByDate)

$lblHint = New-Object System.Windows.Forms.Label
$lblHint.Text = '예: 회의록_2026-04-13.hwp → 회의자료\한글문서\2026\04'
$lblHint.Location = New-Object System.Drawing.Point(260, 47)
$lblHint.AutoSize = $true
$lblHint.ForeColor = [System.Drawing.Color]::FromArgb(90, 100, 120)
$form.Controls.Add($lblHint)

$dropPanel = New-Object System.Windows.Forms.Panel
$dropPanel.Location = New-Object System.Drawing.Point(18, 76)
$dropPanel.Size = New-Object System.Drawing.Size(1158, 170)
$dropPanel.BorderStyle = 'FixedSingle'
$dropPanel.AllowDrop = $true
$dropPanel.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($dropPanel)

$dropTitle = New-Object System.Windows.Forms.Label
$dropTitle.Text = "파일 또는 폴더를 이곳으로 끌어놓으세요"
$dropTitle.Font = New-Object System.Drawing.Font('Malgun Gothic', 15, [System.Drawing.FontStyle]::Bold)
$dropTitle.AutoSize = $true
$dropTitle.Location = New-Object System.Drawing.Point(380, 42)
$dropPanel.Controls.Add($dropTitle)

$dropDesc = New-Object System.Windows.Forms.Label
$dropDesc.Text = "파일명, 확장자, 날짜를 분석해서 지정 위치에 폴더를 만들고 자동 정리합니다.`r`n한글·엑셀·PDF·이미지 등은 기본 분류되고, 회의·예산·공문·보고 같은 키워드는 주제별로 추가 분류됩니다."
$dropDesc.TextAlign = 'MiddleCenter'
$dropDesc.AutoSize = $false
$dropDesc.Size = New-Object System.Drawing.Size(1060, 52)
$dropDesc.Location = New-Object System.Drawing.Point(48, 92)
$dropDesc.ForeColor = [System.Drawing.Color]::FromArgb(95, 105, 120)
$dropPanel.Controls.Add($dropDesc)

$searchLabel = New-Object System.Windows.Forms.Label
$searchLabel.Text = '검색'
$searchLabel.Location = New-Object System.Drawing.Point(18, 258)
$searchLabel.AutoSize = $true
$form.Controls.Add($searchLabel)

$txtSearch = New-Object System.Windows.Forms.TextBox
$txtSearch.Location = New-Object System.Drawing.Point(54, 254)
$txtSearch.Size = New-Object System.Drawing.Size(420, 30)
$form.Controls.Add($txtSearch)

$btnSearch = New-Object System.Windows.Forms.Button
$btnSearch.Text = '검색 실행'
$btnSearch.Location = New-Object System.Drawing.Point(482, 252)
$btnSearch.Size = New-Object System.Drawing.Size(90, 30)
$form.Controls.Add($btnSearch)

$btnRecent = New-Object System.Windows.Forms.Button
$btnRecent.Text = '최근 기록'
$btnRecent.Location = New-Object System.Drawing.Point(578, 252)
$btnRecent.Size = New-Object System.Drawing.Size(90, 30)
$form.Controls.Add($btnRecent)

$btnOpenSelected = New-Object System.Windows.Forms.Button
$btnOpenSelected.Text = '선택 파일 위치 열기'
$btnOpenSelected.Location = New-Object System.Drawing.Point(674, 252)
$btnOpenSelected.Size = New-Object System.Drawing.Size(120, 30)
$form.Controls.Add($btnOpenSelected)

$searchHelp = New-Object System.Windows.Forms.Label
$searchHelp.Text = '파일명 일부, 확장자, 숫자 조합으로 검색할 수 있습니다. 예: 회의록 2026 xlsx'
$searchHelp.Location = New-Object System.Drawing.Point(806, 258)
$searchHelp.AutoSize = $true
$searchHelp.ForeColor = [System.Drawing.Color]::FromArgb(90, 100, 120)
$form.Controls.Add($searchHelp)

$script:listView = New-Object System.Windows.Forms.ListView
$script:listView.Location = New-Object System.Drawing.Point(18, 292)
$script:listView.Size = New-Object System.Drawing.Size(1158, 415)
$script:listView.View = 'Details'
$script:listView.FullRowSelect = $true
$script:listView.GridLines = $true
$script:listView.HideSelection = $false
$script:listView.MultiSelect = $false
[void]$script:listView.Columns.Add('시간', 150)
[void]$script:listView.Columns.Add('파일명', 240)
[void]$script:listView.Columns.Add('주제분류', 120)
[void]$script:listView.Columns.Add('형식분류', 110)
[void]$script:listView.Columns.Add('결과', 180)
[void]$script:listView.Columns.Add('저장 위치', 330)
$form.Controls.Add($script:listView)

$statusStrip = New-Object System.Windows.Forms.StatusStrip
$script:statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$script:statusLabel.Text = '준비 완료'
[void]$statusStrip.Items.Add($script:statusLabel)
$form.Controls.Add($statusStrip)

$folderDialog = New-Object System.Windows.Forms.FolderBrowserDialog
$folderDialog.Description = '정리된 파일이 저장될 폴더를 선택하세요.'
$folderDialog.UseDescriptionForTitle = $true

$btnBrowse.Add_Click({
    if ($folderDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $script:txtTargetRoot.Text = $folderDialog.SelectedPath
        Save-Config -TargetRoot $script:txtTargetRoot.Text.Trim() -GroupByDate $script:chkGroupByDate.Checked
        Set-Status '저장 위치를 변경했습니다.'
    }
})

$btnOpenTarget.Add_Click({
    $path = $script:txtTargetRoot.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($path)) { return }
    if (-not (Test-Path $path)) {
        New-Item -ItemType Directory -Path $path -Force | Out-Null
    }
    Start-Process explorer.exe $path
})

$btnUndo.Add_Click({
    Undo-LastBatch
})

$btnSearch.Add_Click({
    Search-OrganizedFiles -Query $txtSearch.Text
})

$btnRecent.Add_Click({
    Refresh-RecentResults
})

$btnOpenSelected.Add_Click({
    if ($script:listView.SelectedItems.Count -eq 0) { return }
    $path = [string]$script:listView.SelectedItems[0].Tag
    if ([string]::IsNullOrWhiteSpace($path)) { return }
    if (Test-Path $path) {
        Start-Process explorer.exe ("/select,`"{0}`"" -f $path)
    }
})

$txtSearch.Add_KeyDown({
    if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
        Search-OrganizedFiles -Query $txtSearch.Text
    }
})

$script:listView.Add_DoubleClick({
    if ($script:listView.SelectedItems.Count -eq 0) { return }
    $path = [string]$script:listView.SelectedItems[0].Tag
    if ([string]::IsNullOrWhiteSpace($path)) { return }
    if (Test-Path $path) {
        Start-Process explorer.exe ("/select,`"{0}`"" -f $path)
    }
})

$dropPanel.Add_DragEnter({
    if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        $dropPanel.BackColor = [System.Drawing.Color]::FromArgb(232, 243, 255)
    }
    else {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::None
    }
})

$dropPanel.Add_DragLeave({
    $dropPanel.BackColor = [System.Drawing.Color]::White
})

$dropPanel.Add_DragDrop({
    $dropPanel.BackColor = [System.Drawing.Color]::White
    $paths = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
    if ($null -ne $paths) {
        Process-InputPaths -InputPaths $paths
    }
})

$form.Add_Shown({
    $script:CurrentConfig = Load-Config
    $script:txtTargetRoot.Text = $script:CurrentConfig.TargetRoot
    $script:chkGroupByDate.Checked = [bool]$script:CurrentConfig.GroupByDate
    if (-not (Test-Path $script:txtTargetRoot.Text)) {
        New-Item -ItemType Directory -Path $script:txtTargetRoot.Text -Force | Out-Null
    }
    Refresh-RecentResults
})

$script:chkGroupByDate.Add_CheckedChanged({
    Save-Config -TargetRoot $script:txtTargetRoot.Text.Trim() -GroupByDate $script:chkGroupByDate.Checked
})

[void]$form.ShowDialog()
