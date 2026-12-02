param(
    [string]$Date,
    [string]$SourceFile,
    [string]$TargetPath = 'C:\Users\user\Documents\Office\Reports\Daily_Ledger\Daily_Ledger_With_Button.xlsm',
    [switch]$PreviewOnly,
    [switch]$NoGui,
    [switch]$TestWrite
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$script:NsRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:NsPkgRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
$script:ProgressForm = $null
$script:ProgressLabel = $null

function Show-Message {
    param([string]$Text, [string]$Title = 'Daily Ledger Import', [string]$Icon = 'Information')
    $iconValue = [System.Windows.Forms.MessageBoxIcon]::$Icon
    [void][System.Windows.Forms.MessageBox]::Show($Text, $Title, [System.Windows.Forms.MessageBoxButtons]::OK, $iconValue)
}

function Set-ProgressText {
    param([string]$Text)
    if ($script:ProgressLabel) {
        $script:ProgressLabel.Text = $Text
        [System.Windows.Forms.Application]::DoEvents()
    }
}

function New-ProgressWindow {
    param([string]$Text)
    $script:ProgressForm = New-Object System.Windows.Forms.Form
    $script:ProgressForm.Text = 'Daily Ledger Import'
    $script:ProgressForm.StartPosition = 'CenterScreen'
    $script:ProgressForm.FormBorderStyle = 'FixedDialog'
    $script:ProgressForm.ControlBox = $false
    $script:ProgressForm.ClientSize = New-Object System.Drawing.Size(430, 86)
    $script:ProgressLabel = New-Object System.Windows.Forms.Label
    $script:ProgressLabel.AutoSize = $false
    $script:ProgressLabel.Location = New-Object System.Drawing.Point(18, 18)
    $script:ProgressLabel.Size = New-Object System.Drawing.Size(395, 50)
    $script:ProgressLabel.TextAlign = 'MiddleLeft'
    $script:ProgressLabel.Text = $Text
    $script:ProgressForm.Controls.Add($script:ProgressLabel)
    $script:ProgressForm.Show()
    [System.Windows.Forms.Application]::DoEvents()
}

function Close-ProgressWindow {
    if ($script:ProgressForm) {
        $script:ProgressForm.Close()
        $script:ProgressForm.Dispose()
        $script:ProgressForm = $null
        $script:ProgressLabel = $null
    }
}

function Select-ImportDate {
    if ($Date) {
        return [datetime]::ParseExact($Date, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture).Date
    }
    if ($NoGui) {
        return (Get-Date).Date.AddDays(-1)
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Choose the ledger date'
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.ClientSize = New-Object System.Drawing.Size(370, 150)

    $label = New-Object System.Windows.Forms.Label
    $label.Location = New-Object System.Drawing.Point(16, 18)
    $label.Size = New-Object System.Drawing.Size(335, 34)
    $label.Text = 'Select the date to import. The default is yesterday.'
    $form.Controls.Add($label)

    $picker = New-Object System.Windows.Forms.DateTimePicker
    $picker.Location = New-Object System.Drawing.Point(18, 58)
    $picker.Size = New-Object System.Drawing.Size(330, 27)
    $picker.Format = 'Custom'
    $picker.CustomFormat = 'dd MMMM yyyy'
    $picker.Value = (Get-Date).Date.AddDays(-1)
    $form.Controls.Add($picker)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Location = New-Object System.Drawing.Point(174, 105)
    $ok.Size = New-Object System.Drawing.Size(82, 28)
    $ok.Text = 'Continue'
    $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.Controls.Add($ok)

    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Location = New-Object System.Drawing.Point(266, 105)
    $cancel.Size = New-Object System.Drawing.Size(82, 28)
    $cancel.Text = 'Cancel'
    $cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $form.Controls.Add($cancel)
    $form.AcceptButton = $ok
    $form.CancelButton = $cancel

    $result = $form.ShowDialog()
    $chosen = $null
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) { $chosen = $picker.Value.Date }
    $form.Dispose()
    return $chosen
}

function Read-ZipEntryText {
    param($Archive, [string]$EntryName)
    $entry = $Archive.GetEntry($EntryName)
    if (-not $entry) { return $null }
    $reader = [System.IO.StreamReader]::new($entry.Open())
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Resolve-WorkbookPartPath {
    param([string]$Target)
    if ($Target.StartsWith('/')) { return $Target.TrimStart('/') }
    $parts = New-Object 'System.Collections.Generic.List[string]'
    [void]$parts.Add('xl')
    foreach ($part in $Target.Replace('\', '/').Split('/')) {
        if (-not $part -or $part -eq '.') { continue }
        if ($part -eq '..') {
            if ($parts.Count -gt 0) { $parts.RemoveAt($parts.Count - 1) }
        } else {
            [void]$parts.Add($part)
        }
    }
    return ($parts -join '/')
}

function Get-WorkbookSheetMap {
    param($Archive)
    $workbookText = Read-ZipEntryText $Archive 'xl/workbook.xml'
    $relsText = Read-ZipEntryText $Archive 'xl/_rels/workbook.xml.rels'
    if (-not $workbookText -or -not $relsText) { throw 'The workbook is missing its sheet map.' }

    $workbookXml = New-Object System.Xml.XmlDocument
    $workbookXml.PreserveWhitespace = $true
    $workbookXml.LoadXml($workbookText)
    $relsXml = New-Object System.Xml.XmlDocument
    $relsXml.PreserveWhitespace = $true
    $relsXml.LoadXml($relsText)

    $ns = New-Object System.Xml.XmlNamespaceManager($workbookXml.NameTable)
    $ns.AddNamespace('m', $script:NsMain)
    $ns.AddNamespace('r', $script:NsRel)
    $map = [ordered]@{}
    foreach ($sheet in $workbookXml.SelectNodes('/m:workbook/m:sheets/m:sheet', $ns)) {
        $rid = $sheet.GetAttribute('id', $script:NsRel)
        $rel = $null
        foreach ($candidate in $relsXml.DocumentElement.ChildNodes) {
            if ($candidate.LocalName -eq 'Relationship' -and $candidate.GetAttribute('Id') -eq $rid) {
                $rel = $candidate
                break
            }
        }
        if (-not $rel) { throw "Could not find the workbook relationship for sheet '$($sheet.GetAttribute('name'))'." }
        $map[$sheet.GetAttribute('name')] = Resolve-WorkbookPartPath $rel.GetAttribute('Target')
    }
    return $map
}

function Get-SharedStrings {
    param($Archive)
    $text = Read-ZipEntryText $Archive 'xl/sharedStrings.xml'
    if (-not $text) { return ,([string[]]@()) }
    $doc = New-Object System.Xml.XmlDocument
    $doc.PreserveWhitespace = $true
    $doc.LoadXml($text)
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('m', $script:NsMain)
    $items = New-Object 'System.Collections.Generic.List[string]'
    foreach ($si in $doc.SelectNodes('/m:sst/m:si', $ns)) {
        $pieces = New-Object 'System.Collections.Generic.List[string]'
        foreach ($node in $si.SelectNodes('.//m:t', $ns)) { [void]$pieces.Add($node.InnerText) }
        [void]$items.Add(($pieces -join ''))
    }
    return ,($items.ToArray())
}

function Get-CellValue {
    param($Cell, [string[]]$SharedStrings, $NamespaceManager)
    if (-not $Cell) { return '' }
    $type = $Cell.GetAttribute('t')
    if ($type -eq 'inlineStr') {
        $pieces = New-Object 'System.Collections.Generic.List[string]'
        foreach ($node in $Cell.SelectNodes('.//m:t', $NamespaceManager)) { [void]$pieces.Add($node.InnerText) }
        return ($pieces -join '')
    }
    $v = $Cell.SelectSingleNode('./m:v', $NamespaceManager)
    if (-not $v) { return '' }
    if ($type -eq 's') {
        $index = 0
        if ([int]::TryParse($v.InnerText, [ref]$index) -and $index -ge 0 -and $index -lt $SharedStrings.Length) {
            return $SharedStrings[$index]
        }
        return ''
    }
    return $v.InnerText
}

function Get-ColumnNumber {
    param([string]$CellReference)
    if ($CellReference -notmatch '^([A-Z]+)') { return 0 }
    $number = 0
    foreach ($character in $Matches[1].ToCharArray()) {
        $number = ($number * 26) + ([int][char]$character - [int][char]'A' + 1)
    }
    return $number
}

function Normalize-Header {
    param([string]$Text)
    return (($Text -replace '[^A-Za-z0-9]', '').ToUpperInvariant())
}

function Get-HeaderKey {
    param([string]$Text)
    $value = Normalize-Header $Text
    switch -Regex ($value) {
        '^(DATE|ENTRYDATE|PAYMENTDATE)$' { return 'Date' }
        '^(TIME|ENTRYTIME|PAYMENTTIME)$' { return 'Time' }
        '^(CUSTOMERNAME|CLIENTNAME|NAME)$' { return 'Name' }
        '^(PAYMENT|AMOUNT|PAYMENTAMOUNT|AMOUNTPAID|PAIDAMOUNT|TOTALPAYMENT)$' { return 'Amount' }
        '^(PAYMENTMODE|MODEOFPAYMENT|PAYMENTMETHOD|MODE)$' { return 'Mode' }
        '^(ATTENDEE|FRONTDESK|FRONTDESKEXECUTIVE|HANDLED_BY|HANDLED_BY_EXECUTIVE|SERVEDBY|EXECUTIVE)$' { return 'Attendee' }
    }
    return $null
}

function Find-SourceHeader {
    param($Rows, $SharedStrings)
    $ns = New-Object System.Xml.XmlNamespaceManager($Rows[0].OwnerDocument.NameTable)
    $ns.AddNamespace('m', $script:NsMain)
    $inspect = [Math]::Min(15, $Rows.Count)
    for ($i = 0; $i -lt $inspect; $i++) {
        $row = $Rows.Item($i)
        $map = @{}
        foreach ($cell in $row.SelectNodes('./m:c', $ns)) {
            $key = Get-HeaderKey (Get-CellValue $cell $SharedStrings $ns)
            if ($key) { $map[$key] = Get-ColumnNumber $cell.GetAttribute('r') }
        }
        if ($map.ContainsKey('Date') -and $map.ContainsKey('Name') -and $map.ContainsKey('Amount') -and $map.ContainsKey('Mode')) {
            if (-not $map.ContainsKey('Time')) { $map['Time'] = 0 }
            if (-not $map.ContainsKey('Attendee')) { $map['Attendee'] = 0 }
            return [pscustomobject]@{ RowNumber = [int]$row.GetAttribute('r'); Map = $map }
        }
    }
    throw 'Could not identify the Date, Customer Name, Payment, and Payment Mode columns in the source month tab.'
}

function Convert-SourceDate {
    param([string]$Value)
    $text = $Value.Trim()
    if (-not $text) { return $null }
    $number = 0.0
    if ([double]::TryParse($text, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
        if ($number -ge 0 -and $number -lt 2958466) {
            try { return [datetime]::FromOADate($number).Date } catch { }
        }
    }
    $formats = @(
        'd.M.yyyy','dd.MM.yyyy','d.M.yy','dd.MM.yy',
        'd/M/yyyy','dd/MM/yyyy','d/M/yy','dd/MM/yy',
        'd-M-yyyy','dd-MM-yyyy','d-M-yy','dd-MM-yy',
        'yyyy-MM-dd','d MMM yyyy','dd MMM yyyy','d MMMM yyyy','dd MMMM yyyy'
    )
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParseExact($text, $formats, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$parsed)) { return $parsed.Date }
    $india = [Globalization.CultureInfo]::GetCultureInfo('en-IN')
    if ([datetime]::TryParse($text, $india, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$parsed)) { return $parsed.Date }
    if ([datetime]::TryParse($text, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$parsed)) { return $parsed.Date }
    return $null
}

function Convert-PaymentAmount {
    param([string]$Value)
    $text = $Value.Trim()
    if (-not $text) { return [pscustomobject]@{ Kind = 'Empty'; Amount = $null } }
    $upper = $text.ToUpperInvariant()
    if ($upper -in @('NA','N/A','N.A.','NIL','NONE','UNPAID','NOT PAID','PENDING','-') -or $upper -match '^(\u2014|\u2013|\u2212)+$') {
        return [pscustomobject]@{ Kind = 'Empty'; Amount = $null }
    }
    $negativeParens = $text.StartsWith('(') -and $text.EndsWith(')')
    $clean = ($text -replace '\u20B9|INR|RS\.?|RUPEES?|,|/', '' -replace '\u2212', '-' -replace '\s', '').Trim()
    if ($negativeParens) { $clean = '-' + $clean.Trim('(',')') }
    $amount = [decimal]0
    if ([decimal]::TryParse($clean, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$amount)) {
        return [pscustomobject]@{ Kind = 'Number'; Amount = $amount }
    }
    return [pscustomobject]@{ Kind = 'Invalid'; Amount = $null }
}

function Convert-SourceTime {
    param([string]$Value)
    $text = $Value.Trim()
    if (-not $text) { return $null }
    $number = 0.0
    if ([double]::TryParse($text, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
        if ($number -ge 0) { return [decimal]($number - [Math]::Floor($number)) }
    }
    $span = [timespan]::Zero
    if ([timespan]::TryParse($text, [Globalization.CultureInfo]::InvariantCulture, [ref]$span) -and $span.TotalSeconds -ge 0 -and $span.TotalSeconds -lt 86400) {
        return [decimal]($span.TotalSeconds / 86400)
    }
    $dateTime = [datetime]::MinValue
    if ([datetime]::TryParse($text, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$dateTime)) {
        return [decimal]($dateTime.TimeOfDay.TotalSeconds / 86400)
    }
    return $null
}

function Get-PaymentCategory {
    param([string]$Value)
    $display = (($Value.Trim() -replace '\s+', ' ').ToUpperInvariant())
    $normalized = $display -replace '[^A-Z0-9]', ''
    $categories = New-Object 'System.Collections.Generic.List[string]'
    if ($normalized -match 'CASH') { [void]$categories.Add('CASH') }
    if ($normalized -match 'CARD|CREDIT|DEBIT|POS|SWIPE') { [void]$categories.Add('CARD') }
    if ($normalized -match 'UPI|BANK|NEFT|RTGS|IMPS|GPAY|GOOGLEPAY|PAYTM|PHONEPE|BHIM|QR|ONLINE') { [void]$categories.Add('UPI') }
    $distinct = @($categories | Select-Object -Unique)
    if ($distinct.Count -eq 1) {
        return [pscustomobject]@{ Category = $distinct[0]; Display = $display; Error = $null }
    }
    if ($distinct.Count -gt 1) {
        return [pscustomobject]@{ Category = $null; Display = $display; Error = 'Mixed payment mode; the amount cannot be split safely.' }
    }
    return [pscustomobject]@{ Category = $null; Display = $display; Error = 'Unrecognized payment mode.' }
}

function Convert-PersonName {
    param([string]$Value)
    $text = ($Value.Trim() -replace '\s+', ' ')
    if (-not $text) { return '' }
    $lower = $text.ToLowerInvariant()
    return [Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase($lower)
}

function Convert-FirstName {
    param([string]$Value)
    $text = ($Value.Trim() -replace '\s+', ' ')
    if (-not $text) { return '' }
    $first = ($text -split '[ ,;/]')[0]
    return Convert-PersonName $first
}

function Get-SourceMonthTab {
    param($SheetMap, [datetime]$ImportDate)
    $monthKey = [Globalization.CultureInfo]::InvariantCulture.DateTimeFormat.GetAbbreviatedMonthName($ImportDate.Month).ToLowerInvariant()
    foreach ($name in $SheetMap.Keys) {
        $normalized = ($name -replace '[^A-Za-z]', '').ToLowerInvariant()
        if ($normalized.StartsWith($monthKey)) { return $name }
    }
    throw "No source month tab was found for $($ImportDate.ToString('MMMM yyyy'))."
}

function Get-SourceRecords {
    param([string]$Path, [datetime]$ImportDate)
    $archive = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $map = Get-WorkbookSheetMap $archive
        $tabName = Get-SourceMonthTab $map $ImportDate
        $shared = Get-SharedStrings $archive
        $sheetText = Read-ZipEntryText $archive $map[$tabName]
        if (-not $sheetText) { throw "Could not read the '$tabName' month tab from the downloaded Sheet." }
        $sheetXml = New-Object System.Xml.XmlDocument
        $sheetXml.PreserveWhitespace = $true
        $sheetXml.LoadXml($sheetText)
        $ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
        $ns.AddNamespace('m', $script:NsMain)
        $rows = $sheetXml.SelectNodes('/m:worksheet/m:sheetData/m:row', $ns)
        if (-not $rows -or $rows.Count -eq 0) { throw "The '$tabName' month tab has no rows." }
        $header = Find-SourceHeader $rows $shared
        $mapCols = $header.Map
        foreach ($required in @('Date','Time','Name','Amount','Mode','Attendee')) {
            if (-not $mapCols[$required]) { throw "The '$tabName' tab is missing a '$required' column." }
        }
        $needed = @($mapCols.Values | Where-Object { $_ -gt 0 } | Select-Object -Unique)
        $records = New-Object 'System.Collections.Generic.List[object]'
        $unresolved = New-Object 'System.Collections.Generic.List[object]'

        foreach ($row in $rows) {
            $rowNo = [int]$row.GetAttribute('r')
            if ($rowNo -le $header.RowNumber) { continue }
            $values = @{}
            foreach ($cell in $row.SelectNodes('./m:c', $ns)) {
                $colNo = Get-ColumnNumber $cell.GetAttribute('r')
                if ($needed -contains $colNo) { $values[$colNo] = Get-CellValue $cell $shared $ns }
            }
            $rawDate = [string]$values[$mapCols['Date']]
            if (-not $rawDate.Trim()) { continue }
            $payment = Convert-PaymentAmount ([string]$values[$mapCols['Amount']])
            if ($payment.Kind -eq 'Empty') { continue }
            $sourceDate = Convert-SourceDate $rawDate
            if (-not $sourceDate) {
                [void]$unresolved.Add([pscustomobject]@{ Row = $rowNo; Reason = "Date could not be read: '$rawDate'." })
                continue
            }
            if ($sourceDate -ne $ImportDate.Date) { continue }
            if ($payment.Kind -eq 'Invalid') {
                [void]$unresolved.Add([pscustomobject]@{ Row = $rowNo; Reason = 'Payment amount is not a number.' })
                continue
            }
            if ($payment.Amount -eq 0) { continue }
            if ($payment.Amount -lt 0) {
                [void]$unresolved.Add([pscustomobject]@{ Row = $rowNo; Reason = 'Negative amount needs a cash-out rule.' })
                continue
            }

            $customerName = Convert-PersonName ([string]$values[$mapCols['Name']])
            if (-not $customerName) {
                [void]$unresolved.Add([pscustomobject]@{ Row = $rowNo; Reason = 'Customer name is blank.' })
                continue
            }
            $attendee = Convert-FirstName ([string]$values[$mapCols['Attendee']])
            if (-not $attendee) {
                [void]$unresolved.Add([pscustomobject]@{ Row = $rowNo; Reason = 'Attendee first name is blank.' })
                continue
            }
            $mode = Get-PaymentCategory ([string]$values[$mapCols['Mode']])
            if ($mode.Error) {
                [void]$unresolved.Add([pscustomobject]@{ Row = $rowNo; Reason = $mode.Error })
                continue
            }
            $time = Convert-SourceTime ([string]$values[$mapCols['Time']])
            if ($null -eq $time) {
                [void]$unresolved.Add([pscustomobject]@{ Row = $rowNo; Reason = 'Time is blank or unreadable.' })
                continue
            }

            $particulars = "$customerName - $rowNo - $($mode.Display)"
            $record = [ordered]@{
                SourceRow = $rowNo
                Time = $time
                Particulars = $particulars
                Cash = [decimal]0
                Card = [decimal]0
                UPI = [decimal]0
                Attendee = $attendee
                Category = $mode.Category
                Amount = [decimal]$payment.Amount
            }
            $record[$mode.Category] = [decimal]$payment.Amount
            [void]$records.Add([pscustomobject]$record)
        }

        if ($records.Count -gt 50) { throw "Found $($records.Count) paid rows for $($ImportDate.ToString('dd MMM yyyy')); the first-sheet entry area holds 50. No changes were made." }
        return [pscustomobject]@{ Tab = $tabName; Records = $records; Unresolved = $unresolved }
    } finally {
        $archive.Dispose()
    }
}

function Format-Amount {
    param([decimal]$Amount)
    return $Amount.ToString('#,##0.##', [Globalization.CultureInfo]::GetCultureInfo('en-IN'))
}

function New-ImportSummary {
    param([datetime]$ImportDate, $Data)
    $cash = [decimal]0; $card = [decimal]0; $upi = [decimal]0
    foreach ($record in $Data.Records) {
        $cash += [decimal]$record.Cash
        $card += [decimal]$record.Card
        $upi += [decimal]$record.UPI
    }
    return [pscustomobject]@{
        Date = $ImportDate.ToString('yyyy-MM-dd')
        Sheet = $Data.Tab
        Count = $Data.Records.Count
        Cash = $cash
        Card = $card
        UPI = $upi
        Total = ($cash + $card + $upi)
        Unresolved = $Data.Unresolved.ToArray()
    }
}

function Find-ChromePath {
    $running = Get-Process chrome -ErrorAction SilentlyContinue | Where-Object { $_.Path } | Select-Object -First 1
    if ($running) { return $running.Path }
    foreach ($path in @(
        'C:\Program Files\Google\Chrome\Application\chrome.exe',
        'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe',
        (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe')
    )) {
        if (Test-Path -LiteralPath $path) { return $path }
    }
    throw 'Google Chrome was not found. Open the shared Sheet in Chrome and try again.'
}

function Get-ChromeProfileDirectory {
    $userData = Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data'
    $statePath = Join-Path $userData 'Local State'
    if (Test-Path -LiteralPath $statePath) {
        try {
            $state = Get-Content -Raw -LiteralPath $statePath | ConvertFrom-Json
            $profileName = [string]$state.profile.last_used
            if ($profileName -and (Test-Path -LiteralPath (Join-Path $userData $profileName))) { return $profileName }
        } catch { }
    }
    return 'Default'
}

function Get-LatestSheetDownload {
    param([datetime]$StartedAt)
    $downloads = Join-Path $env:USERPROFILE 'Downloads'
    $partial = Get-ChildItem -LiteralPath $downloads -File -Filter 'FrontDesk BBS 2026*.crdownload' -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -ge $StartedAt.AddSeconds(-3) }
    if ($partial) { return $null }
    return Get-ChildItem -LiteralPath $downloads -File -Filter 'FrontDesk BBS 2026*.xlsx' -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -ge $StartedAt.AddSeconds(-3) } |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1
}

function Download-CurrentGoogleSheet {
    param()
    $url = 'https://docs.google.com/spreadsheets/d/11q2wZVRG4ZFgNewiLKo8J7D_3FV3FZVKMuBhEJGkIM0/export?format=xlsx'
    $chrome = Find-ChromePath
    $profile = Get-ChromeProfileDirectory
    $started = Get-Date
    Start-Process -FilePath $chrome -ArgumentList @("--profile-directory=`"$profile`"", $url) | Out-Null
    $deadline = (Get-Date).AddMinutes(2)
    do {
        Set-ProgressText 'Downloading the latest FrontDesk BBS Sheet in Chrome...'
        $download = Get-LatestSheetDownload $started
        if ($download) { return $download.FullName }
        Start-Sleep -Seconds 1
    } while ((Get-Date) -lt $deadline)
    throw 'The Google Sheet export did not finish within two minutes. Check Chrome, then run the shortcut again.'
}

function New-SheetXmlBytes {
    param([System.Xml.XmlDocument]$Document)
    $stream = New-Object System.IO.MemoryStream
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.Indent = $false
    $settings.OmitXmlDeclaration = $false
    $writer = [System.Xml.XmlWriter]::Create($stream, $settings)
    try {
        $Document.Save($writer)
        $writer.Flush()
        return ,$stream.ToArray()
    } finally {
        $writer.Dispose()
        $stream.Dispose()
    }
}

function Set-InlineStringCell {
    param($Cell, [string]$Value, [System.Xml.XmlDocument]$Document)
    $ns = $script:NsMain
    $Cell.SetAttribute('t', 'inlineStr')
    $is = $Document.CreateElement('is', $ns)
    $text = $Document.CreateElement('t', $ns)
    $space = $Document.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace')
    $space.Value = 'preserve'
    [void]$text.Attributes.Append($space)
    $text.InnerText = $Value
    [void]$is.AppendChild($text)
    [void]$Cell.AppendChild($is)
}

function Set-NumberCell {
    param($Cell, [string]$Value, [System.Xml.XmlDocument]$Document)
    if ($Cell.HasAttribute('t')) { $Cell.RemoveAttribute('t') }
    $v = $Document.CreateElement('v', $script:NsMain)
    $v.InnerText = $Value
    [void]$Cell.AppendChild($v)
}

function Write-LedgerData {
    param([string]$WorkbookPath, [datetime]$ImportDate, $Data)
    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "The ledger workbook was not found: $WorkbookPath" }
    $folder = Split-Path -Parent $WorkbookPath
    $fileName = Split-Path -Leaf $WorkbookPath
    $lockFile = Join-Path $folder ('~$' + $fileName)
    if (Test-Path -LiteralPath $lockFile) { throw 'The Daily Ledger workbook is open. Close it in Excel, then double-click the shortcut again.' }

    $tempPath = Join-Path $folder ('.' + $fileName + '.' + [guid]::NewGuid().ToString('N') + '.tmp')
    $inputArchive = $null
    $outputArchive = $null
    try {
        $inputArchive = [System.IO.Compression.ZipFile]::OpenRead($WorkbookPath)
        $sheetMap = Get-WorkbookSheetMap $inputArchive
        $firstSheetName = @($sheetMap.Keys)[0]
        if ($firstSheetName -ne 'Daily Ledger') { throw "The first worksheet is '$firstSheetName', not 'Daily Ledger'. No changes were made." }
        $sheetPart = $sheetMap[$firstSheetName]
        if (-not $sheetPart -or -not $inputArchive.GetEntry($sheetPart)) { throw 'The first ledger worksheet could not be found.' }
        if (-not $inputArchive.GetEntry('xl/vbaProject.bin')) { throw 'The ledger is not the expected macro-enabled workbook; no changes were made.' }

        $sheetText = Read-ZipEntryText $inputArchive $sheetPart
        $sheetXml = New-Object System.Xml.XmlDocument
        $sheetXml.PreserveWhitespace = $true
        $sheetXml.LoadXml($sheetText)
        $ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
        $ns.AddNamespace('m', $script:NsMain)
        $cells = @{}
        for ($rowNo = 7; $rowNo -le 56; $rowNo++) {
            $row = $sheetXml.SelectSingleNode("/m:worksheet/m:sheetData/m:row[@r='$rowNo']", $ns)
            if (-not $row) { throw "The first sheet is missing entry row $rowNo; layout changed, so no changes were made." }
            foreach ($col in @('A','B','C','D','E','F','G')) {
                $reference = "$col$rowNo"
                $cell = $row.SelectSingleNode("./m:c[@r='$reference']", $ns)
                if (-not $cell) { throw "The first sheet is missing cell $reference; layout changed, so no changes were made." }
                if ($cell.SelectSingleNode('./m:f', $ns)) { throw "Cell $reference contains a formula. The entry layout changed, so no changes were made." }
                $cells[$reference] = $cell
            }
        }

        foreach ($reference in $cells.Keys) {
            $cell = $cells[$reference]
            foreach ($child in @($cell.ChildNodes)) {
                if ($child.LocalName -in @('f','v','is')) { [void]$cell.RemoveChild($child) }
            }
            if ($cell.HasAttribute('t')) { $cell.RemoveAttribute('t') }
        }

        $rowNo = 7
        foreach ($record in $Data.Records) {
            $values = @{
                "A$rowNo" = [pscustomobject]@{ Kind = 'Number'; Value = ([decimal]$record.Time).ToString('0.################', [Globalization.CultureInfo]::InvariantCulture) }
                "B$rowNo" = [pscustomobject]@{ Kind = 'Text'; Value = [string]$record.Particulars }
                "G$rowNo" = [pscustomobject]@{ Kind = 'Text'; Value = [string]$record.Attendee }
            }
            if ([decimal]$record.Cash -gt 0) { $values["C$rowNo"] = [pscustomobject]@{ Kind = 'Number'; Value = ([decimal]$record.Cash).ToString('0.################', [Globalization.CultureInfo]::InvariantCulture) } }
            if ([decimal]$record.Card -gt 0) { $values["D$rowNo"] = [pscustomobject]@{ Kind = 'Number'; Value = ([decimal]$record.Card).ToString('0.################', [Globalization.CultureInfo]::InvariantCulture) } }
            if ([decimal]$record.UPI -gt 0) { $values["E$rowNo"] = [pscustomobject]@{ Kind = 'Number'; Value = ([decimal]$record.UPI).ToString('0.################', [Globalization.CultureInfo]::InvariantCulture) } }
            foreach ($reference in $values.Keys) {
                $value = $values[$reference]
                if ($value.Kind -eq 'Text') { Set-InlineStringCell $cells[$reference] $value.Value $sheetXml }
                else { Set-NumberCell $cells[$reference] $value.Value $sheetXml }
            }
            $rowNo++
        }

        $sheetBytes = New-SheetXmlBytes $sheetXml
        $outputArchive = [System.IO.Compression.ZipFile]::Open($tempPath, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($entry in $inputArchive.Entries) {
            $outEntry = $outputArchive.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
            $destStream = $outEntry.Open()
            try {
                if ($entry.FullName -eq $sheetPart) {
                    $destStream.Write($sheetBytes, 0, $sheetBytes.Length)
                } else {
                    $sourceStream = $entry.Open()
                    try { $sourceStream.CopyTo($destStream) } finally { $sourceStream.Dispose() }
                }
            } finally { $destStream.Dispose() }
        }
        $outputArchive.Dispose(); $outputArchive = $null
        $inputArchive.Dispose(); $inputArchive = $null

        $checkArchive = [System.IO.Compression.ZipFile]::OpenRead($tempPath)
        try {
            if (-not $checkArchive.GetEntry($sheetPart) -or -not $checkArchive.GetEntry('xl/vbaProject.bin')) {
                throw 'The updated workbook did not pass its structure check; the original file was left unchanged.'
            }
            $updatedText = Read-ZipEntryText $checkArchive $sheetPart
            $updatedXml = New-Object System.Xml.XmlDocument
            $updatedXml.LoadXml($updatedText)
            $updatedNs = New-Object System.Xml.XmlNamespaceManager($updatedXml.NameTable)
            $updatedNs.AddNamespace('m', $script:NsMain)
            for ($i = 0; $i -lt $Data.Records.Count; $i++) {
                $checkRow = 7 + $i
                foreach ($col in @('A','B','G')) {
                    $ref = "$col$checkRow"
                    if (-not $updatedXml.SelectSingleNode("/m:worksheet/m:sheetData/m:row/m:c[@r='$ref']", $updatedNs)) {
                        throw "The updated workbook is missing $ref; the original file was left unchanged."
                    }
                }
            }
        } finally { $checkArchive.Dispose() }

        if (Test-Path -LiteralPath $lockFile) { throw 'The Daily Ledger workbook became open during the import. The original file was left unchanged.' }
        $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
        $backupPath = Join-Path $folder ([System.IO.Path]::GetFileNameWithoutExtension($fileName) + '.backup_' + $stamp + '.xlsm')
        if (Test-Path -LiteralPath $backupPath) {
            $backupPath = Join-Path $folder ([System.IO.Path]::GetFileNameWithoutExtension($fileName) + '.backup_' + $stamp + '_' + [guid]::NewGuid().ToString('N').Substring(0,8) + '.xlsm')
        }
        [System.IO.File]::Copy($WorkbookPath, $backupPath, $false)
        try { Move-Item -LiteralPath $tempPath -Destination $WorkbookPath -Force }
        catch { throw "Could not safely replace the ledger. The original remains in place and the backup is at $backupPath. Details: $($_.Exception.Message)" }
        return $backupPath
    } finally {
        if ($outputArchive) { $outputArchive.Dispose() }
        if ($inputArchive) { $inputArchive.Dispose() }
        if (Test-Path -LiteralPath $tempPath) { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
    }
}

function Get-FormattedSummaryText {
    param([datetime]$ImportDate, $Data)
    $summary = New-ImportSummary $ImportDate $Data
    return "Date: $($ImportDate.ToString('dd MMM yyyy'))`r`nSource tab: $($Data.Tab)`r`nPaid entries: $($summary.Count)`r`nCash in: INR $(Format-Amount $summary.Cash)`r`nCard in: INR $(Format-Amount $summary.Card)`r`nUPI/Bank in: INR $(Format-Amount $summary.UPI)`r`nTotal: INR $(Format-Amount $summary.Total)"
}

$temporarySource = $null
try {
    $importDate = Select-ImportDate
    if ($null -eq $importDate) { exit 0 }
    if (-not (Test-Path -LiteralPath $TargetPath -PathType Leaf)) { throw "The ledger workbook was not found: $TargetPath" }
    if ($TestWrite) {
        $scriptRoot = [System.IO.Path]::GetFullPath($PSScriptRoot).TrimEnd('\') + '\'
        $testTarget = [System.IO.Path]::GetFullPath($TargetPath)
        $testName = [System.IO.Path]::GetFileName($testTarget)
        $productionPath = [System.IO.Path]::GetFullPath('C:\Users\user\Documents\Office\Reports\Daily_Ledger\Daily_Ledger_With_Button.xlsm')
        if (-not $NoGui -or -not $testTarget.StartsWith($scriptRoot, [StringComparison]::OrdinalIgnoreCase) -or
            $testTarget.Equals($productionPath, [StringComparison]::OrdinalIgnoreCase) -or $testName -notmatch '^test[-_]') {
            throw 'TestWrite is restricted to a test-*.xlsm workbook copy beside this script and requires NoGui.'
        }
    }

    if (-not $PreviewOnly -and -not $NoGui) { New-ProgressWindow 'Getting the latest Google Sheet data...' }
    if ($SourceFile) {
        $sourcePath = $SourceFile
    } else {
        $sourcePath = Download-CurrentGoogleSheet
        $temporarySource = Join-Path $env:TEMP ('DailyLedgerSource_' + [guid]::NewGuid().ToString('N') + '.xlsx')
        Move-Item -LiteralPath $sourcePath -Destination $temporarySource
        $sourcePath = $temporarySource
    }
    if (-not (Test-Path -LiteralPath $sourcePath -PathType Leaf)) { throw 'The downloaded source workbook could not be found.' }
    Set-ProgressText 'Reading the selected date and checking payment rows...'

    $data = Get-SourceRecords $sourcePath $importDate
    $summary = New-ImportSummary $importDate $data
    if ($PreviewOnly) {
        $previewRecords = New-Object 'System.Collections.Generic.List[object]'
        foreach ($entry in $data.Records) {
            [void]$previewRecords.Add([pscustomobject]@{ Row=$entry.SourceRow; Particulars=$entry.Particulars; Mode=$entry.Category; Amount=$entry.Amount; Time=$entry.Time; Attendee=$entry.Attendee })
        }
        [pscustomobject]@{
            Date = $summary.Date; Sheet = $summary.Sheet; Count = $summary.Count
            Cash = $summary.Cash; Card = $summary.Card; UPI = $summary.UPI; Total = $summary.Total
            Records = $previewRecords.ToArray()
            Unresolved = $data.Unresolved.ToArray()
        } | ConvertTo-Json -Depth 5
        exit 0
    }
    Close-ProgressWindow

    if ($data.Unresolved.Count -gt 0) {
        $items = @($data.Unresolved | Select-Object -First 12 | ForEach-Object { "Row $($_.Row): $($_.Reason)" })
        $more = if ($data.Unresolved.Count -gt 12) { "`r`n...and $($data.Unresolved.Count - 12) more." } else { '' }
        Show-Message ("No workbook changes were made. Please correct these paid rows in the Google Sheet, then run again:`r`n`r`n" + ($items -join "`r`n") + $more) 'Rows need review' 'Warning'
        exit 0
    }
    if ($data.Records.Count -eq 0) {
        Show-Message "No paid entries were found for $($importDate.ToString('dd MMM yyyy')). The ledger was left unchanged." 'No entries found' 'Information'
        exit 0
    }

    if (-not $TestWrite) {
        $confirmText = (Get-FormattedSummaryText $importDate $data) + "`r`n`r`nImport these rows into the first sheet? This replaces its existing entry rows A7:G56. A backup will be saved beside the workbook."
        $choice = [System.Windows.Forms.MessageBox]::Show($confirmText, 'Confirm daily import', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question, [System.Windows.Forms.MessageBoxDefaultButton]::Button2)
        if ($choice -ne [System.Windows.Forms.DialogResult]::Yes) { exit 0 }
    }

    if (-not $NoGui) { New-ProgressWindow 'Updating the first sheet and saving a backup...' }
    $backup = Write-LedgerData $TargetPath $importDate $data
    Close-ProgressWindow
    if ($TestWrite) {
        Write-Output ("TEST WRITE COMPLETE; entries=" + $data.Records.Count + "; backup=" + $backup)
    } else {
        Show-Message ("Imported $($data.Records.Count) paid entries for $($importDate.ToString('dd MMM yyyy')).`r`n`r`nBackup: $backup`r`n`r`nOpen the Daily Ledger workbook in Excel to review the entries and do your calculations.") 'Import complete' 'Information'
    }
} catch {
    Close-ProgressWindow
    $message = $_.Exception.Message
    if ($PreviewOnly -or $NoGui) { Write-Output $_.Exception.ToString(); Write-Output $_.ScriptStackTrace; exit 1 }
    Show-Message $message 'Daily Ledger import stopped' 'Error'
    exit 1
} finally {
    Close-ProgressWindow
    if ($temporarySource -and (Test-Path -LiteralPath $temporarySource)) {
        Remove-Item -LiteralPath $temporarySource -Force -ErrorAction SilentlyContinue
    }
}
