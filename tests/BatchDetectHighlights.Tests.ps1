$ErrorActionPreference = "Stop"

Import-Module (Join-Path $PSScriptRoot "..\scripts\RATools.Build.psm1") -Force

$repoRoot = Resolve-Path (Join-Path $PSScriptRoot "..")
$modulePath = Join-Path $repoRoot "modules\Macro_BatchDetectHighlights.bas"

function Assert-Equal {
    param($Expected, $Actual, [string]$Message)

    if ($Expected -ne $Actual) {
        throw "$Message Expected <$Expected>, got <$Actual>."
    }
}

$word = $null
$doc = $null
$fixture = $null
$report = $null
$fixtureRoot = Join-Path $repoRoot ('backups\highlight-report-tests-' + [guid]::NewGuid().ToString('N'))

try {
    $word = Start-RAToolsWordSession


    $doc = $word.Documents.Add()
    foreach ($name in @('Core_Files','Core_Session','Core_UI')) {
        [void]$doc.VBProject.VBComponents.Import((Join-Path $repoRoot "modules\$name.bas"))
    }
    $component = $doc.VBProject.VBComponents.Import($modulePath)
    $component.CodeModule.AddFromString(@'
Public Sub RAToolsHighlightTestRunner()
    Dim hit As Range
    Dim detectionError As String

    On Error Resume Next
    ThisDocument.Variables("RAToolsHighlightResult").Delete
    ThisDocument.Variables("RAToolsHighlightText").Delete
    ThisDocument.Variables("RAToolsHighlightSummary").Delete
    ThisDocument.Variables("RAToolsHighlightError").Delete
    On Error GoTo 0

    If TryFindFirstHighlight(ThisDocument, hit, detectionError) Then
        ThisDocument.Variables.Add "RAToolsHighlightResult", "True"
        ThisDocument.Variables.Add "RAToolsHighlightText", hit.Text
        ThisDocument.Variables.Add "RAToolsHighlightSummary", GetHighlightSummary(hit)
    Else
        ThisDocument.Variables.Add "RAToolsHighlightResult", "False"
    End If
    ThisDocument.Variables.Add "RAToolsHighlightError", detectionError
End Sub

Public Sub RAToolsHighlightErrorTestRunner()
    Dim hit As Range
    Dim detectionError As String
    Dim missingDocument As Document

    On Error Resume Next
    ThisDocument.Variables("RAToolsHighlightErrorResult").Delete
    ThisDocument.Variables("RAToolsHighlightExpectedError").Delete
    On Error GoTo 0

    ThisDocument.Variables.Add "RAToolsHighlightErrorResult", _
        CStr(TryFindFirstHighlight(missingDocument, hit, detectionError))
    ThisDocument.Variables.Add "RAToolsHighlightExpectedError", detectionError
End Sub

Public Function HighlightReportRowProbe() As String
    HighlightReportRowProbe = Join(InspectHighlightFile(ThisDocument.Variables("HighlightSource").Value), vbTab)
End Function

Public Function HighlightWordReportProbe() As String
    Dim reportRows As New Collection
    reportRows.Add InspectHighlightFile(ThisDocument.Variables("HighlightSource").Value)
    ShowHighlightWordReport reportRows
    HighlightWordReportProbe = ActiveDocument.Name
End Function
'@)

    function Invoke-HighlightCheck {
        function Get-DocumentVariableValue {
            param([string]$Name)

            try {
                return $doc.Variables.Item($Name).Value
            }
            catch {
                return ""
            }
        }

        $null = $word.Run("RAToolsHighlightTestRunner")
        return [pscustomobject]@{
            Found = [bool]::Parse($doc.Variables.Item("RAToolsHighlightResult").Value)
            Text = Get-DocumentVariableValue "RAToolsHighlightText"
            Summary = Get-DocumentVariableValue "RAToolsHighlightSummary"
            Error = [string]$doc.Variables.Item("RAToolsHighlightError").Value
        }
    }

    $doc.Range().Text = "plain text"
    $doc.Range().Font.Hidden = 0
    $doc.Range().HighlightColorIndex = 0
    Assert-Equal $false (Invoke-HighlightCheck).Found "Plain text should not match."

    $doc.Range().Text = "plain text"
    $doc.Range().Font.Hidden = 0
    $doc.Range().HighlightColorIndex = 0
    $doc.Range($doc.Content.End - 1, $doc.Content.End).HighlightColorIndex = 7
    Assert-Equal $false (Invoke-HighlightCheck).Found "Highlighted paragraph mark should not match."

    $doc.Range().Text = "a`t b"
    $doc.Range().Font.Hidden = 0
    $doc.Range().HighlightColorIndex = 0
    $doc.Range(1, 3).HighlightColorIndex = 7
    Assert-Equal $false (Invoke-HighlightCheck).Found "Highlighted whitespace should not match."

    $doc.Range().Text = "shown hidden"
    $doc.Range().Font.Hidden = 0
    $doc.Range().HighlightColorIndex = 0
    $doc.Range(6, 12).Font.Hidden = -1
    $doc.Range(6, 12).HighlightColorIndex = 7
    Assert-Equal $false (Invoke-HighlightCheck).Found "Highlighted hidden text should not match."

    $doc.Range().Text = " visible"
    $doc.Range().Font.Hidden = 0
    $doc.Range().HighlightColorIndex = 0
    $doc.Range(0, 1).HighlightColorIndex = 7
    $doc.Range(1, 8).HighlightColorIndex = 7
    $result = Invoke-HighlightCheck
    Assert-Equal $true $result.Found "Visible highlight after an ignored match should be found."
    Assert-Equal "visible" $result.Text "The visible highlighted run should be returned."
    $expectedSummary = "$([char]0x6B63)$([char]0x6587)$([char]0xFF1A)visible"
    Assert-Equal $expectedSummary $result.Summary "The report summary should identify body text."
    Assert-Equal "" $result.Error "Successful detection should not report an error."

    $doc.Range().Text = "plain body"
    $doc.Range().Font.Hidden = 0
    $doc.Range().HighlightColorIndex = 0
    $footnote = $doc.Footnotes.Add($doc.Range(1, 1), "", "footnote hit")
    $footnote.Range.HighlightColorIndex = 7
    $result = Invoke-HighlightCheck
    Assert-Equal $true $result.Found "Visible footnote highlight should be found."
    Assert-Equal "footnote" $result.Text "The first visible footnote highlight run should be returned."
    $expectedSummary = "$([char]0x811A)$([char]0x6CE8)$([char]0xFF1A)footnote"
    Assert-Equal $expectedSummary $result.Summary "The report summary should identify a footnote."

    $null = $word.Run("RAToolsHighlightErrorTestRunner")
    $errorResult = [bool]::Parse($doc.Variables.Item("RAToolsHighlightErrorResult").Value)
    $expectedError = [string]$doc.Variables.Item("RAToolsHighlightExpectedError").Value
    Assert-Equal $false $errorResult "Detection errors must not return a stale true result."
    if ([string]::IsNullOrWhiteSpace($expectedError)) {
        throw "Detection errors should provide an error message."
    }

    $null = New-Item -ItemType Directory -Path $fixtureRoot
    $filePath = Join-Path $fixtureRoot 'source.docx'
    $fixture = $word.Documents.Add()
    $fixture.Content.Text = 'highlighted'
    $fixture.SaveAs2($filePath, 12)
    $null = $doc.Variables.Add('HighlightSource', $filePath)
    $doc.Activate()
    $row = ([string]$word.Run('HighlightReportRowProbe')) -split "`t"
    Assert-Equal '无' $row[1] 'A readable clear document must have its own status.'
    $fixture.Range(0, 11).HighlightColorIndex = 7
    $row = ([string]$word.Run('HighlightReportRowProbe')) -split "`t"
    Assert-Equal 4 $row.Count 'The report must provide four fields.'
    Assert-Equal 'source.docx' $row[0] 'The report must include the file name.'
    Assert-Equal '包含高亮' $row[1] 'The report must include unsaved highlights in an open document.'
    Assert-Equal '正文：highlighted' $row[2] 'The report must retain the first hit and its story.'
    Assert-Equal $filePath $row[3] 'The report must retain the full path.'
    Assert-Equal $false $fixture.Saved 'Inspection must preserve pending edits.'
    $report = $word.Documents.Item([string]$word.Run('HighlightWordReportProbe'))
    Assert-Equal $true ($report.Tables.Item(1).Cell(2,4).Range.Fields.Item(1).Code.Text.Contains('JumpToHighlightFromReport')) 'Word report must keep its jump button.'
    $doc.Activate()
    $doc.Variables.Item('HighlightSource').Value = Join-Path $fixtureRoot 'missing.docx'
    $row = ([string]$word.Run('HighlightReportRowProbe')) -split "`t"
    Assert-Equal '无法打开文件' $row[1] 'A missing file must have its own filter value.'
    Assert-Equal $false ([string]::IsNullOrWhiteSpace($row[2])) 'A missing file must have a reason.'

    Write-Host "PASS BatchDetectHighlights.Tests"
}
finally {
    if ($null -ne $report) { $report.Close(0) }
    if ($null -ne $fixture) { $fixture.Close(0) }
    if ($null -ne $doc) {
        $doc.Close($false) | Out-Null
    }
    Stop-RAToolsWordSession -Word $word
    if (Test-Path -LiteralPath $fixtureRoot) { Move-RAToolsToRecycleBin -Path $fixtureRoot -SafeRoot $repoRoot }
}
