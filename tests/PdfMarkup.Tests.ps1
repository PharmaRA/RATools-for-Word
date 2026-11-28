#requires -version 5.1
param(
    [Parameter(Mandatory)][string]$PackagePath,
    [string]$EvidencePath
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $repo 'scripts\RATools.Build.psm1') -Force
if (-not $EvidencePath) { $EvidencePath = Join-Path $repo '.artifacts\pdf-markup' }
[void][IO.Directory]::CreateDirectory($EvidencePath)
$work = Join-Path $EvidencePath ('fixtures-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
$results = [Collections.Generic.List[string]]::new()
$word = $null
$hostDoc = $null
$fixture = $null
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[void][Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
[void][Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
[void][Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
[void][Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType=WindowsRuntime]
$asyncMethod = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetGenericArguments().Count -eq 1 -and $_.GetParameters().Count -eq 1
} | Select-Object -First 1
$actionMethod = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1
} | Select-Object -First 1
function Await-Result($Operation, [Type]$Type) {
    $task = $asyncMethod.MakeGenericMethod($Type).Invoke($null, @($Operation))
    if (-not $task.Wait(30000)) { throw 'Windows PDF operation timed out' }
    return $task.Result
}
function Assert-Result([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw ('FAIL ' + $Message) }
    $results.Add('PASS ' + $Message)
    Write-Host ('PASS ' + $Message)
}
function Run-Probe([string]$Name, [object[]]$Arguments = @()) {
    $hostDoc.Activate()
    return $word.GetType().InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $word, (@($Name) + $Arguments))
}
function Render-Pdf([string]$Path, [string]$ImageName) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    Assert-Result ([Text.Encoding]::ASCII.GetString($bytes, 0, 5) -eq '%PDF-') ('valid PDF: ' + $ImageName)
    $file = Await-Result ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    $pdf = Await-Result ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $page = $pdf.GetPage(0)
    $stream = [Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
    $reader = $null
    try {
        $options = [Windows.Data.Pdf.PdfPageRenderOptions]::new()
        $options.DestinationWidth = 1100
        $task = $actionMethod.Invoke($null, @($page.RenderToStreamAsync($stream, $options)))
        if (-not $task.Wait(30000)) { throw 'PDF rendering timed out' }
        $reader = [Windows.Storage.Streams.DataReader]::new($stream.GetInputStreamAt(0))
        [void](Await-Result ($reader.LoadAsync([uint32]$stream.Size)) ([uint32]))
        $pixels = New-Object byte[] ([int]$stream.Size)
        $reader.ReadBytes($pixels)
        $imagePath = Join-Path $EvidencePath $ImageName
        [IO.File]::WriteAllBytes($imagePath, $pixels)
        return (Get-FileHash -LiteralPath $imagePath).Hash
    }
    finally {
        if ($reader) { $reader.Dispose() }
        $stream.Dispose()
        $page.Dispose()
    }
}
try {
    $word = Start-RAToolsWordSession
    $hostDoc = $word.Documents.Open([IO.Path]::GetFullPath($PackagePath), $false, $true, $false)
    foreach ($entry in @(
        @{ Name = 'frmBatchMode'; Path = 'userforms\frmBatchMode.frm' },
        @{ Name = 'Macro_BatchConvertWordToPDF'; Path = 'modules\Macro_BatchConvertWordToPDF.bas' }
    )) {
        $module = $hostDoc.VBProject.VBComponents.Item($entry.Name).CodeModule
        $actual = $module.Lines(1, $module.CountOfLines).Trim()
        $source = [IO.File]::ReadAllText((Join-Path $repo $entry.Path), [Text.Encoding]::GetEncoding(936))
        $expected = $source.Substring($source.IndexOf('Option Explicit')).Trim()
        Assert-Result ([string]::Equals($actual, $expected, [StringComparison]::OrdinalIgnoreCase)) ('packaged source: ' + $entry.Name)
        $literals = '"(?:[^"]|"")*"'
        Assert-Result (([regex]::Matches($actual, $literals).Value -join "`n") -ceq ([regex]::Matches($expected, $literals).Value -join "`n")) ('packaged string literals: ' + $entry.Name)
    }
    $formCode = $hostDoc.VBProject.VBComponents.Item('frmBatchMode').CodeModule
    $formCode.AddFromString(@'
Public Sub ProbeSelectPdfMode(ByVal mode As Long)
    SelectMode mode
End Sub
'@)
    $code = $hostDoc.VBProject.VBComponents.Item('Macro_BatchConvertWordToPDF').CodeModule
    $code.AddFromString(@'
Public Function PdfMarkupExportProbe(ByVal target As Document, ByVal mode As Long, ByVal markup As Boolean, ByVal batch As Boolean) As String
    Dim session As ConvertSession
    Set session.fso = CreateObject("Scripting.FileSystemObject")
    session.updateType = mode
    session.includeRevisionMarks = markup
    session.totalFileCount = 1
    If batch Then
        ConvertOneFile session, target.FullName
    Else
        target.Activate
        ConvertActiveDocument session
    End If
    If session.successCount <> 1 Or session.failCount <> 0 Then Err.Raise vbObjectError + 2901, , "PDF markup probe failed"
    PdfMarkupExportProbe = session.lastOutputPath
End Function
Public Function PdfMarkupClosedFileProbe(ByVal path As String, ByVal markup As Boolean) As String
    Dim session As ConvertSession
    Set session.fso = CreateObject("Scripting.FileSystemObject")
    session.updateType = 1
    session.includeRevisionMarks = markup
    session.totalFileCount = 1
    ConvertOneFile session, path
    If session.successCount <> 1 Or session.failCount <> 0 Then Err.Raise vbObjectError + 2902, , "Closed file probe failed"
    PdfMarkupClosedFileProbe = session.reportRows(1)(4)
End Function
'@)
    $probe = $hostDoc.VBProject.VBComponents.Add(1)
    $probe.Name = 'PdfMarkupDialogProbe'
    $probe.CodeModule.AddFromString(@'
Option Explicit
Public Function PdfDialogProbe(ByVal mode As Long, ByVal markup As Boolean, ByVal cancel As Boolean) As String
    Dim dlg As Object
    Set dlg = VBA.UserForms.Add("frmBatchMode")
    dlg.InitPdfOptions "PDF Markup Verification"
    If dlg.Controls("chkIncludeMarkup").Value Then Err.Raise 5, , "Markup must default to off"
    dlg.ProbeSelectPdfMode mode
    dlg.Controls("chkIncludeMarkup").Value = markup
    If cancel Then
        dlg.OnFlatButtonClick "cancel"
    Else
        dlg.OnFlatButtonClick "ok"
    End If
    PdfDialogProbe = dlg.SelectedMode & "|" & CStr(dlg.IncludeRevisionMarks)
    Unload dlg
End Function
Public Function BatchRangeDialogProbe() As Boolean
    Dim dlg As Object
    Set dlg = VBA.UserForms.Add("frmBatchMode")
    dlg.InitDialog "Range Verification"
    BatchRangeDialogProbe = (Not dlg.Controls("chkIncludeMarkup").Visible And dlg.Height = 264)
    Unload dlg
End Function
'@)
    foreach ($mode in 1..3) {
        foreach ($marked in @($false, $true)) {
            $expected = ([string]$mode) + '|' + ([string]$marked)
            Assert-Result ((Run-Probe 'PdfDialogProbe' @($mode, $marked, $false)) -eq $expected) "dialog mode $mode independent markup=$marked"
        }
    }
    Assert-Result ((Run-Probe 'PdfDialogProbe' @(2, $true, $true)) -eq '|False') 'cancel returns no selection and no markup'
    Assert-Result ([bool](Run-Probe 'BatchRangeDialogProbe')) 'first range dialog retains original height and hides markup option'

    Write-Output 'Creating tracked fixture'
    $fixture = $word.Documents.Add()
    $fixture.Content.Text = "PDF MARKUP TEST`rBefore REMOVEDTOKEN after.`r"
    $fixture.TrackRevisions = $true
    Write-Output 'Creating deletion revision'
    $removeStart = $fixture.Content.Text.IndexOf('REMOVEDTOKEN')
    $removal = $fixture.Range($removeStart, $removeStart + 'REMOVEDTOKEN'.Length)
    $removal.Text = ''
    Write-Output 'Creating insertion revision'
    $position = $fixture.Content.End - 1
    $fixture.Range($position, $position).InsertAfter("`rINSERTEDTOKEN")
    Write-Output 'Creating test comment'
    $comment = $fixture.Comments.Add($fixture.Range(0, 3), 'COMMENTTOKEN')
    $comment.Author = 'RATools Test'
    $comment.Initial = 'RT'
    $fixture.TrackRevisions = $true
    $fixturePath = Join-Path $work 'TrackedSource.docx'
    Write-Output 'Saving tracked fixture'
    $fixture.SaveAs2([string]$fixturePath, 12)
    $fixture.Close(0)
    $fixture = $null
    $sourceHash = (Get-FileHash -LiteralPath $fixturePath).Hash
    $fixture = $word.Documents.Open([string]$fixturePath, $false, $false, $false)
    $revisionCount = $fixture.Revisions.Count
    $bodyText = $fixture.Content.Text
    Assert-Result ($revisionCount -ge 2) 'fixture contains insertion and deletion revisions'
    foreach ($mode in 1..3) {
        $imageHashes = @()
        foreach ($marked in @($false, $true)) {
            $fixture.Activate()
            $fixture.ActiveWindow.View.ShowRevisionsAndComments = $true
            $fixture.ActiveWindow.View.ShowInsertionsAndDeletions = $true
            $fixture.ActiveWindow.View.ShowComments = $true
            $fixture.ActiveWindow.View.RevisionsView = 0
            $path = [string](Run-Probe 'PdfMarkupExportProbe' @($fixture, $mode, $marked, $false))
            Assert-Result (Test-Path -LiteralPath $path) "actual PDF created: mode=$mode markup=$marked"
            Assert-Result ($fixture.Revisions.Count -eq $revisionCount -and $fixture.Comments.Count -eq 1 -and $fixture.TrackRevisions -and $fixture.Content.Text -ceq $bodyText) "source revisions preserved: mode=$mode markup=$marked"
            $imageHashes += Render-Pdf $path "mode-$mode-markup-$marked.png"
        }
        Assert-Result ($imageHashes[0] -ne $imageHashes[1]) "markup changes rendered PDF page: mode=$mode"
    }
    $fixture.Activate()
    $fixture.ActiveWindow.View.ShowRevisionsAndComments = $false
    $viewBefore = $fixture.ActiveWindow.View.ShowRevisionsAndComments
    $hiddenPath = [string](Run-Probe 'PdfMarkupExportProbe' @($fixture, 1, $true, $true))
    [void](Render-Pdf $hiddenPath 'hidden-view-markup.png')
    Assert-Result ($fixture.ActiveWindow.View.ShowRevisionsAndComments -eq $viewBefore) 'export restores user markup display setting'
    $fixture.Close(0)
    $fixture = $null
    $countBefore = $word.Documents.Count
    $closedPath = [string](Run-Probe 'PdfMarkupClosedFileProbe' @([string]$fixturePath, $true))
    Assert-Result ($word.Documents.Count -eq $countBefore) 'batch closes only its own source document'
    [void](Render-Pdf $closedPath 'closed-source-markup.png')
    Assert-Result ((Get-FileHash -LiteralPath $fixturePath).Hash -eq $sourceHash) 'source file bytes unchanged after all exports'
    $results.Add('RESULT=' + $results.Count + ' PASS, 0 FAIL')
    $results.Add('PACKAGE=' + [IO.Path]::GetFullPath($PackagePath))
    $results.Add('SHA256=' + (Get-FileHash -LiteralPath $PackagePath).Hash)
}
catch {
    $results.Add('FAIL ' + $_.Exception.Message)
    throw
}
finally {
    $results | Set-Content -LiteralPath (Join-Path $EvidencePath 'markup-tests.log') -Encoding UTF8
    if ($null -ne $word) {
        try {
            for ($i = $word.Documents.Count; $i -ge 1; $i--) {
                try { $word.Documents.Item($i).Close(0) } catch {}
            }
        } catch {}
    }
    Stop-RAToolsWordSession -Word $word
    Move-RAToolsToRecycleBin -Path $work -SafeRoot $EvidencePath
}
