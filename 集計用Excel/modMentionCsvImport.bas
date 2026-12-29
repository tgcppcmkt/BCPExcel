Attribute VB_Name = "modMentionCsvImport"
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal pathPtr As LongPtr, ByVal accessMask As Long, _
    ByVal sharing As Long, ByVal security As LongPtr, ByVal creation As Long, ByVal flags As Long, ByVal hTemplate As LongPtr) As LongPtr
Private Declare PtrSafe Function GetFileTime Lib "kernel32" (ByVal h As LongPtr, ByRef created As Currency, _
    ByRef accessed As Currency, ByRef written As Currency) As Long
Private Declare PtrSafe Sub GetSystemTimeAsFileTime Lib "kernel32" (ByRef utc As Currency)
Private Declare PtrSafe Function SetFileInformationByHandle Lib "kernel32" (ByVal h As LongPtr, ByVal infoClass As Long, _
    ByRef disposition As Byte, ByVal size As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal h As LongPtr) As Long
#Else
Private Declare Function CreateFileW Lib "kernel32" (ByVal pathPtr As Long, ByVal accessMask As Long, _
    ByVal sharing As Long, ByVal security As Long, ByVal creation As Long, ByVal flags As Long, ByVal hTemplate As Long) As Long
Private Declare Function GetFileTime Lib "kernel32" (ByVal h As Long, ByRef created As Currency, _
    ByRef accessed As Currency, ByRef written As Currency) As Long
Private Declare Sub GetSystemTimeAsFileTime Lib "kernel32" (ByRef utc As Currency)
Private Declare Function SetFileInformationByHandle Lib "kernel32" (ByVal h As Long, ByVal infoClass As Long, _
    ByRef disposition As Byte, ByVal size As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal h As Long) As Long
#End If

Private Const INBOX_NAME As String = "書き込み用"
Private Const SUMMARY_SHEET As String = "集計"
Private Const HISTORY_SHEET As String = "取込履歴"
Private Const CSV_COLUMNS As Long = 21
Private Const MAX_REQUESTS As Long = 3
Private Const CSV_QUOTE As String = """"
Private Const IMPORT_ERROR As Long = vbObjectError + 1000
Private Const REPARSE_POINT_ATTRIBUTE As Long = 1024
Private Const IN_PROGRESS As String = "対応中"
Private Const COMPLETED As String = "完了"
Private Const IN_PROGRESS_PREFIX As String = IN_PROGRESS & "_"
Private Const COMPLETED_PREFIX As String = COMPLETED & "_"
' 「|」はWindowsのファイル名に使えないため、履歴内で実ファイル名と区別できる。
Private Const HELD_ID_PREFIX As String = "保留ID|"

Private Const CSV_HEADERS As String = _
    "送信日時|拠点|依頼者|依頼No.|組織|CA名|出社状況|" & _
    "代理CA1|代理CA2|代理CA3|代理CA4|代理CA5|代理CA6|代理CA7|代理CA8|" & _
    "オプション|メールメモ|処理日時|期日または面接日程|タイプ|RequestID"

Public Sub ImportMentionRequests()
    Dim book As Workbook
    Dim summary As Worksheet, history As Worksheet
    Dim files As Object, candidate As Object, archiveDays As Object
    Dim newNames As New Collection, requestFiles As Object, heldFiles As Object, heldIds As Object
    Dim requests As New Collection, fileRequests As Collection
    Dim statusNames As New Collection, completedNames As New Collection
    Dim requestRows As Object, statusIds As Object, oldStatuses As Object
    Dim fileName As Variant
    Dim fields As Variant, currentStatus As Variant, requestId As String, row As Long
    Dim isCompleted As Boolean
    Dim statusCell As Range, ownerCell As Range, noteCell As Range
    Dim inbox As String, logPath As String, importDay As String
    Dim dataTarget As Range, historyTarget As Range
    Dim oldEvents As Boolean, oldCancelKey As XlEnableCancelKey
    Dim oldScreenUpdating As Boolean
    Dim restoreApplication As Boolean, saved As Boolean
    Dim failure As String

    Set book = ThisWorkbook
    If book.ReadOnly Then Exit Sub
    If Len(book.Path) = 0 Then Exit Sub
    On Error GoTo Failed

    Set files = CreateObject("Scripting.FileSystemObject")
    logPath = files.BuildPath(book.Path, "集計エラー.log")
    inbox = files.BuildPath(book.Path, INBOX_NAME)
    If Not files.FolderExists(inbox) Then
        Err.Raise IMPORT_ERROR, , "フォルダが見つかりません " & inbox
    End If
    importDay = Format$(Date, "yyyymmdd")

    oldEvents = Application.EnableEvents
    oldCancelKey = Application.EnableCancelKey
    oldScreenUpdating = Application.ScreenUpdating
    restoreApplication = True
    Application.EnableEvents = False
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False

    Set summary = PrepareSheet(book, SUMMARY_SHEET, CSV_HEADERS & "|対応状況")
    If Not summary.ProtectContents Then
        With summary.Range("W1")
            If IsEmpty(.Value2) And Not .MergeCells Then .Value2 = "対応者"
        End With
        With summary.Range("X1")
            If IsEmpty(.Value2) And Not .MergeCells Then .Value2 = "備考"
        End With
    End If
    Set history = PrepareSheet(book, HISTORY_SHEET, "CSVファイル名|集計日")
    Set heldIds = CreateObject("Scripting.Dictionary")
    Set archiveDays = ReadHistory(history, heldIds)
    Set requestFiles = CreateObject("Scripting.Dictionary")
    Set heldFiles = CreateObject("Scripting.Dictionary")

    For Each candidate In files.GetFolder(inbox).Files
        If StrComp(files.GetExtensionName(candidate.Name), "csv", vbTextCompare) = 0 Then
            fileName = CStr(candidate.Name)
            If Left$(fileName, Len(IN_PROGRESS_PREFIX)) = IN_PROGRESS_PREFIX Then
                statusNames.Add fileName
            ElseIf Left$(fileName, Len(COMPLETED_PREFIX)) = COMPLETED_PREFIX Then
                completedNames.Add fileName
            Else
                ' 同名でも別依頼の可能性がある。ファイル名の履歴は移動管理にだけ使う。
                Set fileRequests = ReadCsv(CStr(candidate.Path), logPath)
                If Not fileRequests Is Nothing Then
                    requestFiles.Add fileName, fileRequests
                    If Not archiveDays.Exists(fileName) Then
                        newNames.Add fileName
                        archiveDays.Add fileName, importDay
                    End If
                End If
            End If
        End If
    Next candidate

    If requestFiles.Count > 0 Then
        SelectNewRequests summary, requestFiles, requests, heldFiles, heldIds, newNames, logPath
    End If
    If requests.Count > 0 Then
        Set dataTarget = summary.Cells(NextRow(summary.Range("A:V")), 1) _
            .Resize(requests.Count, CSV_COLUMNS)
        dataTarget.Value2 = RequestValues(requests)
    End If

    ' 同じ回の新規依頼にも反映し、完了を対応中より後に処理する。
    For Each fileName In completedNames
        statusNames.Add fileName
    Next fileName
    If statusNames.Count > 0 Then
        If CStr(summary.Range("W1").Value2) <> "対応者" Then Err.Raise IMPORT_ERROR, , "集計シートのW1に「対応者」が必要です。"
        Set requestRows = ReadRequestRows(summary)
        Set statusIds = CreateObject("Scripting.Dictionary")
        Set oldStatuses = CreateObject("Scripting.Dictionary")
        For Each fileName In statusNames
            isCompleted = Left$(fileName, Len(COMPLETED_PREFIX)) = COMPLETED_PREFIX
            fields = ReadStatusCsv(files.BuildPath(inbox, fileName), isCompleted, logPath)
            If IsArray(fields) Then
                requestId = fields(1)
                If archiveDays.Exists(fileName) Then
                    statusIds.Add fileName, requestId
                Else
                    row = 0
                    If requestRows.Exists(requestId) Then row = requestRows(requestId)
                    If row = 0 Then
                        LogProblem logPath, "読込 " & fileName, "RequestIDを一意に照合できません。"
                    Else
                        Set statusCell = summary.Cells(row, CSV_COLUMNS + 1)
                        currentStatus = statusCell.Value2
                        If IsError(currentStatus) Then currentStatus = Empty
                        ' 別名の対応中CSVが後から届いても、完了済みの依頼を戻さない。
                        If isCompleted Or (CStr(currentStatus) <> COMPLETED And CStr(currentStatus) <> "済") Then
                            Set ownerCell = statusCell.Offset(0, 1)
                            RememberStatusCell oldStatuses, statusCell
                            RememberStatusCell oldStatuses, ownerCell
                            ownerCell.Value2 = StatusCellValue(fields(2))
                            If UBound(fields) = 4 Then
                                If Len(fields(4)) > 0 Then
                                    Set noteCell = statusCell.Offset(0, 2)
                                    RememberStatusCell oldStatuses, noteCell
                                    noteCell.Value2 = StatusCellValue(fields(4))
                                End If
                            End If
                            If isCompleted Then
                                statusCell.Value2 = "済"
                            Else
                                statusCell.Value2 = IN_PROGRESS
                            End If
                        End If
                        newNames.Add fileName
                        archiveDays.Add fileName, importDay
                        statusIds.Add fileName, requestId
                    End If
                End If
            End If
        Next fileName
    End If

    ' 集計行、対応状況、CSVの取込履歴を同じ保存で確定する。
    If newNames.Count > 0 Then
        Set historyTarget = history.Cells(NextRow(history.Range("A:B")), 1) _
            .Resize(newNames.Count, 2)
        historyTarget.Value2 = HistoryValues(newNames, importDay)
    End If

    If Not book.Saved Then
        book.Save
        If Not book.Saved Then Err.Raise IMPORT_ERROR, , "上書き保存を確認できません。"
    End If
    saved = True

    For Each fileName In requestFiles.Keys
        MoveCsv files, inbox, CStr(fileName), CStr(archiveDays(fileName)), logPath, "", heldFiles.Exists(fileName)
    Next fileName
    If statusNames.Count > 0 Then
        ArchiveStatusCsvs files, inbox, statusNames, statusIds, archiveDays, logPath
    End If

CleanUp:
    On Error Resume Next
    If restoreApplication Then
        Application.EnableCancelKey = oldCancelKey
        Application.EnableEvents = oldEvents
        Application.ScreenUpdating = oldScreenUpdating
    End If
    Exit Sub

Failed:
    failure = Err.Description
    On Error Resume Next
    If Not saved Then
        If Not oldStatuses Is Nothing Then RestoreStatuses summary, oldStatuses
        If Not dataTarget Is Nothing Then dataTarget.ClearContents
        If Not historyTarget Is Nothing Then historyTarget.ClearContents
    End If
    LogProblem logPath, "集計", failure
    GoTo CleanUp
End Sub

Public Sub SaveDailyLog()
    Dim summary As Worksheet, history As Worksheet, snapshot As Workbook
    Dim files As Object, folderName As Variant
    Dim values As Variant, hasFormula As Variant
    Dim logTime As Date, lastSummaryRow As Long, row As Long, column As Long
    Dim folder As String, logPath As String, tempFolder As String, tempPath As String
    Dim ownsTempFolder As Boolean, logPublished As Boolean, resetSaved As Boolean
    Dim failure As String
    Dim oldEvents As Boolean, oldCancelKey As XlEnableCancelKey
    Dim restoreApplication As Boolean

    On Error GoTo Failed
    If Len(ThisWorkbook.Path) = 0 Then Err.Raise IMPORT_ERROR, , "集計用Excelを保存してください。"
    If ThisWorkbook.ReadOnly Then Err.Raise IMPORT_ERROR, , "書き込み可能な状態で開いてください。"
    Set summary = ThisWorkbook.Worksheets(SUMMARY_SHEET)
    lastSummaryRow = NextRow(summary.Range("A:X")) - 1
    values = summary.Range("A1:X" & lastSummaryRow).Value2
    If Not AllRequestsDone(values) Then
        MsgBox "対応中または未対応の案件があるため、ログ格納できません。", vbExclamation
        Exit Sub
    End If

    Set history = ThisWorkbook.Worksheets(HISTORY_SHEET)
    logTime = Now
    Set files = CreateObject("Scripting.FileSystemObject")
    folder = files.BuildPath(ThisWorkbook.Path, INBOX_NAME)
    If Not files.FolderExists(folder) Then Err.Raise IMPORT_ERROR, , "書き込み用フォルダが見つかりません。"
    EnsureHistoryCanBeCleared files, folder, history
    For Each folderName In Array("OLD", "ログ" & Format$(logTime, "yymmdd"))
        If (files.GetFolder(folder).Attributes And REPARSE_POINT_ATTRIBUTE) <> 0 Then
            Err.Raise IMPORT_ERROR, , "ログの保存先フォルダを確認してください。"
        End If
        folder = files.BuildPath(folder, CStr(folderName))
        If Not files.FolderExists(folder) Then files.CreateFolder folder
    Next folderName
    If (files.GetFolder(folder).Attributes And REPARSE_POINT_ATTRIBUTE) <> 0 Then
        Err.Raise IMPORT_ERROR, , "ログの保存先フォルダを確認してください。"
    End If
    logPath = files.BuildPath(folder, "集計_" & Format$(logTime, "yyyymmdd_hhnnss") & ".xlsx")
    tempFolder = files.BuildPath(folder, files.GetTempName)
    tempPath = files.BuildPath(tempFolder, "集計.xlsx")

    oldEvents = Application.EnableEvents
    oldCancelKey = Application.EnableCancelKey
    restoreApplication = True
    Application.EnableEvents = False
    Application.EnableCancelKey = xlErrorHandler

    ' 新しいブックへ値を渡し、元シートの数式・リンク・VBAを持ち込まない。
    For row = 1 To UBound(values, 1)
        For column = 1 To UBound(values, 2)
            values(row, column) = StatusCellValue(values(row, column))
        Next column
    Next row
    Set snapshot = Workbooks.Add(xlWBATWorksheet)
    With snapshot.Worksheets(1)
        .Name = SUMMARY_SHEET
        With .Cells(1, 1).Resize(UBound(values, 1), UBound(values, 2))
            .NumberFormat = "@"
            .Value2 = values
            hasFormula = .HasFormula
        End With
    End With
    If IsNull(hasFormula) Or hasFormula = True Then
        Err.Raise IMPORT_ERROR, , "ログのセルを値として保存できませんでした。"
    End If

    files.CreateFolder tempFolder
    ownsTempFolder = True
    snapshot.SaveAs Filename:=tempPath, FileFormat:=xlOpenXMLWorkbook, AddToMru:=False
    If Not snapshot.Saved Then Err.Raise IMPORT_ERROR, , "ログの保存を確認できませんでした。"
    snapshot.Close SaveChanges:=False
    Set snapshot = Nothing
    files.MoveFile tempPath, logPath
    logPublished = True
    ClearDailyRows summary, history, lastSummaryRow
    resetSaved = True

CleanUp:
    On Error Resume Next
    If Not snapshot Is Nothing Then snapshot.Close SaveChanges:=False
    If ownsTempFolder Then
        If files.FileExists(tempPath) Then files.DeleteFile tempPath
        RmDir tempFolder
    End If
    If restoreApplication Then
        Application.EnableCancelKey = oldCancelKey
        Application.EnableEvents = oldEvents
    End If
    If resetSaved Then
        On Error GoTo CloseFailed
        If Not ThisWorkbook.Saved Then Err.Raise IMPORT_ERROR, , "未保存の変更があります。"
        CleanWorkerTemps files
        ThisWorkbook.Close
    ElseIf logPublished Then
        MsgBox "ログは格納しましたが、クリアを保存できませんでした。" & _
               vbCrLf & failure & vbCrLf & logPath, vbExclamation
    Else
        MsgBox "ログ格納に失敗しました。" & vbCrLf & failure, vbExclamation
    End If
    Exit Sub

Failed:
    failure = Err.Description
    Resume CleanUp

CloseFailed:
    MsgBox "ログとクリア結果は保存しましたが、集計用Excelを閉じられませんでした。" & _
           vbCrLf & Err.Description & vbCrLf & logPath, vbExclamation
End Sub

' ログ格納と集計の保存が成功した後だけ、直下のWorker一時ファイルを整理する。
Private Sub CleanWorkerTemps(ByVal files As Object)
    Dim inbox As Object, item As Object, paths As New Collection, candidate As Variant
    Dim cutoff As Currency, localCutoff As Date
    On Error GoTo Done
    Set inbox = files.GetFolder(files.BuildPath(ThisWorkbook.Path, INBOX_NAME))
    If (inbox.Attributes And REPARSE_POINT_ATTRIBUTE) <> 0 Then Exit Sub
    ' FILETIMEは100ns単位。Currencyで受けると数値上はミリ秒になる。
    GetSystemTimeAsFileTime cutoff
    cutoff = cutoff - 8@ * 60 * 60 * 1000
    localCutoff = DateAdd("h", -8, Now)
    For Each item In inbox.Files
        If LCase$(item.Name) Like "~mr-*.tmp" Then
            If (item.Attributes And REPARSE_POINT_ATTRIBUTE) = 0 Then
                If item.DateCreated <= localCutoff And item.DateLastModified <= localCutoff Then paths.Add item.Path
            End If
        End If
    Next item
    For Each candidate In paths
        TryDeleteWorkerTemp CStr(candidate), cutoff
    Next candidate
Done:
End Sub

Private Sub TryDeleteWorkerTemp(ByVal filePath As String, ByVal cutoff As Currency)
#If VBA7 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
    Dim created As Currency, accessed As Currency, written As Currency, deleteFlag As Byte
    On Error GoTo Done
    If (GetAttr(filePath) And (vbDirectory Or REPARSE_POINT_ATTRIBUTE)) <> 0 Then Exit Sub
    ' DELETE + FILE_READ_ATTRIBUTES、共有なし、既存のみ。リンク先を開かない。
    h = CreateFileW(StrPtr(filePath), &H10080, 0, 0, 3, &H200000, 0)
    If h = -1 Then Exit Sub
    If GetFileTime(h, created, accessed, written) = 0 Then GoTo Done
    If created <= 0 Or written <= 0 Or created > cutoff Or written > cutoff Then GoTo Done
    ' 確認したハンドルで削除を予約。使用中・権限不足時は強制削除しない。
    deleteFlag = 1
    SetFileInformationByHandle h, 4, deleteFlag, 1
Done:
    If h <> 0 And h <> -1 Then CloseHandle h
End Sub

Private Sub EnsureHistoryCanBeCleared(ByVal files As Object, ByVal inbox As String, ByVal history As Worksheet)
    Dim imported As Object, candidate As Object
    Set imported = ReadHistory(history)
    If imported.Count = 0 Then Exit Sub
    For Each candidate In files.GetFolder(inbox).Files
        If StrComp(files.GetExtensionName(candidate.Name), "csv", vbTextCompare) = 0 Then
            If imported.Exists(CStr(candidate.Name)) Then
                Err.Raise IMPORT_ERROR, , "書き込み用に取込済みCSVが残っています。" & _
                    vbCrLf & "CSVの移動を完了してから、再度実行してください。" & vbCrLf & candidate.Name
            End If
        End If
    Next candidate
End Sub

Private Sub ClearDailyRows(ByVal summary As Worksheet, ByVal history As Worksheet, ByVal lastSummaryRow As Long)
    Dim targets(1 To 2) As Range, previous(1 To 2) As Variant
    Dim clearing(1 To 2) As Boolean
    Dim lastHistoryRow As Long, index As Long, failure As String

    On Error GoTo Failed
    If lastSummaryRow >= 2 Then Set targets(1) = summary.Range("A2:X" & lastSummaryRow)
    lastHistoryRow = NextRow(history.Range("A:B")) - 1
    If lastHistoryRow >= 2 Then Set targets(2) = history.Range("A2:B" & lastHistoryRow)

    For index = 1 To 2
        If Not targets(index) Is Nothing Then previous(index) = CaptureDailyContents(targets(index))
    Next index
    For index = 1 To 2
        If Not targets(index) Is Nothing Then
            clearing(index) = True
            targets(index).ClearContents
        End If
    Next index
    Application.Goto Reference:=summary.Range("A1"), Scroll:=True
    ' データ行が空でも、選択したシートとセルを保存する。
    ThisWorkbook.Saved = False
    ThisWorkbook.Save
    If Not ThisWorkbook.Saved Then Err.Raise IMPORT_ERROR, , "集計用Excelの上書き保存を確認できませんでした。"
    Exit Sub

Failed:
    failure = Err.Description
    On Error Resume Next
    For index = 1 To 2
        If clearing(index) Then
            Err.Clear
            targets(index).Formula = previous(index)
            If Err.Number <> 0 Then
                failure = failure & vbCrLf & "クリア前の内容を戻せなかった範囲があります。"
            End If
        End If
    Next index
    On Error GoTo 0
    Err.Raise IMPORT_ERROR, , failure
End Sub

Private Function CaptureDailyContents(ByVal target As Range) As Variant
    Dim previous As Variant, hasFormula As Variant, cell As Range
    Dim row As Long, column As Long
    previous = target.Value2
    For row = 1 To UBound(previous, 1)
        For column = 1 To UBound(previous, 2)
            previous(row, column) = StatusCellValue(previous(row, column))
        Next column
    Next row
    hasFormula = target.HasFormula
    If IsNull(hasFormula) Or hasFormula = True Then
        For Each cell In target.SpecialCells(xlCellTypeFormulas).Cells
            previous(cell.Row - target.Row + 1, cell.Column - target.Column + 1) = cell.Formula
        Next cell
    End If
    CaptureDailyContents = previous
End Function

Private Function AllRequestsDone(ByRef values As Variant) As Boolean
    Dim row As Long, column As Long, status As Variant
    For row = 2 To UBound(values, 1)
        For column = 1 To CSV_COLUMNS
            If Len(CStr(values(row, column))) > 0 Then
                status = values(row, CSV_COLUMNS + 1)
                If VarType(status) <> vbString Then Exit Function
                If StrComp(CStr(status), "済", vbBinaryCompare) <> 0 Then Exit Function
                Exit For
            End If
        Next column
    Next row
    AllRequestsDone = True
End Function

Private Function PrepareSheet(ByVal book As Workbook, ByVal sheetName As String, _
                              ByVal headerText As String) As Worksheet
    Dim ws As Worksheet, expected As Variant, actual As Variant, column As Long
    On Error Resume Next
    Set ws = book.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = book.Worksheets.Add(After:=book.Worksheets(book.Worksheets.Count))
        ws.Name = sheetName
    End If

    expected = Split(headerText, "|")
    actual = ws.Cells(1, 1).Resize(1, UBound(expected) + 1).Value2
    For column = 1 To UBound(expected) + 1
        If Not IsEmpty(actual(1, column)) Then
            If CStr(actual(1, column)) <> expected(column - 1) Then
                Err.Raise IMPORT_ERROR, , "シート「" & sheetName & "」の見出しを確認してください。列 " & column
            End If
        End If
    Next column
    For column = 1 To UBound(expected) + 1
        If IsEmpty(actual(1, column)) Then ws.Cells(1, column).Value2 = expected(column - 1)
    Next column
    Set PrepareSheet = ws
End Function

Private Function NextRow(ByVal searchRange As Range) As Long
    Dim lastCell As Range
    Set lastCell = searchRange.Find(What:="*", After:=searchRange.Cells(1, 1), _
        LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    NextRow = 2
    If Not lastCell Is Nothing Then NextRow = lastCell.Row + 1
End Function

Private Function ReadHistory(ByVal ws As Worksheet, Optional ByVal heldIds As Object = Nothing) As Object
    Dim days As Object, entries As Variant, lastRow As Long, row As Long
    Dim fileName As String, importDay As String
    Set days = CreateObject("Scripting.Dictionary")
    days.CompareMode = vbTextCompare

    lastRow = NextRow(ws.Range("A:B")) - 1
    If lastRow >= 2 Then
        entries = ws.Cells(2, 1).Resize(lastRow - 1, 2).Value2
        For row = 1 To UBound(entries, 1)
            fileName = CStr(entries(row, 1))
            importDay = CStr(entries(row, 2))
            If Len(fileName) > 0 Or Len(importDay) > 0 Then
                If Len(fileName) = 0 Or Not (importDay Like "########") Then
                    Err.Raise IMPORT_ERROR, , "取込履歴を確認してください。行 " & (row + 1)
                End If
                If Left$(fileName, Len(HELD_ID_PREFIX)) = HELD_ID_PREFIX Then
                    If Not heldIds Is Nothing Then heldIds(Mid$(fileName, Len(HELD_ID_PREFIX) + 1)) = True
                ElseIf days.Exists(fileName) Then
                    Err.Raise IMPORT_ERROR, , "取込履歴に同じファイル名があります " & fileName
                Else
                    days.Add fileName, importDay
                End If
            End If
        Next row
    End If
    Set ReadHistory = days
End Function

Private Sub SelectNewRequests(ByVal summary As Worksheet, ByVal requestFiles As Object, _
                              ByVal requests As Collection, ByVal heldFiles As Object, ByVal heldIds As Object, _
                              ByVal newNames As Collection, ByVal logPath As String)
    Dim existing As Object, pending As Object
    Dim fileName As Variant, batch As Collection, fields As Variant, first As Variant
    Dim requestId As String, row As Long, column As Long, reason As String
    Set existing = ReadRequestRows(summary)
    Set pending = CreateObject("Scripting.Dictionary")

    ' 同じ回の新規IDに内容の異なる候補があれば、列挙順で採用せず全候補を保留する。
    For Each fileName In requestFiles.Keys
        Set batch = requestFiles(fileName)
        For Each fields In batch
            requestId = fields(CSV_COLUMNS)
            If Len(Trim$(requestId)) > 0 And Not existing.Exists(requestId) And Not heldIds.Exists(requestId) Then
                If pending.Exists(requestId) Then
                    first = pending(requestId)
                    For column = 1 To CSV_COLUMNS - 1
                        If StrComp(first(column), fields(column), vbBinaryCompare) <> 0 Then
                            ' 保留先への移動が一部だけ失敗しても、次回に残りを新規扱いしない。
                            heldIds.Add requestId, True
                            newNames.Add HELD_ID_PREFIX & requestId
                            Exit For
                        End If
                    Next column
                Else
                    pending.Add requestId, fields
                End If
            End If
        Next fields
    Next fileName

    ' 照合は依頼単位。保留行を含むCSVも、他の正常な新規依頼は一度だけ取り込む。
    For Each fileName In requestFiles.Keys
        Set batch = requestFiles(fileName)
        For Each fields In batch
            requestId = fields(CSV_COLUMNS)
            reason = ""
            If Len(Trim$(requestId)) = 0 Then
                reason = "RequestIDが空です。"
            ElseIf existing.Exists(requestId) Then
                row = existing(requestId)
                If row = 0 Then
                    reason = "集計に同じRequestIDが複数あります。"
                ElseIf Not MatchesSummary(summary, row, fields) Then
                    reason = "同じRequestIDの集計済み依頼と内容が異なります。"
                End If
            ElseIf heldIds.Exists(requestId) Then
                reason = "同じRequestIDの依頼内容が一致せず保留中です。"
            ElseIf pending.Exists(requestId) Then
                requests.Add fields
                pending.Remove requestId
            End If
            If Len(reason) > 0 Then
                heldFiles(fileName) = True
                LogProblem logPath, "保留 " & fileName & " 依頼No." & fields(4), reason
            End If
        Next fields
    Next fileName
End Sub

Private Function MatchesSummary(ByVal summary As Worksheet, ByVal row As Long, ByRef fields As Variant) As Boolean
    Dim values As Variant, column As Long
    ' U列のIDは照合済み。V～X列の対応状況・対応者・備考は比較しない。
    values = summary.Cells(row, 1).Resize(1, CSV_COLUMNS - 1).Value2
    For column = 1 To CSV_COLUMNS - 1
        If IsError(values(1, column)) Then Exit Function
        If StrComp(CStr(values(1, column)), fields(column), vbBinaryCompare) <> 0 Then Exit Function
    Next column
    MatchesSummary = True
End Function

Private Function RequestValues(ByVal requests As Collection) As Variant
    Dim values() As Variant, fields As Variant, row As Long, column As Long
    ReDim values(1 To requests.Count, 1 To CSV_COLUMNS)
    For row = 1 To requests.Count
        fields = requests(row)
        For column = 1 To CSV_COLUMNS
            ' 文字列として渡し、先頭のゼロや記号を保持する。
            If Len(fields(column)) > 0 Then values(row, column) = "'" & fields(column)
        Next column
    Next row
    RequestValues = values
End Function

Private Function HistoryValues(ByVal names As Collection, ByVal importDay As String) As Variant
    Dim values() As Variant, row As Long
    ReDim values(1 To names.Count, 1 To 2)
    For row = 1 To names.Count
        values(row, 1) = "'" & names(row)
        values(row, 2) = "'" & importDay
    Next row
    HistoryValues = values
End Function

Private Function ReadCsv(ByVal filePath As String, ByVal logPath As String) As Collection
    Dim csvText As String
    On Error GoTo Failed
    csvText = ReadCsvText(filePath)
    Set ReadCsv = ParseCsv(csvText)
    Exit Function

Failed:
    If Err.Number = 18 Then Err.Raise 18
    LogProblem logPath, "読込 " & filePath, Err.Description
End Function

Private Function ReadCsvText(ByVal filePath As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "shift_jis"
    stream.Open
    stream.LoadFromFile filePath
    ReadCsvText = stream.ReadText(-1)
    stream.Close
End Function

Private Function ParseCsv(ByRef csvText As String) As Collection
    Dim rows As New Collection
    Dim position As Long, column As Long, fields As Variant, headers As Variant
    position = 1
    fields = ReadCsvRecord(csvText, position)
    headers = Split(CSV_HEADERS, "|")
    For column = 1 To CSV_COLUMNS
        If fields(column) <> headers(column - 1) Then
            Err.Raise IMPORT_ERROR, , "CSVの見出しが一致しません。列 " & column
        End If
    Next column

    Do While position <= Len(csvText)
        If rows.Count = MAX_REQUESTS Then Err.Raise IMPORT_ERROR, , "依頼データが3件を超えています。"
        fields = ReadCsvRecord(csvText, position)
        rows.Add fields
    Loop
    If rows.Count = 0 Then Err.Raise IMPORT_ERROR, , "依頼データがありません。"
    Set ParseCsv = rows
End Function

Private Function ReadCsvRecord(ByRef csvText As String, ByRef position As Long, _
                               Optional ByVal columnCount As Long = CSV_COLUMNS, _
                               Optional ByVal statusCsv As Boolean = False) As Variant
    Dim fields() As String
    Dim column As Long
    ReDim fields(1 To columnCount)
    For column = 1 To columnCount
        fields(column) = ReadCsvField(csvText, position)
        If Len(fields(column)) > 32767 Or InStr(fields(column), vbNullChar) > 0 Then
            Err.Raise IMPORT_ERROR, , "Excelのセルに収まらない値があります。列 " & column
        End If
        If column < columnCount Then
            If Mid$(csvText, position, 1) <> "," Then
                Err.Raise IMPORT_ERROR, , "CSVの列数が" & columnCount & "列に満たない行があります。"
            End If
            position = position + 1
        End If
    Next column

    ' 旧形式は従来の列数を保ち、備考付きの状態CSVはD列まで返す。
    If statusCsv And Mid$(csvText, position, 1) = "," Then
        position = position + 1
        If columnCount = 2 Then
            If Len(ReadCsvField(csvText, position)) > 0 Then Err.Raise IMPORT_ERROR, , "対応中CSVのC列は空欄にしてください。"
            If Mid$(csvText, position, 1) <> "," Then Err.Raise IMPORT_ERROR, , "備考列がありません。"
            position = position + 1
        End If
        ReDim Preserve fields(1 To 4)
        fields(4) = ReadCsvField(csvText, position)
        If Len(fields(4)) > 32767 Or InStr(fields(4), vbNullChar) > 0 Then
            Err.Raise IMPORT_ERROR, , "Excelのセルに収まらない値があります。列 4"
        End If
    End If

    Select Case Mid$(csvText, position, 1)
        Case vbCr
            position = position + 1
            If Mid$(csvText, position, 1) = vbLf Then position = position + 1
        Case vbLf
            position = position + 1
        Case vbNullString
            ' ファイル末尾。最終行は改行なしでも受け付ける。
        Case Else
            Err.Raise IMPORT_ERROR, , "CSVの" & columnCount & "列目に続く区切りが正しくありません。"
    End Select
    ReadCsvRecord = fields
End Function

Private Function ReadCsvField(ByRef csvText As String, ByRef position As Long) As String
    Dim startAt As Long, quoteAt As Long
    If Mid$(csvText, position, 1) = CSV_QUOTE Then
        startAt = position + 1
        quoteAt = InStr(startAt, csvText, CSV_QUOTE)
        Do While quoteAt > 0
            If Mid$(csvText, quoteAt + 1, 1) <> CSV_QUOTE Then
                ReadCsvField = Replace(Mid$(csvText, startAt, quoteAt - startAt), _
                                       CSV_QUOTE & CSV_QUOTE, CSV_QUOTE)
                position = quoteAt + 1
                Exit Function
            End If
            quoteAt = InStr(quoteAt + 2, csvText, CSV_QUOTE)
        Loop
        Err.Raise IMPORT_ERROR, , "CSVの引用符が閉じていません。"
    End If

    startAt = position
    Do While position <= Len(csvText)
        Select Case Mid$(csvText, position, 1)
            Case ",", vbCr, vbLf
                Exit Do
            Case CSV_QUOTE
                Err.Raise IMPORT_ERROR, , "CSVの引用符の位置が正しくありません。"
        End Select
        position = position + 1
    Loop
    ReadCsvField = Mid$(csvText, startAt, position - startAt)
End Function

Private Function RequestDestination(ByVal files As Object, ByVal folder As String, ByVal fileName As String) As String
    Dim destination As String, stem As String, sequence As Long
    destination = files.BuildPath(folder, fileName)
    stem = files.GetBaseName(fileName)
    sequence = 1
    Do While files.FileExists(destination) Or files.FolderExists(destination)
        sequence = sequence + 1
        destination = files.BuildPath(folder, stem & "_" & Format$(sequence, "00") & ".csv")
    Loop
    RequestDestination = destination
End Function

Private Function MoveCsv(ByVal files As Object, ByVal inbox As String, ByVal fileName As String, _
                         ByVal importDay As String, ByVal logPath As String, _
                         Optional ByVal requestId As String = "", Optional ByVal hold As Boolean = False) As Boolean
    Dim oldFolder As String, dayFolder As String, destination As String
    On Error GoTo Failed
    If hold Then
        oldFolder = files.BuildPath(inbox, "保留")
    Else
        oldFolder = files.BuildPath(inbox, "OLD")
    End If
    dayFolder = files.BuildPath(oldFolder, importDay)
    If Not files.FolderExists(oldFolder) Then files.CreateFolder oldFolder
    If Not files.FolderExists(dayFolder) Then files.CreateFolder dayFolder
    If Len(requestId) > 0 And Left$(fileName, Len(IN_PROGRESS_PREFIX)) = IN_PROGRESS_PREFIX Then
        dayFolder = files.BuildPath(dayFolder, IN_PROGRESS)
        If Not files.FolderExists(dayFolder) Then files.CreateFolder dayFolder
    End If
    destination = files.BuildPath(dayFolder, fileName)
    If Len(requestId) = 0 Then
        destination = RequestDestination(files, dayFolder, fileName)
    ElseIf Left$(fileName, Len(COMPLETED_PREFIX)) = COMPLETED_PREFIX Then
        If files.FileExists(destination) Then Err.Raise IMPORT_ERROR, , "移動先に同名のCSVがあります。"
        ' 削除に失敗した場合は完了CSVを入力側に残し、保存済みの履歴で再試行する。
        DeleteInProgressCsvs files, oldFolder, requestId
    End If
    files.MoveFile files.BuildPath(inbox, fileName), destination
    MoveCsv = True
    Exit Function

Failed:
    If Err.Number = 18 Then Err.Raise 18
    LogProblem logPath, "移動 " & fileName, Err.Description
End Function

Private Function ReadStatusCsv(ByVal filePath As String, ByVal isCompleted As Boolean, _
                               ByVal logPath As String) As Variant
    Dim csvText As String, position As Long, fields As Variant
    Dim columnCount As Long
    On Error GoTo Failed
    csvText = ReadCsvText(filePath)
    position = 1
    columnCount = 2
    If isCompleted Then columnCount = 3
    fields = ReadCsvRecord(csvText, position, columnCount, True)
    If position <= Len(csvText) Or Len(fields(1)) = 0 Then
        Err.Raise IMPORT_ERROR, , "対応状況CSVにはRequestIDを含む1行が必要です。"
    End If
    If Len(Trim$(fields(2))) = 0 Then Err.Raise IMPORT_ERROR, , "対応状況CSVのB1に対応者が必要です。"
    If isCompleted Then
        If fields(3) <> COMPLETED Then Err.Raise IMPORT_ERROR, , "完了CSVのC1を確認してください。"
    End If
    ReadStatusCsv = fields
    Exit Function

Failed:
    If Err.Number = 18 Then Err.Raise 18
    LogProblem logPath, "読込 " & filePath, Err.Description
End Function

Private Function ReadRequestRows(ByVal summary As Worksheet) As Object
    Dim rows As Object, values As Variant, row As Long, lastRow As Long
    Dim requestId As String
    Set rows = CreateObject("Scripting.Dictionary")
    rows.CompareMode = vbBinaryCompare
    lastRow = NextRow(summary.Columns(CSV_COLUMNS)) - 1
    If lastRow >= 2 Then
        ' 見出しから取得して、依頼が1件の場合も配列で受け取る。
        values = summary.Cells(1, CSV_COLUMNS).Resize(lastRow, 1).Value2
        For row = 2 To lastRow
            If Not IsError(values(row, 1)) Then
                requestId = CStr(values(row, 1))
                If Len(requestId) > 0 Then
                    If rows.Exists(requestId) Then
                        rows(requestId) = 0
                    Else
                        rows.Add requestId, row
                    End If
                End If
            End If
        Next row
    End If
    Set ReadRequestRows = rows
End Function

Private Function StatusCellValue(ByVal value As Variant) As Variant
    StatusCellValue = value
    If VarType(value) = vbString Then
        If Len(value) > 0 Then StatusCellValue = "'" & value
    End If
End Function

Private Sub RememberStatusCell(ByVal oldStatuses As Object, ByVal cell As Range)
    If Not oldStatuses.Exists(cell.Address) Then
        oldStatuses.Add cell.Address, Array(cell.HasFormula, cell.Formula, cell.Value2)
    End If
End Sub

Private Sub RestoreStatuses(ByVal summary As Worksheet, ByVal oldStatuses As Object)
    Dim cellAddress As Variant, previous As Variant
    On Error Resume Next
    For Each cellAddress In oldStatuses.Keys
        previous = oldStatuses(cellAddress)
        With summary.Range(CStr(cellAddress))
            If previous(0) Then
                .Formula = previous(1)
            Else
                .Value2 = StatusCellValue(previous(2))
            End If
        End With
    Next cellAddress
End Sub

Private Sub ArchiveStatusCsvs(ByVal files As Object, ByVal inbox As String, ByVal statusNames As Collection, _
                              ByVal statusIds As Object, ByVal archiveDays As Object, ByVal logPath As String)
    Dim blocked As Object, fileName As Variant, requestId As String
    Set blocked = CreateObject("Scripting.Dictionary")
    For Each fileName In statusNames
        If statusIds.Exists(fileName) Then
            requestId = statusIds(fileName)
            If Left$(fileName, Len(IN_PROGRESS_PREFIX)) = IN_PROGRESS_PREFIX Then
                If Not MoveCsv(files, inbox, CStr(fileName), CStr(archiveDays(fileName)), logPath, requestId) Then
                    blocked(requestId) = True
                End If
            ElseIf Not blocked.Exists(requestId) Then
                MoveCsv files, inbox, CStr(fileName), CStr(archiveDays(fileName)), logPath, requestId
            End If
        End If
    Next fileName
End Sub

Private Sub DeleteInProgressCsvs(ByVal files As Object, ByVal oldFolder As String, ByVal requestId As String)
    Dim dayFolder As Object, candidate As Object, paths As New Collection, path As Variant
    Dim progressFolder As String, prefix As String, wrappedPrefix As String, suffix As String
    Dim fileName As String, csvText As String, archivedId As String, position As Long
    prefix = IN_PROGRESS_PREFIX & requestId
    wrappedPrefix = IN_PROGRESS_PREFIX & "(" & requestId & ")"
    suffix = "_" & requestId & ".csv"
    For Each dayFolder In files.GetFolder(oldFolder).SubFolders
        If dayFolder.Name Like "########" Then
            progressFolder = files.BuildPath(dayFolder.Path, IN_PROGRESS)
            If files.FolderExists(progressFolder) Then
                For Each candidate In files.GetFolder(progressFolder).Files
                    fileName = CStr(candidate.Name)
                    If StrComp(files.GetExtensionName(fileName), "csv", vbTextCompare) = 0 And _
                       Left$(fileName, Len(IN_PROGRESS_PREFIX)) = IN_PROGRESS_PREFIX Then
                        If Left$(fileName, Len(prefix)) = prefix Or _
                           Left$(fileName, Len(wrappedPrefix)) = wrappedPrefix Or _
                           StrComp(Right$(fileName, Len(suffix)), suffix, vbTextCompare) = 0 Then
                            csvText = ReadCsvText(CStr(candidate.Path))
                            position = 1
                            archivedId = ReadCsvField(csvText, position)
                            If archivedId = requestId And Mid$(csvText, position, 1) = "," Then
                                paths.Add CStr(candidate.Path)
                            End If
                        End If
                    End If
                Next candidate
            End If
        End If
    Next dayFolder
    For Each path In paths
        files.DeleteFile CStr(path)
    Next path
End Sub

Private Sub LogProblem(ByVal logPath As String, ByVal operation As String, ByVal detail As String)
    Dim files As Object, output As Object, message As String
    Dim loggedAt As Date, stem As String, candidate As String
    Static lastStem As String, sequence As Long
    On Error GoTo Failed
    loggedAt = Now
    message = Format$(loggedAt, "yyyy-mm-dd hh:nn:ss") & "  " & operation & "  " & detail
    Debug.Print message
    If Len(logPath) = 0 Then Exit Sub
    Set files = CreateObject("Scripting.FileSystemObject")
    stem = files.BuildPath(files.GetParentFolderName(logPath), _
        Format$(loggedAt, "yyyymmdd") & "_" & files.GetBaseName(logPath))
    If stem <> lastStem Then
        sequence = 1
        lastStem = stem
    End If
    Do
        candidate = stem
        If sequence > 1 Then candidate = stem & "_" & Format$(sequence, "000")
        ' 上書き禁止で新規作成し、同名のファイルがある場合だけ次の番号を試す。
        On Error Resume Next
        Err.Clear
        Set output = files.CreateTextFile(candidate & ".log", False, True)
        If Err.Number <> 0 And Err.Number <> 58 Then Exit Sub
        On Error GoTo Failed
        sequence = sequence + 1
    Loop While output Is Nothing
    output.WriteLine message
    output.Close
    Exit Sub

Failed:
    Debug.Print Err.Description
End Sub
