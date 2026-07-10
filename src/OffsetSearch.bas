Attribute VB_Name = "OffsetSearch"
Option Explicit

' 入力セルの配置（必要に応じて変更してください）
Private Const INPUT_FOLDER_CELL As String = "B2"
Private Const INPUT_KEYWORD_CELL As String = "B3"
Private Const INPUT_ROW_CELL As String = "B4"
Private Const INPUT_COL_CELL As String = "B5"

' 入力セルの値を使って再帰検索し、オフセット先の値を結果シートへ出力するメイン処理
Public Sub SearchKeywordWithOffset()
	Dim wsInput As Worksheet
	Dim rootFolder As String
	Dim keyword As String
	Dim rowInput As Long
	Dim colInput As Long
	Dim rowOffset As Long
	Dim colOffset As Long
	Dim resultWs As Worksheet
	Dim files As Collection
	Dim nextRow As Long
	Dim i As Long

	On Error GoTo ErrHandler

	Set wsInput = ActiveSheet

	rootFolder = Trim$(CStr(wsInput.Range(INPUT_FOLDER_CELL).Value))
	keyword = Trim$(CStr(wsInput.Range(INPUT_KEYWORD_CELL).Value))

	If Not TryParseOptionalPositiveLong(wsInput.Range(INPUT_ROW_CELL).Value, rowInput) Then
		MsgBox "行の入力値は未入力または1以上の整数を入力してください。", vbExclamation
		Exit Sub
	End If

	If Not TryParseOptionalPositiveLong(wsInput.Range(INPUT_COL_CELL).Value, colInput) Then
		MsgBox "列の入力値は未入力または1以上の整数を入力してください。", vbExclamation
		Exit Sub
	End If

	If Len(rootFolder) = 0 Then
		MsgBox "フォルダパスを入力してください。", vbExclamation
		Exit Sub
	End If

	If Len(keyword) = 0 Then
		MsgBox "検索ワードを入力してください。", vbExclamation
		Exit Sub
	End If

	If Not FolderExists(rootFolder) Then
		MsgBox "指定フォルダが存在しません: " & rootFolder, vbExclamation
		Exit Sub
	End If

	' 未入力は0移動として扱い、入力がある場合のみ1始まり入力を0始まりのオフセットへ変換
	If rowInput = 0 Then
		rowOffset = 0
	Else
		rowOffset = rowInput - 1
	End If

	If colInput = 0 Then
		colOffset = 0
	Else
		colOffset = colInput - 1
	End If

	Application.ScreenUpdating = False
	Application.DisplayAlerts = False
	Application.EnableEvents = False

	Set resultWs = CreateResultSheet(ThisWorkbook, keyword)
	InitializeResultSheet resultWs

	Set files = New Collection
	CollectExcelFilesRecursive rootFolder, files

	nextRow = 2

	For i = 1 To files.Count
		SearchInWorkbook CStr(files(i)), keyword, rowOffset, colOffset, resultWs, nextRow
	Next i

	resultWs.Columns("A:E").AutoFit

	Application.ScreenUpdating = True
	Application.DisplayAlerts = True
	Application.EnableEvents = True

	MsgBox "検索が完了しました。件数: " & CStr(nextRow - 2), vbInformation
	Exit Sub

ErrHandler:
	Application.ScreenUpdating = True
	Application.DisplayAlerts = True
	Application.EnableEvents = True
	MsgBox "エラーが発生しました: " & Err.Description, vbCritical
End Sub

' 結果シートのヘッダー行を初期化する
Private Sub InitializeResultSheet(ByVal ws As Worksheet)
	ws.Cells.Clear
	ws.Range("A1").Value = "ブック名"
	ws.Range("B1").Value = "シート名"
	ws.Range("C1").Value = "セル名"
	ws.Range("D1").Value = "検索ワード"
	ws.Range("E1").Value = "セルの値"
	ws.Range("A1:E1").Font.Bold = True
End Sub

' 検索ワードを元に重複しない結果シートを作成して返す
Private Function CreateResultSheet(ByVal hostBook As Workbook, ByVal keyword As String) As Worksheet
	Dim baseName As String
	Dim candidate As String
	Dim suffix As Long

	baseName = SanitizeSheetName(keyword)
	If Len(baseName) = 0 Then baseName = "SearchResult"

	candidate = Left$(baseName, 31)
	suffix = 1

	Do While WorksheetExists(hostBook, candidate)
		candidate = Left$(baseName, 31 - (Len(CStr(suffix)) + 1)) & "_" & CStr(suffix)
		suffix = suffix + 1
	Loop

	Set CreateResultSheet = hostBook.Worksheets.Add(After:=hostBook.Worksheets(hostBook.Worksheets.Count))
	CreateResultSheet.Name = candidate
End Function

' 指定したシート名がブック内に存在するか判定する
Private Function WorksheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
	Dim ws As Worksheet

	WorksheetExists = False
	For Each ws In wb.Worksheets
		If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
			WorksheetExists = True
			Exit Function
		End If
	Next ws
End Function

' シート名に使えない文字を置換して正規化する
Private Function SanitizeSheetName(ByVal rawName As String) As String
	Dim invalidChars As Variant
	Dim i As Long
	Dim normalized As String

	normalized = Trim$(rawName)
	invalidChars = Array("\\", "/", "*", "[", "]", ":", "?", Chr$(34))

	For i = LBound(invalidChars) To UBound(invalidChars)
		normalized = Replace$(normalized, CStr(invalidChars(i)), "_")
	Next i

	SanitizeSheetName = normalized
End Function

' 指定フォルダが存在するかを判定する
Private Function FolderExists(ByVal folderPath As String) As Boolean
	On Error Resume Next
	FolderExists = (Len(Dir$(folderPath, vbDirectory)) > 0)
	On Error GoTo 0
End Function

' 値が未入力または1以上の整数として解釈可能かを判定し、成功時にoutValueへ返す
Private Function TryParseOptionalPositiveLong(ByVal v As Variant, ByRef outValue As Long) As Boolean
	Dim txt As String

	txt = Trim$(CStr(v))
	If Len(txt) = 0 Then
		outValue = 0
		TryParseOptionalPositiveLong = True
		Exit Function
	End If

	If Not IsNumeric(txt) Then
		TryParseOptionalPositiveLong = False
		Exit Function
	End If

	If CLng(txt) < 1 Then
		TryParseOptionalPositiveLong = False
		Exit Function
	End If

	outValue = CLng(txt)
	TryParseOptionalPositiveLong = True
End Function

' ルートフォルダ配下を再帰走査し、対象Excelファイルのパスを収集する
Private Sub CollectExcelFilesRecursive(ByVal rootFolder As String, ByRef files As Collection)
	Dim fso As Object
	Dim folderObj As Object

	Set fso = CreateObject("Scripting.FileSystemObject")
	Set folderObj = fso.GetFolder(rootFolder)

	CollectExcelFilesFromFolder folderObj, files
End Sub

' 単一フォルダとその子フォルダから対象Excelファイルを再帰的に収集する
Private Sub CollectExcelFilesFromFolder(ByVal folderObj As Object, ByRef files As Collection)
	Dim fileObj As Object
	Dim subFolder As Object
	Dim nameLower As String

	For Each fileObj In folderObj.Files
		nameLower = LCase$(CStr(fileObj.Name))

		If Left$(nameLower, 2) <> "~$" Then
			If Right$(nameLower, 4) = ".xls" Or _
			   Right$(nameLower, 5) = ".xlsx" Or _
			   Right$(nameLower, 5) = ".xlsm" Or _
			   Right$(nameLower, 5) = ".xlsb" Then
				files.Add CStr(fileObj.Path)
			End If
		End If
	Next fileObj

	For Each subFolder In folderObj.SubFolders
		CollectExcelFilesFromFolder subFolder, files
	Next subFolder
End Sub

' 1ブック内の全シートを検索し、ヒット位置ごとにオフセット先の値を結果シートへ追加する
Private Sub SearchInWorkbook(ByVal filePath As String, ByVal keyword As String, _
							 ByVal rowOffset As Long, ByVal colOffset As Long, _
							 ByVal resultWs As Worksheet, ByRef nextRow As Long)
	Dim wb As Workbook
	Dim ws As Worksheet
	Dim firstFound As Range
	Dim foundCell As Range
	Dim firstAddress As String
	Dim targetRow As Long
	Dim targetCol As Long
	Dim cellValue As Variant

	On Error GoTo OpenFail
	Set wb = Workbooks.Open(Filename:=filePath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
	On Error GoTo SearchFail

	For Each ws In wb.Worksheets
		If Application.WorksheetFunction.CountA(ws.Cells) > 0 Then
			Set firstFound = ws.UsedRange.Find(What:=keyword, LookIn:=xlValues, LookAt:=xlPart, _
											   SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)

			If Not firstFound Is Nothing Then
				firstAddress = firstFound.Address
				Set foundCell = firstFound

				Do
					targetRow = foundCell.Row + rowOffset
					targetCol = foundCell.Column + colOffset

					If targetRow >= 1 And targetRow <= ws.Rows.Count And _
					   targetCol >= 1 And targetCol <= ws.Columns.Count Then
						cellValue = ws.Cells(targetRow, targetCol).Value
					Else
						cellValue = ""
					End If

					resultWs.Cells(nextRow, 1).Value = wb.Name
					resultWs.Cells(nextRow, 2).Value = ws.Name
					resultWs.Cells(nextRow, 3).Value = foundCell.Address(False, False)
					resultWs.Cells(nextRow, 4).Value = keyword
					resultWs.Cells(nextRow, 5).Value = cellValue
					nextRow = nextRow + 1

					Set foundCell = ws.UsedRange.FindNext(After:=foundCell)
					If foundCell Is Nothing Then Exit Do
				Loop While foundCell.Address <> firstAddress
			End If
		End If
	Next ws

	wb.Close SaveChanges:=False
	Exit Sub

OpenFail:
	Err.Clear
	Exit Sub

SearchFail:
	On Error Resume Next
	wb.Close SaveChanges:=False
	On Error GoTo 0
End Sub