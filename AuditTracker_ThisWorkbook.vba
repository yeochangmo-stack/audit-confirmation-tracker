Option Explicit

' ============================================================================
' 감사 조회서 회수 관리 트래커 (Audit Confirmation Tracker) - Local Excel VBA
' ----------------------------------------------------------------------------
' 적용 위치: MS Excel VBA 편집기(Alt + F11) -> [ThisWorkbook] 코드 창
' 저장 형식: Excel 매크로 사용 통합 문서 (*.xlsm)
' 설계 목적: 외부 클라우드 사용이 제한되는 감사 현장에서 고객사 데이터를
'           외부 통신 없는 로컬 Excel 환경에서 동일하게 통제·운영하기 위한 이식 코드
'
' [주요 기능]
' 1. B1 드롭다운('발송일 오래된 순' / '금액 내림차순') 변경 시 해당 시트 자동 정렬
' 2. 1_조회서리스트에서 회수완료 체크 시 회신금액 누락 검증(Null 차단) 후 자동 분기 이동
'    - 차이금액 0원: 4_정상회수리스트로 이동
'    - 차이금액 발생: 2_미소명리스트로 이동
' 3. 2_미소명리스트에서 소명완료 체크 시 3_소명완료리스트로 이동
' 4. 이동된 시트에서 체크 해제 시 직전 단계 시트로 자동 복귀(Rollback)
' 5. 회수 완료 시트(2·3·4번)에서 장부금액(F열) 또는 회신금액(G열) 수정 시 상태 자동 재검증 및 재분류
' 6. Excel 구버전 호환성 확보:
'    - J·K열 셀 더블클릭으로 TRUE/FALSE 상태 토글 지원 (M365 체크박스 동시 호환)
'    - VBA 수식 삽입 시 _xlfn 오류 방지를 위해 범용 INDEX/MATCH 함수 사용
' ============================================================================

Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    ' 구버전 Excel(체크박스 미지원)에서도 더블클릭으로 회수/소명 상태를 전환할 수 있도록 지원
    If Target.Cells.Count > 1 Then Exit Sub
    If Not IsQueueSheet(Sh.Name) Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    If Trim(CStr(Sh.Cells(Target.Row, 1).Value)) = "" Then Exit Sub

    Dim colIdx As Long
    colIdx = Target.Column

    If colIdx = 10 Or (IsResolutionSheet(Sh.Name) And colIdx = 11) Then
        Cancel = True
        Target.Value = Not (Target.Value = True)
    End If
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error GoTo Cleanup

    If Target.Cells.Count > 1 Then Exit Sub
    If Not IsQueueSheet(Sh.Name) Then Exit Sub

    Dim rowIdx As Long
    Dim colIdx As Long
    rowIdx = Target.Row
    colIdx = Target.Column

    ' 1. B1 정렬 기준 드롭다운 변경 시 자동 정렬
    If rowIdx = 1 And colIdx = 2 Then
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        SortQueueSheet Sh
        GoTo Cleanup
    End If

    ' 데이터 행(4행 이상) 및 조회서번호(A열)가 존재하는 행만 처리
    If rowIdx < 4 Then Exit Sub
    Dim confId As String
    confId = Trim(CStr(Sh.Cells(rowIdx, 1).Value))
    If confId = "" Then Exit Sub

    ' 2. 회수 완료 시트(2·3·4번)에서 장부금액(F열=6) 또는 회신금액(G열=7) 수정 시 상태 재검증
    If IsReturnedSheet(Sh.Name) And (colIdx = 6 Or colIdx = 7) Then
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        RevalidateAmountEdit Sh, rowIdx, colIdx, confId
        GoTo Cleanup
    End If

    If IsError(Target.Value) Then Exit Sub
    Dim isTrue As Boolean
    Dim isFalse As Boolean
    isTrue = (VarType(Target.Value) = vbBoolean And Target.Value = True) Or (UCase(Trim(CStr(Target.Value))) = "TRUE")
    isFalse = (VarType(Target.Value) = vbBoolean And Target.Value = False) Or (UCase(Trim(CStr(Target.Value))) = "FALSE")
    If Not isTrue And Not isFalse Then Exit Sub

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    ' 3. [1_조회서리스트]에서 회수완료(J열=10) 체크 시
    If Sh.Name = "1_조회서리스트" And colIdx = 10 And isTrue Then
        Dim replyVal As Variant
        replyVal = Sh.Cells(rowIdx, 7).Value ' G열: 회신금액

        ' 회신금액이 비어 있거나 숫자가 아니면 체크를 취소하고 경고 메시지 출력
        If Not IsValidNumber(replyVal) Then
            Target.Value = False
            Application.ScreenUpdating = True
            MsgBox "회신금액이 존재해야 회신체크 가능합니다.", vbExclamation, "입력 오류"
            GoTo Cleanup
        End If

        Dim bookAmt As Double
        Dim replyAmt As Double
        bookAmt = IIf(IsValidNumber(Sh.Cells(rowIdx, 6).Value), CDbl(Sh.Cells(rowIdx, 6).Value), 0)
        replyAmt = CDbl(replyVal)

        If (bookAmt - replyAmt) = 0 Then
            MoveRowToSheet Sh, rowIdx, "4_정상회수리스트", True, False
        Else
            MoveRowToSheet Sh, rowIdx, "2_미소명리스트", True, False
        End If
        GoTo Cleanup
    End If

    ' 4. [2_미소명리스트]에서의 체크박스 동작
    If Sh.Name = "2_미소명리스트" Then
        If colIdx = 11 And isTrue Then
            MoveRowToSheet Sh, rowIdx, "3_소명완료리스트", True, True
            GoTo Cleanup
        ElseIf colIdx = 10 And isFalse Then
            MoveRowToSheet Sh, rowIdx, "1_조회서리스트", False, False
            GoTo Cleanup
        End If
    End If

    ' 5. [3_소명완료리스트]에서의 체크 해제 복귀 동작
    If Sh.Name = "3_소명완료리스트" Then
        If colIdx = 11 And isFalse Then
            MoveRowToSheet Sh, rowIdx, "2_미소명리스트", True, False
            GoTo Cleanup
        ElseIf colIdx = 10 And isFalse Then
            MoveRowToSheet Sh, rowIdx, "1_조회서리스트", False, False
            GoTo Cleanup
        End If
    End If

    ' 6. [4_정상회수리스트]에서 회수완료(J열=10) 체크 해제 -> 1_조회서리스트로 복귀
    If Sh.Name = "4_정상회수리스트" And colIdx = 10 And isFalse Then
        MoveRowToSheet Sh, rowIdx, "1_조회서리스트", False, False
        GoTo Cleanup
    End If

Cleanup:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' ----------------------------------------------------------------------------
' 회수 완료 시트(2·3·4번)에서 장부금액/회신금액 수정 시 상태 자동 재검증 및 재분류
' ----------------------------------------------------------------------------
Private Sub RevalidateAmountEdit(ByVal ws As Worksheet, ByVal rowIdx As Long, _
                                 ByVal colIdx As Long, ByVal confId As String)
    Dim bookVal As Variant
    Dim replyVal As Variant
    bookVal = ws.Cells(rowIdx, 6).Value
    replyVal = ws.Cells(rowIdx, 7).Value

    ' 회신금액이 삭제되었거나 유효한 숫자가 아닌 경우 -> 1_조회서리스트로 복귀
    If Not IsValidNumber(replyVal) Then
        MoveRowToSheet ws, rowIdx, "1_조회서리스트", False, False
        Application.ScreenUpdating = True
        MsgBox confId & " 회신금액 누락으로 1_조회서리스트로 복귀되었습니다.", vbInformation, "상태 재검증"
        Exit Sub
    End If

    ' 장부금액이 비어 있거나 숫자가 아닌 경우 오분류 방지
    If Not IsValidNumber(bookVal) Then
        Application.ScreenUpdating = True
        MsgBox "장부금액은 숫자로 입력해야 합니다.", vbExclamation, "입력 오류"
        Exit Sub
    End If

    Dim diffAmt As Double
    diffAmt = CDbl(bookVal) - CDbl(replyVal)

    If diffAmt = 0 Then
        If ws.Name <> "4_정상회수리스트" Then
            MoveRowToSheet ws, rowIdx, "4_정상회수리스트", True, False
            Exit Sub
        End If
    Else
        If ws.Name = "4_정상회수리스트" Or ws.Name = "3_소명완료리스트" Then
            MoveRowToSheet ws, rowIdx, "2_미소명리스트", True, False
            Exit Sub
        End If
    End If

    ' 동일 시트에 유지되는 경우, 장부금액 수정 및 금액 내림차순 정렬 상태라면 정렬 갱신
    If colIdx = 6 And Trim(CStr(ws.Range("B1").Value)) = "금액 내림차순" Then
        SortQueueSheet ws
    End If
End Sub

' ----------------------------------------------------------------------------
' 12열(1·4번 시트)과 13열(2·3번 시트) 간 스키마를 자동 변환하여 행 이동
' ----------------------------------------------------------------------------
Private Sub MoveRowToSheet(ByVal sourceSheet As Worksheet, ByVal sourceRow As Long, _
                           ByVal targetSheetName As String, ByVal isReturned As Boolean, _
                           ByVal isResolved As Boolean)
    Dim targetSheet As Worksheet
    Set targetSheet = ThisWorkbook.Worksheets(targetSheetName)

    Dim isSource13 As Boolean
    Dim isTarget13 As Boolean
    isSource13 = IsResolutionSheet(sourceSheet.Name)
    isTarget13 = IsResolutionSheet(targetSheetName)

    Dim noteCol As Long
    noteCol = IIf(isSource13, 13, 12)

    Dim targetRow As Long
    targetRow = GetLastDataRow(targetSheet) + 1

    ' 기본 데이터 복사 (A:조회서번호, B:거래처코드, D:조회유형, E:발송일, F:장부금액, G:회신금액)
    targetSheet.Cells(targetRow, 1).Value = sourceSheet.Cells(sourceRow, 1).Value
    targetSheet.Cells(targetRow, 2).Value = sourceSheet.Cells(sourceRow, 2).Value
    targetSheet.Cells(targetRow, 4).Value = sourceSheet.Cells(sourceRow, 4).Value
    targetSheet.Cells(targetRow, 5).Value = sourceSheet.Cells(sourceRow, 5).Value
    targetSheet.Cells(targetRow, 6).Value = sourceSheet.Cells(sourceRow, 6).Value
    targetSheet.Cells(targetRow, 7).Value = sourceSheet.Cells(sourceRow, 7).Value

    ' 상태 플래그 및 비고 복사
    If isTarget13 Then
        targetSheet.Cells(targetRow, 10).Value = isReturned
        targetSheet.Cells(targetRow, 11).Value = isResolved
        targetSheet.Cells(targetRow, 13).Value = sourceSheet.Cells(sourceRow, noteCol).Value
    Else
        targetSheet.Cells(targetRow, 10).Value = isReturned
        targetSheet.Cells(targetRow, 12).Value = sourceSheet.Cells(sourceRow, noteCol).Value
    End If

    ApplyRowFormulasAndFormats targetSheet, targetRow

    ' 출발 시트 행 삭제 및 양쪽 시트 정렬 갱신
    sourceSheet.Rows(sourceRow).Delete
    SortQueueSheet targetSheet
    SortQueueSheet sourceSheet
End Sub

' ----------------------------------------------------------------------------
' B1 셀의 정렬 기준('발송일 오래된 순' / '금액 내림차순')에 맞춰 데이터 행 정렬
' ----------------------------------------------------------------------------
Private Sub SortQueueSheet(ByVal ws As Worksheet)
    Dim lastRow As Long
    lastRow = GetLastDataRow(ws)
    If lastRow <= 4 Then Exit Sub

    Dim numCols As Long
    numCols = IIf(IsResolutionSheet(ws.Name), 13, 12)

    Dim sortOption As String
    sortOption = Trim(CStr(ws.Range("B1").Value))

    Dim dataRange As Range
    Set dataRange = ws.Range(ws.Cells(4, 1), ws.Cells(lastRow, numCols))

    ws.Sort.SortFields.Clear
    If sortOption = "금액 내림차순" Then
        ws.Sort.SortFields.Add Key:=ws.Range(ws.Cells(4, 6), ws.Cells(lastRow, 6)), _
                               SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
    Else
        ws.Sort.SortFields.Add Key:=ws.Range(ws.Cells(4, 5), ws.Cells(lastRow, 5)), _
                               SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    End If

    With ws.Sort
        .SetRange dataRange
        .Header = xlNo
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With

    Dim r As Long
    For r = 4 To lastRow
        ApplyRowFormulasAndFormats ws, r
    Next r
End Sub

' ----------------------------------------------------------------------------
' 시트 구조(12열 vs 13열)에 맞춰 자동 계산 수식(INDEX/MATCH) 및 표시 형식 적용
' ----------------------------------------------------------------------------
Private Sub ApplyRowFormulasAndFormats(ByVal ws As Worksheet, ByVal r As Long)
    Dim emailCol As Long
    emailCol = IIf(IsResolutionSheet(ws.Name), 12, 11)

    ws.Cells(r, 3).Formula = "=IF(B" & r & "="""","""",IFERROR(INDEX('5_거래처마스터'!$B:$B,MATCH(B" & r & ",'5_거래처마스터'!$A:$A,0)),""미등록""))"
    ws.Cells(r, 8).Formula = "=IF(G" & r & "="""","""",F" & r & "-G" & r & ")"
    ws.Cells(r, 9).Formula = "=IF(OR(E" & r & "="""",J" & r & "=TRUE),"""",TODAY()-E" & r & ")"
    ws.Cells(r, emailCol).Formula = "=IF(B" & r & "="""","""",IFERROR(INDEX('5_거래처마스터'!$E:$E,MATCH(B" & r & ",'5_거래처마스터'!$A:$A,0)),""""))"

    ws.Cells(r, 5).NumberFormat = "yyyy-mm-dd"
    ws.Range(ws.Cells(r, 6), ws.Cells(r, 8)).NumberFormat = "#,##0"
    ws.Cells(r, 9).NumberFormat = "0"
End Sub

' ----------------------------------------------------------------------------
' 헬퍼 함수: 시트 유형 판별, 숫자 유효성 검증 및 마지막 데이터 행 번호 조회
' ----------------------------------------------------------------------------
Private Function IsQueueSheet(ByVal sheetName As String) As Boolean
    Select Case sheetName
        Case "1_조회서리스트", "2_미소명리스트", "3_소명완료리스트", "4_정상회수리스트"
            IsQueueSheet = True
        Case Else
            IsQueueSheet = False
    End Select
End Function

Private Function IsResolutionSheet(ByVal sheetName As String) As Boolean
    IsResolutionSheet = (sheetName = "2_미소명리스트" Or sheetName = "3_소명완료리스트")
End Function

Private Function IsReturnedSheet(ByVal sheetName As String) As Boolean
    Select Case sheetName
        Case "2_미소명리스트", "3_소명완료리스트", "4_정상회수리스트"
            IsReturnedSheet = True
        Case Else
            IsReturnedSheet = False
    End Select
End Function

Private Function IsValidNumber(ByVal v As Variant) As Boolean
    If IsEmpty(v) Or IsError(v) Or VarType(v) = vbBoolean Then
        IsValidNumber = False
        Exit Function
    End If
    If Trim(CStr(v)) = "" Then
        IsValidNumber = False
        Exit Function
    End If
    IsValidNumber = IsNumeric(v)
End Function

Private Function GetLastDataRow(ByVal ws As Worksheet) As Long
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 4 Then
        GetLastDataRow = 3
    Else
        GetLastDataRow = lastRow
    End If
End Function
