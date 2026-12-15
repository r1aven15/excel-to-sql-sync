Attribute VB_Name = "modSync"
'=====================================================================
' Кнопка «Синхронизировать с SQL» для листа «БД».
' Требуется: Excel 2010+ (Windows), MS SQL Server 2016+,
'            провайдер MSOLEDBSQL (или SQLOLEDB).
' Настройки подключения — на листе «Настройки», A2:B6.
'=====================================================================
Option Explicit
Option Compare Text

Private Const DATA_SHEET As String = "БД"
Private Const CFG_SHEET As String = "Настройки"

'------------------------------ КНОПКА -------------------------------
Public Sub SyncWithSQL()
    Dim ws As Worksheet, cfg As Object
    Dim project As String, typed As String, fileCheck As String
    Dim lastRow As Long, lastCol As Long
    Dim payload As String
    Dim rowsCount As Long, replaced As Long

    On Error GoTo Fail

    Set ws = ThisWorkbook.Worksheets(DATA_SHEET)
    Set cfg = LoadConfig()

    project = Trim$(CStr(ws.Cells(2, 1).Value))
    If Len(project) = 0 Then Err.Raise vbObjectError + 1, , _
        "Не заполнено название проекта в ячейке A2 листа «БД»."

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Then Err.Raise vbObjectError + 1, , "На листе «БД» нет данных для выгрузки."
    If lastCol <> 13 Then Err.Raise vbObjectError + 1, , _
        "Ожидается 13 столбцов (A–M) на листе «БД», найдено " & lastCol & "."

    rowsCount = lastRow - 1

    ' 1. Защита от неотредактированной копии: имя файла не должно содержать
    '    другой проект, который уже есть в ВБД.
    fileCheck = CheckFileName(cfg, project)
    If Len(fileCheck) > 0 Then
        MsgBox "Синхронизация заблокирована." & vbCrLf & vbCrLf & _
               "В имени файла указан проект «" & fileCheck & "», а в столбце A — «" & _
               project & "»." & vbCrLf & _
               "Похоже, это неотредактированная копия файла." & vbCrLf & vbCrLf & _
               "Исправьте название проекта в столбце A или переименуйте файл.", _
               vbExclamation, "Синхронизация с SQL"
        Exit Sub
    End If

    ' 2. Подтверждение: ручной ввод названия проекта
    typed = InputBox("Будет заменено " & Format$(rowsCount, "# ##0") & " строк проекта:" & vbCrLf & vbCrLf & _
                     "    " & project & vbCrLf & vbCrLf & _
                     "Введите название проекта, чтобы подтвердить замену:", _
                     "Синхронизация с SQL", "")
    If StrPtr(typed) = 0 Then Exit Sub              ' Отмена
    If StrComp(Trim$(typed), project, vbBinaryCompare) <> 0 Then
        MsgBox "Введённое название не совпадает со значением в столбце A." & vbCrLf & _
               "Синхронизация отменена, данные в ВБД не изменены.", _
               vbExclamation, "Синхронизация с SQL"
        Exit Sub
    End If

    ' 3. Новый проект — отдельное подтверждение
    If Not ProjectExists(cfg, project) Then
        If MsgBox("Проекта «" & project & "» в базе ещё нет." & vbCrLf & vbCrLf & _
                  "Будет создан новый проект. Продолжить?", vbYesNo + vbQuestion, _
                  "Новый проект") <> vbYes Then Exit Sub
    End If

    Application.StatusBar = "Синхронизация «" & project & "»: сборка данных..."
    payload = BuildJson(ws, lastRow)

    Application.StatusBar = "Синхронизация «" & project & "»: передача " & Format$(rowsCount, "# ##0") & " строк..."
    SendToSql cfg, project, payload, rowsCount, replaced

    Application.StatusBar = False
    MsgBox "Проект «" & project & "» синхронизирован." & vbCrLf & vbCrLf & _
           "Загружено строк: " & Format$(rowsCount, "# ##0") & vbCrLf & _
           "Заменено прежних: " & Format$(replaced, "# ##0") & vbCrLf & vbCrLf & _
           "Предыдущая версия сохранена в резервной копии.", _
           vbInformation, "Готово"
    Exit Sub

Fail:
    Application.StatusBar = False
    MsgBox "Синхронизация не выполнена." & vbCrLf & vbCrLf & ErrorText(Err.Number, Err.Description) & _
           vbCrLf & vbCrLf & "Данные в базе не изменены.", vbCritical, "Ошибка"
End Sub

'------------------------------ НАСТРОЙКИ ----------------------------
Private Function LoadConfig() As Object
    Dim ws As Worksheet, d As Object

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(CFG_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 2, , _
        "Не найден лист «" & CFG_SHEET & "» с настройками подключения."

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    d("server") = Trim$(CStr(ws.Range("B2").Value))
    d("database") = Trim$(CStr(ws.Range("B3").Value))
    d("user") = Trim$(CStr(ws.Range("B4").Value))
    d("password") = CStr(ws.Range("B5").Value)
    d("trusted") = UCase$(Trim$(CStr(ws.Range("B6").Value)))

    If Len(d("server")) = 0 Or Len(d("database")) = 0 Then Err.Raise vbObjectError + 2, , _
        "На листе «" & CFG_SHEET & "» не заполнены сервер (B2) или база (B3)."
    Set LoadConfig = d
End Function

Private Function ConnectionString(cfg As Object) As String
    Dim s As String
    s = "Provider=MSOLEDBSQL;Server=" & cfg("server") & ";Database=" & cfg("database") & _
        ";TrustServerCertificate=Yes;Encrypt=Optional;"
    If cfg("trusted") = "ДА" Or cfg("trusted") = "YES" Or cfg("trusted") = "TRUE" Then
        s = s & "Trusted_Connection=Yes;"
    Else
        s = s & "UID=" & cfg("user") & ";PWD=" & cfg("password") & ";"
    End If
    ConnectionString = s
End Function

Private Function OpenConnection(cfg As Object) As Object
    Dim cn As Object
    Set cn = CreateObject("ADODB.Connection")
    cn.ConnectionTimeout = 15
    cn.CommandTimeout = 300
    On Error Resume Next
    cn.Open ConnectionString(cfg)
    If Err.Number <> 0 Then
        Err.Clear
        cn.Close
        Err.Raise vbObjectError + 3, , "Нет связи с сервером SQL (" & cfg("server") & "). " & _
            "Проверьте сеть и настройки на листе «" & CFG_SHEET & "»."
    End If
    On Error GoTo 0
    Set OpenConnection = cn
End Function

'------------------------------ ПРОВЕРКИ -----------------------------
Private Function ProjectExists(cfg As Object, project As String) As Boolean
    Dim cn As Object, rs As Object
    Set cn = OpenConnection(cfg)
    Set rs = cn.Execute("SELECT TOP 1 1 FROM dbo.FactData WHERE Project = N'" & Replace(project, "'", "''") & "'")
    ProjectExists = Not rs.EOF
    rs.Close: cn.Close
End Function

Private Function CheckFileName(cfg As Object, project As String) As String
    Dim cn As Object, rs As Object
    Dim fileName As String, other As String

    fileName = ThisWorkbook.Name
    Set cn = OpenConnection(cfg)
    Set rs = cn.Execute("EXEC dbo.usp_ListProjects")

    Do While Not rs.EOF
        other = CStr(rs.Fields(0).Value)
        If StrComp(other, project, vbTextCompare) <> 0 Then
            If InStr(1, fileName, other, vbTextCompare) > 0 Then
                CheckFileName = other
                Exit Do
            End If
        End If
        rs.MoveNext
    Loop

    rs.Close: cn.Close
End Function

'------------------------------ JSON ----------------------------------
Private Function BuildJson(ws As Worksheet, lastRow As Long) As String
    Dim parts() As String
    Dim i As Long, j As Long
    Dim v(1 To 13) As Variant

    ReDim parts(1 To lastRow - 1)

    For i = 2 To lastRow
        For j = 1 To 13
            v(j) = ws.Cells(i, j).Value
        Next j
        parts(i - 1) = "{" & _
            """p"": " & JStr(v(1)) & ", " & _
            """d"": " & JDate(v(2)) & ", " & _
            """t"": " & JStr(v(3)) & ", " & _
            """l1"": " & JStr(v(4)) & ", " & _
            """l2"": " & JStr(v(5)) & ", " & _
            """l3"": " & JStr(v(6)) & ", " & _
            """pt"": " & JStr(v(7)) & ", " & _
            """s"": " & JStr(v(8)) & ", " & _
            """a"": " & JStr(v(9)) & ", " & _
            """sa"": " & JStr(v(10)) & ", " & _
            """c"": " & JStr(v(11)) & ", " & _
            """m"": " & JDate(v(12)) & ", " & _
            """v"": " & JNum(v(13)) & "}"
    Next i

    BuildJson = "[" & Join(parts, ",") & "]"
End Function

Private Function JStr(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Then JStr = "null": Exit Function
    s = CStr(v)
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    JStr = """" & s & """"
End Function

Private Function JDate(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then JDate = "null": Exit Function
    If Not IsDate(v) Then JDate = "null": Exit Function
    JDate = """" & Format$(v, "yyyy-mm-dd") & """"
End Function

Private Function JNum(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Then JNum = "null": Exit Function
    If Not IsNumeric(v) Then JNum = "null": Exit Function
    s = Trim$(Str$(CDbl(v)))          ' Str$ всегда с точкой, независимо от локали
    If s = "-" Then s = "0"
    JNum = s
End Function

'------------------------------ ОТПРАВКА ------------------------------
Private Sub SendToSql(cfg As Object, project As String, payload As String, _
                      rowsCount As Long, ByRef replaced As Long)
    Dim cn As Object, cmd As Object, rs As Object

    Set cn = OpenConnection(cfg)
    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandType = 4                                   ' adCmdStoredProc
    cmd.CommandText = "dbo.usp_SyncProject"
    cmd.CommandTimeout = 300

    cmd.Parameters.Append cmd.CreateParameter("@Project", 203, 1, 200, project)      ' adLongVarWChar
    cmd.Parameters.Append cmd.CreateParameter("@ConfirmName", 203, 1, 200, project)
    cmd.Parameters.Append cmd.CreateParameter("@Rows", 203, 1, Len(payload) + 1, payload)

    Set rs = cmd.Execute
    If Not rs.EOF Then
        If IsNumeric(rs.Fields("RowsLoaded").Value) Then rowsCount = CLng(rs.Fields("RowsLoaded").Value)
        If IsNumeric(rs.Fields("RowsReplaced").Value) Then replaced = CLng(rs.Fields("RowsReplaced").Value)
    End If
    rs.Close
    cn.Close
End Sub

'------------------------------ ОШИБКИ -------------------------------
Private Function ErrorText(ByVal num As Long, ByVal desc As String) As String
    Select Case num
        Case 50001: ErrorText = "Не указано название проекта (столбец A)."
        Case 50002: ErrorText = "Введённое название не совпадает со значением в столбце A."
        Case 50003: ErrorText = "Проект синхронизируется другим пользователем. Повторите через минуту."
        Case 50004: ErrorText = "На листе «БД» есть полностью одинаковые строки (A–M). " & _
                                 "Устраните дубли и повторите синхронизацию."
        Case 50005: ErrorText = "Лист «БД» пуст — синхронизировать нечего."
        Case 50006: ErrorText = "В столбце A встречаются разные названия проектов."
        Case -2147467259, -2147217843: ErrorText = "Нет связи с сервером SQL или неверные права доступа."
        Case Else: ErrorText = desc
    End Select
End Function
