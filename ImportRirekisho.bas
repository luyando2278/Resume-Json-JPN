Attribute VB_Name = "ImportRirekisho"
' License: MIT License. This notice applies to this VBA module.
' The Excel template and other third-party materials are subject to their own terms.
Option Explicit

Public Sub ImportRirekishoJson()
    Dim folderPath As String
    Dim fields As Object
    Dim ws As Worksheet
    Dim previousScreenUpdating As Boolean

    previousScreenUpdating = Application.ScreenUpdating
    On Error GoTo ImportFailed

    folderPath = ThisWorkbook.Path
    If Len(folderPath) = 0 Then
        Err.Raise vbObjectError + 1004, "ImportRirekishoJson", _
                  "Save the macro-enabled workbook before importing JSON files."
    End If

    Set ws = ActiveSheet
    If Len(CStr(ws.Range("B5").Value2)) = 0 _
       Or Len(CStr(ws.Range("B6").Value2)) = 0 _
       Or Len(CStr(ws.Range("B13").Value2)) = 0 Then
        Err.Raise vbObjectError + 1000, "ImportRirekishoJson", _
                  "The active sheet does not look like the resume template."
    End If

    Set fields = LoadInputFields(folderPath)
    ValidateInputKeys fields
    ValidatePreferenceLines fields
    ValidateAcademicJobCapacity fields

    Application.ScreenUpdating = False
    WriteProfileFields fields, ws
    WriteAcademicAndJobs fields, ws
    WriteQualifications fields, ws

    Application.ScreenUpdating = previousScreenUpdating
    MsgBox "Resume data imported.", vbInformation
    Exit Sub

ImportFailed:
    Application.ScreenUpdating = previousScreenUpdating
    MsgBox "Import failed: " & Err.Description, vbCritical
End Sub

Private Function LoadInputFields(ByVal folderPath As String) As Object
    Dim fields As Object

    Set fields = CreateObject("Scripting.Dictionary")
    fields.CompareMode = vbTextCompare
    LoadAndMergeFile fields, folderPath, "profile.json"
    LoadAndMergeFile fields, folderPath, "academic.json"
    LoadAndMergeFile fields, folderPath, "jobs.json"
    LoadAndMergeFile fields, folderPath, "qualification.json"

    Set LoadInputFields = fields
End Function

Private Sub WriteProfileFields(ByVal fields As Object, ByVal ws As Worksheet)
    WriteMappedValue fields, ws, "application_date", "F3", True
    WriteMappedValue fields, ws, "name_kana", "D5"
    WriteMappedValue fields, ws, "name", "B7"
    WriteMappedValue fields, ws, "birth_date_and_age", "B10", True
    WriteMappedValue fields, ws, "gender", "I10"
    WriteMappedValue fields, ws, "address_kana", "D12"
    WriteMappedValue fields, ws, "address_postal_and_street", "D13"
    WriteMappedValue fields, ws, "phone", "I13"
    WriteMappedValue fields, ws, "contact_kana", "D17"
    WriteMappedValue fields, ws, "contact_phone", "I19"
    WriteMappedValue fields, ws, "contact_postal_and_street", "B20"
    WriteMappedValue fields, ws, "motivation_and_strengths", "L33"
    WritePreferenceLines fields, ws
End Sub

Private Sub WriteQualifications(ByVal fields As Object, ByVal ws As Worksheet)
    Dim i As Long
    Dim rowNumber As Long
    Dim prefix As String

    For i = 1 To 14
        rowNumber = QualificationRow(i)
        prefix = "qualification_" & Format$(i, "00")
        WriteMappedValue fields, ws, prefix & "_year", "L" & rowNumber
        WriteMappedValue fields, ws, prefix & "_month", "M" & rowNumber
        WriteMappedValue fields, ws, prefix & "_content", "N" & rowNumber
    Next i
End Sub

Private Function QualificationRow(ByVal entryNumber As Long) As Long
    Select Case entryNumber
        Case 1: QualificationRow = 4
        Case 2: QualificationRow = 6
        Case 3: QualificationRow = 8
        Case 4: QualificationRow = 9
        Case 5: QualificationRow = 10
        Case 6: QualificationRow = 12
        Case 7: QualificationRow = 14
        Case 8: QualificationRow = 16
        Case 9: QualificationRow = 18
        Case 10: QualificationRow = 21
        Case 11: QualificationRow = 22
        Case 12: QualificationRow = 25
        Case 13: QualificationRow = 27
        Case 14: QualificationRow = 29
        Case Else
            Err.Raise vbObjectError + 1044, "QualificationRow", _
                      "Qualification entry is outside the available template rows."
    End Select
End Function

Private Sub LoadAndMergeFile(ByVal fields As Object, ByVal folderPath As String, _
                             ByVal fileName As String)
    Dim parsedFields As Object
    Dim jsonText As String

    jsonText = ReadUtf8Text( _
        folderPath & Application.PathSeparator & fileName)
    Select Case LCase$(fileName)
        Case "academic.json"
            Set parsedFields = ParseEntryArray(jsonText, "academic", 18)
        Case "jobs.json"
            Set parsedFields = ParseEntryArray(jsonText, "jobs", 18)
        Case "qualification.json"
            Set parsedFields = ParseEntryArray(jsonText, "qualification", 14)
        Case "profile.json"
            Set parsedFields = ParseFlatJsonObject(jsonText)
        Case Else
            Err.Raise vbObjectError + 1045, "LoadAndMergeFile", _
                      "Unsupported JSON file: " & fileName
    End Select
    MergeFields fields, parsedFields
End Sub

Private Sub ValidateAcademicJobCapacity(ByVal fields As Object)
    Dim academicCount As Long
    Dim jobsCount As Long
    Dim requiredSlots As Long

    academicCount = GetEntryCount(fields, "academic", 18)
    jobsCount = GetEntryCount(fields, "jobs", 18)
    requiredSlots = academicCount + jobsCount
    If academicCount > 0 And jobsCount > 0 Then
        requiredSlots = requiredSlots + 1
    End If
    If requiredSlots > 10 Then
        Err.Raise vbObjectError + 1043, "ValidateAcademicJobCapacity", _
                  "Academic and job entries, including the separator row, " & _
                  "exceed the available rows in the main history table."
    End If
End Sub

Private Function GetEntryCount(ByVal fields As Object, ByVal fieldPrefix As String, _
                               ByVal maximumEntries As Long) As Long
    Dim i As Long
    Dim key As String

    For i = 1 To maximumEntries
        key = fieldPrefix & "_" & Format$(i, "00") & "_year"
        If fields.Exists(key) Then GetEntryCount = i
    Next i
End Function

Private Sub WriteAcademicAndJobs(ByVal fields As Object, ByVal ws As Worksheet)
    Dim academicCount As Long
    Dim jobsCount As Long
    Dim firstJobsSlot As Long
    Dim i As Long
    Dim slot As Long
    Dim rowNumber As Long
    Dim prefix As String
    Dim yearColumn As String
    Dim monthColumn As String
    Dim contentColumn As String

    academicCount = GetEntryCount(fields, "academic", 18)
    jobsCount = GetEntryCount(fields, "jobs", 18)

    For slot = 1 To 10
        ClearHistorySlot ws, slot
    Next slot

    For i = 1 To academicCount
        slot = i
        prefix = "academic_" & Format$(i, "00")
        WriteEntryToHistorySlot fields, ws, prefix, slot
    Next i

    If academicCount > 0 Then
        firstJobsSlot = academicCount + 2
        If jobsCount > 0 Then
            slot = academicCount + 1
            GetHistoryCellColumns slot, yearColumn, monthColumn, contentColumn, rowNumber
            ws.Range(contentColumn & rowNumber).Value2 = _
                ChrW(&H8077) & ChrW(&H6B74)
        End If
    Else
        firstJobsSlot = 1
    End If

    For i = 1 To jobsCount
        slot = firstJobsSlot + i - 1
        prefix = "jobs_" & Format$(i, "00")
        WriteEntryToHistorySlot fields, ws, prefix, slot
    Next i
End Sub

Private Sub ClearHistorySlot(ByVal ws As Worksheet, ByVal slot As Long)
    Dim rowNumber As Long
    Dim yearColumn As String
    Dim monthColumn As String
    Dim contentColumn As String

    GetHistoryCellColumns slot, yearColumn, monthColumn, contentColumn, rowNumber
    ws.Range(yearColumn & rowNumber).Value2 = ""
    ws.Range(monthColumn & rowNumber).Value2 = ""
    ws.Range(contentColumn & rowNumber).Value2 = ""
End Sub

Private Sub WriteEntryToHistorySlot(ByVal fields As Object, ByVal ws As Worksheet, _
                                    ByVal prefix As String, ByVal slot As Long)
    Dim rowNumber As Long
    Dim yearColumn As String
    Dim monthColumn As String
    Dim contentColumn As String

    GetHistoryCellColumns slot, yearColumn, monthColumn, contentColumn, rowNumber
    WriteMappedValue fields, ws, prefix & "_year", yearColumn & rowNumber
    WriteMappedValue fields, ws, prefix & "_month", monthColumn & rowNumber
    WriteMappedValue fields, ws, prefix & "_content", contentColumn & rowNumber
End Sub

Private Sub GetHistoryCellColumns(ByVal slot As Long, ByRef yearColumn As String, _
                                  ByRef monthColumn As String, _
                                  ByRef contentColumn As String, _
                                  ByRef rowNumber As Long)
    If slot < 1 Or slot > 10 Then
        Err.Raise vbObjectError + 1042, "GetHistoryCellColumns", _
                  "History slot is outside the available template rows."
    End If

    Select Case slot
        Case 1: rowNumber = 28
        Case 2: rowNumber = 30
        Case 3: rowNumber = 32
        Case 4: rowNumber = 34
        Case 5: rowNumber = 35
        Case 6: rowNumber = 37
        Case 7: rowNumber = 39
        Case 8: rowNumber = 40
        Case 9: rowNumber = 42
        Case 10: rowNumber = 44
    End Select
    yearColumn = "B"
    monthColumn = "C"
    contentColumn = "D"
End Sub

Private Sub MergeFields(ByVal targetFields As Object, ByVal sourceFields As Object)
    Dim fieldName As Variant

    For Each fieldName In sourceFields.Keys
        If targetFields.Exists(CStr(fieldName)) Then
            Err.Raise vbObjectError + 1003, "MergeFields", _
                      "Duplicate JSON field across files: " & CStr(fieldName)
        End If
        targetFields.Add CStr(fieldName), CStr(sourceFields(fieldName))
    Next fieldName
End Sub

Private Sub ValidatePreferenceLines(ByVal fields As Object)
    Dim value As String
    Dim lines As Variant

    If Not fields.Exists("preferences") Then Exit Sub
    value = Replace(CStr(fields("preferences")), vbCrLf, vbLf)
    value = Replace(value, vbCr, vbLf)
    lines = Split(value, vbLf)
    If UBound(lines) > 3 Then
        Err.Raise vbObjectError + 1002, "ValidatePreferenceLines", _
                  "The preferences field supports up to four lines."
    End If
End Sub

Private Sub WritePreferenceLines(ByVal fields As Object, ByVal ws As Worksheet)
    Dim value As String
    Dim lines As Variant
    Dim i As Long
    Dim target As Range

    If Not fields.Exists("preferences") Then Exit Sub
    value = Replace(CStr(fields("preferences")), vbCrLf, vbLf)
    value = Replace(value, vbCr, vbLf)
    lines = Split(value, vbLf)

    For i = 0 To 3
        Set target = ws.Range("L" & (46 + i))
        target.NumberFormat = "@"
        If i <= UBound(lines) Then
            target.Value2 = lines(i)
        Else
            target.Value2 = ""
        End If
    Next i
End Sub

Private Sub WriteMappedValue(ByVal fields As Object, ByVal ws As Worksheet, _
                             ByVal fieldName As String, ByVal cellAddress As String, _
                             Optional ByVal preserveWhenBlank As Boolean = False)
    Dim value As String
    Dim target As Range

    If Not fields.Exists(fieldName) Then Exit Sub
    value = CStr(fields(fieldName))
    If preserveWhenBlank And Len(value) = 0 Then Exit Sub

    Set target = ws.Range(cellAddress)
    target.NumberFormat = "@"
    target.Value2 = value
End Sub

Private Sub ValidateInputKeys(ByVal fields As Object)
    Dim allowed As Object
    Dim fieldName As Variant
    Dim i As Long
    Dim prefix As String

    Set allowed = CreateObject("Scripting.Dictionary")
    allowed.CompareMode = vbTextCompare

    allowed.Add "application_date", True
    allowed.Add "name_kana", True
    allowed.Add "name", True
    allowed.Add "birth_date_and_age", True
    allowed.Add "gender", True
    allowed.Add "address_kana", True
    allowed.Add "address_postal_and_street", True
    allowed.Add "phone", True
    allowed.Add "contact_kana", True
    allowed.Add "contact_phone", True
    allowed.Add "contact_postal_and_street", True
    allowed.Add "motivation_and_strengths", True
    allowed.Add "preferences", True

    For i = 1 To 18
        prefix = "academic_" & Format$(i, "00")
        allowed.Add prefix & "_year", True
        allowed.Add prefix & "_month", True
        allowed.Add prefix & "_content", True
        prefix = "jobs_" & Format$(i, "00")
        allowed.Add prefix & "_year", True
        allowed.Add prefix & "_month", True
        allowed.Add prefix & "_content", True
    Next i

    For i = 1 To 14
        prefix = "qualification_" & Format$(i, "00")
        allowed.Add prefix & "_year", True
        allowed.Add prefix & "_month", True
        allowed.Add prefix & "_content", True
    Next i

    For Each fieldName In fields.Keys
        If Not allowed.Exists(CStr(fieldName)) Then
            Err.Raise vbObjectError + 1001, "ValidateInputKeys", _
                      "Unknown JSON field: " & CStr(fieldName)
        End If
    Next fieldName
End Sub

Private Function ReadUtf8Text(ByVal filePath As String) As String
    Dim stream As Object
    Dim errorNumber As Long
    Dim errorDescription As String

    On Error GoTo ReadFailed
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadUtf8Text = stream.ReadText(-1)
    stream.Close
    Exit Function

ReadFailed:
    errorNumber = Err.Number
    errorDescription = Err.Description
    If Not stream Is Nothing Then
        If stream.State = 1 Then stream.Close
    End If
    Err.Raise errorNumber, "ReadUtf8Text", errorDescription
End Function

Private Function ParseFlatJsonObject(ByVal jsonText As String) As Object
    Dim fields As Object
    Dim position As Long
    Dim fieldName As String
    Dim fieldValue As String
    Dim nextCharacter As String

    Set fields = CreateObject("Scripting.Dictionary")
    fields.CompareMode = vbTextCompare
    position = 1
    SkipJsonWhitespace jsonText, position

    If Mid$(jsonText, position, 1) <> "{" Then
        Err.Raise vbObjectError + 1010, "ParseFlatJsonObject", _
                  "The JSON root must be an object."
    End If
    position = position + 1
    SkipJsonWhitespace jsonText, position

    If Mid$(jsonText, position, 1) <> "}" Then
        Do
            fieldName = ReadJsonString(jsonText, position)
            SkipJsonWhitespace jsonText, position
            If Mid$(jsonText, position, 1) <> ":" Then
                Err.Raise vbObjectError + 1011, "ParseFlatJsonObject", _
                          "Expected ':' after a field name."
            End If
            position = position + 1
            SkipJsonWhitespace jsonText, position
            fieldValue = ReadJsonString(jsonText, position)

            If fields.Exists(fieldName) Then
                Err.Raise vbObjectError + 1012, "ParseFlatJsonObject", _
                          "Duplicate JSON field: " & fieldName
            End If
            fields.Add fieldName, fieldValue

            SkipJsonWhitespace jsonText, position
            nextCharacter = Mid$(jsonText, position, 1)
            If nextCharacter = "}" Then Exit Do
            If nextCharacter <> "," Then
                Err.Raise vbObjectError + 1013, "ParseFlatJsonObject", _
                          "Expected ',' or '}' after a field value."
            End If
            position = position + 1
            SkipJsonWhitespace jsonText, position
        Loop
    End If

    position = position + 1
    SkipJsonWhitespace jsonText, position
    If position <= Len(jsonText) Then
        Err.Raise vbObjectError + 1014, "ParseFlatJsonObject", _
                  "Unexpected text after the JSON object."
    End If

    Set ParseFlatJsonObject = fields
End Function

Private Function ParseEntryArray(ByVal jsonText As String, _
                                 ByVal fieldPrefix As String, _
                                 ByVal maximumEntries As Long) As Object
    Dim fields As Object
    Dim itemFields As Object
    Dim position As Long
    Dim itemNumber As Long
    Dim fieldName As String
    Dim nextCharacter As String
    Dim prefix As String

    Set fields = CreateObject("Scripting.Dictionary")
    fields.CompareMode = vbTextCompare
    position = 1
    SkipJsonWhitespace jsonText, position

    If Mid$(jsonText, position, 1) <> "[" Then
        Err.Raise vbObjectError + 1030, "ParseEntryArray", _
                  fieldPrefix & ".json must contain an array."
    End If
    position = position + 1
    SkipJsonWhitespace jsonText, position

    If Mid$(jsonText, position, 1) <> "]" Then
        Do
            itemNumber = itemNumber + 1
            If itemNumber > maximumEntries Then
                Err.Raise vbObjectError + 1031, "ParseEntryArray", _
                          fieldPrefix & ".json supports up to " & maximumEntries & " entries."
            End If

            If Mid$(jsonText, position, 1) <> "{" Then
                Err.Raise vbObjectError + 1032, "ParseEntryArray", _
                          "Each " & fieldPrefix & " entry must be an object."
            End If
            position = position + 1
            SkipJsonWhitespace jsonText, position
            Set itemFields = CreateObject("Scripting.Dictionary")
            itemFields.CompareMode = vbTextCompare

            If Mid$(jsonText, position, 1) = "}" Then
                Err.Raise vbObjectError + 1033, "ParseEntryArray", _
                          "Each " & fieldPrefix & " entry must contain year, month, and content."
            End If

            Do
                fieldName = ReadJsonString(jsonText, position)
                If fieldName <> "year" And fieldName <> "month" _
                   And fieldName <> "content" Then
                    Err.Raise vbObjectError + 1034, "ParseEntryArray", _
                              "Unknown " & fieldPrefix & " field: " & fieldName
                End If
                SkipJsonWhitespace jsonText, position
                If Mid$(jsonText, position, 1) <> ":" Then
                    Err.Raise vbObjectError + 1035, "ParseEntryArray", _
                              "Expected ':' after a field name."
                End If
                position = position + 1
                SkipJsonWhitespace jsonText, position
                If itemFields.Exists(fieldName) Then
                    Err.Raise vbObjectError + 1036, "ParseEntryArray", _
                              "Duplicate " & fieldPrefix & " field: " & fieldName
                End If
                itemFields.Add fieldName, ReadJsonString(jsonText, position)

                SkipJsonWhitespace jsonText, position
                nextCharacter = Mid$(jsonText, position, 1)
                If nextCharacter = "}" Then Exit Do
                If nextCharacter <> "," Then
                    Err.Raise vbObjectError + 1037, "ParseEntryArray", _
                              "Expected ',' or '}' after a field value."
                End If
                position = position + 1
                SkipJsonWhitespace jsonText, position
            Loop

            If itemFields.Count <> 3 Then
                Err.Raise vbObjectError + 1038, "ParseEntryArray", _
                          "Each " & fieldPrefix & " entry must contain year, month, and content."
            End If
            position = position + 1

            prefix = fieldPrefix & "_" & Format$(itemNumber, "00")
            fields.Add prefix & "_year", itemFields("year")
            fields.Add prefix & "_month", itemFields("month")
            fields.Add prefix & "_content", itemFields("content")

            SkipJsonWhitespace jsonText, position
            nextCharacter = Mid$(jsonText, position, 1)
            If nextCharacter = "]" Then Exit Do
            If nextCharacter <> "," Then
                Err.Raise vbObjectError + 1039, "ParseEntryArray", _
                          "Expected ',' or ']' after an array entry."
            End If
            position = position + 1
            SkipJsonWhitespace jsonText, position
        Loop
    End If

    position = position + 1
    SkipJsonWhitespace jsonText, position
    If position <= Len(jsonText) Then
        Err.Raise vbObjectError + 1040, "ParseEntryArray", _
                  "Unexpected text after the " & fieldPrefix & " array."
    End If

    Set ParseEntryArray = fields
End Function

Private Function ReadJsonString(ByVal jsonText As String, _
                                ByRef position As Long) As String
    Dim result As String
    Dim character As String
    Dim escapedCharacter As String
    Dim hexValue As String
    Dim charCode As Long

    If Mid$(jsonText, position, 1) <> """" Then
        Err.Raise vbObjectError + 1020, "ReadJsonString", _
                  "Expected a JSON string."
    End If
    position = position + 1

    Do While position <= Len(jsonText)
        character = Mid$(jsonText, position, 1)
        position = position + 1

        If character = """" Then
            ReadJsonString = result
            Exit Function
        ElseIf character = "\" Then
            If position > Len(jsonText) Then
                Err.Raise vbObjectError + 1021, "ReadJsonString", _
                          "Incomplete escape sequence."
            End If
            escapedCharacter = Mid$(jsonText, position, 1)
            position = position + 1

            Select Case escapedCharacter
                Case """": result = result & """"
                Case "\": result = result & "\"
                Case "/": result = result & "/"
                Case "b": result = result & Chr$(8)
                Case "f": result = result & Chr$(12)
                Case "n": result = result & vbLf
                Case "r": result = result & vbCr
                Case "t": result = result & vbTab
                Case "u"
                    hexValue = Mid$(jsonText, position, 4)
                    If Not IsHexQuad(hexValue) Then
                        Err.Raise vbObjectError + 1022, "ReadJsonString", _
                                  "Invalid Unicode escape."
                    End If
                    charCode = CLng("&H" & hexValue)
                    If charCode > 32767 Then charCode = charCode - 65536
                    result = result & ChrW(charCode)
                    position = position + 4
                Case Else
                    Err.Raise vbObjectError + 1023, "ReadJsonString", _
                              "Invalid JSON escape sequence."
            End Select
        Else
            charCode = AscW(character)
            If charCode >= 0 And charCode < 32 Then
                Err.Raise vbObjectError + 1024, "ReadJsonString", _
                          "Unescaped control character in JSON string."
            End If
            result = result & character
        End If
    Loop

    Err.Raise vbObjectError + 1025, "ReadJsonString", _
              "Unterminated JSON string."
End Function

Private Function IsHexQuad(ByVal value As String) As Boolean
    Dim i As Long
    Dim character As String

    If Len(value) <> 4 Then Exit Function
    For i = 1 To 4
        character = UCase$(Mid$(value, i, 1))
        If InStr(1, "0123456789ABCDEF", character, vbBinaryCompare) = 0 Then
            Exit Function
        End If
    Next i
    IsHexQuad = True
End Function

Private Sub SkipJsonWhitespace(ByVal jsonText As String, ByRef position As Long)
    Dim character As String

    Do While position <= Len(jsonText)
        character = Mid$(jsonText, position, 1)
        Select Case character
            Case " ", vbTab, vbCr, vbLf
                position = position + 1
            Case Else
                Exit Do
        End Select
    Loop
End Sub
