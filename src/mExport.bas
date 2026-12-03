Attribute VB_Name = "mExport"
' Mesut Akcan
' https://github.com/mesutakcan/Excel-VCF-Converter
' youtube.com/mesutakcan
Option Explicit

' Export of the Data sheet to vCard 3.0 (.vcf) or CSV (.csv) formats

Private Const MAX_LISTED_ROWS As Long = 20
Private Const GOOGLE_CONTACT_LIMIT As Long = 3000

Private Enum ExportFmt
    FMT_VCF_STANDARD = 1
    FMT_GOOGLE_CSV = 2
    FMT_GOOGLE_VCF = 3
    FMT_OUTLOOK_CSV = 4
    FMT_APPLE_VCF = 5
End Enum

' Field indexes of the name parts and special fields, resolved once per export
Private mGiven As Long
Private mMiddle As Long
Private mFamily As Long
Private mPrefix As Long
Private mSuffix As Long
Private mFn As Long
Private mBday As Long
Private mOrg As Long
Private mTitle As Long
Private mRole As Long
Private mNickname As Long
Private mNote As Long
Private mCategories As Long

Private mNormalize As Boolean
Private mCountry As String
Private mTrunk As String
Private mFnLastFirst As Boolean
Private mFold As Boolean
Private mFormat As ExportFmt

Public Sub Create_vCard_File()
    Dim ws As Worksheet, fso As Object
    Dim data As Variant, outLines() As String, include() As Boolean, validRows() As Long
    Dim isVis() As Boolean, rVis As Range, aVis As Range, cel As Range
    Dim Target As Variant, path As String, ext As String, filterStr As String
    Dim firstRow As Long, lastRow As Long, lastCol As Long, nRows As Long
    Dim i As Long, stepRows As Long, saved As Long, picked As Long
    Dim noName As Long, badBirthday As Long, filtered As Long
    Dim noNameRows As String, badBirthdayRows As String
    Dim card As String, birthdayFailed As Boolean, filterOn As Boolean, selectedOnly As Boolean
    Dim isCsv As Boolean, useBom As Boolean, outputText As String
    Dim msg As String, errText As String, stage As String

    On Error GoTo ErrHandler

    LoadFields
    Set ws = DataSheet()
    If Not ActiveSheet Is ws Then ws.Activate
    stage = "init"

    firstRow = HEADER_ROW + 1
    lastCol = LastFieldCol()
    lastRow = FindLastRow(ws, firstRow, lastCol)
    If lastRow < firstRow Then
        MsgBox Txt(S_NO_DATA), vbInformation
        Exit Sub
    End If
    nRows = lastRow - firstRow + 1

    stage = "selection"
    selectedOnly = (LCase$(SettingText("export_scope")) = "selected rows")
    If selectedOnly Then
        ReDim include(1 To nRows)
        picked = MarkSelectedRows(ws, firstRow, nRows, include)
        If picked = 0 Then
            MsgBox Txt(S_NO_SELECTION), vbInformation
            Exit Sub
        End If
    End If

    stage = "format"
    mFormat = ResolveExportFormat()
    isCsv = (mFormat = FMT_GOOGLE_CSV Or mFormat = FMT_OUTLOOK_CSV)
    If isCsv Then
        ext = ".csv"
        filterStr = Txt(S_CSV_FILE_TYPE) & " (*.csv),*.csv"
    Else
        ext = ".vcf"
        filterStr = Txt(S_FILE_TYPE) & " (*.vcf),*.vcf"
    End If

    stage = "file"
    Target = Application.GetSaveAsFilename(FileFilter:=filterStr, Title:=Txt(S_SAVE_PROMPT))
    If VarType(Target) = vbBoolean Then Exit Sub
    path = CStr(Target)
    If LCase$(Right$(path, 4)) <> ext Then path = path & ext

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(path) Then
        If MsgBox(path & vbCrLf & Txt(S_FILE_EXISTS) & vbCrLf & Txt(S_OVERWRITE), vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If

    stage = "fields"
    ResolveExportFields
    LogClear
    ProgressStart

    ' Read the whole range at once; cell-by-cell access is much slower
    stage = "read"
    data = ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, lastCol)).value
    ReDim validRows(0 To nRows - 1)
    ' Rows hidden by an active AutoFilter are not exported
    filterOn = ws.FilterMode
    If filterOn Then
        ReDim isVis(1 To nRows)
        On Error Resume Next
        Set rVis = ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 1)).SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        If Not rVis Is Nothing Then
            For Each aVis In rVis.Areas
                For Each cel In aVis
                    isVis(cel.Row - firstRow + 1) = True
                Next cel
            Next aVis
        End If
    End If

    stepRows = nRows \ 100
    If stepRows < 1 Then stepRows = 1

    ' Keep screen painting enabled: ProgressUpdate redraws shapes on Data.
    ' Turning this off prevents the progress bar from being visible.
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationManual

    If Not isCsv Then ReDim outLines(0 To nRows - 1)

    stage = "convert"
    For i = 1 To nRows
        If RowIsBlank(data, i, lastCol) Then GoTo NextRow
        If selectedOnly Then
            If Not include(i) Then GoTo NextRow
        End If
        If filterOn Then
            If Not isVis(i) Then
                filtered = filtered + 1
                GoTo NextRow
            End If
        End If

        If Not RowHasIdentity(data, i) Then
            AddRowNumber noName, noNameRows, firstRow + i - 1
            LogAdd "#" & (firstRow + i - 1), vbNullString, Txt(S_R_NO_NAME), vbNullString
        Else
            If isCsv Then
                validRows(saved) = i
                saved = saved + 1
                CheckRowBirthday data, i, firstRow + i - 1, badBirthday, badBirthdayRows
            Else
                card = BuildCard(data, i, birthdayFailed)
                outLines(saved) = card
                saved = saved + 1
                If birthdayFailed Then
                    AddRowNumber badBirthday, badBirthdayRows, firstRow + i - 1
                    LogAdd "#" & (firstRow + i - 1), "BDAY", Txt(S_R_BAD_BIRTHDAY), CellText(data(i, gFldCol(mBday)))
                End If
            End If
        End If

NextRow:
        ' Redraw the progress bar about once per 1% of rows
        If i Mod stepRows = 0 Or i = nRows Then ProgressUpdate i / nRows
    Next i

    stage = "write"
    If saved > 0 Then
        ReDim Preserve validRows(0 To saved - 1)
        If isCsv Then
            If mFormat = FMT_GOOGLE_CSV Then
                outputText = BuildGoogleCsv(data, validRows)
                useBom = SettingYes("export_bom")
            Else
                outputText = BuildOutlookCsv(data, validRows)
                ' Classic Outlook requires a UTF-8 BOM to decode non-ASCII characters
                useBom = True
            End If
            SaveText path, outputText, useBom
        Else
            ReDim Preserve outLines(0 To saved - 1)
            SaveText path, Join(outLines, vbNullString), SettingYes("export_bom")
        End If
    End If

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ProgressEnd

    If saved > 0 Then
        msg = saved & " " & Txt(S_EXPORTED_TO) & vbCrLf & path
    Else
        msg = Txt(S_NO_DATA)
    End If
    If (mFormat = FMT_GOOGLE_CSV Or mFormat = FMT_GOOGLE_VCF) And saved > GOOGLE_CONTACT_LIMIT Then
        msg = msg & vbCrLf & vbCrLf & Txt(S_GOOGLE_LIMIT_WARN)
    End If
    If noName > 0 Then
        msg = msg & vbCrLf & vbCrLf & noName & " " & Txt(S_NO_NAME) & vbCrLf & Txt(S_ROW_NUMBERS) & ": " & noNameRows
    End If
    If badBirthday > 0 Then
        msg = msg & vbCrLf & vbCrLf & badBirthday & " " & Txt(S_BAD_BIRTHDAY) & vbCrLf & Txt(S_ROW_NUMBERS) & ": " & badBirthdayRows
    End If
    If filtered > 0 Then
        msg = msg & vbCrLf & vbCrLf & filtered & " " & Txt(S_FILTERED)
    End If
    stage = "log"
    If LogFlush(Txt(S_OP_EXPORT)) Then msg = msg & vbCrLf & vbCrLf & Txt(S_LOG_WRITTEN)

    If saved > 0 Then Beep
    MsgBox msg, vbInformation
    Exit Sub

ErrHandler:
    errText = Err.Description
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ProgressEnd
    MsgBox Txt(S_ERROR) & ":" & vbCrLf & errText & " [" & stage & "]", vbExclamation
End Sub

Private Function ResolveExportFormat() As ExportFmt
    Select Case LCase$(SettingText("export_format"))
        Case "google contacts (csv)": ResolveExportFormat = FMT_GOOGLE_CSV
        Case "google contacts (vcard 3.0)": ResolveExportFormat = FMT_GOOGLE_VCF
        Case "outlook (csv)": ResolveExportFormat = FMT_OUTLOOK_CSV
        Case "apple / icloud (vcard 3.0)": ResolveExportFormat = FMT_APPLE_VCF
        Case Else: ResolveExportFormat = FMT_VCF_STANDARD
    End Select
End Function

' Resolves the name and special fields and reads the export settings
Private Sub ResolveExportFields()
    mGiven = FieldIndexByFamily("N_GIVEN")
    mMiddle = FieldIndexByFamily("N_MIDDLE")
    mFamily = FieldIndexByFamily("N_FAMILY")
    mPrefix = FieldIndexByFamily("N_PREFIX")
    mSuffix = FieldIndexByFamily("N_SUFFIX")
    mFn = FieldIndexByFamily("FN")
    mBday = FieldIndexByFamily("BDAY")
    mOrg = FieldIndexByFamily("ORG")
    mTitle = FieldIndexByFamily("TITLE")
    mRole = FieldIndexByFamily("ROLE")
    mNickname = FieldIndexByFamily("NICKNAME")
    mNote = FieldIndexByFamily("NOTE")
    mCategories = FieldIndexByFamily("CATEGORIES")

    mNormalize = PhoneFormatEnabled("export")
    mCountry = SettingText("country_code")
    mTrunk = TrunkPrefix()
    mFnLastFirst = (LCase$(SettingText("fn_format")) = "last first")
    mFold = SettingYes("fold_lines")
End Sub

Private Function RowHasIdentity(ByRef data As Variant, ByVal i As Long) As Boolean
    If Len(FieldValue(data, i, mFn)) > 0 Then RowHasIdentity = True: Exit Function
    If Len(FieldValue(data, i, mGiven)) > 0 Then RowHasIdentity = True: Exit Function
    If Len(FieldValue(data, i, mMiddle)) > 0 Then RowHasIdentity = True: Exit Function
    If Len(FieldValue(data, i, mFamily)) > 0 Then RowHasIdentity = True: Exit Function
    If Len(FieldValue(data, i, mOrg)) > 0 Then RowHasIdentity = True
End Function

Private Sub CheckRowBirthday(ByRef data As Variant, ByVal i As Long, ByVal sheetRow As Long, _
                             ByRef badBirthday As Long, ByRef badBirthdayRows As String)
    Dim v As String, bday As String
    If mBday = 0 Then Exit Sub
    v = CellText(data(i, gFldCol(mBday)))
    If Len(v) = 0 Then Exit Sub
    If Not TryFormatBirthday(data(i, gFldCol(mBday)), bday) Then
        AddRowNumber badBirthday, badBirthdayRows, sheetRow
        LogAdd "#" & sheetRow, "BDAY", Txt(S_R_BAD_BIRTHDAY), v
    End If
End Sub

' Marks the data rows inside the current selection; returns how many rows were marked
Private Function MarkSelectedRows(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal nRows As Long, ByRef include() As Boolean) As Long
    Dim area As Range
    Dim r As Long, lo As Long, hi As Long, k As Long, cnt As Long

    If Not ActiveSheet Is ws Then Exit Function
    If TypeName(Selection) <> "Range" Then Exit Function
    For Each area In Selection.Areas
        lo = area.Row
        If lo < firstRow Then lo = firstRow
        hi = area.Row + area.rows.count - 1
        If hi > firstRow + nRows - 1 Then hi = firstRow + nRows - 1
        For r = lo To hi
            k = r - firstRow + 1
            If Not include(k) Then
                include(k) = True
                cnt = cnt + 1
            End If
        Next r
    Next area
    MarkSelectedRows = cnt
End Function

Private Function RowIsBlank(ByRef data As Variant, ByVal i As Long, ByVal lastCol As Long) As Boolean
    Dim c As Long
    For c = 1 To lastCol
        If Len(CellText(data(i, c))) > 0 Then Exit Function
    Next c
    RowIsBlank = True
End Function

Private Function FieldValue(ByRef data As Variant, ByVal i As Long, ByVal FieldIdx As Long) As String
    If FieldIdx = 0 Then Exit Function
    FieldValue = CellText(data(i, gFldCol(FieldIdx)))
End Function

' Builds one vCard 3.0 entry for data row i; returns "" if the row has no name and no organization
Private Function BuildCard(ByRef data As Variant, ByVal i As Long, ByRef birthdayFailed As Boolean) As String
    Dim givenName As String, middleName As String, familyName As String, prefixName As String, suffixName As String
    Dim fnValue As String, composed As String, fn As String, org As String, birthday As String
    Dim v As String, line As String, sb As String
    Dim f As Long, itemIdx As Long

    birthdayFailed = False
    givenName = FieldValue(data, i, mGiven)
    middleName = FieldValue(data, i, mMiddle)
    familyName = FieldValue(data, i, mFamily)
    prefixName = FieldValue(data, i, mPrefix)
    suffixName = FieldValue(data, i, mSuffix)
    fnValue = FieldValue(data, i, mFn)
    org = FieldValue(data, i, mOrg)

    If mFnLastFirst Then
        composed = JoinWords(familyName, givenName, middleName)
    Else
        composed = JoinWords(givenName, middleName, familyName)
    End If
    fn = fnValue
    If Len(fn) = 0 Then fn = composed
    If Len(fn) = 0 Then fn = org
    If Len(fn) = 0 Then Exit Function

    sb = "BEGIN:VCARD" & vbCrLf & "VERSION:3.0" & vbCrLf
    sb = sb & "N:" & Esc(familyName) & ";" & Esc(givenName) & ";" & Esc(middleName) & ";" & Esc(prefixName) & ";" & Esc(suffixName) & vbCrLf
    sb = sb & Folded("FN:" & Esc(fn)) & vbCrLf
    ' X-ABShowAs:COMPANY is an Apple Contacts extension; omit it for Google Contacts
    If Len(composed) = 0 And Len(fnValue) = 0 And mFormat <> FMT_GOOGLE_VCF Then
        sb = sb & "X-ABShowAs:COMPANY" & vbCrLf
    End If

    If mBday > 0 Then
        v = CellText(data(i, gFldCol(mBday)))
        If Len(v) > 0 Then
            If TryFormatBirthday(data(i, gFldCol(mBday)), birthday) Then
                sb = sb & "BDAY:" & birthday & vbCrLf
            Else
                birthdayFailed = True
            End If
        End If
    End If

    For f = 1 To gFldCount
        If gFldCol(f) > 0 Then
            Select Case gFldProp(f)
                Case "N", "FN", "BDAY"
                Case Else
                    v = CellText(data(i, gFldCol(f)))
                    If Len(v) > 0 Then
                        line = FieldLine(f, v, itemIdx)
                        If Len(line) > 0 Then sb = sb & line & vbCrLf
                    End If
            End Select
        End If
    Next f

    BuildCard = sb & "END:VCARD" & vbCrLf
End Function

' Formats one property line (folded if enabled). Uses itemN + X-ABLabel for TYPE=OTHER in Google/Apple profiles.
Private Function FieldLine(ByVal f As Long, ByVal v As String, ByRef itemIdx As Long) As String
    Dim prop As String, params As String, prefix As String, valOut As String
    Dim useItemLabel As Boolean

    prop = gFldProp(f)
    params = gFldParams(f)

    If (mFormat = FMT_GOOGLE_VCF Or mFormat = FMT_APPLE_VCF) Then
        If InStr(1, params, "TYPE=OTHER", vbTextCompare) > 0 And (prop = "TEL" Or prop = "EMAIL" Or prop = "ADR") Then
            useItemLabel = True
        End If
    End If

    Select Case prop
        Case "ADR"
            valOut = ";;" & Esc(v) & ";;;;"
        Case "URL"
            valOut = Replace(Replace(v, vbCr, vbNullString), vbLf, vbNullString)
        Case "CATEGORIES"
            valOut = EscCategories(v)
            If Len(valOut) = 0 Then Exit Function
        Case "TEL"
            If mNormalize Then v = NormalizePhone(v, mCountry, mTrunk)
            valOut = Esc(v)
        Case Else
            valOut = Esc(v)
    End Select

    If useItemLabel Then
        itemIdx = itemIdx + 1
        If mFormat = FMT_APPLE_VCF Then
            FieldLine = Folded("item" & itemIdx & "." & prop & ":" & valOut) & vbCrLf & "item" & itemIdx & ".X-ABLabel:_$!<Other>!$_"
        Else
            FieldLine = Folded("item" & itemIdx & "." & prop & ":" & valOut) & vbCrLf & "item" & itemIdx & ".X-ABLabel:Other"
        End If
    Else
        prefix = prop
        If mFormat = FMT_GOOGLE_VCF And prop = "EMAIL" Then
            params = Replace(params, ";TYPE=INTERNET", vbNullString, , , vbTextCompare)
        End If
        If Len(params) > 0 Then prefix = prefix & ";" & params
        FieldLine = Folded(prefix & ":" & valOut)
    End If
End Function

Private Function Folded(ByVal line As String) As String
    If mFold Then
        Folded = FoldLine(line)
    Else
        Folded = line
    End If
End Function

' ---- CSV Helpers ----

Private Function CsvCell(ByVal s As String) As String
    If InStr(s, """") > 0 Or InStr(s, ",") > 0 Or InStr(s, vbCr) > 0 Or InStr(s, vbLf) > 0 Then
        CsvCell = """" & Replace(s, """", """""") & """"
    Else
        CsvCell = s
    End If
End Function

Private Function CsvRow(ByRef cols() As String) As String
    Dim k As Long, res As String
    For k = LBound(cols) To UBound(cols)
        If k > LBound(cols) Then res = res & ","
        res = res & CsvCell(cols(k))
    Next k
    CsvRow = res
End Function

Private Function FamilyLabel(ByVal family As String) As String
    Select Case family
        Case "TEL|CELL": FamilyLabel = "Mobile"
        Case "TEL|HOME", "EMAIL|HOME", "ADR|HOME": FamilyLabel = "Home"
        Case "TEL|WORK", "EMAIL|WORK", "ADR|WORK": FamilyLabel = "Work"
        Case "TEL|WORKFAX": FamilyLabel = "Work Fax"
        Case "TEL|HOMEFAX": FamilyLabel = "Home Fax"
        Case "TEL|OTHER", "EMAIL|OTHER", "ADR|OTHER": FamilyLabel = "Other"
        Case Else: FamilyLabel = vbNullString
    End Select
End Function

Private Function IsProp(ByVal f As Long, ByVal p As String) As Boolean
    IsProp = (gFldProp(f) = p)
End Function

Private Function IsEmailField(ByVal f As Long) As Boolean
    IsEmailField = IsProp(f, "EMAIL")
End Function

Private Function IsTelField(ByVal f As Long) As Boolean
    IsTelField = IsProp(f, "TEL")
End Function

Private Function IsAdrField(ByVal f As Long) As Boolean
    IsAdrField = IsProp(f, "ADR")
End Function

Private Function IsUrlField(ByVal f As Long) As Boolean
    IsUrlField = IsProp(f, "URL")
End Function

Private Function IsStandardMappedField(ByVal f As Long) As Boolean
    Select Case gFldFamily(f)
        Case "N_GIVEN", "N_MIDDLE", "N_FAMILY", "N_PREFIX", "N_SUFFIX", "FN", _
             "BDAY", "ORG", "TITLE", "ROLE", "NICKNAME", "NOTE", "CATEGORIES"
            IsStandardMappedField = True
        Case Else
            IsStandardMappedField = IsEmailField(f) Or IsTelField(f) Or IsAdrField(f) Or IsUrlField(f)
    End Select
End Function

Private Function FormatGoogleLabels(ByVal s As String) As String
    Dim parts() As String, k As Long, item As String, res As String
    parts = Split(s, ",")
    For k = LBound(parts) To UBound(parts)
        item = Trim$(parts(k))
        If Len(item) > 0 Then
            If Len(res) > 0 Then res = res & " ::: "
            res = res & item
        End If
    Next k
    FormatGoogleLabels = res
End Function

Private Function FormatOutlookCategories(ByVal s As String) As String
    Dim parts() As String, k As Long, item As String, res As String
    parts = Split(s, ",")
    For k = LBound(parts) To UBound(parts)
        item = Trim$(parts(k))
        If Len(item) > 0 Then
            If Len(res) > 0 Then res = res & ";"
            res = res & item
        End If
    Next k
    FormatOutlookCategories = res
End Function

' Builds CSV matching Google Contacts Import Template_.xlsx
Private Function BuildGoogleCsv(ByRef data As Variant, ByRef validRows() As Long) As String
    Dim maxEmail As Long, maxPhone As Long, maxAdr As Long, maxUrl As Long, maxCustom As Long
    Dim rIdx As Long, r As Long, f As Long
    Dim cEmail As Long, cPhone As Long, cAdr As Long, cUrl As Long, cCustom As Long
    Dim customFields() As Long, nCustom As Long
    Dim totalCols As Long, col As Long, k As Long
    Dim hdr() As String, rowVals() As String, lines() As String
    Dim v As String, bday As String

    ReDim customFields(1 To gFldCount)
    For f = 1 To gFldCount
        If gFldCol(f) > 0 Then
            If Not IsStandardMappedField(f) Then
                nCustom = nCustom + 1
                customFields(nCustom) = f
            End If
        End If
    Next f

    ' Determine max simultaneous multi-value slots across exported rows (at least 1 for template compatibility)
    maxEmail = 1: maxPhone = 1: maxAdr = 1: maxUrl = 1
    For rIdx = LBound(validRows) To UBound(validRows)
        r = validRows(rIdx)
        cEmail = 0: cPhone = 0: cAdr = 0: cUrl = 0: cCustom = 0
        For f = 1 To gFldCount
            If gFldCol(f) > 0 Then
                If Len(CellText(data(r, gFldCol(f)))) > 0 Then
                    If IsEmailField(f) Then
                        cEmail = cEmail + 1
                    ElseIf IsTelField(f) Then
                        cPhone = cPhone + 1
                    ElseIf IsAdrField(f) Then
                        cAdr = cAdr + 1
                    ElseIf IsUrlField(f) Then
                        cUrl = cUrl + 1
                    ElseIf Not IsStandardMappedField(f) Then
                        cCustom = cCustom + 1
                    End If
                End If
            End If
        Next f
        If cEmail > maxEmail Then maxEmail = cEmail
        If cPhone > maxPhone Then maxPhone = cPhone
        If cAdr > maxAdr Then maxAdr = cAdr
        If cUrl > maxUrl Then maxUrl = cUrl
        If cCustom > maxCustom Then maxCustom = cCustom
    Next rIdx

    totalCols = 7 + (maxEmail * 2) + (maxPhone * 2) + (maxAdr * 8) + 4 + (maxUrl * 2) + (maxCustom * 2) + 2
    ReDim hdr(0 To totalCols - 1)
    col = 0
    hdr(col) = "Name Prefix": col = col + 1
    hdr(col) = "First Name": col = col + 1
    hdr(col) = "Middle Name": col = col + 1
    hdr(col) = "Last Name": col = col + 1
    hdr(col) = "Name Suffix": col = col + 1
    hdr(col) = "Nickname": col = col + 1
    hdr(col) = "File As": col = col + 1

    For k = 1 To maxEmail
        hdr(col) = "E-mail " & k & " - Label": col = col + 1
        hdr(col) = "E-mail " & k & " - Value": col = col + 1
    Next k
    For k = 1 To maxPhone
        hdr(col) = "Phone " & k & " - Label": col = col + 1
        hdr(col) = "Phone " & k & " - Value": col = col + 1
    Next k
    For k = 1 To maxAdr
        hdr(col) = "Address " & k & " - Label": col = col + 1
        hdr(col) = "Address " & k & " - Country": col = col + 1
        hdr(col) = "Address " & k & " - Street": col = col + 1
        hdr(col) = "Address " & k & " - Extended Address": col = col + 1
        hdr(col) = "Address " & k & " - City": col = col + 1
        hdr(col) = "Address " & k & " - Region": col = col + 1
        hdr(col) = "Address " & k & " - Postal Code": col = col + 1
        hdr(col) = "Address " & k & " - PO Box": col = col + 1
    Next k
    hdr(col) = "Organization Name": col = col + 1
    hdr(col) = "Organization Title": col = col + 1
    hdr(col) = "Organization Department": col = col + 1
    hdr(col) = "Birthday": col = col + 1
    For k = 1 To maxUrl
        hdr(col) = "Website " & k & " - Label": col = col + 1
        hdr(col) = "Website " & k & " - Value": col = col + 1
    Next k
    For k = 1 To maxCustom
        hdr(col) = "Custom Field " & k & " - Label": col = col + 1
        hdr(col) = "Custom Field " & k & " - Value": col = col + 1
    Next k
    hdr(col) = "Notes": col = col + 1
    hdr(col) = "Labels": col = col + 1

    ReDim lines(0 To UBound(validRows) + 1)
    lines(0) = CsvRow(hdr)

    For rIdx = LBound(validRows) To UBound(validRows)
        r = validRows(rIdx)
        ReDim rowVals(0 To totalCols - 1)
        col = 0
        rowVals(col) = FieldValue(data, r, mPrefix): col = col + 1
        rowVals(col) = FieldValue(data, r, mGiven): col = col + 1
        rowVals(col) = FieldValue(data, r, mMiddle): col = col + 1
        rowVals(col) = FieldValue(data, r, mFamily): col = col + 1
        rowVals(col) = FieldValue(data, r, mSuffix): col = col + 1
        rowVals(col) = FieldValue(data, r, mNickname): col = col + 1
        rowVals(col) = FieldValue(data, r, mFn): col = col + 1

        ' Emails
        cEmail = 0
        For f = 1 To gFldCount
            If gFldCol(f) > 0 And IsEmailField(f) Then
                v = CellText(data(r, gFldCol(f)))
                If Len(v) > 0 Then
                    rowVals(col + cEmail * 2) = FamilyLabel(gFldFamily(f))
                    rowVals(col + cEmail * 2 + 1) = v
                    cEmail = cEmail + 1
                End If
            End If
        Next f
        col = col + maxEmail * 2

        ' Phones
        cPhone = 0
        For f = 1 To gFldCount
            If gFldCol(f) > 0 And IsTelField(f) Then
                v = CellText(data(r, gFldCol(f)))
                If Len(v) > 0 Then
                    If mNormalize Then v = NormalizePhone(v, mCountry, mTrunk)
                    rowVals(col + cPhone * 2) = FamilyLabel(gFldFamily(f))
                    rowVals(col + cPhone * 2 + 1) = v
                    cPhone = cPhone + 1
                End If
            End If
        Next f
        col = col + maxPhone * 2

        ' Addresses (Label + Street)
        cAdr = 0
        For f = 1 To gFldCount
            If gFldCol(f) > 0 And IsAdrField(f) Then
                v = CellText(data(r, gFldCol(f)))
                If Len(v) > 0 Then
                    rowVals(col + cAdr * 8) = FamilyLabel(gFldFamily(f))
                    rowVals(col + cAdr * 8 + 2) = v
                    cAdr = cAdr + 1
                End If
            End If
        Next f
        col = col + maxAdr * 8

        rowVals(col) = FieldValue(data, r, mOrg): col = col + 1
        rowVals(col) = FieldValue(data, r, mTitle): col = col + 1
        rowVals(col) = FieldValue(data, r, mRole): col = col + 1

        If mBday > 0 Then
            v = CellText(data(r, gFldCol(mBday)))
            If Len(v) > 0 Then
                If TryFormatBirthday(data(r, gFldCol(mBday)), bday) Then rowVals(col) = bday
            End If
        End If
        col = col + 1

        ' Websites
        cUrl = 0
        For f = 1 To gFldCount
            If gFldCol(f) > 0 And IsUrlField(f) Then
                v = CellText(data(r, gFldCol(f)))
                If Len(v) > 0 Then
                    rowVals(col + cUrl * 2) = "Website"
                    rowVals(col + cUrl * 2 + 1) = v
                    cUrl = cUrl + 1
                End If
            End If
        Next f
        col = col + maxUrl * 2

        ' Custom fields
        cCustom = 0
        For k = 1 To nCustom
            f = customFields(k)
            v = CellText(data(r, gFldCol(f)))
            If Len(v) > 0 Then
                rowVals(col + cCustom * 2) = gFldHdrEN(f)
                rowVals(col + cCustom * 2 + 1) = v
                cCustom = cCustom + 1
            End If
        Next k
        col = col + maxCustom * 2

        rowVals(col) = FieldValue(data, r, mNote): col = col + 1
        rowVals(col) = FormatGoogleLabels(FieldValue(data, r, mCategories)): col = col + 1

        lines(rIdx + 1) = CsvRow(rowVals)
    Next rIdx

    BuildGoogleCsv = Join(lines, vbCrLf) & vbCrLf
End Function

' Builds CSV compatible with Microsoft Outlook (Classic and New Outlook)
Private Function BuildOutlookCsv(ByRef data As Variant, ByRef validRows() As Long) As String
    Dim hdr() As String, rowVals() As String, lines() As String
    Dim rIdx As Long, r As Long, f As Long
    Dim v As String, bday As String, extraNotes As String
    Dim cWork As Long, cHome As Long, cCell As Long, cOtherTel As Long
    Dim cWorkFax As Long, cHomeFax As Long, cEmail As Long
    Dim hasWorkAdr As Boolean, hasHomeAdr As Boolean, hasOtherAdr As Boolean, hasUrl As Boolean

    ReDim hdr(0 To 25)
    hdr(0) = "Title"
    hdr(1) = "First Name"
    hdr(2) = "Middle Name"
    hdr(3) = "Last Name"
    hdr(4) = "Suffix"
    hdr(5) = "Company"
    hdr(6) = "Department"
    hdr(7) = "Job Title"
    hdr(8) = "Business Street"
    hdr(9) = "Home Street"
    hdr(10) = "Other Street"
    hdr(11) = "Business Phone"
    hdr(12) = "Business Phone 2"
    hdr(13) = "Business Fax"
    hdr(14) = "Home Phone"
    hdr(15) = "Home Phone 2"
    hdr(16) = "Home Fax"
    hdr(17) = "Mobile Phone"
    hdr(18) = "Other Phone"
    hdr(19) = "E-mail Address"
    hdr(20) = "E-mail 2 Address"
    hdr(21) = "E-mail 3 Address"
    hdr(22) = "Web Page"
    hdr(23) = "Birthday"
    hdr(24) = "Categories"
    hdr(25) = "Notes"

    ReDim lines(0 To UBound(validRows) + 1)
    lines(0) = CsvRow(hdr)

    For rIdx = LBound(validRows) To UBound(validRows)
        r = validRows(rIdx)
        ReDim rowVals(0 To 25)
        rowVals(0) = FieldValue(data, r, mPrefix)
        rowVals(1) = FieldValue(data, r, mGiven)
        rowVals(2) = FieldValue(data, r, mMiddle)
        rowVals(3) = FieldValue(data, r, mFamily)
        rowVals(4) = FieldValue(data, r, mSuffix)
        rowVals(5) = FieldValue(data, r, mOrg)
        rowVals(6) = FieldValue(data, r, mRole)
        rowVals(7) = FieldValue(data, r, mTitle)

        cWork = 0: cHome = 0: cCell = 0: cOtherTel = 0: cWorkFax = 0: cHomeFax = 0: cEmail = 0
        hasWorkAdr = False: hasHomeAdr = False: hasOtherAdr = False: hasUrl = False
        extraNotes = FieldValue(data, r, mNote)

        For f = 1 To gFldCount
            If gFldCol(f) > 0 Then
                v = CellText(data(r, gFldCol(f)))
                If Len(v) > 0 Then
                    If IsTelField(f) Then
                        If mNormalize Then v = NormalizePhone(v, mCountry, mTrunk)
                        Select Case gFldFamily(f)
                            Case "TEL|WORK"
                                If cWork = 0 Then rowVals(11) = v Else If cWork = 1 Then rowVals(12) = v Else AppendNote extraNotes, gFldHdrEN(f), v
                                cWork = cWork + 1
                            Case "TEL|WORKFAX"
                                If cWorkFax = 0 Then rowVals(13) = v Else AppendNote extraNotes, gFldHdrEN(f), v
                                cWorkFax = cWorkFax + 1
                            Case "TEL|HOME"
                                If cHome = 0 Then rowVals(14) = v Else If cHome = 1 Then rowVals(15) = v Else AppendNote extraNotes, gFldHdrEN(f), v
                                cHome = cHome + 1
                            Case "TEL|HOMEFAX"
                                If cHomeFax = 0 Then rowVals(16) = v Else AppendNote extraNotes, gFldHdrEN(f), v
                                cHomeFax = cHomeFax + 1
                            Case "TEL|CELL"
                                If cCell = 0 Then rowVals(17) = v Else AppendNote extraNotes, gFldHdrEN(f), v
                                cCell = cCell + 1
                            Case Else
                                If cOtherTel = 0 Then rowVals(18) = v Else AppendNote extraNotes, gFldHdrEN(f), v
                                cOtherTel = cOtherTel + 1
                        End Select
                    ElseIf IsEmailField(f) Then
                        If cEmail = 0 Then
                            rowVals(19) = v
                        ElseIf cEmail = 1 Then
                            rowVals(20) = v
                        ElseIf cEmail = 2 Then
                            rowVals(21) = v
                        Else
                            AppendNote extraNotes, gFldHdrEN(f), v
                        End If
                        cEmail = cEmail + 1
                    ElseIf IsAdrField(f) Then
                        Select Case gFldFamily(f)
                            Case "ADR|WORK"
                                If Not hasWorkAdr Then rowVals(8) = v: hasWorkAdr = True Else AppendNote extraNotes, gFldHdrEN(f), v
                            Case "ADR|HOME"
                                If Not hasHomeAdr Then rowVals(9) = v: hasHomeAdr = True Else AppendNote extraNotes, gFldHdrEN(f), v
                            Case Else
                                If Not hasOtherAdr Then rowVals(10) = v: hasOtherAdr = True Else AppendNote extraNotes, gFldHdrEN(f), v
                        End Select
                    ElseIf IsUrlField(f) Then
                        If Not hasUrl Then rowVals(22) = v: hasUrl = True Else AppendNote extraNotes, gFldHdrEN(f), v
                    ElseIf Not IsStandardMappedField(f) Then
                        AppendNote extraNotes, gFldHdrEN(f), v
                    End If
                End If
            End If
        Next f

        If mBday > 0 Then
            v = CellText(data(r, gFldCol(mBday)))
            If Len(v) > 0 Then
                If TryFormatBirthday(data(r, gFldCol(mBday)), bday) Then rowVals(23) = bday
            End If
        End If

        rowVals(24) = FormatOutlookCategories(FieldValue(data, r, mCategories))
        rowVals(25) = extraNotes

        lines(rIdx + 1) = CsvRow(rowVals)
    Next rIdx

    BuildOutlookCsv = Join(lines, vbCrLf) & vbCrLf
End Function

Private Sub AppendNote(ByRef notes As String, ByVal label As String, ByVal v As String)
    If Len(notes) > 0 Then notes = notes & vbLf
    notes = notes & label & ": " & v
End Sub

' Counts a row but keeps only the first MAX_LISTED_ROWS numbers for display
Private Sub AddRowNumber(ByRef n As Long, ByRef list As String, ByVal r As Long)
    n = n + 1
    If n <= MAX_LISTED_ROWS Then
        If Len(list) > 0 Then list = list & ", "
        list = list & r
    ElseIf n = MAX_LISTED_ROWS + 1 Then
        list = list & ", ..."
    End If
End Sub
