Attribute VB_Name = "QuoteLetter"
'===============================================================================
' QuoteLetter - builds the client quote submission letter from "Quote Details"
'
'   GenerateQuoteLetter   : the button macro. Fills the Word template and saves
'                           "EWS Quote Letter - <workbook name>.docx" and .pdf
'                           in the same folder as this workbook.
'   AddQuoteLetterButton  : run once to put a "Generate Quote Letter" button on
'                           Quote Details (copies the style of "Update Job Ref").
'
' Needs Microsoft Word. No VBA references to set (Word is late bound).
' Template: "EWS Quote Letter Template.dotx" beside the workbook, or in
' TEMPLATE_FOLDER below. Edit inclusions, exclusions, lead time and T&Cs in the
' template itself; the {{TAGS}} are filled by this macro.
'===============================================================================
Option Explicit

' ---- Settings ----------------------------------------------------------------
Private Const TEMPLATE_NAME As String = "EWS Quote Letter Template.dotx"
' Optional fixed folder for the template, e.g. "C:\Templates". Leave "" to look
' beside the workbook only (and then ask).
Private Const TEMPLATE_FOLDER As String = ""
Private Const OUTPUT_PREFIX As String = "EWS Quote Letter - "
Private Const DETAILS_SHEET As String = "Quote Details"
Private Const FIRST_ITEM_ROW As Long = 15     ' pricing table on Quote Details
Private Const LAST_ITEM_ROW As Long = 72
Private Const SHEET_PWD As String = ""

' ---- Word constants (late binding) -------------------------------------------
Private Const wdFindStop As Long = 0
Private Const wdCollapseEnd As Long = 0
Private Const wdFormatXMLDocument As Long = 12
Private Const wdExportFormatPDF As Long = 17
Private Const wdDoNotSaveChanges As Long = 0

Private Type QuoteItem
    Desc As String
    Qty As Double
    Unit As Double
    Cost As Double
End Type

'===============================================================================
Public Sub GenerateQuoteLetter()
    Dim ws As Worksheet
    Dim items() As QuoteItem, n As Long
    Dim refNo As String, jobName As String, contact As String, company As String
    Dim position As String, phone As String, priceType As String
    Dim signer As String, signerRole As String, signerEmail As String, signerPhone As String
    Dim emailTitle As String, received As String
    Dim baseName As String, outFolder As String, docxPath As String, pdfPath As String
    Dim tplPath As String, missing As String
    Dim wd As Object, doc As Object, tbl As Object
    Dim createdWord As Boolean, total As Double, k As Long

    Set ws = ThisWorkbook.Worksheets(DETAILS_SHEET)
    baseName = Left$(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".") - 1)

    ' ---- 1. Read Quote Details (by the labels in column B) ----
    refNo = Detail(ws, "EWS Reference #")
    jobName = Detail(ws, "Job Name")
    contact = Detail(ws, "Client Job Owner")
    company = Detail(ws, "Company")
    position = Detail(ws, "Job Owner Position")
    phone = Detail(ws, "Job Owner Phone")
    signer = Detail(ws, "EWS Job Owner")
    signerRole = Detail(ws, "EWS Role")
    signerEmail = Detail(ws, "EWS Email")
    signerPhone = Detail(ws, "EWS Phone")
    priceType = PriceWording(Detail(ws, "Price type"))
    ' Optional rows: add them to Quote Details to skip the prompts below
    emailTitle = Detail(ws, "Client Email Title")
    received = Detail(ws, "Drawings Received")

    ' Fall back to the file name "Q60393 - ORE - C5340 J72033 Vibrating Feeder"
    If refNo = "" Then refNo = NamePart(baseName, 0)
    If jobName = "" Then jobName = NamePart(baseName, 2)

    If refNo = "" Then missing = missing & vbLf & "  - EWS Reference #"
    If jobName = "" Then missing = missing & vbLf & "  - Job Name"
    If contact = "" Then missing = missing & vbLf & "  - Client Job Owner"
    If company = "" Then missing = missing & vbLf & "  - Company"
    If signer = "" Then missing = missing & vbLf & "  - EWS Job Owner (signs the letter)"
    If missing <> "" Then
        If MsgBox("These Quote Details are blank:" & missing & vbLf & vbLf & _
                  "Make the letter anyway?", vbExclamation + vbYesNo, "Quote Letter") = vbNo Then Exit Sub
    End If

    ' ---- 2. Pricing table ----
    n = ReadItems(ws, items, total)
    If n = 0 Then
        MsgBox "There are no priced items in the Quote Details table (rows " & _
               FIRST_ITEM_ROW & "-" & LAST_ITEM_ROW & ").", vbExclamation, "Quote Letter"
        Exit Sub
    End If

    ' ---- 3. The two facts the workbook does not hold ----
    If emailTitle = "" Then
        emailTitle = InputBox("Title of the client's email that sent the drawings:", _
                              "Quote Letter", UCase$(jobName))
        If StrPtr(emailTitle) = 0 Then Exit Sub          ' Cancel
    End If
    If received = "" Then
        received = InputBox("Date the drawings were received (d/mm/yyyy)." & vbLf & _
                            "Leave blank to leave the date out of the letter.", "Quote Letter")
        If StrPtr(received) = 0 Then Exit Sub
    End If
    received = AuDate(received)

    ' ---- 4. Where to save, and the template ----
    outFolder = LocalFolder(ThisWorkbook.Path)
    If outFolder = "" Then Exit Sub
    docxPath = outFolder & "\" & OUTPUT_PREFIX & baseName & ".docx"
    pdfPath = outFolder & "\" & OUTPUT_PREFIX & baseName & ".pdf"
    If Dir$(docxPath) <> "" Or Dir$(pdfPath) <> "" Then
        If MsgBox("A quote letter for this job already exists:" & vbLf & docxPath & vbLf & vbLf & _
                  "Replace it?  (No saves a new copy with the time in its name.)", _
                  vbQuestion + vbYesNo, "Quote Letter") = vbNo Then
            docxPath = Replace(docxPath, ".docx", " " & Format$(Now, "yyyy-mm-dd hhnn") & ".docx")
            pdfPath = Replace(pdfPath, ".pdf", " " & Format$(Now, "yyyy-mm-dd hhnn") & ".pdf")
        End If
    End If
    tplPath = FindTemplate(outFolder)
    If tplPath = "" Then Exit Sub

    ' ---- 5. Build the letter in Word ----
    Application.StatusBar = "Building quote letter..."
    On Error GoTo Fail
    Set wd = GetWord(createdWord)
    Set doc = wd.Documents.Add(Template:=tplPath)

    Tag doc, "{{DATE}}", Format$(Date, "d mmmm yyyy")
    Tag doc, "{{REF}}", refNo
    Tag doc, "{{CONTACT}}", contact
    Tag doc, "{{COMPANY}}", company
    TagOrDropParagraph doc, "{{POSITION}}", position
    TagOrDropParagraph doc, "{{PHONE}}", phone
    Tag doc, "{{JOB_NAME}}", jobName
    Tag doc, "{{PRICE_TYPE}}", priceType
    Tag doc, "{{EMAIL_TITLE}}", emailTitle
    If received = "" Then
        Tag doc, " received on {{RECEIVED}}", ""
    Else
        Tag doc, "{{RECEIVED}}", received
    End If
    Tag doc, "{{SIGNER}}", signer
    Tag doc, "{{SIGNER_ROLE}}", signerRole
    Tag doc, "{{SIGNER_PHONE}}", signerPhone
    TagEmail doc, "{{SIGNER_EMAIL}}", signerEmail

    ' Pricing table: row 1 header, row 2 item template, last row total
    Set tbl = doc.Tables(1)
    If n > 1 Then
        tbl.Rows(2).Select
        wd.Selection.InsertRowsBelow n - 1         ' copies row 2's formatting
    End If
    For k = 1 To n
        SetCell tbl, k + 1, 1, CStr(k)
        SetCell tbl, k + 1, 2, items(k).Desc
        SetCell tbl, k + 1, 3, Format$(items(k).Qty, "General Number")
        SetCell tbl, k + 1, 4, Money(items(k).Unit)
        SetCell tbl, k + 1, 5, Money(items(k).Cost)
    Next k
    Tag doc, "{{TOTAL}}", Money(total)
    doc.Range(0, 0).Select

    ' ---- 6. Save Word + PDF beside the workbook ----
    doc.SaveAs2 Filename:=docxPath, FileFormat:=wdFormatXMLDocument
    doc.ExportAsFixedFormat OutputFileName:=pdfPath, ExportFormat:=wdExportFormatPDF, _
                            OpenAfterExport:=False
    wd.Visible = True
    wd.Activate
    Application.StatusBar = False

    MsgBox "Quote letter saved:" & vbLf & docxPath & vbLf & pdfPath & vbLf & vbLf & _
           "It is open in Word to check or print.", vbInformation, "Quote Letter"
    Exit Sub

Fail:
    Application.StatusBar = False
    MsgBox "The quote letter could not be made:" & vbLf & Err.Description & vbLf & vbLf & _
           "If the letter is already open in Word, close it and try again.", _
           vbCritical, "Quote Letter"
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close wdDoNotSaveChanges
    If createdWord Then wd.Quit Else wd.Visible = True
End Sub

'===============================================================================
' Run once: adds the "Generate Quote Letter" button under "Update Job Ref".
Public Sub AddQuoteLetterButton()
    Dim ws As Worksheet, src As Shape, shp As Shape, wasProtected As Boolean
    Set ws = ThisWorkbook.Worksheets(DETAILS_SHEET)
    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=SHEET_PWD

    On Error Resume Next
    ws.Shapes("btnQuoteLetter").Delete
    Set src = ws.Shapes("Rectangle: Rounded Corners 1")      ' "Update Job Ref"
    On Error GoTo 0

    If src Is Nothing Then
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("G4").Left, _
                                     ws.Range("G4").Top, 120, 30)
    Else
        Set shp = src.Duplicate
        shp.Left = src.Left
        shp.Top = src.Top + src.Height + 12
    End If
    shp.Name = "btnQuoteLetter"
    shp.TextFrame2.TextRange.Text = "Generate Quote Letter"
    shp.OnAction = "GenerateQuoteLetter"

    If wasProtected Then ws.Protect Password:=SHEET_PWD
    MsgBox "Button added to " & DETAILS_SHEET & ". Save the workbook to keep it.", vbInformation
End Sub

'===============================================================================
' Helpers
'===============================================================================

' Value in column C for the label in column B (rows 1-14), as displayed.
Private Function Detail(ws As Worksheet, ByVal label As String) As String
    Dim r As Long, v As Variant
    For r = 1 To 14
        If StrComp(Trim$(CStr(ws.Cells(r, 2).Text)), label, vbTextCompare) = 0 Then
            v = ws.Cells(r, 3).Value
            If IsError(v) Then Exit Function
            Detail = Trim$(ws.Cells(r, 3).Text)
            If Left$(Detail, 1) = "#" Then Detail = Trim$(CStr(v))   ' column too narrow
            Exit Function
        End If
    Next r
End Function

' Part of "Q60393 - ORE - C5340 J72033 Vibrating Feeder": 0 = ref, 1 = client,
' 2 = the rest (job name).
Private Function NamePart(ByVal fileBase As String, ByVal idx As Long) As String
    Dim p As Variant, i As Long, s As String
    p = Split(fileBase, " - ")
    If idx > UBound(p) Then Exit Function
    If idx < 2 Then
        NamePart = Trim$(p(idx))
    Else
        For i = 2 To UBound(p)
            s = s & IIf(s = "", "", " - ") & p(i)
        Next i
        NamePart = Trim$(s)
    End If
End Function

' Wording used in "our ... for the fabrication of the subject job".
Private Function PriceWording(ByVal priceType As String) As String
    Select Case LCase$(Trim$(priceType))
        Case "", "fixed lump sum": PriceWording = "Fixed Price Quotation"
        Case "estimate": PriceWording = "Estimate"
        Case "budget estimate": PriceWording = "Budget Estimate"
        Case "rates": PriceWording = "Schedule of Rates"
        Case "cost+", "cost +", "cost plus": PriceWording = "Cost Plus Quotation"
        Case Else: PriceWording = priceType & " Quotation"
    End Select
End Function

Private Function ReadItems(ws As Worksheet, items() As QuoteItem, total As Double) As Long
    Dim r As Long, n As Long, desc As String, cost As Variant, qty As Variant
    ReDim items(1 To LAST_ITEM_ROW - FIRST_ITEM_ROW + 1)
    total = 0
    For r = FIRST_ITEM_ROW To LAST_ITEM_ROW
        desc = Trim$(CStr(ws.Cells(r, 2).Text))
        cost = ws.Cells(r, 5).Value
        If desc <> "" And Not IsError(cost) Then
            If IsNumeric(cost) And Not IsEmpty(cost) Then
                If CDbl(cost) <> 0 Then
                    qty = ws.Cells(r, 3).Value
                    n = n + 1
                    items(n).Desc = desc
                    items(n).Qty = 1
                    If Not IsError(qty) Then
                        If IsNumeric(qty) And Not IsEmpty(qty) Then
                            If CDbl(qty) > 0 Then items(n).Qty = CDbl(qty)
                        End If
                    End If
                    items(n).Cost = CDbl(cost)
                    items(n).Unit = items(n).Cost / items(n).Qty
                    total = total + items(n).Cost
                End If
            End If
        End If
    Next r
    ReadItems = n
End Function

Private Function Money(ByVal v As Double) As String
    Money = "$" & Format$(v, "#,##0.00")
End Function

' Accepts 9/12/2026, 9-12-26, 2026-12-09 etc.; returns d/mm/yyyy (Australian).
Private Function AuDate(ByVal s As String) As String
    Dim p As Variant, d As Date
    s = Trim$(Replace(Replace(s, "-", "/"), ".", "/"))
    If s = "" Then Exit Function
    p = Split(s, "/")
    On Error GoTo AsTyped
    If UBound(p) = 2 Then
        If Len(p(0)) = 4 Then
            d = DateSerial(CInt(p(0)), CInt(p(1)), CInt(p(2)))           ' yyyy/mm/dd
        Else
            If Len(p(2)) = 2 Then p(2) = "20" & p(2)
            d = DateSerial(CInt(p(2)), CInt(p(1)), CInt(p(0)))           ' d/mm/yyyy
        End If
        AuDate = Format$(d, "d/mm/yyyy")
        Exit Function
    End If
AsTyped:
    AuDate = s
End Function

' Replace every copy of a tag in the letter body.
Private Sub Tag(doc As Object, ByVal tagText As String, ByVal value As String)
    Dim rng As Object
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Text = tagText
        .MatchCase = True
        .MatchWildcards = False
        .Forward = True
        .Wrap = wdFindStop
    End With
    Do While rng.Find.Execute
        rng.Text = value
        rng.Collapse wdCollapseEnd
    Loop
End Sub

' Fill a tag; if the value is blank, remove its whole line (e.g. no phone).
Private Sub TagOrDropParagraph(doc As Object, ByVal tagText As String, ByVal value As String)
    Dim rng As Object
    If value <> "" Then
        Tag doc, tagText, value
        Exit Sub
    End If
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Text = tagText
        .MatchCase = True
        .Forward = True
        .Wrap = wdFindStop
    End With
    If rng.Find.Execute Then rng.Paragraphs(1).Range.Delete
End Sub

' Fill the email tag and make it a clickable mailto: link.
Private Sub TagEmail(doc As Object, ByVal tagText As String, ByVal email As String)
    Dim rng As Object
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Text = tagText
        .MatchCase = True
        .Forward = True
        .Wrap = wdFindStop
    End With
    If Not rng.Find.Execute Then Exit Sub
    rng.Text = email
    If email <> "" Then doc.Hyperlinks.Add Anchor:=rng, Address:="mailto:" & email, _
                                           TextToDisplay:=email
End Sub

Private Sub SetCell(tbl As Object, ByVal r As Long, ByVal c As Long, ByVal s As String)
    tbl.Cell(r, c).Range.Text = s
End Sub

Private Function GetWord(created As Boolean) As Object
    On Error Resume Next
    Set GetWord = GetObject(, "Word.Application")
    On Error GoTo 0
    If GetWord Is Nothing Then
        Set GetWord = CreateObject("Word.Application")
        created = True
    End If
End Function

Private Function FindTemplate(ByVal outFolder As String) As String
    Dim f As Variant
    If Dir$(outFolder & "\" & TEMPLATE_NAME) <> "" Then
        FindTemplate = outFolder & "\" & TEMPLATE_NAME
    ElseIf TEMPLATE_FOLDER <> "" And Dir$(TEMPLATE_FOLDER & "\" & TEMPLATE_NAME) <> "" Then
        FindTemplate = TEMPLATE_FOLDER & "\" & TEMPLATE_NAME
    Else
        f = Application.GetOpenFilename("Word template (*.dotx;*.docx),*.dotx;*.docx", , _
                                        "Find " & TEMPLATE_NAME)
        If VarType(f) = vbString Then FindTemplate = CStr(f)
    End If
End Function

' The workbook's folder as a local path. Workbooks opened from a synced
' SharePoint / OneDrive folder report an https:// path, which Word cannot export
' a PDF to, so map it back to the synced folder on this PC (or ask).
Private Function LocalFolder(ByVal wbPath As String) As String
    Dim url As String, mapped As String
    If LCase$(Left$(wbPath, 4)) <> "http" Then
        LocalFolder = wbPath
        Exit Function
    End If
    url = Replace(wbPath, "%20", " ")
    mapped = MapSyncedUrl(url)
    If mapped <> "" Then
        If Dir$(mapped, vbDirectory) <> "" Then
            LocalFolder = mapped
            Exit Function
        End If
    End If
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose the folder to save the quote letter in"
        If .Show = -1 Then LocalFolder = .SelectedItems(1)
    End With
End Function

' Looks up OneDrive's sync roots (HKCU\Software\SyncEngines\Providers\OneDrive).
Private Function MapSyncedUrl(ByVal url As String) As String
    Const HKCU As Long = &H80000001
    Const ROOT_KEY As String = "Software\SyncEngines\Providers\OneDrive"
    Dim reg As Object, subKeys As Variant, k As Variant
    Dim ns As String, mount As String, rest As String
    On Error GoTo Done
    Set reg = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
    reg.EnumKey HKCU, ROOT_KEY, subKeys
    If Not IsArray(subKeys) Then Exit Function
    For Each k In subKeys
        ns = "": mount = ""
        reg.GetStringValue HKCU, ROOT_KEY & "\" & k, "UrlNamespace", ns
        reg.GetStringValue HKCU, ROOT_KEY & "\" & k, "MountPoint", mount
        ns = Replace(ns, "%20", " ")
        If ns <> "" And mount <> "" Then
            If Right$(ns, 1) <> "/" Then ns = ns & "/"
            If LCase$(Left$(url & "/", Len(ns))) = LCase$(ns) Then
                rest = Mid$(url & "/", Len(ns) + 1)
                MapSyncedUrl = mount & "\" & Replace(rest, "/", "\")
                Do While Right$(MapSyncedUrl, 1) = "\"
                    MapSyncedUrl = Left$(MapSyncedUrl, Len(MapSyncedUrl) - 1)
                Loop
                Exit Function
            End If
        End If
    Next k
Done:
End Function
