Option Explicit

Private automationMode As Boolean

Sub CheckSourceData()

    Dim suppliers As Long
    Dim purchaseOrders As Long
    Dim goodsReceipts As Long
    Dim invoices As Long
    Dim payments As Long

    suppliers = ThisWorkbook.Worksheets("Suppliers") _
        .ListObjects("SuppliersTable").ListRows.Count

    purchaseOrders = ThisWorkbook.Worksheets("Purchase Orders") _
        .ListObjects("PurchaseOrdersTable").ListRows.Count

    goodsReceipts = ThisWorkbook.Worksheets("Goods Receipts") _
        .ListObjects("GoodsReceiptsTable").ListRows.Count

    invoices = ThisWorkbook.Worksheets("Raw Invoices") _
        .ListObjects("RawInvoicesTable").ListRows.Count

    payments = ThisWorkbook.Worksheets("Payments") _
        .ListObjects("PaymentsTable").ListRows.Count

    If suppliers = 0 Or purchaseOrders = 0 Or _
        goodsReceipts = 0 Or invoices = 0 Then

        Err.Raise vbObjectError + 401, , _
            "One or more required source tables are empty."

    End If

    If Not automationMode Then
        MsgBox "SOURCE DATA VERIFICATION" & vbNewLine & vbNewLine & _
            "Suppliers: " & suppliers & vbNewLine & _
            "Purchase Orders: " & purchaseOrders & vbNewLine & _
            "Goods Receipts: " & goodsReceipts & vbNewLine & _
            "Invoices: " & invoices & vbNewLine & _
            "Payments: " & payments, _
            vbInformation, "Finance Operations"
    End If

End Sub



Sub ValidateInvoices()

    Dim wsResults As Worksheet
    Dim tblInvoices As ListObject
    Dim tblSuppliers As ListObject
    Dim tblOrders As ListObject

    Dim i As Long
    Dim invoiceID As String
    Dim supplierID As String
    Dim orderID As String
    Dim reason As String
    Dim validCount As Long
    Dim invalidCount As Long

    Set tblInvoices = ThisWorkbook.Worksheets("Raw Invoices") _
        .ListObjects("RawInvoicesTable")

    Set tblSuppliers = ThisWorkbook.Worksheets("Suppliers") _
        .ListObjects("SuppliersTable")

    Set tblOrders = ThisWorkbook.Worksheets("Purchase Orders") _
        .ListObjects("PurchaseOrdersTable")

    'Create or reset the validation results sheet
    On Error Resume Next
    Set wsResults = ThisWorkbook.Worksheets("Validation Results")
    On Error GoTo 0

    If wsResults Is Nothing Then
        Set wsResults = ThisWorkbook.Worksheets.Add
        wsResults.Name = "Validation Results"
    Else
        wsResults.AutoFilterMode = False
        wsResults.Cells.Clear
    End If

    'Create output headers
    wsResults.Range("A1:E1").Value = Array( _
        "Invoice ID", _
        "Supplier ID", _
        "Purchase Order ID", _
        "Reference Validation", _
        "Issue Description")

    'Validate every invoice
    For i = 1 To tblInvoices.ListRows.Count

        invoiceID = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("InvoiceID").Index).Value))

        supplierID = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("SupplierID").Index).Value))

        orderID = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("PurchaseOrderID").Index).Value))

        reason = ""

        'Check supplier reference
        If supplierID = "" Then

            reason = reason & "Missing Supplier ID; "

        ElseIf Application.CountIf( _
            tblSuppliers.ListColumns("SupplierID").DataBodyRange, _
            supplierID) = 0 Then

            reason = reason & "Invalid Supplier ID; "

        End If

        'Check purchase order reference
        If orderID = "" Then

            reason = reason & "Missing Purchase Order ID; "

        ElseIf Application.CountIf( _
            tblOrders.ListColumns("PurchaseOrderID").DataBodyRange, _
            orderID) = 0 Then

            reason = reason & "Invalid Purchase Order ID; "

        End If

        'Write results
        wsResults.Cells(i + 1, 1).Value = invoiceID
        wsResults.Cells(i + 1, 2).Value = supplierID
        wsResults.Cells(i + 1, 3).Value = orderID

        If reason = "" Then

            wsResults.Cells(i + 1, 4).Value = "Pass"
            wsResults.Cells(i + 1, 5).Value = "None"

            validCount = validCount + 1

        Else

            wsResults.Cells(i + 1, 4).Value = "Review"
            wsResults.Cells(i + 1, 5).Value = reason

            invalidCount = invalidCount + 1

        End If

    Next i

    'Format the output
    With wsResults.Range("A1:E1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(35, 59, 80)

    End With

    wsResults.Columns("A:E").AutoFit
    wsResults.Range("A1:E" & _
        tblInvoices.ListRows.Count + 1).AutoFilter

    wsResults.Activate

    If Not automationMode Then
        MsgBox "REFERENCE VALIDATION COMPLETED" & vbNewLine & vbNewLine & _
            "Total Invoices: " & tblInvoices.ListRows.Count & vbNewLine & _
            "Passed: " & validCount & vbNewLine & _
            "Requires Review: " & invalidCount, _
            vbInformation, "Finance Operations"
    End If

End Sub



Sub CheckDuplicateInvoices()

    Dim wsResults As Worksheet
    Dim tblInvoices As ListObject
    Dim invoiceCounts As Object

    Dim i As Long
    Dim invoiceID As String
    Dim supplierID As String
    Dim invoiceNumber As String
    Dim invoiceKey As String

    Dim duplicateCount As Long
    Dim duplicateGroups As Long
    Dim validCount As Long
    Dim skippedCount As Long

    Set tblInvoices = ThisWorkbook.Worksheets("Raw Invoices") _
        .ListObjects("RawInvoicesTable")

    Set invoiceCounts = CreateObject("Scripting.Dictionary")

    invoiceCounts.CompareMode = vbTextCompare

    'First pass: count each supplier invoice combination
    For i = 1 To tblInvoices.ListRows.Count

        supplierID = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("SupplierID").Index).Value))

        invoiceNumber = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("SupplierInvoiceNumber").Index).Value))

        If supplierID <> "" And invoiceNumber <> "" Then

            invoiceKey = supplierID & "|" & invoiceNumber

            If invoiceCounts.Exists(invoiceKey) Then

                invoiceCounts(invoiceKey) = invoiceCounts(invoiceKey) + 1

                If invoiceCounts(invoiceKey) = 2 Then
                    duplicateGroups = duplicateGroups + 1
                End If

            Else

                invoiceCounts.Add invoiceKey, 1

            End If

        End If

    Next i

    'Create or reset results sheet
    On Error Resume Next
    Set wsResults = ThisWorkbook.Worksheets("Duplicate Results")
    On Error GoTo 0

    If wsResults Is Nothing Then

        Set wsResults = ThisWorkbook.Worksheets.Add
        wsResults.Name = "Duplicate Results"

    Else

        wsResults.AutoFilterMode = False
        wsResults.Cells.Clear

    End If

    'Output headers
    wsResults.Range("A1:F1").Value = Array( _
        "Invoice ID", _
        "Supplier ID", _
        "Supplier Invoice Number", _
        "Occurrence Count", _
        "Duplicate Status", _
        "Issue Description")

    'Second pass: classify each invoice
    For i = 1 To tblInvoices.ListRows.Count

        invoiceID = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("InvoiceID").Index).Value))

        supplierID = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("SupplierID").Index).Value))

        invoiceNumber = Trim(CStr(tblInvoices.DataBodyRange.Cells( _
            i, tblInvoices.ListColumns("SupplierInvoiceNumber").Index).Value))

        wsResults.Cells(i + 1, 1).Value = invoiceID
        wsResults.Cells(i + 1, 2).Value = supplierID
        wsResults.Cells(i + 1, 3).Value = invoiceNumber

        If supplierID = "" Or invoiceNumber = "" Then

            wsResults.Cells(i + 1, 5).Value = "Not Checked"
            wsResults.Cells(i + 1, 6).Value = "Missing duplicate check reference"

            skippedCount = skippedCount + 1

        Else

            invoiceKey = supplierID & "|" & invoiceNumber

            wsResults.Cells(i + 1, 4).Value = invoiceCounts(invoiceKey)

            If invoiceCounts(invoiceKey) > 1 Then

                wsResults.Cells(i + 1, 5).Value = "Review"
                wsResults.Cells(i + 1, 6).Value = "Potential duplicate invoice"

                duplicateCount = duplicateCount + 1

            Else

                wsResults.Cells(i + 1, 5).Value = "Pass"
                wsResults.Cells(i + 1, 6).Value = "None"

                validCount = validCount + 1

            End If

        End If

    Next i

    'Format results
    With wsResults.Range("A1:F1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(35, 59, 80)

    End With

    wsResults.Columns("A:F").AutoFit

    wsResults.Range("A1:F" & _
        tblInvoices.ListRows.Count + 1).AutoFilter

    wsResults.Activate

    If Not automationMode Then
        MsgBox "DUPLICATE INVOICE CHECK COMPLETED" & _
            vbNewLine & vbNewLine & _
            "Total Invoices: " & tblInvoices.ListRows.Count & vbNewLine & _
            "Passed: " & validCount & vbNewLine & _
            "Duplicate Groups: " & duplicateGroups & vbNewLine & _
            "Duplicate Records: " & duplicateCount & vbNewLine & _
            "Not Checked: " & skippedCount, _
            vbInformation, "Finance Operations"
    End If

End Sub


Private Function ReadTableValue( _
    tbl As ListObject, _
    rowIndex As Long, _
    columnName As String) As Variant

    ReadTableValue = tbl.DataBodyRange.Cells( _
        rowIndex, _
        tbl.ListColumns(columnName).Index).Value

End Function



Sub PerformThreeWayMatching()

    Dim wsResults As Worksheet

    Dim tblInvoices As ListObject
    Dim tblOrders As ListObject
    Dim tblReceipts As ListObject

    Dim i As Long
    Dim poRow As Variant
    Dim grRow As Variant

    Dim invoiceID As String
    Dim supplierID As String
    Dim poID As String

    Dim poQty As Double
    Dim grQty As Double
    Dim invoiceQty As Double

    Dim poPrice As Double
    Dim invoicePrice As Double
    Dim invoiceAmount As Double

    Dim reason As String
    Dim matchStatus As String

    Dim passedCount As Long
    Dim failedCount As Long
    Dim skippedCount As Long

    Set tblInvoices = ThisWorkbook.Worksheets("Raw Invoices") _
        .ListObjects("RawInvoicesTable")

    Set tblOrders = ThisWorkbook.Worksheets("Purchase Orders") _
        .ListObjects("PurchaseOrdersTable")

    Set tblReceipts = ThisWorkbook.Worksheets("Goods Receipts") _
        .ListObjects("GoodsReceiptsTable")

    'Create or reset results worksheet
    On Error Resume Next
    Set wsResults = ThisWorkbook.Worksheets("Matching Results")
    On Error GoTo 0

    If wsResults Is Nothing Then

        Set wsResults = ThisWorkbook.Worksheets.Add
        wsResults.Name = "Matching Results"

    Else

        wsResults.AutoFilterMode = False
        wsResults.Cells.Clear

    End If

    'Create output headers
    wsResults.Range("A1:K1").Value = Array( _
        "Invoice ID", _
        "Supplier ID", _
        "Purchase Order ID", _
        "Ordered Quantity", _
        "Received Quantity", _
        "Invoiced Quantity", _
        "PO Unit Price", _
        "Invoice Unit Price", _
        "Invoice Amount", _
        "Matching Status", _
        "Issue Description")

    For i = 1 To tblInvoices.ListRows.Count

        invoiceID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "InvoiceID")))

        supplierID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "SupplierID")))

        poID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "PurchaseOrderID")))

        reason = ""
        matchStatus = ""

        wsResults.Cells(i + 1, 1).Value = invoiceID
        wsResults.Cells(i + 1, 2).Value = supplierID
        wsResults.Cells(i + 1, 3).Value = poID

        'Check required references
        If supplierID = "" Or poID = "" Then

            matchStatus = "Not Checked"
            reason = "Missing required reference"

        Else

            'Find purchase order
            poRow = Application.Match( _
                poID, _
                tblOrders.ListColumns("PurchaseOrderID").DataBodyRange, _
                0)

            'Find goods receipt
            grRow = Application.Match( _
                poID, _
                tblReceipts.ListColumns("PurchaseOrderID").DataBodyRange, _
                0)

            If IsError(poRow) Or IsError(grRow) Then

                matchStatus = "Not Checked"
                reason = "Missing purchase order or goods receipt"

            Else

                'Retrieve transaction values
                poQty = CDbl(ReadTableValue( _
                    tblOrders, CLng(poRow), "Quantity"))

                grQty = CDbl(ReadTableValue( _
                    tblReceipts, CLng(grRow), "ReceivedQuantity"))

                invoiceQty = CDbl(ReadTableValue( _
                    tblInvoices, i, "InvoicedQuantity"))

                poPrice = CDbl(ReadTableValue( _
                    tblOrders, CLng(poRow), "UnitPrice"))

                invoicePrice = CDbl(ReadTableValue( _
                    tblInvoices, i, "InvoiceUnitPrice"))

                invoiceAmount = CDbl(ReadTableValue( _
                    tblInvoices, i, "InvoiceAmount"))

                'Rule 1: Supplier matching
                If supplierID <> CStr(ReadTableValue( _
                    tblOrders, CLng(poRow), "SupplierID")) Then

                    reason = reason & "Supplier mismatch; "

                End If

                'Rule 2: Quantity matching
                If poQty <> grQty Or grQty <> invoiceQty Then

                    reason = reason & "Quantity mismatch; "

                End If

                'Rule 3: Unit price matching
                If Abs(poPrice - invoicePrice) > 0.01 Then

                    reason = reason & "Unit price mismatch; "

                End If

                'Rule 4: Invoice arithmetic
                If Abs(invoiceAmount - _
                    (invoiceQty * invoicePrice)) > 0.01 Then

                    reason = reason & "Invalid invoice amount; "

                End If

                'Rule 5: Total order amount
                If Abs(invoiceAmount - _
                    CDbl(ReadTableValue(tblOrders, _
                    CLng(poRow), "POAmount"))) > 0.01 Then

                    reason = reason & "Order amount mismatch; "

                End If

                'Write numeric results
                wsResults.Cells(i + 1, 4).Value = poQty
                wsResults.Cells(i + 1, 5).Value = grQty
                wsResults.Cells(i + 1, 6).Value = invoiceQty

                wsResults.Cells(i + 1, 7).Value = poPrice
                wsResults.Cells(i + 1, 8).Value = invoicePrice
                wsResults.Cells(i + 1, 9).Value = invoiceAmount

                If reason = "" Then

                    matchStatus = "Pass"
                    reason = "None"

                Else

                    matchStatus = "Review"

                End If

            End If

        End If

        'Record the result
        wsResults.Cells(i + 1, 10).Value = matchStatus
        wsResults.Cells(i + 1, 11).Value = reason

        Select Case matchStatus

            Case "Pass"
                passedCount = passedCount + 1

            Case "Review"
                failedCount = failedCount + 1

            Case "Not Checked"
                skippedCount = skippedCount + 1

        End Select

    Next i

    'Format results
    With wsResults.Range("A1:K1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(35, 59, 80)

    End With

    wsResults.Columns("G:I").NumberFormat = "#,##0.00"

    wsResults.Columns("A:K").AutoFit

    wsResults.Range("A1:K" & _
        tblInvoices.ListRows.Count + 1).AutoFilter

    wsResults.Activate

    If Not automationMode Then
        MsgBox "THREE-WAY MATCHING COMPLETED" & _
            vbNewLine & vbNewLine & _
            "Total Invoices: " & tblInvoices.ListRows.Count & vbNewLine & _
            "Passed: " & passedCount & vbNewLine & _
            "Requires Review: " & failedCount & vbNewLine & _
            "Not Checked: " & skippedCount, _
            vbInformation, "Finance Operations"
    End If

End Sub


Private Function LoadControlResults( _
    sheetName As String, _
    statusColumn As Long, _
    issueColumn As Long) As Object

    Dim ws As Worksheet
    Dim results As Object
    Dim lastRow As Long
    Dim i As Long
    Dim invoiceID As String

    Set ws = ThisWorkbook.Worksheets(sheetName)

    Set results = CreateObject("Scripting.Dictionary")
    results.CompareMode = vbTextCompare

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    For i = 2 To lastRow

        invoiceID = Trim(CStr(ws.Cells(i, 1).Value))

        If invoiceID = "" Or results.Exists(invoiceID) Then

            Err.Raise vbObjectError + 101, , _
                "Missing or duplicate Invoice ID in " & sheetName

        End If

        Select Case CStr(ws.Cells(i, statusColumn).Value)
            Case "Pass", "Review", "Not Checked"
                'Recognized control status.
            Case Else
                Err.Raise vbObjectError + 104, , _
                    "Unknown control status for " & invoiceID & " in " & sheetName
        End Select

        results.Add invoiceID, Array( _
            CStr(ws.Cells(i, statusColumn).Value), _
            CStr(ws.Cells(i, issueColumn).Value))

    Next i

    Set LoadControlResults = results

End Function




Private Function PrepareOutputSheet( _
    sheetName As String) As Worksheet

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then

        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = sheetName

    Else

        ws.AutoFilterMode = False
        ws.Cells.Clear

    End If

    Set PrepareOutputSheet = ws

End Function


Sub GenerateExceptionReport()

    On Error GoTo ErrorHandler

    Dim tblInvoices As ListObject

    Dim refResults As Object
    Dim dupResults As Object
    Dim matchResults As Object

    Dim wsControl As Worksheet
    Dim wsExceptions As Worksheet

    Dim refData As Variant
    Dim dupData As Variant
    Dim matchData As Variant

    Dim i As Long
    Dim exceptionRow As Long

    Dim invoiceID As String
    Dim supplierID As String
    Dim poID As String

    Dim finalStatus As String
    Dim reason As String

    Dim passCount As Long
    Dim reviewCount As Long

    Set tblInvoices = ThisWorkbook.Worksheets("Raw Invoices") _
        .ListObjects("RawInvoicesTable")

    'Load the three control results
    Set refResults = LoadControlResults( _
        "Validation Results", 4, 5)

    Set dupResults = LoadControlResults( _
        "Duplicate Results", 5, 6)

    Set matchResults = LoadControlResults( _
        "Matching Results", 10, 11)

    'Verify result completeness
    If refResults.Count <> tblInvoices.ListRows.Count Or _
       dupResults.Count <> tblInvoices.ListRows.Count Or _
       matchResults.Count <> tblInvoices.ListRows.Count Then

        Err.Raise vbObjectError + 102, , _
            "Run all three validation macros again."

    End If

    For i = 1 To tblInvoices.ListRows.Count

        invoiceID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "InvoiceID")))

        If Not refResults.Exists(invoiceID) Or _
           Not dupResults.Exists(invoiceID) Or _
           Not matchResults.Exists(invoiceID) Then

            Err.Raise vbObjectError + 103, , _
                "Missing control results for " & invoiceID

        End If

    Next i

    'Prepare output worksheets
    Set wsControl = PrepareOutputSheet("Control Results")
    Set wsExceptions = PrepareOutputSheet("Exceptions")

    wsControl.Range("A1:H1").Value = Array( _
        "Invoice ID", _
        "Supplier ID", _
        "Purchase Order ID", _
        "Reference Status", _
        "Duplicate Status", _
        "Matching Status", _
        "Control Status", _
        "Exception Description")

    wsExceptions.Range("A1:H1").Value = _
        wsControl.Range("A1:H1").Value

    exceptionRow = 2

    'Consolidate invoice-level results
    For i = 1 To tblInvoices.ListRows.Count

        invoiceID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "InvoiceID")))

        supplierID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "SupplierID")))

        poID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "PurchaseOrderID")))

        refData = refResults(invoiceID)
        dupData = dupResults(invoiceID)
        matchData = matchResults(invoiceID)

        reason = ""

        If refData(0) <> "Pass" Then

            reason = reason & _
                "Reference: " & refData(1) & " | "

        End If

        If dupData(0) <> "Pass" Then

            reason = reason & _
                "Duplicate: " & dupData(1) & " | "

        End If

        If matchData(0) <> "Pass" Then

            reason = reason & _
                "Matching: " & matchData(1) & " | "

        End If

        'Determine overall control status
        If reason = "" Then

            finalStatus = "Pass"
            reason = "None"

            passCount = passCount + 1

        Else

            finalStatus = "Review"

            reason = Left(reason, Len(reason) - 3)

            reviewCount = reviewCount + 1

        End If

        'Write complete control results
        wsControl.Cells(i + 1, 1).Resize(1, 8).Value = Array( _
            invoiceID, _
            supplierID, _
            poID, _
            refData(0), _
            dupData(0), _
            matchData(0), _
            finalStatus, _
            reason)

        'Copy only exceptional invoices
        If finalStatus = "Review" Then

            wsExceptions.Cells(exceptionRow, 1).Resize(1, 8).Value = _
                wsControl.Cells(i + 1, 1).Resize(1, 8).Value

            exceptionRow = exceptionRow + 1

        End If

    Next i

    'Format both reports
    FormatControlReport wsControl

    FormatControlReport wsExceptions

    wsExceptions.Activate

    If Not automationMode Then
        MsgBox "EXCEPTION REPORT GENERATED" & _
            vbNewLine & vbNewLine & _
            "Total Records: " & tblInvoices.ListRows.Count & vbNewLine & _
            "Passed All Controls: " & passCount & vbNewLine & _
            "Requires Review: " & reviewCount & vbNewLine & _
            "Control Pass Rate: " & _
            Format(passCount / tblInvoices.ListRows.Count, "0.00%"), _
            vbInformation, "Finance Operations"
    End If

    Exit Sub

ErrorHandler:

    If automationMode Then
        Err.Raise Err.Number, Err.Source, Err.Description
    End If

    MsgBox "Report generation failed: " & Err.Description, _
        vbCritical, "Finance Operations"

End Sub



Private Sub FormatControlReport(ws As Worksheet)

    Dim lastRow As Long

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    With ws.Range("A1:H1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(35, 59, 80)

    End With

    ws.Columns("A:G").AutoFit
    ws.Columns("H").ColumnWidth = 65
    ws.Columns("H").WrapText = True

    ws.Range("A1:H" & lastRow).AutoFilter

    If lastRow > 1 Then

        With ws.Range("G2:G" & lastRow)

            .FormatConditions.Delete

            With .FormatConditions.Add( _
                Type:=xlCellValue, _
                Operator:=xlEqual, _
                Formula1:="=""Review""")

                .Interior.Color = RGB(255, 199, 206)
                .Font.Color = RGB(156, 0, 6)

            End With

            With .FormatConditions.Add( _
                Type:=xlCellValue, _
                Operator:=xlEqual, _
                Formula1:="=""Pass""")

                .Interior.Color = RGB(198, 239, 206)
                .Font.Color = RGB(0, 97, 0)

            End With

        End With

    End If

    ws.Rows("1:" & lastRow).AutoFit

End Sub



Private Function GetAgingBucket( _
    overdueDays As Long) As String

    Select Case overdueDays

        Case 0
            GetAgingBucket = "Current"

        Case 1 To 30
            GetAgingBucket = "1-30 Days"

        Case 31 To 60
            GetAgingBucket = "31-60 Days"

        Case 61 To 90
            GetAgingBucket = "61-90 Days"

        Case Else
            GetAgingBucket = "Over 90 Days"

    End Select

End Function



Sub CalculateFinanceMetrics()

    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim tblInvoices As ListObject
    Dim tblPayments As ListObject

    Dim controlResults As Object
    Dim paymentTotals As Object
    Dim controlData As Variant

    Dim i As Long
    Dim invoiceID As String
    Dim controlStatus As String
    Dim sourceStatus As String
    Dim operationalStatus As String

    Dim snapshotDate As Date
    Dim receivedDate As Date
    Dim dueDate As Date
    Dim processedDate As Variant
    Dim slaTarget As Long

    Dim invoiceAmount As Currency
    Dim invoicePaid As Currency
    Dim paymentAmount As Currency

    Dim postedAmount As Variant
    Dim paidAmount As Variant
    Dim outstandingAmount As Variant
    Dim overdueDays As Variant
    Dim overdueAmount As Variant
    Dim processingDays As Variant

    Dim paymentStatus As String
    Dim agingBucket As String
    Dim slaStatus As String

    Dim totalPosted As Currency
    Dim totalPaid As Currency
    Dim totalOutstanding As Currency
    Dim totalOverdue As Currency

    Dim processedCount As Long
    Dim pendingCount As Long
    Dim exceptionCount As Long
    Dim slaMetCount As Long
    Dim slaBreachedCount As Long

    'Read reporting assumptions
    snapshotDate = CDate( _
        ThisWorkbook.Worksheets("Control").Range("C6").Value)

    slaTarget = CLng( _
        ThisWorkbook.Worksheets("Control").Range("C8").Value)

    'Load source tables
    Set tblInvoices = ThisWorkbook.Worksheets("Raw Invoices") _
        .ListObjects("RawInvoicesTable")

    Set tblPayments = ThisWorkbook.Worksheets("Payments") _
        .ListObjects("PaymentsTable")

    'Load consolidated control results
    Set controlResults = LoadControlResults( _
        "Control Results", 7, 8)

    If controlResults.Count <> tblInvoices.ListRows.Count Then

        Err.Raise vbObjectError + 201, , _
            "Run the consolidated exception report again."

    End If

    'Aggregate payments by invoice
    Set paymentTotals = CreateObject("Scripting.Dictionary")

    paymentTotals.CompareMode = vbTextCompare

    For i = 1 To tblPayments.ListRows.Count

        invoiceID = Trim(CStr(ReadTableValue( _
            tblPayments, i, "InvoiceID")))

        If Not controlResults.Exists(invoiceID) Then

            Err.Raise vbObjectError + 202, , _
                "Unknown invoice in payments: " & invoiceID

        End If

        If CDate(ReadTableValue( _
            tblPayments, i, "PaymentDate")) <= snapshotDate Then

            paymentAmount = CCur(ReadTableValue( _
                tblPayments, i, "PaymentAmount"))

            If paymentAmount <= 0 Then

                Err.Raise vbObjectError + 203, , _
                    "Invalid payment amount for " & invoiceID

            End If

            If paymentTotals.Exists(invoiceID) Then

                paymentTotals(invoiceID) = _
                    paymentTotals(invoiceID) + paymentAmount

            Else

                paymentTotals.Add invoiceID, paymentAmount

            End If

        End If

    Next i

    'Create analytics worksheet
    Set ws = PrepareOutputSheet("Finance Analytics")

    ws.Range("A1:X1").Value = Array( _
        "InvoiceID", _
        "SupplierID", _
        "PurchaseOrderID", _
        "Department", _
        "CostCenter", _
        "AssignedEmployee", _
        "InvoiceDate", _
        "ReceivedDate", _
        "ProcessedDate", _
        "DueDate", _
        "SnapshotDate", _
        "ControlStatus", _
        "OperationalStatus", _
        "SourceInvoiceAmount", _
        "PostedAmount", _
        "PaidAmount", _
        "OutstandingAmount", _
        "OverdueDays", _
        "OverdueAmount", _
        "PaymentStatus", _
        "AgingBucket", _
        "ProcessingDays", _
        "SLAStatus", _
        "SLATargetDays")

    'Process each invoice
    For i = 1 To tblInvoices.ListRows.Count

        invoiceID = Trim(CStr(ReadTableValue( _
            tblInvoices, i, "InvoiceID")))

        If Not controlResults.Exists(invoiceID) Then

            Err.Raise vbObjectError + 204, , _
                "Missing control result for " & invoiceID

        End If

        controlData = controlResults(invoiceID)

        controlStatus = CStr(controlData(0))

        sourceStatus = CStr(ReadTableValue( _
            tblInvoices, i, "ProcessingStatus"))

        invoiceAmount = CCur(ReadTableValue( _
            tblInvoices, i, "InvoiceAmount"))

        receivedDate = CDate(ReadTableValue( _
            tblInvoices, i, "ReceivedDate"))

        dueDate = CDate(ReadTableValue( _
            tblInvoices, i, "DueDate"))

        processedDate = ReadTableValue( _
            tblInvoices, i, "ProcessedDate")

        'Reset calculations for each invoice
        postedAmount = Empty
        paidAmount = Empty
        outstandingAmount = Empty
        overdueDays = Empty
        overdueAmount = Empty
        processingDays = Empty

        paymentStatus = "Not Applicable"
        agingBucket = "Not Applicable"
        slaStatus = "Excluded"

        invoicePaid = 0

        If paymentTotals.Exists(invoiceID) Then

            invoicePaid = paymentTotals(invoiceID)

        End If

        'Classify the invoice
        If receivedDate > snapshotDate Then

            operationalStatus = "Outside Snapshot"

        ElseIf controlStatus <> "Pass" Then

            operationalStatus = "Exception"

            exceptionCount = exceptionCount + 1

        Else

            operationalStatus = "Pending"

            If sourceStatus = "Processed" Then

                If Not IsDate(processedDate) Then

                    Err.Raise vbObjectError + 205, , _
                        "Missing processed date for " & invoiceID

                End If

                If CDate(processedDate) <= snapshotDate Then

                    operationalStatus = "Processed"

                End If

            End If

        End If

        If operationalStatus = "Processed" Then

            If invoiceAmount <= 0 Or invoicePaid > invoiceAmount Then

                Err.Raise vbObjectError + 206, , _
                    "Invalid financial balance for " & invoiceID

            End If

            processedCount = processedCount + 1

            'Accounts payable calculations
            postedAmount = invoiceAmount

            paidAmount = invoicePaid

            outstandingAmount = postedAmount - paidAmount

            overdueDays = 0
            overdueAmount = 0

            If outstandingAmount > 0 Then

                overdueDays = Application.Max( _
                    0, DateDiff("d", dueDate, snapshotDate))

                If overdueDays > 0 Then

                    overdueAmount = outstandingAmount

                End If

                agingBucket = GetAgingBucket( _
                    CLng(overdueDays))

            Else

                agingBucket = "Paid"

            End If

            'Payment classification
            If outstandingAmount = 0 Then

                paymentStatus = "Paid"

            ElseIf paidAmount > 0 Then

                paymentStatus = "Partially Paid"

            Else

                paymentStatus = "Unpaid"

            End If

            'Calculate invoice processing duration
            processingDays = DateDiff( _
                "d", receivedDate, CDate(processedDate))

            If processingDays < 0 Then

                Err.Raise vbObjectError + 207, , _
                    "Invalid processing dates for " & invoiceID

            End If

            'Evaluate SLA performance
            If processingDays <= slaTarget Then

                slaStatus = "Met"

                slaMetCount = slaMetCount + 1

            Else

                slaStatus = "Breached"

                slaBreachedCount = slaBreachedCount + 1

            End If

            'Accumulate financial totals
            totalPosted = totalPosted + postedAmount

            totalPaid = totalPaid + paidAmount

            totalOutstanding = totalOutstanding + outstandingAmount

            totalOverdue = totalOverdue + overdueAmount

        Else

            'Unprocessed invoices must not have payments
            If invoicePaid <> 0 Then

                Err.Raise vbObjectError + 208, , _
                    "Payment exists for an unposted invoice: " & invoiceID

            End If

            If operationalStatus = "Pending" Then

                pendingCount = pendingCount + 1

                If DateDiff("d", receivedDate, snapshotDate) > slaTarget Then

                    slaStatus = "Open - Breached"

                Else

                    slaStatus = "Open - Within SLA"

                End If

            End If

        End If

        'Write invoice-level analytics dataset
        ws.Cells(i + 1, 1).Resize(1, 24).Value = Array( _
            invoiceID, _
            ReadTableValue(tblInvoices, i, "SupplierID"), _
            ReadTableValue(tblInvoices, i, "PurchaseOrderID"), _
            ReadTableValue(tblInvoices, i, "Department"), _
            ReadTableValue(tblInvoices, i, "CostCenter"), _
            ReadTableValue(tblInvoices, i, "AssignedEmployee"), _
            ReadTableValue(tblInvoices, i, "InvoiceDate"), _
            receivedDate, processedDate, dueDate, snapshotDate, _
            controlStatus, operationalStatus, invoiceAmount, _
            postedAmount, paidAmount, outstandingAmount, _
            overdueDays, overdueAmount, paymentStatus, _
            agingBucket, processingDays, slaStatus, slaTarget)

    Next i

    'Format report headers
    With ws.Range("A1:X1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(35, 59, 80)

    End With

    ws.Columns("G:K").NumberFormat = "yyyy-mm-dd"

    ws.Columns("N:Q").NumberFormat = "#,##0.00"

    ws.Columns("S:S").NumberFormat = "#,##0.00"

    ws.Columns("A:X").AutoFit

    ws.Range("A1:X" & _
        tblInvoices.ListRows.Count + 1).AutoFilter

    ws.Activate

    If Not automationMode Then
        MsgBox "FINANCE ANALYTICS COMPLETED" & _
            vbNewLine & vbNewLine & _
            "Processed Invoices: " & processedCount & vbNewLine & _
            "Pending Invoices: " & pendingCount & vbNewLine & _
            "Exceptions: " & exceptionCount & vbNewLine & vbNewLine & _
            "Total Posted: Rs. " & Format(totalPosted, "#,##0.00") & vbNewLine & _
            "Total Paid: Rs. " & Format(totalPaid, "#,##0.00") & vbNewLine & _
            "Outstanding: Rs. " & Format(totalOutstanding, "#,##0.00") & vbNewLine & _
            "Overdue: Rs. " & Format(totalOverdue, "#,##0.00") & vbNewLine & vbNewLine & _
            "SLA Met: " & slaMetCount & vbNewLine & _
            "SLA Breached: " & slaBreachedCount, _
            vbInformation, "Finance Operations"
    End If

    Exit Sub

ErrorHandler:

    If automationMode Then
        Err.Raise Err.Number, Err.Source, Err.Description
    End If

    MsgBox "Finance calculation failed: " & Err.Description, _
        vbCritical, "Finance Operations"

End Sub




Private Function FinanceRange( _
    columnName As String, _
    lastRow As Long) As String

    FinanceRange = "'Finance Analytics'!" & _
        columnName & "2:" & columnName & lastRow

End Function



Sub GenerateKPISummary()

    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim wsFinance As Worksheet
    Dim lastRow As Long

    Set wsFinance = ThisWorkbook.Worksheets("Finance Analytics")

    lastRow = wsFinance.Cells( _
        wsFinance.Rows.Count, 1).End(xlUp).Row

    If lastRow < 2 Then

        Err.Raise vbObjectError + 301, , _
            "Run CalculateFinanceMetrics first."

    End If

    Set ws = PrepareOutputSheet("KPI Summary")

    'Report title and reporting date
    ws.Range("A1").Value = "FINANCE OPERATIONS KPI SUMMARY"

    ws.Range("A2").Value = "Reporting Date"
    ws.Range("B2").Formula = "='Finance Analytics'!K2"
    ws.Range("B2").NumberFormat = "dd mmm yyyy"

    'Financial metrics
    ws.Range("A4:C4").Value = Array( _
        "Financial Metrics", "Actual", "Definition")

    ws.Range("A5").Value = "Total Posted Amount"
    ws.Range("B5").Formula = "=SUM(" & _
        FinanceRange("O", lastRow) & ")"

    ws.Range("A6").Value = "Total Paid Amount"
    ws.Range("B6").Formula = "=SUM(" & _
        FinanceRange("P", lastRow) & ")"

    ws.Range("A7").Value = "Outstanding Balance"
    ws.Range("B7").Formula = "=SUM(" & _
        FinanceRange("Q", lastRow) & ")"

    ws.Range("A8").Value = "Overdue Amount"
    ws.Range("B8").Formula = "=SUM(" & _
        FinanceRange("S", lastRow) & ")"

    ws.Range("A9").Value = "Overdue Invoices"
    ws.Range("B9").Formula = "=COUNTIF(" & _
        FinanceRange("R", lastRow) & ","">0"")"

    ws.Range("A10").Value = "Fully Paid Invoices"
    ws.Range("B10").Formula = "=COUNTIF(" & _
        FinanceRange("T", lastRow) & ",""Paid"")"

    ws.Range("A11").Value = "Partially Paid Invoices"
    ws.Range("B11").Formula = "=COUNTIF(" & _
        FinanceRange("T", lastRow) & ",""Partially Paid"")"

    ws.Range("A12").Value = "Unpaid Invoices"
    ws.Range("B12").Formula = "=COUNTIF(" & _
        FinanceRange("T", lastRow) & ",""Unpaid"")"

    'Financial reconciliation
    ws.Range("A13").Value = "Balance Reconciliation"
    ws.Range("B13").Formula = "=B5-B6-B7"

    ws.Range("C13").Value = "Expected result: zero"

    'Operational metrics
    ws.Range("A15:C15").Value = Array( _
        "Operational Metrics", "Actual", "Definition")

    ws.Range("A16").Value = "Total Invoice Records"
    ws.Range("B16").Formula = "=COUNTA(" & _
        FinanceRange("A", lastRow) & ")"

    ws.Range("A17").Value = "Passed All Controls"
    ws.Range("B17").Formula = "=COUNTIF(" & _
        FinanceRange("L", lastRow) & ",""Pass"")"

    ws.Range("A18").Value = "Exception Records"
    ws.Range("B18").Formula = "=COUNTIF(" & _
        FinanceRange("L", lastRow) & ",""Review"")"

    ws.Range("A19").Value = "Processed Invoices"
    ws.Range("B19").Formula = "=COUNTIF(" & _
        FinanceRange("M", lastRow) & ",""Processed"")"

    ws.Range("A20").Value = "Pending Invoices"
    ws.Range("B20").Formula = "=COUNTIF(" & _
        FinanceRange("M", lastRow) & ",""Pending"")"

    ws.Range("A21").Value = "Control Pass Rate"
    ws.Range("B21").Formula = "=IFERROR(B17/B16,""n.a."")"

    'SLA performance
    ws.Range("A22").Value = "SLA Met"
    ws.Range("B22").Formula = "=COUNTIF(" & _
        FinanceRange("W", lastRow) & ",""Met"")"

    ws.Range("A23").Value = "SLA Breached"
    ws.Range("B23").Formula = "=COUNTIF(" & _
        FinanceRange("W", lastRow) & ",""Breached"")"

    ws.Range("A24").Value = "SLA Compliance Rate"
    ws.Range("B24").Formula = _
        "=IFERROR(B22/(B22+B23),""n.a."")"

    ws.Range("A25").Value = "SLA Compliance Target"
    ws.Range("B25").Formula = "='Control'!C9"

    ws.Range("A26").Value = "SLA Target Variance"
    ws.Range("B26").Formula = _
        "=IFERROR((B24-B25)*100,""n.a."")"

    ws.Range("A27").Value = "Average Processing Days"
    ws.Range("B27").Formula = "=IFERROR(AVERAGE(" & _
        FinanceRange("V", lastRow) & "),""n.a."")"

    ws.Range("A28").Value = "Pending SLA Breaches"
    ws.Range("B28").Formula = "=COUNTIF(" & _
        FinanceRange("W", lastRow) & ",""Open - Breached"")"

    'Metric definitions
    ws.Range("C5").Value = "Validated and processed invoice value (LKR)"
    ws.Range("C6").Value = "Payments recorded through the reporting date"
    ws.Range("C7").Value = "Posted amount minus payments"
    ws.Range("C8").Value = "Outstanding amounts past the due date"

    ws.Range("C21").Value = "Passed controls divided by total records"
    ws.Range("C24").Value = "Completed invoices meeting SLA / completed invoices"
    ws.Range("C25").Value = "Simulated management target"
    ws.Range("C26").Value = "Actual minus target in percentage points"
    ws.Range("C27").Value = "Mean processing time in calendar days"
    ws.Range("C28").Value = "Open invoices exceeding the SLA"

    'Format report
    With ws.Range("A1:C1")

        .Interior.Color = RGB(35, 59, 80)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 14
        .RowHeight = 28

    End With

    With ws.Range("A4:C4,A15:C15")

        .Interior.Color = RGB(51, 107, 135)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True

    End With

    ws.Range("B5:B8").NumberFormat = "#,##0.00"
    ws.Range("B13").NumberFormat = "#,##0.00"

    ws.Range("B9:B12,B16:B20,B22:B23,B28").NumberFormat = "#,##0"

    ws.Range("B21,B24:B25").NumberFormat = "0.00%"

    ws.Range("B26").NumberFormat = "0.00"" pp"""
    ws.Range("B27").NumberFormat = "0.00"

    'Highlight SLA performance
    With ws.Range("B24")

        .FormatConditions.Delete

        With .FormatConditions.Add( _
            Type:=xlExpression, _
            Formula1:="=AND(ISNUMBER(B24),B24<B25)")

            .Interior.Color = RGB(255, 199, 206)
            .Font.Color = RGB(156, 0, 6)

        End With

        With .FormatConditions.Add( _
            Type:=xlExpression, _
            Formula1:="=AND(ISNUMBER(B24),B24>=B25)")

            .Interior.Color = RGB(198, 239, 206)
            .Font.Color = RGB(0, 97, 0)

        End With

    End With

    ws.Range("A1:A28").Font.Bold = True

    ws.Columns("A:C").AutoFit

    ws.Activate

    If Not automationMode Then
        MsgBox "KPI Summary generated successfully.", _
            vbInformation, "Finance Operations"
    End If

    Exit Sub

ErrorHandler:

    If automationMode Then
        Err.Raise Err.Number, Err.Source, Err.Description
    End If

    MsgBox "KPI generation failed: " & Err.Description, _
        vbCritical, "Finance Operations"

End Sub


Public Sub RunFullAutomation()

    Dim currentStep As String
    Dim startTime As Date
    Dim oldScreenUpdating As Boolean
    Dim errorMessage As String
    Dim wsKPI As Worksheet
    Dim checkCell As Range

    startTime = Now
    oldScreenUpdating = Application.ScreenUpdating

    On Error GoTo ErrorHandler

    automationMode = True
    Application.ScreenUpdating = False

    currentStep = "Source Verification"
    CheckSourceData

    currentStep = "Invoice Validation"
    ValidateInvoices

    currentStep = "Duplicate Detection"
    CheckDuplicateInvoices

    currentStep = "Three-Way Matching"
    PerformThreeWayMatching

    currentStep = "Exception Reporting"
    GenerateExceptionReport

    currentStep = "Financial Analytics"
    CalculateFinanceMetrics

    currentStep = "KPI Reporting"
    GenerateKPISummary

    currentStep = "Final KPI Verification"
    Set wsKPI = ThisWorkbook.Worksheets("KPI Summary")
    wsKPI.Calculate

    For Each checkCell In wsKPI.Range("B5:B13,B16:B28")
        If IsError(checkCell.Value) Then
            Err.Raise vbObjectError + 402, , _
                "Formula error in KPI Summary!" & checkCell.Address(False, False)
        End If
    Next checkCell

    If Not IsNumeric(wsKPI.Range("B13").Value) Then
        Err.Raise vbObjectError + 403, , "Balance reconciliation is unavailable."
    End If

    If Abs(CDbl(wsKPI.Range("B13").Value)) > 0.01 Then
        Err.Raise vbObjectError + 404, , "Posted amount does not reconcile to payments and outstanding balances."
    End If

    If CLng(wsKPI.Range("B16").Value) <> _
        CLng(wsKPI.Range("B17").Value) + CLng(wsKPI.Range("B18").Value) Then
        Err.Raise vbObjectError + 405, , "Control totals do not reconcile."
    End If

    automationMode = False
    Application.ScreenUpdating = oldScreenUpdating

    wsKPI.Activate

    MsgBox "FINANCE AUTOMATION COMPLETED" & _
        vbNewLine & vbNewLine & _
        "All reports generated and checked successfully." & vbNewLine & _
        "Execution time: " & DateDiff("s", startTime, Now) & " seconds", _
        vbInformation, "Finance Operations"

    Exit Sub

ErrorHandler:

    errorMessage = Err.Description
    automationMode = False
    Application.ScreenUpdating = oldScreenUpdating

    MsgBox "AUTOMATION FAILED" & vbNewLine & vbNewLine & _
        "Step: " & currentStep & vbNewLine & _
        "Error: " & errorMessage, vbCritical, "Finance Operations"

End Sub
