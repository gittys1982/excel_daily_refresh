Sub Generate_SKU_Form()
    Dim wsSource As Worksheet
    Dim wbNew As Workbook
    Dim lastRow As Long
    Dim FolderPath As String
    Dim baseFileName As String, fullFileName As String
    Dim targetDate As Date
    Dim monthStr As String, yearStr As String
    Dim version As Integer
    Dim fso As Object
    
    ' --- Configuration (NDA Compliant) ---
    Set wsSource = ThisWorkbook.Worksheets("CS_SKU_Data")
    FolderPath = "C:\Data\Corporate_Share\SKU_Directories\Exported_Forms\"
    
    ' 1. Calculate Target Date (Previous Month Execution)
    targetDate = DateAdd("m", -1, Date)
    
    ' Guaranteed English month notation for international DB ingestion templates
    monthStr = Choose(Month(targetDate), "Jan", "Feb", "Mar", "Apr", "May", "Jun", _
                                         "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
    
    yearStr = Format(targetDate, "yy") ' Example: "26"
    
    ' 2. Generate Base Standardized Filename
    baseFileName = "Enterprise_SKU_Registry_Ref_" & monthStr & "'" & yearStr & " v"
    
    ' 3. Calculate Dynamic Version Increment (v1, v2, v3...) via FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")
    version = 1
    Do While fso.FileExists(FolderPath & baseFileName & version & ".xlsx")
        version = version + 1
    Loop
    fullFileName = FolderPath & baseFileName & version & ".xlsx"
    
    ' 4. Isolate Data Structures (Values + Formats Only to Strip Macros/Links)
    lastRow = wsSource.Cells(wsSource.Rows.Count, "A").End(xlUp).Row
    Set wbNew = Workbooks.Add
    
    wsSource.Range("A1:M" & lastRow).Copy
    
    With wbNew.Sheets(1).Range("A1")
        .PasteSpecial Paste:=xlPasteFormats       ' Retain layout/header styling
        .PasteSpecial Paste:=xlPasteValues        ' Hardcode raw values (sever query dependencies)
        .PasteSpecial Paste:=xlPasteColumnWidths ' Keep identical grid structures
    End With
    
    Application.CutCopyMode = False
    
    ' 5. Execution and Validation
    On Error Resume Next
    wbNew.SaveAs FileName:=fullFileName, FileFormat:=xlOpenXMLWorkbook
    
    If Err.Number <> 0 Then
        MsgBox "Execution Failed! Network directory unreachable or path layout invalid.", vbCritical, "Error"
    Else
        MsgBox "Data pipeline package saved successfully as:" & vbCrLf & baseFileName & version, vbInformation, "Success"
    End If
    On Error GoTo 0
    
    wbNew.Close SaveChanges:=False
End Sub
