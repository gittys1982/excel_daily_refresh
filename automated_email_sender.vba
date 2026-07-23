Sub Dispatch_Automated_Report()
    Dim CDO_Msg As Object
    Dim FolderPath As String
    Dim FileName As String
    Dim LatestFile As String
    Dim LatestDate As Date
    Dim Schema As String
    
    ' 1. Directory Traversal & Analytics Asset Querying
    FolderPath = "C:\Data\Corporate_Share\SKU_Directories\Exported_Forms\"
    If Right(FolderPath, 1) <> "\" Then FolderPath = FolderPath & "\"
    
    ' Locate the most contemporary Excel asset containing the target connection tag
    FileName = Dir(FolderPath & "*Registry*.xl*")
    LatestDate = DateSerial(1980, 1, 1)
    
    Do While FileName <> ""
        If FileDateTime(FolderPath & FileName) > LatestDate Then
            LatestDate = FileDateTime(FolderPath & FileName)
            LatestFile = FolderPath & FileName
        End If
        FileName = Dir
    Loop
    
    ' Asset Verification
    If LatestFile = "" Then
        MsgBox "Target update file not found in the specified repository!", vbCritical, "Error"
        Exit Sub
    End If

    ' 2. CDO Infrastructure Configuration & Direct Mapping
    Set CDO_Msg = CreateObject("CDO.Message")
    Schema = "http://schemas.microsoft.com/cdo/configuration/"
    
    ' Load default configuration parameters into the communication instance
    CDO_Msg.Configuration.Load -1
    
    ' Map connection fields directly for external secure SMTP transfer protocols
    With CDO_Msg.Configuration.Fields
        .Item(Schema & "sendusing") = 2
        .Item(Schema & "smtpserver") = "://enterprise-mail.com" ' Secure SMTP Endpoint Placeholder
        .Item(Schema & "smtpserverport") = 465
        .Item(Schema & "smtpauthenticate") = 1
        .Item(Schema & "sendusername") = "analytics.reporting@enterprise-domain.com"
        .Item(Schema & "sendpassword") = "ENCRYPTED_APPLICATION_TOKEN_PLACEHOLDER" ' Hidden for security
        .Item(Schema & "smtpusessl") = True
        .Update
    End With

    ' 3. MIME Payload Generation & Routing
    With CDO_Msg
        .To = "stakeholder.analytics@datalab-partner.com"
        .From = "analytics.reporting@enterprise-domain.com"
        .BCC = "analytics.reporting@enterprise-domain.com" ' System log copy
        .Subject = "Automated Data Ingestion — Corporate SKU Registry Update"
        
        .TextBody = "Hello Team," & vbCrLf & vbCrLf & _
                    "Please find attached the latest optimized SKU registry dataset compiled for the Data Warehouse / OLAP Tabular model ingestion." & vbCrLf & vbCrLf & _
                    "This is an automated transmission pipeline." & vbCrLf & vbCrLf & _
                    "Best regards," & vbCrLf & _
                    "Vladislav Turcan" & vbCrLf & _
                    "Data Analyst / BI & Automation Specialist" & vbCrLf & _
                    "Reporting & Process Automation Division"
        
        .AddAttachment LatestFile
        .BodyPart.Charset = "utf-8" ' Force global UTF-8 encoding compliance
        .Send
    End With

    MsgBox "Report successfully dispatched! Attached asset: " & Mid(LatestFile, InStrRev(LatestFile, "\") + 1), vbInformation, "Pipeline Success"

    ' Terminate Objects
    Set CDO_Msg = Nothing
End Sub
