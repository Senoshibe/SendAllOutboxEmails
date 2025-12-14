Option Explicit
 
Sub SendAllOutboxEmails()
    Dim ns As Outlook.Namespace
    Dim outbox As Outlook.MAPIFolder
    Dim itm As Object
    Dim m As Outlook.MailItem
    Dim sentCount As Long, errCount As Long
    Dim i As Long
 
    Set ns = Application.GetNamespace("MAPI")
    Set outbox = ns.GetDefaultFolder(olFolderOutbox)
 
    sentCount = 0
    errCount = 0
 
    ' Iterate backwards so moving items out doesn't break enumeration
    For i = outbox.Items.Count To 1 Step -1
        Set itm = outbox.Items(i)
        If TypeOf itm Is Outlook.MailItem Then
            Set m = itm
            On Error Resume Next
            m.Send
            If Err.Number <> 0 Then
                errCount = errCount + 1
                Err.Clear
            Else
                sentCount = sentCount + 1
            End If
            On Error GoTo 0
            DoEvents
        End If
    Next i
 
    MsgBox "Outbox processed." & vbCrLf & _
           "Sent: " & sentCount & vbCrLf & _
           "Errors: " & errCount, vbInformation
End Sub
