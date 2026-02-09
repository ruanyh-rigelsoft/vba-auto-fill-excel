Option Explicit

Private Sub ComboBox1_Change()
    
End Sub

' --- UserForm Initialize Event ---
Private Sub UserForm_Initialize()
    ' 1. Set Applier dropdown options
    With Me.cmbApplier
        .AddItem "aaa"
        .AddItem "ccc"
        .ListIndex = 0 ' Default selection
    End With
    
    ' 2. Set Email_name dropdown options (1 to 5)
    Dim i As Integer
    For i = 1 To 5
        Me.cmbEmail.AddItem i
    Next i
    Me.cmbEmail.ListIndex = 0 ' Default selection
    
    ' 3. Set form title
    Me.Caption = "Add New Business Record"
End Sub

' --- Cancel Button Click Event ---
Private Sub btnClose_Click()
    Unload Me
End Sub

' --- Submit Button Click Event (Core Logic) ---
Private Sub btnSubmit_Click()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim nextRow As Long
    Dim maxNo As Long
    Dim inputAddr As String
    
    ' Set target worksheet as active sheet
    Set ws = ActiveSheet
    
    ' --- 1. Validate Address (Business Rule #3) ---
    inputAddr = Trim(Me.txtAddress.Value)
    If inputAddr = "" Then
        MsgBox "Error: [Address] is a required field." & vbCrLf & _
               "Please enter the address and try again.", _
               vbExclamation, "Missing Input"
        Me.txtAddress.SetFocus
        Exit Sub ' Stop processing
    End If
    
    ' --- 2. Determine write position ---
    ' Data starts from row 3 (Row 1: Title, Row 2: Header)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Ensure data starts from row 3 if only headers exist
    If lastRow < 2 Then lastRow = 2
    nextRow = lastRow + 1
    
    ' --- 3. Calculate NO. (Business Rule #1) ---
    ' Get max value from column A, start from 1 if no data exists
    If lastRow = 2 Then
        maxNo = 1
    Else
        maxNo = Application.WorksheetFunction.Max(ws.Range("A3:A" & lastRow)) + 1
    End If
    
    ' --- 4. Write data to worksheet ---
    With ws
        ' Column A: NO.
        .Cells(nextRow, 1).Value = maxNo
        
        ' Column B: applier (dropdown value)
        .Cells(nextRow, 2).Value = Me.cmbApplier.Value
        
        ' Column C: address (user input)
        .Cells(nextRow, 3).Value = inputAddr
        
        ' Column D: date (today, YYYY/MM/DD)
        .Cells(nextRow, 4).Value = Format(Date, "yyyy/mm/dd")
        
        ' Column E: start_time (current time - 20 minutes)
        .Cells(nextRow, 5).Value = Format(DateAdd("n", -20, Now), "hh:mm")
        .Cells(nextRow, 5).NumberFormat = "hh:mm"
        
        ' Column F: end_time (current time)
        .Cells(nextRow, 6).Value = Format(Now, "hh:mm")
        .Cells(nextRow, 6).NumberFormat = "hh:mm"
        
        ' Column G: email_name (dropdown value)
        .Cells(nextRow, 7).Value = Me.cmbEmail.Value
        
        ' Column H: result (leave blank)
        .Cells(nextRow, 8).Value = ""
        
        ' Column I: process_time (leave blank)
        .Cells(nextRow, 9).Value = ""
    End With
    
    ' --- 5. Finalize ---
    MsgBox "The record has been added successfully." & vbCrLf & _
           "NO.: " & maxNo, _
           vbInformation, "Completed"
    
    Unload Me ' Close the form
End Sub


