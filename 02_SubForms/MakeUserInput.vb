Public Class MakeUserInput
    Public InputValueOld As String
    Public InputValueNew As String
    Public Message As String
    Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As IntPtr, ByVal nIndex As Integer) As Integer
    Public Declare Function GetSystemMetrics Lib "user32.dll" (ByVal nIndex As Integer) As Integer
    Public Const GWL_STYLE As Integer = (-16)
    Public Const WS_VSCROLL As Integer = &H200000
    Public Const WS_HSCROLL As Integer = &H100000
    Dim TmlEntityYGS As New MFG_ENTITY.Op(Link.Mysql_YGSP_ConStr)

    Enum Status
        InActive
        Start
        Finish
    End Enum
    Public Result As Status = Status.InActive
    Dim rnd As New Random()
    Dim WMsg As New WarningForm
    Private Sub Button1_Click(sender As Object, e As EventArgs)
        Try
            Result = Status.Finish
            InputValueNew = InputTextBox.Text.Trim
            Me.Hide()
        Catch ex As Exception
            InputValueNew = "NaN"
        End Try
    End Sub
    Private Sub SelectUserInput_Load(sender As Object, e As EventArgs) Handles Me.Load
        Try
            Result = Status.Start
            RichTextBoxMessage.Text = Message
            RichTextBox_AutoSize(RichTextBoxMessage)
            InputTextBox.Text = ""
            If InputValueOld.Length > 0 Then
                InputTextBox.Text = InputValueOld
            End If
            InputTextBox.Select()
        Catch ex As Exception
            RichTextBoxMessage.Text = ""
            InputValueNew = "NaN"
        End Try
    End Sub
    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        Result = Status.InActive
        InputValueNew = "EXIT"
        Me.Close()
        MainForm.InspectionStatus(MainForm.CurrentCheckPoint, False)
        MainForm.ShowCompleteInspection()
    End Sub
    Private Sub RichTextBox_AutoSize(ByVal Rc As RichTextBox)
        Try

            'Center the text in the RichBox
            Rc.SelectAll()
            Rc.SelectionAlignment = HorizontalAlignment.Center
            'Is scrollbar visible?
            Dim bVScrollBar As Boolean
            bVScrollBar = ((GetWindowLong(Rc.Handle, GWL_STYLE) And WS_VSCROLL) = WS_VSCROLL)
            Select Case bVScrollBar
                Case True
                    'Scrollbar is visible - Make it smaller
                    Do
                        Rc.ZoomFactor = Rc.ZoomFactor - 0.01
                        bVScrollBar = ((GetWindowLong(Rc.Handle, GWL_STYLE) And WS_VSCROLL) = WS_VSCROLL)
                        'If the scrollbar is no longer visible we are done!
                        If bVScrollBar = False Then Exit Do
                    Loop
                Case False
                    'Scrollbar is not visible - Make it bigger
                    Do
                        Rc.ZoomFactor = Rc.ZoomFactor + 0.01
                        bVScrollBar = ((GetWindowLong(Rc.Handle, GWL_STYLE) And WS_VSCROLL) = WS_VSCROLL)
                        If bVScrollBar = True Then
                            Do
                                'Found the scrollbar, make smaller until bar is not visible
                                Rc.ZoomFactor = Rc.ZoomFactor - 0.01
                                bVScrollBar = ((GetWindowLong(Rc.Handle, GWL_STYLE) And WS_VSCROLL) = WS_VSCROLL)
                                'If the scrollbar is no longer visible we are done!
                                If bVScrollBar = False Then Exit Do
                            Loop
                            Exit Do
                        End If
                    Loop
            End Select
        Catch ex As Exception

        End Try
    End Sub
    Private Sub Button1_Click_1(sender As Object, e As EventArgs) Handles Button1.Click
        Try
            If MainForm.CurrentQCC_Version = "1.4" Then
                MainForm.PrintQcc_Rev2()
            Else
                MainForm.PrintQcc_Rev1()
            End If
        Catch ex As Exception

        End Try
    End Sub
    Private Sub InputTextBox_KeyDown(sender As Object, e As KeyEventArgs) Handles InputTextBox.KeyDown
        Try
            If e.KeyCode = Keys.Enter Then
                If MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveConnectionString.Length > 0 Then

                    Dim ErrMsg As String = ""
                    Dim TmlEty As New MFG_ENTITY.Op(Link.Mysql_YGSP_ConStr)
                    Dim Sql(0) As String

                    If MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveTableName = "QR_CHECK" Then 'DLM QR Label. Here connectionstring is empty
                        Dim CheckString = "MFR:YOKOGAWA;CAT:EXT S/N;S/N:"
                        Dim CheckString_New = "https://autoid.yokogawa.com/00/"
                        Dim SerialNo As String = MainForm.CustOrd.SERIAL_NO.ToUpper
                        Dim scanned = InputTextBox.Text.Trim().ToUpper()

                        If (CheckString.ToUpper & SerialNo.ToUpper) Like scanned & "*" Or
                            (CheckString_New.ToUpper & SerialNo.ToUpper) Like scanned & "*" Then

                            InputTextBox.BackColor = Color.Green
                            InputTextBox.Refresh()
                            Sql(0) = $"UPDATE cust_ord SET DLM_QR='{InputTextBox.Text.Trim}' WHERE INDEX_NO='{MainForm.CustOrd.INDEX_NO}';"
                            If Sql(0).Length = 0 Then
                                WMsg.Message = "Error: No Data to Save to DB!"
                                WMsg.ShowDialog()
                                Exit Sub
                            End If
                            TmlEntityYGS.ExecuteTransactionQuery(Sql, ErrMsg:=ErrMsg)
                            If ErrMsg.Length > 0 Then
                                WMsg.Message = $"Error: QR Update Error: {ErrMsg}"
                                WMsg.ShowDialog()
                                MainForm.InspectionStatus(MainForm.CurrentCheckPoint, False)
                                MainForm.wait(1)
                                Exit Sub
                            Else
                                MainForm.CustOrd = TmlEntityYGS.GetDatabaseTableAs_List(Of POCO_YGSP.cust_ord)("INDEX_NO", MainForm.CustOrd.INDEX_NO, ErrMsg:=ErrMsg).FirstOrDefault
                                If ErrMsg.Length > 0 Then
                                    WMsg.Message = $"Error: cust_ord read Error: {ErrMsg}"
                                    WMsg.ShowDialog()
                                    MainForm.InspectionStatus(MainForm.CurrentCheckPoint, False)
                                    MainForm.wait(1)
                                    Exit Sub
                                Else
                                    MainForm.InspectionStatus(MainForm.CurrentCheckPoint, True)
                                    MainForm.Button2.PerformClick()
                                    MainForm.wait(1)
                                    Exit Sub
                                End If
                            End If
                            Me.Close()
                        End If
                    ElseIf MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveTableField = "SERIAL_NO_BEFORE" Then

                        Dim SerialScan As String = InputTextBox.Text.Trim.ToUpper
                        If SerialScan.Length <> 9 Then
                            WMsg.Message = "Error: Serial No. [ " & SerialScan & " ] not correct!"
                            WMsg.ShowDialog()
                            Exit Sub
                        ElseIf SerialScan Like "?????????" Then
                            Dim CustOrdList = TmlEty.GetDatabaseTableAs_List(Of POCO_YGSP.cust_ord)("SERIAL_NO_BEFORE", SerialScan, ErrMsg:=ErrMsg)
                            If CustOrdList.Count > 1 Then
                                WMsg.Message = "Error: Before Serial No. [ " & SerialScan & " ] already used for modification!"
                                WMsg.ShowDialog()
                                Exit Sub
                            ElseIf CustOrdList.Count = 1 And MainForm.CoHeader.MS_CODE <> "MFGSV004" Then
                                If CustOrdList.Item(0).INDEX_NO <> MainForm.CustOrd.INDEX_NO Then
                                    WMsg.Message = "Error: Before Serial No. [ " & SerialScan & " ] already used for IndexNo.:" & CustOrdList.Item(0).INDEX_NO
                                    WMsg.ShowDialog()
                                    Exit Sub
                                End If
                            End If

                            If MainForm.CoHeader.MS_CODE = "MFGSV004" Then
                                If MainForm.CustOrd.SERIAL_NO_BEFORE Like "*-M*" Then
                                    WMsg.Message = "Error: For MFGSV004,  Before Serial No. cannot be with '-M'. Try make QCC + OrderTag again!"
                                    WMsg.ShowDialog()
                                    Exit Sub
                                End If
                                If MainForm.CustOrd.SERIAL_NO_BEFORE <> SerialScan Then
                                    WMsg.Message = "Error: For MFGSV004,  Before Serial No. needs to be [" & MainForm.CustOrd.SERIAL_NO_BEFORE & "]. Try make QCC + OrderTag again!"
                                    WMsg.ShowDialog()
                                    Exit Sub
                                End If
                            Else
                                If MainForm.CustOrd.SERIAL_NO = SerialScan Then
                                    WMsg.Message = "Error: Serial No. [ " & SerialScan & " ] Before and After cannot be same."
                                    WMsg.ShowDialog()
                                    Exit Sub
                                End If
                            End If

                            If Link.PlantID = "6Z00" Then
                                If Not (SerialScan Like "[9Y][014]???????") Then
                                    WMsg.Message = "Error: Serial No. [ " & SerialScan & " ] not correct!"
                                    WMsg.ShowDialog()
                                    Exit Sub
                                End If
                            ElseIf Link.PlantID = "5Q00" Then
                                If Not (SerialScan Like "[SY][53]???????") Then
                                    WMsg.Message = "Error: Serial No. [ " & SerialScan & " ] not correct!"
                                    WMsg.ShowDialog()
                                    Exit Sub
                                End If
                            Else
                                WMsg.Message = "Error: Unknown Plant ID:" & Link.PlantID
                                WMsg.ShowDialog()
                            End If
                        End If

                        Sql(0) = "UPDATE " & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveTableName
                        Sql(0) &= " SET " & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveTableField & " = "
                        Sql(0) &= "'" & InputTextBox.Text.Trim.ToUpper & "' "
                        Sql(0) &= "WHERE " & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputWhereFieldName & " = "
                        Sql(0) &= "'" & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputWhereFieldValue & "';"
                        If Sql(0).Length = 0 Then
                            WMsg.Message = "Error: No Data to Save to DB!"
                            WMsg.ShowDialog()
                            Exit Sub
                        End If
                        TmlEty.ExecuteTransactionQuery(Sql, ErrMsg:=ErrMsg)
                        If ErrMsg.Length = 0 Then
                            InputTextBox.BackColor = Color.Green
                            MainForm.wait(1)
                            MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveUserValue = InputTextBox.Text.Trim.ToUpper
                            MainForm.InspectionStatus(MainForm.CurrentCheckPoint, True)
                            MainForm.Button2.PerformClick()
                            Me.Close()
                        Else
                            InputTextBox.BackColor = Color.Red
                            MainForm.wait(1)
                            InputTextBox.BackColor = Color.White
                            MainForm.InspectionStatus(MainForm.CurrentCheckPoint, False)
                            WMsg.Message = "Error: " & ErrMsg
                            WMsg.ShowDialog()
                            Exit Sub
                        End If
                    ElseIf MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveTableField.Length > 0 Then

                        Sql(0) = "UPDATE " & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveTableName
                        Sql(0) &= " SET " & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveTableField & " = "
                        Sql(0) &= "'" & InputTextBox.Text.Trim.ToUpper & "' "
                        Sql(0) &= "WHERE " & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputWhereFieldName & " = "
                        Sql(0) &= "'" & MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputWhereFieldValue & "';"
                        If Sql(0).Length = 0 Then
                            WMsg.Message = "Error: No Data to Save to DB!"
                            WMsg.ShowDialog()
                            Exit Sub
                        End If
                        TmlEty.ExecuteTransactionQuery(Sql, ErrMsg:=ErrMsg)
                        If ErrMsg.Length = 0 Then
                            InputTextBox.BackColor = Color.Green
                            MainForm.wait(1)
                            MainForm.CurrentCheckPoint.MakeUserInputAction.UserInputSaveUserValue = InputTextBox.Text.Trim.ToUpper
                            MainForm.InspectionStatus(MainForm.CurrentCheckPoint, True)
                            MainForm.Button2.PerformClick()
                            Me.Close()
                        Else
                            InputTextBox.BackColor = Color.Red
                            MainForm.wait(1)
                            InputTextBox.BackColor = Color.White
                            MainForm.InspectionStatus(MainForm.CurrentCheckPoint, False)
                            WMsg.Message = "Error: " & ErrMsg
                            WMsg.ShowDialog()
                            Exit Sub
                        End If
                    Else
                        WMsg.Message = "Error: Unknown DB Table Field!"
                        WMsg.ShowDialog()
                        Exit Sub
                    End If





                End If
            End If
        Catch ex As Exception

        End Try
    End Sub

End Class