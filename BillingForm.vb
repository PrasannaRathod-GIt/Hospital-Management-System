Imports System.Windows.Forms
Imports System.Data.OleDb

Public Class BillingForm
    Inherits Form

    Private txtBillID As TextBox
    Private cmbPatient As ComboBox
    Private cmbAppointment As ComboBox
    Private txtAmount As TextBox
    Private dtpBillDate As DateTimePicker
    Private chkPaid As CheckBox
    Private btnAdd, btnUpdate, btnDelete, btnClear, btnPrint, btnExit As Button
    Private dgvBills As DataGridView
    Private patientIDs As New Dictionary(Of String, Integer)
    Private appointmentIDs As New Dictionary(Of String, Integer)
    Private sidebar, headerPanel, contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Billing Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        headerPanel = UIStyling.CreateHeaderPanel("Billing Management", Me)
        headerPanel.Width = Me.Width - sidebar.Width
        headerPanel.Location = New Point(sidebar.Width, 0)
        Me.Controls.Add(headerPanel)

        contentPanel = New Panel()
        contentPanel.BackColor = UIStyling.BackgroundColor
        contentPanel.Location = New Point(sidebar.Width, headerPanel.Height)
        contentPanel.Size = New Size(Me.Width - sidebar.Width, Me.Height - headerPanel.Height)
        contentPanel.AutoScroll = True
        Me.Controls.Add(contentPanel)

        Dim startY = 20
        Dim labelW = 120
        Dim textW = 250

        Dim lblSection As New Label()
        lblSection.Text = "Billing Information"
        lblSection.Font = UIStyling.TitleFont
        lblSection.ForeColor = UIStyling.DarkGray
        lblSection.Location = New Point(30, startY)
        lblSection.AutoSize = True
        contentPanel.Controls.Add(lblSection)

        ' Bill ID
        Dim lblID As New Label() With {.Text = "Bill ID:", .Location = New Point(30, startY + 40), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblID)
        txtBillID = New TextBox() With {.Location = New Point(160, startY + 35), .Size = New Size(textW, 25), .ReadOnly = True, .BackColor = UIStyling.LightGray}
        UIStyling.StyleTextBox(txtBillID)
        contentPanel.Controls.AddRange({lblID, txtBillID})

        ' Patient
        Dim lblPatient As New Label() With {.Text = "Patient:", .Location = New Point(30, startY + 80), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblPatient)
        cmbPatient = New ComboBox() With {.Location = New Point(160, startY + 75), .Size = New Size(textW, 25),
                                          .DropDownStyle = ComboBoxStyle.DropDownList, .Font = UIStyling.BodyFont,
                                          .BackColor = Color.White}
        AddHandler cmbPatient.SelectedIndexChanged, AddressOf CmbPatient_SelectedIndexChanged
        contentPanel.Controls.AddRange({lblPatient, cmbPatient})

        ' Appointment
        Dim lblAppointment As New Label() With {.Text = "Appointment:", .Location = New Point(30, startY + 120), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblAppointment)
        cmbAppointment = New ComboBox() With {.Location = New Point(160, startY + 115), .Size = New Size(textW, 25),
                                              .DropDownStyle = ComboBoxStyle.DropDownList, .Font = UIStyling.BodyFont,
                                              .BackColor = Color.White}
        contentPanel.Controls.AddRange({lblAppointment, cmbAppointment})

        ' Amount
        Dim lblAmount As New Label() With {.Text = "Amount:", .Location = New Point(30, startY + 160), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblAmount)
        txtAmount = New TextBox() With {.Location = New Point(160, startY + 155), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtAmount)
        contentPanel.Controls.AddRange({lblAmount, txtAmount})

        ' Bill Date
        Dim lblDate As New Label() With {.Text = "Bill Date:", .Location = New Point(30, startY + 200), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblDate)
        dtpBillDate = New DateTimePicker() With {.Location = New Point(160, startY + 195), .Size = New Size(textW, 25),
                                                 .Format = DateTimePickerFormat.Short, .Font = UIStyling.BodyFont}
        contentPanel.Controls.AddRange({lblDate, dtpBillDate})

        ' Paid
        Dim lblPaid As New Label() With {.Text = "Paid:", .Location = New Point(30, startY + 240), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblPaid)
        chkPaid = New CheckBox() With {.Location = New Point(160, startY + 240), .Size = New Size(20, 25)}
        contentPanel.Controls.AddRange({lblPaid, chkPaid})

        ' Buttons
        btnAdd = New Button() With {.Text = "Add", .Location = New Point(30, startY + 290)}
        btnUpdate = New Button() With {.Text = "Update", .Location = New Point(140, startY + 290)}
        btnDelete = New Button() With {.Text = "Delete", .Location = New Point(250, startY + 290)}
        btnClear = New Button() With {.Text = "Clear", .Location = New Point(360, startY + 290)}
        btnPrint = New Button() With {.Text = "Print", .Location = New Point(470, startY + 290)}
        btnExit = New Button() With {.Text = "Exit", .Location = New Point(580, startY + 290)}
        UIStyling.StyleButton(btnAdd, UIStyling.SuccessColor)
        UIStyling.StyleButton(btnUpdate, UIStyling.PrimaryColor)
        UIStyling.StyleButton(btnDelete, UIStyling.DangerColor)
        UIStyling.StyleButton(btnClear, UIStyling.WarningColor)
        UIStyling.StyleButton(btnPrint, UIStyling.WarningColor)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click
        AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click
        AddHandler btnDelete.Click, AddressOf BtnDelete_Click
        AddHandler btnClear.Click, AddressOf BtnClear_Click
        AddHandler btnPrint.Click, AddressOf BtnPrint_Click
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.AddRange({btnAdd, btnUpdate, btnDelete, btnClear, btnPrint, btnExit})

        ' DataGridView
        dgvBills = New DataGridView() With {.Location = New Point(30, startY + 345), .Size = New Size(contentPanel.Width - 60, 250)}
        UIStyling.StyleDataGridView(dgvBills)
        AddHandler dgvBills.SelectionChanged, AddressOf DgvBills_SelectionChanged
        contentPanel.Controls.Add(dgvBills)
    End Sub

    Private Sub ClearFields()
        txtBillID.Clear()
        cmbPatient.SelectedIndex = -1
        cmbAppointment.Items.Clear()
        txtAmount.Clear()
        dtpBillDate.Value = DateTime.Now
        chkPaid.Checked = False
        cmbPatient.Focus()
    End Sub

    Private Sub LoadPatientCombo()
        patientIDs.Clear()
        cmbPatient.Items.Clear()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim da As New OleDbDataAdapter("SELECT PatientID, FirstName, LastName FROM [Patients] ORDER BY FirstName", conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                For Each row In dt.Rows
                    Dim name = $"{row("FirstName")} {row("LastName")}"
                    cmbPatient.Items.Add(name)
                    patientIDs(name) = Convert.ToInt32(row("PatientID"))
                Next
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading patients: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub LoadAppointmentsByPatient()
        appointmentIDs.Clear()
        cmbAppointment.Items.Clear()
        If cmbPatient.SelectedIndex = -1 Then Return
        Dim patientID = patientIDs(cmbPatient.Text)
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql = "SELECT AppointmentID, AppointmentDate, Status FROM [Appointments] WHERE PatientID=? ORDER BY AppointmentDate DESC"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.AddWithValue("?", patientID)
                    Using da As New OleDbDataAdapter(cmd)
                        Dim dt As New DataTable()
                        da.Fill(dt)
                        For Each row In dt.Rows
                            Dim id = Convert.ToInt32(row("AppointmentID"))
                            Dim dtVal = Convert.ToDateTime(row("AppointmentDate"))
                            Dim status = row("Status").ToString()
                            Dim text = $"Appt#{id} - {dtVal.ToShortDateString()} ({status})"
                            cmbAppointment.Items.Add(text)
                            appointmentIDs(text) = id
                        Next
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading appointments: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub CmbPatient_SelectedIndexChanged(sender As Object, e As EventArgs)
        LoadAppointmentsByPatient()
    End Sub

    Private Sub LoadBills()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql = "SELECT B.BillID, B.PatientID, B.AppointmentID, " &
                          "P.FirstName & ' ' & P.LastName AS PatientName, " &
                          "B.Amount, B.BillDate, B.Paid " &
                          "FROM Bills AS B INNER JOIN Patients AS P ON B.PatientID = P.PatientID " &
                          "ORDER BY B.BillDate DESC"
                Using da As New OleDbDataAdapter(sql, conn)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    dgvBills.DataSource = dt
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading bills: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        If cmbPatient.SelectedIndex = -1 Or cmbAppointment.SelectedIndex = -1 Or String.IsNullOrEmpty(txtAmount.Text) Then
            MessageBox.Show("Please select Patient, Appointment, and enter Amount!", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Using cmd As New OleDbCommand("INSERT INTO [Bills] (PatientID, AppointmentID, Amount, BillDate, Paid) VALUES (?, ?, ?, ?, ?)", conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = appointmentIDs(cmbAppointment.Text)
                    cmd.Parameters.Add("?", OleDbType.Currency).Value = Convert.ToDecimal(txtAmount.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpBillDate.Value
                    cmd.Parameters.Add("?", OleDbType.Boolean).Value = chkPaid.Checked
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Bill added successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadBills()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error adding bill: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtBillID.Text) Then
            MessageBox.Show("Please select a bill to update", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Using cmd As New OleDbCommand("UPDATE [Bills] SET PatientID=?, AppointmentID=?, Amount=?, BillDate=?, Paid=? WHERE BillID=?", conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = appointmentIDs(cmbAppointment.Text)
                    cmd.Parameters.Add("?", OleDbType.Currency).Value = Convert.ToDecimal(txtAmount.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpBillDate.Value
                    cmd.Parameters.Add("?", OleDbType.Boolean).Value = chkPaid.Checked
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = Convert.ToInt32(txtBillID.Text)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Bill updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadBills()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error updating bill: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtBillID.Text) Then
            MessageBox.Show("Please select a bill to delete", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If MessageBox.Show("Are you sure you want to delete this bill?", "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                Using conn As New OleDbConnection(Module1.connString)
                    conn.Open()
                    Using cmd As New OleDbCommand("DELETE FROM [Bills] WHERE BillID=?", conn)
                        cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtBillID.Text))
                        cmd.ExecuteNonQuery()
                    End Using
                End Using
                MessageBox.Show("Bill deleted successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadBills()
                ClearFields()
            Catch ex As Exception
                MessageBox.Show("Error deleting bill: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As EventArgs)
        ClearFields()
    End Sub

    Private Sub BtnPrint_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtBillID.Text) Then
            MessageBox.Show("Please select a bill to print", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Dim pf As New PrintForm()
            pf.BillID = Convert.ToInt32(txtBillID.Text)
            pf.PatientName = cmbPatient.Text
            pf.AppointmentID = appointmentIDs(cmbAppointment.Text)
            pf.Amount = Convert.ToDecimal(txtAmount.Text)
            pf.BillDate = dtpBillDate.Value
            pf.IsPaid = chkPaid.Checked
            pf.ShowDialog()
        Catch ex As Exception
            MessageBox.Show("Error opening print form: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Me.Close()
    End Sub

    Private Sub DgvBills_SelectionChanged(sender As Object, e As EventArgs)
        If dgvBills.SelectedRows.Count = 0 Then Return
        Dim row = dgvBills.SelectedRows(0)
        txtBillID.Text = row.Cells("BillID").Value.ToString()
        Dim patientId = Convert.ToInt32(row.Cells("PatientID").Value)
        For Each item In cmbPatient.Items
            If patientIDs(item) = patientId Then
                cmbPatient.SelectedItem = item
                Exit For
            End If
        Next
        LoadAppointmentsByPatient()
        Dim appId = Convert.ToInt32(row.Cells("AppointmentID").Value)
        For Each item In cmbAppointment.Items
            If appointmentIDs(item) = appId Then
                cmbAppointment.SelectedItem = item
                Exit For
            End If
        Next
        txtAmount.Text = row.Cells("Amount").Value.ToString()
        If row.Cells("BillDate").Value IsNot DBNull.Value Then
            dtpBillDate.Value = Convert.ToDateTime(row.Cells("BillDate").Value)
        End If
        chkPaid.Checked = Convert.ToBoolean(row.Cells("Paid").Value)
    End Sub

    Private Sub BillingForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Module1.CreateBillsTableIfMissing()
        LoadPatientCombo()
        LoadBills()
    End Sub
End Class