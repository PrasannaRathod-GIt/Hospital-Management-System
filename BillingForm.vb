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
    Private btnAdd As Button
    Private btnUpdate As Button
    Private btnDelete As Button
    Private btnClear As Button
    Private btnPrint As Button
    Private btnExit As Button
    Private dgvBills As DataGridView
    Private patientIDs As Dictionary(Of String, Integer)
    Private appointmentIDs As Dictionary(Of String, Integer)
    Private sidebar As Panel
    Private headerPanel As Panel
    Private contentPanel As Panel

    Public Sub New()
        patientIDs = New Dictionary(Of String, Integer)
        appointmentIDs = New Dictionary(Of String, Integer)
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Billing Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        ' Sidebar
        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        ' Header Panel
        headerPanel = UIStyling.CreateHeaderPanel("Billing Management", Me)
        headerPanel.Width = Me.Width - sidebar.Width
        headerPanel.Location = New Point(sidebar.Width, 0)
        Me.Controls.Add(headerPanel)

        ' Content Panel
        contentPanel = New Panel()
        contentPanel.BackColor = UIStyling.BackgroundColor
        contentPanel.Location = New Point(sidebar.Width, headerPanel.Height)
        contentPanel.Size = New Size(Me.Width - sidebar.Width, Me.Height - headerPanel.Height)
        contentPanel.AutoScroll = True
        Me.Controls.Add(contentPanel)

        Dim startY As Integer = 20
        Dim labelWidth As Integer = 120
        Dim textBoxWidth As Integer = 250

        ' Billing Information Section
        Dim lblSection As New Label()
        lblSection.Text = "Billing Information"
        lblSection.Font = UIStyling.TitleFont
        lblSection.ForeColor = UIStyling.DarkGray
        lblSection.Location = New Point(30, startY)
        lblSection.AutoSize = True
        contentPanel.Controls.Add(lblSection)

        ' Bill ID
        Dim lblID As New Label()
        lblID.Text = "Bill ID:"
        lblID.Location = New Point(30, startY + 40)
        lblID.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblID)
        contentPanel.Controls.Add(lblID)

        txtBillID = New TextBox()
        txtBillID.Location = New Point(160, startY + 35)
        txtBillID.Size = New Size(textBoxWidth, 25)
        txtBillID.ReadOnly = True
        txtBillID.BackColor = UIStyling.LightGray
        UIStyling.StyleTextBox(txtBillID)
        contentPanel.Controls.Add(txtBillID)

        ' Patient ComboBox
        Dim lblPatient As New Label()
        lblPatient.Text = "Patient:"
        lblPatient.Location = New Point(30, startY + 80)
        lblPatient.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblPatient)
        contentPanel.Controls.Add(lblPatient)

        cmbPatient = New ComboBox()
        cmbPatient.Location = New Point(160, startY + 75)
        cmbPatient.Size = New Size(textBoxWidth, 25)
        cmbPatient.DropDownStyle = ComboBoxStyle.DropDownList
        cmbPatient.Font = UIStyling.BodyFont
        cmbPatient.BackColor = Color.White
        AddHandler cmbPatient.SelectedIndexChanged, AddressOf CmbPatient_SelectedIndexChanged
        contentPanel.Controls.Add(cmbPatient)

        ' Appointment ComboBox
        Dim lblAppointment As New Label()
        lblAppointment.Text = "Appointment:"
        lblAppointment.Location = New Point(30, startY + 120)
        lblAppointment.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblAppointment)
        contentPanel.Controls.Add(lblAppointment)

        cmbAppointment = New ComboBox()
        cmbAppointment.Location = New Point(160, startY + 115)
        cmbAppointment.Size = New Size(textBoxWidth, 25)
        cmbAppointment.DropDownStyle = ComboBoxStyle.DropDownList
        cmbAppointment.Font = UIStyling.BodyFont
        cmbAppointment.BackColor = Color.White
        contentPanel.Controls.Add(cmbAppointment)

        ' Amount
        Dim lblAmount As New Label()
        lblAmount.Text = "Amount:"
        lblAmount.Location = New Point(30, startY + 160)
        lblAmount.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblAmount)
        contentPanel.Controls.Add(lblAmount)

        txtAmount = New TextBox()
        txtAmount.Location = New Point(160, startY + 155)
        txtAmount.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtAmount)
        contentPanel.Controls.Add(txtAmount)

        ' Bill Date
        Dim lblDate As New Label()
        lblDate.Text = "Bill Date:"
        lblDate.Location = New Point(30, startY + 200)
        lblDate.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblDate)
        contentPanel.Controls.Add(lblDate)

        dtpBillDate = New DateTimePicker()
        dtpBillDate.Location = New Point(160, startY + 195)
        dtpBillDate.Size = New Size(textBoxWidth, 25)
        dtpBillDate.Format = DateTimePickerFormat.Short
        dtpBillDate.Font = UIStyling.BodyFont
        contentPanel.Controls.Add(dtpBillDate)

        ' Paid CheckBox
        Dim lblPaid As New Label()
        lblPaid.Text = "Paid:"
        lblPaid.Location = New Point(30, startY + 240)
        lblPaid.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblPaid)
        contentPanel.Controls.Add(lblPaid)

        chkPaid = New CheckBox()
        chkPaid.Location = New Point(160, startY + 240)
        chkPaid.Size = New Size(20, 25)
        contentPanel.Controls.Add(chkPaid)

        ' Buttons
        btnAdd = New Button()
        btnAdd.Text = "Add"
        btnAdd.Location = New Point(30, startY + 290)
        UIStyling.StyleButton(btnAdd, UIStyling.SuccessColor)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click
        contentPanel.Controls.Add(btnAdd)

        btnUpdate = New Button()
        btnUpdate.Text = "Update"
        btnUpdate.Location = New Point(140, startY + 290)
        UIStyling.StyleButton(btnUpdate, UIStyling.PrimaryColor)
        AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click
        contentPanel.Controls.Add(btnUpdate)

        btnDelete = New Button()
        btnDelete.Text = "Delete"
        btnDelete.Location = New Point(250, startY + 290)
        UIStyling.StyleButton(btnDelete, UIStyling.DangerColor)
        AddHandler btnDelete.Click, AddressOf BtnDelete_Click
        contentPanel.Controls.Add(btnDelete)

        btnClear = New Button()
        btnClear.Text = "Clear"
        btnClear.Location = New Point(360, startY + 290)
        UIStyling.StyleButton(btnClear, UIStyling.WarningColor)
        AddHandler btnClear.Click, AddressOf BtnClear_Click
        contentPanel.Controls.Add(btnClear)

        btnPrint = New Button()
        btnPrint.Text = "Print"
        btnPrint.Location = New Point(470, startY + 290)
        UIStyling.StyleButton(btnPrint, UIStyling.WarningColor)
        AddHandler btnPrint.Click, AddressOf BtnPrint_Click
        contentPanel.Controls.Add(btnPrint)

        btnExit = New Button()
        btnExit.Text = "Exit"
        btnExit.Location = New Point(580, startY + 290)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.Add(btnExit)

        ' DataGridView
        dgvBills = New DataGridView()
        dgvBills.Location = New Point(30, startY + 345)
        dgvBills.Size = New Size(contentPanel.Width - 60, 250)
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
        Try
            patientIDs.Clear()
            cmbPatient.Items.Clear()
            
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim da As New OleDbDataAdapter("SELECT PatientID, FirstName, LastName FROM [Patients] ORDER BY FirstName", conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                
                For Each row As DataRow In dt.Rows
                    Dim displayName As String = row("FirstName").ToString() & " " & row("LastName").ToString()
                    Dim patientID As Integer = Convert.ToInt32(row("PatientID"))
                    cmbPatient.Items.Add(displayName)
                    patientIDs(displayName) = patientID
                Next
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading patients: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub LoadAppointmentsByPatient()
        Try
            appointmentIDs.Clear()
            cmbAppointment.Items.Clear()
            cmbAppointment.Text = ""
            
            If cmbPatient.SelectedIndex = -1 Then
                Return
            End If

            Dim patientID As Integer = patientIDs(cmbPatient.Text)
            
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "SELECT AppointmentID, AppointmentDate, Status FROM [Appointments] WHERE PatientID=? ORDER BY AppointmentDate DESC"
                Dim cmd As New OleDbCommand(sql, conn)
                cmd.Parameters.AddWithValue("?", patientID)
                
                Dim da As New OleDbDataAdapter(cmd)
                Dim dt As New DataTable()
                da.Fill(dt)
                
                For Each row As DataRow In dt.Rows
                    Dim appointmentID As Integer = Convert.ToInt32(row("AppointmentID"))
                    Dim appDate As DateTime = Convert.ToDateTime(row("AppointmentDate"))
                    Dim status As String = row("Status").ToString()
                    Dim displayText As String = "Appt#" & appointmentID & " - " & appDate.ToShortDateString() & " (" & status & ")"
                    cmbAppointment.Items.Add(displayText)
                    appointmentIDs(displayText) = appointmentID
                Next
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
Dim sql As String =
    "SELECT B.BillID, B.PatientID, B.AppointmentID, " &
    "P.FirstName & ' ' & P.LastName AS PatientName, " &
    "B.Amount, B.BillDate, B.Paid " &
    "FROM Bills AS B " &
    "INNER JOIN Patients AS P ON B.PatientID = P.PatientID " &
    "ORDER BY B.BillDate DESC"
                Dim da As New OleDbDataAdapter(sql, conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvBills.DataSource = dt
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading bills: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        If cmbPatient.SelectedIndex = -1 Or cmbAppointment.SelectedIndex = -1 Or String.IsNullOrEmpty(txtAmount.Text) Then
            MessageBox.Show("Please select Patient, Appointment, and enter Amount!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "INSERT INTO [Bills] (PatientID, AppointmentID, Amount, BillDate, Paid) VALUES (?, ?, ?, ?, ?)"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = appointmentIDs(cmbAppointment.Text)
                    cmd.Parameters.Add("?", OleDbType.Currency).Value = Convert.ToDecimal(txtAmount.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpBillDate.Value
                    cmd.Parameters.Add("?", OleDbType.Boolean).Value = chkPaid.Checked
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Bill added successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadBills()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error adding bill: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtBillID.Text) Then
            MessageBox.Show("Please select a bill to update", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "UPDATE [Bills] SET PatientID=?, AppointmentID=?, Amount=?, BillDate=?, Paid=? WHERE BillID=?"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = appointmentIDs(cmbAppointment.Text)
                    cmd.Parameters.Add("?", OleDbType.Currency).Value = Convert.ToDecimal(txtAmount.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpBillDate.Value
                    cmd.Parameters.Add("?", OleDbType.Boolean).Value = chkPaid.Checked
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = Convert.ToInt32(txtBillID.Text)
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Bill updated successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadBills()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error updating bill: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtBillID.Text) Then
            MessageBox.Show("Please select a bill to delete", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show("Are you sure you want to delete this bill?", "Confirm Delete",
                                                   MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            Try
                Using conn As New OleDbConnection(Module1.connString)
                    conn.Open()
                    Dim cmd As New OleDbCommand("DELETE FROM [Bills] WHERE BillID=?", conn)
                    cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtBillID.Text))
                    cmd.ExecuteNonQuery()

                    MessageBox.Show("Bill deleted successfully!", "Success",
                                  MessageBoxButtons.OK, MessageBoxIcon.Information)
                    LoadBills()
                    ClearFields()
                End Using
            Catch ex As Exception
                MessageBox.Show("Error deleting bill: " & ex.Message, "Error",
                              MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As EventArgs)
        ClearFields()
    End Sub

    Private Sub BtnPrint_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtBillID.Text) Then
            MessageBox.Show("Please select a bill to print", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Dim printForm As New PrintForm()
            printForm.BillID = Convert.ToInt32(txtBillID.Text)
            printForm.PatientName = cmbPatient.Text
            printForm.AppointmentID = appointmentIDs(cmbAppointment.Text)
            printForm.Amount = Convert.ToDecimal(txtAmount.Text)
            printForm.BillDate = dtpBillDate.Value
            printForm.IsPaid = chkPaid.Checked
            printForm.ShowDialog()
        Catch ex As Exception
            MessageBox.Show("Error opening print form: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Me.Close()
    End Sub

    Private Sub DgvBills_SelectionChanged(sender As Object, e As EventArgs)
        If dgvBills.SelectedRows.Count > 0 Then
            Try
Dim row As DataGridViewRow = dgvBills.SelectedRows(0)

txtBillID.Text = row.Cells("BillID").Value.ToString()

' Select Patient
Dim patientId As Integer = Convert.ToInt32(row.Cells("PatientID").Value)

For Each item As String In cmbPatient.Items
    If patientIDs(item) = patientId Then
        cmbPatient.SelectedItem = item
        Exit For
    End If
Next

' Load appointments for that patient
LoadAppointmentsByPatient()

' Select correct Appointment
Dim appointmentId As Integer = Convert.ToInt32(row.Cells("AppointmentID").Value)

For Each item As String In cmbAppointment.Items
    If appointmentIDs(item) = appointmentId Then
        cmbAppointment.SelectedItem = item
        Exit For
    End If
Next

' Other fields
txtAmount.Text = row.Cells("Amount").Value.ToString()

If row.Cells("BillDate").Value IsNot DBNull.Value Then
    dtpBillDate.Value = Convert.ToDateTime(row.Cells("BillDate").Value)
End If

chkPaid.Checked = Convert.ToBoolean(row.Cells("Paid").Value)
            Catch ex As Exception
                MessageBox.Show("Error: " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub BillingForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Module1.CreateBillsTableIfMissing()
        LoadPatientCombo()
        LoadBills()
    End Sub

End Class
