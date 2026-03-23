Imports System.Windows.Forms
Imports System.Data.OleDb

Public Class AppointmentForm
    Inherits Form

    Private txtAppointmentID As TextBox
    Private cmbPatient As ComboBox
    Private cmbDoctor As ComboBox
    Private dtpAppointmentDate As DateTimePicker
    Private cmbStatus As ComboBox
    Private txtNotes As TextBox
    Private btnAdd As Button
    Private btnUpdate As Button
    Private btnDelete As Button
    Private btnClear As Button
    Private btnExit As Button
    Private dgvAppointments As DataGridView
    Private patientIDs As Dictionary(Of String, Integer)
    Private doctorIDs As Dictionary(Of String, Integer)
    Private sidebar As Panel
    Private headerPanel As Panel
    Private contentPanel As Panel

    Public Sub New()
        patientIDs = New Dictionary(Of String, Integer)
        doctorIDs = New Dictionary(Of String, Integer)
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Appointment Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        ' Sidebar
        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        ' Header Panel
        headerPanel = UIStyling.CreateHeaderPanel("Appointment Management", Me)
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

        ' Appointment Information Section
        Dim lblSection As New Label()
        lblSection.Text = "Appointment Information"
        lblSection.Font = UIStyling.TitleFont
        lblSection.ForeColor = UIStyling.DarkGray
        lblSection.Location = New Point(30, startY)
        lblSection.AutoSize = True
        contentPanel.Controls.Add(lblSection)

        ' Appointment ID
        Dim lblID As New Label()
        lblID.Text = "Appointment ID:"
        lblID.Location = New Point(30, startY + 40)
        lblID.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblID)
        contentPanel.Controls.Add(lblID)

        txtAppointmentID = New TextBox()
        txtAppointmentID.Location = New Point(160, startY + 35)
        txtAppointmentID.Size = New Size(textBoxWidth, 25)
        txtAppointmentID.ReadOnly = True
        txtAppointmentID.BackColor = UIStyling.LightGray
        UIStyling.StyleTextBox(txtAppointmentID)
        contentPanel.Controls.Add(txtAppointmentID)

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
        contentPanel.Controls.Add(cmbPatient)

        ' Doctor ComboBox
        Dim lblDoctor As New Label()
        lblDoctor.Text = "Doctor:"
        lblDoctor.Location = New Point(30, startY + 120)
        lblDoctor.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblDoctor)
        contentPanel.Controls.Add(lblDoctor)

        cmbDoctor = New ComboBox()
        cmbDoctor.Location = New Point(160, startY + 115)
        cmbDoctor.Size = New Size(textBoxWidth, 25)
        cmbDoctor.DropDownStyle = ComboBoxStyle.DropDownList
        cmbDoctor.Font = UIStyling.BodyFont
        cmbDoctor.BackColor = Color.White
        contentPanel.Controls.Add(cmbDoctor)

        ' Appointment Date
        Dim lblDate As New Label()
        lblDate.Text = "Appointment Date:"
        lblDate.Location = New Point(30, startY + 160)
        lblDate.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblDate)
        contentPanel.Controls.Add(lblDate)

        dtpAppointmentDate = New DateTimePicker()
        dtpAppointmentDate.Location = New Point(160, startY + 155)
        dtpAppointmentDate.Size = New Size(textBoxWidth, 25)
        dtpAppointmentDate.Format = DateTimePickerFormat.Short
        dtpAppointmentDate.Font = UIStyling.BodyFont
        contentPanel.Controls.Add(dtpAppointmentDate)

        ' Status ComboBox
        Dim lblStatus As New Label()
        lblStatus.Text = "Status:"
        lblStatus.Location = New Point(30, startY + 200)
        lblStatus.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblStatus)
        contentPanel.Controls.Add(lblStatus)

        cmbStatus = New ComboBox()
        cmbStatus.Location = New Point(160, startY + 195)
        cmbStatus.Size = New Size(textBoxWidth, 25)
        cmbStatus.Items.AddRange(New String() {"Scheduled", "Completed", "Cancelled"})
        cmbStatus.DropDownStyle = ComboBoxStyle.DropDownList
        cmbStatus.Font = UIStyling.BodyFont
        cmbStatus.BackColor = Color.White
        contentPanel.Controls.Add(cmbStatus)

        ' Notes
        Dim lblNotes As New Label()
        lblNotes.Text = "Notes:"
        lblNotes.Location = New Point(30, startY + 240)
        lblNotes.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblNotes)
        contentPanel.Controls.Add(lblNotes)

        txtNotes = New TextBox()
        txtNotes.Location = New Point(160, startY + 235)
        txtNotes.Size = New Size(350, 60)
        txtNotes.Multiline = True
        UIStyling.StyleTextBox(txtNotes)
        contentPanel.Controls.Add(txtNotes)

        ' Buttons
        btnAdd = New Button()
        btnAdd.Text = "Add"
        btnAdd.Location = New Point(30, startY + 315)
        UIStyling.StyleButton(btnAdd, UIStyling.SuccessColor)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click
        contentPanel.Controls.Add(btnAdd)

        btnUpdate = New Button()
        btnUpdate.Text = "Update"
        btnUpdate.Location = New Point(140, startY + 315)
        UIStyling.StyleButton(btnUpdate, UIStyling.PrimaryColor)
        AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click
        contentPanel.Controls.Add(btnUpdate)

        btnDelete = New Button()
        btnDelete.Text = "Delete"
        btnDelete.Location = New Point(250, startY + 315)
        UIStyling.StyleButton(btnDelete, UIStyling.DangerColor)
        AddHandler btnDelete.Click, AddressOf BtnDelete_Click
        contentPanel.Controls.Add(btnDelete)

        btnClear = New Button()
        btnClear.Text = "Clear"
        btnClear.Location = New Point(360, startY + 315)
        UIStyling.StyleButton(btnClear, UIStyling.WarningColor)
        AddHandler btnClear.Click, AddressOf BtnClear_Click
        contentPanel.Controls.Add(btnClear)

        btnExit = New Button()
        btnExit.Text = "Exit"
        btnExit.Location = New Point(470, startY + 315)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.Add(btnExit)

        ' DataGridView
        dgvAppointments = New DataGridView()
        dgvAppointments.Location = New Point(30, startY + 370)
        dgvAppointments.Size = New Size(contentPanel.Width - 60, 250)
        UIStyling.StyleDataGridView(dgvAppointments)
        AddHandler dgvAppointments.SelectionChanged, AddressOf DgvAppointments_SelectionChanged
        contentPanel.Controls.Add(dgvAppointments)
    End Sub

    Private Sub ClearFields()
        txtAppointmentID.Clear()
        cmbPatient.SelectedIndex = -1
        cmbDoctor.SelectedIndex = -1
        dtpAppointmentDate.Value = DateTime.Now
        cmbStatus.SelectedIndex = -1
        txtNotes.Clear()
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

    Private Sub LoadDoctorCombo()
        Try
            doctorIDs.Clear()
            cmbDoctor.Items.Clear()
            
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim da As New OleDbDataAdapter("SELECT DoctorID, FirstName, LastName, Specialization FROM [Doctors] ORDER BY FirstName", conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                
                For Each row As DataRow In dt.Rows
                    Dim displayName As String = row("FirstName").ToString() & " " & row("LastName").ToString() & " (" & row("Specialization").ToString() & ")"
                    Dim doctorID As Integer = Convert.ToInt32(row("DoctorID"))
                    cmbDoctor.Items.Add(displayName)
                    doctorIDs(displayName) = doctorID
                Next
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading doctors: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub LoadAppointments()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
Dim sql As String =
    "SELECT A.AppointmentID, A.PatientID, A.DoctorID, A.AppointmentDate, A.Status, A.Notes, " &
    "P.FirstName & ' ' & P.LastName AS PatientName, " &
    "D.FirstName & ' ' & D.LastName AS DoctorName " &
    "FROM (Appointments AS A " &
    "INNER JOIN Patients AS P ON A.PatientID = P.PatientID) " &
    "INNER JOIN Doctors AS D ON A.DoctorID = D.DoctorID " &
    "ORDER BY A.AppointmentDate DESC"
                Dim da As New OleDbDataAdapter(sql, conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvAppointments.DataSource = dt
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading appointments: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        If cmbPatient.SelectedIndex = -1 Or cmbDoctor.SelectedIndex = -1 Or cmbStatus.SelectedIndex = -1 Then
            MessageBox.Show("Please select Patient, Doctor, and Status!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "INSERT INTO [Appointments] (PatientID, DoctorID, AppointmentDate, Status, Notes) VALUES (?, ?, ?, ?, ?)"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = doctorIDs(cmbDoctor.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpAppointmentDate.Value
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = cmbStatus.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtNotes.Text
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Appointment added successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadAppointments()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error adding appointment: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtAppointmentID.Text) Then
            MessageBox.Show("Please select an appointment to update", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "UPDATE [Appointments] SET PatientID=?, DoctorID=?, AppointmentDate=?, Status=?, Notes=? WHERE AppointmentID=?"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = doctorIDs(cmbDoctor.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpAppointmentDate.Value
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = cmbStatus.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtNotes.Text
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = Convert.ToInt32(txtAppointmentID.Text)
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Appointment updated successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadAppointments()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error updating appointment: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtAppointmentID.Text) Then
            MessageBox.Show("Please select an appointment to delete", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show("Are you sure you want to delete this appointment?", "Confirm Delete",
                                                   MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            Try
                Using conn As New OleDbConnection(Module1.connString)
                    conn.Open()
                    Dim cmd As New OleDbCommand("DELETE FROM [Appointments] WHERE AppointmentID=?", conn)
                    cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtAppointmentID.Text))
                    cmd.ExecuteNonQuery()

                    MessageBox.Show("Appointment deleted successfully!", "Success",
                                  MessageBoxButtons.OK, MessageBoxIcon.Information)
                    LoadAppointments()
                    ClearFields()
                End Using
            Catch ex As Exception
                MessageBox.Show("Error deleting appointment: " & ex.Message, "Error",
                              MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As EventArgs)
        ClearFields()
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Me.Close()
    End Sub

    Private Sub DgvAppointments_SelectionChanged(sender As Object, e As EventArgs)
        If dgvAppointments.SelectedRows.Count > 0 Then
            Try
Dim row As DataGridViewRow = dgvAppointments.SelectedRows(0)

txtAppointmentID.Text = row.Cells("AppointmentID").Value.ToString()

' Fix Patient
Dim patientName As String = row.Cells("PatientName").Value.ToString()
cmbPatient.SelectedItem = patientName

' Fix Doctor
Dim doctorName As String = row.Cells("DoctorName").Value.ToString()
cmbDoctor.SelectedItem = doctorName

' Other fields
If row.Cells("AppointmentDate").Value IsNot DBNull.Value Then
    dtpAppointmentDate.Value = Convert.ToDateTime(row.Cells("AppointmentDate").Value)
End If

cmbStatus.Text = row.Cells("Status").Value.ToString()
txtNotes.Text = row.Cells("Notes").Value.ToString()
            Catch ex As Exception
                MessageBox.Show("Error: " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub AppointmentForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Module1.CreateAppointmentsTableIfMissing()
        LoadPatientCombo()
        LoadDoctorCombo()
        LoadAppointments()
    End Sub

End Class
