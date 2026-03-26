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
    Private btnAdd, btnUpdate, btnDelete, btnClear, btnExit As Button
    Private dgvAppointments As DataGridView
    Private patientIDs As New Dictionary(Of String, Integer)
    Private doctorIDs As New Dictionary(Of String, Integer)
    Private sidebar, headerPanel, contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Appointment Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        headerPanel = UIStyling.CreateHeaderPanel("Appointment Management", Me)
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

        ' Section title
        Dim lblSection As New Label()
        lblSection.Text = "Appointment Information"
        lblSection.Font = UIStyling.TitleFont
        lblSection.ForeColor = UIStyling.DarkGray
        lblSection.Location = New Point(30, startY)
        lblSection.AutoSize = True
        contentPanel.Controls.Add(lblSection)

        ' Appointment ID
        Dim lblID As New Label() With {.Text = "Appointment ID:", .Location = New Point(30, startY + 40), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblID)
        txtAppointmentID = New TextBox() With {.Location = New Point(160, startY + 35), .Size = New Size(textW, 25),
                                               .ReadOnly = True, .BackColor = UIStyling.LightGray}
        UIStyling.StyleTextBox(txtAppointmentID)
        contentPanel.Controls.AddRange({lblID, txtAppointmentID})

        ' Patient
        Dim lblPatient As New Label() With {.Text = "Patient:", .Location = New Point(30, startY + 80), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblPatient)
        cmbPatient = New ComboBox() With {.Location = New Point(160, startY + 75), .Size = New Size(textW, 25),
                                          .DropDownStyle = ComboBoxStyle.DropDownList, .Font = UIStyling.BodyFont,
                                          .BackColor = Color.White}
        contentPanel.Controls.AddRange({lblPatient, cmbPatient})

        ' Doctor
        Dim lblDoctor As New Label() With {.Text = "Doctor:", .Location = New Point(30, startY + 120), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblDoctor)
        cmbDoctor = New ComboBox() With {.Location = New Point(160, startY + 115), .Size = New Size(textW, 25),
                                         .DropDownStyle = ComboBoxStyle.DropDownList, .Font = UIStyling.BodyFont,
                                         .BackColor = Color.White}
        contentPanel.Controls.AddRange({lblDoctor, cmbDoctor})

        ' Appointment Date
        Dim lblDate As New Label() With {.Text = "Appointment Date:", .Location = New Point(30, startY + 160), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblDate)
        dtpAppointmentDate = New DateTimePicker() With {.Location = New Point(160, startY + 155), .Size = New Size(textW, 25),
                                                        .Format = DateTimePickerFormat.Short, .Font = UIStyling.BodyFont}
        contentPanel.Controls.AddRange({lblDate, dtpAppointmentDate})

        ' Status
        Dim lblStatus As New Label() With {.Text = "Status:", .Location = New Point(30, startY + 200), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblStatus)
        cmbStatus = New ComboBox() With {.Location = New Point(160, startY + 195), .Size = New Size(textW, 25),
                                         .DropDownStyle = ComboBoxStyle.DropDownList, .Font = UIStyling.BodyFont,
                                         .BackColor = Color.White}
        cmbStatus.Items.AddRange(New String() {"Scheduled", "Completed", "Cancelled"})
        contentPanel.Controls.AddRange({lblStatus, cmbStatus})

        ' Notes
        Dim lblNotes As New Label() With {.Text = "Notes:", .Location = New Point(30, startY + 240), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblNotes)
        txtNotes = New TextBox() With {.Location = New Point(160, startY + 235), .Size = New Size(350, 60), .Multiline = True}
        UIStyling.StyleTextBox(txtNotes)
        contentPanel.Controls.AddRange({lblNotes, txtNotes})

        ' Buttons
        btnAdd = New Button() With {.Text = "Add", .Location = New Point(30, startY + 315)}
        btnUpdate = New Button() With {.Text = "Update", .Location = New Point(140, startY + 315)}
        btnDelete = New Button() With {.Text = "Delete", .Location = New Point(250, startY + 315)}
        btnClear = New Button() With {.Text = "Clear", .Location = New Point(360, startY + 315)}
        btnExit = New Button() With {.Text = "Exit", .Location = New Point(470, startY + 315)}
        UIStyling.StyleButton(btnAdd, UIStyling.SuccessColor)
        UIStyling.StyleButton(btnUpdate, UIStyling.PrimaryColor)
        UIStyling.StyleButton(btnDelete, UIStyling.DangerColor)
        UIStyling.StyleButton(btnClear, UIStyling.WarningColor)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click
        AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click
        AddHandler btnDelete.Click, AddressOf BtnDelete_Click
        AddHandler btnClear.Click, AddressOf BtnClear_Click
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.AddRange({btnAdd, btnUpdate, btnDelete, btnClear, btnExit})

        ' DataGridView
        dgvAppointments = New DataGridView() With {.Location = New Point(30, startY + 370), .Size = New Size(contentPanel.Width - 60, 250)}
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

    Private Sub LoadDoctorCombo()
        doctorIDs.Clear()
        cmbDoctor.Items.Clear()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim da As New OleDbDataAdapter("SELECT DoctorID, FirstName, LastName, Specialization FROM [Doctors] ORDER BY FirstName", conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                For Each row In dt.Rows
                    Dim name = $"{row("FirstName")} {row("LastName")} ({row("Specialization")})"
                    cmbDoctor.Items.Add(name)
                    doctorIDs(name) = Convert.ToInt32(row("DoctorID"))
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
                Dim sql = "SELECT A.AppointmentID, A.PatientID, A.DoctorID, A.AppointmentDate, A.Status, A.Notes, " &
                          "P.FirstName & ' ' & P.LastName AS PatientName, " &
                          "D.FirstName & ' ' & D.LastName AS DoctorName " &
                          "FROM (Appointments AS A INNER JOIN Patients AS P ON A.PatientID = P.PatientID) " &
                          "INNER JOIN Doctors AS D ON A.DoctorID = D.DoctorID " &
                          "ORDER BY A.AppointmentDate DESC"
                Using da As New OleDbDataAdapter(sql, conn)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    dgvAppointments.DataSource = dt
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading appointments: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        If cmbPatient.SelectedIndex = -1 Or cmbDoctor.SelectedIndex = -1 Or cmbStatus.SelectedIndex = -1 Then
            MessageBox.Show("Please select Patient, Doctor, and Status!", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Using cmd As New OleDbCommand("INSERT INTO [Appointments] (PatientID, DoctorID, AppointmentDate, Status, Notes) VALUES (?, ?, ?, ?, ?)", conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = doctorIDs(cmbDoctor.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpAppointmentDate.Value
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = cmbStatus.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtNotes.Text
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Appointment added successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadAppointments()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error adding appointment: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtAppointmentID.Text) Then
            MessageBox.Show("Please select an appointment to update", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Using cmd As New OleDbCommand("UPDATE [Appointments] SET PatientID=?, DoctorID=?, AppointmentDate=?, Status=?, Notes=? WHERE AppointmentID=?", conn)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = patientIDs(cmbPatient.Text)
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = doctorIDs(cmbDoctor.Text)
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpAppointmentDate.Value
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = cmbStatus.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtNotes.Text
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = Convert.ToInt32(txtAppointmentID.Text)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Appointment updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadAppointments()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error updating appointment: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtAppointmentID.Text) Then
            MessageBox.Show("Please select an appointment to delete", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If MessageBox.Show("Are you sure you want to delete this appointment?", "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                Using conn As New OleDbConnection(Module1.connString)
                    conn.Open()
                    Using cmd As New OleDbCommand("DELETE FROM [Appointments] WHERE AppointmentID=?", conn)
                        cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtAppointmentID.Text))
                        cmd.ExecuteNonQuery()
                    End Using
                End Using
                MessageBox.Show("Appointment deleted successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadAppointments()
                ClearFields()
            Catch ex As Exception
                MessageBox.Show("Error deleting appointment: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As EventArgs)
        ClearFields()
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Close()
    End Sub

    Private Sub DgvAppointments_SelectionChanged(sender As Object, e As EventArgs)
        If dgvAppointments.SelectedRows.Count = 0 Then Return
        Dim row = dgvAppointments.SelectedRows(0)
        txtAppointmentID.Text = row.Cells("AppointmentID").Value.ToString()
        cmbPatient.SelectedItem = row.Cells("PatientName").Value.ToString()
        cmbDoctor.SelectedItem = row.Cells("DoctorName").Value.ToString()
        If row.Cells("AppointmentDate").Value IsNot DBNull.Value Then
            dtpAppointmentDate.Value = Convert.ToDateTime(row.Cells("AppointmentDate").Value)
        End If
        cmbStatus.Text = row.Cells("Status").Value.ToString()
        txtNotes.Text = row.Cells("Notes").Value.ToString()
    End Sub

    Private Sub AppointmentForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Module1.CreateAppointmentsTableIfMissing()
        LoadPatientCombo()
        LoadDoctorCombo()
        LoadAppointments()
    End Sub
End Class