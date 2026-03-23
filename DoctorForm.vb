Imports System.Windows.Forms
Imports System.Data.OleDb

Public Class DoctorForm
    Inherits Form

    Private txtDoctorID As TextBox
    Private txtFirstName As TextBox
    Private txtLastName As TextBox
    Private txtSpecialization As TextBox
    Private txtPhone As TextBox
    Private txtEmail As TextBox
    Private txtSchedule As TextBox
    Private btnAdd As Button
    Private btnUpdate As Button
    Private btnDelete As Button
    Private btnClear As Button
    Private btnExit As Button
    Private dgvDoctors As DataGridView
    Private sidebar As Panel
    Private headerPanel As Panel
    Private contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Doctor Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        ' Sidebar
        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        ' Header Panel
        headerPanel = UIStyling.CreateHeaderPanel("Doctor Management", Me)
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

        ' Doctor Information Section
        Dim lblSection As New Label()
        lblSection.Text = "Doctor Information"
        lblSection.Font = UIStyling.TitleFont
        lblSection.ForeColor = UIStyling.DarkGray
        lblSection.Location = New Point(30, startY)
        lblSection.AutoSize = True
        contentPanel.Controls.Add(lblSection)

        ' Doctor ID
        Dim lblID As New Label()
        lblID.Text = "Doctor ID:"
        lblID.Location = New Point(30, startY + 40)
        lblID.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblID)
        contentPanel.Controls.Add(lblID)

        txtDoctorID = New TextBox()
        txtDoctorID.Location = New Point(160, startY + 35)
        txtDoctorID.Size = New Size(textBoxWidth, 25)
        txtDoctorID.ReadOnly = True
        txtDoctorID.BackColor = UIStyling.LightGray
        UIStyling.StyleTextBox(txtDoctorID)
        contentPanel.Controls.Add(txtDoctorID)

        ' First Name
        Dim lblFirstName As New Label()
        lblFirstName.Text = "First Name:"
        lblFirstName.Location = New Point(30, startY + 80)
        lblFirstName.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblFirstName)
        contentPanel.Controls.Add(lblFirstName)

        txtFirstName = New TextBox()
        txtFirstName.Location = New Point(160, startY + 75)
        txtFirstName.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtFirstName)
        contentPanel.Controls.Add(txtFirstName)

        ' Last Name
        Dim lblLastName As New Label()
        lblLastName.Text = "Last Name:"
        lblLastName.Location = New Point(30, startY + 120)
        lblLastName.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblLastName)
        contentPanel.Controls.Add(lblLastName)

        txtLastName = New TextBox()
        txtLastName.Location = New Point(160, startY + 115)
        txtLastName.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtLastName)
        contentPanel.Controls.Add(txtLastName)

        ' Specialization
        Dim lblSpecialization As New Label()
        lblSpecialization.Text = "Specialization:"
        lblSpecialization.Location = New Point(30, startY + 160)
        lblSpecialization.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblSpecialization)
        contentPanel.Controls.Add(lblSpecialization)

        txtSpecialization = New TextBox()
        txtSpecialization.Location = New Point(160, startY + 155)
        txtSpecialization.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtSpecialization)
        contentPanel.Controls.Add(txtSpecialization)

        ' Phone
        Dim lblPhone As New Label()
        lblPhone.Text = "Phone:"
        lblPhone.Location = New Point(30, startY + 200)
        lblPhone.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblPhone)
        contentPanel.Controls.Add(lblPhone)

        txtPhone = New TextBox()
        txtPhone.Location = New Point(160, startY + 195)
        txtPhone.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtPhone)
        contentPanel.Controls.Add(txtPhone)

        ' Email
        Dim lblEmail As New Label()
        lblEmail.Text = "Email:"
        lblEmail.Location = New Point(30, startY + 240)
        lblEmail.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblEmail)
        contentPanel.Controls.Add(lblEmail)

        txtEmail = New TextBox()
        txtEmail.Location = New Point(160, startY + 235)
        txtEmail.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtEmail)
        contentPanel.Controls.Add(txtEmail)

        ' Schedule
        Dim lblSchedule As New Label()
        lblSchedule.Text = "Schedule:"
        lblSchedule.Location = New Point(30, startY + 280)
        lblSchedule.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblSchedule)
        contentPanel.Controls.Add(lblSchedule)

        txtSchedule = New TextBox()
        txtSchedule.Location = New Point(160, startY + 275)
        txtSchedule.Size = New Size(350, 60)
        txtSchedule.Multiline = True
        UIStyling.StyleTextBox(txtSchedule)
        contentPanel.Controls.Add(txtSchedule)

        ' Buttons
        btnAdd = New Button()
        btnAdd.Text = "Add"
        btnAdd.Location = New Point(30, startY + 355)
        UIStyling.StyleButton(btnAdd, UIStyling.SuccessColor)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click
        contentPanel.Controls.Add(btnAdd)

        btnUpdate = New Button()
        btnUpdate.Text = "Update"
        btnUpdate.Location = New Point(140, startY + 355)
        UIStyling.StyleButton(btnUpdate, UIStyling.PrimaryColor)
        AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click
        contentPanel.Controls.Add(btnUpdate)

        btnDelete = New Button()
        btnDelete.Text = "Delete"
        btnDelete.Location = New Point(250, startY + 355)
        UIStyling.StyleButton(btnDelete, UIStyling.DangerColor)
        AddHandler btnDelete.Click, AddressOf BtnDelete_Click
        contentPanel.Controls.Add(btnDelete)

        btnClear = New Button()
        btnClear.Text = "Clear"
        btnClear.Location = New Point(360, startY + 355)
        UIStyling.StyleButton(btnClear, UIStyling.WarningColor)
        AddHandler btnClear.Click, AddressOf BtnClear_Click
        contentPanel.Controls.Add(btnClear)

        btnExit = New Button()
        btnExit.Text = "Exit"
        btnExit.Location = New Point(470, startY + 355)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.Add(btnExit)

        ' DataGridView
        dgvDoctors = New DataGridView()
        dgvDoctors.Location = New Point(30, startY + 410)
        dgvDoctors.Size = New Size(contentPanel.Width - 60, 200)
        UIStyling.StyleDataGridView(dgvDoctors)
        AddHandler dgvDoctors.SelectionChanged, AddressOf DgvDoctors_SelectionChanged
        contentPanel.Controls.Add(dgvDoctors)
    End Sub

    Private Sub ClearFields()
        txtDoctorID.Clear()
        txtFirstName.Clear()
        txtLastName.Clear()
        txtSpecialization.Clear()
        txtPhone.Clear()
        txtEmail.Clear()
        txtSchedule.Clear()
        txtFirstName.Focus()
    End Sub

    Private Sub LoadDoctors()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()

                Dim da As New OleDbDataAdapter("SELECT * FROM [Doctors] ORDER BY DoctorID", conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvDoctors.DataSource = dt
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading doctors: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtFirstName.Text) Or String.IsNullOrEmpty(txtLastName.Text) Then
            MessageBox.Show("First Name and Last Name are required!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "INSERT INTO [Doctors] (FirstName, LastName, Specialization, Phone, Email, Schedule) VALUES (?, ?, ?, ?, ?, ?)"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtFirstName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtLastName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtSpecialization.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtPhone.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtEmail.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtSchedule.Text
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Doctor added successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadDoctors()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error adding doctor: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtDoctorID.Text) Then
            MessageBox.Show("Please select a doctor to update", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "UPDATE [Doctors] SET FirstName=?, LastName=?, Specialization=?, Phone=?, Email=?, Schedule=? WHERE DoctorID=?"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtFirstName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtLastName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtSpecialization.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtPhone.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtEmail.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtSchedule.Text
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = Convert.ToInt32(txtDoctorID.Text)
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Doctor updated successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadDoctors()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error updating doctor: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtDoctorID.Text) Then
            MessageBox.Show("Please select a doctor to delete", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show("Are you sure you want to delete this doctor?", "Confirm Delete",
                                                   MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            Try
                Using conn As New OleDbConnection(Module1.connString)
                    conn.Open()
                    Dim cmd As New OleDbCommand("DELETE FROM [Doctors] WHERE DoctorID=?", conn)
                    cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtDoctorID.Text))
                    cmd.ExecuteNonQuery()

                    MessageBox.Show("Doctor deleted successfully!", "Success",
                                  MessageBoxButtons.OK, MessageBoxIcon.Information)
                    LoadDoctors()
                    ClearFields()
                End Using
            Catch ex As Exception
                MessageBox.Show("Error deleting doctor: " & ex.Message, "Error",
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

    Private Sub DgvDoctors_SelectionChanged(sender As Object, e As EventArgs)
        If dgvDoctors.SelectedRows.Count > 0 Then
            Dim row As DataGridViewRow = dgvDoctors.SelectedRows(0)
            txtDoctorID.Text = row.Cells("DoctorID").Value.ToString()
            txtFirstName.Text = row.Cells("FirstName").Value.ToString()
            txtLastName.Text = row.Cells("LastName").Value.ToString()
            txtSpecialization.Text = row.Cells("Specialization").Value.ToString()
            txtPhone.Text = row.Cells("Phone").Value.ToString()
            txtEmail.Text = row.Cells("Email").Value.ToString()
            txtSchedule.Text = row.Cells("Schedule").Value.ToString()
        End If
    End Sub

    Private Sub DoctorForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Module1.CreateDoctorsTableIfMissing()
        LoadDoctors()
    End Sub

End Class
