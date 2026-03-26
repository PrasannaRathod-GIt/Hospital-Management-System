Imports System.Windows.Forms
Imports System.Data.OleDb

Public Class DoctorForm
    Inherits Form

    Private txtDoctorID, txtFirstName, txtLastName, txtSpecialization, txtPhone, txtEmail, txtSchedule As TextBox
    Private btnAdd, btnUpdate, btnDelete, btnClear, btnExit As Button
    Private dgvDoctors As DataGridView
    Private sidebar, headerPanel, contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Doctor Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        headerPanel = UIStyling.CreateHeaderPanel("Doctor Management", Me)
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
        Dim lblSection As New Label() With {.Text = "Doctor Information", .Font = UIStyling.TitleFont,
                                            .ForeColor = UIStyling.DarkGray, .Location = New Point(30, startY),
                                            .AutoSize = True}
        contentPanel.Controls.Add(lblSection)

        ' Doctor ID
        Dim lblID As New Label() With {.Text = "Doctor ID:", .Location = New Point(30, startY + 40), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblID)
        txtDoctorID = New TextBox() With {.Location = New Point(160, startY + 35), .Size = New Size(textW, 25),
                                          .ReadOnly = True, .BackColor = UIStyling.LightGray}
        UIStyling.StyleTextBox(txtDoctorID)
        contentPanel.Controls.AddRange({lblID, txtDoctorID})

        ' First Name
        Dim lblFirstName As New Label() With {.Text = "First Name:", .Location = New Point(30, startY + 80), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblFirstName)
        txtFirstName = New TextBox() With {.Location = New Point(160, startY + 75), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtFirstName)
        contentPanel.Controls.AddRange({lblFirstName, txtFirstName})

        ' Last Name
        Dim lblLastName As New Label() With {.Text = "Last Name:", .Location = New Point(30, startY + 120), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblLastName)
        txtLastName = New TextBox() With {.Location = New Point(160, startY + 115), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtLastName)
        contentPanel.Controls.AddRange({lblLastName, txtLastName})

        ' Specialization
        Dim lblSpecialization As New Label() With {.Text = "Specialization:", .Location = New Point(30, startY + 160), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblSpecialization)
        txtSpecialization = New TextBox() With {.Location = New Point(160, startY + 155), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtSpecialization)
        contentPanel.Controls.AddRange({lblSpecialization, txtSpecialization})

        ' Phone
        Dim lblPhone As New Label() With {.Text = "Phone:", .Location = New Point(30, startY + 200), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblPhone)
        txtPhone = New TextBox() With {.Location = New Point(160, startY + 195), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtPhone)
        contentPanel.Controls.AddRange({lblPhone, txtPhone})

        ' Email
        Dim lblEmail As New Label() With {.Text = "Email:", .Location = New Point(30, startY + 240), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblEmail)
        txtEmail = New TextBox() With {.Location = New Point(160, startY + 235), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtEmail)
        contentPanel.Controls.AddRange({lblEmail, txtEmail})

        ' Schedule
        Dim lblSchedule As New Label() With {.Text = "Schedule:", .Location = New Point(30, startY + 280), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblSchedule)
        txtSchedule = New TextBox() With {.Location = New Point(160, startY + 275), .Size = New Size(350, 60), .Multiline = True}
        UIStyling.StyleTextBox(txtSchedule)
        contentPanel.Controls.AddRange({lblSchedule, txtSchedule})

        ' Buttons
        btnAdd = New Button() With {.Text = "Add", .Location = New Point(30, startY + 355)}
        btnUpdate = New Button() With {.Text = "Update", .Location = New Point(140, startY + 355)}
        btnDelete = New Button() With {.Text = "Delete", .Location = New Point(250, startY + 355)}
        btnClear = New Button() With {.Text = "Clear", .Location = New Point(360, startY + 355)}
        btnExit = New Button() With {.Text = "Exit", .Location = New Point(470, startY + 355)}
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
        dgvDoctors = New DataGridView() With {.Location = New Point(30, startY + 410), .Size = New Size(contentPanel.Width - 60, 200)}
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
            MessageBox.Show("Error loading doctors: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtFirstName.Text) Or String.IsNullOrEmpty(txtLastName.Text) Then
            MessageBox.Show("First Name and Last Name are required!", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Using cmd As New OleDbCommand("INSERT INTO [Doctors] (FirstName, LastName, Specialization, Phone, Email, Schedule) VALUES (?, ?, ?, ?, ?, ?)", conn)
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtFirstName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtLastName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtSpecialization.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtPhone.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtEmail.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtSchedule.Text
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Doctor added successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadDoctors()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error adding doctor: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtDoctorID.Text) Then
            MessageBox.Show("Please select a doctor to update", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Using cmd As New OleDbCommand("UPDATE [Doctors] SET FirstName=?, LastName=?, Specialization=?, Phone=?, Email=?, Schedule=? WHERE DoctorID=?", conn)
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtFirstName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtLastName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtSpecialization.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtPhone.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtEmail.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtSchedule.Text
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = Convert.ToInt32(txtDoctorID.Text)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Doctor updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadDoctors()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error updating doctor: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtDoctorID.Text) Then
            MessageBox.Show("Please select a doctor to delete", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If MessageBox.Show("Are you sure you want to delete this doctor?", "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                Using conn As New OleDbConnection(Module1.connString)
                    conn.Open()
                    Using cmd As New OleDbCommand("DELETE FROM [Doctors] WHERE DoctorID=?", conn)
                        cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtDoctorID.Text))
                        cmd.ExecuteNonQuery()
                    End Using
                End Using
                MessageBox.Show("Doctor deleted successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadDoctors()
                ClearFields()
            Catch ex As Exception
                MessageBox.Show("Error deleting doctor: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As EventArgs)
        ClearFields()
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Close()
    End Sub

    Private Sub DgvDoctors_SelectionChanged(sender As Object, e As EventArgs)
        If dgvDoctors.SelectedRows.Count = 0 Then Return
        Dim row = dgvDoctors.SelectedRows(0)
        txtDoctorID.Text = row.Cells("DoctorID").Value.ToString()
        txtFirstName.Text = row.Cells("FirstName").Value.ToString()
        txtLastName.Text = row.Cells("LastName").Value.ToString()
        txtSpecialization.Text = row.Cells("Specialization").Value.ToString()
        txtPhone.Text = row.Cells("Phone").Value.ToString()
        txtEmail.Text = row.Cells("Email").Value.ToString()
        txtSchedule.Text = row.Cells("Schedule").Value.ToString()
    End Sub

    Private Sub DoctorForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Module1.CreateDoctorsTableIfMissing()
        LoadDoctors()
    End Sub
End Class