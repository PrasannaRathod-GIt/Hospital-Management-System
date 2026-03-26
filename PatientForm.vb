Imports System.Windows.Forms
Imports System.Data.OleDb

Public Class PatientForm
    Inherits Form

    Private txtPatientID As TextBox
    Private txtFirstName As TextBox
    Private txtLastName As TextBox
    Private dtpDOB As DateTimePicker
    Private cmbGender As ComboBox
    Private txtPhone As TextBox
    Private txtEmail As TextBox
    Private txtAddress As TextBox
    Private btnAdd, btnUpdate, btnDelete, btnClear, btnExit As Button
    Private dgvPatients As DataGridView
    Private sidebar, headerPanel, contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Patient Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        headerPanel = UIStyling.CreateHeaderPanel("Patient Management", Me)
        headerPanel.Width = Me.Width - sidebar.Width
        headerPanel.Location = New Point(sidebar.Width, 0)
        Me.Controls.Add(headerPanel)

        contentPanel = New Panel With {.BackColor = UIStyling.BackgroundColor,
                                       .Location = New Point(sidebar.Width, headerPanel.Height),
                                       .Size = New Size(Me.Width - sidebar.Width, Me.Height - headerPanel.Height),
                                       .AutoScroll = True}
        Me.Controls.Add(contentPanel)

        Dim startY As Integer = 20
        Dim labelW As Integer = 120
        Dim textW As Integer = 250

        ' Section title
        Dim lblSection As New Label With {.Text = "Patient Information", .Font = UIStyling.TitleFont,
                                          .ForeColor = UIStyling.DarkGray, .Location = New Point(30, startY), .AutoSize = True}
        contentPanel.Controls.Add(lblSection)

        ' Patient ID
        Dim lblID As New Label With {.Text = "Patient ID:", .Location = New Point(30, startY + 40), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblID)
        txtPatientID = New TextBox With {.Location = New Point(160, startY + 35), .Size = New Size(textW, 25),
                                         .ReadOnly = True, .BackColor = UIStyling.LightGray}
        UIStyling.StyleTextBox(txtPatientID)
        contentPanel.Controls.AddRange({lblID, txtPatientID})

        ' First Name
        Dim lblFirstName As New Label With {.Text = "First Name:", .Location = New Point(30, startY + 80), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblFirstName)
        txtFirstName = New TextBox With {.Location = New Point(160, startY + 75), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtFirstName)
        contentPanel.Controls.AddRange({lblFirstName, txtFirstName})

        ' Last Name
        Dim lblLastName As New Label With {.Text = "Last Name:", .Location = New Point(30, startY + 120), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblLastName)
        txtLastName = New TextBox With {.Location = New Point(160, startY + 115), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtLastName)
        contentPanel.Controls.AddRange({lblLastName, txtLastName})

        ' DOB
        Dim lblDOB As New Label With {.Text = "Date of Birth:", .Location = New Point(30, startY + 160), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblDOB)
        dtpDOB = New DateTimePicker With {.Location = New Point(160, startY + 155), .Size = New Size(textW, 25),
                                          .Format = DateTimePickerFormat.Short, .Font = UIStyling.BodyFont}
        contentPanel.Controls.AddRange({lblDOB, dtpDOB})

        ' Gender
        Dim lblGender As New Label With {.Text = "Gender:", .Location = New Point(30, startY + 200), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblGender)
        cmbGender = New ComboBox With {.Location = New Point(160, startY + 195), .Size = New Size(textW, 25),
                                       .Font = UIStyling.BodyFont, .BackColor = Color.White}
        cmbGender.Items.AddRange({"Male", "Female", "Other"})
        contentPanel.Controls.AddRange({lblGender, cmbGender})

        ' Phone
        Dim lblPhone As New Label With {.Text = "Phone:", .Location = New Point(30, startY + 240), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblPhone)
        txtPhone = New TextBox With {.Location = New Point(160, startY + 235), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtPhone)
        contentPanel.Controls.AddRange({lblPhone, txtPhone})

        ' Email
        Dim lblEmail As New Label With {.Text = "Email:", .Location = New Point(30, startY + 280), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblEmail)
        txtEmail = New TextBox With {.Location = New Point(160, startY + 275), .Size = New Size(textW, 25)}
        UIStyling.StyleTextBox(txtEmail)
        contentPanel.Controls.AddRange({lblEmail, txtEmail})

        ' Address
        Dim lblAddress As New Label With {.Text = "Address:", .Location = New Point(30, startY + 320), .Size = New Size(labelW, 25)}
        UIStyling.StyleLabel(lblAddress)
        txtAddress = New TextBox With {.Location = New Point(160, startY + 315), .Size = New Size(350, 60), .Multiline = True}
        UIStyling.StyleTextBox(txtAddress)
        contentPanel.Controls.AddRange({lblAddress, txtAddress})

        ' Buttons
        btnAdd = New Button With {.Text = "Add", .Location = New Point(30, startY + 395)}
        btnUpdate = New Button With {.Text = "Update", .Location = New Point(140, startY + 395)}
        btnDelete = New Button With {.Text = "Delete", .Location = New Point(250, startY + 395)}
        btnClear = New Button With {.Text = "Clear", .Location = New Point(360, startY + 395)}
        btnExit = New Button With {.Text = "Exit", .Location = New Point(470, startY + 395)}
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
        dgvPatients = New DataGridView With {.Location = New Point(30, startY + 450), .Size = New Size(contentPanel.Width - 60, 200)}
        UIStyling.StyleDataGridView(dgvPatients)
        AddHandler dgvPatients.SelectionChanged, AddressOf DgvPatients_SelectionChanged
        contentPanel.Controls.Add(dgvPatients)
    End Sub

    Private Sub ClearFields()
        txtPatientID.Clear()
        txtFirstName.Clear()
        txtLastName.Clear()
        dtpDOB.Value = DateTime.Now
        cmbGender.SelectedIndex = -1
        txtPhone.Clear()
        txtEmail.Clear()
        txtAddress.Clear()
        txtFirstName.Focus()
    End Sub

    Private Sub LoadPatients()
        Try
            Using con As New OleDbConnection(Module1.connString)
                con.Open()
                Dim da As New OleDbDataAdapter("SELECT * FROM [Patients] ORDER BY PatientID", con)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvPatients.DataSource = dt
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading patients: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtFirstName.Text) Or String.IsNullOrEmpty(txtLastName.Text) Then
            MessageBox.Show("First Name and Last Name are required!", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using con As New OleDbConnection(Module1.connString)
                con.Open()
                Using cmd As New OleDbCommand("INSERT INTO [Patients] (FirstName, LastName, DOB, Gender, Phone, Email, Address) VALUES (?, ?, ?, ?, ?, ?, ?)", con)
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtFirstName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtLastName.Text
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpDOB.Value.Date
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = cmbGender.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtPhone.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtEmail.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtAddress.Text
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Patient added successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadPatients()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error adding patient: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtPatientID.Text) Then
            MessageBox.Show("Please select a patient to update", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Try
            Using con As New OleDbConnection(Module1.connString)
                con.Open()
                Using cmd As New OleDbCommand("UPDATE [Patients] SET FirstName=?, LastName=?, DOB=?, Gender=?, Phone=?, Email=?, Address=? WHERE PatientID=?", con)
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtFirstName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtLastName.Text
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpDOB.Value.Date
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = cmbGender.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtPhone.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtEmail.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtAddress.Text
                    cmd.Parameters.Add("?", OleDbType.Integer).Value = Convert.ToInt32(txtPatientID.Text)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Patient updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            LoadPatients()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error updating patient: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtPatientID.Text) Then
            MessageBox.Show("Please select a patient to delete", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If MessageBox.Show("Are you sure you want to delete this patient?", "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                Using con As New OleDbConnection(Module1.connString)
                    con.Open()
                    Using cmd As New OleDbCommand("DELETE FROM [Patients] WHERE PatientID=?", con)
                        cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtPatientID.Text))
                        cmd.ExecuteNonQuery()
                    End Using
                End Using
                MessageBox.Show("Patient deleted successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadPatients()
                ClearFields()
            Catch ex As Exception
                MessageBox.Show("Error deleting patient: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As EventArgs)
        ClearFields()
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Me.Close()
    End Sub

    Private Sub DgvPatients_SelectionChanged(sender As Object, e As EventArgs)
        If dgvPatients.SelectedRows.Count = 0 Then Return
        Dim row = dgvPatients.SelectedRows(0)
        txtPatientID.Text = row.Cells("PatientID").Value?.ToString()
        txtFirstName.Text = row.Cells("FirstName").Value?.ToString()
        txtLastName.Text = row.Cells("LastName").Value?.ToString()
        If row.Cells("DOB").Value IsNot DBNull.Value Then dtpDOB.Value = Convert.ToDateTime(row.Cells("DOB").Value)
        cmbGender.Text = row.Cells("Gender").Value?.ToString()
        txtPhone.Text = row.Cells("Phone").Value?.ToString()
        txtEmail.Text = row.Cells("Email").Value?.ToString()
        txtAddress.Text = row.Cells("Address").Value?.ToString()
    End Sub

    Private Sub PatientForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadPatients()
    End Sub

    Public Sub CreatePatientsTable()
        Try
            Using con As New OleDbConnection(Module1.connString)
                con.Open()
                Using cmd As New OleDbCommand(
                    "CREATE TABLE Patients (" &
                    "PatientID AUTOINCREMENT PRIMARY KEY, FirstName TEXT(50), LastName TEXT(50), DOB DATETIME, " &
                    "Gender TEXT(20), Phone TEXT(15), Email TEXT(50), Address MEMO)", con)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            MessageBox.Show("Patients table created successfully!")
        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try
    End Sub
End Class