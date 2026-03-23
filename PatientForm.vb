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
    Private btnAdd As Button
    Private btnUpdate As Button
    Private btnDelete As Button
    Private btnClear As Button
    Private btnExit As Button
    Private dgvPatients As DataGridView
    Private sidebar As Panel
    Private headerPanel As Panel
    Private contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Patient Management"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        ' Sidebar
        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        ' Header Panel
        headerPanel = UIStyling.CreateHeaderPanel("Patient Management", Me)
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

        ' Patient Information Section
        Dim lblSection As New Label()
        lblSection.Text = "Patient Information"
        lblSection.Font = UIStyling.TitleFont
        lblSection.ForeColor = UIStyling.DarkGray
        lblSection.Location = New Point(30, startY)
        lblSection.AutoSize = True
        contentPanel.Controls.Add(lblSection)

        ' Patient ID
        Dim lblID As New Label()
        lblID.Text = "Patient ID:"
        lblID.Location = New Point(30, startY + 40)
        lblID.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblID)
        contentPanel.Controls.Add(lblID)

        txtPatientID = New TextBox()
        txtPatientID.Location = New Point(160, startY + 35)
        txtPatientID.Size = New Size(textBoxWidth, 25)
        txtPatientID.ReadOnly = True
        txtPatientID.BackColor = UIStyling.LightGray
        UIStyling.StyleTextBox(txtPatientID)
        contentPanel.Controls.Add(txtPatientID)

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

        ' DOB
        Dim lblDOB As New Label()
        lblDOB.Text = "Date of Birth:"
        lblDOB.Location = New Point(30, startY + 160)
        lblDOB.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblDOB)
        contentPanel.Controls.Add(lblDOB)

        dtpDOB = New DateTimePicker()
        dtpDOB.Location = New Point(160, startY + 155)
        dtpDOB.Size = New Size(textBoxWidth, 25)
        dtpDOB.Format = DateTimePickerFormat.Short
        dtpDOB.Font = UIStyling.BodyFont
        contentPanel.Controls.Add(dtpDOB)

        ' Gender
        Dim lblGender As New Label()
        lblGender.Text = "Gender:"
        lblGender.Location = New Point(30, startY + 200)
        lblGender.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblGender)
        contentPanel.Controls.Add(lblGender)

        cmbGender = New ComboBox()
        cmbGender.Location = New Point(160, startY + 195)
        cmbGender.Size = New Size(textBoxWidth, 25)
        cmbGender.Items.AddRange(New String() {"Male", "Female", "Other"})
        cmbGender.Font = UIStyling.BodyFont
        cmbGender.BackColor = Color.White
        contentPanel.Controls.Add(cmbGender)

        ' Phone
        Dim lblPhone As New Label()
        lblPhone.Text = "Phone:"
        lblPhone.Location = New Point(30, startY + 240)
        lblPhone.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblPhone)
        contentPanel.Controls.Add(lblPhone)

        txtPhone = New TextBox()
        txtPhone.Location = New Point(160, startY + 235)
        txtPhone.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtPhone)
        contentPanel.Controls.Add(txtPhone)

        ' Email
        Dim lblEmail As New Label()
        lblEmail.Text = "Email:"
        lblEmail.Location = New Point(30, startY + 280)
        lblEmail.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblEmail)
        contentPanel.Controls.Add(lblEmail)

        txtEmail = New TextBox()
        txtEmail.Location = New Point(160, startY + 275)
        txtEmail.Size = New Size(textBoxWidth, 25)
        UIStyling.StyleTextBox(txtEmail)
        contentPanel.Controls.Add(txtEmail)

        ' Address
        Dim lblAddress As New Label()
        lblAddress.Text = "Address:"
        lblAddress.Location = New Point(30, startY + 320)
        lblAddress.Size = New Size(labelWidth, 25)
        UIStyling.StyleLabel(lblAddress)
        contentPanel.Controls.Add(lblAddress)

        txtAddress = New TextBox()
        txtAddress.Location = New Point(160, startY + 315)
        txtAddress.Size = New Size(350, 60)
        txtAddress.Multiline = True
        UIStyling.StyleTextBox(txtAddress)
        contentPanel.Controls.Add(txtAddress)

        ' Buttons
        btnAdd = New Button()
        btnAdd.Text = "Add"
        btnAdd.Location = New Point(30, startY + 395)
        UIStyling.StyleButton(btnAdd, UIStyling.SuccessColor)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click
        contentPanel.Controls.Add(btnAdd)

        btnUpdate = New Button()
        btnUpdate.Text = "Update"
        btnUpdate.Location = New Point(140, startY + 395)
        UIStyling.StyleButton(btnUpdate, UIStyling.PrimaryColor)
        AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click
        contentPanel.Controls.Add(btnUpdate)

        btnDelete = New Button()
        btnDelete.Text = "Delete"
        btnDelete.Location = New Point(250, startY + 395)
        UIStyling.StyleButton(btnDelete, UIStyling.DangerColor)
        AddHandler btnDelete.Click, AddressOf BtnDelete_Click
        contentPanel.Controls.Add(btnDelete)

        btnClear = New Button()
        btnClear.Text = "Clear"
        btnClear.Location = New Point(360, startY + 395)
        UIStyling.StyleButton(btnClear, UIStyling.WarningColor)
        AddHandler btnClear.Click, AddressOf BtnClear_Click
        contentPanel.Controls.Add(btnClear)

        btnExit = New Button()
        btnExit.Text = "Exit"
        btnExit.Location = New Point(470, startY + 395)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.Add(btnExit)

        ' DataGridView
        dgvPatients = New DataGridView()
        dgvPatients.Location = New Point(30, startY + 450)
        dgvPatients.Size = New Size(contentPanel.Width - 60, 200)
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
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()

                Dim schema As DataTable = conn.GetSchema("Tables")
                Dim actualTableName As String = Nothing

                For Each row As DataRow In schema.Rows
                    Dim tableName As String = row("TABLE_NAME").ToString().Trim()
                    Dim tableType As String = row("TABLE_TYPE").ToString().Trim()

                    If tableType = "TABLE" AndAlso
                       Not tableName.StartsWith("MSys", StringComparison.OrdinalIgnoreCase) AndAlso
                       tableName.Equals("Patients", StringComparison.OrdinalIgnoreCase) Then
                        actualTableName = tableName
                        Exit For
                    End If
                Next

                If String.IsNullOrEmpty(actualTableName) Then
                    Dim names As String = ""
                    For Each row As DataRow In schema.Rows
                        Dim tableName As String = row("TABLE_NAME").ToString()
                        Dim tableType As String = row("TABLE_TYPE").ToString()
                        If Not tableName.StartsWith("MSys", StringComparison.OrdinalIgnoreCase) Then
                            names &= tableName & "  [" & tableType & "]" & Environment.NewLine
                        End If
                    Next

                    MessageBox.Show("Patients table not found. Tables seen by app:" & Environment.NewLine & names)
                    Exit Sub
                End If

                Dim da As New OleDbDataAdapter("SELECT * FROM [" & actualTableName & "] ORDER BY PatientID", conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvPatients.DataSource = dt
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading patients: " & ex.Message, "Error",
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
                Dim sql As String = "INSERT INTO [Patients] (FirstName, LastName, DOB, Gender, Phone, Email, Address) VALUES (?, ?, ?, ?, ?, ?, ?)"
                Using cmd As New OleDbCommand(sql, conn)
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtFirstName.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtLastName.Text
                    cmd.Parameters.Add("?", OleDbType.Date).Value = dtpDOB.Value.Date
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = cmbGender.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtPhone.Text
                    cmd.Parameters.Add("?", OleDbType.VarChar).Value = txtEmail.Text
                    cmd.Parameters.Add("?", OleDbType.LongVarChar).Value = txtAddress.Text
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Patient added successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadPatients()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error adding patient: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtPatientID.Text) Then
            MessageBox.Show("Please select a patient to update", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql As String = "UPDATE [Patients] SET FirstName=?, LastName=?, DOB=?, Gender=?, Phone=?, Email=?, Address=? WHERE PatientID=?"
                Using cmd As New OleDbCommand(sql, conn)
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

                MessageBox.Show("Patient updated successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadPatients()
                ClearFields()
            End Using
        Catch ex As Exception
            MessageBox.Show("Error updating patient: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(txtPatientID.Text) Then
            MessageBox.Show("Please select a patient to delete", "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show("Are you sure you want to delete this patient?", "Confirm Delete",
                                                   MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            Try
                Using conn As New OleDbConnection(Module1.connString)
                    conn.Open()
                    Dim cmd As New OleDbCommand("DELETE FROM [Patients] WHERE PatientID=?", conn)
                    cmd.Parameters.AddWithValue("?", Convert.ToInt32(txtPatientID.Text))
                    cmd.ExecuteNonQuery()

                    MessageBox.Show("Patient deleted successfully!", "Success",
                                  MessageBoxButtons.OK, MessageBoxIcon.Information)
                    LoadPatients()
                    ClearFields()
                End Using
            Catch ex As Exception
                MessageBox.Show("Error deleting patient: " & ex.Message, "Error",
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

    Private Sub DgvPatients_SelectionChanged(sender As Object, e As EventArgs)
        If dgvPatients.SelectedRows.Count > 0 Then
            Dim row As DataGridViewRow = dgvPatients.SelectedRows(0)
            txtPatientID.Text = row.Cells("PatientID").Value.ToString()
            txtFirstName.Text = row.Cells("FirstName").Value.ToString()
            txtLastName.Text = row.Cells("LastName").Value.ToString()
            If row.Cells("DOB").Value IsNot DBNull.Value Then
                dtpDOB.Value = Convert.ToDateTime(row.Cells("DOB").Value)
            End If
            cmbGender.Text = row.Cells("Gender").Value.ToString()
            txtPhone.Text = row.Cells("Phone").Value.ToString()
            txtEmail.Text = row.Cells("Email").Value.ToString()
            txtAddress.Text = row.Cells("Address").Value.ToString()
        End If
    End Sub

    Private Sub PatientForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadPatients()
    End Sub

    Public Sub CreatePatientsTable()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()

                Dim sql As String = "
            CREATE TABLE Patients (
                PatientID AUTOINCREMENT PRIMARY KEY,
                FirstName TEXT(50),
                LastName TEXT(50),
                DOB DATETIME,
                Gender TEXT(20),
                Phone TEXT(15),
                Email TEXT(50),
                Address MEMO
            )"

                Dim cmd As New OleDbCommand(sql, conn)
                cmd.ExecuteNonQuery()

                MessageBox.Show("✅ Patients table created successfully!")
            End Using
        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try
    End Sub
End Class