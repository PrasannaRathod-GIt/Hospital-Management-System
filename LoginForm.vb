Imports System.Windows.Forms

Public Class LoginForm
    Inherits Form

    Private txtUsername As TextBox
    Private txtPassword As TextBox
    Private btnLogin As Button
    Private btnExit As Button
    Private loginPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Hospital Management System - Login"
        Me.Size = New Size(450, 350)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.BackColor = UIStyling.BackgroundColor

        ' Login Panel
        loginPanel = New Panel()
        loginPanel.Size = New Size(350, 250)
        loginPanel.Location = New Point((Me.Width - loginPanel.Width) / 2, (Me.Height - loginPanel.Height) / 2 - 20)
        loginPanel.BackColor = Color.White
        loginPanel.BorderStyle = BorderStyle.FixedSingle
        loginPanel.Padding = New Padding(20)

        ' Title
        Dim lblTitle As New Label()
        lblTitle.Text = "Hospital Management System"
        lblTitle.Font = UIStyling.HeaderFont
        lblTitle.ForeColor = UIStyling.PrimaryColor
        lblTitle.AutoSize = True
        lblTitle.Location = New Point(20, 10)
        loginPanel.Controls.Add(lblTitle)

        ' Username
        Dim lblUser As New Label()
        lblUser.Text = "Username:"
        lblUser.Location = New Point(20, 70)
        lblUser.Size = New Size(80, 25)
        UIStyling.StyleLabel(lblUser)
        loginPanel.Controls.Add(lblUser)

        txtUsername = New TextBox()
        txtUsername.Location = New Point(110, 65)
        txtUsername.Size = New Size(200, 25)
        UIStyling.StyleTextBox(txtUsername)
        loginPanel.Controls.Add(txtUsername)

        ' Password
        Dim lblPass As New Label()
        lblPass.Text = "Password:"
        lblPass.Location = New Point(20, 110)
        lblPass.Size = New Size(80, 25)
        UIStyling.StyleLabel(lblPass)
        loginPanel.Controls.Add(lblPass)

        txtPassword = New TextBox()
        txtPassword.Location = New Point(110, 105)
        txtPassword.Size = New Size(200, 25)
        txtPassword.PasswordChar = "*"c
        UIStyling.StyleTextBox(txtPassword)
        loginPanel.Controls.Add(txtPassword)

        ' Login Button
        btnLogin = New Button()
        btnLogin.Text = "Login"
        btnLogin.Location = New Point(110, 150)
        btnLogin.Size = New Size(90, 35)
        UIStyling.StyleButton(btnLogin, UIStyling.SuccessColor)
        AddHandler btnLogin.Click, AddressOf BtnLogin_Click
        loginPanel.Controls.Add(btnLogin)

        ' Exit Button
        btnExit = New Button()
        btnExit.Text = "Exit"
        btnExit.Location = New Point(220, 150)
        btnExit.Size = New Size(90, 35)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        loginPanel.Controls.Add(btnExit)

        ' Add panel to form
        Me.Controls.Add(loginPanel)
    End Sub

    Private Sub BtnLogin_Click(sender As Object, e As EventArgs)
        ' Simple hardcoded check - no database needed
        If txtUsername.Text = "admin" And txtPassword.Text = "admin123" Then
            MessageBox.Show("Login Successful!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Dim dashboard As New DashboardForm()
            dashboard.Show()
            Me.Hide()
        Else
            MessageBox.Show("Invalid Username or Password! (Use admin/admin123)", "Login Failed",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End If
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Application.Exit()
    End Sub
End Class