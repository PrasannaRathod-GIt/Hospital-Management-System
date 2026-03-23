Imports System.Windows.Forms

Public Class DashboardForm
    Inherits Form

    Private sidebar As Panel
    Private headerPanel As Panel
    Private contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Hospital Management System - Dashboard"
        Me.Size = New Size(1000, 700)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        ' Sidebar
        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        ' Header Panel
        headerPanel = UIStyling.CreateHeaderPanel("Dashboard", Me)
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

        ' Summary Cards
        Dim card1 As Panel = UIStyling.CreateSummaryCard("Total Patients", "150", UIStyling.PrimaryColor)
        card1.Location = New Point(30, 30)
        contentPanel.Controls.Add(card1)

        Dim card2 As Panel = UIStyling.CreateSummaryCard("Total Doctors", "25", UIStyling.SuccessColor)
        card2.Location = New Point(250, 30)
        contentPanel.Controls.Add(card2)

        Dim card3 As Panel = UIStyling.CreateSummaryCard("Today's Appointments", "12", UIStyling.WarningColor)
        card3.Location = New Point(470, 30)
        contentPanel.Controls.Add(card3)

        Dim card4 As Panel = UIStyling.CreateSummaryCard("Revenue", "$15,000", UIStyling.DangerColor)
        card4.Location = New Point(690, 30)
        contentPanel.Controls.Add(card4)

        ' Quick Actions Section
        Dim lblActions As New Label()
        lblActions.Text = "Quick Actions"
        lblActions.Font = UIStyling.TitleFont
        lblActions.ForeColor = UIStyling.DarkGray
        lblActions.Location = New Point(30, 160)
        lblActions.AutoSize = True
        contentPanel.Controls.Add(lblActions)

        ' Action Buttons
        Dim actions As String() = {"Patient Management", "Doctor Management", "Appointments", "Billing", "Reports"}
        Dim xPos As Integer = 30
        For Each action As String In actions
            Dim btn As New Button()
            btn.Text = action
            btn.Width = 150
            btn.Height = 50
            btn.Location = New Point(xPos, 190)
            UIStyling.StyleButton(btn)
            Select Case action
                Case "Patient Management"
                    AddHandler btn.Click, AddressOf BtnPatients_Click
                Case "Doctor Management"
                    AddHandler btn.Click, AddressOf BtnDoctors_Click
                Case "Appointments"
                    AddHandler btn.Click, AddressOf BtnAppointments_Click
                Case "Billing"
                    AddHandler btn.Click, AddressOf BtnBilling_Click
                Case "Reports"
                    AddHandler btn.Click, AddressOf BtnReports_Click
            End Select
            contentPanel.Controls.Add(btn)
            xPos += 170
        Next

        ' Logout Button
        Dim btnLogout As New Button()
        btnLogout.Text = "Logout"
        btnLogout.Location = New Point(contentPanel.Width - 120, contentPanel.Height - 60)
        UIStyling.StyleButton(btnLogout, UIStyling.DangerColor)
        AddHandler btnLogout.Click, AddressOf BtnLogout_Click
        contentPanel.Controls.Add(btnLogout)
    End Sub

    Private Sub BtnPatients_Click(sender As Object, e As EventArgs)
        Dim frm As New PatientForm()
        frm.ShowDialog()
    End Sub

    Private Sub BtnDoctors_Click(sender As Object, e As EventArgs)
        Dim frm As New DoctorForm()
        frm.ShowDialog()
    End Sub

    Private Sub BtnAppointments_Click(sender As Object, e As EventArgs)
        Dim frm As New AppointmentForm()
        frm.ShowDialog()
    End Sub

    Private Sub BtnBilling_Click(sender As Object, e As EventArgs)
        Dim frm As New BillingForm()
        frm.ShowDialog()
    End Sub

    Private Sub BtnHistory_Click(sender As Object, e As EventArgs)
        Dim frm As New HistoryForm()
        frm.ShowDialog()
    End Sub

      Private Sub BtnReports_Click(sender As Object, e As EventArgs)
       Dim frm As New ReportsForm()
       frm.ShowDialog()
      End Sub

    Private Sub BtnLogout_Click(sender As Object, e As EventArgs)
        Dim result As DialogResult = MessageBox.Show("Are you sure you want to logout?", "Confirm",
                                                   MessageBoxButtons.YesNo, MessageBoxIcon.Question)
        If result = DialogResult.Yes Then
            Dim login As New LoginForm()
            login.Show()
            Me.Close()
        End If
    End Sub
End Class