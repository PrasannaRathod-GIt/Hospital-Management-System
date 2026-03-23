Imports System.Windows.Forms
Imports System.Data.OleDb
Imports System.Drawing

Public Class ReportsForm
    Inherits Form

    Private lblTitle As Label
    Private btnAppointmentReport As Button
    Private btnBillingReport As Button
    Private btnRefresh As Button
    Private btnExit As Button
    Private dgvReport As DataGridView
    Private lblSummary As Label
    Private sidebar As Panel
    Private headerPanel As Panel
    Private contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Reports"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        ' Sidebar
        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        ' Header Panel
        headerPanel = UIStyling.CreateHeaderPanel("Reports", Me)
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

        lblTitle = New Label()
        lblTitle.Text = "Reports Dashboard"
        lblTitle.Font = UIStyling.TitleFont
        lblTitle.ForeColor = UIStyling.DarkGray
        lblTitle.Location = New Point(30, 20)
        lblTitle.AutoSize = True
        contentPanel.Controls.Add(lblTitle)

        btnAppointmentReport = New Button()
        btnAppointmentReport.Text = "Appointment Report"
        btnAppointmentReport.Location = New Point(30, 60)
        UIStyling.StyleButton(btnAppointmentReport, UIStyling.PrimaryColor)
        AddHandler btnAppointmentReport.Click, AddressOf BtnAppointmentReport_Click
        contentPanel.Controls.Add(btnAppointmentReport)

        btnBillingReport = New Button()
        btnBillingReport.Text = "Billing Report"
        btnBillingReport.Location = New Point(200, 60)
        UIStyling.StyleButton(btnBillingReport, UIStyling.SuccessColor)
        AddHandler btnBillingReport.Click, AddressOf BtnBillingReport_Click
        contentPanel.Controls.Add(btnBillingReport)

        btnRefresh = New Button()
        btnRefresh.Text = "Refresh"
        btnRefresh.Location = New Point(370, 60)
        UIStyling.StyleButton(btnRefresh, UIStyling.WarningColor)
        AddHandler btnRefresh.Click, AddressOf BtnRefresh_Click
        contentPanel.Controls.Add(btnRefresh)

        btnExit = New Button()
        btnExit.Text = "Exit"
        btnExit.Location = New Point(480, 60)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.Add(btnExit)

        lblSummary = New Label()
        lblSummary.Text = "Select a report to view summary."
        lblSummary.Location = New Point(30, 110)
        lblSummary.Size = New Size(contentPanel.Width - 60, 30)
        lblSummary.Font = UIStyling.BodyFont
        lblSummary.ForeColor = UIStyling.DarkGray
        contentPanel.Controls.Add(lblSummary)

        dgvReport = New DataGridView()
        dgvReport.Location = New Point(30, 150)
        dgvReport.Size = New Size(contentPanel.Width - 60, contentPanel.Height - 200)
        UIStyling.StyleDataGridView(dgvReport)
        dgvReport.ReadOnly = True
        dgvReport.AllowUserToAddRows = False
        contentPanel.Controls.Add(dgvReport)
    End Sub

    Private Sub BtnAppointmentReport_Click(sender As Object, e As EventArgs)
        LoadAppointmentReport()
    End Sub

    Private Sub BtnBillingReport_Click(sender As Object, e As EventArgs)
        LoadBillingReport()
    End Sub

    Private Sub BtnRefresh_Click(sender As Object, e As EventArgs)
        If lblTitle.Text.Contains("Appointment") Then
            LoadAppointmentReport()
        ElseIf lblTitle.Text.Contains("Billing") Then
            LoadBillingReport()
        Else
            lblSummary.Text = "Select a report to view summary."
        End If
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Me.Close()
    End Sub

    Private Sub LoadAppointmentReport()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()

                Dim sql As String =
                    "SELECT A.AppointmentID, " &
                    "P.FirstName & ' ' & P.LastName AS PatientName, " &
                    "D.FirstName & ' ' & D.LastName AS DoctorName, " &
                    "D.Specialization, A.AppointmentDate, A.Status, A.Notes " &
                    "FROM (Appointments AS A " &
                    "INNER JOIN Patients AS P ON A.PatientID = P.PatientID) " &
                    "INNER JOIN Doctors AS D ON A.DoctorID = D.DoctorID " &
                    "ORDER BY A.AppointmentDate DESC"

                Dim da As New OleDbDataAdapter(sql, conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvReport.DataSource = dt

                lblTitle.Text = "Appointment Report"
                lblSummary.Text = "Total Appointments: " & dt.Rows.Count.ToString()

            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading appointment report: " & ex.Message, "Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadBillingReport()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()

                Dim sql As String =
                    "SELECT B.BillID, " &
                    "P.FirstName & ' ' & P.LastName AS PatientName, " &
                    "B.AppointmentID, B.Amount, B.BillDate, IIF(B.Paid, 'Yes', 'No') AS Paid " &
                    "FROM Bills AS B " &
                    "INNER JOIN Patients AS P ON B.PatientID = P.PatientID " &
                    "ORDER BY B.BillDate DESC"

                Dim da As New OleDbDataAdapter(sql, conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvReport.DataSource = dt

                lblTitle.Text = "Billing Report"

                Dim totalRevenue As Decimal = 0D
                Dim paidCount As Integer = 0
                Dim pendingCount As Integer = 0

                For Each row As DataRow In dt.Rows
                    If Not IsDBNull(row("Amount")) Then
                        totalRevenue += Convert.ToDecimal(row("Amount"))
                    End If

                    If row("Paid").ToString() = "Yes" Then
                        paidCount += 1
                    Else
                        pendingCount += 1
                    End If
                Next

                lblSummary.Text =
                    "Bills: " & dt.Rows.Count.ToString() &
                    "    |    Total Revenue: " & totalRevenue.ToString("C") &
                    "    |    Paid: " & paidCount.ToString() &
                    "    |    Pending: " & pendingCount.ToString()

            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading billing report: " & ex.Message, "Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub ReportsForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadBillingReport()
    End Sub

End Class