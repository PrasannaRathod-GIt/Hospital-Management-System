Imports System.Windows.Forms
Imports System.Data.OleDb

Public Class ReportsForm
    Inherits Form

    Private lblTitle, lblSummary As Label
    Private btnAppointmentReport, btnBillingReport, btnRefresh, btnExit As Button
    Private dgvReport As DataGridView
    Private sidebar, headerPanel, contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Reports"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        headerPanel = UIStyling.CreateHeaderPanel("Reports", Me)
        headerPanel.Width = Me.Width - sidebar.Width
        headerPanel.Location = New Point(sidebar.Width, 0)
        Me.Controls.Add(headerPanel)

        contentPanel = New Panel()
        contentPanel.BackColor = UIStyling.BackgroundColor
        contentPanel.Location = New Point(sidebar.Width, headerPanel.Height)
        contentPanel.Size = New Size(Me.Width - sidebar.Width, Me.Height - headerPanel.Height)
        contentPanel.AutoScroll = True
        Me.Controls.Add(contentPanel)

        lblTitle = New Label() With {.Text = "Reports Dashboard", .Font = UIStyling.TitleFont,
                                     .ForeColor = UIStyling.DarkGray, .Location = New Point(30, 20),
                                     .AutoSize = True}
        contentPanel.Controls.Add(lblTitle)

        btnAppointmentReport = New Button() With {.Text = "Appointment Report", .Location = New Point(30, 60)}
        btnBillingReport = New Button() With {.Text = "Billing Report", .Location = New Point(200, 60)}
        btnRefresh = New Button() With {.Text = "Refresh", .Location = New Point(370, 60)}
        btnExit = New Button() With {.Text = "Exit", .Location = New Point(480, 60)}
        UIStyling.StyleButton(btnAppointmentReport, UIStyling.PrimaryColor)
        UIStyling.StyleButton(btnBillingReport, UIStyling.SuccessColor)
        UIStyling.StyleButton(btnRefresh, UIStyling.WarningColor)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnAppointmentReport.Click, AddressOf BtnAppointmentReport_Click
        AddHandler btnBillingReport.Click, AddressOf BtnBillingReport_Click
        AddHandler btnRefresh.Click, AddressOf BtnRefresh_Click
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        contentPanel.Controls.AddRange({btnAppointmentReport, btnBillingReport, btnRefresh, btnExit})

        lblSummary = New Label() With {.Text = "Select a report to view summary.",
                                       .Location = New Point(30, 110),
                                       .Size = New Size(contentPanel.Width - 60, 30),
                                       .Font = UIStyling.BodyFont,
                                       .ForeColor = UIStyling.DarkGray}
        contentPanel.Controls.Add(lblSummary)

        dgvReport = New DataGridView() With {.Location = New Point(30, 150),
                                             .Size = New Size(contentPanel.Width - 60, contentPanel.Height - 200),
                                             .ReadOnly = True, .AllowUserToAddRows = False}
        UIStyling.StyleDataGridView(dgvReport)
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
        Close()
    End Sub

    Private Sub LoadAppointmentReport()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql = "SELECT A.AppointmentID, " &
                          "P.FirstName & ' ' & P.LastName AS PatientName, " &
                          "D.FirstName & ' ' & D.LastName AS DoctorName, " &
                          "D.Specialization, A.AppointmentDate, A.Status, A.Notes " &
                          "FROM (Appointments AS A " &
                          "INNER JOIN Patients AS P ON A.PatientID = P.PatientID) " &
                          "INNER JOIN Doctors AS D ON A.DoctorID = D.DoctorID " &
                          "ORDER BY A.AppointmentDate DESC"
                Using da As New OleDbDataAdapter(sql, conn)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    dgvReport.DataSource = dt
                End Using
                lblTitle.Text = "Appointment Report"
                lblSummary.Text = "Total Appointments: " & dgvReport.Rows.Count
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading appointment report: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadBillingReport()
        Try
            Using conn As New OleDbConnection(Module1.connString)
                conn.Open()
                Dim sql = "SELECT B.BillID, " &
                          "P.FirstName & ' ' & P.LastName AS PatientName, " &
                          "B.AppointmentID, B.Amount, B.BillDate, IIF(B.Paid, 'Yes', 'No') AS Paid " &
                          "FROM Bills AS B " &
                          "INNER JOIN Patients AS P ON B.PatientID = P.PatientID " &
                          "ORDER BY B.BillDate DESC"
                Using da As New OleDbDataAdapter(sql, conn)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    dgvReport.DataSource = dt

                    lblTitle.Text = "Billing Report"

                    Dim totalRevenue = 0D
                    Dim paid = 0
                    Dim pending = 0

                    For Each row In dt.Rows
                        If Not IsDBNull(row("Amount")) Then
                            totalRevenue += Convert.ToDecimal(row("Amount"))
                        End If
                        If row("Paid").ToString() = "Yes" Then paid += 1 Else pending += 1
                    Next

                    lblSummary.Text = $"Bills: {dt.Rows.Count}    |    Total Revenue: {totalRevenue:C}    |    Paid: {paid}    |    Pending: {pending}"
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading billing report: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub ReportsForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadBillingReport()
    End Sub
End Class