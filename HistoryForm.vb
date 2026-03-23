Imports System.Windows.Forms
Imports System.Data.OleDb

Public Class HistoryForm
    Inherits Form

    Private tabControl As TabControl
    Private dgvAppointmentHistory As DataGridView
    Private dgvBillingHistory As DataGridView
    Private txtSearchPatient As TextBox
    Private btnSearch As Button
    Private btnClear As Button
    Private btnExit As Button
    Private sidebar As Panel
    Private headerPanel As Panel
    Private contentPanel As Panel

    Public Sub New()
        InitializeComponent()
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "History - Appointments & Billing"
        Me.Size = New Size(1200, 800)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = UIStyling.BackgroundColor

        ' Sidebar
        sidebar = UIStyling.CreateSidebar(Me)
        Me.Controls.Add(sidebar)

        ' Header Panel
        headerPanel = UIStyling.CreateHeaderPanel("History", Me)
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

        ' Search Panel
        Dim searchPanel As New Panel()
        searchPanel.Height = 60
        searchPanel.Width = contentPanel.Width
        searchPanel.BackColor = UIStyling.LightGray
        searchPanel.Location = New Point(0, 0)
        contentPanel.Controls.Add(searchPanel)

        Dim lblSearch As New Label()
        lblSearch.Text = "Search by Patient:"
        lblSearch.Location = New Point(30, 20)
        lblSearch.Size = New Size(120, 25)
        UIStyling.StyleLabel(lblSearch)
        searchPanel.Controls.Add(lblSearch)

        txtSearchPatient = New TextBox()
        txtSearchPatient.Location = New Point(160, 18)
        txtSearchPatient.Size = New Size(200, 25)
        UIStyling.StyleTextBox(txtSearchPatient)
        searchPanel.Controls.Add(txtSearchPatient)

        btnSearch = New Button()
        btnSearch.Text = "Search"
        btnSearch.Location = New Point(380, 15)
        UIStyling.StyleButton(btnSearch, UIStyling.PrimaryColor)
        AddHandler btnSearch.Click, AddressOf BtnSearch_Click
        searchPanel.Controls.Add(btnSearch)

        btnClear = New Button()
        btnClear.Text = "Clear"
        btnClear.Location = New Point(490, 15)
        UIStyling.StyleButton(btnClear, UIStyling.WarningColor)
        AddHandler btnClear.Click, AddressOf BtnClear_Click
        searchPanel.Controls.Add(btnClear)

        btnExit = New Button()
        btnExit.Text = "Exit"
        btnExit.Location = New Point(600, 15)
        UIStyling.StyleButton(btnExit, UIStyling.DangerColor)
        AddHandler btnExit.Click, AddressOf BtnExit_Click
        searchPanel.Controls.Add(btnExit)

        ' TabControl
        tabControl = New TabControl()
        tabControl.Location = New Point(0, 70)
        tabControl.Size = New Size(contentPanel.Width, contentPanel.Height - 70)
        tabControl.Font = UIStyling.BodyFont

        ' Appointments Tab
        Dim tabAppointments As New TabPage("Appointment History")
        dgvAppointmentHistory = New DataGridView()
        dgvAppointmentHistory.Dock = DockStyle.Fill
        UIStyling.StyleDataGridView(dgvAppointmentHistory)
        dgvAppointmentHistory.ReadOnly = True
        tabAppointments.Controls.Add(dgvAppointmentHistory)

        ' Billing Tab
        Dim tabBilling As New TabPage("Billing History")
        dgvBillingHistory = New DataGridView()
        dgvBillingHistory.Dock = DockStyle.Fill
        UIStyling.StyleDataGridView(dgvBillingHistory)
        dgvBillingHistory.ReadOnly = True
        tabBilling.Controls.Add(dgvBillingHistory)

        tabControl.TabPages.AddRange(New TabPage() {tabAppointments, tabBilling})
        contentPanel.Controls.Add(tabControl)
    End Sub

Private Sub LoadAppointmentHistory()
    Try
        Using conn As New OleDbConnection(Module1.connString)
            conn.Open()

            Dim sql As String

            If Not String.IsNullOrEmpty(txtSearchPatient.Text) Then
                sql = "SELECT A.AppointmentID, " &
                      "P.FirstName & ' ' & P.LastName AS PatientName, " &
                      "D.FirstName & ' ' & D.LastName AS DoctorName, " &
                      "D.Specialization, A.AppointmentDate, A.Status, A.Notes " &
                      "FROM (Appointments AS A " &
                      "INNER JOIN Patients AS P ON A.PatientID = P.PatientID) " &
                      "INNER JOIN Doctors AS D ON A.DoctorID = D.DoctorID " &
                      "WHERE P.FirstName LIKE ? OR P.LastName LIKE ? " &
                      "ORDER BY A.AppointmentDate DESC"

                Dim da As New OleDbDataAdapter(sql, conn)
                da.SelectCommand.Parameters.AddWithValue("?", "*" & txtSearchPatient.Text & "*")
                da.SelectCommand.Parameters.AddWithValue("?", "*" & txtSearchPatient.Text & "*")

                Dim dt As New DataTable()
                da.Fill(dt)
                dgvAppointmentHistory.DataSource = dt
            Else
                sql = "SELECT A.AppointmentID, " &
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
                dgvAppointmentHistory.DataSource = dt
            End If
        End Using
    Catch ex As Exception
        MessageBox.Show("Error loading appointment history: " & ex.Message, "Error")
    End Try
End Sub

 Private Sub LoadBillingHistory()
    Try
        Using conn As New OleDbConnection(Module1.connString)
            conn.Open()

            Dim sql As String

            If Not String.IsNullOrEmpty(txtSearchPatient.Text) Then
                sql = "SELECT B.BillID, P.FirstName & ' ' & P.LastName AS PatientName, " &
                      "B.AppointmentID, B.Amount, B.BillDate, IIF(B.Paid, 'Yes', 'No') AS Paid " &
                      "FROM Bills AS B " &
                      "INNER JOIN Patients AS P ON B.PatientID = P.PatientID " &
                      "WHERE P.FirstName LIKE ? OR P.LastName LIKE ? " &
                      "ORDER BY B.BillDate DESC"

                Dim da As New OleDbDataAdapter(sql, conn)
                da.SelectCommand.Parameters.AddWithValue("?", "*" & txtSearchPatient.Text & "*")
                da.SelectCommand.Parameters.AddWithValue("?", "*" & txtSearchPatient.Text & "*")

                Dim dt As New DataTable()
                da.Fill(dt)
                dgvBillingHistory.DataSource = dt
            Else
                sql = "SELECT B.BillID, P.FirstName & ' ' & P.LastName AS PatientName, " &
                      "B.AppointmentID, B.Amount, B.BillDate, IIF(B.Paid, 'Yes', 'No') AS Paid " &
                      "FROM Bills AS B " &
                      "INNER JOIN Patients AS P ON B.PatientID = P.PatientID " &
                      "ORDER BY B.BillDate DESC"

                Dim da As New OleDbDataAdapter(sql, conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                dgvBillingHistory.DataSource = dt
            End If
        End Using
    Catch ex As Exception
        MessageBox.Show("Error loading billing history: " & ex.Message, "Error")
    End Try
End Sub

    Private Sub BtnSearch_Click(sender As Object, e As EventArgs)
        LoadAppointmentHistory()
        LoadBillingHistory()
    End Sub

    Private Sub BtnClear_Click(sender As Object, e As EventArgs)
        txtSearchPatient.Clear()
        LoadAppointmentHistory()
        LoadBillingHistory()
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs)
        Me.Close()
    End Sub

    Private Sub HistoryForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadAppointmentHistory()
        LoadBillingHistory()
    End Sub

End Class
