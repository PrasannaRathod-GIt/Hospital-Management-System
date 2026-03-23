Imports System.Drawing
Imports System.Windows.Forms

Public Module UIStyling
    ' Color scheme
    Public ReadOnly PrimaryColor As Color = Color.FromArgb(59, 130, 246) ' Blue
    Public ReadOnly SuccessColor As Color = Color.FromArgb(34, 197, 94) ' Green
    Public ReadOnly WarningColor As Color = Color.FromArgb(245, 158, 11) ' Amber
    Public ReadOnly DangerColor As Color = Color.FromArgb(239, 68, 68) ' Red
    Public ReadOnly BackgroundColor As Color = Color.White
    Public ReadOnly LightGray As Color = Color.FromArgb(249, 250, 251)
    Public ReadOnly DarkGray As Color = Color.FromArgb(75, 85, 99)
    Public ReadOnly BorderColor As Color = Color.FromArgb(229, 231, 235)

    ' Fonts
    Public ReadOnly HeaderFont As Font = New Font("Segoe UI", 18, FontStyle.Bold)
    Public ReadOnly TitleFont As Font = New Font("Segoe UI", 14, FontStyle.Bold)
    Public ReadOnly BodyFont As Font = New Font("Segoe UI", 10, FontStyle.Regular)
    Public ReadOnly ButtonFont As Font = New Font("Segoe UI", 9, FontStyle.Bold)

    ' Style a button
    Public Sub StyleButton(btn As Button, Optional color As Color = Nothing)
        If color = Nothing Then color = PrimaryColor
        btn.BackColor = color
        btn.ForeColor = Color.White
        btn.Font = ButtonFont
        btn.FlatStyle = FlatStyle.Flat
        btn.FlatAppearance.BorderSize = 0
        btn.FlatAppearance.MouseOverBackColor = ControlPaint.Light(color, 0.2F)
        btn.FlatAppearance.MouseDownBackColor = ControlPaint.Dark(color, 0.1F)
        btn.Height = 35
        btn.Width = 100
        btn.Cursor = Cursors.Hand
    End Sub

    ' Style a textbox
    Public Sub StyleTextBox(txt As TextBox)
        txt.Font = BodyFont
        txt.BorderStyle = BorderStyle.FixedSingle
        txt.BackColor = Color.White
        txt.Height = 30
    End Sub

    ' Style a label
    Public Sub StyleLabel(lbl As Label, Optional isTitle As Boolean = False)
        lbl.Font = If(isTitle, TitleFont, BodyFont)
        lbl.ForeColor = DarkGray
    End Sub

    ' Style a DataGridView
    Public Sub StyleDataGridView(dgv As DataGridView)
        dgv.BackgroundColor = BackgroundColor
        dgv.BorderStyle = BorderStyle.None
        dgv.GridColor = BorderColor
        dgv.EnableHeadersVisualStyles = False
        dgv.ColumnHeadersDefaultCellStyle.BackColor = PrimaryColor
        dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        dgv.ColumnHeadersDefaultCellStyle.Font = ButtonFont
        dgv.ColumnHeadersHeight = 40
        dgv.RowTemplate.Height = 35
        dgv.AlternatingRowsDefaultCellStyle.BackColor = LightGray
        dgv.DefaultCellStyle.Font = BodyFont
        dgv.DefaultCellStyle.ForeColor = DarkGray
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgv.MultiSelect = False
    End Sub

    ' Style a panel as a card
    Public Sub StylePanelAsCard(pnl As Panel)
        pnl.BackColor = Color.White
        pnl.BorderStyle = BorderStyle.FixedSingle
        pnl.Padding = New Padding(15)
    End Sub

    ' Create a header panel
    Public Function CreateHeaderPanel(title As String, parentForm As Form) As Panel
        Dim headerPanel As New Panel()
        headerPanel.BackColor = PrimaryColor
        headerPanel.Height = 60
        headerPanel.Width = parentForm.Width
        headerPanel.Location = New Point(0, 0)

        Dim titleLabel As New Label()
        titleLabel.Text = title
        titleLabel.Font = HeaderFont
        titleLabel.ForeColor = Color.White
        titleLabel.AutoSize = True
        titleLabel.Location = New Point(20, 15)
        headerPanel.Controls.Add(titleLabel)

        Return headerPanel
    End Function

    ' Create sidebar navigation
    Public Function CreateSidebar(parentForm As Form) As Panel
        Dim sidebar As New Panel()
        sidebar.BackColor = LightGray
        sidebar.Width = 200
        sidebar.Height = parentForm.Height
        sidebar.Location = New Point(0, 0)
        sidebar.BorderStyle = BorderStyle.FixedSingle

        Dim yPos As Integer = 20

        ' Navigation buttons
        Dim navItems As String() = {"Dashboard", "Patients", "Doctors", "Appointments", "Billing", "Reports", "History"}

        For Each item As String In navItems
            Dim btn As New Button()
            btn.Text = item
            btn.Width = 180
            btn.Height = 40
            btn.Location = New Point(10, yPos)
            btn.Font = BodyFont
            btn.BackColor = Color.White
            btn.ForeColor = DarkGray
            btn.FlatStyle = FlatStyle.Flat
            btn.FlatAppearance.BorderSize = 1
            btn.FlatAppearance.BorderColor = BorderColor
            btn.Cursor = Cursors.Hand
            AddHandler btn.Click, AddressOf NavButtonClick
            sidebar.Controls.Add(btn)
            yPos += 50
        Next

        Return sidebar
    End Function

    Private Sub NavButtonClick(sender As Object, e As EventArgs)
        Dim btn As Button = DirectCast(sender, Button)
        Select Case btn.Text
            Case "Dashboard"
                Dim frm As New DashboardForm()
                frm.Show()
            Case "Patients"
                Dim frm As New PatientForm()
                frm.Show()
            Case "Doctors"
                Dim frm As New DoctorForm()
                frm.Show()
            Case "Appointments"
                Dim frm As New AppointmentForm()
                frm.Show()
            Case "Billing"
                Dim frm As New BillingForm()
                frm.Show()
            Case "Reports"
                Dim frm As New ReportsForm()
                frm.Show()
            Case "History"
                Dim frm As New HistoryForm()
                frm.Show()
        End Select
        ' Close current form if it's not dashboard
        If TypeOf btn.FindForm() IsNot DashboardForm Then
            btn.FindForm().Close()
        End If
    End Sub

    ' Create summary card
    Public Function CreateSummaryCard(title As String, value As String, color As Color) As Panel
        Dim card As New Panel()
        card.Width = 200
        card.Height = 100
        card.BackColor = Color.White
        card.BorderStyle = BorderStyle.FixedSingle
        card.Padding = New Padding(10)

        Dim titleLabel As New Label()
        titleLabel.Text = title
        titleLabel.Font = BodyFont
        titleLabel.ForeColor = DarkGray
        titleLabel.Location = New Point(10, 10)
        titleLabel.AutoSize = True

        Dim valueLabel As New Label()
        valueLabel.Text = value
        valueLabel.Font = TitleFont
        valueLabel.ForeColor = color
        valueLabel.Location = New Point(10, 40)
        valueLabel.AutoSize = True

        card.Controls.Add(titleLabel)
        card.Controls.Add(valueLabel)

        Return card
    End Function
End Module