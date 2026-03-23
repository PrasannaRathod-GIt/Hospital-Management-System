Imports System.Windows.Forms
Imports System.Drawing.Printing

Public Class PrintForm
    Inherits Form

    Private pnlReceipt As Panel
    Private btnPrint As Button
    Private btnPrintPreview As Button
    Private btnClose As Button
    Private printDoc As PrintDocument

    Public Property BillID As Integer
    Public Property PatientName As String
    Public Property AppointmentID As Integer
    Public Property Amount As Decimal
    Public Property BillDate As DateTime
    Public Property IsPaid As Boolean

    Public Sub New()
        InitializeComponent()
        printDoc = New PrintDocument()
        AddHandler printDoc.PrintPage, AddressOf PrintDoc_PrintPage
    End Sub

    Private Sub InitializeComponent()
        Me.Text = "Print Bill"
        Me.Size = New Size(700, 720)
        Me.StartPosition = FormStartPosition.CenterScreen

        ' Receipt Panel
        pnlReceipt = New Panel()
        pnlReceipt.Location = New Point(20, 20)
        pnlReceipt.Size = New Size(650, 580)
        pnlReceipt.BackColor = Color.White
        pnlReceipt.BorderStyle = BorderStyle.FixedSingle

        ' Receipt content will be drawn in paint event
        AddHandler pnlReceipt.Paint, AddressOf PnlReceipt_Paint

        ' Buttons
        btnPrint = New Button()
        btnPrint.Text = "Print"
        btnPrint.Location = New Point(150, 630)
        btnPrint.Size = New Size(100, 40)
        btnPrint.BackColor = Color.LightGreen
        AddHandler btnPrint.Click, AddressOf BtnPrint_Click

        btnPrintPreview = New Button()
        btnPrintPreview.Text = "Print Preview"
        btnPrintPreview.Location = New Point(270, 630)
        btnPrintPreview.Size = New Size(120, 40)
        btnPrintPreview.BackColor = Color.LightYellow
        AddHandler btnPrintPreview.Click, AddressOf BtnPrintPreview_Click

        btnClose = New Button()
        btnClose.Text = "Close"
        btnClose.Location = New Point(410, 630)
        btnClose.Size = New Size(100, 40)
        AddHandler btnClose.Click, AddressOf BtnClose_Click

        Me.Controls.AddRange(New Control() {pnlReceipt, btnPrint, btnPrintPreview, btnClose})
    End Sub

    Private Sub PnlReceipt_Paint(sender As Object, e As PaintEventArgs)
        DrawReceipt(e.Graphics, pnlReceipt.ClientSize)
    End Sub

    Private Sub DrawReceipt(g As Graphics, size As Size)
        Dim font As New Font("Arial", 10, FontStyle.Regular)
        Dim boldFont As New Font("Arial", 12, FontStyle.Bold)
        Dim largeFont As New Font("Arial", 14, FontStyle.Bold)
        Dim y As Integer = 20

        ' Header
        g.DrawString("HOSPITAL MANAGEMENT SYSTEM", largeFont, Brushes.Black, New PointF(80, y))
        y += 40

        g.DrawString("INVOICE / BILL", boldFont, Brushes.Black, New PointF(200, y))
        y += 30

        ' Separator line
        g.DrawLine(Pens.Black, 20, y, 630, y)
        y += 10

        ' Bill details
        g.DrawString("Bill ID: " & BillID.ToString(), font, Brushes.Black, New PointF(30, y))
        y += 25

        g.DrawString("Patient Name: " & PatientName, font, Brushes.Black, New PointF(30, y))
        y += 25

        g.DrawString("Appointment ID: " & AppointmentID.ToString(), font, Brushes.Black, New PointF(30, y))
        y += 25

        g.DrawString("Date: " & BillDate.ToLongDateString(), font, Brushes.Black, New PointF(30, y))
        y += 30

        ' Separator line
        g.DrawLine(Pens.Black, 20, y, 630, y)
        y += 15

        ' Amount
        g.DrawString("Service Amount: ", font, Brushes.Black, New PointF(30, y))
        g.DrawString(Amount.ToString("C"), boldFont, Brushes.Black, New PointF(450, y))
        y += 30

        ' Tax (optional)
        Dim tax As Decimal = Amount * 0.05
        g.DrawString("Tax (5%): ", font, Brushes.Black, New PointF(30, y))
        g.DrawString(tax.ToString("C"), font, Brushes.Black, New PointF(450, y))
        y += 30

        ' Total
        Dim total As Decimal = Amount + tax
        g.DrawLine(Pens.Black, 20, y, 630, y)
        y += 10

        g.DrawString("TOTAL AMOUNT: ", boldFont, Brushes.Black, New PointF(30, y))
        g.DrawString(total.ToString("C"), largeFont, Brushes.Black, New PointF(450, y))
        y += 40

        ' Separator line
        g.DrawLine(Pens.Black, 20, y, 630, y)
        y += 15

        ' Payment Status
        Dim paymentStatus As String = If(IsPaid, "PAID", "PENDING")
        Dim statusColor As Color = If(IsPaid, Color.Green, Color.Red)
        Dim statusBrush As New SolidBrush(statusColor)
        g.DrawString("Payment Status: " & paymentStatus, boldFont, statusBrush, New PointF(30, y))
        y += 40

        ' Footer
        g.DrawString("Thank you for your service", font, Brushes.Gray, New PointF(180, y + 80))
        g.DrawString("Generated on: " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"), font, Brushes.Gray, New PointF(160, y + 110))
    End Sub

    Private Sub BtnPrint_Click(sender As Object, e As EventArgs)
        Try
            printDoc.Print()
        Catch ex As Exception
            MessageBox.Show("Error printing: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnPrintPreview_Click(sender As Object, e As EventArgs)
        Try
            Dim previewDialog As New PrintPreviewDialog()
            previewDialog.Document = printDoc
            previewDialog.ShowDialog()
        Catch ex As Exception
            MessageBox.Show("Error opening print preview: " & ex.Message, "Error")
        End Try
    End Sub

    Private Sub BtnClose_Click(sender As Object, e As EventArgs)
        Me.Close()
    End Sub

    Private Sub PrintDoc_PrintPage(sender As Object, e As PrintPageEventArgs)
        DrawReceipt(e.Graphics, New Size(e.MarginBounds.Width, e.MarginBounds.Height))
        e.HasMorePages = False
    End Sub

End Class
