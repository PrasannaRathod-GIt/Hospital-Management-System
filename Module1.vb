Imports System.Data.OleDb
Imports System.Windows.Forms
Imports System.IO

Module Module1
    Public dbPath As String = "C:\HospitalApp\HospitalDB.mdb"
    Public connString As String = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath & ";Jet OLEDB:Database Password=prasanna12;"
    Public conn As OleDbConnection
    Public cmd As OleDbCommand
    Public da As OleDbDataAdapter
    Public ds As DataSet
    Public currentRow As Integer = 0

    Public Sub TestConnection()
        Try
            If Not File.Exists(dbPath) Then
                MessageBox.Show("File NOT found")
                Exit Sub
            End If
            Using con As New OleDbConnection(connString)
                con.Open()
                MessageBox.Show("Connected successfully")
                Dim schema As DataTable = con.GetSchema("Tables")
                Dim tables As String = ""
                For Each row As DataRow In schema.Rows
                    Dim tn As String = row("TABLE_NAME").ToString()
                    If Not tn.StartsWith("MSys", StringComparison.OrdinalIgnoreCase) Then
                        tables &= tn & " [" & row("TABLE_TYPE").ToString() & "]" & Environment.NewLine
                    End If
                Next
                MessageBox.Show("Tables found:" & Environment.NewLine & If(tables = "", "(no user tables found)", tables))
            End Using
        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try
    End Sub

    Private Sub CreateTableIfMissing(tableName As String, createSql As String, Optional showMsg As Boolean = False)
        Try
            Using con As New OleDbConnection(connString)
                con.Open()
                Dim exists As Boolean = False
                For Each row As DataRow In con.GetSchema("Tables").Rows
                    If row("TABLE_NAME").ToString().Trim().Equals(tableName, StringComparison.OrdinalIgnoreCase) Then
                        exists = True
                        Exit For
                    End If
                Next
                If Not exists Then
                    Using cmd As New OleDbCommand(createSql, con)
                        cmd.ExecuteNonQuery()
                    End Using
                    If showMsg Then MessageBox.Show($"{tableName} table created successfully")
                End If
            End Using
        Catch ex As Exception
            MessageBox.Show($"Error creating {tableName} table: " & ex.Message)
        End Try
    End Sub

    Public Sub CreatePatientsTableIfMissing()
        CreateTableIfMissing("Patients",
            "CREATE TABLE Patients (PatientID AUTOINCREMENT PRIMARY KEY, FirstName TEXT(50), LastName TEXT(50), DOB DATETIME, Gender TEXT(20), Phone TEXT(15), Email TEXT(50), Address MEMO)",
            True)
    End Sub

    Public Sub CreateDoctorsTableIfMissing()
        CreateTableIfMissing("Doctors",
            "CREATE TABLE Doctors (DoctorID AUTOINCREMENT PRIMARY KEY, FirstName TEXT(50), LastName TEXT(50), Specialization TEXT(50), Phone TEXT(15), Email TEXT(50), Schedule MEMO)")
    End Sub

    Public Sub CreateAppointmentsTableIfMissing()
        CreateTableIfMissing("Appointments",
            "CREATE TABLE Appointments (AppointmentID AUTOINCREMENT PRIMARY KEY, PatientID LONG, DoctorID LONG, AppointmentDate DATETIME, Status TEXT(20), Notes MEMO)")
    End Sub

    Public Sub CreateBillsTableIfMissing()
        CreateTableIfMissing("Bills",
            "CREATE TABLE Bills (BillID AUTOINCREMENT PRIMARY KEY, PatientID LONG, AppointmentID LONG, Amount CURRENCY, BillDate DATETIME, Paid YESNO)")
    End Sub

    Public Function TableExists(tableName As String) As Boolean
        Try
            Using con As New OleDbConnection(connString)
                con.Open()
                For Each row As DataRow In con.GetSchema("Tables").Rows
                    If row("TABLE_NAME").ToString().Trim().Equals(tableName, StringComparison.OrdinalIgnoreCase) Then
                        Return True
                    End If
                Next
            End Using
        Catch
        End Try
        Return False
    End Function

    Public Sub FillComboBox(cmb As ComboBox, query As String, columnName As String)
        Try
            Using con As New OleDbConnection(connString)
                con.Open()
                Using da As New OleDbDataAdapter(query, con)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    cmb.Items.Clear()
                    For Each row As DataRow In dt.Rows
                        cmb.Items.Add(row(columnName).ToString())
                    Next
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error filling combo box: " & ex.Message)
        End Try
    End Sub

    Public Function ExecuteDataTable(query As String) As DataTable
        Try
            Using con As New OleDbConnection(connString)
                con.Open()
                Using da As New OleDbDataAdapter(query, con)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    Return dt
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error executing query: " & ex.Message)
            Return Nothing
        End Try
    End Function
End Module