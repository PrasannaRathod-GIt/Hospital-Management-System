Imports System.Data.OleDb
Imports System.Windows.Forms
Imports System.IO

Module Module1

    Public dbPath As String = "C:\HospitalApp\HospitalDB.mdb"

    Public connString As String =
        "Provider=Microsoft.Jet.OLEDB.4.0;" &
        "Data Source=" & dbPath & ";" &
        "Jet OLEDB:Database Password=prasanna12;"

    Public conn As OleDbConnection
    Public cmd As OleDbCommand
    Public da As OleDbDataAdapter
    Public ds As DataSet
    Public currentRow As Integer = 0

    Public Sub TestConnection()
        Try
            MessageBox.Show("DB Path: " & dbPath)

            If Not File.Exists(dbPath) Then
                MessageBox.Show("File NOT found")
                Exit Sub
            End If

            Using conn As New OleDbConnection(connString)
                conn.Open()

                MessageBox.Show("Connected successfully")

                Dim schema As DataTable = conn.GetSchema("Tables")
                Dim tables As String = ""

                For Each row As DataRow In schema.Rows
                    Dim tableName As String = row("TABLE_NAME").ToString()
                    Dim tableType As String = row("TABLE_TYPE").ToString()

                    If Not tableName.StartsWith("MSys", StringComparison.OrdinalIgnoreCase) Then
                        tables &= tableName & " [" & tableType & "]" & Environment.NewLine
                    End If
                Next

                If tables = "" Then
                    tables = "(no user tables found)"
                End If

                MessageBox.Show("Tables found:" & Environment.NewLine & tables)
            End Using

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try
    End Sub

    Public Sub CreatePatientsTableIfMissing()
        Try
            Using conn As New OleDbConnection(connString)
                conn.Open()

                Dim schema As DataTable = conn.GetSchema("Tables")
                For Each row As DataRow In schema.Rows
                    If row("TABLE_NAME").ToString().Trim().Equals("Patients", StringComparison.OrdinalIgnoreCase) Then
                        MessageBox.Show("Patients table already exists")
                        Exit Sub
                    End If
                Next

                Dim sql As String =
                    "CREATE TABLE Patients (" &
                    "PatientID AUTOINCREMENT PRIMARY KEY, " &
                    "FirstName TEXT(50), " &
                    "LastName TEXT(50), " &
                    "DOB DATETIME, " &
                    "Gender TEXT(20), " &
                    "Phone TEXT(15), " &
                    "Email TEXT(50), " &
                    "Address MEMO)"

                Using cmd As New OleDbCommand(sql, conn)
                    cmd.ExecuteNonQuery()
                End Using

                MessageBox.Show("Patients table created successfully")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error creating Patients table: " & ex.Message)
        End Try
    End Sub

    Public Sub CreateDoctorsTableIfMissing()
        Try
            Using conn As New OleDbConnection(connString)
                conn.Open()

                Dim schema As DataTable = conn.GetSchema("Tables")
                For Each row As DataRow In schema.Rows
                    If row("TABLE_NAME").ToString().Trim().Equals("Doctors", StringComparison.OrdinalIgnoreCase) Then
                        Exit Sub
                    End If
                Next

                Dim sql As String =
                    "CREATE TABLE Doctors (" &
                    "DoctorID AUTOINCREMENT PRIMARY KEY, " &
                    "FirstName TEXT(50), " &
                    "LastName TEXT(50), " &
                    "Specialization TEXT(50), " &
                    "Phone TEXT(15), " &
                    "Email TEXT(50), " &
                    "Schedule MEMO)"

                Using cmd As New OleDbCommand(sql, conn)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error creating Doctors table: " & ex.Message)
        End Try
    End Sub

    Public Sub CreateAppointmentsTableIfMissing()
        Try
            Using conn As New OleDbConnection(connString)
                conn.Open()

                Dim schema As DataTable = conn.GetSchema("Tables")
                For Each row As DataRow In schema.Rows
                    If row("TABLE_NAME").ToString().Trim().Equals("Appointments", StringComparison.OrdinalIgnoreCase) Then
                        Exit Sub
                    End If
                Next

Dim sql As String =
    "CREATE TABLE Appointments (" &
    "AppointmentID AUTOINCREMENT PRIMARY KEY, " &
    "PatientID LONG, " &
    "DoctorID LONG, " &
    "AppointmentDate DATETIME, " &
    "Status TEXT(20), " &
    "Notes MEMO)"

                Using cmd As New OleDbCommand(sql, conn)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error creating Appointments table: " & ex.Message)
        End Try
    End Sub

    Public Sub CreateBillsTableIfMissing()
        Try
            Using conn As New OleDbConnection(connString)
                conn.Open()

                Dim schema As DataTable = conn.GetSchema("Tables")
                For Each row As DataRow In schema.Rows
                    If row("TABLE_NAME").ToString().Trim().Equals("Bills", StringComparison.OrdinalIgnoreCase) Then
                        Exit Sub
                    End If
                Next

Dim sql As String =
    "CREATE TABLE Bills (" &
    "BillID AUTOINCREMENT PRIMARY KEY, " &
    "PatientID LONG, " &
    "AppointmentID LONG, " &
    "Amount CURRENCY, " &
    "BillDate DATETIME, " &
    "Paid YESNO)"

                Using cmd As New OleDbCommand(sql, conn)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error creating Bills table: " & ex.Message)
        End Try
    End Sub

    Public Function TableExists(tableName As String) As Boolean
        Try
            Using conn As New OleDbConnection(connString)
                conn.Open()
                Dim schema As DataTable = conn.GetSchema("Tables")
                For Each row As DataRow In schema.Rows
                    If row("TABLE_NAME").ToString().Trim().Equals(tableName, StringComparison.OrdinalIgnoreCase) Then
                        Return True
                    End If
                Next
                Return False
            End Using
        Catch ex As Exception
            Return False
        End Try
    End Function

    Public Sub FillComboBox(cmb As ComboBox, query As String, columnName As String)
        Try
            Using conn As New OleDbConnection(connString)
                conn.Open()
                Dim da As New OleDbDataAdapter(query, conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                
                cmb.Items.Clear()
                For Each row As DataRow In dt.Rows
                    cmb.Items.Add(row(columnName).ToString())
                Next
            End Using
        Catch ex As Exception
            MessageBox.Show("Error filling combo box: " & ex.Message)
        End Try
    End Sub

    Public Function ExecuteDataTable(query As String) As DataTable
        Try
            Using conn As New OleDbConnection(connString)
                conn.Open()
                Dim da As New OleDbDataAdapter(query, conn)
                Dim dt As New DataTable()
                da.Fill(dt)
                Return dt
            End Using
        Catch ex As Exception
            MessageBox.Show("Error executing query: " & ex.Message)
            Return Nothing
        End Try
    End Function

End Module