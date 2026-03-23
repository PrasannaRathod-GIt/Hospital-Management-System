Imports System.Data.OleDb
Imports System.IO
Imports System.Windows.Forms

Public Class DatabaseCreator
    Public Shared Sub CreateDatabase()
        Try
            Dim dbPath As String = Application.StartupPath & "\HospitalDB.mdb"
            
            ' Check if database already exists
            If File.Exists(dbPath) Then
                MessageBox.Show("Database already exists at: " & dbPath, "Info", 
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            
            ' Create an empty database using ADOX (this requires reference)
            ' Alternative: Create database via code
            CreateTablesViaCode(dbPath)
            
            MessageBox.Show("Database created successfully at: " & dbPath & vbCrLf & 
                          "Default login - Username: admin, Password: admin123", 
                          "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            
        Catch ex As Exception
            MessageBox.Show("Error creating database: " & ex.Message & vbCrLf & 
                          "Please install Microsoft Access Database Engine from: " & vbCrLf &
                          "https://www.microsoft.com/en-us/download/details.aspx?id=13255", 
                          "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
    
    Private Shared Sub CreateTablesViaCode(dbPath As String)
        ' Create connection string without database (for creating new db)
        Dim connString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbPath
        
        ' Create an empty database using ADOX
        Try
            Dim cat As Object = CreateObject("ADOX.Catalog")
            cat.Create(connString)
            
            ' Now create tables using regular OLEDB
            Using conn As New OleDbConnection(connString)
                conn.Open()
                
                ' Create Users table
                Dim createUsers As String = "CREATE TABLE Users (" &
                                            "UserID COUNTER PRIMARY KEY, " &
                                            "Username TEXT(50), " &
                                            "Password TEXT(50), " &
                                            "Role TEXT(20))"
                
                ' Create Patients table
                Dim createPatients As String = "CREATE TABLE Patients (" &
                                               "PatientID COUNTER PRIMARY KEY, " &
                                               "FirstName TEXT(50), " &
                                               "LastName TEXT(50), " &
                                               "DOB DATETIME, " &
                                               "Gender TEXT(10), " &
                                               "Phone TEXT(15), " &
                                               "Email TEXT(50), " &
                                               "Address MEMO)"
                
                ' Create Doctors table
                Dim createDoctors As String = "CREATE TABLE Doctors (" &
                                              "DoctorID COUNTER PRIMARY KEY, " &
                                              "FirstName TEXT(50), " &
                                              "LastName TEXT(50), " &
                                              "Specialization TEXT(100), " &
                                              "Phone TEXT(15), " &
                                              "Email TEXT(50), " &
                                              "Schedule TEXT(255))"
                
                ' Create Appointments table
                Dim createAppointments As String = "CREATE TABLE Appointments (" &
                                                   "AppointmentID COUNTER PRIMARY KEY, " &
                                                   "PatientID INTEGER, " &
                                                   "DoctorID INTEGER, " &
                                                   "AppointmentDate DATETIME, " &
                                                   "Status TEXT(20), " &
                                                   "Notes MEMO)"
                
                ' Create Bills table
                Dim createBills As String = "CREATE TABLE Bills (" &
                                            "BillID COUNTER PRIMARY KEY, " &
                                            "PatientID INTEGER, " &
                                            "AppointmentID INTEGER, " &
                                            "BillDate DATETIME, " &
                                            "Amount CURRENCY, " &
                                            "Paid BIT)"
                
                ' Execute all create table statements
                Dim cmd As New OleDbCommand(createUsers, conn)
                cmd.ExecuteNonQuery()
                
                cmd = New OleDbCommand(createPatients, conn)
                cmd.ExecuteNonQuery()
                
                cmd = New OleDbCommand(createDoctors, conn)
                cmd.ExecuteNonQuery()
                
                cmd = New OleDbCommand(createAppointments, conn)
                cmd.ExecuteNonQuery()
                
                cmd = New OleDbCommand(createBills, conn)
                cmd.ExecuteNonQuery()
                
                ' Insert default admin user
                Dim insertAdmin As String = "INSERT INTO Users (Username, Password, Role) VALUES ('admin', 'admin123', 'Admin')"
                cmd = New OleDbCommand(insertAdmin, conn)
                cmd.ExecuteNonQuery()
                
                ' Insert sample doctor
                Dim insertDoctor As String = "INSERT INTO Doctors (FirstName, LastName, Specialization, Phone, Email) VALUES ('Dr. John', 'Smith', 'Cardiologist', '1234567890', 'john.smith@hospital.com')"
                cmd = New OleDbCommand(insertDoctor, conn)
                cmd.ExecuteNonQuery()
                
                ' Insert sample patient
                Dim insertPatient As String = "INSERT INTO Patients (FirstName, LastName, Phone, Email) VALUES ('Jane', 'Doe', '0987654321', 'jane.doe@email.com')"
                cmd = New OleDbCommand(insertPatient, conn)
                cmd.ExecuteNonQuery()
            End Using
            
        Catch ex As Exception
            Throw New Exception("Failed to create database: " & ex.Message)
        End Try
    End Sub
End Class