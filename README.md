# Hospital Management System for exam

A comprehensive desktop application for managing hospital operations including patient management, doctor profiles, appointment scheduling, billing, and reporting.

## Technology Stack

- **Frontend:** VB.NET Windows Forms (Visual Studio 2022, .NET 6.0)
- **Backend:** MS Access (.mdb file) with OLEDB connection
- **Database:** Tables for Users, Patients, Doctors, Appointments, Bills

## Project Structure

```
Hospital-Management-System/
├── Module1.vb                 # Global module with OLEDB connection
├── CreateDatabase.vb          # Database initialization and table creation
├── Program.vb                 # Application entry point
├── LoginForm.vb              # User authentication
├── DashboardForm.vb          # Main menu
├── PatientForm.vb            # Patient CRUD operations
├── DoctorForm.vb             # Doctor management
├── AppointmentForm.vb        # Appointment scheduling
├── BillingForm.vb            # Billing operations
├── HistoryForm.vb            # Records and history
├── PrintForm.vb              # Bill printing
├── ReportsForm.vb            # Report generation
├── PROJECT_DOCUMENTATION.txt  # Complete project documentation
└── HospitalDB.mdb            # Access database (auto-created)
```

## Installation and Setup

### Prerequisites

- Windows 7, 8, 10, 11 (32-bit or 64-bit)
- Visual Studio 2022 or later
- .NET 6.0 or later
- MS Access 2010 or later (for database design, not required for runtime)
- OLEDB driver for Access (included in Windows)

### Steps to Setup

1. **Open Visual Studio 2022**
   - Create a new Windows Forms App (.NET 6.0) project (VB.NET)

2. **Add Project Files**
   - Copy all .vb files from this project to your Visual Studio project

3. **Set Startup Form**
   - In Program.vb, ensure the entry point is configured to show the LoginForm

4. **Build the Project**
   - Build → Build Solution (or press Ctrl+Shift+B)

5. **Run the Application**
   - Press F5 or click Debug → Start Debugging

6. **Database Creation**
   - On first run, the application automatically:
     - Creates HospitalDB.mdb in the application directory
     - Creates all required tables
     - Inserts default admin user (username: admin, password: admin123)

## Usage Guide

### Login

- **Default Credentials:**
  - Username: `admin`
  - Password: `admin123`
- Click "Login" button to access the system
- Click "Exit" button to close the application

### Dashboard

The main dashboard provides access to all system modules:
- Patient Management
- Doctor Management
- Appointments
- Billing
- History
- Reports
- Logout

### Patient Management

**Adding a Patient:**
1. Click "Patient Management" from dashboard
2. Fill in patient details (Name, DOB, Gender, Phone, Email, Address)
3. Click "Add" button
4. Confirm success message

**Updating a Patient:**
1. Select a patient from the DataGridView
2. Modify the desired fields
3. Click "Update" button

**Deleting a Patient:**
1. Select a patient from the DataGridView
2. Click "Delete" button
3. Confirm the deletion

**Searching for a Patient:**
1. Enter patient name or ID in the search box
2. Click "Search" button
3. The matching patient will be highlighted

**Navigating Records:**
- Use "Previous" and "Next" buttons to move through records
- Selected patient details automatically appear in the form

### Doctor Management

Similar to patient management, but for doctor information:
- Add/Update/Delete doctor records
- Manage specialization and schedules
- Search and navigate doctor records

### Appointment Scheduling

**Scheduling an Appointment:**
1. Click "Appointments" from dashboard
2. Select patient from dropdown
3. Select doctor from dropdown
4. Choose appointment date and time
5. Add notes (optional)
6. Click "Save Appointment"

**Viewing Appointments:**
- "View All" shows all appointments
- DataGridView displays appointment details at the top

### Billing

**Creating a Bill:**
1. Click "Billing" from dashboard
2. Select patient from dropdown (appointments automatically load)
3. Select an appointment from the filtered list
4. Enter bill amount
5. Check "Mark as Paid" if payment received
6. Click "Save Bill"

**Printing a Bill:**
1. Select a bill from the recent bills list
2. Click "Print" button
3. Review in print preview
4. Click "Print" to send to printer

### History and Records

**Viewing Historical Data:**
1. Click "History" from dashboard
2. Select type (Appointments or Bills)
3. Choose date range
4. Click "Load"

**Exporting Data:**
1. Load records as described above
2. Click "Export to CSV"
3. Choose save location
4. File is saved as CSV format

### Reports

**Generating Reports:**
1. Click "Reports" from dashboard
2. Select report type:
   - Patient List
   - Doctor List
   - Appointment Summary
   - Billing Summary
3. Click "Generate"
4. Review report in the DataGridView

**Printing Reports:**
1. Generate a report
2. Click "Print"
3. Configure print settings
4. Click "Print"

## Database Tables

### Users Table
- **UserID** (AutoIncrement, Primary Key)
- **Username** (Text, 50 chars, Unique, Required)
- **Password** (Text, 50 chars, Required)
- **Role** (Text, 20 chars, Required)

### Patients Table
- **PatientID** (AutoIncrement, Primary Key)
- **FirstName** (Text, 50 chars, Required)
- **LastName** (Text, 50 chars, Required)
- **DOB** (DateTime, Optional)
- **Gender** (Text, 10 chars, Optional)
- **Phone** (Text, 15 chars, Optional)
- **Email** (Text, 50 chars, Optional)
- **Address** (Memo, Optional)

### Doctors Table
- **DoctorID** (AutoIncrement, Primary Key)
- **FirstName** (Text, 50 chars, Required)
- **LastName** (Text, 50 chars, Required)
- **Specialization** (Text, 100 chars, Optional)
- **Phone** (Text, 15 chars, Optional)
- **Email** (Text, 50 chars, Optional)
- **Schedule** (Text, 255 chars, Optional)

### Appointments Table
- **AppointmentID** (AutoIncrement, Primary Key)
- **PatientID** (Integer, Foreign Key)
- **DoctorID** (Integer, Foreign Key)
- **AppointmentDate** (DateTime, Required)
- **Status** (Text, 20 chars, Optional)
- **Notes** (Memo, Optional)

### Bills Table
- **BillID** (AutoIncrement, Primary Key)
- **PatientID** (Integer, Foreign Key)
- **AppointmentID** (Integer, Foreign Key)
- **BillDate** (DateTime, Optional)
- **Amount** (Currency, Optional)
- **Paid** (Bit, Optional)

## Default Sample Data

On first run, the system creates:
- **Admin User:** Username: admin, Password: admin123, Role: Administrator
- **Sample Patient:** John Doe, DOB: 1990-05-15
- **Sample Doctor:** Dr. Jane Smith, Specialization: Cardiology

## Database Connection

The application uses OLEDB connection string:
```
Provider=Microsoft.Jet.OLEDB.4.0;Data Source=[AppPath]\HospitalDB.mdb
```

The database path is relative to the application directory, making it portable across different systems.

## Error Handling

The application includes comprehensive error handling:
- Database connection errors are caught and displayed
- Input validation with ErrorProvider
- Confirmation dialogs for destructive operations
- User-friendly error messages

## Future Enhancements

- SMS notification for appointments
- Online appointment booking
- Integration with labs and pharmacy
- Patient prescription management
- Medical records storage
- Statistical analytics dashboard
- Email notifications
- Multi-user concurrent access (network version)

## Troubleshooting

### Database Not Found
- Ensure the application has write permissions in the installation directory
- Check Windows OLEDB drivers are installed

### Connection Errors
- Verify Microsoft Jet/Access OLEDB driver is installed
- Check database file is not corrupted

### Form Not Opening
- Ensure all form classes are properly referenced in the project
- Check namespace declarations are correct

## Support and Maintenance

For issues or enhancements:
1. Check the PROJECT_DOCUMENTATION.txt for detailed technical information
2. Review code comments in the .vb files
3. Verify database integrity using MS Access

## License

This project is provided as-is for educational and hospital management purposes.

## Author Notes

This system was designed following standard software engineering practices with:
- Proper separation of concerns
- Error handling at multiple levels
- User-friendly interface
- Comprehensive documentation
- Scalable architecture for future enhancements
