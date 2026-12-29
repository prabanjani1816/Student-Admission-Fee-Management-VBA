 Student Admission and Fee Management System

Project Overview:

The Student Admission and Fee Management System is an Excel VBA-based application developed to simplify student admission and course fee management.

The application uses a VBA UserForm to collect student information, validate input, calculate course fees, apply discounts, and save admission records directly into an Excel worksheet.

 Technologies Used:

- Microsoft Excel
- VBA (Visual Basic for Applications)
- Excel UserForms
- Excel Worksheets

 Features:

1. Student Personal Details:

- Enter student name.
- Enter a 10-digit mobile number.
- Select gender using OptionButtons.
- Display a student photo.
- Show or hide the photo using a ToggleButton.

 2. Course and Fee Management:

- Select courses using a ComboBox.
- Load course names and fees dynamically from the CourseList worksheet.
- Select existing skills using CheckBoxes.
- Select multiple additional training options using a ListBox.

3. Duration and Discount:

- Select course duration from 1 to 12 months using a SpinButton.
- Apply discounts from 0% to 30% using a ScrollBar.
- Automatically calculate the final course fee.

4. Fee Calculation:

The final fee is calculated using the following formula:
Final Fee = Course Fee − (Course Fee × Discount Percentage / 100)

Example:

Description    Amount 

 Course Fee      ₹10,000 
 Discount           10% 
 Final Fee           ₹9,000 

 5. Admission Management:

- Validate mandatory student information.
- Display a confirmation message before saving.
- Save student admission details into the Admissions worksheet.
- Automatically identify the next available row.
- Clear the form after successful saving.

 6. Fee Summary:

- Display course fee and final fee using a TabStrip.
- Update fee information automatically when the selected course or discount changes.

7. Total Fee Calculation:

- Select a range of final fee values from the Admissions worksheet.
- Calculate the total using Excel VBA.
- Display the calculated amount in a message box.

Note: A range-selection dialog is used as an alternative to the RefEdit control because RefEdit could not be inserted successfully in the development environment.

 Workbook Structure

The workbook contains the following worksheets:

Admissions Worksheet:

Column        Field 

 A             Name 
 B             Mobile 
 C             Course 
 D            Months 
 E             Discount % 
 F            Final Fee (Rs.) 

CourseList Worksheet:

Course                  Fee 

 Python                 10,000 
 Data Analytics    15,000 
 Data Science      25,000 

VBA UserForm Controls:

The project uses the following Excel VBA controls:

- MultiPage
- Label
- TextBox
- Frame
- OptionButton
- Image
- ToggleButton
- ComboBox
- CheckBox
- ListBox
- SpinButton
- ScrollBar
- CommandButton
- TabStrip

How to Run the Project:

1. Download or open the Excel workbook.
2. Make sure the file is saved in `.xlsm` format.
3. Open the workbook in Microsoft Excel.
4. Enable macros when prompted.
5. Open the VBA Editor using `Alt + F11`.
6. Run the `frmAdmission` UserForm.
7. Enter student details and select a course.
8. Apply the required duration and discount.
9. Click Save to store the admission information.
10. View the saved records in the Admissions worksheet.

Project Objective:

The main objective of this project is to apply practical Excel VBA concepts to develop a simple student admission and fee management application.

This project demonstrates the use of UserForms, VBA event procedures, input validation, worksheet interaction, dynamic calculations, and automation.

Conclusion:

The Student Admission and Fee Management System demonstrates how Microsoft Excel and VBA can be used to automate basic admission and fee management activities through an interactive UserForm.