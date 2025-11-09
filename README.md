Attendance Automation System

This is a UiPath automation solution that simplifies the attendance marking process by automatically submitting Google Forms for students who are absent.

Overview

This project automates the process of marking attendance for absentees in schools and colleges. Instead of searching through long lists of students and updating each absentee's status, this automation reads a simple Excel file and automatically fills and submits Google Forms for every absent student.

Course: Computer Science and Data Science (CSDS) - Semester V  
Institution: SJEC (St Joseph Engineering College)  
Technology: UiPath Studio  
Assignment: UI Path Automation Project - Problem Statement 2

Problem Statement

In educational institutions that use attendance portals (like Contineo), the attendance marking process includes:

1. Default State: All students are marked as "Present" by default.
2. Manual Process: Teachers must scroll through the entire list of students (e.g., 65+ students).
3. Time-Consuming: Manually locate and unmark each absentee.
4. Error-Prone: Risk of missing students or marking incorrect entries.

Challenge: This process can be tedious and time-consuming, especially for large classes.

Solution

This automation solution:
- Reads an Excel file with USNs of absent students (only last 3 digits needed).
- Automatically constructs complete USNs (e.g., 4SO23CD001).
- Opens Google Forms in the Chrome browser.
- Fills in the USN field for each absentee.
- Submits the form with the "Present" checkbox unchecked.
- Repeats for all absentees with appropriate delays.
- Displays a success confirmation message.

Time Saved: Reduces 10-15 minutes of manual work to just 1-2 minutes.

Features

- Excel Integration: Reads absentee data from the Excel workbook.
- Web Automation: Automates browser interaction with Google Forms.
- Batch Processing: Handles multiple absentees in one run.
- Smart Delays: Includes proper waiting times between submissions.
- Validation: Ensures the correct USN format (4SO23CD + last 3 digits).
- User Feedback: Provides clear success and completion messages.
- Error Handling: Includes a strong workflow structure.

Prerequisites

Software Requirements:
- UiPath Studio (Community/Enterprise Edition) - Version 2023.x or later.
- Google Chrome Browser - Latest version.
- Microsoft Excel - 2016 or later (or Excel-compatible software).

System Requirements:
- OS: Windows 10/11.
- RAM: Minimum 4GB (8GB recommended).
- .NET Framework: 4.7.2 or higher.

UiPath Packages Required:
- UiPath.Excel.Activities (≥ 2.12.3).
- UiPath.System.Activities (≥ 22.10.4).
- UiPath.UIAutomation.Activities (≥ 22.10.4).

Installation

Step 1: Clone the Repository
```bash
git clone https://github.com/Yatheen28/AttendanceAutomation.git
cd AttendanceAutomation
```

Step 2: Open in UiPath Studio
1. Launch UiPath Studio.
2. Click Open → Open a local project.
3. Navigate to the cloned folder.
4. Select project.json and click Open.

Step 3: Install Dependencies
- UiPath Studio will automatically find and install the required packages.
- If prompted, click Restore Packages.

Usage

Quick Start Guide

1. Prepare Your Data
Create or update the Absentees.xlsx file in the project folder with the column name "LastThreeDigits" and enter only the last 3 digits of each absentee's USN. Each row represents one absent student.

Example:
LastThreeDigits
001
007
015
023
040
400

2. Configure Google Form URL
Open the Main.xaml workflow, find the Use Application/Browser activity, and update the URL to your Google Form's response URL. The format should be: https://docs.google.com/forms/d/e/YOUR_FORM_ID/viewform

Important: Must end with /viewform (NOT /edit).

3. Run the Automation
Save all changes (Ctrl + S), close any open Chrome tabs with your form, click the Run button (or press F5), and watch the automation run.

4. Verify Results
Open your Google Form, click the Responses tab, and you should see entries for all absentees with USN filled and the "Present" checkbox unchecked.

Project Structure

AttendanceAutomation/
├── Main.xaml                    (Main workflow file)
├── project.json                 (Project configuration)
├── Absentees.xlsx              (Input data - absentee list)
├── README.md                   (Project documentation)
├── .gitignore                  (Git ignore rules)
├── .screenshots/               (UI element screenshots)
└── .objects/                   (Compiled objects)

Configuration

Customizing USN Prefix

If your institution uses a different USN format, update the Assign activity.
Current formula: "4SO23CD" + CurrentRow("LastThreeDigits").ToString
Change to: "YOUR_PREFIX" + CurrentRow("LastThreeDigits").ToString

Example for a different batch: "4SO24CD" + CurrentRow("LastThreeDigits").ToString

Adjusting Delay Time

The default delay between submissions is 2 seconds. To change this, find the Delay activity in the workflow and modify the Duration property. The format is 00:00:02 (hours:minutes:seconds). The recommended range is 1-3 seconds.

Modifying Browser

To use a different browser, select the Use Application/Browser activity, click Indicate Application, and choose your preferred browser (Edge, Firefox, etc.).

How It Works

The workflow follows these steps:

1. Read Excel File (Absentees.xlsx).
2. For Each Row in DataTable.
3. Build Complete USN ("4SO23CD" + last 3 digits).
4. Open Google Form in Chrome.
5. Type USN into Form Field.
6. Click Submit Button (Present checkbox remains unchecked).
7. Wait 2 Seconds.
8. Repeat for Next Absentee.
9. Show Completion Message ("All absent students recorded").

Technical Details

Activities Used:
- Read Range Workbook (Excel file reading).
- For Each Row (Loop through absentee data).
- Assign (String concatenation for USN).
- Use Application/Browser (Chrome automation).
- Type Into (Form field input).
- Click (Button interaction).
- Delay (Timing control).
- Message Box (User notification).

Sample Data

Input (Absentees.xlsx):
LastThreeDigits
001
007
015
023
040
400

Output (Google Form Responses):
Timestamp          | Student USN  | Present
Nov 10, 01:23 PM  | 4SO23CD001  | (unchecked)
Nov 10, 01:23 PM  | 4SO23CD007  | (unchecked)
Nov 10, 01:23 PM  | 4SO23CD015  | (unchecked)
Nov 10, 01:23 PM  | 4SO23CD023  | (unchecked)
Nov 10, 01:23 PM  | 4SO23CD040  | (unchecked)
Nov 10, 01:23 PM  | 4SO23CD400  | (unchecked)

Note: Unchecked means Absent.

Troubleshooting

Common Issues and Solutions

Issue 1: "Excel file not found."
Solution: Ensure Absentees.xlsx is in the project root folder, check that the file name matches exactly (case-sensitive), and verify that the file is not open in Excel.

Issue 2: "Selector not found" or "Element not found."
Solution: Verify the Google Form URL ends with /viewform, confirm that the Chrome browser is installed and updated, and try re-indicating the UI elements (right-click activity → Indicate target).

Issue 3: Wrong USN format generated.
Solution: Check the Assign activity formula, ensure the Excel column name is exactly "LastThreeDigits", and verify that the data in Excel has no extra spaces.

Issue 4: Form doesn't submit.
Solution: Check if the form requires all fields to be filled, verify the Submit button selector, and try increasing the delay time.

Issue 5: Chrome opens but nothing happens.
Solution: Close all Chrome windows before running, disable any Chrome extensions that may interfere, and ensure Chrome is set as the default browser.

Future Enhancements

Possible improvements for this project:
- Report Generation: Export attendance summary to Excel.
- Email Notifications: Send reports to faculty.
- Authentication: Handle login-protected portals.
- Date Handling: Automatic date selection in forms.
- Validation: Check for duplicate entries.
- Multi-platform: Support for other form platforms.
- GUI: Create a user-friendly interface for data entry.
- Analytics: Generate attendance statistics.
- Cloud Integration: Connect with Google Sheets directly.
- Error Alerts: Expand error handling and notifications.

Contributing

Contributions are welcome. Fork the repository, create a feature branch, commit changes, push to the branch, and submit a Pull Request.

Contribution Guidelines:
- Follow UiPath best practices.
- Add comments to complex workflows.
- Update README if adding new features.
- Test thoroughly before submitting a PR.

Support

If you encounter any issues or have questions, create an issue on GitHub or refer to UiPath Academy documentation for RPA basics.

License

This project is licensed under the MIT License.

MIT License

Copyright (c) 2024 Yatheen

Permission is granted, free of charge, to anyone obtaining a copy of this software and associated documentation files (the "Software"), to use the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to allow others to whom the Software is provided to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or significant portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NON-INFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF, OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS WITH THE SOFTWARE.

Acknowledgments

Thanks to SJEC Faculty for providing the problem statement and guidance, UiPath Community for great documentation and support, and the course instructor for teaching automation concepts.

Project Statistics

Lines of XAML: Approximately 200  
Activities Used: 8  
Time to Execute: Around 15 seconds (for 6 absentees)  
Time Saved per Run: Approximately 10 minutes  
Development Time: Around 4 hours  

Learning Outcomes

Through this project, I gained experience in UiPath Studio workflow development, web automation using browser activities, Excel data handling, loop structures and data iteration, UI element interaction and selectors, workflow optimization and error handling, and solving real-world automation problems.

Version History

v1.0.0 (Nov 2024) - Initial release with basic attendance marking automation, Excel integration, and Google Forms submission.

Made by Yatheen | SJEC CSDS Batch 2023  

Last Updated: November 10, 2024
