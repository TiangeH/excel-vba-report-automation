# excel-vba-report-automation
VBA and Excel automation tools for reporting, data validation, and workflow improvement.

Excel VBA Referral Workflow Automation

Background
The organization did not have a third-party integration tool to automatically import fax referrals into the MEDITECH electronic health record system. As a result, nursing staff were required to manually enter referral information into multiple Excel tabs organized by specialty (e.g., Nephrology, Urology).

For each referral, nurses manually entered:
  Patient name
  Date of birth
  Referral received date
  Booking status
  Additional referral details

Once appointments were booked, staff had to return to the corresponding specialty tab to locate and update the patient’s booking status.

This workflow created several operational challenges:

  Duplicate and inconsistent data entry
  Increased data quality issues requiring manual cleansing
  Time-consuming manual processes for nursing staff
  Difficulty searching and updating patient records across multiple tabs
  Challenges performing consolidated reporting and analysis
  
Solutions Developed
1. Consolidated Data Extraction Tool

Developed a VBA automation tool to:

Automatically extract referral data from all specialty tabs
Merge records into a single consolidated dataset
Add source tracking to identify which specialty tab each record originated from

This significantly improved downstream reporting and reduced manual data preparation effort.

2. Standardized Referral Entry User Form

Created a VBA UserForm interface to standardize referral entry.

Features included:

Centralized referral entry panel
Standardized field formatting
Specialty selection dropdown
Automated routing of records to the correct specialty worksheet

This reduced manual navigation between tabs and improved consistency of data entry.

3. Patient Search and Retrieval Tool

Built a patient search feature allowing staff to:

Search patients by name
Return matching records dynamically
Automatically clear previous search results before new searches

This improved efficiency when updating booking statuses and locating patient records.

Initially, the search functionality was planned as part of the main data entry form. However, a separate search interface was ultimately implemented to better support partial-name and flexible search behavior.

Technologies Used
Excel VBA
VBA UserForms
Macro automation
Excel worksheet event handling
Data consolidation and transformation logic
Key Outcomes
Reduced repetitive manual data entry
Improved consistency and standardization of referral records
Simplified patient lookup workflows
Reduced downstream data cleansing effort
Improved ability to perform operational reporting and analysis
Screenshots


Examples:

User entry form
Search interface
Consolidated reporting output
Example specialty tabs
