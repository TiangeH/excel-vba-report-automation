# excel-vba-report-automation
VBA and Excel automation tools for reporting, data validation, and workflow improvement.

Background
The organization did not have a third-party tool to integrate fax referrals into the MEDITECH electronic health record system. As a result, nursing staff manually entered referral information into multiple Excel tabs by specialty (e.g., Nephrology, Urology).

This workflow created several challenges:

  Duplicate and inconsistent data entry
  Time-consuming manual processes
  Difficulty searching and updating patient records
  Increased downstream data cleansing effort
  Limited ability to perform consolidated reporting and analysis

Solutions Developed
1. Consolidated Reporting Tool
Developed a VBA automation tool to:
    Extract referral data from all specialty tabs
    Merge records into a single dataset
    Track source specialty for reporting purposes

2. Standardized Referral Entry Form
Created a VBA UserForm to:
    Standardize referral entry
    Route records to the correct specialty worksheet
    Reduce repetitive manual navigation between tabs

3. Patient Search Tool
Built a search function allowing staff to:
    Search patients by name
    Dynamically return matching records
    Automatically clear previous search results

This improved efficiency when updating booking statuses and locating patient records.

Technologies Used
    Excel VBA
    VBA UserForms
    Macro automation
    Data consolidation and transformation logic
    Key Outcomes
    Reduced repetitive manual data entry
    Improved data consistency and quality
    Simplified patient lookup workflows
    Improved operational reporting efficiency
    Transferability

Although developed for a healthcare referral workflow, the automation concepts can also support:

Intake and onboarding workflows
Scheduling and booking systems
Operational tracking processes
Inventory and logistics workflows
Reporting and reconciliation tasks
Current Limitations

Because the solution is built in Excel VBA:
*Only one user can reliably edit the workbook at a time
The tool is not designed for large-scale shared-drive collaboration
It is best suited for smaller operational workflows rather than enterprise-level systems

Potential future enhancements may include SQL databases, Power Apps, Power Automate, or web-based workflow tools.

Examples:

User entry form
Search interface
Consolidated reporting output
Example specialty tabs
