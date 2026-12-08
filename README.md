# PeopleFlow

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

PeopleFlow is a Google Sheets add-on designed to help small businesses and HR departments manage employee information efficiently. It provides a centralized, searchable directory for employee contact details, job roles, department assignments, and other essential HR data. This tool streamlines HR operations, making it easier to access and update employee records.

## 2. Core Features

*   **Employee Directory:**
    *   Maintain a comprehensive list of all employees with key information (e.g., name, contact details, job title, department, manager, start date).
    *   Search and filter capabilities to quickly find employee information.
*   **Basic HR Data Management:**
    *   Track basic HR data such as emergency contacts, employment status, and basic leave balances.
*   **Onboarding/Offboarding Checklists:**
    *   Manage onboarding and offboarding processes with customizable checklists.
*   **Reporting:**
    *   Generate simple reports on employee demographics, department distribution, or tenure.
*   **Guarded CSV Export:**
    *   Exporting the directory writes personal data out of the sheet into a standalone file, so it is deliberately deliberate. You pick the columns first; `Salary`, `Birth Date`, `Address`, `Emergency Contact Name`, `Emergency Contact Phone` and `Performance Rating` are **unchecked by default**. A confirmation dialog then names every sensitive field still included before anything is written.
    *   The CSV is created inside a **PeopleFlow Exports** Drive folder and forced to `Access.PRIVATE` / `Permission.NONE`, rather than landing in the Drive root with default visibility. If sharing cannot be set, the result says so instead of claiming the file is private.

## 3. Technical Stack

*   **Backend:** Google Apps Script.
*   **Frontend:** A sidebar built with HTML Service for inputting and viewing employee details.
*   **Data Storage:** All employee data will be stored in the user's Google Sheet.

## 4. Implementation Roadmap

### Phase 1: Core Employee Directory (MVP)
*   Implement the core functionality of maintaining an employee directory.
*   Create a simple sidebar UI for adding and editing employee records.

### Phase 2: Basic HR Data & Search
*   Add fields for basic HR data.
*   Implement search and filter capabilities for the directory.

### Phase 3: Onboarding/Offboarding Checklists
*   Develop customizable checklists for onboarding and offboarding processes.

### Phase 4: Reporting & Automation
*   Generate simple HR reports.
*   Explore basic automation, such as sending welcome emails to new hires.

## 5. Market and Competition

*   **Target Audience:** Small businesses, startups, and HR departments with basic employee management needs.
*   **Key Competitors:** Dedicated HRIS (Human Resources Information System) software like BambooHR, Gusto, Workday. Many Google Sheets HR templates exist.
*   **Competitive Advantage:**
    *   **Cost-Effective:** A free alternative to expensive HRIS solutions.
    *   **Simplicity:** Focuses on essential employee management without overwhelming complexity.
    *   **Customizable:** Highly adaptable to specific HR workflows due to its Google Sheets foundation.

## 6. Go-To-Market Strategy

*   **Positioning:** "Your simple, smart HR assistant in Google Sheets."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials on efficient employee data management and how PeopleFlow can streamline HR tasks.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   There are no major quota limitations for this type of add-on.
*   **Important Considerations:**
    *   The add-on will handle sensitive employee data, so security and privacy considerations are paramount.
    *   The user interface should be designed to be as clear and simple as possible.
