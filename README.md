# 🚨 Smart City Emergency Response System

A Microsoft Access database application for recording citizen emergency reports, managing incidents, dispatching response units, and measuring response times.

## Table of Contents

- [Overview](#overview)
- [Objectives](#objectives)
- [Key Features](#key-features)
- [System Workflow](#system-workflow)
- [Database Design](#database-design)
- [Technologies](#technologies)
- [Screenshots](#screenshots)
- [Project Structure](#project-structure)
- [Installation and Setup](#installation-and-setup)
- [How to Use](#how-to-use)
- [Known Limitations](#known-limitations)
- [Future Improvements](#future-improvements)
- [Contributors](#contributors)
- [License](#license)

## Overview

When reports, incidents and response units are tracked separately, work gets duplicated and incidents become hard to follow. This project keeps them in one relational database, following the chain **report → incident → dispatch → resolution**.

A core design decision is that a *report* is not an *incident*: several citizens can report the same event, and all their reports link to one incident record.

## Objectives

- Centralize emergency data in a structured relational database.
- Avoid duplicate incidents when several people report the same event.
- Track which units were sent to each incident, and when they arrived.
- Protect data quality with referential integrity and validation rules.
- Report on incident status and response times.

## Key Features

| Feature | Details |
|---|---|
| Login screen | VBA check against the `Users` table |
| Main menu | Opens the data forms and both reports |
| Data management | Forms for citizens, incidents and emergency units |
| Data entry | Forms for new citizens, reports and dispatches, backed by append queries |
| Validation | Phone format, email pattern, allowed status and priority values, arrival not before dispatch |
| Queries | 3 select, 3 append, 4 update, 3 delete, 3 aggregate, plus 1 report source query |
| Reports | Incident log grouped by status; response time by emergency type |

## System Workflow

```mermaid
flowchart LR
    A[Citizen reports an emergency] --> B[Incident is recorded]
    B --> C[Reports are linked to the incident]
    C --> D[Units are dispatched]
    D --> E[Arrival is recorded]
    E --> F[Incident is resolved]
```

Recording arrival and closing an incident are done with update queries run from the Access Navigation Pane. Resolution details are entered directly in the `Resolutions` table; there is no resolution form.

## Database Design

### ERD

*Generated from the relationships stored in the database file.*

<img src="screenshots/ERD.png" alt="Entity relationship diagram" width="900">

### Tables

| Table | Purpose | Sample rows |
|---|---|---:|
| `Districts` | City districts | 10 |
| `Locations` | Addresses and coordinates within districts | 10 |
| `Citizens` | People who submit reports | 10 |
| `EmergencyTypes` | Emergency categories and default priority | 10 |
| `Incidents` | Actual events, with priority and status | 10 |
| `EmergencyReports` | Citizen reports linked to incidents | 9 |
| `Departments` | Responding departments | 10 |
| `EmergencyUnits` | Vehicles and teams, with availability | 10 |
| `Dispatches` | Units sent to incidents, with timings | 10 |
| `Resolutions` | Outcome of resolved incidents | 7 |
| `Users` | Login accounts (not related to other tables) | 3 |

### Relationships

All relationships below enforce referential integrity.

| Parent | Child | Type |
|---|---|---|
| `Districts` | `Locations` | 1 : M |
| `Locations` | `Incidents` | 1 : M |
| `EmergencyTypes` | `Incidents` | 1 : M |
| `Incidents` | `EmergencyReports` | 1 : M |
| `Citizens` | `EmergencyReports` | 1 : M |
| `Departments` | `EmergencyUnits` | 1 : M |
| `Incidents` | `Dispatches` | 1 : M |
| `EmergencyUnits` | `Dispatches` | 1 : M |
| `Incidents` | `Resolutions` | 1 : 1 |

`Dispatches` is the junction table that resolves the many-to-many relationship between incidents and emergency units.

## Technologies

- **Microsoft Access** (`.accdb`, ACE format): tables, forms, queries and reports
- **Access SQL**: parameterized and aggregate queries
- **Access macros**: button actions
- **VBA**: login validation

## Screenshots

### Login and Main Menu

| Login | Main menu |
|---|---|
| <img src="screenshots/Login.png" alt="Login screen" width="420"> | <img src="screenshots/MainMenu.png" alt="Main menu" width="420"> |

### Data Management

| Citizens: add, save, delete, search | Incidents: priority and status |
|---|---|
| <img src="screenshots/Citizens.png" alt="Citizens form" width="420"> | <img src="screenshots/Incidents.png" alt="Incidents form" width="420"> |

**Emergency units and their availability**

<img src="screenshots/EmergencyUnits.png" alt="Emergency units form" width="550">

### Data Entry

| Add citizen | Add dispatch |
|---|---|
| <img src="screenshots/AddCitizen.png" alt="Add citizen form" width="420"> | <img src="screenshots/AddDispatch.png" alt="Add dispatch form" width="420"> |

**Add an emergency report**

<img src="screenshots/AddReport.png" alt="Add report form" width="550">

### Reports

**Incident log, grouped by Active and Resolved**

<img src="screenshots/Reports/IncidentLog.png" alt="Incident log report" width="900">

**Response time per emergency type (minutes from incident time to unit arrival)**

<img src="screenshots/Reports/ResponseTime.png" alt="Response time report" width="900">

## Project Structure

```text
Smart-City-Emergency-Response-System/
├── README.md
├── Database4.accdb
└── screenshots/
    ├── ERD.png
    ├── Login.png
    ├── MainMenu.png
    ├── Citizens.png
    ├── Incidents.png
    ├── EmergencyUnits.png
    ├── AddCitizen.png
    ├── AddDispatch.png
    ├── AddReport.png
    └── Reports/
        ├── IncidentLog.png
        └── ResponseTime.png
```

## Installation and Setup

**Requirements:** Windows with a version of Microsoft Access that opens `.accdb` files (Access 2007 or later format).

1. Clone or download this repository.
2. If Windows blocks the file, open its **Properties** and select **Unblock**.
3. Open `Database4.accdb` in Microsoft Access.
4. Select **Enable Content** so macros and VBA can run.

## How to Use

1. The login form opens at startup. Demo accounts are stored in the `Users` table.
2. Hold **Shift** while opening the file to skip the startup form and view database objects.
3. Use the main menu to manage records, add reports and dispatches, or open reports.
4. Run select, update, delete and aggregate queries from the Navigation Pane.

## Known Limitations

This is an educational project and is **not suitable for real emergency operations**.

- Passwords are stored as plain text.
- The login query is built by joining user input into a string, which makes it vulnerable to SQL injection.
- There are no user roles or permissions.
- Unit availability is not updated automatically after a dispatch.
- The data-entry forms are bound to their tables, so editing a displayed record can change existing data.

## Future Improvements

*None of the following is implemented yet.*

- Parameterized login query and hashed passwords
- Role-based permissions
- Automatic unit status updates
- Map view using the stored coordinates
- A resolution entry form and menu buttons for queries

## Contributors

Not specified in the project materials.

## License

No license is specified.
