# SPFx Intranet Homepage

A modular, personal productivity intranet homepage built on the **SharePoint Framework (SPFx)**, designed to help employees quickly access common tools, tasks, and information from a single homepage.

This project was built as a hands-on learning exercise and portfolio piece, demonstrating real-world SPFx development patterns used in enterprise intranet solutions.

## Features

- **Quick Access** — Configurable tile grid (icons + labels + links) pulled live from a SharePoint list, so tiles can be added/edited without touching code.
- **My Tasks** — Displays a user's tasks (title, due date, priority) from a SharePoint list, with color-coded priority badges.
- Both web parts are **independently deployable** and **configurable via the property pane** — the underlying SharePoint list name can be changed per deployment without code changes, making them reusable across different sites/clients.

## Tech Stack

- **SharePoint Framework (SPFx)** 1.23
- **React** 17
- **TypeScript**
- **Fluent UI React** (icons and design system)
- **PnPjs** (SharePoint REST API data access)
- **SCSS Modules** for scoped component styling

## Architecture

Rather than a single monolithic web part, this project uses a **modular architecture** — each feature (Quick Access, My Tasks, and future additions like Alerts/Events/News) is built as its own standalone SPFx web part. This mirrors how real enterprise intranets are built and makes each piece independently demoable, testable, and reusable.


## Setup & Local Development

### Prerequisites
- Node.js (version compatible with SPFx — check [SPFx compatibility docs](https://aka.ms/spfx-compatibility))
- A Microsoft 365 tenant (a free [Microsoft 365 Developer sandbox](https://developer.microsoft.com/microsoft-365/dev-program) works well)

### Install dependencies
```bash
npm install
```

### Create required SharePoint lists

**QuickAccessTiles** list with columns:
| Column | Type |
|---|---|
| Title | Single line of text |
| IconName | Single line of text (Fluent UI icon name) |
| LinkUrl | Single line of text |

**MyTasks** list with columns:
| Column | Type |
|---|---|
| Title | Single line of text |
| DueDate | Date |
| Priority | Choice (High / Medium / Low) |

### Run locally
```bash
npm run start
```
This launches the SharePoint Workbench connected to your tenant, where both web parts can be added and configured.

## Configuration

Each web part exposes a **SharePoint List Name** setting in its property pane, allowing the underlying data source to be changed without modifying code — useful for reusing these web parts across multiple sites or client environments.

## Roadmap

- [ ] Important Alerts web part
- [ ] Upcoming Events web part (Microsoft Graph / Outlook calendar integration)
- [ ] News & Updates web part
- [ ] Package and deploy as a `.sppkg` solution to a SharePoint App Catalog

## Screenshots

### Quick Access
![Quick Access web part](docs/screenshots/quick-access.png)

### My Tasks
![My Tasks web part](docs/screenshots/my-tasks.png)

## Author

Ashutosh Tiwari