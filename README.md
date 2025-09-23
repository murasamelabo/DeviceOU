# DeviceOU - Entra ID Device Hierarchical Management Application

This application is a Single Page Application (SPA) for managing Entra ID (Azure AD) devices in a hierarchical structure similar to Active Directory Organizational Units (OUs).

## Features

- Sign-in with Entra ID authentication (MSAL)
- Automatic initialization: creates directory extension and root group if missing
- Hierarchical management of OU-like device/user groups
- Create / delete OUs (with safety checks)
- Manage dynamic device grouping using Microsoft Graph API and custom property `ouPath`
- Assign / unassign (simulated) Intune device configurations to OUs
- Delegated administration via Administrative Unit & role assignments
- CSV import & bulk assignment of devices

## Tech Stack

- React
- TypeScript
- Microsoft Authentication Library (MSAL)
- Microsoft Graph API

## Prerequisites

- Node.js & npm
- Entra ID (Azure AD) tenant
- Registered application with required delegated permissions

## Setup

1. Clone this repository
2. Install dependencies:
   ```bash
   npm install
   ```
3. Configure your app registration in `src/config/authConfig.ts` (clientId, tenant info)
4. Start the development server:
   ```bash
   npm start
   ```

## Azure App Registration (Portal) Steps

1. Sign in to the [Azure Portal](https://portal.azure.com)
2. Azure Active Directory → App registrations → New registration
3. Enter an application name and select supported account types
4. Set Redirect URI (e.g. `http://localhost:3000`)
5. Under API Permissions add:
   - `User.Read`
   - `Group.ReadWrite.All`
   - `Directory.ReadWrite.All`
6. Copy the Application (client) ID into `src/config/authConfig.ts`

## Usage

1. Sign in with your Entra ID account
2. On first run, initialize to create the directory extension and root OU group
3. Manage organizational hierarchy in the left tree:
   - Click OU to expand/collapse
   - Right‑click for context menu (Create/Delete OU, Apply Policy, Delegation)
4. View and manage devices / users / policies for the selected OU in the main panel

## Architecture Overview

- Directory extension property: `ouPath` (string)
- Root group naming convention: `D_OU=OrgRoot`
- OU path format: `TID=<TenantID>,D_OU=OrgRoot,D_OU=Sub1,...`
- Dynamic / filtered grouping uses `ouPath` value for hierarchy logic

## Development Notes

- All Graph access centralized in `GraphService`
- State managed in `App.tsx` with separate trees for device and user OUs
- Alerts and console messages are in English; future enhancement: add i18n layer

## Roadmap Ideas

- Replace window alerts with toast notification system
- Add retry & throttling awareness for Graph errors
- Introduce localization (i18n) framework (e.g. react-intl or i18next)
- Add automated tests for OU path parsing & tree building

## License

Currently internal use; add a LICENSE file if distributing publicly.

