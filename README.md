# SeatSync

Detects Microsoft 365 license shortfalls via Microsoft Graph and automates seat increases through the Arrow xSP API.

## The problem
With group-based licensing, users are added to a licensed group, but if every purchased seat is already
assigned, the new user silently ends up without a license. SeatSync finds those gaps and can top up
seats with the distributor automatically.

## Features
- List users, licensed groups, and subscribed SKUs via Microsoft Graph (app-only auth)
- Detect licenses that are fully assigned while licensed groups need more seats
- Translate license GUIDs into readable product names
- Look up the tenant's customer record and licenses in Arrow xSP
- Increase seat counts (dry-run by default, with typed confirmation)

## Tech stack
Python 3.10+ · Microsoft Graph SDK · Azure Identity · Arrow xSP REST API

## Setup
1. In Entra ID, register an app and add these **application** permissions:
   `User.Read.All`, `Group.Read.All`, `Organization.Read.All`. Grant admin consent.
2. Create a client secret for the app.
3. Install dependencies: pip install -r requirements.txt
4. 4. Copy `config.example.cfg` to `config.cfg` and fill in your values.
5. Run: python main.py

## Configuration
| Setting | Description |
|---|---|
| `groupFilter` | Only check groups whose name contains this text. Leave empty for all licensed groups. |
| `dryRun` | `true` shows what would be purchased without changing anything. |

## License data
`msft_guid.csv` maps license GUIDs to product names, based on Microsoft's published
"Product names and service plan identifiers for licensing" reference.

## Security
Never commit `config.cfg`. It is excluded by `.gitignore`.
