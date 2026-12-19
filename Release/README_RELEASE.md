# BuildX Petrol Pump Bill Management Software — Release v2.4.2

- **Station:** M/S. SARKER BROTHERS FILLING STATION (Kalikapur, Chowrasta, Patuakhali Sadar - 8600)
- **Released:** 2026-12-19
- **Release File:** `Sarker_Brothers_Auto_Bill_System_v2.4.2_RELEASE.xlsm`
- **SHA-256:** `87e1f21df5fcb597d38eee87e8239f8030569d2cb7f8e84e87116472e9fb474d`
- **Support:** Md. Sohel Rana | WhatsApp: `01711-370852` | Email: `buildxengineeringltd@gmail.com`

## Fresh Installation
1. Copy `Sarker_Brothers_Auto_Bill_System_v2.4.2_RELEASE.xlsm` into a dedicated local folder (e.g., `D:\BuildX_Billing\`).
2. Enable Macros when Excel opens and sign in with default Admin (`buildx` / `123456` — change password in `Users` right away).
3. The Update Manifest URL (`Settings!C27`) is pre-configured & locked by BuildX to `https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/latest.json`.

## Data-Safe Upgrade from an Earlier Version
1. Open your existing workbook and click `Settings -> Backup Now` (or `Check Update -> Backup & Download Update`, which saves the new release inside `Updates\` and generates `Updates\Update_Runner.vbs`).
2. Open the new `v2.4.2` workbook from `Updates\` and log in as `Admin` or `Manager`.
3. Open `Settings -> Import Old Data` (runs `ImportDataFromPreviousVersion`), select your previous `.xlsm` file, and confirm — all historical bills, line items, customers & Opening B/F, products, vehicles, payment receipts, daily sales, owner accounts, users, and audit logs transfer safely without overwriting formulas or VBA.
