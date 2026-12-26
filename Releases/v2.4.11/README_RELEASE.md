# BuildX Pump Manager — Release v2.4.11

> **The Smarter Way to Manage Your Fuel Business.**  
> *Complete Filling Station Management.*

- **Station / Business:** M/S. SARKER BROTHERS FILLING STATION (Kalikapur, Chowrasta, Patuakhali Sadar - 8600)
- **Released:** 2026-12-25
- **Release File:** `BuildX_Pump_Manager_v2.4.11_RELEASE.xlsm`
- **Primary Workbook Name:** `BuildX_Pump_Manager_FINAL.xlsm` *(legacy name: `Sarker_Brothers_Auto_Bill_System_FINAL.xlsm`)*
- **Sample CSV Templates:** `Release/BuildX_Customer_Import_Sample.csv`, `Release/BuildX_Vehicle_Import_Sample.csv`, `Release/BuildX_Product_Import_Sample.csv`
- **SHA-256:** `02285d46573354cf39d3f5eb45a771347e2ddbbf58f4f26474f1f3768a389bb4`
- **Support & Developer:** MD. SOHEL RANA | BuildX | `pump.buildx.bd` | WhatsApp: `+8801711370852` | Email: `buildxengineeringltd@gmail.com`

## Fresh Installation
1. Copy `BuildX_Pump_Manager_v2.4.11_RELEASE.xlsm` into a dedicated local folder (e.g., `D:\BuildX_Billing\`).
2. Enable Macros when Excel opens and sign in with default Admin (`buildx` / `123456` — change password in `Users` right away).
3. The Update Manifest URL (`Settings!F27`) is pre-configured & locked by BuildX to `https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/latest.json`.

## Data-Safe Upgrade from an Earlier Version
1. Open your existing workbook (including legacy `Sarker_Brothers_Auto_Bill_System_*.xlsm`) and click `Settings -> Backup Now` (or `Check Update -> Backup & Download Update`, which saves the new release inside `Updates\` and generates `Updates\Update_Runner.vbs`).
2. Open `BuildX_Pump_Manager_v2.4.11_RELEASE.xlsm` from `Updates\` and log in as `Admin` or `Manager`.
3. Open `Settings -> Import Old Data` (runs `ImportDataFromPreviousVersion`), select your previous `.xlsm` file, and confirm — all historical bills, line items, customers & Opening B/F, products, vehicles, payment receipts, daily sales, owner accounts, users, and audit logs transfer safely without overwriting formulas or VBA.
