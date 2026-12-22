"""Automates conversion of Sarker_Brothers_Auto_Bill_System_v1.xlsx into
BuildX_Pump_Manager_FINAL.xlsm via Excel COM (win32com.client),
applying:
- Unified Navigation Architecture (Persistent Frozen Left Sidebar A:C + Slim Top Header Row 1 across ALL 20 sheets)
- Hidden Bottom Excel Sheet Tabs (App Mode) + ToggleSheetTabs() admin helper
- +2 row shift and +3 left sidebar column shift across all non-dashboard sheets
- BuildX Soft Neumorphic 3D Light-Theme UI (#FF5507 active accents, #0F172A sidebar rail, #E8EEF5 porcelain surfaces)
- 100% Pure Monochrome Print areas (strictly D.. columns, excluding A:C sidebar and Rows 1:2 top header)
- Enterprise Security (Login, Access Matrix, Audit Log, Developer Profile & Software Footer)
"""

from __future__ import annotations

import getpass
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Optional

import openpyxl
import pythoncom
import win32com.client
from PIL import Image


# ---------------------------------------------------------------------------
# Version & Brand Control Metadata
# ---------------------------------------------------------------------------
SOFTWARE_NAME = "BuildX Pump Manager"
SOFTWARE_TAGLINE = "The Smarter Way to Manage Your Fuel Business."
SOFTWARE_SUBTITLE = "Complete Filling Station Management."
APP_VERSION = "v2.4.7"
RELEASE_DATE = "2026-12-22"
BUILD_CHANNEL = "Production / Neumorphic 3D"
VERSION_HISTORY = (
    ("v2.4.7", "2026-12-22", "Added transparent Less / Discount row inside Credit Memo summary block (auto-hides on Print/PDF when 0.00), Gross Total (Col R) - Less Amt (Col Q) = Net Grand Total (Col K) reconciliation in 06_Bill_Register, Dashboard Gross/Discount display, and new 19_Discount_Ledger sheet with month-wise summary & click-to-drilldown customer breakdown."),
    ("v2.4.6", "2026-12-21", "Locked Customer-wise Auto VAT% & IT% on Credit Memo, added 1-click 'Add VAT & IT' toggle/re-apply button beside VAT row, and added non-print Target-Selectable Discount/Less control (Subtotal | VAT | IT | Grand Total) synced with 06_Bill_Register & Audit Log."),
    ("v2.4.5", "2026-12-20", "BuildX Pump Manager v2.4.5 brand release naming (BuildX_Pump_Manager_FINAL.xlsm, BuildX_Pump_Manager_v2.4.5_RELEASE.xlsm, BuildX_Customer/Vehicle_Import_Sample.csv), login logo branding, Auto-Save & 30-file rolling AutoBackup, and zero-demo release export."),
    ("v2.4.4", "2026-12-19", "Locked Billing Details (Customer ID, Memo No., Bill Date/Month), dynamic Customer Vehicle dropdown + Credit Memo Add Vehicle button, uniform Totals/IT% borders, and centralized Business Setup (Dealer Line & Trade License) synced to all headers."),
    ("v2.4.3", "2026-12-19", "Added 1-click Sample CSV template downloaders & sheet buttons on Customer Master (DownloadCustomerSampleTemplate) and Vehicle Master (DownloadVehicleSampleTemplate) with GitHub raw download + offline fallback."),
    ("v2.4.2", "2026-12-19", "Final Enterprise Release: Standardized 4-tier monochrome headers & italic footer, frmUpdateCenter + latest.json downloader/Update_Runner.vbs, ImportDataFromPreviousVersion, ImportCustomersAndVehicles, Jr. Manager & Cashier RBAC, Car-Wise Topsheet & Smart Line Editor."),
    ("v2.4.1", "18-Dec-2026", "Standardized 4-tier corporate print header across Credit Memo, Topsheet, Ledger, Due & Daily Summary reports; fixed Row 5/6 height clipping, BIN wrapping, symmetrical logo frames & Topsheet spacer rows."),
    ("v2.4.0", "18-Dec-2026", "Added Smart Credit Memo Item Editor (frmMemoItemEdit w/ live product search, edit/add/insert/delete-shift-up/move up & down, row double-click & non-print Line Editor buttons + Audit Log)."),
    ("v2.3.9", "18-Dec-2026", "Redesigned 03_Credit_Memo into 2050-ready modern enterprise monochrome layout (crisp header vertical divider, equal-height BILL TO/DETAILS cards w/ auto-wrap Vehicle No., unified Totals & Words block, bank & footer polish)."),
    ("v2.3.8", "18-Dec-2026", "Standardized strict 4-tier print header (Name -> Address -> Contact -> Report Title) synced to active Owner Account across Credit Memo, Topsheet, Ledger, Due Report & Daily Entry Report."),
    ("v2.3.7", "18-Dec-2026", "Standardized 2-tier print header on 18_Daily_Summary_Report/04_Topsheet/12_Customer_Ledger, widened Report Date to F7 (fixes ### & label clip)."),
    ("v2.3.6", "18-Dec-2026", "Tuned 18_Daily_Summary_Report for compact D4 Portrait (6-7 active products on 1 page, 19pt/22pt/28pt/30pt heights, PrintTitleRows & CZ col reset)."),
    ("v2.3.5", "18-Dec-2026", "Filtered 18_Daily_Summary_Report dynamically to only active-entry products (Qty > 0) for selected date with tight PrintArea & 4-signer alignment."),
    ("v2.3.4", "17-Dec-2026", "Added Customer-Wise Daily Entry Report (18_Daily_Summary_Report) with dynamic product columns & 4-signer Owner Review block."),
    ("v2.3.3", "17-Dec-2026", "Added Universal Date Picker (frmDatePicker), Credit Memo Customer Search (frmCustomerSearch) & Same-Month Bill Choice (New vs Add to Existing)."),
    ("v2.3.2", "17-Dec-2026", "Updated 13_Due_Report (Remaining Due, Total Due, IT Deduction, Running Month filter), Payment IT Deduction & instant Click-to-Ledger."),
    ("v2.3.1", "17-Dec-2026", "Fixed 17_Daily_Sales_Log Bill Month formula (@/text bug), widened cols & normalized month/year/blank-status filter."),
    ("v2.3.0", "17-Dec-2026", "Popup Daily Sales Entry Form (frmDailySaleEntry) with live 2-char prefix-first Customer Name search."),
    ("v2.2.9", "17-Dec-2026", "Print Preview w/ usable Ribbon/Print Dialog (xlDialogPrint) & Daily Sales auto-switch to Monthly Credit Memo."),
    ("v2.2.8", "17-Dec-2026", "Print Preview Workflow (PrintCreditMemo & PrintTopsheetPreview open PrintPreview first with clean monochrome styling)."),
    ("v2.2.7", "17-Dec-2026", "Standalone .exe-like Menu-Free App Mode (Ribbon/StatusBar/FullScreen hidden on open, restored cleanly on close)."),
    ("v2.2.6", "17-Dec-2026", "Business Owner Multi-Account Profiles on Settings & Credit Memo selector (frmSelectOwnerAccount), clean customer lookups."),
    ("v2.2.5", "17-Dec-2026", "Update Checker & Backup-First Update Workflow (CheckForAppUpdate via version.json URL/path)."),
    ("v2.2.4", "17-Dec-2026", "Safe Data Migration Tool (MigrateFromOldWorkbook) to import historical records from older workbooks safely."),
    ("v2.2.3", "17-Dec-2026", "Zero-exposure secure Startup (hidden window before login), Welcome Banner & Remember User ID on frmLogin."),
    ("v2.2.2", "17-Dec-2026", "Multi-Account Preview & Selector (frmSelectAccount) on 03_Credit_Memo + Developer email in profile & footer."),
    ("v2.2.1", "17-Dec-2026", "Prominent Topbar 3D BACKUP button across all sheets + Local & Optional Google Drive Sync Folder backup."),
    ("v2.2.0", "17-Dec-2026", "Added Day-Wise Sales Entry Log (17_Daily_Sales_Log), Add/Modify workflow & Month-End Auto Monthly Bill Generator."),
    ("v2.1.0", "17-Dec-2026", "Automatic Pre-Update Backups (Backups\\), Backup Now button, Version Control & visible app version badges."),
    ("v2.0.0", "16-Dec-2026", "Enterprise Security (buildx/123456), tblAccessMatrix, 15_Audit_Log, 16_Developer_Info & Soft Neumorphic 3D UI."),
    ("v1.5.0", "16-Dec-2026", "Customer Accounting (Opening B/F, 11_Payment_Register, 12_Customer_Ledger, 13_Due_Report) & Settings Dual-Logo Manager."),
    ("v1.0.0", "16-Dec-2026", "Automated Credit Memo, SpellTaka, Dynamic Matrix Topsheet, 15-Year Bill Explorer & Vehicle Registry."),
)


# ---------------------------------------------------------------------------
# Official BuildX Engineering Ltd. Design Tokens
# ---------------------------------------------------------------------------
BUILDX_ORANGE = "#FF5507"
BUILDX_ORANGE_DARK = "#E04800"
BUILDX_ORANGE_SOFT = "#FFF3EC"
BUILDX_ORANGE_BORDER = "#FFD3BC"

DEEP_SLATE = "#0F172A"
SLATE_800 = "#1E293B"
SLATE_700 = "#334155"
MUTED_SLATE = "#64748B"
MUTED_LIGHT = "#94A3B8"

PEARL_SLATE = "#E8EEF5"
COOL_SLATE = "#DCE4EE"
BORDER_SLATE = "#CBD5E1"
CARD_BORDER = "#D8E2EE"
CANVAS_BG = "#E8EEF5"
BTN_INACTIVE_BG = "#F8FAFC"
PURE_WHITE = "#FFFFFF"
PURE_BLACK = "#000000"
BORDER_HAIRLINE = "#D8E2EE"
INPUT_YELLOW = "#FEF9C3"
INPUT_YELLOW_BORDER = "#D4C98A"


def resolve_sheet_pass() -> str:
    """Resolve non-empty worksheet protection password from BUILDX_SHEET_PASS (or interactive prompt)."""
    val = os.environ.get("BUILDX_SHEET_PASS", "").strip()
    if val:
        return val
    if sys.stdin is not None and sys.stdin.isatty():
        try:
            entered = getpass.getpass("Enter BUILDX_SHEET_PASS (worksheet protection password): ").strip()
            if entered:
                return entered
        except Exception:
            pass
    raise RuntimeError(
        "BUILDX_SHEET_PASS environment variable is not set or empty. "
        "Set BUILDX_SHEET_PASS to a non-empty worksheet protection password before building FINAL/RELEASE."
    )


def encode_vba_xor_codes(secret: str) -> str:
    """Encode sheet protection secret as obfuscated numeric codes for VBA ChrW reconstruction."""
    if not secret:
        raise ValueError("Worksheet protection password cannot be empty.")
    return ", ".join(str((ord(ch) ^ 91) + ((i % 7) * 3)) for i, ch in enumerate(secret))

PRINT_GRAY_700 = "#374151"
PRINT_GRAY_600 = "#4B5563"
PRINT_BORDER_400 = "#9CA3AF"
PRINT_BORDER_300 = "#D1D5DB"
PRINT_BORDER_200 = "#E5E7EB"

SOFT_BLUE = "#2563EB"
CHART_BLUE = "#3B82F6"

EMERALD_TEXT = "#059669"
EMERALD_DARK = "#047857"
EMERALD_BG = "#ECFDF5"

CRIMSON_TEXT = "#DC2626"
CRIMSON_BG = "#FEF2F2"

AMBER_TEXT = "#EA580C"
AMBER_BG = "#FFF7ED"

ROW_SHIFT = 2

NON_DASHBOARD_SHEETS = (
    "01_ReadMe_Setup",
    "03_Credit_Memo",
    "04_Topsheet",
    "05_Bill_Explorer",
    "06_Bill_Register",
    "07_Bill_Items_DB",
    "08_Customer_Master",
    "09_Product_Master",
)

TOP_NAV_SHEETS = NON_DASHBOARD_SHEETS + (
    "10_Vehicle_Master",
    "11_Payment_Register",
    "12_Customer_Ledger",
    "13_Due_Report",
    "Settings",
    "14_User_Admin",
    "15_Audit_Log",
    "16_Developer_Info",
    "17_Daily_Sales_Log",
    "18_Daily_Summary_Report",
    "19_Discount_Ledger",
)


def encode_pass(raw_pass: str) -> str:
    """Deterministic password encoder matching VBA modSecurity.EncodePass."""
    salt = "BX2026"
    h = 5381
    out_hex = []
    for i, ch_str in enumerate(raw_pass, start=1):
        ch = ord(ch_str)
        h = ((h % 65521) * 131 + ch * 17 + i * 31) % 2147483
        salt_ch = ord(salt[(i - 1) % len(salt)])
        byte_val = ((ch ^ salt_ch) + (i * 13)) & 0xFF
        out_hex.append(f"{byte_val:02X}")
    return f"CA1${h:08X}${''.join(out_hex)}"


def bgr(hex_str: str) -> int:
    """Convert #RRGGBB hex string to Excel COM BGR integer (R + G*256 + B*65536)."""
    cleaned = hex_str.lstrip("#")
    r = int(cleaned[0:2], 16)
    g = int(cleaned[2:4], 16)
    b = int(cleaned[4:6], 16)
    return r + (g << 8) + (b << 16)


# ---------------------------------------------------------------------------
# VBA Modules (All row references shifted +2 on non-dashboard sheets)
# ---------------------------------------------------------------------------
MOD_AUTO_BILL_VBA = r'''Option Explicit

Public gIsLoadingBill As Boolean
Public gPickedDate As Variant
Public gDateConfirmed As Boolean
Public gSameMonthMemoList As Variant
Public gSameMonthCustLabel As String
Public gSameMonthLabel As String
Public gSameMonthAction As String
Public gSameMonthSelectedMemo As String
Public gMemoEditTargetRow As Long

Public Sub SaveOrUpdateBill()
    On Error GoTo ErrHandler

    Dim wsMemo As Worksheet
    Dim wsReg As Worksheet
    Dim wsItems As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsItems = ThisWorkbook.Worksheets("07_Bill_Items_DB")

    Dim custIdVal As Variant
    Dim custNameCheck As String
    Dim memoNo As String
    Dim billDateVal As Variant
    Dim billDate As Date
    Dim billMonth As String
    Dim vehicleNo As String
    Dim totalIndent As Double
    Dim vatPct As Double
    Dim itPct As Double
    Dim discAmt As Double

    custIdVal = wsMemo.Range("M11").Value
    custNameCheck = Trim(CStr(wsMemo.Range("F12").Value & ""))
    memoNo = Trim(CStr(wsMemo.Range("M12").Value & ""))
    billDateVal = wsMemo.Range("M13").Value
    vehicleNo = Trim(CStr(wsMemo.Range("M15").Value & ""))

    If Trim(CStr(custIdVal & "")) = "" Then
        MsgBox "Please enter or select a Customer ID in cell M11.", vbExclamation, "Validation Error"
        wsMemo.Activate
        wsMemo.Range("M11").Select
        Exit Sub
    End If

    If custNameCheck = "" Or StrComp(custNameCheck, "Not Found", vbTextCompare) = 0 Then
        MsgBox "Customer ID '" & CStr(custIdVal) & "' was not found in 08_Customer_Master.", vbExclamation, "Invalid Customer ID"
        wsMemo.Activate
        wsMemo.Range("M11").Select
        Exit Sub
    End If

    If memoNo = "" Then
        MsgBox "Please enter a Memo No. in cell M12.", vbExclamation, "Validation Error"
        wsMemo.Activate
        wsMemo.Range("M12").Select
        Exit Sub
    End If

    If IsEmpty(billDateVal) Or Not IsDate(billDateVal) Then
        MsgBox "Please enter a valid Bill Date in cell M13.", vbExclamation, "Validation Error"
        wsMemo.Activate
        wsMemo.Range("M13").Select
        Exit Sub
    End If

    billDate = CDate(billDateVal)
    billMonth = Format(billDate, "mmmm yyyy")

    If IsNumeric(wsMemo.Range("F35").Value) And Trim(CStr(wsMemo.Range("F35").Value & "")) <> "" Then
        totalIndent = CDbl(wsMemo.Range("F35").Value)
    Else
        totalIndent = 0
    End If

    If IsNumeric(wsMemo.Range("L36").Value) And Trim(CStr(wsMemo.Range("L36").Value & "")) <> "" Then
        vatPct = CDbl(wsMemo.Range("L36").Value)
    Else
        vatPct = 0
    End If

    If IsNumeric(wsMemo.Range("L37").Value) And Trim(CStr(wsMemo.Range("L37").Value & "")) <> "" Then
        itPct = CDbl(wsMemo.Range("L37").Value)
    Else
        itPct = 0
    End If

    If vatPct < 0# Or vatPct > 0.5# Then
        MsgBox "VAT % (" & Format(vatPct, "0.0%") & ") must be between 0.0% and 50.0% (0.00 to 0.50)." & vbCrLf & _
               "Tip: Type '5%' or '0.05' for 5% (do not enter 5 without %).", vbExclamation, "Invalid VAT %"
        wsMemo.Activate
        wsMemo.Range("L36").Select
        Exit Sub
    End If

    If itPct < 0# Or itPct > 0.5# Then
        MsgBox "IT % (" & Format(itPct, "0.0%") & ") must be between 0.0% and 50.0% (0.00 to 0.50)." & vbCrLf & _
               "Tip: Type '1%' or '0.01' for 1% (do not enter 1 without %).", vbExclamation, "Invalid IT %"
        wsMemo.Activate
        wsMemo.Range("L37").Select
        Exit Sub
    End If

    If Trim(CStr(wsMemo.Range("R43").Value & "")) = "" Then
        discAmt = 0#
    ElseIf IsNumeric(wsMemo.Range("R43").Value) Then
        discAmt = Round(CDbl(wsMemo.Range("R43").Value), 2)
    Else
        MsgBox "Discount / Less Amount in R43 must be numeric (>= 0).", vbExclamation, "Invalid Discount"
        wsMemo.Activate
        wsMemo.Range("R43").Select
        Exit Sub
    End If
    If discAmt < 0# Then
        MsgBox "Discount / Less Amount cannot be negative.", vbExclamation, "Invalid Discount"
        wsMemo.Activate
        wsMemo.Range("R43").Select
        Exit Sub
    End If

    ' Verify Customer Status in 08_Customer_Master (block Inactive customers)
    Dim wsCustChk As Worksheet, tblCustChk As ListObject
    Set wsCustChk = ThisWorkbook.Worksheets("08_Customer_Master")
    Set tblCustChk = wsCustChk.ListObjects("tblCustomers")
    Dim custFoundInMaster As Boolean, custStatusStr As String
    custFoundInMaster = False
    custStatusStr = "Active"
    If Not tblCustChk.DataBodyRange Is Nothing Then
        Dim rcChk As Long
        For rcChk = 1 To tblCustChk.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tblCustChk.DataBodyRange.Cells(rcChk, 1).Value & "")), Trim(CStr(custIdVal & "")), vbTextCompare) = 0 Then
                custFoundInMaster = True
                custStatusStr = Trim(CStr(tblCustChk.DataBodyRange.Cells(rcChk, 6).Value & ""))
                Exit For
            End If
        Next rcChk
    End If
    If Not custFoundInMaster Then
        MsgBox "Customer ID '" & CStr(custIdVal) & "' was not found in 08_Customer_Master.", vbExclamation, "Invalid Customer ID"
        wsMemo.Activate
        wsMemo.Range("M11").Select
        Exit Sub
    End If
    If StrComp(custStatusStr, "Inactive", vbTextCompare) = 0 Then
        MsgBox "Customer '" & custNameCheck & "' (ID: " & CStr(custIdVal) & ") is INACTIVE in 08_Customer_Master. Billing is blocked.", vbExclamation, "Inactive Customer"
        wsMemo.Activate
        wsMemo.Range("M11").Select
        Exit Sub
    End If

    ' Quick lookahead for existing Memo No. so historical bill edits do not choke on archived/inactive products
    Dim dictOldMemoProds As Object
    Set dictOldMemoProds = CreateObject("Scripting.Dictionary")
    dictOldMemoProds.CompareMode = 1
    Dim chkLastRegLook As Long, rLook As Long, existingBillFoundLook As Boolean
    existingBillFoundLook = False
    chkLastRegLook = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    For rLook = 7 To chkLastRegLook
        If StrComp(Trim(CStr(wsReg.Cells(rLook, "D").Value & "")), memoNo, vbTextCompare) = 0 Then
            existingBillFoundLook = True
            Exit For
        End If
    Next rLook
    If existingBillFoundLook Then
        Dim lastOldItmLook As Long, riLook As Long
        lastOldItmLook = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row
        For riLook = 7 To lastOldItmLook
            If StrComp(Trim(CStr(wsItems.Cells(riLook, "E").Value & "")), memoNo, vbTextCompare) = 0 Then
                Dim oldPNameLook As String
                oldPNameLook = Trim(CStr(wsItems.Cells(riLook, "G").Value & ""))
                If oldPNameLook <> "" Then dictOldMemoProds(oldPNameLook) = True
            End If
        Next riLook
    End If

    ' Index 09_Product_Master statuses for inactive/unknown/zero-rate guards
    Dim dictProdStat As Object
    Set dictProdStat = CreateObject("Scripting.Dictionary")
    dictProdStat.CompareMode = 1
    Dim tblProdChk As ListObject
    Set tblProdChk = ThisWorkbook.Worksheets("09_Product_Master").ListObjects("tblProducts")
    If Not tblProdChk.DataBodyRange Is Nothing Then
        Dim rpChk As Long, pNmChk As String, pStChk As String
        For rpChk = 1 To tblProdChk.DataBodyRange.Rows.Count
            pNmChk = Trim(CStr(tblProdChk.DataBodyRange.Cells(rpChk, 2).Value & ""))
            pStChk = Trim(CStr(tblProdChk.DataBodyRange.Cells(rpChk, 6).Value & ""))
            If pNmChk <> "" Then dictProdStat(pNmChk) = pStChk
        Next rpChk
    End If

    Dim r As Long
    Dim itemCount As Long
    Dim prodName As String
    Dim qtyVal As Variant
    Dim priceVal As Variant

    itemCount = 0
    For r = 20 To 34
        prodName = Trim(CStr(wsMemo.Cells(r, "E").Value & ""))
        qtyVal = wsMemo.Cells(r, "K").Value
        priceVal = wsMemo.Cells(r, "L").Value

        If prodName <> "" Then
            If dictProdStat.Exists(prodName) Then
                If StrComp(CStr(dictProdStat(prodName)), "Inactive", vbTextCompare) = 0 Then
                    If Not (existingBillFoundLook And dictOldMemoProds.Exists(prodName)) Then
                        MsgBox "Row " & r & ": Product '" & prodName & "' is marked INACTIVE in 09_Product_Master and cannot be added to new bills.", vbExclamation, "Inactive Product"
                        wsMemo.Activate
                        wsMemo.Cells(r, "E").Select
                        Exit Sub
                    End If
                End If
            End If
            If Not IsNumeric(qtyVal) Or Trim(CStr(qtyVal & "")) = "" Or Val(qtyVal) <= 0 Then
                MsgBox "Row " & r & ": Please enter a valid quantity (> 0) for '" & prodName & "'.", vbExclamation, "Validation Error"
                wsMemo.Activate
                wsMemo.Cells(r, "K").Select
                Exit Sub
            End If
            If Not IsNumeric(priceVal) Or Trim(CStr(priceVal & "")) = "" Or Val(priceVal) < 0 Then
                MsgBox "Row " & r & ": Invalid unit price for '" & prodName & "'.", vbExclamation, "Validation Error"
                wsMemo.Activate
                wsMemo.Cells(r, "L").Select
                Exit Sub
            End If
            If Val(priceVal) <= 0# Then
                If Not dictProdStat.Exists(prodName) Then
                    MsgBox "Row " & r & ": Product '" & prodName & "' is not in 09_Product_Master and has a 0.00 unit rate. Select a valid product or enter an override rate in column M.", vbExclamation, "Unknown Product / Zero Rate"
                    wsMemo.Activate
                    wsMemo.Cells(r, "E").Select
                    Exit Sub
                ElseIf MsgBox("Row " & r & ": Unit Price for '" & prodName & "' is 0.00. Save this line item at zero rate?", vbExclamation + vbYesNo + vbDefaultButton2, "Confirm Zero Rate") <> vbYes Then
                    wsMemo.Activate
                    wsMemo.Cells(r, "P").Select
                    Exit Sub
                End If
            End If
            itemCount = itemCount + 1
        ElseIf Trim(CStr(qtyVal & "")) <> "" Then
            MsgBox "Row " & r & ": Quantity is entered without a Product Name in column B.", vbExclamation, "Validation Error"
            wsMemo.Activate
            wsMemo.Cells(r, "E").Select
            Exit Sub
        End If
    Next r

    If itemCount = 0 Then
        MsgBox "Please add at least one line item (rows 20-34) before saving.", vbExclamation, "No Line Items"
        wsMemo.Activate
        wsMemo.Range("E20").Select
        Exit Sub
    End If

    Dim lastRegRow As Long
    Dim existingRow As Long
    Dim targetRegRow As Long
    Dim isUpdate As Boolean
    Dim statusVal As String
    Dim resp As VbMsgBoxResult

    lastRegRow = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If lastRegRow < 6 Then lastRegRow = 6

    existingRow = 0
    For r = 7 To lastRegRow
        If StrComp(Trim(CStr(wsReg.Cells(r, "D").Value & "")), memoNo, vbTextCompare) = 0 Then
            existingRow = r
            Exit For
        End If
    Next r

    ' Guard against silently losing line items 16+ in 07_Bill_Items_DB (both existing bills and multi-page splits)
    Dim chkLastItm As Long, dbExistingCnt As Long
    chkLastItm = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row
    dbExistingCnt = 0
    If chkLastItm >= 7 Then
        For r = 7 To chkLastItm
            If StrComp(Trim(CStr(wsItems.Cells(r, "E").Value & "")), memoNo, vbTextCompare) = 0 Then
                dbExistingCnt = dbExistingCnt + 1
            End If
        Next r
    End If
    If dbExistingCnt > 15 Then
        MsgBox "Blocked: Memo No. '" & memoNo & "' currently has " & dbExistingCnt & " line items in 07_Bill_Items_DB, while 03_Credit_Memo holds at most 15 rows." & vbCrLf & _
               "Saving from 03_Credit_Memo is blocked so items 16+ are not deleted.", vbCritical, "Line Item Overflow Guard"
        Exit Sub
    End If

    If existingRow > 0 Then
        If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub
        resp = MsgBox("Memo No. '" & memoNo & "' already exists in 06_Bill_Register (Row " & existingRow & ")." & vbCrLf & vbCrLf & _
                      "Do you want to UPDATE (overwrite) the existing bill?", vbQuestion + vbYesNo, "Confirm Update (Edit Mode)")
        If resp <> vbYes Then Exit Sub
        targetRegRow = existingRow
        isUpdate = True
        statusVal = Trim(CStr(wsReg.Cells(targetRegRow, "Q").Value & ""))
        If statusVal = "" Then statusVal = "Saved"
    Else
        If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
        Dim smChoice As String
        smChoice = PromptSameMonthBillChoice(custIdVal, billDate, memoNo)
        If smChoice = "CANCEL" Then Exit Sub
        If smChoice = "MERGE" And Trim(gSameMonthSelectedMemo) <> "" Then
            If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub
            Dim mNames() As String, mDescs() As String, mQtys() As Double, mRates() As Double
            Dim mCnt As Long
            mCnt = 0
            For r = 20 To 34
                prodName = Trim(CStr(wsMemo.Cells(r, "E").Value & ""))
                If prodName <> "" Then
                    mCnt = mCnt + 1
                    ReDim Preserve mNames(1 To mCnt)
                    ReDim Preserve mDescs(1 To mCnt)
                    ReDim Preserve mQtys(1 To mCnt)
                    ReDim Preserve mRates(1 To mCnt)
                    mNames(mCnt) = prodName
                    mDescs(mCnt) = Trim(CStr(wsMemo.Cells(r, "H").Value & ""))
                    mQtys(mCnt) = CDbl(wsMemo.Cells(r, "K").Value)
                    mRates(mCnt) = CDbl(wsMemo.Cells(r, "L").Value)
                End If
            Next r
            Dim dailyRefStr As String
            dailyRefStr = Trim(CStr(wsMemo.Range("R7").Value & ""))
            MergeItemsIntoExistingBill gSameMonthSelectedMemo, mNames, mDescs, mQtys, mRates, mCnt, totalIndent, dailyRefStr, vehicleNo
            Exit Sub
        End If
        targetRegRow = lastRegRow + 1
        If targetRegRow < 7 Then targetRegRow = 7
        isUpdate = False
        statusVal = "Saved"
    End If

    Dim prevScreen As Boolean
    Dim prevCalc As XlCalculation
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim wasProtReg As Boolean
    Dim wasProtItems As Boolean
    wasProtReg = wsReg.ProtectContents
    wasProtItems = wsItems.ProtectContents
    If wasProtReg Then wsReg.Unprotect modSecurity.SHEET_PASS()
    If wasProtItems Then wsItems.Unprotect modSecurity.SHEET_PASS()

    If targetRegRow > 5002 Then
        Dim fCols As Variant
        Dim fc As Variant
        fCols = Array("F", "H", "K", "M", "N", "P", "R", "S", "U")
        For Each fc In fCols
            If Not wsReg.Cells(targetRegRow, CStr(fc)).HasFormula Then
                wsReg.Cells(targetRegRow - 1, CStr(fc)).Copy Destination:=wsReg.Cells(targetRegRow, CStr(fc))
            End If
        Next fc
    End If

    ' Ensure 07_Bill_Items_DB uses plain numeric format on extended rows
    ' Auto-sync non-empty Vehicle No. into 10_Vehicle_Master (tblVehicles)
    If vehicleNo <> "" Then
        SyncVehicleToMaster custIdVal, vehicleNo
    End If

    ' Update non-formula header & Less Amount columns (A, B, D, F, G, I, L, N, Q; Col R stays Gross Total formula)
    wsReg.Cells(targetRegRow, "D").Value = memoNo
    wsReg.Cells(targetRegRow, "E").Value = billDate
    wsReg.Cells(targetRegRow, "G").Value = custIdVal
    wsReg.Cells(targetRegRow, "I").Value = vehicleNo
    wsReg.Cells(targetRegRow, "J").Value = totalIndent
    wsReg.Cells(targetRegRow, "L").Value = vatPct
    wsReg.Cells(targetRegRow, "O").Value = itPct
    wsReg.Cells(targetRegRow, "Q").Value = statusVal
    wsReg.Cells(targetRegRow, "T").NumberFormat = "#,##0.00"
    wsReg.Cells(targetRegRow, "T").HorizontalAlignment = xlRight
    wsReg.Cells(targetRegRow, "T").Value = discAmt

    ' Delete old line items for this Memo No in 07_Bill_Items_DB (Col B, from row 7)
    Dim lastItemRow As Long
    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row
    If lastItemRow >= 7 Then
        For r = lastItemRow To 7 Step -1
            If StrComp(Trim(CStr(wsItems.Cells(r, "E").Value & "")), memoNo, vbTextCompare) = 0 Then
                wsItems.Rows(r).Delete xlShiftUp
            End If
        Next r
    End If

    ' Insert updated/new line items into 07_Bill_Items_DB with plain numeric format
    Dim nextItemRow As Long
    Dim itemSeq As Long

    nextItemRow = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row + 1
    If nextItemRow < 7 Then nextItemRow = 7

    itemSeq = 0
    For r = 20 To 34
        prodName = Trim(CStr(wsMemo.Cells(r, "E").Value & ""))
        If prodName <> "" Then
            itemSeq = itemSeq + 1
            wsItems.Cells(nextItemRow, "D").Value = memoNo & "-" & Format(itemSeq, "00")
            wsItems.Cells(nextItemRow, "E").Value = memoNo
            wsItems.Cells(nextItemRow, "F").Value = wsMemo.Cells(r, "D").Value
            wsItems.Cells(nextItemRow, "G").Value = prodName
            wsItems.Cells(nextItemRow, "H").Value = Trim(CStr(wsMemo.Cells(r, "H").Value & ""))
            wsItems.Cells(nextItemRow, "I").Value = CDbl(wsMemo.Cells(r, "K").Value)
            wsItems.Cells(nextItemRow, "J").Value = CDbl(wsMemo.Cells(r, "L").Value)
            wsItems.Cells(nextItemRow, "K").Formula = "=ROUND(I" & nextItemRow & "*J" & nextItemRow & ",2)"

            wsItems.Cells(nextItemRow, "I").NumberFormat = "#,##0.00"
            wsItems.Cells(nextItemRow, "J").NumberFormat = "#,##0.00"
            wsItems.Cells(nextItemRow, "K").NumberFormat = "#,##0.00"
            wsItems.Cells(nextItemRow, "I").HorizontalAlignment = xlRight
            wsItems.Cells(nextItemRow, "J").HorizontalAlignment = xlRight
            wsItems.Cells(nextItemRow, "K").HorizontalAlignment = xlRight
            wsItems.Cells(nextItemRow, "L").NumberFormat = "@"
            wsItems.Cells(nextItemRow, "L").Value = billMonth

            nextItemRow = nextItemRow + 1
        End If
    Next r

    If wasProtReg Then
        modSecurity.ProtectSheetUIOnly wsReg
    End If
    If wasProtItems Then
        modSecurity.ProtectSheetUIOnly wsItems
    End If

    Dim dailyRefs As String
    dailyRefs = Trim(CStr(wsMemo.Range("R7").Value & ""))
    If dailyRefs <> "" Then
        modDailySales.MarkDailyEntriesBilled dailyRefs
        wsMemo.Range("R7").MergeArea.ClearContents
    End If

    Application.Calculation = prevCalc
    Application.Calculate
    Application.ScreenUpdating = prevScreen

    Dim actionLabel As String, lessAuditTag As String
    actionLabel = IIf(isUpdate, "updated", "saved")
    If discAmt > 0# Then
        lessAuditTag = " | Less:" & Format(discAmt, "#,##0.00")
    Else
        lessAuditTag = ""
    End If
    modSecurity.LogAudit "CreditMemo", IIf(isUpdate, "BILL_UPDATED", "BILL_SAVED"), _
        memoNo & " | Cust:" & CStr(custIdVal) & lessAuditTag & " | Total:" & Format(Val(wsMemo.Range("M39").Value), "#,##0.00")
    SyncMemoDiscountRowVisibility wsMemo
    modBackupVersion.SafeAutoSaveWorkbook
    MsgBox "Bill '" & memoNo & "' " & actionLabel & " successfully!" & vbCrLf & _
           "Line Items: " & itemSeq & vbCrLf & _
           "Grand Total: BDT " & Format(Val(wsMemo.Range("M39").Value), "#,##0.00"), _
           vbInformation, "Sarker Brothers Auto Bill"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsReg Is Nothing And wasProtReg And Not wsReg.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsReg
    End If
    If Not wsItems Is Nothing And wasProtItems And Not wsItems.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsItems
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Error in SaveOrUpdateBill (" & Err.Number & "): " & Err.Description, vbCritical, "Save Error"
End Sub


Public Sub LoadBillByMemo(Optional ByVal targetMemo As String = "")
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub

    Dim wsMemo As Worksheet
    Dim wsReg As Worksheet
    Dim wsItems As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsItems = ThisWorkbook.Worksheets("07_Bill_Items_DB")

    Dim memoNo As String
    memoNo = Trim(targetMemo)
    If memoNo = "" Then
        memoNo = Trim(InputBox("Enter Memo No. to load (e.g., SB-202607-001):", _
                               "Load Bill to Edit", Trim(CStr(wsMemo.Range("M12").Value & ""))))
    End If
    If memoNo = "" Then Exit Sub

    Dim lastRegRow As Long
    Dim regRow As Long
    Dim r As Long

    lastRegRow = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    regRow = 0
    For r = 7 To lastRegRow
        If StrComp(Trim(CStr(wsReg.Cells(r, "D").Value & "")), memoNo, vbTextCompare) = 0 Then
            regRow = r
            Exit For
        End If
    Next r

    If regRow = 0 Then
        MsgBox "Memo No. '" & memoNo & "' was not found in 06_Bill_Register.", vbExclamation, "Bill Not Found"
        Exit Sub
    End If

    Dim prevScreen As Boolean
    Dim prevCalc As XlCalculation
    Dim wasProtMemo As Boolean
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    wasProtMemo = wsMemo.ProtectContents

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    If wasProtMemo Then wsMemo.Unprotect Password:=modSecurity.SHEET_PASS()

    gIsLoadingBill = True
    ClearMemoInputs wsMemo

    wsMemo.Range("M11").Value = wsReg.Cells(regRow, "G").Value
    wsMemo.Range("M12").Value = wsReg.Cells(regRow, "D").Value
    wsMemo.Range("M13").Value = wsReg.Cells(regRow, "E").Value
    wsMemo.Range("M15").Value = wsReg.Cells(regRow, "I").Value
    wsMemo.Range("F35").Value = wsReg.Cells(regRow, "J").Value

    If IsNumeric(wsReg.Cells(regRow, "L").Value) And Trim(CStr(wsReg.Cells(regRow, "L").Value & "")) <> "" Then
        wsMemo.Range("L36").Value = CDbl(wsReg.Cells(regRow, "L").Value)
    Else
        wsMemo.Range("L36").Value = 0
    End If

    If IsNumeric(wsReg.Cells(regRow, "O").Value) And Trim(CStr(wsReg.Cells(regRow, "O").Value & "")) <> "" Then
        wsMemo.Range("L37").Value = CDbl(wsReg.Cells(regRow, "O").Value)
    Else
        wsMemo.Range("L37").Value = 0
    End If

    If IsNumeric(wsReg.Cells(regRow, "T").Value) And Trim(CStr(wsReg.Cells(regRow, "T").Value & "")) <> "" Then
        wsMemo.Range("R43").Value = Round(Application.WorksheetFunction.Max(0, CDbl(wsReg.Cells(regRow, "T").Value)), 2)
    Else
        wsMemo.Range("R43").Value = 0
    End If

    Dim lastItemRow As Long
    Dim memoRow As Long
    Dim savedPrice As Double
    Dim masterPrice As Double
    Dim overflowWarned As Boolean

    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row
    memoRow = 20
    overflowWarned = False

    If lastItemRow >= 7 Then
        For r = 7 To lastItemRow
            If StrComp(Trim(CStr(wsItems.Cells(r, "E").Value & "")), memoNo, vbTextCompare) = 0 Then
                If memoRow > 34 Then
                    overflowWarned = True
                    Exit For
                End If
                wsMemo.Cells(memoRow, "E").Value = wsItems.Cells(r, "G").Value
                wsMemo.Cells(memoRow, "H").Value = wsItems.Cells(r, "H").Value
                wsMemo.Cells(memoRow, "K").Value = wsItems.Cells(r, "I").Value

                wsMemo.Range("Q" & memoRow).Calculate
                masterPrice = Val(wsMemo.Range("Q" & memoRow).Value)
                savedPrice = Val(wsItems.Cells(r, "J").Value)

                If Abs(savedPrice - masterPrice) > 0.0001 Then
                    wsMemo.Cells(memoRow, "P").Value = savedPrice
                Else
                    wsMemo.Cells(memoRow, "P").ClearContents
                End If

                memoRow = memoRow + 1
            End If
        Next r
    End If

    Application.Calculation = prevCalc
    Application.Calculate
    RefreshMemoItemBorders
    SyncMemoVehicleDropdown
    If Trim(CStr(wsMemo.Range("R37").Value & "")) = "" Then
        wsMemo.Range("R37").Value = "ACC-01"
    End If
    RefreshMemoOwnerInspector
    RefreshMemoTaxButtonStyle
    SyncMemoDiscountRowVisibility wsMemo
    gIsLoadingBill = False
    If wasProtMemo Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If

    wsMemo.Activate
    wsMemo.Range("M15").Select
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If
    Application.ScreenUpdating = prevScreen

    If overflowWarned Then
        MsgBox "Loaded '" & memoNo & "', but it has more than 15 line items. Only the first 15 rows are shown on 03_Credit_Memo.", vbExclamation, "Line Item Limit"
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    gIsLoadingBill = False
    If Not wsMemo Is Nothing And wasProtMemo And Not wsMemo.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Error in LoadBillByMemo (" & Err.Number & "): " & Err.Description, vbCritical, "Load Error"
End Sub


Public Sub NewClearBill()
    On Error GoTo ErrHandler

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim prevScreen As Boolean
    Dim wasProtMemo As Boolean
    prevScreen = Application.ScreenUpdating
    wasProtMemo = wsMemo.ProtectContents
    Application.ScreenUpdating = False
    If wasProtMemo Then wsMemo.Unprotect Password:=modSecurity.SHEET_PASS()

    ClearMemoInputs wsMemo

    Application.Calculate
    wsMemo.Range("M12").Value = Trim(CStr(wsMemo.Range("R6").Value & ""))
    wsMemo.Range("M13").Value = Date

    RefreshMemoItemBorders
    SyncMemoVehicleDropdown
    If Trim(CStr(wsMemo.Range("R37").Value & "")) = "" Then
        wsMemo.Range("R37").Value = "ACC-01"
    End If
    RefreshMemoOwnerInspector
    RefreshMemoTaxButtonStyle
    Application.Calculate
    SyncMemoDiscountRowVisibility wsMemo
    If wasProtMemo Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
    wsMemo.Activate
    wsMemo.Range("M15").Select
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsMemo Is Nothing And wasProtMemo And Not wsMemo.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
    Application.ScreenUpdating = True
    MsgBox "Error in NewClearBill (" & Err.Number & "): " & Err.Description, vbCritical, "Clear Bill Error"
End Sub


Public Sub OpenItemEntryBox()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    ThisWorkbook.Worksheets("03_Credit_Memo").Activate
    frmItemEntry.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Item Entry Box (" & Err.Number & "): " & Err.Description, vbCritical, "Item Entry"
End Sub


Public Sub RefreshMemoItemBorders()
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim wasProt As Boolean
    wasProt = modSecurity.UnprotectSheetTemp(ws)

    Dim r As Long
    Dim edge As Variant
    Dim hairColor As Long
    Dim blackColor As Long
    Dim boxColor As Long
    Dim yellowColor As Long

    hairColor = RGB(229, 231, 235)   ' #E5E7EB
    blackColor = RGB(0, 0, 0)        ' #000000
    boxColor = RGB(15, 23, 42)       ' #0F172A solid box & column borders
    yellowColor = RGB(254, 249, 195) ' #FEF9C3 screen-only manual input

    With ws.Range("D20:N34")
        .Interior.Color = RGB(255, 255, 255)
        For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            .Borders(CLng(edge)).LineStyle = xlNone
        Next edge
    End With
    ws.Range("E20:K34").Interior.Color = yellowColor
    ws.Range("P20:P34").Interior.Color = yellowColor

    ' Header row top/bottom + item body outer box A19:K34 (continuous header -> row 34)
    With ws.Range("D19:N19")
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = blackColor
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = blackColor
    End With
    With ws.Range("D19:D34").Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = boxColor
    End With
    With ws.Range("N19:N34").Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = boxColor
    End With

    ' Continuous vertical column borders (CODE | ITEM / PRODUCT | DESCRIPTION | QTY | UNIT PRICE | AMOUNT)
    Dim colDiv As Variant
    For Each colDiv In Array("D", "G", "J", "K", "L")
        With ws.Range(CStr(colDiv) & "19:" & CStr(colDiv) & "34").Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = boxColor
        End With
    Next colDiv

    For r = 20 To 33
        If Trim(CStr(ws.Cells(r, "E").Value & "")) <> "" Then
            With ws.Range("D" & r & ":N" & r).Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = hairColor
            End With
        End If
    Next r

    With ws.Range("D34:N34").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = blackColor
    End With
    AdjustMemoWrapRowHeights ws
    ApplyBrandPrintFooter ws
    modSecurity.RestoreSheetUIOnly ws, wasProt
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not ws Is Nothing Then modSecurity.RestoreSheetUIOnly ws, wasProt
End Sub


Public Sub AdjustMemoWrapRowHeights(Optional ByVal wsMemo As Worksheet = Nothing)
    On Error GoTo ErrHandler
    If wsMemo Is Nothing Then Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim lenCust As Long, lenAddr As Long, lenVeh As Long, lenSubj As Long
    lenCust = Len(Trim(CStr(wsMemo.Range("F12").Value & "")))
    lenAddr = Len(Trim(CStr(wsMemo.Range("F13").Value & "")))
    lenVeh = Len(Trim(CStr(wsMemo.Range("M15").Value & "")))
    lenSubj = Len(Trim(CStr(wsMemo.Range("F17").Value & "")))

    wsMemo.Rows(11).RowHeight = 21.5
    wsMemo.Rows(12).RowHeight = IIf(lenCust > 30, 32.0, 21.5)
    wsMemo.Rows(13).RowHeight = IIf(lenAddr > 32, 32.0, 21.5)
    wsMemo.Rows(14).RowHeight = 21.5
    If lenVeh > 36 Then
        wsMemo.Rows(15).RowHeight = 40.0
    ElseIf lenVeh > 18 Then
        wsMemo.Rows(15).RowHeight = 30.0
    Else
        wsMemo.Rows(15).RowHeight = 21.5
    End If
    wsMemo.Rows(17).RowHeight = IIf(lenSubj > 68, 34.0, 25.0)
ErrHandler:
End Sub


Public Sub AddNewCustomer()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub

    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")

    Dim custName As String
    custName = Trim(CStr(wsCust.Range("F8").Value & ""))
    If custName = "" Then
        MsgBox "Please enter Customer / Organization Name in cell F8 before adding.", vbExclamation, "Validation Error"
        wsCust.Activate
        wsCust.Range("F8").Select
        Exit Sub
    End If

    wsCust.Range("D8").Calculate
    Dim newId As Variant
    Dim desig As String
    Dim addr As String
    Dim phone As String
    Dim statusVal As String

    newId = wsCust.Range("D8").Value
    desig = Trim(CStr(wsCust.Range("E8").Value & ""))
    addr = Trim(CStr(wsCust.Range("G8").Value & ""))
    phone = Trim(CStr(wsCust.Range("H8").Value & ""))
    statusVal = Trim(CStr(wsCust.Range("I8").Value & ""))
    If statusVal = "" Then statusVal = "Active"

    Dim vatDef As Double
    Dim itDef As Double
    Dim bfAmt As Double
    Dim bfDateVal As Variant
    vatDef = IIf(IsNumeric(wsCust.Range("K8").Value) And Trim(CStr(wsCust.Range("K8").Value & "")) <> "", Val(wsCust.Range("K8").Value), 0)
    itDef = IIf(IsNumeric(wsCust.Range("L8").Value) And Trim(CStr(wsCust.Range("L8").Value & "")) <> "", Val(wsCust.Range("L8").Value), 0)
    bfAmt = IIf(IsNumeric(wsCust.Range("M8").Value) And Trim(CStr(wsCust.Range("M8").Value & "")) <> "", Val(wsCust.Range("M8").Value), 0)
    bfDateVal = wsCust.Range("N8").Value

    Dim tbl As ListObject
    Dim newRow As ListRow
    Dim wasProt As Boolean
    wasProt = wsCust.ProtectContents
    If wasProt Then wsCust.Unprotect modSecurity.SHEET_PASS()

    Set tbl = wsCust.ListObjects("tblCustomers")
    If Not tbl.DataBodyRange Is Nothing Then
        If tbl.ListRows.Count = 1 And Trim(CStr(tbl.DataBodyRange.Cells(1, 1).Value & "")) = "" And Trim(CStr(tbl.DataBodyRange.Cells(1, 3).Value & "")) = "" Then
            Set newRow = tbl.ListRows(1)
        Else
            Set newRow = tbl.ListRows.Add
        End If
    Else
        Set newRow = tbl.ListRows.Add
    End If

    newRow.Range.Cells(1, 1).Value = newId
    newRow.Range.Cells(1, 1).NumberFormat = "0"
    newRow.Range.Cells(1, 1).Locked = True
    newRow.Range.Cells(1, 1).FormulaHidden = True
    newRow.Range.Cells(1, 2).Value = desig
    newRow.Range.Cells(1, 3).Value = custName
    newRow.Range.Cells(1, 4).Value = addr
    newRow.Range.Cells(1, 5).Value = phone
    newRow.Range.Cells(1, 6).Value = statusVal
    newRow.Range.Range("B1:F1").Locked = False
    newRow.Range.Range("B1:F1").FormulaHidden = False
    newRow.Range.Range("B1:F1").Interior.Color = RGB(254, 249, 195)

    If Not newRow.Range.Cells(1, 7).HasFormula Then
        newRow.Range.Cells(1, 7).Formula = "=SUMIFS('06_Bill_Register'!$N$7:$N$5002,'06_Bill_Register'!$G$7:$G$5002,D" & newRow.Range.Row & ")"
    End If
    newRow.Range.Cells(1, 7).NumberFormat = "#,##0.00"
    newRow.Range.Cells(1, 7).HorizontalAlignment = xlRight
    newRow.Range.Cells(1, 7).Locked = True
    newRow.Range.Cells(1, 7).FormulaHidden = True

    newRow.Range.Cells(1, 8).Value = vatDef
    newRow.Range.Cells(1, 8).NumberFormat = "0.0%"
    newRow.Range.Cells(1, 8).HorizontalAlignment = xlRight
    newRow.Range.Cells(1, 9).Value = itDef
    newRow.Range.Cells(1, 9).NumberFormat = "0.0%"
    newRow.Range.Cells(1, 9).HorizontalAlignment = xlRight
    newRow.Range.Cells(1, 10).Value = bfAmt
    newRow.Range.Cells(1, 10).NumberFormat = "#,##0.00"
    newRow.Range.Cells(1, 10).HorizontalAlignment = xlRight
    newRow.Range.Cells(1, 11).NumberFormat = "dd-mmm-yyyy"
    newRow.Range.Cells(1, 11).HorizontalAlignment = xlCenter
    If IsDate(bfDateVal) Then
        newRow.Range.Cells(1, 11).Value = CDate(bfDateVal)
    Else
        newRow.Range.Cells(1, 11).Value = ""
    End If
    newRow.Range.Cells(1, 12).NumberFormat = "@"
    newRow.Range.Cells(1, 12).HorizontalAlignment = xlLeft
    newRow.Range.Cells(1, 13).NumberFormat = "@"
    newRow.Range.Cells(1, 13).HorizontalAlignment = xlLeft
    newRow.Range.Range("H1:M1").Locked = False
    newRow.Range.Range("H1:M1").FormulaHidden = False
    newRow.Range.Range("H1:M1").Interior.Color = RGB(254, 249, 195)

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsCust
    End If

    wsCust.Range("E8:H8").ClearContents
    wsCust.Range("K8:L8").Value = 0
    wsCust.Range("M8").Value = 0
    wsCust.Range("N8").ClearContents
    Application.Calculate

    modSecurity.LogAudit "Customers", "CUSTOMER_ADDED", "ID:" & CStr(newId) & " | " & custName & " | B/F:" & Format(bfAmt, "#,##0.00")
    modBackupVersion.SafeAutoSaveWorkbook

    MsgBox "New customer added to tblCustomers!" & vbCrLf & _
           "Customer ID: " & CStr(newId) & vbCrLf & _
           "Name: " & custName & vbCrLf & _
           "Default VAT / IT: " & Format(vatDef, "0.0%") & " / " & Format(itDef, "0.0%") & vbCrLf & _
           "Opening B/F: " & Format(bfAmt, "#,##0.00"), _
           vbInformation, "Customer Added"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsCust Is Nothing Then
        If Not wsCust.ProtectContents Then
            modSecurity.ProtectSheetUIOnly wsCust
        End If
    End If
    MsgBox "Error in AddNewCustomer (" & Err.Number & "): " & Err.Description, vbCritical, "Add Customer Error"
End Sub


Public Sub SyncCustomerTaxRates()
    On Error GoTo ErrHandler
    If gIsLoadingBill Then Exit Sub

    Dim wsMemo As Worksheet
    Dim wsCust As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")

    Dim custStr As String
    custStr = Trim(CStr(wsMemo.Range("M11").Value & ""))

    Dim vatRate As Double
    Dim itRate As Double
    vatRate = 0#
    itRate = 0#

    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")
    If Not tbl.DataBodyRange Is Nothing And custStr <> "" Then
        Dim rIdx As Long
        For rIdx = 1 To tbl.DataBodyRange.Rows.Count
            Dim rowCid As String
            rowCid = Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 1).Value & ""))
            If rowCid <> "" And StrComp(rowCid, "Customer ID", vbTextCompare) <> 0 Then
                If StrComp(rowCid, custStr, vbTextCompare) = 0 Or _
                   (IsNumeric(rowCid) And IsNumeric(custStr) And CLng(Val(rowCid)) = CLng(Val(custStr))) Then
                    If IsNumeric(tbl.DataBodyRange.Cells(rIdx, 8).Value) Then
                        vatRate = CDbl(tbl.DataBodyRange.Cells(rIdx, 8).Value)
                    End If
                    If IsNumeric(tbl.DataBodyRange.Cells(rIdx, 9).Value) Then
                        itRate = CDbl(tbl.DataBodyRange.Cells(rIdx, 9).Value)
                    End If
                    Exit For
                End If
            End If
        Next rIdx
    End If

    Dim wasProtMemo As Boolean
    wasProtMemo = modSecurity.UnprotectSheetTemp(wsMemo)
    wsMemo.Range("L36:L37").NumberFormat = "0.0%"
    wsMemo.Range("L36").Value = vatRate
    wsMemo.Range("L37").Value = itRate
    wsMemo.Range("L36:L37").Locked = True
    wsMemo.Range("L36:L37").FormulaHidden = False
    modSecurity.RestoreSheetUIOnly wsMemo, wasProtMemo
    RefreshMemoTaxButtonStyle
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsMemo Is Nothing Then modSecurity.RestoreSheetUIOnly wsMemo, wasProtMemo
End Sub

Public Sub RefreshMemoTaxButtonStyle()
    On Error Resume Next
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim shp As Shape
    Set shp = wsMemo.Shapes("btnAddVatIt")
    If shp Is Nothing Then Exit Sub
    Dim hasTax As Boolean
    hasTax = (Val(wsMemo.Range("L36").Value) > 0# Or Val(wsMemo.Range("L37").Value) > 0#)
    shp.Fill.Visible = -1
    shp.Fill.Solid
    If hasTax Then
        shp.Fill.ForeColor.RGB = RGB(255, 85, 7)
        shp.Line.ForeColor.RGB = RGB(224, 72, 0)
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    Else
        shp.Fill.ForeColor.RGB = RGB(238, 242, 246)
        shp.Line.ForeColor.RGB = RGB(203, 213, 225)
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(30, 41, 59)
    End If
End Sub

Public Sub ToggleOrApplyCustomerVatIt()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill", False) And Not modSecurity.HasPermission("Can_Edit_Bill", True) Then Exit Sub

    Dim wsMemo As Worksheet, wsCust As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")

    Dim custStr As String
    custStr = Trim(CStr(wsMemo.Range("M11").Value & ""))
    If custStr = "" Then
        MsgBox "Please select a Customer first before applying VAT & IT.", vbExclamation, "Customer Required"
        Exit Sub
    End If

    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")
    Dim foundCust As Boolean, custVat As Double, custIt As Double
    foundCust = False: custVat = 0#: custIt = 0#
    If Not tbl.DataBodyRange Is Nothing Then
        Dim rIdx As Long
        For rIdx = 1 To tbl.DataBodyRange.Rows.Count
            Dim rowCid As String
            rowCid = Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 1).Value & ""))
            If rowCid <> "" Then
                If StrComp(rowCid, custStr, vbTextCompare) = 0 Or _
                   (IsNumeric(rowCid) And IsNumeric(custStr) And CLng(Val(rowCid)) = CLng(Val(custStr))) Then
                    foundCust = True
                    If IsNumeric(tbl.DataBodyRange.Cells(rIdx, 8).Value) Then custVat = CDbl(tbl.DataBodyRange.Cells(rIdx, 8).Value)
                    If IsNumeric(tbl.DataBodyRange.Cells(rIdx, 9).Value) Then custIt = CDbl(tbl.DataBodyRange.Cells(rIdx, 9).Value)
                    Exit For
                End If
            End If
        Next rIdx
    End If
    If Not foundCust Then
        MsgBox "Customer ID '" & custStr & "' was not found in 08_Customer_Master.", vbExclamation, "Invalid Customer ID"
        Exit Sub
    End If

    Dim curVat As Double, curIt As Double
    curVat = IIf(IsNumeric(wsMemo.Range("L36").Value), CDbl(wsMemo.Range("L36").Value), 0#)
    curIt = IIf(IsNumeric(wsMemo.Range("L37").Value), CDbl(wsMemo.Range("L37").Value), 0#)

    Dim targetVat As Double, targetIt As Double, actTag As String
    If custVat <= 0# And custIt <= 0# Then
        If curVat = 0# And curIt = 0# Then
            MsgBox "Customer ID '" & custStr & "' has Default VAT % = 0.0% and IT % = 0.0% in 08_Customer_Master.", vbInformation, "Customer Tax Rates"
            Exit Sub
        End If
        targetVat = 0#: targetIt = 0#: actTag = "VAT_IT_CLEARED_TO_CUSTOMER_DEFAULT"
    ElseIf Abs(curVat - custVat) <= 0.0001 And Abs(curIt - custIt) <= 0.0001 Then
        targetVat = 0#: targetIt = 0#: actTag = "VAT_IT_TOGGLED_OFF"
    Else
        targetVat = custVat: targetIt = custIt: actTag = "VAT_IT_APPLIED"
    End If

    Dim prevEvents As Boolean, wasProtMemo As Boolean
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    wasProtMemo = modSecurity.UnprotectSheetTemp(wsMemo)

    wsMemo.Range("L36:L37").NumberFormat = "0.0%"
    wsMemo.Range("L36").Value = targetVat
    wsMemo.Range("L37").Value = targetIt
    wsMemo.Range("L36:L37").Locked = True
    wsMemo.Range("L36:L37").FormulaHidden = False

    modSecurity.RestoreSheetUIOnly wsMemo, wasProtMemo
    Application.Calculate
    RefreshMemoTaxButtonStyle
    Application.EnableEvents = prevEvents

    modSecurity.LogAudit "CreditMemo", actTag, "Cust:" & custStr & " | VAT:" & Format(targetVat, "0.0%") & " | IT:" & Format(targetIt, "0.0%") & " | GrandTotal:" & Format(Val(wsMemo.Range("M39").Value), "#,##0.00")
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsMemo Is Nothing Then modSecurity.RestoreSheetUIOnly wsMemo, wasProtMemo
    Application.EnableEvents = prevEvents
    MsgBox "Error updating VAT & IT (" & Err.Number & "): " & Err.Description, vbCritical, "Add VAT & IT"
End Sub

Public Sub ResetMemoDiscount()
    On Error GoTo ErrHandler
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    wsMemo.Range("R43").Value = 0#
    Application.Calculate
    SyncMemoDiscountRowVisibility wsMemo
    Application.EnableEvents = prevEvents
    modSecurity.LogAudit "CreditMemo", "DISCOUNT_RESET", "Outside discount cleared to 0.00"
    Exit Sub
ErrHandler:
    Application.EnableEvents = prevEvents
End Sub


Public Sub SelectBillOwnerAccount()
    On Error GoTo ErrHandler
    ThisWorkbook.Worksheets("03_Credit_Memo").Activate
    frmSelectOwnerAccount.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Owner Account Selector (" & Err.Number & "): " & Err.Description, vbCritical, "Owner Account Selector"
End Sub


Public Sub RefreshMemoOwnerInspector()
    On Error GoTo ErrHandler
    Dim wsMemo As Worksheet
    Dim wsSet As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsSet = ThisWorkbook.Worksheets("Settings")

    Dim activeAcc As String
    activeAcc = Trim(CStr(wsMemo.Range("R37").Value & ""))
    If activeAcc = "" Then
        activeAcc = "ACC-01"
        wsMemo.Range("R37").Value = activeAcc
    End If

    Dim r As Long
    For r = 39 To 41
        wsMemo.Cells(r, "P").MergeArea.ClearContents
    Next r

    Dim tbl As ListObject
    Set tbl = wsSet.ListObjects("tblOwnerAccounts")
    If tbl.DataBodyRange Is Nothing Then
        wsMemo.Range("R38").Value = "0 Accounts"
        wsMemo.Cells(39, "P").Value = "Add Business Owner accounts in Settings (tblOwnerAccounts)."
        Exit Sub
    End If

    Dim totalCount As Long
    totalCount = 0
    Dim outLineRow As Long
    outLineRow = 39

    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim accId As String, bizName As String, bankNo As String, bankName As String
        accId = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        bizName = Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & ""))
        bankNo = Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
        bankName = Trim(CStr(tbl.DataBodyRange.Cells(r, 7).Value & ""))
        If accId <> "" And bizName <> "" And StrComp(accId, "Account ID", vbTextCompare) <> 0 Then
            totalCount = totalCount + 1
            If outLineRow <= 41 Then
                Dim tagTxt As String
                If StrComp(accId, activeAcc, vbTextCompare) = 0 Then
                    tagTxt = "[ACTIVE] "
                Else
                    tagTxt = ""
                End If
                wsMemo.Cells(outLineRow, "P").Value = tagTxt & accId & " | " & Left(bizName, 25) & " | A/C:" & bankNo & " (" & Left(bankName, 14) & ")"
                outLineRow = outLineRow + 1
            End If
        End If
    Next r

    If totalCount = 0 Then
        wsMemo.Range("R38").Value = "0 Accounts"
        wsMemo.Cells(39, "P").Value = "No active Owner Accounts configured in Settings."
    ElseIf totalCount = 1 Then
        wsMemo.Range("R38").Value = "1 Owner Account"
    Else
        wsMemo.Range("R38").Value = CStr(totalCount) & " Owner Accounts"
    End If
ErrHandler:
    ' Non-fatal owner inspector guard
End Sub


Public Sub SyncVehicleToMaster(ByVal custIdVal As Variant, ByVal vehicleNo As String)
    On Error GoTo ErrHandler
    Dim cleanVeh As String
    cleanVeh = Trim(vehicleNo)
    If cleanVeh = "" Then Exit Sub

    Dim wsVeh As Worksheet
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")
    Dim tbl As ListObject
    Set tbl = wsVeh.ListObjects("tblVehicles")

    Dim custStr As String
    custStr = Trim(CStr(custIdVal & ""))
    If custStr = "" Then Exit Sub

    Dim vehKey As String
    vehKey = custStr & "|" & UCase(cleanVeh)

    Dim lr As ListRow
    If Not tbl.DataBodyRange Is Nothing Then
        Dim rIdx As Long
        For rIdx = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 1).Value & "")), vehKey, vbTextCompare) = 0 Then
                Exit Sub
            End If
            If Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 2).Value & "")) = custStr And _
               StrComp(Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 4).Value & "")), cleanVeh, vbTextCompare) = 0 Then
                Exit Sub
            End If
        Next rIdx
    End If

    Dim wasProt As Boolean
    wasProt = wsVeh.ProtectContents
    If wasProt Then wsVeh.Unprotect modSecurity.SHEET_PASS()

    Set lr = tbl.ListRows.Add
    Dim rowNum As Long
    rowNum = lr.Range.Row
    lr.Range.Cells(1, 2).NumberFormat = "0"
    lr.Range.Cells(1, 2).Value = custIdVal
    lr.Range.Cells(1, 4).NumberFormat = "@"
    lr.Range.Cells(1, 4).Value = cleanVeh
    lr.Range.Cells(1, 5).Value = ""
    lr.Range.Cells(1, 6).Value = "Active"
    If Not lr.Range.Cells(1, 1).HasFormula Then
        lr.Range.Cells(1, 1).Formula = "=IF(OR(E" & rowNum & "="""",G" & rowNum & "=""""),"""",E" & rowNum & "&""|""&UPPER(TRIM(G" & rowNum & ")))"
    End If
    If Not lr.Range.Cells(1, 3).HasFormula Then
        lr.Range.Cells(1, 3).Formula = "=IF(E" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(E" & rowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""Unknown""))"
    End If
    lr.Range.Cells(1, 1).Locked = True
    lr.Range.Cells(1, 1).FormulaHidden = True
    lr.Range.Cells(1, 3).Locked = True
    lr.Range.Cells(1, 3).FormulaHidden = True

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If
ErrHandler:
    On Error Resume Next
    If Not wsVeh Is Nothing And wasProt And Not wsVeh.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If
End Sub


Public Sub SyncMemoVehicleDropdown()
    On Error GoTo ErrHandler
    Dim wsMemo As Worksheet
    Dim wsVeh As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")

    Dim custStr As String
    custStr = Trim(CStr(wsMemo.Range("M11").Value & ""))

    Dim wasProtMemo As Boolean
    wasProtMemo = wsMemo.ProtectContents
    If wasProtMemo Then wsMemo.Unprotect modSecurity.SHEET_PASS()

    wsMemo.Range("AD100:AD350").ClearContents
    wsMemo.Columns("AD").Hidden = True

    Dim matchCount As Long
    matchCount = 0

    If custStr <> "" Then
        Dim tbl As ListObject
        Set tbl = wsVeh.ListObjects("tblVehicles")
        If Not tbl.DataBodyRange Is Nothing Then
            Dim seenMap As Object
            Set seenMap = CreateObject("Scripting.Dictionary")
            seenMap.CompareMode = 1
            Dim rIdx As Long
            Dim rowCust As String
            Dim rowVeh As String
            Dim rowStat As String
            For rIdx = 1 To tbl.DataBodyRange.Rows.Count
                rowCust = Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 2).Value & ""))
                rowVeh = Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 4).Value & ""))
                rowStat = LCase(Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 6).Value & "")))
                If rowCust = custStr And rowVeh <> "" And rowStat <> "inactive" Then
                    If Not seenMap.Exists(UCase(rowVeh)) Then
                        seenMap.Add UCase(rowVeh), True
                        If matchCount < 250 Then
                            wsMemo.Cells(100 + matchCount, "AD").NumberFormat = "@"
                            wsMemo.Cells(100 + matchCount, "AD").Value = rowVeh
                            matchCount = matchCount + 1
                        End If
                    End If
                End If
            Next rIdx
        End If
    End If

    With wsMemo.Range("M15").Validation
        .Delete
        If matchCount > 0 Then
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Operator:=xlBetween, Formula1:="=$AD$100:$AD$" & (99 + matchCount)
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowError = False
        End If
    End With

    If wasProtMemo Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
ErrHandler:
    On Error Resume Next
    If Not wsMemo Is Nothing And wasProtMemo And Not wsMemo.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
End Sub


Public Sub QuickAddMemoVehicle()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim custStr As String
    custStr = Trim(CStr(wsMemo.Range("M11").Value & ""))
    If custStr = "" Then
        MsgBox "Please select a Customer first (via Search Customer) before adding a vehicle.", vbExclamation, "Select Customer"
        Exit Sub
    End If

    Dim vehNo As String
    vehNo = Trim(InputBox("Enter new Vehicle / Gari No. for Customer ID " & custStr & " (" & Trim(CStr(wsMemo.Range("F12").Value & "")) & "):", "Quick Add Vehicle"))
    If vehNo = "" Then Exit Sub

    Dim vehType As String
    vehType = Trim(InputBox("Optional Vehicle Type / Note (e.g. Jeep, Microbus, Pickup, Truck):", "Quick Add Vehicle", ""))

    QuickAddMemoVehicleDirect vehNo, vehType, False
    Exit Sub
ErrHandler:
    MsgBox "Error in QuickAddMemoVehicle (" & Err.Number & "): " & Err.Description, vbCritical, "Quick Add Vehicle"
End Sub


Public Sub QuickAddMemoVehicleDirect(ByVal vehNo As String, Optional ByVal vehType As String = "", Optional ByVal silentMode As Boolean = False)
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill", Not silentMode) Then Exit Sub

    Dim wsMemo As Worksheet, wsVeh As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")

    Dim custStr As String
    custStr = Trim(CStr(wsMemo.Range("M11").Value & ""))
    vehNo = Trim(vehNo)
    vehType = Trim(vehType)
    If custStr = "" Or vehNo = "" Then Exit Sub

    Dim tbl As ListObject
    Set tbl = wsVeh.ListObjects("tblVehicles")

    Dim alreadyExists As Boolean
    alreadyExists = False
    If Not tbl.DataBodyRange Is Nothing Then
        Dim rIdx As Long
        For rIdx = 1 To tbl.DataBodyRange.Rows.Count
            If Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 2).Value & "")) = custStr And _
               StrComp(Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 4).Value & "")), vehNo, vbTextCompare) = 0 Then
                alreadyExists = True
                Exit For
            End If
        Next rIdx
    End If

    Dim wasProtVeh As Boolean, wasProtMemo As Boolean
    wasProtVeh = wsVeh.ProtectContents
    wasProtMemo = wsMemo.ProtectContents

    If Not alreadyExists Then
        If wasProtVeh Then wsVeh.Unprotect modSecurity.SHEET_PASS()
        Dim lr As ListRow
        If tbl.ListRows.Count = 1 And Trim(CStr(tbl.DataBodyRange.Cells(1, 2).Value & "")) = "" And Trim(CStr(tbl.DataBodyRange.Cells(1, 4).Value & "")) = "" Then
            Set lr = tbl.ListRows(1)
        Else
            Set lr = tbl.ListRows.Add
        End If
        Dim rowNum As Long
        rowNum = lr.Range.Row
        lr.Range.Cells(1, 1).Formula = "=IF(OR(E" & rowNum & "="""",G" & rowNum & "=""""),"""",E" & rowNum & "&""|""&UPPER(TRIM(G" & rowNum & ")))"
        lr.Range.Cells(1, 1).Locked = True
        lr.Range.Cells(1, 1).FormulaHidden = True
        If IsNumeric(custStr) Then
            lr.Range.Cells(1, 2).NumberFormat = "0"
            lr.Range.Cells(1, 2).Value = CLng(Val(custStr))
        Else
            lr.Range.Cells(1, 2).NumberFormat = "@"
            lr.Range.Cells(1, 2).Value = custStr
        End If
        lr.Range.Cells(1, 3).Formula = "=IF(E" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(E" & rowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""""))"
        lr.Range.Cells(1, 3).Locked = True
        lr.Range.Cells(1, 3).FormulaHidden = True
        lr.Range.Cells(1, 4).NumberFormat = "@"
        lr.Range.Cells(1, 4).Value = vehNo
        lr.Range.Cells(1, 5).Value = vehType
        lr.Range.Cells(1, 6).Value = "Active"
        lr.Range.Cells(1, 2).Locked = False
        lr.Range.Cells(1, 2).FormulaHidden = False
        lr.Range.Range("D1:F1").Locked = False
        lr.Range.Range("D1:F1").FormulaHidden = False
        lr.Range.Cells(1, 2).Interior.Color = RGB(254, 249, 195)
        lr.Range.Range("D1:F1").Interior.Color = RGB(254, 249, 195)
        If wasProtVeh Then
            modSecurity.ProtectSheetUIOnly wsVeh
        End If
        modSecurity.LogAudit "Vehicles", "VEHICLE_ADDED", "QuickAdd CreditMemo | Cust:" & custStr & " | Veh:" & vehNo
    End If

    SyncMemoVehicleDropdown

    If wasProtMemo Then wsMemo.Unprotect modSecurity.SHEET_PASS()
    wsMemo.Range("M15").Value = vehNo
    If wasProtMemo Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If

    Application.Calculate
    AdjustMemoWrapRowHeights wsMemo
    wsMemo.Activate
    wsMemo.Range("M15").Select
    modBackupVersion.SafeAutoSaveWorkbook

    If Not silentMode Then
        If alreadyExists Then
            MsgBox "Vehicle '" & vehNo & "' already exists for Customer ID " & custStr & " and has been selected on this Credit Memo.", vbInformation, "Vehicle Selected"
        Else
            MsgBox "Vehicle '" & vehNo & "' added to 10_Vehicle_Master and selected on Credit Memo!", vbInformation, "Vehicle Added"
        End If
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsVeh Is Nothing And wasProtVeh And Not wsVeh.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If
    If Not wsMemo Is Nothing And wasProtMemo And Not wsMemo.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
    If Not silentMode Then MsgBox "Error in QuickAddMemoVehicleDirect (" & Err.Number & "): " & Err.Description, vbCritical, "Quick Add Vehicle"
End Sub


Public Sub AddNewVehicle()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub

    Dim wsVeh As Worksheet
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")

    Dim activeEditIdx As Long
    activeEditIdx = CLng(Val(wsVeh.Range("AC8").Value))
    If activeEditIdx > 0 Then
        MsgBox "Vehicle Edit Mode is active (Table Row " & activeEditIdx & ")." & vbCrLf & _
               "Click 'Update Vehicle' to save your edits, or click 'Cancel / Clear' to return to Add Mode.", _
               vbExclamation, "Edit Mode Active"
        Exit Sub
    End If

    Dim custIdVal As Variant
    Dim custNameCheck As String
    Dim vehNo As String
    Dim vehType As String
    Dim statusVal As String

    custIdVal = wsVeh.Range("D8").Value
    wsVeh.Range("E8").Calculate
    custNameCheck = Trim(CStr(wsVeh.Range("E8").Value & ""))
    vehNo = Trim(CStr(wsVeh.Range("F8").Value & ""))
    vehType = Trim(CStr(wsVeh.Range("G8").Value & ""))
    statusVal = Trim(CStr(wsVeh.Range("H8").Value & ""))
    If statusVal = "" Then statusVal = "Active"

    If Trim(CStr(custIdVal & "")) = "" Or custNameCheck = "" Or StrComp(custNameCheck, "Not Found", vbTextCompare) = 0 Then
        MsgBox "Please select a valid Customer ID in cell D8.", vbExclamation, "Validation Error"
        wsVeh.Activate
        wsVeh.Range("D8").Select
        Exit Sub
    End If

    If vehNo = "" Then
        MsgBox "Please enter Vehicle / Gari No. in cell F8.", vbExclamation, "Validation Error"
        wsVeh.Activate
        wsVeh.Range("F8").Select
        Exit Sub
    End If

    Dim tbl As ListObject
    Set tbl = wsVeh.ListObjects("tblVehicles")
    Dim custStr As String
    custStr = Trim(CStr(custIdVal & ""))

    If Not tbl.DataBodyRange Is Nothing Then
        Dim rIdx As Long
        For rIdx = 1 To tbl.DataBodyRange.Rows.Count
            If Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 2).Value & "")) = custStr And _
               StrComp(Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 4).Value & "")), vehNo, vbTextCompare) = 0 Then
                MsgBox "Vehicle '" & vehNo & "' is already registered for Customer ID " & custStr & ".", vbInformation, "Duplicate Vehicle"
                Exit Sub
            End If
        Next rIdx
    End If

    Dim newRow As ListRow
    Dim wasProt As Boolean
    wasProt = wsVeh.ProtectContents
    If wasProt Then wsVeh.Unprotect modSecurity.SHEET_PASS()

    Set newRow = tbl.ListRows.Add
    Dim rowNum As Long
    rowNum = newRow.Range.Row

    newRow.Range.Cells(1, 2).NumberFormat = "0"
    newRow.Range.Cells(1, 2).Value = custIdVal
    newRow.Range.Cells(1, 4).NumberFormat = "@"
    newRow.Range.Cells(1, 4).Value = vehNo
    newRow.Range.Cells(1, 5).Value = vehType
    newRow.Range.Cells(1, 6).Value = statusVal
    If Not newRow.Range.Cells(1, 1).HasFormula Then
        newRow.Range.Cells(1, 1).Formula = "=IF(OR(E" & rowNum & "="""",G" & rowNum & "=""""),"""",E" & rowNum & "&""|""&UPPER(TRIM(G" & rowNum & ")))"
    End If
    If Not newRow.Range.Cells(1, 3).HasFormula Then
        newRow.Range.Cells(1, 3).Formula = "=IF(E" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(E" & rowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""Unknown""))"
    End If
    newRow.Range.Cells(1, 1).Locked = True
    newRow.Range.Cells(1, 1).FormulaHidden = True
    newRow.Range.Cells(1, 3).Locked = True
    newRow.Range.Cells(1, 3).FormulaHidden = True
    newRow.Range.Locked = True
    newRow.Range.Range("B1,D1:F1").FormulaHidden = False
    If (rowNum Mod 2) = 0 Then
        newRow.Range.Interior.Color = RGB(248, 250, 252)
    Else
        newRow.Range.Interior.Color = RGB(255, 255, 255)
    End If
    wsVeh.Range("AC8").Value = 0

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If

    wsVeh.Range("F8:G8").ClearContents
    wsVeh.Range("H8").Value = "Active"
    Application.Calculate

    modSecurity.LogAudit "Vehicles", "VEHICLE_ADDED", "Cust:" & custStr & " | Vehicle:" & vehNo
    modBackupVersion.SafeAutoSaveWorkbook

    MsgBox "Vehicle added to tblVehicles!" & vbCrLf & _
           "Customer: " & custNameCheck & " (" & custStr & ")" & vbCrLf & _
           "Vehicle: " & vehNo, vbInformation, "Vehicle Registered"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsVeh Is Nothing And wasProt And Not wsVeh.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If
    MsgBox "Error in AddNewVehicle (" & Err.Number & "): " & Err.Description, vbCritical, "Add Vehicle Error"
End Sub


Public Sub EditSelectedVehicle()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub

    Dim wsVeh As Worksheet
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")
    If ThisWorkbook.ActiveSheet.Name <> wsVeh.Name Then wsVeh.Activate

    Dim tbl As ListObject
    Set tbl = wsVeh.ListObjects("tblVehicles")
    If tbl.DataBodyRange Is Nothing Then
        MsgBox "No vehicle rows exist yet in 10_Vehicle_Master.", vbInformation, "Empty Registry"
        Exit Sub
    End If

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please click a row inside the Vehicle table first.", vbExclamation, "Select Row"
        Exit Sub
    End If

    Dim selRow As Long
    selRow = ActiveCell.Row
    Dim firstDataRow As Long, lastDataRow As Long
    firstDataRow = tbl.DataBodyRange.Row
    lastDataRow = firstDataRow + tbl.DataBodyRange.Rows.Count - 1
    If selRow < firstDataRow Or selRow > lastDataRow Then
        MsgBox "Please select a vehicle row inside the read-only grid (Rows " & firstDataRow & "-" & lastDataRow & ") and click 'Edit Selected'.", vbExclamation, "Select Vehicle Row"
        Exit Sub
    End If

    Dim lrIdx As Long
    lrIdx = selRow - firstDataRow + 1
    Dim lr As ListRow
    Set lr = tbl.ListRows(lrIdx)

    Dim rowCid As Variant, rowVeh As String, rowType As String, rowStat As String
    rowCid = lr.Range.Cells(1, 2).Value
    rowVeh = Trim(CStr(lr.Range.Cells(1, 4).Value & ""))
    rowType = Trim(CStr(lr.Range.Cells(1, 5).Value & ""))
    rowStat = Trim(CStr(lr.Range.Cells(1, 6).Value & ""))
    If rowStat = "" Then rowStat = "Active"

    If Trim(CStr(rowCid & "")) = "" And rowVeh = "" Then
        MsgBox "The selected row is blank. Please select a populated vehicle row.", vbExclamation, "Blank Row"
        Exit Sub
    End If

    Dim wasProt As Boolean
    wasProt = wsVeh.ProtectContents
    If wasProt Then wsVeh.Unprotect modSecurity.SHEET_PASS()

    wsVeh.Range("AC8").Value = lrIdx
    wsVeh.Range("D8").NumberFormat = "0"
    wsVeh.Range("D8").Value = rowCid
    wsVeh.Range("F8").Value = rowVeh
    wsVeh.Range("G8").Value = rowType
    wsVeh.Range("H8").Value = rowStat
    wsVeh.Range("D6").Value = "EDIT MODE (Row " & selRow & " — " & rowVeh & "): Modify fields below & click 'Update Vehicle' (or 'Cancel / Clear')"
    wsVeh.Range("D6:I6").Interior.Color = RGB(254, 243, 199)

    If wasProt Then modSecurity.ProtectSheetUIOnly wsVeh
    Application.Calculate
    wsVeh.Range("F8").Select
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsVeh Is Nothing And wasProt And Not wsVeh.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If
    MsgBox "Error in EditSelectedVehicle (" & Err.Number & "): " & Err.Description, vbCritical, "Edit Vehicle Error"
End Sub


Public Sub UpdateSelectedVehicle()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub

    Dim wsVeh As Worksheet
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")

    Dim lrIdx As Long
    lrIdx = CLng(Val(wsVeh.Range("AC8").Value))
    Dim tbl As ListObject
    Set tbl = wsVeh.ListObjects("tblVehicles")

    If lrIdx <= 0 Or tbl.DataBodyRange Is Nothing Or lrIdx > tbl.DataBodyRange.Rows.Count Then
        MsgBox "No vehicle row is currently loaded for editing." & vbCrLf & _
               "Click any row in the Vehicle table and press 'Edit Selected' first.", vbExclamation, "Not in Edit Mode"
        Exit Sub
    End If

    Dim custIdVal As Variant
    Dim custNameCheck As String
    Dim vehNo As String
    Dim vehType As String
    Dim statusVal As String

    custIdVal = wsVeh.Range("D8").Value
    wsVeh.Range("E8").Calculate
    custNameCheck = Trim(CStr(wsVeh.Range("E8").Value & ""))
    vehNo = Trim(CStr(wsVeh.Range("F8").Value & ""))
    vehType = Trim(CStr(wsVeh.Range("G8").Value & ""))
    statusVal = Trim(CStr(wsVeh.Range("H8").Value & ""))
    If statusVal = "" Then statusVal = "Active"

    If Trim(CStr(custIdVal & "")) = "" Or custNameCheck = "" Or StrComp(custNameCheck, "Not Found", vbTextCompare) = 0 Then
        MsgBox "Please select a valid Customer ID in cell D8.", vbExclamation, "Validation Error"
        wsVeh.Activate
        wsVeh.Range("D8").Select
        Exit Sub
    End If

    If vehNo = "" Then
        MsgBox "Please enter Vehicle / Gari No. in cell F8.", vbExclamation, "Validation Error"
        wsVeh.Activate
        wsVeh.Range("F8").Select
        Exit Sub
    End If

    Dim custStr As String
    custStr = Trim(CStr(custIdVal & ""))

    Dim rIdx As Long
    For rIdx = 1 To tbl.DataBodyRange.Rows.Count
        If rIdx <> lrIdx Then
            If Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 2).Value & "")) = custStr And _
               StrComp(Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 4).Value & "")), vehNo, vbTextCompare) = 0 Then
                MsgBox "Duplicate blocked: Vehicle '" & vehNo & "' already exists for Customer ID " & custStr & ".", vbExclamation, "Duplicate Vehicle"
                Exit Sub
            End If
        End If
    Next rIdx

    Dim lr As ListRow
    Set lr = tbl.ListRows(lrIdx)
    Dim oldCid As String, oldVeh As String, oldStatus As String
    oldCid = Trim(CStr(lr.Range.Cells(1, 2).Value & ""))
    oldVeh = Trim(CStr(lr.Range.Cells(1, 4).Value & ""))
    oldStatus = Trim(CStr(lr.Range.Cells(1, 6).Value & ""))

    Dim wasProt As Boolean
    wasProt = wsVeh.ProtectContents
    If wasProt Then wsVeh.Unprotect modSecurity.SHEET_PASS()

    Dim rowNum As Long
    rowNum = lr.Range.Row
    lr.Range.Cells(1, 2).NumberFormat = "0"
    lr.Range.Cells(1, 2).Value = custIdVal
    lr.Range.Cells(1, 4).NumberFormat = "@"
    lr.Range.Cells(1, 4).Value = vehNo
    lr.Range.Cells(1, 5).Value = vehType
    lr.Range.Cells(1, 6).Value = statusVal
    lr.Range.Cells(1, 1).Formula = "=IF(OR(E" & rowNum & "="""",G" & rowNum & "=""""),"""",E" & rowNum & "&""|""&UPPER(TRIM(G" & rowNum & ")))"
    lr.Range.Cells(1, 3).Formula = "=IF(E" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(E" & rowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""Unknown""))"
    lr.Range.Locked = True
    lr.Range.Cells(1, 1).FormulaHidden = True
    lr.Range.Cells(1, 3).FormulaHidden = True
    lr.Range.Range("B1,D1:F1").FormulaHidden = False
    If (rowNum Mod 2) = 0 Then
        lr.Range.Interior.Color = RGB(248, 250, 252)
    Else
        lr.Range.Interior.Color = RGB(255, 255, 255)
    End If

    wsVeh.Range("AC8").Value = 0
    wsVeh.Range("F8:G8").ClearContents
    wsVeh.Range("H8").Value = "Active"
    wsVeh.Range("D6").Value = "ADD / EDIT VEHICLE (Read-Only Grid Below — Select a row & click 'Edit Selected' or enter new above)"
    wsVeh.Range("D6:I6").Interior.Color = RGB(255, 241, 232)

    If wasProt Then modSecurity.ProtectSheetUIOnly wsVeh
    Application.Calculate
    SyncMemoVehicleDropdown

    If StrComp(statusVal, "Inactive", vbTextCompare) = 0 And StrComp(oldStatus, "Inactive", vbTextCompare) <> 0 Then
        modSecurity.LogAudit "Vehicles", "VEHICLE_DEACTIVATED", "Cust:" & custStr & " | Vehicle:" & vehNo & " (Row " & rowNum & ")"
    Else
        modSecurity.LogAudit "Vehicles", "VEHICLE_UPDATED", "Row " & rowNum & ": " & oldCid & "|" & oldVeh & " -> " & custStr & "|" & vehNo & " [" & statusVal & "]"
    End If
    modBackupVersion.SafeAutoSaveWorkbook

    MsgBox "Vehicle row updated cleanly!" & vbCrLf & _
           "Customer: " & custNameCheck & " (" & custStr & ")" & vbCrLf & _
           "Vehicle: " & vehNo & " | Status: " & statusVal, vbInformation, "Vehicle Updated"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsVeh Is Nothing And wasProt And Not wsVeh.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If
    MsgBox "Error in UpdateSelectedVehicle (" & Err.Number & "): " & Err.Description, vbCritical, "Update Vehicle Error"
End Sub


Public Sub ClearVehicleForm()
    On Error GoTo ErrHandler
    Dim wsVeh As Worksheet
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")
    Dim wasProt As Boolean
    wasProt = wsVeh.ProtectContents
    If wasProt Then wsVeh.Unprotect modSecurity.SHEET_PASS()

    wsVeh.Range("AC8").Value = 0
    wsVeh.Range("D8,F8:G8").ClearContents
    wsVeh.Range("H8").Value = "Active"
    wsVeh.Range("D6").Value = "ADD / EDIT VEHICLE (Read-Only Grid Below — Select a row & click 'Edit Selected' or enter new above)"
    wsVeh.Range("D6:I6").Interior.Color = RGB(255, 241, 232)

    If wasProt Then modSecurity.ProtectSheetUIOnly wsVeh
    wsVeh.Range("F8").Select
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsVeh Is Nothing And wasProt And Not wsVeh.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If
End Sub


Public Sub AddNewProduct()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub

    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")

    Dim activeEditIdx As Long
    activeEditIdx = CLng(Val(wsProd.Range("AC8").Value))
    If activeEditIdx > 0 Then
        MsgBox "Product Edit Mode is active (Table Row " & activeEditIdx & ")." & vbCrLf & _
               "Click 'Update Product' to save your changes, or click 'Cancel / Clear' first.", _
               vbExclamation, "Edit Mode Active"
        Exit Sub
    End If

    Dim prodName As String, catVal As String, unitVal As String, statusVal As String
    Dim priceRaw As Variant, priceVal As Double
    prodName = Trim(CStr(wsProd.Range("E8").Value & ""))
    catVal = Trim(CStr(wsProd.Range("F8").Value & ""))
    unitVal = Trim(CStr(wsProd.Range("G8").Value & ""))
    priceRaw = wsProd.Range("H8").Value
    statusVal = Trim(CStr(wsProd.Range("I8").Value & ""))
    If statusVal = "" Then statusVal = "Active"

    If prodName = "" Then
        MsgBox "Please enter Product Name in cell E8.", vbExclamation, "Validation Error"
        wsProd.Activate
        wsProd.Range("E8").Select
        Exit Sub
    End If

    If Not IsNumeric(priceRaw) Or Trim(CStr(priceRaw & "")) = "" Then
        MsgBox "Please enter a valid Standard Price (>= 0) in cell H8.", vbExclamation, "Validation Error"
        wsProd.Activate
        wsProd.Range("H8").Select
        Exit Sub
    End If
    priceVal = Round(CDbl(priceRaw), 2)
    If priceVal < 0# Then
        MsgBox "Standard Price cannot be negative.", vbExclamation, "Validation Error"
        wsProd.Activate
        wsProd.Range("H8").Select
        Exit Sub
    End If

    Dim tbl As ListObject
    Set tbl = wsProd.ListObjects("tblProducts")

    Dim maxCode As Long
    maxCode = 0
    If Not tbl.DataBodyRange Is Nothing Then
        Dim rIdx As Long, existingName As String, cNum As Variant
        For rIdx = 1 To tbl.DataBodyRange.Rows.Count
            cNum = tbl.DataBodyRange.Cells(rIdx, 1).Value
            If IsNumeric(cNum) And Trim(CStr(cNum & "")) <> "" Then
                If CLng(Val(cNum)) > maxCode Then maxCode = CLng(Val(cNum))
            End If
            existingName = Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 2).Value & ""))
            If StrComp(existingName, prodName, vbTextCompare) = 0 Then
                MsgBox "Duplicate blocked: Product '" & prodName & "' already exists in 09_Product_Master (Code " & CStr(cNum) & ").", _
                       vbExclamation, "Duplicate Product"
                Exit Sub
            End If
        Next rIdx
    End If

    Dim nextCode As Long
    nextCode = maxCode + 1

    Dim wasProt As Boolean
    wasProt = wsProd.ProtectContents
    If wasProt Then wsProd.Unprotect modSecurity.SHEET_PASS()

    Dim newRow As ListRow
    If tbl.ListRows.Count = 1 And Not tbl.DataBodyRange Is Nothing And _
       Trim(CStr(tbl.DataBodyRange.Cells(1, 2).Value & "")) = "" Then
        Set newRow = tbl.ListRows(1)
    Else
        Set newRow = tbl.ListRows.Add
    End If

    Dim rowNum As Long
    rowNum = newRow.Range.Row
    newRow.Range.Cells(1, 1).NumberFormat = "0"
    newRow.Range.Cells(1, 1).Value = nextCode
    newRow.Range.Cells(1, 1).HorizontalAlignment = xlCenter
    newRow.Range.Cells(1, 2).NumberFormat = "@"
    newRow.Range.Cells(1, 2).Value = prodName
    newRow.Range.Cells(1, 3).Value = catVal
    newRow.Range.Cells(1, 4).Value = unitVal
    newRow.Range.Cells(1, 5).NumberFormat = "#,##0.00"
    newRow.Range.Cells(1, 5).HorizontalAlignment = xlRight
    newRow.Range.Cells(1, 5).Value = priceVal
    newRow.Range.Cells(1, 6).HorizontalAlignment = xlCenter
    newRow.Range.Cells(1, 6).Value = statusVal
    newRow.Range.Cells(1, 7).Formula = "=SUMIFS('07_Bill_Items_DB'!$I$7:$I$15002,'07_Bill_Items_DB'!$G$7:$G$15002,E" & rowNum & ")"
    newRow.Range.Cells(1, 7).NumberFormat = "#,##0.00"
    newRow.Range.Cells(1, 7).HorizontalAlignment = xlRight
    newRow.Range.Locked = True
    newRow.Range.Range("A1:F1").FormulaHidden = False
    newRow.Range.Cells(1, 7).FormulaHidden = True
    If (rowNum Mod 2) = 0 Then
        newRow.Range.Interior.Color = RGB(248, 250, 252)
    Else
        newRow.Range.Interior.Color = RGB(255, 255, 255)
    End If

    wsProd.Range("AC8").Value = 0
    wsProd.Range("E8:H8").ClearContents
    wsProd.Range("I8").Value = "Active"

    If wasProt Then modSecurity.ProtectSheetUIOnly wsProd
    Application.Calculate

    modSecurity.LogAudit "Products", "PRODUCT_ADDED", "Code:" & nextCode & " | Product:" & prodName & " | Rate:" & Format(priceVal, "#,##0.00")
    modBackupVersion.SafeAutoSaveWorkbook

    MsgBox "Product added to tblProducts!" & vbCrLf & _
           "Code: " & nextCode & vbCrLf & _
           "Product: " & prodName & vbCrLf & _
           "Rate: " & Format(priceVal, "#,##0.00"), vbInformation, "Product Added"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsProd Is Nothing And wasProt And Not wsProd.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsProd
    End If
    MsgBox "Error in AddNewProduct (" & Err.Number & "): " & Err.Description, vbCritical, "Add Product Error"
End Sub


Public Sub EditSelectedProduct()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub

    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")
    If ThisWorkbook.ActiveSheet.Name <> wsProd.Name Then wsProd.Activate

    Dim tbl As ListObject
    Set tbl = wsProd.ListObjects("tblProducts")
    If tbl.DataBodyRange Is Nothing Then
        MsgBox "No product rows exist in 09_Product_Master.", vbInformation, "Empty Catalog"
        Exit Sub
    End If

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please click a row inside the Product table first.", vbExclamation, "Select Row"
        Exit Sub
    End If

    Dim selRow As Long
    selRow = ActiveCell.Row
    Dim firstDataRow As Long, lastDataRow As Long
    firstDataRow = tbl.DataBodyRange.Row
    lastDataRow = firstDataRow + tbl.DataBodyRange.Rows.Count - 1
    If selRow < firstDataRow Or selRow > lastDataRow Then
        MsgBox "Please select a product row inside the read-only grid (Rows " & firstDataRow & "-" & lastDataRow & ") and click 'Edit Selected'.", vbExclamation, "Select Product Row"
        Exit Sub
    End If

    Dim lrIdx As Long
    lrIdx = selRow - firstDataRow + 1
    Dim lr As ListRow
    Set lr = tbl.ListRows(lrIdx)

    Dim pCode As Variant, pName As String, pCat As String, pUnit As String, pPrice As Variant, pStat As String
    pCode = lr.Range.Cells(1, 1).Value
    pName = Trim(CStr(lr.Range.Cells(1, 2).Value & ""))
    pCat = Trim(CStr(lr.Range.Cells(1, 3).Value & ""))
    pUnit = Trim(CStr(lr.Range.Cells(1, 4).Value & ""))
    pPrice = lr.Range.Cells(1, 5).Value
    pStat = Trim(CStr(lr.Range.Cells(1, 6).Value & ""))
    If pStat = "" Then pStat = "Active"

    If pName = "" Then
        MsgBox "Selected row is blank. Please click a valid product row.", vbExclamation, "Blank Row"
        Exit Sub
    End If

    Dim wasProt As Boolean
    wasProt = wsProd.ProtectContents
    If wasProt Then wsProd.Unprotect modSecurity.SHEET_PASS()

    wsProd.Range("AC8").Value = lrIdx
    wsProd.Range("E8").Value = pName
    wsProd.Range("F8").Value = pCat
    wsProd.Range("G8").Value = pUnit
    wsProd.Range("H8").Value = pPrice
    wsProd.Range("I8").Value = pStat
    wsProd.Range("D6").Value = "EDIT MODE (Code " & CStr(pCode) & " — " & pName & "): Modify fields below & click 'Update Product' (or 'Cancel / Clear')"
    wsProd.Range("D6:J6").Interior.Color = RGB(254, 243, 199)

    If wasProt Then modSecurity.ProtectSheetUIOnly wsProd
    Application.Calculate
    wsProd.Range("H8").Select
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsProd Is Nothing And wasProt And Not wsProd.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsProd
    End If
    MsgBox "Error in EditSelectedProduct (" & Err.Number & "): " & Err.Description, vbCritical, "Edit Product Error"
End Sub


Public Sub UpdateSelectedProduct()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub

    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")

    Dim lrIdx As Long
    lrIdx = CLng(Val(wsProd.Range("AC8").Value))
    Dim tbl As ListObject
    Set tbl = wsProd.ListObjects("tblProducts")

    If lrIdx <= 0 Or tbl.DataBodyRange Is Nothing Or lrIdx > tbl.DataBodyRange.Rows.Count Then
        MsgBox "No product row is currently loaded for editing." & vbCrLf & _
               "Click any product row in the table and press 'Edit Selected' first.", vbExclamation, "Not in Edit Mode"
        Exit Sub
    End If

    Dim prodName As String, catVal As String, unitVal As String, statusVal As String
    Dim priceRaw As Variant, priceVal As Double
    prodName = Trim(CStr(wsProd.Range("E8").Value & ""))
    catVal = Trim(CStr(wsProd.Range("F8").Value & ""))
    unitVal = Trim(CStr(wsProd.Range("G8").Value & ""))
    priceRaw = wsProd.Range("H8").Value
    statusVal = Trim(CStr(wsProd.Range("I8").Value & ""))
    If statusVal = "" Then statusVal = "Active"

    If prodName = "" Then
        MsgBox "Please enter Product Name in cell E8.", vbExclamation, "Validation Error"
        wsProd.Activate
        wsProd.Range("E8").Select
        Exit Sub
    End If

    If Not IsNumeric(priceRaw) Or Trim(CStr(priceRaw & "")) = "" Then
        MsgBox "Please enter a valid Standard Price (>= 0) in cell H8.", vbExclamation, "Validation Error"
        wsProd.Activate
        wsProd.Range("H8").Select
        Exit Sub
    End If
    priceVal = Round(CDbl(priceRaw), 2)
    If priceVal < 0# Then
        MsgBox "Standard Price cannot be negative.", vbExclamation, "Validation Error"
        wsProd.Activate
        wsProd.Range("H8").Select
        Exit Sub
    End If

    Dim rIdx As Long
    For rIdx = 1 To tbl.DataBodyRange.Rows.Count
        If rIdx <> lrIdx Then
            If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 2).Value & "")), prodName, vbTextCompare) = 0 Then
                MsgBox "Duplicate blocked: Product '" & prodName & "' already exists in tblProducts.", vbExclamation, "Duplicate Product"
                Exit Sub
            End If
        End If
    Next rIdx

    Dim lr As ListRow
    Set lr = tbl.ListRows(lrIdx)
    Dim rowNum As Long
    rowNum = lr.Range.Row
    Dim pCode As String, oldName As String, oldPrice As Double, oldStat As String
    pCode = Trim(CStr(lr.Range.Cells(1, 1).Value & ""))
    oldName = Trim(CStr(lr.Range.Cells(1, 2).Value & ""))
    oldPrice = Val(lr.Range.Cells(1, 5).Value)
    oldStat = Trim(CStr(lr.Range.Cells(1, 6).Value & ""))

    Dim wasProt As Boolean
    wasProt = wsProd.ProtectContents
    If wasProt Then wsProd.Unprotect modSecurity.SHEET_PASS()

    lr.Range.Cells(1, 2).NumberFormat = "@"
    lr.Range.Cells(1, 2).Value = prodName
    lr.Range.Cells(1, 3).Value = catVal
    lr.Range.Cells(1, 4).Value = unitVal
    lr.Range.Cells(1, 5).NumberFormat = "#,##0.00"
    lr.Range.Cells(1, 5).HorizontalAlignment = xlRight
    lr.Range.Cells(1, 5).Value = priceVal
    lr.Range.Cells(1, 6).HorizontalAlignment = xlCenter
    lr.Range.Cells(1, 6).Value = statusVal
    lr.Range.Cells(1, 7).Formula = "=SUMIFS('07_Bill_Items_DB'!$I$7:$I$15002,'07_Bill_Items_DB'!$G$7:$G$15002,E" & rowNum & ")"
    lr.Range.Cells(1, 7).NumberFormat = "#,##0.00"
    lr.Range.Cells(1, 7).HorizontalAlignment = xlRight
    lr.Range.Locked = True
    lr.Range.Range("A1:F1").FormulaHidden = False
    lr.Range.Cells(1, 7).FormulaHidden = True
    If (rowNum Mod 2) = 0 Then
        lr.Range.Interior.Color = RGB(248, 250, 252)
    Else
        lr.Range.Interior.Color = RGB(255, 255, 255)
    End If

    wsProd.Range("AC8").Value = 0
    wsProd.Range("E8:H8").ClearContents
    wsProd.Range("I8").Value = "Active"
    wsProd.Range("D6").Value = "ADD / EDIT PRODUCT (Read-Only Grid Below — Use Form Above or Select Row + 'Edit Selected')"
    wsProd.Range("D6:J6").Interior.Color = RGB(255, 241, 232)

    If wasProt Then modSecurity.ProtectSheetUIOnly wsProd
    Application.Calculate

    If StrComp(statusVal, "Inactive", vbTextCompare) = 0 And StrComp(oldStat, "Inactive", vbTextCompare) <> 0 Then
        modSecurity.LogAudit "Products", "PRODUCT_DEACTIVATED", "Code:" & pCode & " | " & prodName
    Else
        modSecurity.LogAudit "Products", "PRODUCT_UPDATED", "Code:" & pCode & " | " & oldName & "->" & prodName & " | Rate:" & Format(oldPrice, "#,##0.00") & "->" & Format(priceVal, "#,##0.00") & " [" & statusVal & "]"
    End If
    modBackupVersion.SafeAutoSaveWorkbook

    MsgBox "Product updated cleanly!" & vbCrLf & _
           "Code: " & pCode & " | Name: " & prodName & vbCrLf & _
           "Price: " & Format(priceVal, "#,##0.00") & " | Status: " & statusVal, vbInformation, "Product Updated"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsProd Is Nothing And wasProt And Not wsProd.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsProd
    End If
    MsgBox "Error in UpdateSelectedProduct (" & Err.Number & "): " & Err.Description, vbCritical, "Update Product Error"
End Sub


Public Sub ClearProductForm()
    On Error GoTo ErrHandler
    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")
    Dim wasProt As Boolean
    wasProt = wsProd.ProtectContents
    If wasProt Then wsProd.Unprotect modSecurity.SHEET_PASS()

    wsProd.Range("AC8").Value = 0
    wsProd.Range("E8:H8").ClearContents
    wsProd.Range("I8").Value = "Active"
    wsProd.Range("D6").Value = "ADD / EDIT PRODUCT (Read-Only Grid Below — Use Form Above or Select Row + 'Edit Selected')"
    wsProd.Range("D6:J6").Interior.Color = RGB(255, 241, 232)

    If wasProt Then modSecurity.ProtectSheetUIOnly wsProd
    wsProd.Range("E8").Select
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsProd Is Nothing And wasProt And Not wsProd.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsProd
    End If
End Sub


Private Function ColNumToLetter(ByVal colNum As Long) As String
    Dim n As Long
    Dim c As String
    n = colNum
    c = ""
    Do While n > 0
        Dim remVal As Long
        remVal = (n - 1) Mod 26
        c = Chr(65 + remVal) & c
        n = (n - 1) \ 26
    Loop
    ColNumToLetter = c
End Function


Public Sub GenerateDynamicTopsheet()
    On Error GoTo ErrHandler

    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim wsTop As Worksheet
    Dim wsReg As Worksheet
    Dim wsItems As Worksheet
    Dim wsProd As Worksheet
    Set wsTop = ThisWorkbook.Worksheets("04_Topsheet")
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsItems = ThisWorkbook.Worksheets("07_Bill_Items_DB")
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")

    Dim wasProtTop As Boolean
    wasProtTop = wsTop.ProtectContents
    If wasProtTop Then wsTop.Unprotect modSecurity.SHEET_PASS()

    Dim custStr As String
    Dim yrStr As String
    Dim moStr As String
    Dim targetMonth As String

    Const SB_OFF As Long = 3
    custStr = Trim(CStr(wsTop.Range("E8").Value & ""))
    yrStr = Trim(CStr(wsTop.Range("L8").Value & ""))
    moStr = Trim(CStr(wsTop.Range("N8").Value & ""))
    targetMonth = Trim(moStr & " " & yrStr)

    ' Reset output grid cleanly (Rows 10:150, Cols D:W; plus clear any stale formulas in R10:S260)
    wsTop.Columns("D:W").Hidden = False
    With wsTop.Range("D10:W150")
        .UnMerge
        .ClearContents
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Color = RGB(0, 0, 0)
        .Font.Bold = False
        .Font.Italic = False
        .WrapText = False
        .IndentLevel = 0
        Dim ed As Variant
        For Each ed In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            .Borders(CLng(ed)).LineStyle = xlNone
        Next ed
    End With
    wsTop.Range("R10:S260").ClearContents

    ' Build Product Master lookup (name -> code)
    Dim lastProdMasterRow As Long
    lastProdMasterRow = wsProd.Cells(wsProd.Rows.Count, "E").End(xlUp).Row

    ' Collect matching bills from 06_Bill_Register and aggregate by Vehicle / Gari No.
    Dim lastRegRow As Long
    lastRegRow = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If lastRegRow < 7 Then lastRegRow = 7

    Dim memoArr() As String
    Dim memoToVeh() As Long
    Dim billCount As Long
    billCount = 0

    Dim vehArr() As String
    Dim indentArr() As Double
    Dim gtArr() As Double
    Dim vehCount As Long
    vehCount = 0
    Dim dictVehIdx As Object
    Set dictVehIdx = CreateObject("Scripting.Dictionary")

    Dim r As Long
    For r = 7 To lastRegRow
        If Trim(CStr(wsReg.Cells(r, "D").Value & "")) <> "" Then
            wsReg.Cells(r, "F").Calculate
            wsReg.Cells(r, "N").Calculate
            If Trim(CStr(wsReg.Cells(r, "G").Value & "")) = custStr And _
               StrComp(Trim(CStr(wsReg.Cells(r, "F").Value & "")), targetMonth, vbTextCompare) = 0 Then
                Dim mNo As String, vRaw As String, vKey As String
                Dim bInd As Double, bGt As Double
                mNo = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
                vRaw = Trim(CStr(wsReg.Cells(r, "I").Value & ""))
                If vRaw = "" Then
                    vRaw = mNo
                    vKey = "MEMO:" & UCase(mNo)
                Else
                    vKey = "VEH:" & UCase(vRaw)
                End If
                bInd = Val(wsReg.Cells(r, "J").Value)
                bGt = Val(wsReg.Cells(r, "N").Value)

                Dim vIdx As Long
                If dictVehIdx.Exists(vKey) Then
                    vIdx = CLng(dictVehIdx(vKey))
                Else
                    vehCount = vehCount + 1
                    ReDim Preserve vehArr(1 To vehCount)
                    ReDim Preserve indentArr(1 To vehCount)
                    ReDim Preserve gtArr(1 To vehCount)
                    vehArr(vehCount) = vRaw
                    indentArr(vehCount) = 0
                    gtArr(vehCount) = 0
                    dictVehIdx(vKey) = vehCount
                    vIdx = vehCount
                End If
                indentArr(vIdx) = indentArr(vIdx) + bInd
                gtArr(vIdx) = gtArr(vIdx) + bGt

                billCount = billCount + 1
                ReDim Preserve memoArr(1 To billCount)
                ReDim Preserve memoToVeh(1 To billCount)
                memoArr(billCount) = mNo
                memoToVeh(billCount) = vIdx
            End If
        End If
    Next r

    ' Collect unique active products (up to 15) across matching bills from 07_Bill_Items_DB
    Dim prodCodes() As Long
    Dim prodNames() As String
    Dim prodCount As Long
    prodCount = 0

    Dim qtyMatrix() As Double
    If vehCount > 0 Then
        ReDim qtyMatrix(1 To vehCount, 1 To 15)
    End If

    Dim lastItemRow As Long
    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row
    Dim i As Long
    Dim p As Long

    If billCount > 0 And lastItemRow >= 7 Then
        For r = 7 To lastItemRow
            Dim itemMemo As String
            itemMemo = Trim(CStr(wsItems.Cells(r, "E").Value & ""))
            Dim bIdx As Long
            bIdx = 0
            For i = 1 To billCount
                If StrComp(memoArr(i), itemMemo, vbTextCompare) = 0 Then
                    bIdx = i
                    Exit For
                End If
            Next i

            If bIdx > 0 Then
                Dim targetVRow As Long
                targetVRow = memoToVeh(bIdx)
                Dim pName As String
                Dim pCode As Long
                pName = Trim(CStr(wsItems.Cells(r, "G").Value & ""))
                pCode = CLng(Val(wsItems.Cells(r, "F").Value))
                If pCode = 0 And pName <> "" Then
                    Dim pr As Long
                    For pr = 12 To lastProdMasterRow
                        If StrComp(Trim(CStr(wsProd.Cells(pr, "E").Value & "")), pName, vbTextCompare) = 0 Then
                            pCode = CLng(Val(wsProd.Cells(pr, "D").Value))
                            Exit For
                        End If
                    Next pr
                End If

                If pName <> "" Then
                    Dim pIdx As Long
                    pIdx = 0
                    For p = 1 To prodCount
                        If StrComp(prodNames(p), pName, vbTextCompare) = 0 Then
                            pIdx = p
                            Exit For
                        End If
                    Next p

                    If pIdx = 0 And prodCount < 15 Then
                        prodCount = prodCount + 1
                        ReDim Preserve prodCodes(1 To prodCount)
                        ReDim Preserve prodNames(1 To prodCount)
                        prodCodes(prodCount) = pCode
                        prodNames(prodCount) = pName
                        pIdx = prodCount
                    End If

                    If pIdx > 0 Then
                        qtyMatrix(targetVRow, pIdx) = qtyMatrix(targetVRow, pIdx) + Val(wsItems.Cells(r, "I").Value)
                    End If
                End If
            End If
        Next r
    End If

    ' Sort active products ascending by Product Code (then Product Name)
    Dim origIdx() As Long
    If prodCount > 1 Then
        ReDim origIdx(1 To prodCount)
        For p = 1 To prodCount
            origIdx(p) = p
        Next p
        Dim j As Long
        For i = 1 To prodCount - 1
            For j = i + 1 To prodCount
                Dim doSwap As Boolean
                doSwap = False
                If prodCodes(j) < prodCodes(i) Then
                    doSwap = True
                ElseIf prodCodes(j) = prodCodes(i) And StrComp(prodNames(j), prodNames(i), vbTextCompare) < 0 Then
                    doSwap = True
                End If
                If doSwap Then
                    Dim tmpC As Long, tmpN As String, tmpI As Long
                    tmpC = prodCodes(i): prodCodes(i) = prodCodes(j): prodCodes(j) = tmpC
                    tmpN = prodNames(i): prodNames(i) = prodNames(j): prodNames(j) = tmpN
                    tmpI = origIdx(i): origIdx(i) = origIdx(j): origIdx(j) = tmpI
                End If
            Next j
        Next i
    ElseIf prodCount = 1 Then
        ReDim origIdx(1 To 1)
        origIdx(1) = 1
    End If

    Dim totalCol As Long
    Dim maxPrintCol As Long
    Dim maxPrintLtr As String
    Dim vehEndCol As Long
    Dim vehEndLtr As String
    Dim indentCol As Long
    Dim indentColLtr As String
    Dim prodStartCol As Long
    Dim actualTotalCol As Long
    Dim actualTotalLtr As String
    Dim hdrMidEndCol As Long
    Dim hdrMidEndLtr As String
    Dim rightLogoCol As Long
    Dim rightLogoLtr As String

    totalCol = SB_OFF + 4 + prodCount
    maxPrintCol = IIf(totalCol > SB_OFF + 11, totalCol, SB_OFF + 11)
    maxPrintLtr = ColNumToLetter(maxPrintCol)
    vehEndCol = SB_OFF + 2 + IIf(totalCol < maxPrintCol, maxPrintCol - totalCol, 0)
    vehEndLtr = ColNumToLetter(vehEndCol)
    indentCol = vehEndCol + 1
    indentColLtr = ColNumToLetter(indentCol)
    prodStartCol = vehEndCol + 2
    actualTotalCol = maxPrintCol
    actualTotalLtr = maxPrintLtr
    hdrMidEndCol = maxPrintCol - 2
    hdrMidEndLtr = ColNumToLetter(hdrMidEndCol)
    rightLogoCol = maxPrintCol - 1
    rightLogoLtr = ColNumToLetter(rightLogoCol)

    ' Set proportional column widths matching exact full printable width (starting at Col D)
    wsTop.Columns("D").ColumnWidth = 11.0
    If prodCount >= 7 Then
        wsTop.Columns("E").ColumnWidth = 24.0
        For p = SB_OFF + 3 To maxPrintCol - 1
            wsTop.Columns(p).ColumnWidth = 11.5
        Next p
        wsTop.Columns(maxPrintCol).ColumnWidth = 15.0
    Else
        wsTop.Columns("E").ColumnWidth = 12.5
        wsTop.Columns("F").ColumnWidth = 11.5
        For p = SB_OFF + 4 To SB_OFF + 9
            wsTop.Columns(p).ColumnWidth = 11.5
        Next p
        wsTop.Columns("M").ColumnWidth = 12.0
        wsTop.Columns("N").ColumnWidth = 15.0
    End If
    If maxPrintCol < SB_OFF + 20 Then
        wsTop.Columns(maxPrintCol + 1).ColumnWidth = 2.5
        For p = maxPrintCol + 2 To SB_OFF + 20
            wsTop.Columns(p).ColumnWidth = IIf(p <= maxPrintCol + 3, 12.0, 8.5)
        Next p
    End If

    ' Strict 4-Tier Corporate Print Header (Rows 3-6) between Left Logo (D3:E6) & Right Logo (rightLogo..maxPrintCol)
    wsTop.Rows(3).RowHeight = 25.0
    wsTop.Rows(4).RowHeight = 19.0
    wsTop.Rows(5).RowHeight = 22.0
    wsTop.Rows(6).RowHeight = 22.0
    wsTop.Range("D3:W6").UnMerge
    wsTop.Range("D3:E6").ClearContents
    wsTop.Range(rightLogoLtr & "3:W6").ClearContents
    wsTop.Range("D7:W7").UnMerge
    wsTop.Range("D7:W7").ClearContents
    wsTop.Range("D9:W9").UnMerge
    wsTop.Range("D9:W9").ClearContents
    Dim spEd As Variant
    For Each spEd In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        wsTop.Range("D7:W7").Borders(CLng(spEd)).LineStyle = xlNone
        wsTop.Range("D9:W9").Borders(CLng(spEd)).LineStyle = xlNone
        wsTop.Range("D3:W6").Borders(CLng(spEd)).LineStyle = xlNone
        wsTop.Range("D8:W8").Borders(CLng(spEd)).LineStyle = xlNone
    Next spEd
    With wsTop.Range("E3:E6").Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(203, 213, 225)
    End With
    With wsTop.Range(rightLogoLtr & "3:" & rightLogoLtr & "6").Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(203, 213, 225)
    End With

    wsTop.Rows(3).RowHeight = 24.0
    wsTop.Range("F3:" & hdrMidEndLtr & "3").Merge
    wsTop.Range("F3").Formula = "=IFERROR(INDEX(Settings!$F$43:$F$50,MATCH('03_Credit_Memo'!$R$37,Settings!$E$43:$E$50,0)),Settings!F6)"
    With wsTop.Range("F3:" & hdrMidEndLtr & "3")
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    wsTop.Rows(4).RowHeight = 28.0
    wsTop.Range("F4:" & hdrMidEndLtr & "4").Merge
    wsTop.Range("F4").Formula = "=IF(TRIM(Settings!F18)<>"""",Settings!F18&CHAR(10),"""")&IFERROR(INDEX(Settings!$G$43:$G$50,MATCH('03_Credit_Memo'!$R$37,Settings!$E$43:$E$50,0)),Settings!F7)"
    With wsTop.Range("F4:" & hdrMidEndLtr & "4")
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 9.5
        .Font.Bold = False
        .Font.Color = RGB(51, 65, 85)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    wsTop.Rows(5).RowHeight = 28.0
    wsTop.Range("F5:" & hdrMidEndLtr & "5").Merge
    wsTop.Range("F5").Formula = "=IFERROR(INDEX(Settings!$H$43:$H$50,MATCH('03_Credit_Memo'!$R$37,Settings!$E$43:$E$50,0)),Settings!F8&""  |  ""&Settings!F9&CHAR(10)&""TIN: ""&Settings!F10&""  •  BIN: ""&Settings!F11&IF(TRIM(Settings!F19)<>"""",""  •  Trade License: ""&Settings!F19,""""))"
    With wsTop.Range("F5:" & hdrMidEndLtr & "5")
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 9.0
        .Font.Color = RGB(71, 85, 105)
        .WrapText = True
        .ShrinkToFit = False
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    wsTop.Rows(6).RowHeight = 22.0
    wsTop.Range("F6:" & hdrMidEndLtr & "6").Merge
    wsTop.Range("F6").Value = "CUSTOMER BILL TOPSHEET"
    With wsTop.Range("F6:" & hdrMidEndLtr & "6")
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 13
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    With wsTop.Range("D3:" & maxPrintLtr & "6")
        .Interior.Color = RGB(255, 255, 255)
        .Borders(xlEdgeBottom).LineStyle = xlNone
    End With
    With wsTop.Range("D6:" & maxPrintLtr & "6").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(0, 0, 0)
    End With

    ' Re-center Logo_Left (D3:E6) and Logo_Right (rightLogo..maxPrintCol) if present without touching PrintObject
    On Error Resume Next
    Dim shLogo As Shape, rBox As Range, mw As Double, mh As Double
    Set shLogo = Nothing
    Set shLogo = wsTop.Shapes("Logo_Left")
    If Not shLogo Is Nothing Then
        Set rBox = wsTop.Range("D3:E6")
        mw = WorksheetFunction.Min(110#, rBox.Width - 10#)
        mh = rBox.Height - 8#
        If mw > 10# And mh > 10# Then
            shLogo.LockAspectRatio = msoTrue
            shLogo.Width = mw
            If shLogo.Height > mh Then shLogo.Height = mh
            shLogo.Left = rBox.Left + (rBox.Width - shLogo.Width) / 2#
            shLogo.Top = rBox.Top + (rBox.Height - shLogo.Height) / 2#
        End If
    End If
    Set shLogo = Nothing
    Set shLogo = wsTop.Shapes("Logo_Right")
    If Not shLogo Is Nothing Then
        Set rBox = wsTop.Range(rightLogoLtr & "3:" & maxPrintLtr & "6")
        mw = WorksheetFunction.Min(110#, rBox.Width - 10#)
        mh = rBox.Height - 8#
        If mw > 10# And mh > 10# Then
            shLogo.LockAspectRatio = msoTrue
            shLogo.Width = mw
            If shLogo.Height > mh Then shLogo.Height = mh
            shLogo.Left = rBox.Left + (rBox.Width - shLogo.Width) / 2#
            shLogo.Top = rBox.Top + (rBox.Height - shLogo.Height) / 2#
        End If
    End If
    On Error GoTo ErrHandler

    ' Clean full-width Filter Strip (Row 8)
    wsTop.Rows(7).RowHeight = 6.0
    wsTop.Rows(9).RowHeight = 6.0
    wsTop.Range("D8").Value = "Cust ID:"
    wsTop.Range("D8").IndentLevel = 1
    wsTop.Range("D8").HorizontalAlignment = xlLeft
    wsTop.Range("F8").Value = "Customer:"
    wsTop.Range("F8").HorizontalAlignment = xlRight
    wsTop.Range("G8:J8").Merge
    wsTop.Range("G8").Formula = "=IF(E8="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(E8,'08_Customer_Master'!$D$11:$D$502,0)),""Not Found""))"
    With wsTop.Range("G8:J8")
        .WrapText = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
    End With
    wsTop.Rows(8).RowHeight = IIf(Len(Trim(CStr(wsTop.Range("G8").Value & ""))) > 36, 30.0, 24.0)
    With wsTop.Range("D8:" & maxPrintLtr & "8")
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(203, 213, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = RGB(203, 213, 225)
    End With

    ' Table Header Row 10 across exact full width D..maxPrintLtr
    wsTop.Rows(10).RowHeight = 30.0
    wsTop.Range("D10").Value = "SL No."
    wsTop.Range("D10").HorizontalAlignment = xlCenter
    If vehEndCol > SB_OFF + 2 Then
        wsTop.Range("E10:" & vehEndLtr & "10").Merge
    End If
    wsTop.Range("E10").Value = "Gari / Vehicle No."
    wsTop.Range("E10:" & vehEndLtr & "10").HorizontalAlignment = xlLeft
    wsTop.Range("E10").IndentLevel = 1
    wsTop.Cells(10, indentCol).Value = "Total Indent"
    wsTop.Cells(10, indentCol).HorizontalAlignment = xlRight
    For p = 1 To prodCount
        With wsTop.Cells(10, prodStartCol + p - 1)
            .Value = prodNames(p)
            .HorizontalAlignment = xlRight
            .WrapText = True
        End With
    Next p
    wsTop.Cells(10, actualTotalCol).Value = "Total Amount"
    wsTop.Cells(10, actualTotalCol).HorizontalAlignment = xlRight

    With wsTop.Range("D10:" & maxPrintLtr & "10")
        .Interior.Color = RGB(243, 244, 246)
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(0, 0, 0)
    End With

    ' Product Code Sub-Row 11 (Code > aligned right beside Product 1)
    wsTop.Rows(11).RowHeight = 18.0
    If vehEndCol > SB_OFF + 2 Then
        wsTop.Range("E11:" & vehEndLtr & "11").Merge
    End If
    wsTop.Cells(11, indentCol).Value = "Code >"
    wsTop.Cells(11, indentCol).HorizontalAlignment = xlRight
    For p = 1 To prodCount
        With wsTop.Cells(11, prodStartCol + p - 1)
            .Value = prodCodes(p)
            .NumberFormat = "0"
            .HorizontalAlignment = xlRight
        End With
    Next p
    With wsTop.Range("D11:" & maxPrintLtr & "11")
        .Font.Size = 8.5
        .Font.Color = RGB(75, 85, 99)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = RGB(209, 213, 219)
    End With

    ' Data Rows (starting Row 12)
    Dim lastDataRow As Long
    Dim totalRow As Long
    If vehCount = 0 Then
        wsTop.Rows(12).RowHeight = 26.0
        wsTop.Range("D12:" & maxPrintLtr & "12").Merge
        wsTop.Range("D12").Value = "No bills recorded for Customer ID '" & custStr & "' in " & targetMonth & "."
        wsTop.Range("D12").Font.Size = 9.5
        wsTop.Range("D12").Font.Italic = True
        wsTop.Range("D12").Font.Color = RGB(75, 85, 99)
        wsTop.Range("D12").HorizontalAlignment = xlCenter
        wsTop.Range("D12").VerticalAlignment = xlCenter
        lastDataRow = 12
        totalRow = 13
    Else
        For i = 1 To vehCount
            r = 11 + i
            wsTop.Rows(r).RowHeight = IIf(Len(vehArr(i)) > 36 And prodCount >= 7, 30.0, 23.0)
            wsTop.Cells(r, SB_OFF + 1).Value = i
            wsTop.Cells(r, SB_OFF + 1).NumberFormat = "0"
            wsTop.Cells(r, SB_OFF + 1).HorizontalAlignment = xlCenter

            If vehEndCol > SB_OFF + 2 Then
                wsTop.Range("E" & r & ":" & vehEndLtr & r).Merge
            End If
            wsTop.Cells(r, SB_OFF + 2).Value = vehArr(i)
            wsTop.Range("E" & r & ":" & vehEndLtr & r).HorizontalAlignment = xlLeft
            wsTop.Range("E" & r & ":" & vehEndLtr & r).WrapText = True
            wsTop.Cells(r, SB_OFF + 2).IndentLevel = 1

            wsTop.Cells(r, indentCol).Value = indentArr(i)
            wsTop.Cells(r, indentCol).NumberFormat = "#,##0"
            wsTop.Cells(r, indentCol).HorizontalAlignment = xlRight

            For p = 1 To prodCount
                Dim qVal As Double
                qVal = qtyMatrix(i, origIdx(p))
                With wsTop.Cells(r, prodStartCol + p - 1)
                    If qVal > 0 Then
                        .Value = qVal
                    Else
                        .Value = ""
                    End If
                    .NumberFormat = "#,##0.00"
                    .HorizontalAlignment = xlRight
                End With
            Next p

            With wsTop.Cells(r, actualTotalCol)
                .Value = gtArr(i)
                .NumberFormat = "#,##0.00"
                .HorizontalAlignment = xlRight
                .Font.Bold = True
            End With

            With wsTop.Range("D" & r & ":" & maxPrintLtr & r)
                .Font.Size = 11
                .Font.Color = RGB(0, 0, 0)
                .VerticalAlignment = xlCenter
                If i < vehCount Then
                    .Borders(xlEdgeBottom).LineStyle = xlContinuous
                    .Borders(xlEdgeBottom).Weight = xlThin
                    .Borders(xlEdgeBottom).Color = RGB(229, 231, 235)
                End If
            End With
        Next i
        lastDataRow = 11 + vehCount
        totalRow = lastDataRow + 1
    End If

    ' Totals Row across exact full width D..maxPrintLtr
    wsTop.Rows(totalRow).RowHeight = 26.0
    wsTop.Range("D" & totalRow & ":" & vehEndLtr & totalRow).Merge
    wsTop.Range("D" & totalRow).Value = "Total:"
    wsTop.Range("D" & totalRow).HorizontalAlignment = xlLeft
    wsTop.Range("D" & totalRow).IndentLevel = 1

    If vehCount > 0 Then
        wsTop.Cells(totalRow, indentCol).Formula = "=SUM(" & indentColLtr & "12:" & indentColLtr & lastDataRow & ")"
        For p = 1 To prodCount
            Dim pLtr As String
            pLtr = ColNumToLetter(prodStartCol + p - 1)
            wsTop.Cells(totalRow, prodStartCol + p - 1).Formula = "=SUM(" & pLtr & "12:" & pLtr & lastDataRow & ")"
            wsTop.Cells(totalRow, prodStartCol + p - 1).NumberFormat = "#,##0.00"
            wsTop.Cells(totalRow, prodStartCol + p - 1).HorizontalAlignment = xlRight
        Next p
        wsTop.Cells(totalRow, actualTotalCol).Formula = "=SUM(" & actualTotalLtr & "12:" & actualTotalLtr & lastDataRow & ")"
    Else
        wsTop.Cells(totalRow, indentCol).Value = 0
        wsTop.Cells(totalRow, actualTotalCol).Value = 0
    End If
    wsTop.Cells(totalRow, indentCol).NumberFormat = "#,##0"
    wsTop.Cells(totalRow, indentCol).HorizontalAlignment = xlRight
    wsTop.Cells(totalRow, actualTotalCol).NumberFormat = "#,##0.00"
    wsTop.Cells(totalRow, actualTotalCol).HorizontalAlignment = xlRight

    With wsTop.Range("D" & totalRow & ":" & maxPrintLtr & totalRow)
        .Interior.Color = RGB(243, 244, 246)
        .Font.Size = 12.0
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
        .Borders(xlEdgeBottom).LineStyle = xlDouble
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(0, 0, 0)
    End With
    With wsTop.Range("D" & totalRow & ":" & vehEndLtr & totalRow)
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With

    ' Amount in Words Row (2 rows below Total, full width)
    Dim wordsRow As Long
    wordsRow = totalRow + 2
    wsTop.Rows(totalRow + 1).RowHeight = 10.0
    wsTop.Rows(wordsRow).RowHeight = 24.0
    wsTop.Range("D" & wordsRow & ":E" & wordsRow).Merge
    wsTop.Range("D" & wordsRow).Value = "Amount in Words:"
    With wsTop.Range("D" & wordsRow & ":E" & wordsRow)
        .Font.Size = 8.8
        .Font.Bold = True
        .Font.Color = RGB(75, 85, 99)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With

    wsTop.Range("F" & wordsRow & ":" & maxPrintLtr & wordsRow).Merge
    wsTop.Range("F" & wordsRow).Formula = "=IF(" & actualTotalLtr & totalRow & ">0, SpellTaka(" & actualTotalLtr & totalRow & "), """")"
    With wsTop.Range("F" & wordsRow & ":" & maxPrintLtr & wordsRow)
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Italic = True
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

    ' Signature & 15-day note aligned to exact full width (Note left w/ indent, Signature last 2 cols)
    Dim sigRow As Long
    sigRow = wordsRow + 3
    wsTop.Rows(wordsRow + 1).RowHeight = 10.0
    wsTop.Rows(wordsRow + 2).RowHeight = 16.0
    wsTop.Rows(sigRow).RowHeight = 22.0

    Dim noteEndCol As Long
    noteEndCol = maxPrintCol - 3
    If noteEndCol < SB_OFF + 3 Then noteEndCol = SB_OFF + 3
    wsTop.Range("D" & sigRow & ":" & ColNumToLetter(noteEndCol) & sigRow).Merge
    wsTop.Range("D" & sigRow).Value = "Note: Please verify and settle this monthly statement within 15 days of receipt."
    With wsTop.Range("D" & sigRow & ":" & ColNumToLetter(noteEndCol) & sigRow)
        .Font.Size = 9.0
        .Font.Italic = True
        .Font.Color = RGB(75, 85, 99)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = True
        .IndentLevel = 1
    End With

    Dim sigStartCol As Long
    sigStartCol = maxPrintCol - 1
    wsTop.Range(ColNumToLetter(sigStartCol) & sigRow & ":" & maxPrintLtr & sigRow).Merge
    wsTop.Range(ColNumToLetter(sigStartCol) & sigRow).Value = "Authorized Signature"
    With wsTop.Range(ColNumToLetter(sigStartCol) & sigRow & ":" & maxPrintLtr & sigRow)
        .Font.Size = 11.0
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
    End With

    Application.Calculation = prevCalc
    Application.Calculate
    wsTop.Range("D10:W150").Locked = True
    wsTop.Range("D10:W150").FormulaHidden = True

    With wsTop.PageSetup
        .PrintArea = "$D$3:$" & maxPrintLtr & "$" & sigRow
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        If sigRow <= 42 Then
            .FitToPagesTall = 1
            .PrintTitleRows = ""
        Else
            .FitToPagesTall = False
            .PrintTitleRows = "$3:$11"
        End If
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With
    ApplyBrandPrintFooter wsTop

    ' Keep non-print action buttons unclipped, sized generously, and immediately outside PrintArea
    Dim btnX As Double
    btnX = wsTop.Columns(maxPrintCol + 1).Left + 10#
    On Error Resume Next
    With wsTop.Shapes("btnGenerateTopsheet")
        .Left = btnX
        .Top = wsTop.Rows(8).Top + 0.5
        .Width = 132#
        .Height = 23#
        .Placement = xlFreeFloating
        .DrawingObject.PrintObject = False
    End With
    With wsTop.Shapes("btnPrintTopsheet")
        .Left = btnX
        .Top = wsTop.Rows(10).Top + 2#
        .Width = 132#
        .Height = 24#
        .Placement = xlFreeFloating
        .DrawingObject.PrintObject = False
    End With
    On Error GoTo ErrHandler

    If wasProtTop Then
        modSecurity.ProtectSheetUIOnly wsTop
    End If

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsTop Is Nothing And wasProtTop And Not wsTop.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsTop
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Error in GenerateDynamicTopsheet (" & Err.Number & "): " & Err.Description, vbCritical, "Topsheet Error"
End Sub


Public Function BrandPrintFooterText() As String
    Dim b As String
    b = "  " & ChrW(8226) & "  "
    BrandPrintFooterText = "Copyright " & ChrW(169) & " BuildX Pump Manager" & _
                           b & "Complete Filling Station Management." & _
                           b & "Developed by Md. Sohel Rana" & _
                           b & "WhatsApp: 01711-370852"
End Function

Public Sub ApplyBrandPrintFooter(ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    With ws.PageSetup
        .LeftFooter = ""
        .RightFooter = ""
        .CenterFooter = "&""Calibri,Italic""&9" & BrandPrintFooterText()
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
        If .BottomMargin < Application.InchesToPoints(0.35) Then
            .BottomMargin = Application.InchesToPoints(0.35)
        End If
    End With
End Sub

Public Sub SyncMemoDiscountRowVisibility(Optional ByVal ws As Worksheet = Nothing)
    On Error GoTo ErrHandler
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim wasProt As Boolean
    wasProt = modSecurity.UnprotectSheetTemp(ws)
    Dim shouldHide As Boolean
    shouldHide = (Val(ws.Range("R43").Value) <= 0.0001)
    If ws.Rows(38).Hidden <> shouldHide Then
        ws.Rows(38).Hidden = shouldHide
    End If
    With ws.Range("D35:J39")
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThin
        .Borders(xlEdgeLeft).Color = RGB(203, 213, 225)
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Weight = xlThin
        .Borders(xlEdgeRight).Color = RGB(203, 213, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = RGB(203, 213, 225)
    End With
    modSecurity.RestoreSheetUIOnly ws, wasProt
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not ws Is Nothing Then modSecurity.RestoreSheetUIOnly ws, wasProt
End Sub


Public Sub PrepareForCleanPrint(ByVal ws As Worksheet)
    On Error GoTo ErrHandler
    If ws Is Nothing Then Exit Sub
    ApplyBrandPrintFooter ws
    If ws.Name = "03_Credit_Memo" Then
        Dim wasProtMemo As Boolean
        wasProtMemo = modSecurity.UnprotectSheetTemp(ws)
        AdjustMemoWrapRowHeights ws
        ws.Range("M11:N15,E20:K34,F35:G35").Interior.Color = RGB(255, 255, 255)
        SyncMemoDiscountRowVisibility ws
        ws.PageSetup.BlackAndWhite = True
        modSecurity.RestoreSheetUIOnly ws, wasProtMemo
    ElseIf ws.Name = "04_Topsheet" Then
        ws.Range("E8,L8,N8").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "12_Customer_Ledger" Then
        ws.Range("E7,K7,L7").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "13_Due_Report" Then
        ws.Range("E10,G10").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "18_Daily_Summary_Report" Then
        ws.Range("F8").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "19_Discount_Ledger" Then
        ws.PageSetup.BlackAndWhite = True
    End If
ErrHandler:
End Sub


Public Sub RestoreInputHighlights(ByVal ws As Worksheet)
    On Error GoTo ErrHandler
    If ws Is Nothing Then Exit Sub
    Dim yellowCol As Long
    yellowCol = RGB(254, 249, 195) ' #FEF9C3
    If ws.Name = "03_Credit_Memo" Then
        Dim wasProtMemo As Boolean
        wasProtMemo = modSecurity.UnprotectSheetTemp(ws)
        SyncMemoDiscountRowVisibility ws
        ws.Range("M11:N14").Interior.Color = RGB(232, 238, 245) ' Locked non-input Pearl Slate
        ws.Range("L36:L37").Interior.Color = RGB(255, 255, 255)
        ws.Range("M15:N15,E20:K34,P20:P34,F35:G35,R43:S43").Interior.Color = yellowCol
        modSecurity.RestoreSheetUIOnly ws, wasProtMemo
    ElseIf ws.Name = "04_Topsheet" Then
        ws.Range("E8,L8,N8").Interior.Color = yellowCol
    ElseIf ws.Name = "12_Customer_Ledger" Then
        ws.Range("E7,K7,L7").Interior.Color = yellowCol
    ElseIf ws.Name = "13_Due_Report" Then
        ws.Range("E10,G10").Interior.Color = yellowCol
    ElseIf ws.Name = "18_Daily_Summary_Report" Then
        ws.Range("F8").Interior.Color = yellowCol
    End If
ErrHandler:
End Sub


Public Sub RestoreAllPrintHighlights()
    On Error Resume Next
    RestoreInputHighlights ThisWorkbook.Worksheets("03_Credit_Memo")
    RestoreInputHighlights ThisWorkbook.Worksheets("04_Topsheet")
    RestoreInputHighlights ThisWorkbook.Worksheets("12_Customer_Ledger")
    RestoreInputHighlights ThisWorkbook.Worksheets("13_Due_Report")
    RestoreInputHighlights ThisWorkbook.Worksheets("18_Daily_Summary_Report")
    RestoreInputHighlights ThisWorkbook.Worksheets("19_Discount_Ledger")
End Sub


Public Sub PrintCreditMemo()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    wsMemo.Activate

    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating

    PrepareForCleanPrint wsMemo
    Application.Calculate
    With wsMemo.PageSetup
        .PrintArea = "$D$3:$N$49"
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With

    ' Temporarily show Ribbon & exit FullScreen ONLY during PrintPreview so native Print/Close controls work
    On Error Resume Next
    Application.DisplayFullScreen = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    On Error GoTo ErrHandler

    Application.ScreenUpdating = True
    On Error Resume Next
    wsMemo.PrintPreview EnableChanges:=False
    Dim pvErrNum As Long, pvErrDesc As String
    pvErrNum = Err.Number
    pvErrDesc = Err.Description
    Err.Clear
    On Error GoTo ErrHandler

    RestoreInputHighlights wsMemo
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = prevScreen

    If pvErrNum <> 0 Then
        MsgBox "Print Preview could not be opened (" & pvErrNum & "): " & pvErrDesc & vbCrLf & vbCrLf & _
               "Tip: Install/select a default printer or click 'Export Print PDF' instead.", vbExclamation, "Print Preview"
    Else
        modSecurity.LogAudit "CreditMemo", "BILL_PREVIEWED", Trim(CStr(wsMemo.Range("M12").Value & "")) & " | " & Trim(CStr(wsMemo.Range("F12").Value & ""))
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    RestoreInputHighlights ThisWorkbook.Worksheets("03_Credit_Memo")
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = True
    MsgBox "Error in PrintCreditMemo (" & Err.Number & "): " & Err.Description, vbCritical, "Print Preview Error"
End Sub


Public Sub PrintTopsheetPreview()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Dashboard") Then Exit Sub

    Dim wsTop As Worksheet
    Set wsTop = ThisWorkbook.Worksheets("04_Topsheet")
    wsTop.Activate

    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating

    PrepareForCleanPrint wsTop
    Application.Calculate
    With wsTop.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .CenterHorizontally = True
        .BlackAndWhite = True
    End With

    ' Temporarily show Ribbon & exit FullScreen ONLY during PrintPreview so native Print/Close controls work
    On Error Resume Next
    Application.DisplayFullScreen = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    On Error GoTo ErrHandler

    Application.ScreenUpdating = True
    On Error Resume Next
    wsTop.PrintPreview EnableChanges:=False
    Dim pvErrNum As Long, pvErrDesc As String
    pvErrNum = Err.Number
    pvErrDesc = Err.Description
    Err.Clear
    On Error GoTo ErrHandler

    RestoreInputHighlights wsTop
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = prevScreen

    If pvErrNum <> 0 Then
        MsgBox "Print Preview could not be opened (" & pvErrNum & "): " & pvErrDesc, vbExclamation, "Topsheet Preview"
    Else
        modSecurity.LogAudit "Topsheet", "TOPSHEET_PREVIEWED", Trim(CStr(wsTop.Range("E8").Value & "")) & " | " & Trim(CStr(wsTop.Range("N8").Value & "")) & " " & Trim(CStr(wsTop.Range("L8").Value & ""))
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    RestoreInputHighlights ThisWorkbook.Worksheets("04_Topsheet")
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = True
    MsgBox "Error in PrintTopsheetPreview (" & Err.Number & "): " & Err.Description, vbCritical, "Topsheet Preview Error"
End Sub


Public Sub ExportMemoPDF()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    If ThisWorkbook.Path = "" Then
        MsgBox "Please save the workbook to disk before exporting to PDF.", vbExclamation, "Workbook Not Saved"
        Exit Sub
    End If

    Dim memoNo As String
    Dim custName As String
    memoNo = Trim(CStr(wsMemo.Range("M12").Value & ""))
    If memoNo = "" Then memoNo = "CreditMemo"

    custName = Trim(CStr(wsMemo.Range("F12").Value & ""))
    If custName = "" Or StrComp(custName, "Not Found", vbTextCompare) = 0 Then
        custName = "Customer"
    End If

    Dim pdfPath As String
    pdfPath = ThisWorkbook.Path & "\" & SanitizeFileName(memoNo) & "_" & SanitizeFileName(custName) & ".pdf"

    PrepareForCleanPrint wsMemo
    Application.Calculate
    With wsMemo.PageSetup
        .PrintArea = "$D$3:$N$49"
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With

    wsMemo.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=pdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
    RestoreInputHighlights wsMemo
    modSecurity.LogAudit "CreditMemo", "BILL_PDF_EXPORTED", memoNo & " | " & custName
    Exit Sub

ErrHandler:
    RestoreInputHighlights ThisWorkbook.Worksheets("03_Credit_Memo")
    MsgBox "Error in ExportMemoPDF (" & Err.Number & "): " & Err.Description, vbCritical, "PDF Export Error"
End Sub


Private Sub ClearMemoInputs(ByVal wsMemo As Worksheet)
    Dim r As Long
    wsMemo.Range("M11").MergeArea.ClearContents
    wsMemo.Range("M12").MergeArea.ClearContents
    wsMemo.Range("M13").MergeArea.ClearContents
    wsMemo.Range("M15").MergeArea.ClearContents
    wsMemo.Range("F35").MergeArea.ClearContents
    For r = 20 To 34
        wsMemo.Cells(r, "E").MergeArea.ClearContents
        wsMemo.Cells(r, "H").MergeArea.ClearContents
    Next r
    wsMemo.Range("K20:K34").ClearContents
    wsMemo.Range("P20:P34").ClearContents
    wsMemo.Range("L36:L37").Value = 0
    wsMemo.Range("R43").Value = 0
    wsMemo.Range("R7").MergeArea.ClearContents
    If Trim(CStr(wsMemo.Range("R37").Value & "")) = "" Then
        wsMemo.Range("R37").Value = "ACC-01"
    End If
    RefreshMemoOwnerInspector
    SyncMemoDiscountRowVisibility wsMemo
End Sub


Private Function SanitizeFileName(ByVal rawText As String) As String
    Dim badChars As Variant
    Dim ch As Variant
    Dim result As String

    result = Trim(rawText)
    result = Replace(result, vbCr, " ")
    result = Replace(result, vbLf, " ")
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In badChars
        result = Replace(result, CStr(ch), "-")
    Next ch
    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop
    If result = "" Then result = "Document"
    SanitizeFileName = result
End Function


Public Function SpellTaka(ByVal MyNumber As Double) As String
    On Error GoTo ErrHandler

    Dim isNegative As Boolean
    Dim absVal As Double
    Dim takaPart As Double
    Dim paisaPart As Long
    Dim takaWords As String
    Dim paisaWords As String
    Dim result As String

    If MyNumber < 0 Then
        isNegative = True
        absVal = Abs(MyNumber)
    Else
        isNegative = False
        absVal = MyNumber
    End If

    absVal = WorksheetFunction.Round(absVal, 2)
    takaPart = Int(absVal)
    paisaPart = CLng(WorksheetFunction.Round((absVal - takaPart) * 100#, 0))
    If paisaPart >= 100 Then
        takaPart = takaPart + 1
        paisaPart = paisaPart - 100
    End If

    If takaPart = 0 And paisaPart = 0 Then
        SpellTaka = "Zero Taka Only"
        Exit Function
    End If

    If takaPart > 0 Then
        takaWords = Trim(ConvertSouthAsianNumber(takaPart))
    End If
    If paisaPart > 0 Then
        paisaWords = Trim(ConvertTwoDigits(paisaPart))
    End If

    If takaPart > 0 And paisaPart > 0 Then
        result = takaWords & " Taka and " & paisaWords & " Paisa Only"
    ElseIf takaPart > 0 Then
        result = takaWords & " Taka Only"
    Else
        result = paisaWords & " Paisa Only"
    End If

    If isNegative Then
        result = "Minus " & result
    End If

    SpellTaka = result
    Exit Function

ErrHandler:
    SpellTaka = ""
End Function


Private Function ConvertSouthAsianNumber(ByVal n As Double) As String
    Dim parts As String
    Dim remVal As Double
    Dim crorePart As Double
    Dim lakhPart As Long
    Dim thousandPart As Long
    Dim hundredPart As Long
    Dim lastTwo As Long

    remVal = Int(n)
    If remVal = 0 Then
        ConvertSouthAsianNumber = ""
        Exit Function
    End If

    parts = ""
    If remVal >= 10000000# Then
        crorePart = Int(remVal / 10000000#)
        parts = Trim(ConvertSouthAsianNumber(crorePart)) & " Crore"
        remVal = remVal - crorePart * 10000000#
    End If

    If remVal >= 100000# Then
        lakhPart = CLng(Int(remVal / 100000#))
        parts = Trim(parts & " " & ConvertTwoDigits(lakhPart) & " Lakh")
        remVal = remVal - CDbl(lakhPart) * 100000#
    End If

    If remVal >= 1000# Then
        thousandPart = CLng(Int(remVal / 1000#))
        parts = Trim(parts & " " & ConvertTwoDigits(thousandPart) & " Thousand")
        remVal = remVal - CDbl(thousandPart) * 1000#
    End If

    If remVal >= 100# Then
        hundredPart = CLng(Int(remVal / 100#))
        parts = Trim(parts & " " & ConvertDigit(hundredPart) & " Hundred")
        remVal = remVal - CDbl(hundredPart) * 100#
    End If

    lastTwo = CLng(remVal)
    If lastTwo > 0 Then
        parts = Trim(parts & " " & ConvertTwoDigits(lastTwo))
    End If

    ConvertSouthAsianNumber = Trim(parts)
End Function


Private Function ConvertTwoDigits(ByVal num As Long) As String
    Dim tensWords As Variant
    Dim teensWords As Variant
    Dim t As Long
    Dim u As Long

    If num <= 0 Then
        ConvertTwoDigits = ""
        Exit Function
    ElseIf num < 10 Then
        ConvertTwoDigits = ConvertDigit(num)
        Exit Function
    ElseIf num < 20 Then
        teensWords = Array("Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", _
                           "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen")
        ConvertTwoDigits = CStr(teensWords(num - 10))
        Exit Function
    End If

    tensWords = Array("", "", "Twenty", "Thirty", "Forty", "Fifty", _
                      "Sixty", "Seventy", "Eighty", "Ninety")
    t = num \ 10
    u = num Mod 10
    If u > 0 Then
        ConvertTwoDigits = CStr(tensWords(t)) & " " & ConvertDigit(u)
    Else
        ConvertTwoDigits = CStr(tensWords(t))
    End If
End Function


Private Function ConvertDigit(ByVal d As Long) As String
    Dim onesWords As Variant
    onesWords = Array("", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine")
    If d >= 1 And d <= 9 Then
        ConvertDigit = CStr(onesWords(d))
    Else
        ConvertDigit = ""
    End If
End Function


Public Function PickDateValue(Optional ByVal initialDate As Variant = Empty) As Variant
    On Error GoTo ErrHandler
    gDateConfirmed = False
    If Not IsEmpty(initialDate) And IsDate(initialDate) Then
        gPickedDate = CDate(initialDate)
    Else
        gPickedDate = Date
    End If
    frmDatePicker.Show vbModal
    If gDateConfirmed And IsDate(gPickedDate) Then
        PickDateValue = CDate(gPickedDate)
    Else
        PickDateValue = Empty
    End If
    Exit Function
ErrHandler:
    PickDateValue = Empty
End Function


Public Sub PickDateForCell(ByVal targetCell As Range)
    On Error GoTo ErrHandler
    If targetCell Is Nothing Then Exit Sub
    Dim res As Variant
    res = PickDateValue(targetCell.Value)
    If IsEmpty(res) Then Exit Sub
    ApplyPickedDateToCell targetCell, CDate(res)
    Exit Sub
ErrHandler:
    MsgBox "Error picking date (" & Err.Number & "): " & Err.Description, vbExclamation, "Date Picker"
End Sub


Public Sub ApplyPickedDateToCell(ByVal targetCell As Range, ByVal dtVal As Date)
    On Error GoTo ErrHandler
    If targetCell Is Nothing Then Exit Sub

    Dim ws As Worksheet
    Set ws = targetCell.Worksheet
    Dim wasProt As Boolean
    wasProt = ws.ProtectContents
    If wasProt Then ws.Unprotect modSecurity.SHEET_PASS()

    targetCell.NumberFormat = "dd-mmm-yyyy"
    targetCell.Value = CDate(dtVal)

    If ws.Name = "03_Credit_Memo" And targetCell.Cells(1, 1).Address(False, False) = "M13" Then
        ws.Range("M14:N14").NumberFormat = "General"
        If Not ws.Range("M14").HasFormula Then
            ws.Range("M14").Formula = "=IF(M13="""","""",TEXT(M13,""mmmm yyyy""))"
        End If
        ws.Range("M14").Calculate
        ws.Range("R5").Calculate
    End If

    If wasProt Then
        modSecurity.ProtectSheetUIOnly ws
    End If
    Application.Calculate
    If ws.Name = "03_Credit_Memo" And targetCell.Cells(1, 1).Address(False, False) = "M13" Then
        modSecurity.LogAudit "CreditMemo", "BILL_DATE_UPDATED", "Date=" & Format(CDate(dtVal), "dd-mmm-yyyy")
    End If
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not ws Is Nothing And wasProt And Not ws.ProtectContents Then
        modSecurity.ProtectSheetUIOnly ws
    End If
    MsgBox "Error applying date (" & Err.Number & "): " & Err.Description, vbExclamation, "Date Picker"
End Sub


Public Sub PickMemoBillDate()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    wsMemo.Activate
    PickDateForCell wsMemo.Range("M13")
    Exit Sub
ErrHandler:
    MsgBox "Error setting bill date: " & Err.Description, vbExclamation, "Bill Date Picker"
End Sub


Public Sub OpenMemoCustomerSearch()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    ThisWorkbook.Worksheets("03_Credit_Memo").Activate
    frmCustomerSearch.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Customer Search (" & Err.Number & "): " & Err.Description, vbCritical, "Customer Search"
End Sub


Public Sub ApplyCustomerToCreditMemo(ByVal custIdVal As Variant)
    On Error GoTo ErrHandler
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim wasProt As Boolean
    wasProt = wsMemo.ProtectContents
    If wasProt Then wsMemo.Unprotect modSecurity.SHEET_PASS()

    Dim prevCust As String
    prevCust = Trim(CStr(wsMemo.Range("M11").Value & ""))
    If IsNumeric(custIdVal) Then
        wsMemo.Range("M11").Value = CLng(Val(custIdVal))
    Else
        wsMemo.Range("M11").Value = Trim(CStr(custIdVal & ""))
    End If
    Dim newCust As String
    newCust = Trim(CStr(wsMemo.Range("M11").Value & ""))
    If StrComp(prevCust, newCust, vbTextCompare) <> 0 Then
        wsMemo.Range("M15").MergeArea.ClearContents
        wsMemo.Range("R7").MergeArea.ClearContents
    End If

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If

    SyncCustomerTaxRates
    SyncMemoVehicleDropdown
    Application.Calculate
    wsMemo.Activate
    wsMemo.Range("M15").Select
    modSecurity.LogAudit "CreditMemo", "MEMO_CUSTOMER_SELECTED", "Cust:" & newCust
    Exit Sub
ErrHandler:
    Dim errNumCust As Long, errDescCust As String
    errNumCust = Err.Number
    errDescCust = Err.Description
    On Error Resume Next
    If Not wsMemo Is Nothing And wasProt And Not wsMemo.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
    MsgBox "Error applying customer (" & errNumCust & "): " & errDescCust, vbExclamation, "Apply Customer"
End Sub


Public Function FindSameMonthBills(ByVal custIdVal As Variant, ByVal refDate As Date, Optional ByVal excludeMemo As String = "") As Long
    On Error GoTo ErrHandler
    Dim wsReg As Worksheet
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Dim targetCust As String, targetYM As String, targetMonName As String
    targetCust = Trim(CStr(custIdVal & ""))
    targetYM = Format(refDate, "yyyy-mm")
    targetMonName = Format(refDate, "mmmm yyyy")

    Dim mList() As String, dList() As String, vList() As String, aList() As String, sList() As String
    Dim cnt As Long
    cnt = 0

    Dim lastReg As Long, r As Long
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If lastReg >= 7 Then
        For r = 7 To lastReg
            Dim mNo As String, rCust As String, rYM As String
            mNo = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
            rCust = Trim(CStr(wsReg.Cells(r, "G").Value & ""))
            If mNo <> "" And StrComp(rCust, targetCust, vbTextCompare) = 0 Then
                If excludeMemo = "" Or StrComp(mNo, excludeMemo, vbTextCompare) <> 0 Then
                    rYM = ""
                    If IsDate(wsReg.Cells(r, "E").Value) Then
                        rYM = Format(CDate(wsReg.Cells(r, "E").Value), "yyyy-mm")
                    ElseIf StrComp(Trim(CStr(wsReg.Cells(r, "F").Value & "")), targetMonName, vbTextCompare) = 0 Then
                        rYM = targetYM
                    End If
                    If StrComp(rYM, targetYM, vbTextCompare) = 0 Then
                        cnt = cnt + 1
                        ReDim Preserve mList(1 To cnt)
                        ReDim Preserve dList(1 To cnt)
                        ReDim Preserve vList(1 To cnt)
                        ReDim Preserve aList(1 To cnt)
                        ReDim Preserve sList(1 To cnt)
                        mList(cnt) = mNo
                        If IsDate(wsReg.Cells(r, "E").Value) Then
                            dList(cnt) = Format(CDate(wsReg.Cells(r, "E").Value), "dd-mmm-yyyy")
                        Else
                            dList(cnt) = Trim(CStr(wsReg.Cells(r, "F").Value & ""))
                        End If
                        vList(cnt) = Trim(CStr(wsReg.Cells(r, "I").Value & ""))
                        wsReg.Cells(r, "N").Calculate
                        aList(cnt) = Format(Val(wsReg.Cells(r, "N").Value), "#,##0.00")
                        sList(cnt) = Trim(CStr(wsReg.Cells(r, "Q").Value & ""))
                        If sList(cnt) = "" Then sList(cnt) = "Saved"
                    End If
                End If
            End If
        Next r
    End If

    If cnt > 0 Then
        Dim outArr() As String
        ReDim outArr(0 To cnt - 1, 0 To 4)
        Dim i As Long
        For i = 1 To cnt
            outArr(i - 1, 0) = mList(i)
            outArr(i - 1, 1) = dList(i)
            outArr(i - 1, 2) = vList(i)
            outArr(i - 1, 3) = aList(i)
            outArr(i - 1, 4) = sList(i)
        Next i
        gSameMonthMemoList = outArr
    Else
        gSameMonthMemoList = Empty
    End If
    FindSameMonthBills = cnt
    Exit Function
ErrHandler:
    gSameMonthMemoList = Empty
    FindSameMonthBills = 0
End Function


Public Function PromptSameMonthBillChoice(ByVal custIdVal As Variant, ByVal refDate As Date, Optional ByVal excludeMemo As String = "") As String
    On Error GoTo ErrHandler
    Dim hits As Long
    hits = FindSameMonthBills(custIdVal, refDate, excludeMemo)
    If hits = 0 Then
        PromptSameMonthBillChoice = "NEW"
        Exit Function
    End If

    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Dim cName As String, cidStr As String
    cidStr = Trim(CStr(custIdVal & ""))
    cName = ""
    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & "")), cidStr, vbTextCompare) = 0 Then
                cName = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
                Exit For
            End If
        Next r
    End If

    gSameMonthCustLabel = cidStr & IIf(cName <> "", " - " & cName, "")
    gSameMonthLabel = Format(refDate, "mmmm yyyy")
    gSameMonthAction = "CANCEL"
    gSameMonthSelectedMemo = ""

    frmSameMonthBillChoice.Show vbModal
    PromptSameMonthBillChoice = gSameMonthAction
    Exit Function
ErrHandler:
    PromptSameMonthBillChoice = "CANCEL"
End Function


Public Function MergeItemsIntoExistingBill(ByVal targetMemo As String, ByRef newNames() As String, ByRef newDescs() As String, _
                                           ByRef newQtys() As Double, ByRef newRates() As Double, ByVal newCount As Long, _
                                           ByVal addIndent As Double, ByVal sourceDailyRefs As String, ByVal newVeh As String) As Boolean
    On Error GoTo ErrHandler
    MergeItemsIntoExistingBill = False

    Dim wsMemo As Worksheet, wsReg As Worksheet, wsItems As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsItems = ThisWorkbook.Worksheets("07_Bill_Items_DB")

    Dim lastReg As Long, regRow As Long, r As Long
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    regRow = 0
    For r = 7 To lastReg
        If StrComp(Trim(CStr(wsReg.Cells(r, "D").Value & "")), Trim(targetMemo), vbTextCompare) = 0 Then
            regRow = r
            Exit For
        End If
    Next r
    If regRow = 0 Then
        MsgBox "Existing Memo '" & targetMemo & "' could not be located in 06_Bill_Register.", vbExclamation, "Merge Error"
        Exit Function
    End If

    ' Check differing VAT %, IT %, and Vehicle No. explicitly before modifying existing bill
    Dim oldVat As Double, oldIt As Double, newVat As Double, newIt As Double
    oldVat = Val(wsReg.Cells(regRow, "L").Value)
    oldIt = Val(wsReg.Cells(regRow, "O").Value)
    newVat = IIf(IsNumeric(wsMemo.Range("L36").Value) And Trim(CStr(wsMemo.Range("L36").Value & "")) <> "", Val(wsMemo.Range("L36").Value), 0#)
    newIt = IIf(IsNumeric(wsMemo.Range("L37").Value) And Trim(CStr(wsMemo.Range("L37").Value & "")) <> "", Val(wsMemo.Range("L37").Value), 0#)
    If newVat < 0# Or newVat > 0.5# Or newIt < 0# Or newIt > 0.5# Then
        MsgBox "VAT % / IT % on Credit Memo must be between 0.0% and 50.0% before merging.", vbExclamation, "Invalid Tax Rate"
        Exit Function
    End If
    Dim applyNewTax As Boolean
    applyNewTax = False
    If Abs(oldVat - newVat) > 0.0001 Or Abs(oldIt - newIt) > 0.0001 Then
        Dim taxResp As VbMsgBoxResult
        taxResp = MsgBox("Existing Memo '" & targetMemo & "' has VAT " & Format(oldVat, "0.0%") & " / IT " & Format(oldIt, "0.0%") & "," & vbCrLf & _
                         "while current entries have VAT " & Format(newVat, "0.0%") & " / IT " & Format(newIt, "0.0%") & "." & vbCrLf & vbCrLf & _
                         "Yes = Keep existing bill VAT/IT rates" & vbCrLf & _
                         "No = Update bill to new VAT/IT rates" & vbCrLf & _
                         "Cancel = Abort merge", vbQuestion + vbYesNoCancel, "Tax Rate Mismatch on Merge")
        If taxResp = vbCancel Then Exit Function
        applyNewTax = (taxResp = vbNo)
    End If

    Dim oldVeh As String, mergedVeh As String
    oldVeh = Trim(CStr(wsReg.Cells(regRow, "I").Value & ""))
    mergedVeh = oldVeh
    If Trim(newVeh) <> "" Then
        If oldVeh = "" Then
            mergedVeh = Trim(newVeh)
        ElseIf StrComp(oldVeh, Trim(newVeh), vbTextCompare) <> 0 Then
            Dim vehResp As VbMsgBoxResult
            vehResp = MsgBox("Existing Memo '" & targetMemo & "' is for Vehicle '" & oldVeh & "'," & vbCrLf & _
                             "but new supply specifies Vehicle '" & Trim(newVeh) & "'." & vbCrLf & vbCrLf & _
                             "Yes = Mark Vehicle as 'Multiple Vehicles'" & vbCrLf & _
                             "No = Keep existing Vehicle '" & oldVeh & "'" & vbCrLf & _
                             "Cancel = Abort merge", vbQuestion + vbYesNoCancel, "Vehicle Mismatch on Merge")
            If vehResp = vbCancel Then Exit Function
            If vehResp = vbYes Then mergedVeh = "Multiple Vehicles"
        End If
    End If

    ' Index 09_Product_Master Codes so product codes are preserved on all merged rows
    Dim dictProdCode As Object
    Set dictProdCode = CreateObject("Scripting.Dictionary")
    dictProdCode.CompareMode = 1
    Dim tblPM As ListObject
    Set tblPM = ThisWorkbook.Worksheets("09_Product_Master").ListObjects("tblProducts")
    If Not tblPM.DataBodyRange Is Nothing Then
        Dim rpIdx As Long
        For rpIdx = 1 To tblPM.DataBodyRange.Rows.Count
            Dim pmName As String
            pmName = Trim(CStr(tblPM.DataBodyRange.Cells(rpIdx, 2).Value & ""))
            If pmName <> "" Then dictProdCode(pmName) = tblPM.DataBodyRange.Cells(rpIdx, 1).Value
        Next rpIdx
    End If

    Dim mCodes() As Variant, mNames() As String, mDescs() As String, mQtys() As Double, mRates() As Double
    Dim mCount As Long
    mCount = 0

    Dim lastItemRow As Long
    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row
    If lastItemRow >= 7 Then
        For r = 7 To lastItemRow
            If StrComp(Trim(CStr(wsItems.Cells(r, "E").Value & "")), Trim(targetMemo), vbTextCompare) = 0 Then
                mCount = mCount + 1
                ReDim Preserve mCodes(1 To mCount)
                ReDim Preserve mNames(1 To mCount)
                ReDim Preserve mDescs(1 To mCount)
                ReDim Preserve mQtys(1 To mCount)
                ReDim Preserve mRates(1 To mCount)
                mNames(mCount) = Trim(CStr(wsItems.Cells(r, "G").Value & ""))
                mCodes(mCount) = wsItems.Cells(r, "F").Value
                If Trim(CStr(mCodes(mCount) & "")) = "" And dictProdCode.Exists(mNames(mCount)) Then
                    mCodes(mCount) = dictProdCode(mNames(mCount))
                End If
                mDescs(mCount) = Trim(CStr(wsItems.Cells(r, "H").Value & ""))
                mQtys(mCount) = Val(wsItems.Cells(r, "I").Value)
                mRates(mCount) = Val(wsItems.Cells(r, "J").Value)
            End If
        Next r
    End If
    If mCount > 15 Then
        MsgBox "Blocked: Existing memo '" & targetMemo & "' already has " & mCount & " items in 07_Bill_Items_DB (>15 rows). Cannot merge safely from Credit Memo.", vbCritical, "Line Item Overflow Guard"
        Exit Function
    End If

    Dim k As Long, j As Long, matchIdx As Long
    For k = 1 To newCount
        If Trim(newNames(k)) <> "" And newQtys(k) > 0 Then
            matchIdx = 0
            For j = 1 To mCount
                If StrComp(mNames(j), newNames(k), vbTextCompare) = 0 And Abs(mRates(j) - newRates(k)) <= 0.005 Then
                    matchIdx = j
                    Exit For
                End If
            Next j
            If matchIdx > 0 Then
                mQtys(matchIdx) = mQtys(matchIdx) + newQtys(k)
                If Trim(newDescs(k)) <> "" Then
                    If mDescs(matchIdx) = "" Then
                        mDescs(matchIdx) = Trim(newDescs(k))
                    ElseIf InStr(1, mDescs(matchIdx), Trim(newDescs(k)), vbTextCompare) = 0 And Len(mDescs(matchIdx)) < 95 Then
                        mDescs(matchIdx) = mDescs(matchIdx) & " + " & Trim(newDescs(k))
                    End If
                End If
            Else
                If mCount >= 15 Then
                    MsgBox "Existing bill '" & targetMemo & "' already has 15 distinct product rows and cannot add '" & newNames(k) & "'. Choose Create New Bill instead.", vbExclamation, "15-Row Limit"
                    Exit Function
                End If
                mCount = mCount + 1
                ReDim Preserve mCodes(1 To mCount)
                ReDim Preserve mNames(1 To mCount)
                ReDim Preserve mDescs(1 To mCount)
                ReDim Preserve mQtys(1 To mCount)
                ReDim Preserve mRates(1 To mCount)
                mNames(mCount) = Trim(newNames(k))
                If dictProdCode.Exists(mNames(mCount)) Then mCodes(mCount) = dictProdCode(mNames(mCount)) Else mCodes(mCount) = ""
                mDescs(mCount) = Trim(newDescs(k))
                mQtys(mCount) = newQtys(k)
                mRates(mCount) = newRates(k)
            End If
        End If
    Next k

    Dim wasProtReg As Boolean, wasProtItems As Boolean
    wasProtReg = wsReg.ProtectContents
    wasProtItems = wsItems.ProtectContents
    If wasProtReg Then wsReg.Unprotect modSecurity.SHEET_PASS()
    If wasProtItems Then wsItems.Unprotect modSecurity.SHEET_PASS()

    wsReg.Cells(regRow, "J").Value = Val(wsReg.Cells(regRow, "J").Value) + addIndent
    If mergedVeh <> oldVeh And mergedVeh <> "" Then
        wsReg.Cells(regRow, "I").Value = mergedVeh
        If StrComp(mergedVeh, "Multiple Vehicles", vbTextCompare) <> 0 Then
            SyncVehicleToMaster wsReg.Cells(regRow, "G").Value, mergedVeh
        End If
    End If
    If Trim(newVeh) <> "" Then
        SyncVehicleToMaster wsReg.Cells(regRow, "G").Value, Trim(newVeh)
    End If
    If applyNewTax Then
        wsReg.Cells(regRow, "L").Value = newVat
        wsReg.Cells(regRow, "O").Value = newIt
    End If
    Dim prevBillStat As String
    prevBillStat = Trim(CStr(wsReg.Cells(regRow, "Q").Value & ""))
    If prevBillStat = "" Or StrComp(prevBillStat, "Paid", vbTextCompare) = 0 Or StrComp(prevBillStat, "Settled", vbTextCompare) = 0 Then
        wsReg.Cells(regRow, "Q").Value = "Saved"
    End If

    If lastItemRow >= 7 Then
        For r = lastItemRow To 7 Step -1
            If StrComp(Trim(CStr(wsItems.Cells(r, "E").Value & "")), Trim(targetMemo), vbTextCompare) = 0 Then
                wsItems.Rows(r).Delete xlShiftUp
            End If
        Next r
    End If

    Dim billMonthTxt As String
    If IsDate(wsReg.Cells(regRow, "E").Value) Then
        billMonthTxt = Format(CDate(wsReg.Cells(regRow, "E").Value), "mmmm yyyy")
    Else
        billMonthTxt = Trim(CStr(wsReg.Cells(regRow, "F").Value & ""))
    End If

    Dim nextItemRow As Long, itemSeq As Long
    nextItemRow = wsItems.Cells(wsItems.Rows.Count, "E").End(xlUp).Row + 1
    If nextItemRow < 7 Then nextItemRow = 7

    For itemSeq = 1 To mCount
        wsItems.Cells(nextItemRow, "D").Value = Trim(targetMemo) & "-" & Format(itemSeq, "00")
        wsItems.Cells(nextItemRow, "E").Value = Trim(targetMemo)
        wsItems.Cells(nextItemRow, "F").Value = mCodes(itemSeq)
        wsItems.Cells(nextItemRow, "G").Value = mNames(itemSeq)
        wsItems.Cells(nextItemRow, "H").Value = mDescs(itemSeq)
        wsItems.Cells(nextItemRow, "I").Value = mQtys(itemSeq)
        wsItems.Cells(nextItemRow, "J").Value = mRates(itemSeq)
        wsItems.Cells(nextItemRow, "K").Formula = "=ROUND(I" & nextItemRow & "*J" & nextItemRow & ",2)"
        wsItems.Cells(nextItemRow, "I").NumberFormat = "#,##0.00"
        wsItems.Cells(nextItemRow, "J").NumberFormat = "#,##0.00"
        wsItems.Cells(nextItemRow, "K").NumberFormat = "#,##0.00"
        wsItems.Cells(nextItemRow, "I").HorizontalAlignment = xlRight
        wsItems.Cells(nextItemRow, "J").HorizontalAlignment = xlRight
        wsItems.Cells(nextItemRow, "K").HorizontalAlignment = xlRight
        wsItems.Cells(nextItemRow, "L").NumberFormat = "@"
        wsItems.Cells(nextItemRow, "L").Value = billMonthTxt
        nextItemRow = nextItemRow + 1
    Next itemSeq

    If wasProtReg Then
        modSecurity.ProtectSheetUIOnly wsReg
    End If
    If wasProtItems Then
        modSecurity.ProtectSheetUIOnly wsItems
    End If

    If Trim(sourceDailyRefs) <> "" Then
        modDailySales.MarkDailyEntriesBilled sourceDailyRefs
    End If

    LoadBillByMemo targetMemo
    wsMemo.Range("R7").MergeArea.ClearContents
    Application.Calculate

    modSecurity.LogAudit "CreditMemo", "BILL_MERGED_EXISTING", targetMemo & " | AddedItems:" & CStr(newCount) & " | Total:" & Format(Val(wsMemo.Range("M39").Value), "#,##0.00")
    modBackupVersion.SafeAutoSaveWorkbook
    MsgBox "Added to existing bill '" & targetMemo & "' successfully!" & vbCrLf & _
           "Total Line Items: " & mCount & vbCrLf & _
           "Updated Grand Total: BDT " & Format(Val(wsMemo.Range("M39").Value), "#,##0.00"), _
           vbInformation, "Added to Existing Bill"
    MergeItemsIntoExistingBill = True
    Exit Function

ErrHandler:
    On Error Resume Next
    If Not wsReg Is Nothing And wasProtReg And Not wsReg.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsReg
    End If
    If Not wsItems Is Nothing And wasProtItems And Not wsItems.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsItems
    End If
    MsgBox "Error merging into existing bill (" & Err.Number & "): " & Err.Description, vbCritical, "Merge Error"
End Function


Public Sub OpenMemoItemEditorAtRow(ByVal rowIdx As Long)
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    wsMemo.Activate
    If rowIdx < 20 Or rowIdx > 34 Then
        rowIdx = 20
    End If
    gMemoEditTargetRow = rowIdx
    frmMemoItemEdit.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Memo Line Editor (" & Err.Number & "): " & Err.Description, vbCritical, "Line Editor"
End Sub


Public Sub EditSelectedMemoItem()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    wsMemo.Activate

    Dim r As Long
    r = 0
    If Not ActiveCell Is Nothing Then
        If ActiveCell.Row >= 20 And ActiveCell.Row <= 34 Then
            r = ActiveCell.Row
        End If
    End If
    If r = 0 Then
        Dim k As Long
        For k = 20 To 34
            If Trim(CStr(wsMemo.Cells(k, "E").Value & "")) = "" Then
                r = k
                Exit For
            End If
        Next k
        If r = 0 Then r = 20
    End If
    OpenMemoItemEditorAtRow r
    Exit Sub
ErrHandler:
    MsgBox "Error launching Edit Item (" & Err.Number & "): " & Err.Description, vbCritical, "Edit Item"
End Sub


Public Sub DeleteSelectedMemoItem()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub
    If StrComp(Trim(modSecurity.gCurrentRole), "Cashier", vbTextCompare) = 0 Then
        MsgBox "Access Denied: Cashiers cannot perform destructive line-item deletes.", vbExclamation, "Access Control"
        Exit Sub
    End If
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    wsMemo.Activate

    If ActiveCell Is Nothing Then
        MsgBox "Select an item row (rows 20 to 34) to delete.", vbExclamation, "Delete Line Item"
        Exit Sub
    End If
    Dim r As Long
    r = ActiveCell.Row
    If r < 20 Or r > 34 Then
        MsgBox "Please select a line inside the Item Table (rows 20 to 34).", vbExclamation, "Delete Line Item"
        Exit Sub
    End If
    Dim prodNm As String
    prodNm = Trim(CStr(wsMemo.Cells(r, "E").Value & ""))
    If prodNm = "" Then
        MsgBox "Row #" & (r - 19) & " is already empty.", vbInformation, "Delete Line Item"
        Exit Sub
    End If
    If MsgBox("Delete Line #" & (r - 19) & " (" & prodNm & ") and shift remaining lines up?", vbYesNo + vbQuestion, "Confirm Delete Line") <> vbYes Then
        Exit Sub
    End If
    MemoDeleteRowShiftUp r
    Exit Sub
ErrHandler:
    MsgBox "Error deleting line (" & Err.Number & "): " & Err.Description, vbCritical, "Delete Line Error"
End Sub


Public Sub MoveMemoItemUp()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    If ActiveCell Is Nothing Then Exit Sub
    Dim r As Long
    r = ActiveCell.Row
    If r < 20 Or r > 34 Then
        MsgBox "Please select an item row (rows 20 to 34) to move.", vbExclamation, "Move Line Up"
        Exit Sub
    End If
    If Not MemoMoveRow(r, -1) Then
        If ThisWorkbook.Worksheets("03_Credit_Memo").Cells(r, "E").Value <> "" And r = 20 Then
            MsgBox "Line #1 is already at the top of the table.", vbInformation, "Move Line Up"
        End If
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error moving line up (" & Err.Number & "): " & Err.Description, vbCritical, "Move Line Up"
End Sub


Public Sub MoveMemoItemDown()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    If ActiveCell Is Nothing Then Exit Sub
    Dim r As Long
    r = ActiveCell.Row
    If r < 20 Or r > 34 Then
        MsgBox "Please select an item row (rows 20 to 34) to move.", vbExclamation, "Move Line Down"
        Exit Sub
    End If
    If Not MemoMoveRow(r, 1) Then
        MsgBox "Cannot move this line further down (already last populated item or empty).", vbInformation, "Move Line Down"
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error moving line down (" & Err.Number & "): " & Err.Description, vbCritical, "Move Line Down"
End Sub


Public Function MemoApplyRowEdit( _
    ByVal targetRow As Long, _
    ByVal prodName As String, _
    ByVal descTxt As String, _
    ByVal qtyVal As Double, _
    ByVal rateVal As Double, _
    Optional ByVal actionMode As String = "EDIT" _
) As Boolean
    On Error GoTo ErrHandler
    MemoApplyRowEdit = False

    prodName = Trim(prodName)
    descTxt = Trim(descTxt)
    If prodName = "" Then
        MsgBox "Please select a valid Product Name.", vbExclamation, "Product Required"
        Exit Function
    End If
    If qtyVal <= 0 Then
        MsgBox "Quantity must be greater than 0.", vbExclamation, "Invalid Quantity"
        Exit Function
    End If
    If rateVal < 0 Then
        MsgBox "Unit Rate cannot be negative.", vbExclamation, "Invalid Rate"
        Exit Function
    End If

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim prevEvents As Boolean, prevCalc As XlCalculation
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim modeU As String
    modeU = UCase(Trim(actionMode))
    If modeU = "" Then modeU = "EDIT"

    Dim writeRow As Long, r As Long
    writeRow = 0

    If modeU = "INSERT" Then
        If targetRow < 20 Or targetRow > 34 Then targetRow = 20
        If Trim(CStr(wsMemo.Cells(34, "E").Value & "")) <> "" Then
            Application.Calculation = prevCalc
            Application.EnableEvents = prevEvents
            MsgBox "All 15 line item slots are full. Delete a line before inserting above.", vbExclamation, "Item Limit Reached"
            Exit Function
        End If
        Dim lastPop As Long
        lastPop = 0
        For r = 33 To 20 Step -1
            If Trim(CStr(wsMemo.Cells(r, "E").Value & "")) <> "" Then
                lastPop = r
                Exit For
            End If
        Next r
        If lastPop >= targetRow Then
            For r = lastPop To targetRow Step -1
                wsMemo.Cells(r + 1, "E").Value = wsMemo.Cells(r, "E").Value
                wsMemo.Cells(r + 1, "H").Value = wsMemo.Cells(r, "H").Value
                wsMemo.Cells(r + 1, "K").Value = wsMemo.Cells(r, "K").Value
                wsMemo.Cells(r + 1, "P").Value = wsMemo.Cells(r, "P").Value
            Next r
        Else
            ' Compact if targetRow was below blank gaps
            For r = 20 To targetRow
                If Trim(CStr(wsMemo.Cells(r, "E").Value & "")) = "" Then
                    targetRow = r
                    Exit For
                End If
            Next r
        End If
        writeRow = targetRow
    Else
        Dim isBlankTarget As Boolean
        isBlankTarget = True
        If targetRow >= 20 And targetRow <= 34 Then
            isBlankTarget = (Trim(CStr(wsMemo.Cells(targetRow, "E").Value & "")) = "")
        End If
        If modeU = "ADD" Or isBlankTarget Then
            ' Pick first empty slot 20..34 to prevent mid-table blank gaps
            For r = 20 To 34
                If Trim(CStr(wsMemo.Cells(r, "E").Value & "")) = "" Then
                    writeRow = r
                    Exit For
                End If
            Next r
            If writeRow = 0 Then
                Application.Calculation = prevCalc
                Application.EnableEvents = prevEvents
                If Application.Visible Then
                    MsgBox "Maximum 15 line items per Credit Memo reached.", vbExclamation, "Item Limit Reached"
                End If
                Exit Function
            End If
            If modeU = "EDIT" Then modeU = "ADD"
        Else
            writeRow = targetRow
        End If
    End If

    wsMemo.Cells(writeRow, "E").Value = prodName
    wsMemo.Cells(writeRow, "H").Value = descTxt
    wsMemo.Cells(writeRow, "K").Value = qtyVal
    wsMemo.Range("Q" & writeRow).Calculate
    Dim masterPrice As Double
    masterPrice = Val(wsMemo.Range("Q" & writeRow).Value)
    If Abs(rateVal - masterPrice) > 0.0001 Then
        wsMemo.Cells(writeRow, "P").Value = rateVal
    Else
        wsMemo.Cells(writeRow, "P").ClearContents
    End If

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    wsMemo.Range("R7").MergeArea.ClearContents
    RefreshMemoItemBorders
    If Not ActiveSheet Is Nothing Then
        If StrComp(ActiveSheet.Name, wsMemo.Name, vbTextCompare) = 0 Then wsMemo.Cells(writeRow, "E").Select
    End If
    Application.EnableEvents = prevEvents

    modSecurity.LogAudit "CreditMemo", "ITEM_" & modeU, _
        "Row:" & CStr(writeRow) & " | " & prodName & " | Qty:" & Format(qtyVal, "#,##0.00") & _
        " | Rate:" & Format(rateVal, "#,##0.00") & " | GrandTotal:" & Format(Val(wsMemo.Range("M39").Value), "#,##0.00")
    MemoApplyRowEdit = True
    Exit Function

ErrHandler:
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    MsgBox "Error applying line edit (" & Err.Number & "): " & Err.Description, vbCritical, "Line Editor Error"
End Function


Public Function MemoDeleteRowShiftUp(ByVal targetRow As Long) As Boolean
    On Error GoTo ErrHandler
    MemoDeleteRowShiftUp = False
    If targetRow < 20 Or targetRow > 34 Then Exit Function

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim delProd As String, delQty As Double
    delProd = Trim(CStr(wsMemo.Cells(targetRow, "E").Value & ""))
    If delProd = "" Then Exit Function
    delQty = Val(wsMemo.Cells(targetRow, "K").Value)

    Dim prevEvents As Boolean, prevCalc As XlCalculation
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim r As Long
    For r = targetRow To 33
        wsMemo.Cells(r, "E").Value = wsMemo.Cells(r + 1, "E").Value
        wsMemo.Cells(r, "H").Value = wsMemo.Cells(r + 1, "H").Value
        wsMemo.Cells(r, "K").Value = wsMemo.Cells(r + 1, "K").Value
        wsMemo.Cells(r, "P").Value = wsMemo.Cells(r + 1, "P").Value
    Next r
    wsMemo.Range("E34:G34").ClearContents
    wsMemo.Range("H34:J34").ClearContents
    wsMemo.Range("K34").ClearContents
    wsMemo.Range("P34").ClearContents

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    wsMemo.Range("R7").MergeArea.ClearContents
    RefreshMemoItemBorders

    Dim selRow As Long
    selRow = targetRow
    If Trim(CStr(wsMemo.Cells(selRow, "E").Value & "")) = "" And selRow > 20 Then
        selRow = selRow - 1
    End If
    If Not ActiveSheet Is Nothing Then
        If StrComp(ActiveSheet.Name, wsMemo.Name, vbTextCompare) = 0 Then wsMemo.Cells(selRow, "E").Select
    End If
    Application.EnableEvents = prevEvents

    modSecurity.LogAudit "CreditMemo", "ITEM_DELETED", _
        "Row:" & CStr(targetRow) & " | Removed:" & delProd & " (Qty:" & Format(delQty, "#,##0.00") & ") | GrandTotal:" & Format(Val(wsMemo.Range("M39").Value), "#,##0.00")
    MemoDeleteRowShiftUp = True
    Exit Function

ErrHandler:
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    MsgBox "Error deleting line (" & Err.Number & "): " & Err.Description, vbCritical, "Delete Line Error"
End Function


Public Function MemoMoveRow(ByVal targetRow As Long, ByVal delta As Long) As Boolean
    On Error GoTo ErrHandler
    MemoMoveRow = False
    Dim destRow As Long
    destRow = targetRow + delta
    If targetRow < 20 Or targetRow > 34 Then Exit Function
    If destRow < 20 Or destRow > 34 Then Exit Function

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim p1 As String, p2 As String
    p1 = Trim(CStr(wsMemo.Cells(targetRow, "E").Value & ""))
    p2 = Trim(CStr(wsMemo.Cells(destRow, "E").Value & ""))
    If p1 = "" Or p2 = "" Then Exit Function

    Dim prevEvents As Boolean, prevCalc As XlCalculation
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim tmpB As Variant, tmpE As Variant, tmpH As Variant, tmpM As Variant
    tmpB = wsMemo.Cells(targetRow, "E").Value
    tmpE = wsMemo.Cells(targetRow, "H").Value
    tmpH = wsMemo.Cells(targetRow, "K").Value
    tmpM = wsMemo.Cells(targetRow, "P").Value

    wsMemo.Cells(targetRow, "E").Value = wsMemo.Cells(destRow, "E").Value
    wsMemo.Cells(targetRow, "H").Value = wsMemo.Cells(destRow, "H").Value
    wsMemo.Cells(targetRow, "K").Value = wsMemo.Cells(destRow, "K").Value
    wsMemo.Cells(targetRow, "P").Value = wsMemo.Cells(destRow, "P").Value

    wsMemo.Cells(destRow, "E").Value = tmpB
    wsMemo.Cells(destRow, "H").Value = tmpE
    wsMemo.Cells(destRow, "K").Value = tmpH
    wsMemo.Cells(destRow, "P").Value = tmpM

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    wsMemo.Range("R7").MergeArea.ClearContents
    RefreshMemoItemBorders
    If Not ActiveSheet Is Nothing Then
        If StrComp(ActiveSheet.Name, wsMemo.Name, vbTextCompare) = 0 Then wsMemo.Cells(destRow, "E").Select
    End If
    Application.EnableEvents = prevEvents

    modSecurity.LogAudit "CreditMemo", "ITEM_MOVED", _
        "Moved " & p1 & " Row " & CStr(targetRow) & " -> " & CStr(destRow)
    MemoMoveRow = True
    Exit Function

ErrHandler:
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
End Function
'''

MOD_NAVIGATION_VBA = r'''Option Explicit

Public gAdminUnlocked As Boolean

Private Sub ApplySoftwareWindowState()
    On Error Resume Next
    If Not gAdminUnlocked Then
        Application.DisplayFormulaBar = False
        If Not ActiveWindow Is Nothing Then
            ActiveWindow.DisplayHeadings = False
            ActiveWindow.DisplayGridlines = False
            ActiveWindow.DisplayWorkbookTabs = False
        End If
    End If
End Sub

Private Sub GoToSheet(ByVal sheetName As String, Optional ByVal targetAddr As String = "D1")
    On Error GoTo ErrHandler
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(sheetName)
    ws.Activate
    ws.Range(targetAddr).Select
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If
    ApplySoftwareWindowState

    Application.ScreenUpdating = prevScreen
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Navigation error (" & sheetName & "): " & Err.Description, vbExclamation, "Navigation"
End Sub

Public Sub Nav_Dashboard()
    If Not modSecurity.HasPermission("Can_Dashboard") Then Exit Sub
    GoToSheet "02_Dashboard", "E5"
End Sub

Public Sub Nav_NewCreditMemo()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("03_Credit_Memo")
    ws.Activate
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If
    modAutoBill.NewClearBill

    Application.ScreenUpdating = prevScreen
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Navigation error (New Credit Memo): " & Err.Description, vbExclamation, "Navigation"
End Sub

Public Sub Nav_CreditMemo()
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    GoToSheet "03_Credit_Memo", "M11"
End Sub

Public Sub Nav_BillExplorer()
    If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub
    GoToSheet "05_Bill_Explorer", "F7"
End Sub

Public Sub Nav_Topsheet()
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    GoToSheet "04_Topsheet", "E8"
End Sub

Public Sub OpenMonthlyBillsFromMemo()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub

    Dim wsMemo As Worksheet, wsExp As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsExp = ThisWorkbook.Worksheets("05_Bill_Explorer")

    Dim custName As String, billMo As String
    Dim dtVal As Variant
    Dim yrVal As Long, fullMo As String

    custName = Trim(CStr(wsMemo.Range("F12").Value & ""))
    dtVal = wsMemo.Range("M13").Value
    billMo = Trim(CStr(wsMemo.Range("M14").Value & ""))

    If IsDate(dtVal) Then
        yrVal = Year(CDate(dtVal))
        fullMo = Format(CDate(dtVal), "mmmm yyyy")
    ElseIf InStr(billMo, " ") > 1 Then
        Dim spPos As Long
        spPos = InStrRev(billMo, " ")
        yrVal = CLng(Val(Mid(billMo, spPos + 1)))
        fullMo = billMo
    End If

    If yrVal >= 2025 And fullMo <> "" Then
        Dim prevEvents As Boolean, wasProtExp As Boolean
        prevEvents = Application.EnableEvents
        Application.EnableEvents = False
        wasProtExp = wsExp.ProtectContents
        If wasProtExp Then wsExp.Unprotect modSecurity.SHEET_PASS()
        wsExp.Range("E7").NumberFormat = "0"
        wsExp.Range("E7").Value = yrVal
        wsExp.Range("F7").NumberFormat = "@"
        wsExp.Range("F7").Value = fullMo
        If wasProtExp Then
            modSecurity.ProtectSheetUIOnly wsExp
        End If
        Application.EnableEvents = prevEvents
        wsExp.Calculate
    End If

    wsExp.Activate
    On Error Resume Next
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    On Error GoTo ErrHandler

    Dim targetSel As Range
    Set targetSel = wsExp.Range("F7")
    If custName <> "" Then
        Dim r As Long
        For r = 11 To 45
            If StrComp(Trim(CStr(wsExp.Cells(r, "J").Value & "")), custName, vbTextCompare) = 0 Then
                Set targetSel = wsExp.Cells(r, "I")
                Exit For
            End If
        Next r
    End If
    targetSel.Select
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
    MsgBox "Navigation error (Monthly Bills): " & Err.Description, vbExclamation, "Navigation"
End Sub

Public Sub OpenTopsheetFromMemo()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub

    Dim wsMemo As Worksheet, wsTop As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsTop = ThisWorkbook.Worksheets("04_Topsheet")

    Dim cidStr As String, billMo As String
    Dim dtVal As Variant
    Dim yrVal As Long, moName As String

    cidStr = Trim(CStr(wsMemo.Range("M11").Value & ""))
    dtVal = wsMemo.Range("M13").Value
    billMo = Trim(CStr(wsMemo.Range("M14").Value & ""))

    If IsDate(dtVal) Then
        yrVal = Year(CDate(dtVal))
        moName = Format(CDate(dtVal), "mmmm")
    ElseIf InStr(billMo, " ") > 1 Then
        Dim spPos As Long
        spPos = InStrRev(billMo, " ")
        moName = Trim(Left(billMo, spPos - 1))
        yrVal = CLng(Val(Mid(billMo, spPos + 1)))
    End If

    Dim prevEvents As Boolean, wasProtTop As Boolean
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    wasProtTop = wsTop.ProtectContents
    If wasProtTop Then wsTop.Unprotect modSecurity.SHEET_PASS()

    If cidStr <> "" Then
        wsTop.Range("E8").NumberFormat = "0"
        wsTop.Range("E8").Value = IIf(IsNumeric(cidStr), CLng(Val(cidStr)), cidStr)
    End If
    If yrVal >= 2025 Then
        wsTop.Range("L8").NumberFormat = "0"
        wsTop.Range("L8").Value = yrVal
    End If
    If moName <> "" Then
        wsTop.Range("N8").NumberFormat = "@"
        wsTop.Range("N8").Value = moName
    End If

    If wasProtTop Then
        modSecurity.ProtectSheetUIOnly wsTop
    End If
    Application.EnableEvents = prevEvents

    wsTop.Activate
    On Error Resume Next
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    On Error GoTo ErrHandler

    modAutoBill.GenerateDynamicTopsheet
    wsTop.Range("E8").Select
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
    MsgBox "Navigation error (Topsheet): " & Err.Description, vbExclamation, "Navigation"
End Sub

Public Sub Nav_Customers()
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub
    GoToSheet "08_Customer_Master", "D3"
End Sub

Public Sub Nav_Vehicles()
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub
    GoToSheet "10_Vehicle_Master", "F8"
End Sub

Public Sub Nav_QuickAddCustomer()
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub
    GoToSheet "08_Customer_Master", "E8"
End Sub

Public Sub Nav_Products()
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub
    GoToSheet "09_Product_Master", "D3"
End Sub

Public Sub Nav_BillRegister()
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub
    GoToSheet "06_Bill_Register", "D3"
End Sub

Public Sub Nav_BillItems()
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub
    GoToSheet "07_Bill_Items_DB", "D3"
End Sub

Public Sub Nav_ReadMe()
    GoToSheet "01_ReadMe_Setup", "D3"
End Sub

Public Sub Nav_Settings()
    If Not modSecurity.HasPermission("Can_Settings") Then Exit Sub
    GoToSheet "Settings", "F6"
End Sub

Public Sub Nav_Payments()
    If Not modSecurity.HasPermission("Can_Payments") Then Exit Sub
    GoToSheet "11_Payment_Register", "D7"
End Sub

Public Sub Nav_Ledger()
    If Not (modSecurity.HasPermission("Can_Ledger_Due", False) Or modSecurity.HasPermission("Can_Daily_Sales", False)) Then
        modSecurity.HasPermission "Can_Ledger_Due", True
        Exit Sub
    End If
    GoToSheet "12_Customer_Ledger", "E7"
End Sub

Public Sub Nav_DueReport()
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    GoToSheet "13_Due_Report", "D12"
End Sub

Public Sub Nav_UserAdmin()
    If Not modSecurity.HasPermission("Can_Admin_Audit") Then Exit Sub
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("14_User_Admin")
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    GoToSheet "14_User_Admin", "D7"
End Sub

Public Sub Nav_AuditLog()
    If Not modSecurity.HasPermission("Can_Admin_Audit") Then Exit Sub
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("15_Audit_Log")
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    GoToSheet "15_Audit_Log", "D7"
End Sub

Public Sub Nav_Developer()
    GoToSheet "16_Developer_Info", "D3"
End Sub

Public Sub Nav_DailySales()
    If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub
    GoToSheet "17_Daily_Sales_Log", "E7"
End Sub

Public Sub Nav_DailySummaryReport()
    If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub
    modDailySales.RefreshDailyCustomerReport
    GoToSheet "18_Daily_Summary_Report", "F8"
End Sub

Public Sub Nav_DiscountLedger()
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    modAccounting.RefreshDiscountLedger
    GoToSheet "19_Discount_Ledger", "D10"
End Sub

Public Sub ToggleSheetTabs()
    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayWorkbookTabs = Not ActiveWindow.DisplayWorkbookTabs
    End If
End Sub

Public Sub ToggleSoftwareMode()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Admin_Audit") Then Exit Sub
    Dim ws As Worksheet
    Dim pwd As String

    If Not gAdminUnlocked Then
        pwd = InputBox("Enter Admin Password to enter Maintenance Mode:", "Admin Authentication")
        If pwd <> modSecurity.SHEET_PASS() Then
            If pwd <> "" Then MsgBox "Invalid Admin Password.", vbExclamation, "Access Denied"
            Exit Sub
        End If
        gAdminUnlocked = True
        For Each ws In ThisWorkbook.Worksheets
            If ws.ProtectContents Then ws.Unprotect modSecurity.SHEET_PASS()
        Next ws
        Application.DisplayFormulaBar = True
        If Not ActiveWindow Is Nothing Then
            ActiveWindow.DisplayHeadings = True
            ActiveWindow.DisplayGridlines = True
            ActiveWindow.DisplayWorkbookTabs = True
        End If
        MsgBox "Maintenance Mode ENABLED (Sheets unlocked, Formula Bar & Tabs visible).", vbInformation, "Admin Maintenance"
    Else
        gAdminUnlocked = False
        For Each ws In ThisWorkbook.Worksheets
            modSecurity.ProtectSheetUIOnly ws
        Next ws
        ApplySoftwareWindowState
        MsgBox "Software / App Mode RESTORED (Sheets protected, UI locked cleanly).", vbInformation, "Software Mode"
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error in ToggleSoftwareMode: " & Err.Description, vbCritical, "Admin Mode"
End Sub
'''

MOD_SETTINGS_VBA = r'''Option Explicit

Private Sub RemoveLogoShape(ByVal ws As Worksheet, ByVal shpName As String)
    On Error GoTo ErrHandler
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        Dim n As String
        n = ws.Shapes(i).Name
        If StrComp(n, shpName, vbTextCompare) = 0 Or (StrComp(shpName, "Logo_Left", vbTextCompare) = 0 And StrComp(n, "Image 1", vbTextCompare) = 0) Then
            ws.Shapes(i).Delete
        End If
    Next i
ErrHandler:
    ' Non-fatal logo delete guard
End Sub

Private Sub InsertAndFitLogo(ByVal ws As Worksheet, ByVal imgPath As String, ByVal targetRangeAddr As String, ByVal shpName As String, ByVal isPrintable As Boolean)
    Dim wasProt As Boolean
    wasProt = ws.ProtectContents
    If wasProt Then ws.Unprotect modSecurity.SHEET_PASS()

    RemoveLogoShape ws, shpName

    Dim rng As Range
    Set rng = ws.Range(targetRangeAddr)

    Dim shp As Shape
    Set shp = ws.Shapes.AddPicture(Filename:=imgPath, LinkToFile:=msoFalse, SaveWithDocument:=msoTrue, _
                                   Left:=rng.Left, Top:=rng.Top, Width:=-1, Height:=-1)
    shp.Name = shpName
    shp.Placement = xlMove
    shp.LockAspectRatio = msoTrue

    On Error Resume Next
    shp.DrawingObject.PrintObject = isPrintable
    On Error GoTo 0

    Dim maxW As Double, maxH As Double
    If ws.Name = "03_Credit_Memo" Or ws.Name = "04_Topsheet" Then
        maxW = rng.Width - 10#
        maxH = rng.Height - 8#
    Else
        maxW = rng.Width - 6#
        maxH = rng.Height - 6#
    End If
    If maxW < 10# Then maxW = rng.Width
    If maxH < 10# Then maxH = rng.Height

    shp.Width = maxW
    If shp.Height > maxH Then
        shp.Height = maxH
    End If

    shp.Left = rng.Left + (rng.Width - shp.Width) / 2#
    shp.Top = rng.Top + (rng.Height - shp.Height) / 2#

    If wasProt Then
        modSecurity.ProtectSheetUIOnly ws
    End If
End Sub

Private Sub UploadLogoBySide(ByVal sideName As String)
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Settings") Then Exit Sub

    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select " & sideName & " Image"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Image Files", "*.png;*.jpg;*.jpeg;*.bmp"
        If .Show <> -1 Then Exit Sub
    End With

    Dim imgPath As String
    imgPath = fd.SelectedItems(1)
    If Trim(imgPath) = "" Then Exit Sub

    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim wsSet As Worksheet, wsMemo As Worksheet, wsTop As Worksheet
    Set wsSet = ThisWorkbook.Worksheets("Settings")
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Set wsTop = ThisWorkbook.Worksheets("04_Topsheet")

    If StrComp(sideName, "Left Logo", vbTextCompare) = 0 Then
        InsertAndFitLogo wsSet, imgPath, "K6:M12", "Logo_Left", False
        InsertAndFitLogo wsMemo, imgPath, "D3:E6", "Logo_Left", True
        InsertAndFitLogo wsTop, imgPath, "D3:E6", "Logo_Left", True
    Else
        InsertAndFitLogo wsSet, imgPath, "O6:Q12", "Logo_Right", False
        InsertAndFitLogo wsMemo, imgPath, "M3:N6", "Logo_Right", True
        InsertAndFitLogo wsTop, imgPath, "M3:N6", "Logo_Right", True
    End If

    wsSet.Activate
    Application.ScreenUpdating = prevScreen
    modSecurity.LogAudit "Settings", "LOGO_UPDATED", sideName & " updated (" & imgPath & ")"
    MsgBox sideName & " uploaded and synced to Settings, 03_Credit_Memo, and 04_Topsheet!", vbInformation, "Logo Manager"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error uploading " & sideName & " (" & Err.Number & "): " & Err.Description, vbCritical, "Logo Upload Error"
End Sub

Public Sub UploadLeftLogo()
    UploadLogoBySide "Left Logo"
End Sub

Public Sub UploadRightLogo()
    UploadLogoBySide "Right Logo"
End Sub

Public Sub RemoveLeftLogo()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Settings") Then Exit Sub
    Dim ws As Worksheet
    Dim wasProt As Boolean
    Dim sName As Variant
    For Each sName In Array("Settings", "03_Credit_Memo", "04_Topsheet")
        Set ws = ThisWorkbook.Worksheets(CStr(sName))
        wasProt = ws.ProtectContents
        If wasProt Then ws.Unprotect modSecurity.SHEET_PASS()
        RemoveLogoShape ws, "Logo_Left"
        If wasProt Then
            modSecurity.ProtectSheetUIOnly ws
        End If
    Next sName
    modSecurity.LogAudit "Settings", "LOGO_REMOVED", "Left Logo removed"
    MsgBox "Left Logo removed from Settings, 03_Credit_Memo, and 04_Topsheet.", vbInformation, "Logo Manager"
    Exit Sub
ErrHandler:
    MsgBox "Error removing Left Logo (" & Err.Number & "): " & Err.Description, vbCritical, "Logo Manager"
End Sub

Public Sub RemoveRightLogo()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Settings") Then Exit Sub
    Dim ws As Worksheet
    Dim wasProt As Boolean
    Dim sName As Variant
    For Each sName In Array("Settings", "03_Credit_Memo", "04_Topsheet")
        Set ws = ThisWorkbook.Worksheets(CStr(sName))
        wasProt = ws.ProtectContents
        If wasProt Then ws.Unprotect modSecurity.SHEET_PASS()
        RemoveLogoShape ws, "Logo_Right"
        If wasProt Then
            modSecurity.ProtectSheetUIOnly ws
        End If
    Next sName
    modSecurity.LogAudit "Settings", "LOGO_REMOVED", "Right Logo removed"
    MsgBox "Right Logo removed from Settings, 03_Credit_Memo, and 04_Topsheet.", vbInformation, "Logo Manager"
    Exit Sub
ErrHandler:
    MsgBox "Error removing Right Logo (" & Err.Number & "): " & Err.Description, vbCritical, "Logo Manager"
End Sub
'''

THIS_WORKBOOK_VBA = r'''Option Explicit

Private Sub Workbook_Open()
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    modSecurity.EnableAppModeChrome

    Dim win As Window
    If ThisWorkbook.Windows.Count > 0 Then
        Set win = ThisWorkbook.Windows(1)
        win.Visible = False
    End If

    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        modSecurity.ProtectSheetUIOnly ws
    Next ws

    modBackupVersion.EnsureLockedManifestCell

    modNavigation.gAdminUnlocked = False
    modSecurity.gIsLoggedIn = False
    modSecurity.gCurrentUser = ""
    modSecurity.gCurrentRole = ""

    frmLogin.Show vbModal
    If Not modSecurity.gIsLoggedIn Then
        modSecurity.RestoreExcelChrome
        ThisWorkbook.Close SaveChanges:=False
        Exit Sub
    End If

    modSecurity.ApplyUserVisibilityAndBadge
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Worksheets("02_Dashboard")
    If Not win Is Nothing Then win.Visible = True
    wsDash.Activate
    wsDash.Range("A1").Select
    modSecurity.EnableAppModeChrome
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If
    Application.ScreenUpdating = True

    modSecurity.LogAudit "Security", "USER_LOGIN", "Session started"
    modBackupVersion.CheckForAppUpdate True
    Exit Sub
ErrHandler:
    On Error Resume Next
    If ThisWorkbook.Windows.Count > 0 Then
        ThisWorkbook.Windows(1).Visible = True
    End If
    Application.ScreenUpdating = True
    modSecurity.EnableAppModeChrome
End Sub

Private Sub Workbook_BeforePrint(Cancel As Boolean)
    On Error Resume Next
    If ActiveSheet.Name = "03_Credit_Memo" Or ActiveSheet.Name = "04_Topsheet" Or ActiveSheet.Name = "12_Customer_Ledger" Or ActiveSheet.Name = "13_Due_Report" Or ActiveSheet.Name = "18_Daily_Summary_Report" Or ActiveSheet.Name = "19_Discount_Ledger" Then
        modAutoBill.PrepareForCleanPrint ActiveSheet
        Application.OnTime Now, "modAutoBill.RestoreAllPrintHighlights"
    End If
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    If modSecurity.gIsLoggedIn Then
        modSecurity.LogAudit "Security", "USER_LOGOUT", "Workbook closed"
        modBackupVersion.SafeAutoSaveWorkbook
        modBackupVersion.CreateAutoBackupIfNeeded
    End If
    modSecurity.RestoreExcelChrome
End Sub
'''

MOD_SECURITY_VBA = r'''Option Explicit

Public gCurrentUser As String
Public gCurrentRole As String
Public gIsLoggedIn As Boolean

Public Const REG_APP_NAME As String = "BuildX_Filling_Station"
Public Const REG_SECTION As String = "Auth"
Public Const REG_KEY_USER As String = "RememberedUser"
Public Const REG_KEY_FLAG As String = "RememberUserFlag"

Public Function SHEET_PASS() As String
    Dim codes As Variant
    codes = Array(__BUILDX_SHEET_PASS_OBF__)
    Dim i As Long, rawCode As Long, s As String
    s = ""
    For i = LBound(codes) To UBound(codes)
        rawCode = CLng(codes(i)) - ((i Mod 7) * 3)
        s = s & ChrW(rawCode Xor 91)
    Next i
    SHEET_PASS = s
End Function

Public Sub ProtectSheetUIOnly(ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    ws.Protect Password:=SHEET_PASS(), _
               DrawingObjects:=True, Contents:=True, Scenarios:=True, _
               UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
End Sub

Public Function UnprotectSheetTemp(ByVal ws As Worksheet) As Boolean
    On Error GoTo ErrH
    UnprotectSheetTemp = False
    If ws Is Nothing Then Exit Function
    If ws.ProtectContents Then
        ws.Unprotect Password:=SHEET_PASS()
        UnprotectSheetTemp = True
    End If
    Exit Function
ErrH:
    UnprotectSheetTemp = False
End Function

Public Sub RestoreSheetUIOnly(ByVal ws As Worksheet, ByVal wasProtected As Boolean)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    If wasProtected Or Not ws.ProtectContents Then
        ProtectSheetUIOnly ws
    End If
End Sub

Public Sub EnableAppModeChrome()
    On Error Resume Next
    Application.DisplayFormulaBar = False
    Application.DisplayStatusBar = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", False)"
    Application.DisplayFullScreen = True
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayHeadings = False
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.DisplayWorkbookTabs = False
    End If
End Sub

Public Sub RestoreExcelChrome()
    On Error Resume Next
    Application.DisplayFullScreen = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    Application.DisplayStatusBar = True
    Application.DisplayFormulaBar = True
End Sub

Public Sub SetWorkbookWindowVisible(ByVal isVis As Boolean)
    On Error Resume Next
    If ThisWorkbook.Windows.Count > 0 Then
        ThisWorkbook.Windows(1).Visible = isVis
    End If
End Sub

Public Sub SaveRememberedUser(ByVal userId As String, ByVal shouldRemember As Boolean)
    On Error Resume Next
    If shouldRemember And Trim(userId) <> "" Then
        SaveSetting REG_APP_NAME, REG_SECTION, REG_KEY_USER, Trim(userId)
        SaveSetting REG_APP_NAME, REG_SECTION, REG_KEY_FLAG, "1"
    Else
        SaveSetting REG_APP_NAME, REG_SECTION, REG_KEY_USER, ""
        SaveSetting REG_APP_NAME, REG_SECTION, REG_KEY_FLAG, "0"
    End If
End Sub

Public Function GetRememberedUser(ByRef outFlag As Boolean) As String
    On Error Resume Next
    Dim flg As String
    flg = Trim(GetSetting(REG_APP_NAME, REG_SECTION, REG_KEY_FLAG, "0"))
    outFlag = (flg = "1")
    If outFlag Then
        GetRememberedUser = Trim(GetSetting(REG_APP_NAME, REG_SECTION, REG_KEY_USER, ""))
    Else
        GetRememberedUser = ""
    End If
End Function

Public Function EncodePass(ByVal rawPass As String) As String
    Dim i As Long, ch As Long, h As Long
    Dim saltCh As Long, byteVal As Long
    Dim outHex As String, salt As String
    salt = "BX2026"
    h = 5381
    outHex = ""
    For i = 1 To Len(rawPass)
        ch = Asc(Mid(rawPass, i, 1))
        h = ((h Mod 65521) * 131 + ch * 17 + i * 31) Mod 2147483
        saltCh = Asc(Mid(salt, ((i - 1) Mod Len(salt)) + 1, 1))
        byteVal = ((ch Xor saltCh) + (i * 13)) And &HFF
        outHex = outHex & Right("0" & Hex(byteVal), 2)
    Next i
    EncodePass = "CA1$" & Right("00000000" & Hex(h), 8) & "$" & outHex
End Function

Public Function AuthenticateUser(ByVal userId As String, ByVal rawPass As String, _
                                 ByRef outRole As String, ByRef outErr As String) As Boolean
    On Error GoTo ErrHandler
    AuthenticateUser = False
    outRole = ""
    outErr = ""

    Dim uClean As String
    uClean = Trim(userId)
    If uClean = "" Or rawPass = "" Then
        outErr = "Please enter both User ID and Password."
        Exit Function
    End If

    Dim wsUsers As Worksheet
    Set wsUsers = ThisWorkbook.Worksheets("14_User_Admin")
    Dim tbl As ListObject
    Set tbl = wsUsers.ListObjects("tblUsers")

    If tbl.DataBodyRange Is Nothing Then
        outErr = "No users configured in tblUsers."
        Exit Function
    End If

    Dim wasProt As Boolean
    wasProt = wsUsers.ProtectContents
    If wasProt Then wsUsers.Unprotect modSecurity.SHEET_PASS()

    Dim r As Long
    Dim encodedInput As String
    encodedInput = EncodePass(rawPass)

    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim rowUser As String
        rowUser = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        If StrComp(rowUser, uClean, vbTextCompare) = 0 Then
            Dim stVal As String
            stVal = Trim(CStr(tbl.DataBodyRange.Cells(r, 5).Value & ""))
            If StrComp(stVal, "Active", vbTextCompare) <> 0 Then
                outErr = "User account '" & rowUser & "' is Disabled. Contact Admin."
                GoTo CleanUp
            End If

            Dim storedCode As String
            storedCode = Trim(CStr(tbl.DataBodyRange.Cells(r, 4).Value & ""))
            If StrComp(storedCode, encodedInput, vbBinaryCompare) = 0 Then
                outRole = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
                If outRole = "" Then outRole = "Viewer"

                tbl.DataBodyRange.Cells(r, 6).NumberFormat = "dd-mmm-yyyy hh:mm"
                tbl.DataBodyRange.Cells(r, 6).Value = Now

                gCurrentUser = rowUser
                gCurrentRole = outRole
                gIsLoggedIn = True
                modAccounting.gActiveOperator = rowUser
                AuthenticateUser = True
                GoTo CleanUp
            Else
                outErr = "Incorrect password. Please try again."
                GoTo CleanUp
            End If
        End If
    Next r

    outErr = "User ID '" & uClean & "' not found."

CleanUp:
    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If
    Exit Function
ErrHandler:
    On Error Resume Next
    If Not wsUsers Is Nothing And wasProt And Not wsUsers.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If
    outErr = "Login error: " & Err.Description
End Function

Public Function DefaultPermsForRole(ByVal roleName As String) As Variant
    ' Column order: Can_Dashboard, Can_Create_Bill, Can_Edit_Bill, Can_Customers_BF,
    '               Can_Payments, Can_Ledger_Due, Can_Products, Can_Settings, Can_Admin_Audit, Can_Daily_Sales
    Select Case LCase(Trim(roleName))
        Case "admin"
            DefaultPermsForRole = Array("Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes")
        Case "manager"
            DefaultPermsForRole = Array("Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "No", "Yes")
        Case "jr. manager", "jr manager", "jrmgr"
            DefaultPermsForRole = Array("Yes", "Yes", "Yes", "No", "No", "Yes", "No", "No", "No", "Yes")
        Case "operator"
            DefaultPermsForRole = Array("Yes", "Yes", "Yes", "Yes", "Yes", "No", "No", "No", "No", "Yes")
        Case "cashier"
            DefaultPermsForRole = Array("Yes", "No", "No", "No", "No", "No", "No", "No", "No", "Yes")
        Case Else ' Viewer
            DefaultPermsForRole = Array("Yes", "No", "No", "No", "No", "Yes", "No", "No", "No", "No")
    End Select
End Function

Public Function HasPermission(ByVal permName As String, Optional ByVal showDeniedMsg As Boolean = True) As Boolean
    On Error GoTo ErrHandler
    HasPermission = False

    If Not gIsLoggedIn Then
        Application.ScreenUpdating = False
        SetWorkbookWindowVisible False
        frmLogin.Show vbModal
        If Not gIsLoggedIn Then
            Exit Function
        End If
        SetWorkbookWindowVisible True
        ApplyUserVisibilityAndBadge
        Application.ScreenUpdating = True
        LogAudit "Security", "USER_LOGIN", "Session started"
    End If

    If StrComp(Trim(gCurrentRole), "Admin", vbTextCompare) = 0 Then
        HasPermission = True
        Exit Function
    End If

    Dim wsUsers As Worksheet
    Set wsUsers = ThisWorkbook.Worksheets("14_User_Admin")
    Dim tblAcc As ListObject
    Set tblAcc = wsUsers.ListObjects("tblAccessMatrix")

    Dim colIdx As Long
    colIdx = 0
    Dim c As Long
    For c = 1 To tblAcc.HeaderRowRange.Columns.Count
        If StrComp(Trim(CStr(tblAcc.HeaderRowRange.Cells(1, c).Value & "")), Trim(permName), vbTextCompare) = 0 Then
            colIdx = c
            Exit For
        End If
    Next c

    If colIdx > 0 And Not tblAcc.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tblAcc.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tblAcc.DataBodyRange.Cells(r, 1).Value & "")), gCurrentUser, vbTextCompare) = 0 Then
                Dim pVal As String
                pVal = Trim(CStr(tblAcc.DataBodyRange.Cells(r, colIdx).Value & ""))
                If StrComp(pVal, "Yes", vbTextCompare) = 0 Then
                    HasPermission = True
                    Exit Function
                End If
                Exit For
            End If
        Next r
    End If

    If showDeniedMsg Then
        MsgBox "Access Denied: User '" & gCurrentUser & "' (" & gCurrentRole & ") does not have permission [" & permName & "].", _
               vbExclamation, "Access Control"
    End If
    Exit Function
ErrHandler:
    HasPermission = False
End Function

Public Sub ApplyUserVisibilityAndBadge()
    On Error Resume Next
    Dim isAdmin As Boolean
    isAdmin = (StrComp(Trim(gCurrentRole), "Admin", vbTextCompare) = 0) Or HasPermission("Can_Admin_Audit", False)

    Dim visMode As XlSheetVisibility
    visMode = IIf(isAdmin, xlSheetVisible, xlSheetVeryHidden)

    ThisWorkbook.Worksheets("14_User_Admin").Visible = visMode
    ThisWorkbook.Worksheets("15_Audit_Log").Visible = visMode

    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Worksheets("02_Dashboard")
    Dim shp As Shape
    Set shp = wsDash.Shapes("lblDash_ActiveUser")
    If Not shp Is Nothing Then
        If gIsLoggedIn Then
            shp.TextFrame2.TextRange.Text = "User: " & gCurrentUser & " (" & gCurrentRole & ")"
        Else
            shp.TextFrame2.TextRange.Text = "Not Logged In"
        End If
    End If
End Sub

Public Sub LogAudit(ByVal modName As String, ByVal actName As String, ByVal detailText As String)
    On Error GoTo ErrHandler
    Dim wsAudit As Worksheet
    Set wsAudit = ThisWorkbook.Worksheets("15_Audit_Log")

    Dim wasProt As Boolean
    wasProt = wsAudit.ProtectContents
    If wasProt Then wsAudit.Unprotect modSecurity.SHEET_PASS()

    Dim nextRow As Long
    nextRow = wsAudit.Cells(wsAudit.Rows.Count, "D").End(xlUp).Row + 1
    If nextRow < 7 Then nextRow = 7

    Dim seqNum As Long
    seqNum = nextRow - 6

    wsAudit.Cells(nextRow, "D").Value = "LOG-" & Format(seqNum, "00000")
    wsAudit.Cells(nextRow, "E").NumberFormat = "dd-mmm-yyyy hh:mm:ss"
    wsAudit.Cells(nextRow, "E").Value = Now
    wsAudit.Cells(nextRow, "F").Value = IIf(Trim(gCurrentUser) <> "", gCurrentUser, "SYSTEM")
    wsAudit.Cells(nextRow, "G").Value = IIf(Trim(gCurrentRole) <> "", gCurrentRole, "System")
    wsAudit.Cells(nextRow, "H").Value = modName
    wsAudit.Cells(nextRow, "I").Value = actName
    wsAudit.Cells(nextRow, "J").Value = detailText

    wsAudit.Range("D" & nextRow & ":J" & nextRow).Font.Name = "Calibri"
    wsAudit.Range("D" & nextRow & ":J" & nextRow).Font.Size = 9.5
    wsAudit.Range("D" & nextRow & ":J" & nextRow).Locked = True
    wsAudit.Range("D" & nextRow & ":J" & nextRow).FormulaHidden = True

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsAudit
    End If
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsAudit Is Nothing And wasProt And Not wsAudit.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsAudit
    End If
End Sub

Public Sub LogoutAndSwitchUser()
    On Error GoTo ErrHandler
    If gIsLoggedIn Then
        LogAudit "Security", "USER_LOGOUT", "User switched / logged out"
    End If
    gIsLoggedIn = False
    gCurrentUser = ""
    gCurrentRole = ""
    modAccounting.gActiveOperator = ""

    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Worksheets("02_Dashboard")
    ApplyUserVisibilityAndBadge

    Application.ScreenUpdating = False
    SetWorkbookWindowVisible False

    frmLogin.Show vbModal
    If Not gIsLoggedIn Then
        RestoreExcelChrome
        ThisWorkbook.Close SaveChanges:=False
        Exit Sub
    End If

    ApplyUserVisibilityAndBadge
    SetWorkbookWindowVisible True
    wsDash.Activate
    wsDash.Range("A1").Select
    EnableAppModeChrome
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If
    Application.ScreenUpdating = True
    LogAudit "Security", "USER_LOGIN", "Session started"
    Exit Sub
ErrHandler:
    MsgBox "Error switching user: " & Err.Description, vbCritical, "Session"
End Sub

Public Sub OpenChangePasswordForm()
    On Error GoTo ErrHandler
    If Not gIsLoggedIn Then
        frmLogin.Show vbModal
        If Not gIsLoggedIn Then Exit Sub
    End If
    frmChangePassword.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Change Password dialog: " & Err.Description, vbCritical, "Security"
End Sub

Public Sub OpenAddUserForm()
    On Error GoTo ErrHandler
    If Not HasPermission("Can_Admin_Audit") Then Exit Sub
    frmAddUser.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Add User dialog: " & Err.Description, vbCritical, "User Admin"
End Sub

Public Sub ResetUserPassword()
    On Error GoTo ErrHandler
    If Not HasPermission("Can_Admin_Audit") Then Exit Sub

    Dim wsUsers As Worksheet
    Set wsUsers = ThisWorkbook.Worksheets("14_User_Admin")
    Dim tbl As ListObject
    Set tbl = wsUsers.ListObjects("tblUsers")

    Dim defaultUid As String
    defaultUid = ""
    If ActiveSheet.Name = "14_User_Admin" And ActiveCell.Row >= 7 Then
        defaultUid = Trim(CStr(wsUsers.Cells(ActiveCell.Row, 4).Value & ""))
    End If

    Dim targetUid As String
    targetUid = Trim(InputBox("Enter User ID whose password you want to reset:", "Admin Password Reset", defaultUid))
    If targetUid = "" Then Exit Sub

    Dim foundRow As Long
    foundRow = 0
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & "")), targetUid, vbTextCompare) = 0 Then
                foundRow = r
                Exit For
            End If
        Next r
    End If

    If foundRow = 0 Then
        MsgBox "User ID '" & targetUid & "' not found in tblUsers.", vbExclamation, "Not Found"
        Exit Sub
    End If

    Dim newPass As String
    newPass = InputBox("Enter new temporary password for '" & targetUid & "' (min 4 characters):", "Set New Password")
    If Trim(newPass) = "" Then Exit Sub
    If Len(newPass) < 4 Then
        MsgBox "Password must be at least 4 characters long.", vbExclamation, "Validation"
        Exit Sub
    End If

    Dim wasProt As Boolean
    wasProt = wsUsers.ProtectContents
    If wasProt Then wsUsers.Unprotect modSecurity.SHEET_PASS()

    tbl.DataBodyRange.Cells(foundRow, 4).Value = EncodePass(newPass)
    tbl.DataBodyRange.Cells(foundRow, 4).Locked = True
    tbl.DataBodyRange.Cells(foundRow, 4).FormulaHidden = True

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If

    LogAudit "UserAdmin", "PASSWORD_RESET", "Reset password for User ID: " & targetUid
    MsgBox "Password updated successfully for '" & targetUid & "'.", vbInformation, "Password Reset"
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsUsers Is Nothing And wasProt And Not wsUsers.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If
    MsgBox "Error resetting password: " & Err.Description, vbCritical, "Password Reset"
End Sub
'''

MOD_BACKUP_VERSION_VBA = r'''Option Explicit

Public Const APP_VERSION As String = "v2.4.7"
Public Const RELEASE_DATE As String = "2026-12-22"
Public Const BUILD_CHANNEL As String = "Production / Neumorphic 3D"
Public Const SUPPORT_WHATSAPP As String = "01711-370852"
Private Const DEFAULT_MANIFEST_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/latest.json"
Private Const CUSTOMER_SAMPLE_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Customer_Import_Sample.csv"
Private Const VEHICLE_SAMPLE_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Vehicle_Import_Sample.csv"
Private Const PRODUCT_SAMPLE_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Product_Import_Sample.csv"

Public gUpdLatestVer As String
Public gUpdReleaseDate As String
Public gUpdChangelog As String
Public gUpdDownloadUrl As String
Public gUpdManifestSource As String
Public gUpdDownloadedPath As String
Public gUpdExtractedXlsm As String
Public gUpdRunnerPath As String
Public gUpdLastError As String
Public gUpdExpectedSha256 As String

Public Sub CreateManualBackup()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Dashboard") Then Exit Sub

    If ThisWorkbook.Path = "" Then
        MsgBox "Please save the workbook to a local folder before creating a backup.", vbExclamation, "Workbook Not Saved"
        Exit Sub
    End If

    Dim backupDir As String
    backupDir = ThisWorkbook.Path & "\Backups"
    If Dir(backupDir, vbDirectory) = "" Then
        MkDir backupDir
    End If

    Dim verTag As String
    verTag = APP_VERSION
    If Left(LCase(verTag), 1) = "v" Then verTag = Mid(verTag, 2)

    Dim snapName As String
    snapName = "BuildX_Pump_Manager_v" & verTag & "_" & Format(Now, "yyyymmdd_hhnnss") & ".xlsm"
    Dim snapPath As String
    snapPath = backupDir & "\" & snapName

    Dim latestPath As String
    latestPath = backupDir & "\BuildX_Pump_Manager_LATEST_BACKUP.xlsm"

    ThisWorkbook.SaveCopyAs snapPath
    ThisWorkbook.SaveCopyAs latestPath

    ' Optional Google Drive Sync Folder mirror (zero-crash if Drive Desktop not installed or path missing)
    Dim gdRaw As String
    Dim gdStatus As String
    Dim auditNote As String
    gdRaw = ""
    On Error Resume Next
    gdRaw = Trim(CStr(ThisWorkbook.Worksheets("Settings").Range("F25").Value & ""))
    On Error GoTo ErrHandler

    If gdRaw <> "" Then
        If Right(gdRaw, 1) = "\" Or Right(gdRaw, 1) = "/" Then
            gdRaw = Left(gdRaw, Len(gdRaw) - 1)
        End If
        Dim gdOk As Boolean
        gdOk = False
        On Error Resume Next
        If Dir(gdRaw, vbDirectory) <> "" Then
            ThisWorkbook.SaveCopyAs gdRaw & "\" & snapName
            ThisWorkbook.SaveCopyAs gdRaw & "\BuildX_Pump_Manager_LATEST_BACKUP.xlsm"
            If Err.Number = 0 Then gdOk = True
        End If
        Err.Clear
        On Error GoTo ErrHandler

        If gdOk Then
            gdStatus = "Google Drive Sync: Copied cleanly to " & gdRaw
            auditNote = "Local: Backups\" & snapName & " | GDrive: " & gdRaw
        Else
            gdStatus = "Google Drive Sync: Skipped (folder not found on this PC: " & gdRaw & "). Local backup is safe."
            auditNote = "Local: Backups\" & snapName & " | GDrive Skipped (missing: " & gdRaw & ")"
        End If
    Else
        gdStatus = "Google Drive Sync: Not configured yet (optional — set Google Drive Backup Path in Settings!F25 anytime)."
        auditNote = "Local: Backups\" & snapName & " (GDrive not configured)"
    End If

    modSecurity.LogAudit "Backup", "MANUAL_BACKUP", auditNote
    MsgBox "Backup completed successfully!" & vbCrLf & vbCrLf & _
           "Version: " & APP_VERSION & vbCrLf & _
           "Local Snapshot: Backups\" & snapName & vbCrLf & _
           "Rolling Copy: Backups\BuildX_Pump_Manager_LATEST_BACKUP.xlsm" & vbCrLf & vbCrLf & _
           gdStatus, _
           vbInformation, "BuildX Backup Manager"
    Exit Sub

ErrHandler:
    MsgBox "Error creating backup (" & Err.Number & "): " & Err.Description, vbCritical, "Backup Error"
End Sub

Public Sub SafeAutoSaveWorkbook()
    On Error Resume Next
    If ThisWorkbook.Path = "" Then Exit Sub
    If ThisWorkbook.ReadOnly Then Exit Sub
    If Not ThisWorkbook.Saved Then
        Dim prevAlerts As Boolean
        prevAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        ThisWorkbook.Save
        Application.DisplayAlerts = prevAlerts
    End If
    Err.Clear
End Sub

Public Sub CreateAutoBackupIfNeeded()
    On Error Resume Next
    If ThisWorkbook.Path = "" Then Exit Sub

    Dim backupDir As String
    backupDir = ThisWorkbook.Path & "\Backups"
    If Dir(backupDir, vbDirectory) = "" Then
        MkDir backupDir
    End If
    If Dir(backupDir, vbDirectory) = "" Then
        Err.Clear
        Exit Sub
    End If

    Dim autoName As String
    Dim autoPath As String
    autoName = "AutoBackup_" & Format(Now, "yyyymmdd_hhnnss") & ".xlsm"
    autoPath = backupDir & "\" & autoName

    ThisWorkbook.SaveCopyAs autoPath
    RotateNamedBackups backupDir, "AutoBackup_*.xlsm", 30
    Err.Clear
End Sub

Public Sub PickGoogleDriveBackupFolder()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Settings") Then Exit Sub

    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    With fd
        .Title = "Select Google Drive Sync Backup Folder"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Sub
    End With

    Dim pickedPath As String
    pickedPath = Trim(fd.SelectedItems(1))
    If pickedPath = "" Then Exit Sub

    Dim wsSet As Worksheet
    Set wsSet = ThisWorkbook.Worksheets("Settings")
    wsSet.Range("F25").Value = pickedPath
    modSecurity.LogAudit "Settings", "SETTINGS_UPDATED", "Google Drive Backup Path set to: " & pickedPath
    MsgBox "Google Drive Backup Path updated:" & vbCrLf & pickedPath, vbInformation, "Backup Settings"
    Exit Sub
ErrHandler:
    MsgBox "Error selecting folder: " & Err.Description, vbCritical, "Backup Settings"
End Sub

Private Function SheetExistsInWb(ByVal wb As Workbook, ByVal sName As String) As Boolean
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = wb.Worksheets(sName)
    SheetExistsInWb = (Not ws Is Nothing)
    Err.Clear
End Function

Private Function FindHeaderRow(ByVal ws As Worksheet, ByVal colIdx As Long, ByVal headerText As String, _
                               Optional ByVal maxScan As Long = 15) As Long
    Dim r As Long
    FindHeaderRow = 0
    For r = 1 To maxScan
        If StrComp(Trim(CStr(ws.Cells(r, colIdx).Value & "")), headerText, vbTextCompare) = 0 Then
            FindHeaderRow = r
            Exit Function
        End If
    Next r
End Function

Private Function FindHeaderCol(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal headerText As String, _
                               Optional ByVal maxCols As Long = 20) As Long
    Dim c As Long
    FindHeaderCol = 0
    If hdrRow <= 0 Then Exit Function
    For c = 1 To maxCols
        If InStr(1, Trim(CStr(ws.Cells(hdrRow, c).Value & "")), headerText, vbTextCompare) > 0 Then
            FindHeaderCol = c
            Exit Function
        End If
    Next c
End Function

Private Sub LockHideFormula(ByVal rng As Range)
    On Error Resume Next
    rng.Locked = True
    rng.FormulaHidden = True
End Sub

Private Sub ProtectTargetSheet(ByVal ws As Worksheet)
    On Error Resume Next
    modSecurity.ProtectSheetUIOnly ws
End Sub

Private Function MigrateCustomers(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "08_Customer_Master") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("08_Customer_Master")
    Set wsTgt = tgtWb.Worksheets("08_Customer_Master")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Customer ID", 15)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Customer ID", 15)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim colVat As Long, colIt As Long, colBf As Long, colBfDt As Long, colTin As Long, colBin As Long
    colVat = FindHeaderCol(wsSrc, hdrSrc, "VAT", 16 + srcOff)
    colIt = FindHeaderCol(wsSrc, hdrSrc, "IT", 16 + srcOff)
    colBf = FindHeaderCol(wsSrc, hdrSrc, "Opening B/F", 16 + srcOff)
    colBfDt = FindHeaderCol(wsSrc, hdrSrc, "B/F Date", 16 + srcOff)
    colTin = FindHeaderCol(wsSrc, hdrSrc, "TIN", 16 + srcOff)
    colBin = FindHeaderCol(wsSrc, hdrSrc, "BIN", 16 + srcOff)

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblCustomers")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 1 + srcOff).End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim cidRaw As String, cname As String
        cidRaw = Trim(CStr(wsSrc.Cells(sr, 1 + srcOff).Value & ""))
        cname = Trim(CStr(wsSrc.Cells(sr, 3 + srcOff).Value & ""))
        If cidRaw <> "" And cname <> "" And Not wsSrc.Cells(sr, 1 + srcOff).HasFormula Then
            Dim keySrc As String
            keySrc = cidRaw & "|" & UCase(cname)
            Dim foundLr As ListRow
            Set foundLr = Nothing

            If Not tblTgt.DataBodyRange Is Nothing Then
                For tr = 1 To tblTgt.DataBodyRange.Rows.Count
                    Dim tCid As String, tName As String
                    tCid = Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 1).Value & ""))
                    tName = Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 3).Value & ""))
                    If StrComp(tCid & "|" & UCase(tName), keySrc, vbBinaryCompare) = 0 Then
                        Set foundLr = tblTgt.ListRows(tr)
                        Exit For
                    End If
                Next tr
            End If

            If foundLr Is Nothing Then
                If tblTgt.ListRows.Count = 1 And Trim(CStr(tblTgt.DataBodyRange.Cells(1, 1).Value & "")) = "" Then
                    Set foundLr = tblTgt.ListRows(1)
                Else
                    Set foundLr = tblTgt.ListRows.Add
                End If
                Dim rNum As Long
                rNum = foundLr.Range.Row
                foundLr.Range.Cells(1, 1).NumberFormat = "0"
                foundLr.Range.Cells(1, 1).Value = wsSrc.Cells(sr, 1 + srcOff).Value
                foundLr.Range.Cells(1, 3).Value = cname
                foundLr.Range.Cells(1, 7).Formula = "=SUMIFS('06_Bill_Register'!$N$7:$N$5002,'06_Bill_Register'!$G$7:$G$5002,D" & rNum & ")"
                foundLr.Range.Cells(1, 7).NumberFormat = "#,##0.00"
                LockHideFormula foundLr.Range.Cells(1, 7)
                foundLr.Range.Cells(1, 8).NumberFormat = "0.0%"
                foundLr.Range.Cells(1, 8).Value = 0
                foundLr.Range.Cells(1, 9).NumberFormat = "0.0%"
                foundLr.Range.Cells(1, 9).Value = 0
                foundLr.Range.Cells(1, 10).NumberFormat = "#,##0.00"
                foundLr.Range.Cells(1, 10).Value = 0
            End If

            foundLr.Range.Cells(1, 2).Value = Trim(CStr(wsSrc.Cells(sr, 2 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 4).Value = Trim(CStr(wsSrc.Cells(sr, 4 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 5).NumberFormat = "@"
            foundLr.Range.Cells(1, 5).Value = Trim(CStr(wsSrc.Cells(sr, 5 + srcOff).Value & ""))
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & ""))
            If stVal = "" Then stVal = "Active"
            foundLr.Range.Cells(1, 6).Value = stVal

            If colVat > 0 And IsNumeric(wsSrc.Cells(sr, colVat).Value) And Trim(CStr(wsSrc.Cells(sr, colVat).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 8).NumberFormat = "0.0%"
                foundLr.Range.Cells(1, 8).Value = CDbl(wsSrc.Cells(sr, colVat).Value)
            End If
            If colIt > 0 And IsNumeric(wsSrc.Cells(sr, colIt).Value) And Trim(CStr(wsSrc.Cells(sr, colIt).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 9).NumberFormat = "0.0%"
                foundLr.Range.Cells(1, 9).Value = CDbl(wsSrc.Cells(sr, colIt).Value)
            End If
            If colBf > 0 And IsNumeric(wsSrc.Cells(sr, colBf).Value) And Trim(CStr(wsSrc.Cells(sr, colBf).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 10).NumberFormat = "#,##0.00"
                foundLr.Range.Cells(1, 10).Value = CDbl(wsSrc.Cells(sr, colBf).Value)
            End If
            If colBfDt > 0 And Trim(CStr(wsSrc.Cells(sr, colBfDt).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 11).NumberFormat = "dd-mmm-yyyy"
                foundLr.Range.Cells(1, 11).Value = wsSrc.Cells(sr, colBfDt).Value
            End If
            If tblTgt.ListColumns.Count >= 13 Then
                If colTin > 0 Then
                    Dim tinTxt As String: tinTxt = CleanImpText(wsSrc.Cells(sr, colTin).Value)
                    If tinTxt <> "" Then
                        foundLr.Range.Cells(1, 12).NumberFormat = "@"
                        foundLr.Range.Cells(1, 12).Value = tinTxt
                    End If
                End If
                If colBin > 0 Then
                    Dim binTxt As String: binTxt = CleanImpText(wsSrc.Cells(sr, colBin).Value)
                    If binTxt <> "" Then
                        foundLr.Range.Cells(1, 13).NumberFormat = "@"
                        foundLr.Range.Cells(1, 13).Value = binTxt
                    End If
                End If
            End If
            foundLr.Range.Range("B1:F1").Locked = False
            foundLr.Range.Range("B1:F1").FormulaHidden = False
            foundLr.Range.Range("H1:M1").Locked = False
            foundLr.Range.Range("H1:M1").FormulaHidden = False
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateCustomers = cnt
End Function

Private Function MigrateProducts(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "09_Product_Master") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("09_Product_Master")
    Set wsTgt = tgtWb.Worksheets("09_Product_Master")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Code", 12)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Code", 12)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblProducts")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 1 + srcOff).End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim pCode As String, pName As String
        pCode = Trim(CStr(wsSrc.Cells(sr, 1 + srcOff).Value & ""))
        pName = Trim(CStr(wsSrc.Cells(sr, 2 + srcOff).Value & ""))
        If pCode <> "" And pName <> "" Then
            Dim foundLr As ListRow
            Set foundLr = Nothing
            If Not tblTgt.DataBodyRange Is Nothing Then
                For tr = 1 To tblTgt.DataBodyRange.Rows.Count
                    If StrComp(Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 1).Value & "")), pCode, vbTextCompare) = 0 Then
                        Set foundLr = tblTgt.ListRows(tr)
                        Exit For
                    End If
                Next tr
            End If

            If foundLr Is Nothing Then
                Set foundLr = tblTgt.ListRows.Add
                Dim rNum As Long
                rNum = foundLr.Range.Row
                foundLr.Range.Cells(1, 1).Value = wsSrc.Cells(sr, 1 + srcOff).Value
                foundLr.Range.Cells(1, 7).Formula = "=SUMIFS('07_Bill_Items_DB'!$I$7:$I$15002,'07_Bill_Items_DB'!$G$7:$G$15002,E" & rNum & ")"
                foundLr.Range.Cells(1, 7).NumberFormat = "#,##0.00"
                LockHideFormula foundLr.Range.Cells(1, 7)
            End If

            foundLr.Range.Cells(1, 2).Value = pName
            foundLr.Range.Cells(1, 3).Value = Trim(CStr(wsSrc.Cells(sr, 3 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 4).Value = Trim(CStr(wsSrc.Cells(sr, 4 + srcOff).Value & ""))
            If IsNumeric(wsSrc.Cells(sr, 5 + srcOff).Value) And Trim(CStr(wsSrc.Cells(sr, 5 + srcOff).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 5).NumberFormat = "#,##0.00"
                foundLr.Range.Cells(1, 5).Value = CDbl(wsSrc.Cells(sr, 5 + srcOff).Value)
            End If
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & ""))
            If stVal = "" Then stVal = "Active"
            foundLr.Range.Cells(1, 6).Value = stVal
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateProducts = cnt
End Function

Private Function MigrateVehicles(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "10_Vehicle_Master") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("10_Vehicle_Master")
    Set wsTgt = tgtWb.Worksheets("10_Vehicle_Master")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Vehicle Key", 15)
    If hdrSrc = 0 Then hdrSrc = FindHeaderRow(wsSrc, 2, "Customer ID", 15)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Vehicle Key", 15)
        If hdrSrc = 0 Then hdrSrc = FindHeaderRow(wsSrc, 5, "Customer ID", 15)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblVehicles")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 4 + srcOff).End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim cidVal As String, vehNo As String
        cidVal = Trim(CStr(wsSrc.Cells(sr, 2 + srcOff).Value & ""))
        vehNo = Trim(CStr(wsSrc.Cells(sr, 4 + srcOff).Value & ""))
        If cidVal <> "" And vehNo <> "" Then
            Dim keySrc As String
            keySrc = cidVal & "|" & UCase(vehNo)
            Dim foundLr As ListRow
            Set foundLr = Nothing

            If Not tblTgt.DataBodyRange Is Nothing Then
                For tr = 1 To tblTgt.DataBodyRange.Rows.Count
                    Dim tKey As String
                    tKey = Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 2).Value & "")) & "|" & UCase(Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 4).Value & "")))
                    If StrComp(tKey, keySrc, vbBinaryCompare) = 0 Then
                        Set foundLr = tblTgt.ListRows(tr)
                        Exit For
                    End If
                Next tr
            End If

            If foundLr Is Nothing Then
                If tblTgt.ListRows.Count = 1 And Trim(CStr(tblTgt.DataBodyRange.Cells(1, 2).Value & "")) = "" Then
                    Set foundLr = tblTgt.ListRows(1)
                Else
                    Set foundLr = tblTgt.ListRows.Add
                End If
                Dim rNum As Long
                rNum = foundLr.Range.Row
                foundLr.Range.Cells(1, 1).Formula = "=IF(OR(E" & rNum & "="""",G" & rNum & "=""""),"""",E" & rNum & "&""|""&UPPER(TRIM(G" & rNum & ")))"
                LockHideFormula foundLr.Range.Cells(1, 1)
                foundLr.Range.Cells(1, 2).NumberFormat = "0"
                foundLr.Range.Cells(1, 2).Value = wsSrc.Cells(sr, 2 + srcOff).Value
                foundLr.Range.Cells(1, 3).Formula = "=IF(E" & rNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(E" & rNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""""))"
                LockHideFormula foundLr.Range.Cells(1, 3)
                foundLr.Range.Cells(1, 4).Value = vehNo
            End If

            foundLr.Range.Cells(1, 5).Value = Trim(CStr(wsSrc.Cells(sr, 5 + srcOff).Value & ""))
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & ""))
            If stVal = "" Then stVal = "Active"
            foundLr.Range.Cells(1, 6).Value = stVal
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateVehicles = cnt
End Function

Private Function MigrateBillRegister(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "06_Bill_Register") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("06_Bill_Register")
    Set wsTgt = tgtWb.Worksheets("06_Bill_Register")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Memo No", 12)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Memo No", 12)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 1 + srcOff).End(xlUp).Row
    Dim lastTgt As Long
    lastTgt = wsTgt.Cells(wsTgt.Rows.Count, "D").End(xlUp).Row
    If lastTgt < 6 Then lastTgt = 6

    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim memoNo As String
        memoNo = Trim(CStr(wsSrc.Cells(sr, 1 + srcOff).Value & ""))
        If memoNo <> "" Then
            Dim targetRow As Long
            targetRow = 0
            For tr = 7 To lastTgt
                If StrComp(Trim(CStr(wsTgt.Cells(tr, "D").Value & "")), memoNo, vbTextCompare) = 0 Then
                    targetRow = tr
                    Exit For
                End If
            Next tr

            If targetRow = 0 Then
                lastTgt = lastTgt + 1
                targetRow = lastTgt
                If targetRow > 5002 Then
                    Dim fCols As Variant, fc As Variant
                    fCols = Array("F", "H", "K", "M", "N", "P", "R", "S", "U")
                    For Each fc In fCols
                        wsTgt.Cells(targetRow - 1, CStr(fc)).Copy Destination:=wsTgt.Cells(targetRow, CStr(fc))
                        LockHideFormula wsTgt.Cells(targetRow, CStr(fc))
                    Next fc
                End If
            End If

            wsTgt.Cells(targetRow, "D").Value = memoNo
            wsTgt.Cells(targetRow, "E").NumberFormat = "dd-mmm-yyyy"
            wsTgt.Cells(targetRow, "E").Value = wsSrc.Cells(sr, 2 + srcOff).Value
            wsTgt.Cells(targetRow, "G").NumberFormat = "0"
            wsTgt.Cells(targetRow, "G").Value = wsSrc.Cells(sr, 4 + srcOff).Value
            wsTgt.Cells(targetRow, "I").Value = Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & ""))
            wsTgt.Cells(targetRow, "J").NumberFormat = "#,##0"
            wsTgt.Cells(targetRow, "J").Value = Val(wsSrc.Cells(sr, 7 + srcOff).Value)
            wsTgt.Cells(targetRow, "L").NumberFormat = "0.0%"
            wsTgt.Cells(targetRow, "L").Value = Val(wsSrc.Cells(sr, 9 + srcOff).Value)
            wsTgt.Cells(targetRow, "O").NumberFormat = "0.0%"
            wsTgt.Cells(targetRow, "O").Value = Val(wsSrc.Cells(sr, 12 + srcOff).Value)
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 14 + srcOff).Value & ""))
            If stVal = "" Then stVal = "Saved"
            wsTgt.Cells(targetRow, "Q").Value = stVal
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateBillRegister = cnt
End Function

Private Function MigrateBillItems(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "07_Bill_Items_DB") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("07_Bill_Items_DB")
    Set wsTgt = tgtWb.Worksheets("07_Bill_Items_DB")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Line Key", 12)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Line Key", 12)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 2 + srcOff).End(xlUp).Row
    Dim lastTgt As Long
    lastTgt = wsTgt.Cells(wsTgt.Rows.Count, "E").End(xlUp).Row
    If lastTgt < 6 Then lastTgt = 6

    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim lineKey As String, memoNo As String
        lineKey = Trim(CStr(wsSrc.Cells(sr, 1 + srcOff).Value & ""))
        memoNo = Trim(CStr(wsSrc.Cells(sr, 2 + srcOff).Value & ""))
        If lineKey <> "" And memoNo <> "" Then
            Dim targetRow As Long
            targetRow = 0
            For tr = 7 To lastTgt
                If StrComp(Trim(CStr(wsTgt.Cells(tr, "D").Value & "")), lineKey, vbTextCompare) = 0 Then
                    targetRow = tr
                    Exit For
                End If
            Next tr

            If targetRow = 0 Then
                lastTgt = lastTgt + 1
                targetRow = lastTgt
            End If

            wsTgt.Cells(targetRow, "D").Value = lineKey
            wsTgt.Cells(targetRow, "E").Value = memoNo
            wsTgt.Cells(targetRow, "F").Value = wsSrc.Cells(sr, 3 + srcOff).Value
            wsTgt.Cells(targetRow, "G").Value = Trim(CStr(wsSrc.Cells(sr, 4 + srcOff).Value & ""))
            wsTgt.Cells(targetRow, "H").Value = Trim(CStr(wsSrc.Cells(sr, 5 + srcOff).Value & ""))
            wsTgt.Cells(targetRow, "I").NumberFormat = "#,##0.00"
            wsTgt.Cells(targetRow, "I").HorizontalAlignment = xlRight
            wsTgt.Cells(targetRow, "I").Value = Val(wsSrc.Cells(sr, 6 + srcOff).Value)
            wsTgt.Cells(targetRow, "J").NumberFormat = "#,##0.00"
            wsTgt.Cells(targetRow, "J").HorizontalAlignment = xlRight
            wsTgt.Cells(targetRow, "J").Value = Val(wsSrc.Cells(sr, 7 + srcOff).Value)
            wsTgt.Cells(targetRow, "K").Formula = "=ROUND(I" & targetRow & "*J" & targetRow & ",2)"
            wsTgt.Cells(targetRow, "K").NumberFormat = "#,##0.00"
            wsTgt.Cells(targetRow, "K").HorizontalAlignment = xlRight
            LockHideFormula wsTgt.Cells(targetRow, "K")
            wsTgt.Cells(targetRow, "L").NumberFormat = "@"
            wsTgt.Cells(targetRow, "L").Value = Trim(CStr(wsSrc.Cells(sr, 9 + srcOff).Value & ""))
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateBillItems = cnt
End Function

Private Function MigratePayments(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "11_Payment_Register") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("11_Payment_Register")
    Set wsTgt = tgtWb.Worksheets("11_Payment_Register")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Receipt No", 12)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Receipt No", 12)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblPayments")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 1 + srcOff).End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim rcptNo As String
        rcptNo = Trim(CStr(wsSrc.Cells(sr, 1 + srcOff).Value & ""))
        If rcptNo <> "" Then
            Dim foundLr As ListRow
            Set foundLr = Nothing
            If Not tblTgt.DataBodyRange Is Nothing Then
                For tr = 1 To tblTgt.DataBodyRange.Rows.Count
                    If StrComp(Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 1).Value & "")), rcptNo, vbTextCompare) = 0 Then
                        Set foundLr = tblTgt.ListRows(tr)
                        Exit For
                    End If
                Next tr
            End If

            If foundLr Is Nothing Then
                If tblTgt.ListRows.Count = 1 And Trim(CStr(tblTgt.DataBodyRange.Cells(1, 1).Value & "")) = "" Then
                    Set foundLr = tblTgt.ListRows(1)
                Else
                    Set foundLr = tblTgt.ListRows.Add
                End If
            End If

            Dim rNum As Long
            rNum = foundLr.Range.Row
            foundLr.Range.Cells(1, 1).Value = rcptNo
            foundLr.Range.Cells(1, 2).NumberFormat = "dd-mmm-yyyy"
            foundLr.Range.Cells(1, 2).Value = wsSrc.Cells(sr, 2 + srcOff).Value
            foundLr.Range.Cells(1, 3).NumberFormat = "0"
            foundLr.Range.Cells(1, 3).Value = wsSrc.Cells(sr, 3 + srcOff).Value
            foundLr.Range.Cells(1, 4).Formula = "=IF(F" & rNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(F" & rNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""""))"
            LockHideFormula foundLr.Range.Cells(1, 4)
            foundLr.Range.Cells(1, 5).Value = Trim(CStr(wsSrc.Cells(sr, 5 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 6).NumberFormat = "@"
            foundLr.Range.Cells(1, 6).Value = Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 7).Value = Trim(CStr(wsSrc.Cells(sr, 7 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 8).Value = Trim(CStr(wsSrc.Cells(sr, 8 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 9).NumberFormat = "#,##0.00"
            foundLr.Range.Cells(1, 9).Value = Val(wsSrc.Cells(sr, 9 + srcOff).Value)
            foundLr.Range.Cells(1, 10).Value = Trim(CStr(wsSrc.Cells(sr, 10 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 11).NumberFormat = "#,##0.00"
            If StrComp(Trim(CStr(wsSrc.Cells(hdrSrc, 11 + srcOff).Value & "")), "IT Deduction", vbTextCompare) = 0 Then
                foundLr.Range.Cells(1, 11).Value = Val(wsSrc.Cells(sr, 11 + srcOff).Value)
            Else
                foundLr.Range.Cells(1, 11).Value = 0
            End If
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigratePayments = cnt
End Function

Private Function MigrateDailySales(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "17_Daily_Sales_Log") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("17_Daily_Sales_Log")
    Set wsTgt = tgtWb.Worksheets("17_Daily_Sales_Log")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Entry ID", 15)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Entry ID", 15)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblDailySales")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 1 + srcOff).End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim entId As String
        entId = Trim(CStr(wsSrc.Cells(sr, 1 + srcOff).Value & ""))
        If entId <> "" Then
            Dim foundLr As ListRow
            Set foundLr = Nothing
            If Not tblTgt.DataBodyRange Is Nothing Then
                For tr = 1 To tblTgt.DataBodyRange.Rows.Count
                    If StrComp(Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 1).Value & "")), entId, vbTextCompare) = 0 Then
                        Set foundLr = tblTgt.ListRows(tr)
                        Exit For
                    End If
                Next tr
            End If

            If foundLr Is Nothing Then
                If tblTgt.ListRows.Count = 1 And Trim(CStr(tblTgt.DataBodyRange.Cells(1, 1).Value & "")) = "" Then
                    Set foundLr = tblTgt.ListRows(1)
                Else
                    Set foundLr = tblTgt.ListRows.Add
                End If
            End If

            Dim rNum As Long
            rNum = foundLr.Range.Row
            foundLr.Range.Cells(1, 1).Value = entId
            foundLr.Range.Cells(1, 2).NumberFormat = "dd-mmm-yyyy"
            foundLr.Range.Cells(1, 2).Value = wsSrc.Cells(sr, 2 + srcOff).Value
            foundLr.Range.Cells(1, 3).NumberFormat = "General"
            foundLr.Range.Cells(1, 3).Formula = "=IF(AND(E" & rNum & "<>"""",ISNUMBER(E" & rNum & ")),TEXT(E" & rNum & ",""mmmm yyyy""),"""")"
            LockHideFormula foundLr.Range.Cells(1, 3)
            foundLr.Range.Cells(1, 4).NumberFormat = "0"
            foundLr.Range.Cells(1, 4).Value = wsSrc.Cells(sr, 4 + srcOff).Value
            foundLr.Range.Cells(1, 5).Formula = "=IF(G" & rNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(G" & rNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""""))"
            LockHideFormula foundLr.Range.Cells(1, 5)
            foundLr.Range.Cells(1, 6).Value = Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 7).Value = Trim(CStr(wsSrc.Cells(sr, 7 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 8).NumberFormat = "@"
            foundLr.Range.Cells(1, 8).Value = Trim(CStr(wsSrc.Cells(sr, 8 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 9).NumberFormat = "#,##0.00"
            foundLr.Range.Cells(1, 9).Value = Val(wsSrc.Cells(sr, 9 + srcOff).Value)
            foundLr.Range.Cells(1, 10).NumberFormat = "#,##0.00"
            foundLr.Range.Cells(1, 10).Value = Val(wsSrc.Cells(sr, 10 + srcOff).Value)
            foundLr.Range.Cells(1, 11).Formula = "=IF(OR(L" & rNum & "="""",M" & rNum & "=""""),0,ROUND(L" & rNum & "*M" & rNum & ",2))"
            foundLr.Range.Cells(1, 11).NumberFormat = "#,##0.00"
            LockHideFormula foundLr.Range.Cells(1, 11)
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 12 + srcOff).Value & ""))
            If stVal = "" Then stVal = "Pending Monthly"
            foundLr.Range.Cells(1, 12).Value = stVal
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateDailySales = cnt
End Function

Private Function MigrateUsersAndMatrix(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "14_User_Admin") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("14_User_Admin")
    Set wsTgt = tgtWb.Worksheets("14_User_Admin")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "User ID", 12)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "User ID", 12)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim tblUsersTgt As ListObject, tblAccTgt As ListObject
    Set tblUsersTgt = wsTgt.ListObjects("tblUsers")
    Set tblAccTgt = wsTgt.ListObjects("tblAccessMatrix")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 1 + srcOff).End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim uid As String
        uid = Trim(CStr(wsSrc.Cells(sr, 1 + srcOff).Value & ""))
        If uid <> "" Then
            Dim foundLr As ListRow
            Set foundLr = Nothing
            If Not tblUsersTgt.DataBodyRange Is Nothing Then
                For tr = 1 To tblUsersTgt.DataBodyRange.Rows.Count
                    If StrComp(Trim(CStr(tblUsersTgt.DataBodyRange.Cells(tr, 1).Value & "")), uid, vbTextCompare) = 0 Then
                        Set foundLr = tblUsersTgt.ListRows(tr)
                        Exit For
                    End If
                Next tr
            End If

            If foundLr Is Nothing Then
                Set foundLr = tblUsersTgt.ListRows.Add
                foundLr.Range.Cells(1, 1).Value = uid
            End If

            foundLr.Range.Cells(1, 2).Value = Trim(CStr(wsSrc.Cells(sr, 2 + srcOff).Value & ""))
            foundLr.Range.Cells(1, 3).Value = Trim(CStr(wsSrc.Cells(sr, 3 + srcOff).Value & ""))
            Dim pCode As String
            pCode = Trim(CStr(wsSrc.Cells(sr, 4 + srcOff).Value & ""))
            If pCode <> "" Then
                foundLr.Range.Cells(1, 4).Value = pCode
                foundLr.Range.Cells(1, 4).Locked = True
                foundLr.Range.Cells(1, 4).FormulaHidden = True
            End If
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 5 + srcOff).Value & ""))
            If stVal = "" Then stVal = "Active"
            foundLr.Range.Cells(1, 5).Value = stVal
            If Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 6).NumberFormat = "dd-mmm-yyyy hh:mm"
                foundLr.Range.Cells(1, 6).Value = wsSrc.Cells(sr, 6 + srcOff).Value
            End If
            cnt = cnt + 1
        End If
    Next sr

    ' Sync tblAccessMatrix (Columns H:Q in old, K:T with A:C Sidebar)
    Dim hdrAcc As Long
    hdrAcc = FindHeaderRow(wsSrc, 8 + srcOff, "User ID", 12)
    If hdrAcc > 0 Then
        Dim lastAccSrc As Long
        lastAccSrc = wsSrc.Cells(wsSrc.Rows.Count, 8 + srcOff).End(xlUp).Row
        For sr = hdrAcc + 1 To lastAccSrc
            Dim aUid As String
            aUid = Trim(CStr(wsSrc.Cells(sr, 8 + srcOff).Value & ""))
            If aUid <> "" Then
                Dim accLr As ListRow
                Set accLr = Nothing
                If Not tblAccTgt.DataBodyRange Is Nothing Then
                    For tr = 1 To tblAccTgt.DataBodyRange.Rows.Count
                        If StrComp(Trim(CStr(tblAccTgt.DataBodyRange.Cells(tr, 1).Value & "")), aUid, vbTextCompare) = 0 Then
                            Set accLr = tblAccTgt.ListRows(tr)
                            Exit For
                        End If
                    Next tr
                End If
                If accLr Is Nothing Then
                    Set accLr = tblAccTgt.ListRows.Add
                    accLr.Range.Cells(1, 1).Value = aUid
                End If
                Dim colC As Long
                For colC = 2 To 11
                    Dim permVal As String
                    permVal = Trim(CStr(wsSrc.Cells(sr, 7 + srcOff + colC).Value & ""))
                    If permVal = "" Then
                        If colC = 11 Then
                            permVal = "Yes"
                        Else
                            permVal = "No"
                        End If
                    End If
                    accLr.Range.Cells(1, colC).Value = permVal
                Next colC
            End If
        Next sr
    End If

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateUsersAndMatrix = cnt
End Function

Private Function MigrateAuditLogs(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "15_Audit_Log") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("15_Audit_Log")
    Set wsTgt = tgtWb.Worksheets("15_Audit_Log")

    Dim hdrSrc As Long, srcOff As Long
    srcOff = 0
    hdrSrc = FindHeaderRow(wsSrc, 1, "Log ID", 12)
    If hdrSrc = 0 Then
        hdrSrc = FindHeaderRow(wsSrc, 4, "Log ID", 12)
        If hdrSrc > 0 Then srcOff = 3
    End If
    If hdrSrc = 0 Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastTgt As Long
    lastTgt = wsTgt.Cells(wsTgt.Rows.Count, "D").End(xlUp).Row
    If lastTgt < 6 Then lastTgt = 6

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, 1 + srcOff).End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim sAct As String, sMod As String, sDet As String, sUser As String
        sUser = Trim(CStr(wsSrc.Cells(sr, 3 + srcOff).Value & ""))
        sMod = Trim(CStr(wsSrc.Cells(sr, 5 + srcOff).Value & ""))
        sAct = Trim(CStr(wsSrc.Cells(sr, 6 + srcOff).Value & ""))
        sDet = Trim(CStr(wsSrc.Cells(sr, 7 + srcOff).Value & ""))
        If sAct <> "" Then
            Dim tsKey As String
            On Error Resume Next
            tsKey = Format(wsSrc.Cells(sr, 2 + srcOff).Value, "yyyymmddhhnnss")
            On Error GoTo 0
            Dim sig As String
            sig = tsKey & "|" & UCase(sUser) & "|" & UCase(sAct) & "|" & UCase(sDet)

            Dim dupFound As Boolean
            dupFound = False
            For tr = 7 To lastTgt
                Dim tTs As String
                On Error Resume Next
                tTs = Format(wsTgt.Cells(tr, 5).Value, "yyyymmddhhnnss")
                On Error GoTo 0
                Dim tSig As String
                tSig = tTs & "|" & UCase(Trim(CStr(wsTgt.Cells(tr, 6).Value & ""))) & "|" & _
                       UCase(Trim(CStr(wsTgt.Cells(tr, 9).Value & ""))) & "|" & _
                       UCase(Trim(CStr(wsTgt.Cells(tr, 10).Value & "")))
                If tSig = sig Then
                    dupFound = True
                    Exit For
                End If
            Next tr

            If Not dupFound Then
                lastTgt = lastTgt + 1
                Dim seqNum As Long
                seqNum = lastTgt - 6
                wsTgt.Cells(lastTgt, 4).Value = "LOG-" & Format(seqNum, "00000")
                wsTgt.Cells(lastTgt, 5).NumberFormat = "dd-mmm-yyyy hh:mm:ss"
                wsTgt.Cells(lastTgt, 5).Value = wsSrc.Cells(sr, 2 + srcOff).Value
                wsTgt.Cells(lastTgt, 6).Value = sUser
                wsTgt.Cells(lastTgt, 7).Value = Trim(CStr(wsSrc.Cells(sr, 4 + srcOff).Value & ""))
                wsTgt.Cells(lastTgt, 8).Value = sMod
                wsTgt.Cells(lastTgt, 9).Value = sAct
                wsTgt.Cells(lastTgt, 10).Value = sDet
                wsTgt.Range("D" & lastTgt & ":J" & lastTgt).Font.Name = "Calibri"
                wsTgt.Range("D" & lastTgt & ":J" & lastTgt).Font.Size = 9.5
                wsTgt.Range("D" & lastTgt & ":J" & lastTgt).Locked = True
                wsTgt.Range("D" & lastTgt & ":J" & lastTgt).FormulaHidden = True
                cnt = cnt + 1
            End If
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateAuditLogs = cnt
End Function

Private Function MigrateOwnerAccounts(ByVal srcWb As Workbook, ByVal tgtWb As Workbook) As Long
    If Not SheetExistsInWb(srcWb, "Settings") Then Exit Function
    Dim wsSrc As Worksheet, wsTgt As Worksheet
    Set wsSrc = srcWb.Worksheets("Settings")
    Set wsTgt = tgtWb.Worksheets("Settings")

    Dim tblSrc As ListObject, tblTgt As ListObject
    On Error Resume Next
    Set tblSrc = wsSrc.ListObjects("tblOwnerAccounts")
    Set tblTgt = wsTgt.ListObjects("tblOwnerAccounts")
    On Error GoTo 0
    If tblSrc Is Nothing Or tblTgt Is Nothing Then Exit Function
    If tblSrc.DataBodyRange Is Nothing Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0
    For sr = 1 To tblSrc.DataBodyRange.Rows.Count
        Dim accId As String, bizName As String
        accId = Trim(CStr(tblSrc.DataBodyRange.Cells(sr, 1).Value & ""))
        bizName = Trim(CStr(tblSrc.DataBodyRange.Cells(sr, 2).Value & ""))
        If accId <> "" And bizName <> "" Then
            Dim foundLr As ListRow
            Set foundLr = Nothing
            If Not tblTgt.DataBodyRange Is Nothing Then
                For tr = 1 To tblTgt.DataBodyRange.Rows.Count
                    If StrComp(Trim(CStr(tblTgt.DataBodyRange.Cells(tr, 1).Value & "")), accId, vbTextCompare) = 0 Then
                        Set foundLr = tblTgt.ListRows(tr)
                        Exit For
                    End If
                Next tr
            End If
            If foundLr Is Nothing Then
                Set foundLr = tblTgt.ListRows.Add
                foundLr.Range.Cells(1, 1).Value = accId
            End If
            Dim cc As Long
            For cc = 2 To 9
                If cc = 6 Or cc = 8 Then foundLr.Range.Cells(1, cc).NumberFormat = "@"
                foundLr.Range.Cells(1, cc).Value = Trim(CStr(tblSrc.DataBodyRange.Cells(sr, cc).Value & ""))
            Next cc
            cnt = cnt + 1
        End If
    Next sr

    If wasProt Then ProtectTargetSheet wsTgt
    MigrateOwnerAccounts = cnt
End Function

Public Sub ImportDataFromPreviousVersion()
    MigrateFromOldWorkbookCore "", False
End Sub

Public Sub ImportDataFromPreviousVersionFile(ByVal srcPath As String, Optional ByVal silentMode As Boolean = False)
    MigrateFromOldWorkbookCore srcPath, silentMode
End Sub

Public Sub MigrateFromOldWorkbook()
    MigrateFromOldWorkbookCore "", False
End Sub

Private Sub MigrateFromOldWorkbookCore(ByVal explicitOldPath As String, ByVal silentMode As Boolean)
    On Error GoTo ErrHandler
    If StrComp(Trim(modSecurity.gCurrentRole), "Cashier", vbTextCompare) = 0 Then
        If Not silentMode Then
            MsgBox "Access Denied: Cashier role cannot run workbook version migration.", vbExclamation, "Access Control"
        End If
        modSecurity.LogAudit "Migration", "ACCESS_DENIED_MIGRATION", "Blocked migration attempt for Cashier role"
        Exit Sub
    End If
    If Not (modSecurity.HasPermission("Can_Settings", Not silentMode) Or StrComp(Trim(modSecurity.gCurrentRole), "Admin", vbTextCompare) = 0) Then Exit Sub

    If ThisWorkbook.Path = "" Then
        If Not silentMode Then
            MsgBox "Please save this workbook locally before migrating data.", vbExclamation, "Safe Data Migration"
        End If
        Exit Sub
    End If

    If Trim(explicitOldPath) = "" And Not silentMode Then
        If MsgBox("Safe Data Migration imports historical records (Customers & B/F, Products, Vehicles, Bills, Line Items, Payments, Daily Sales, Users & Audit Logs) from an older workbook without overwriting new formulas or UI layout." & vbCrLf & vbCrLf & _
                  "A safety backup of the current workbook will be created first. Continue?", _
                  vbYesNo + vbQuestion, "Safe Data Migration") <> vbYes Then Exit Sub
    End If

    ' 1. Automatic Safety Backup first (keep newest 15 snapshots)
    Dim backupDir As String
    backupDir = ThisWorkbook.Path & "\Backups"
    If Dir(backupDir, vbDirectory) = "" Then MkDir backupDir
    Dim preMigPath As String
    preMigPath = backupDir & "\BuildX_PreMigration_" & Format(Now, "yyyymmdd_hhnnss") & ".xlsm"
    ThisWorkbook.SaveCopyAs preMigPath
    ThisWorkbook.SaveCopyAs backupDir & "\BuildX_Pump_Manager_LATEST_BACKUP.xlsm"
    RotateNamedBackups backupDir, "BuildX_PreMigration_*.xlsm", 15

    ' 2. File Picker for source workbook
    Dim srcPath As String
    srcPath = Trim(explicitOldPath)
    If srcPath = "" Then
        Dim fd As FileDialog
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .Title = "Select Older Sarker Brothers Workbook to Import Data From"
            .AllowMultiSelect = False
            .Filters.Clear
            .Filters.Add "Excel Workbooks", "*.xlsm; *.xlsb; *.xlsx"
            If .Show <> -1 Then Exit Sub
        End With
        srcPath = Trim(fd.SelectedItems(1))
    End If
    If srcPath = "" Then Exit Sub
    If Dir(srcPath) = "" Then
        If Not silentMode Then MsgBox "Selected previous workbook was not found:" & vbCrLf & srcPath, vbExclamation, "Safe Data Migration"
        Exit Sub
    End If
    If StrComp(srcPath, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        If Not silentMode Then MsgBox "Please select an older source workbook, not the currently open file.", vbExclamation, "Safe Data Migration"
        Exit Sub
    End If

    Dim prevScreen As Boolean, prevAlerts As Boolean, prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim prevSec As MsoAutomationSecurity
    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    prevSec = Application.AutomationSecurity

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutomationSecurity = msoAutomationSecurityForceDisable

    Dim srcWb As Workbook
    Set srcWb = Application.Workbooks.Open(Filename:=srcPath, UpdateLinks:=0, ReadOnly:=True)

    Dim cCust As Long, cProd As Long, cVeh As Long
    Dim cReg As Long, cItems As Long, cPay As Long, cDaily As Long
    Dim cUsers As Long, cAudit As Long

    cCust = MigrateCustomers(srcWb, ThisWorkbook)
    cProd = MigrateProducts(srcWb, ThisWorkbook)
    cVeh = MigrateVehicles(srcWb, ThisWorkbook)
    cReg = MigrateBillRegister(srcWb, ThisWorkbook)
    cItems = MigrateBillItems(srcWb, ThisWorkbook)
    cPay = MigratePayments(srcWb, ThisWorkbook)
    cDaily = MigrateDailySales(srcWb, ThisWorkbook)
    cUsers = MigrateUsersAndMatrix(srcWb, ThisWorkbook)
    cAudit = MigrateAuditLogs(srcWb, ThisWorkbook)
    Dim cOwn As Long
    cOwn = MigrateOwnerAccounts(srcWb, ThisWorkbook)

    srcWb.Close SaveChanges:=False
    Set srcWb = Nothing

    Application.Calculation = xlCalculationAutomatic
    Application.CalculateFull

    On Error Resume Next
    modAccounting.RefreshDueReport
    modAccounting.GenerateCustomerLedger
    modAutoBill.RefreshMemoOwnerInspector
    On Error GoTo ErrHandler

    Dim srcName As String
    srcName = Mid(srcPath, InStrRev(srcPath, "\") + 1)
    Dim summaryAudit As String
    summaryAudit = "From=" & srcName & " | Bills=" & cReg & ", Items=" & cItems & ", Cust=" & cCust & _
                   ", Prod=" & cProd & ", Veh=" & cVeh & ", Pay=" & cPay & ", Daily=" & cDaily & _
                   ", Users=" & cUsers & ", Audit=" & cAudit
    modSecurity.LogAudit "Migration", "DATA_MIGRATED", summaryAudit

    Application.AutomationSecurity = prevSec
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen

    Dim wsProtAny As Worksheet
    For Each wsProtAny In ThisWorkbook.Worksheets
        ProtectTargetSheet wsProtAny
    Next wsProtAny
    SafeAutoSaveWorkbook

    If Not silentMode Then
        MsgBox "Data migration completed safely!" & vbCrLf & vbCrLf & _
               "Source: " & srcName & vbCrLf & _
               "Safety Backup: Backups\" & Mid(preMigPath, InStrRev(preMigPath, "\") + 1) & vbCrLf & vbCrLf & _
               "Imported / Synced Records:" & vbCrLf & _
               "  - Customers & B/F: " & cCust & vbCrLf & _
               "  - Products: " & cProd & vbCrLf & _
               "  - Vehicles: " & cVeh & vbCrLf & _
               "  - Bill Register: " & cReg & vbCrLf & _
               "  - Bill Line Items: " & cItems & vbCrLf & _
               "  - Payment Receipts: " & cPay & vbCrLf & _
               "  - Daily Sales Entries: " & cDaily & vbCrLf & _
               "  - Users & Access Matrix: " & cUsers & vbCrLf & _
               "  - Audit Log Entries: " & cAudit, _
               vbInformation, "Safe Data Migration Complete"
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not srcWb Is Nothing Then
        srcWb.Close SaveChanges:=False
        Set srcWb = Nothing
    End If
    Application.Calculation = prevCalc
    Application.AutomationSecurity = prevSec
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    Dim wsAny As Worksheet
    For Each wsAny In ThisWorkbook.Worksheets
        ProtectTargetSheet wsAny
    Next wsAny
    If Not silentMode Then
        MsgBox "Migration error (" & Err.Number & "): " & Err.Description, vbCritical, "Safe Data Migration"
    End If
End Sub

Private Function ExtractJsonValue(ByVal jsonText As String, ByVal keyName As String) As String
    On Error GoTo ErrHandler
    ExtractJsonValue = ""
    Dim posKey As Long, posColon As Long, posQ1 As Long, posQ2 As Long
    Dim searchPat As String
    searchPat = """" & keyName & """"
    posKey = InStr(1, jsonText, searchPat, vbTextCompare)
    If posKey = 0 Then Exit Function

    posColon = InStr(posKey + Len(searchPat), jsonText, ":")
    If posColon = 0 Then Exit Function

    Dim i As Long, ch As String
    For i = posColon + 1 To Len(jsonText)
        ch = Mid(jsonText, i, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then
            Exit For
        End If
    Next i
    If i > Len(jsonText) Then Exit Function

    If Mid(jsonText, i, 1) = """" Then
        posQ1 = i + 1
        Dim res As String
        res = ""
        Dim j As Long
        j = posQ1
        Do While j <= Len(jsonText)
            ch = Mid(jsonText, j, 1)
            If ch = "\" And j < Len(jsonText) Then
                Dim nxt As String
                nxt = Mid(jsonText, j + 1, 1)
                If nxt = "n" Then
                    res = res & vbCrLf
                ElseIf nxt = "t" Then
                    res = res & "  "
                Else
                    res = res & nxt
                End If
                j = j + 2
            ElseIf ch = """" Then
                Exit Do
            Else
                res = res & ch
                j = j + 1
            End If
        Loop
        ExtractJsonValue = Trim(res)
    ElseIf Mid(jsonText, i, 1) = "[" Then
        Dim arrRes As String, arrPos As Long, inStrMode As Boolean, arrCh As String
        arrRes = ""
        inStrMode = False
        arrPos = i + 1
        Dim curItem As String
        curItem = ""
        Do While arrPos <= Len(jsonText)
            arrCh = Mid(jsonText, arrPos, 1)
            If Not inStrMode Then
                If arrCh = """" Then
                    inStrMode = True
                    curItem = ""
                ElseIf arrCh = "]" Then
                    Exit Do
                End If
            Else
                If arrCh = "\" And arrPos < Len(jsonText) Then
                    Dim arrNxt As String
                    arrNxt = Mid(jsonText, arrPos + 1, 1)
                    If arrNxt = "n" Then
                        curItem = curItem & vbCrLf
                    ElseIf arrNxt = "t" Then
                        curItem = curItem & "  "
                    Else
                        curItem = curItem & arrNxt
                    End If
                    arrPos = arrPos + 1
                ElseIf arrCh = """" Then
                    inStrMode = False
                    If Trim(curItem) <> "" Then
                        If arrRes <> "" Then arrRes = arrRes & vbCrLf
                        arrRes = arrRes & "- " & Trim(curItem)
                    End If
                Else
                    curItem = curItem & arrCh
                End If
            End If
            arrPos = arrPos + 1
        Loop
        ExtractJsonValue = Trim(arrRes)
    Else
        Dim k As Long, token As String
        token = ""
        For k = i To Len(jsonText)
            ch = Mid(jsonText, k, 1)
            If ch = "," Or ch = "}" Or ch = vbCr Or ch = vbLf Then Exit For
            token = token & ch
        Next k
        ExtractJsonValue = Trim(token)
    End If
    Exit Function
ErrHandler:
    ExtractJsonValue = ""
End Function

Private Function IsNewerVersion(ByVal candidateVer As String, ByVal currentVer As String) As Boolean
    On Error GoTo ErrHandler
    IsNewerVersion = False
    Dim c1 As String, c2 As String
    c1 = Trim(candidateVer)
    c2 = Trim(currentVer)
    If Left(LCase(c1), 1) = "v" Then c1 = Mid(c1, 2)
    If Left(LCase(c2), 1) = "v" Then c2 = Mid(c2, 2)
    If c1 = "" Then Exit Function

    Dim p1() As String, p2() As String
    p1 = Split(c1, ".")
    p2 = Split(c2, ".")
    Dim maxU As Long
    maxU = IIf(UBound(p1) > UBound(p2), UBound(p1), UBound(p2))

    Dim i As Long, n1 As Long, n2 As Long
    For i = 0 To maxU
        n1 = IIf(i <= UBound(p1), CLng(Val(p1(i))), 0)
        n2 = IIf(i <= UBound(p2), CLng(Val(p2(i))), 0)
        If n1 > n2 Then
            IsNewerVersion = True
            Exit Function
        ElseIf n1 < n2 Then
            IsNewerVersion = False
            Exit Function
        End If
    Next i
    Exit Function
ErrHandler:
    IsNewerVersion = False
End Function

Private Function ReadManifestText(ByVal srcLoc As String) As String
    On Error GoTo ErrHandler
    ReadManifestText = ""
    Dim cleanLoc As String
    cleanLoc = Trim(srcLoc)
    If cleanLoc = "" Then Exit Function

    If LCase(Left(cleanLoc, 7)) = "http://" Or LCase(Left(cleanLoc, 8)) = "https://" Then
        Dim httpObj As Object
        On Error Resume Next
        Set httpObj = CreateObject("WinHttp.WinHttpRequest.5.1")
        If Not httpObj Is Nothing Then
            httpObj.SetTimeouts 2500, 2500, 2500, 3000
            httpObj.Open "GET", cleanLoc, False
            httpObj.Send
            If Err.Number = 0 And httpObj.Status = 200 Then
                ReadManifestText = CStr(httpObj.ResponseText)
                Exit Function
            End If
        End If
        Err.Clear
        Set httpObj = Nothing

        Set httpObj = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        If Not httpObj Is Nothing Then
            httpObj.setTimeouts 2500, 2500, 2500, 3000
            httpObj.Open "GET", cleanLoc, False
            httpObj.Send
            If Err.Number = 0 And httpObj.Status = 200 Then
                ReadManifestText = CStr(httpObj.ResponseText)
                Exit Function
            End If
        End If
        Err.Clear
    Else
        On Error Resume Next
        If Dir(cleanLoc) = "" Then Exit Function
        Err.Clear

        Dim stm As Object
        Set stm = CreateObject("ADODB.Stream")
        If Not stm Is Nothing Then
            stm.Type = 2
            stm.Charset = "utf-8"
            stm.Open
            stm.LoadFromFile cleanLoc
            If Err.Number = 0 Then
                ReadManifestText = stm.ReadText(-1)
                stm.Close
                Exit Function
            End If
            stm.Close
        End If
        Err.Clear

        Dim fNum As Integer, lineStr As String, allTxt As String
        fNum = FreeFile
        Open cleanLoc For Input As #fNum
        Do While Not EOF(fNum)
            Line Input #fNum, lineStr
            allTxt = allTxt & lineStr & vbCrLf
        Loop
        Close #fNum
        ReadManifestText = allTxt
    End If
    Exit Function
ErrHandler:
    On Error Resume Next
    ReadManifestText = ""
End Function

Private Function ResolveManifestLocation(ByVal rawLoc As String) As String
    Dim s As String
    s = Trim(rawLoc)
    If s = "" Then Exit Function
    If LCase(Left(s, 7)) = "http://" Or LCase(Left(s, 8)) = "https://" Then
        If Right(s, 1) = "/" Then
            ResolveManifestLocation = s & "latest.json"
        ElseIf InStr(1, LCase(Mid(s, InStrRev(s, "/") + 1)), ".json") = 0 Then
            ResolveManifestLocation = s & "/latest.json"
        Else
            ResolveManifestLocation = s
        End If
    Else
        If Right(s, 1) = "\" Then s = Left(s, Len(s) - 1)
        If LCase(Right(s, 5)) <> ".json" Then
            If Dir(s & "\latest.json") <> "" Then
                ResolveManifestLocation = s & "\latest.json"
            ElseIf Dir(s & "\version.json") <> "" Then
                ResolveManifestLocation = s & "\version.json"
            Else
                ResolveManifestLocation = s & "\latest.json"
            End If
        Else
            ResolveManifestLocation = s
        End If
    End If
End Function

Public Sub EnsureLockedManifestCell()
    On Error Resume Next
    Dim wsSet As Worksheet
    Set wsSet = ThisWorkbook.Worksheets("Settings")
    If wsSet Is Nothing Then Exit Sub

    Dim needProtect As Boolean
    needProtect = False
    If wsSet.ProtectContents Then
        wsSet.Unprotect modSecurity.SHEET_PASS()
        needProtect = True
    End If

    If StrComp(Trim(CStr(wsSet.Range("F27").Value & "")), Trim(DEFAULT_MANIFEST_URL), vbTextCompare) <> 0 Then
        wsSet.Range("F27").NumberFormat = "@"
        wsSet.Range("F27").Value = DEFAULT_MANIFEST_URL
    End If
    wsSet.Range("F27:H27").Locked = True
    wsSet.Range("F27:H27").FormulaHidden = False
    wsSet.Range("F27:H27").Interior.Color = RGB(238, 242, 246)
    wsSet.Range("F27:H27").Font.Color = RGB(51, 65, 85)

    If needProtect Or True Then
        modSecurity.ProtectSheetUIOnly wsSet
    End If
    Err.Clear
End Sub

Public Sub CheckForUpdateNote(Optional ByVal silentMode As Boolean = False)
    CheckForAppUpdate silentMode
End Sub

Public Sub CheckForAppUpdate(Optional ByVal silentMode As Boolean = False)
    On Error GoTo ErrHandler
    gUpdLatestVer = ""
    gUpdReleaseDate = ""
    gUpdChangelog = ""
    gUpdDownloadUrl = ""
    gUpdManifestSource = ""
    gUpdDownloadedPath = ""
    gUpdExtractedXlsm = ""
    gUpdRunnerPath = ""
    gUpdLastError = ""
    gUpdExpectedSha256 = ""

    EnsureLockedManifestCell
    Dim rawCfg As String
    rawCfg = Trim(DEFAULT_MANIFEST_URL)
    If Not IsAllowedUpdateUrl(rawCfg) Then
        gUpdLastError = "Manifest URL is outside allowed GitHub repository policy."
        If Not silentMode Then MsgBox gUpdLastError, vbCritical, "Update Security"
        Exit Sub
    End If

    If Not silentMode Then
        If Not (modSecurity.HasPermission("Can_Settings", False) Or modSecurity.HasPermission("Can_Dashboard", False)) Then
            MsgBox "Access Denied.", vbExclamation, "Access Control"
            Exit Sub
        End If
    End If

    Dim srcLoc As String
    srcLoc = ResolveManifestLocation(rawCfg)
    gUpdManifestSource = srcLoc

    Dim rawJson As String
    rawJson = ReadManifestText(srcLoc)
    If Trim(rawJson) = "" Then
        gUpdLastError = "Offline or manifest unreachable: " & srcLoc
        If Not silentMode Then
            modSecurity.LogAudit "Updates", "UPDATE_CHECK_OFFLINE", gUpdLastError
            MsgBox "Unable to reach the update manifest right now (offline or path unavailable):" & vbCrLf & _
                   srcLoc & vbCrLf & vbCrLf & _
                   "You can continue working offline normally without interruption." & vbCrLf & _
                   "Need manual release files or help? Contact BuildX Support on WhatsApp: " & SUPPORT_WHATSAPP, _
                   vbExclamation, "BuildX Update Checker (Offline-Safe)"
        End If
        Exit Sub
    End If

    Dim latestVer As String, relDate As String, notes As String, dlUrl As String
    latestVer = ExtractJsonValue(rawJson, "version")
    If latestVer = "" Then latestVer = ExtractJsonValue(rawJson, "latest_version")
    relDate = ExtractJsonValue(rawJson, "release_date")
    If relDate = "" Then relDate = ExtractJsonValue(rawJson, "released_at")
    If relDate = "" Then relDate = ExtractJsonValue(rawJson, "date")
    notes = ExtractJsonValue(rawJson, "changelog")
    If notes = "" Then notes = ExtractJsonValue(rawJson, "migration_notes")
    If notes = "" Then notes = ExtractJsonValue(rawJson, "notes")
    If notes = "" Then notes = ExtractJsonValue(rawJson, "release_notes")
    dlUrl = ExtractJsonValue(rawJson, "download_url")
    If dlUrl = "" Then dlUrl = ExtractJsonValue(rawJson, "url")
    If dlUrl = "" Then dlUrl = ExtractJsonValue(rawJson, "file_url")
    If dlUrl = "" Then dlUrl = ExtractJsonValue(rawJson, "package_url")
    Dim expSha As String
    expSha = LCase(Trim(ExtractJsonValue(rawJson, "sha256")))

    If latestVer = "" Then
        gUpdLastError = "Invalid update manifest format (missing 'version' or 'latest_version') at " & srcLoc
        If Not silentMode Then
            MsgBox "Invalid latest.json manifest format (missing 'version' / 'latest_version') at:" & vbCrLf & _
                   srcLoc & vbCrLf & vbCrLf & _
                   "For support, contact BuildX Support on WhatsApp: " & SUPPORT_WHATSAPP, _
                   vbExclamation, "BuildX Pump Manager — Update Checker"
        End If
        Exit Sub
    End If

    If LCase(Left(dlUrl, 4)) = "http" And Not IsAllowedUpdateUrl(dlUrl) Then
        gUpdLastError = "Blocked untrusted download_url outside official BuildX GitHub repo: " & dlUrl
        modSecurity.LogAudit "Updates", "UPDATE_URL_BLOCKED", gUpdLastError
        If Not silentMode Then MsgBox gUpdLastError, vbCritical, "Update Security Policy"
        Exit Sub
    End If

    gUpdLatestVer = latestVer
    gUpdReleaseDate = relDate
    gUpdChangelog = notes
    gUpdDownloadUrl = dlUrl
    gUpdExpectedSha256 = expSha

    If IsNewerVersion(latestVer, APP_VERSION) Then
        modSecurity.LogAudit "Updates", "UPDATE_AVAILABLE_NOTIFIED", _
            "Latest=" & latestVer & " | Current=" & APP_VERSION & " | Source=" & srcLoc

        If Not silentMode Then
            frmUpdateCenter.Show vbModal
        End If
    Else
        If Not silentMode Then
            MsgBox "BuildX Pump Manager — Complete Filling Station Management." & vbCrLf & _
                   "The Smarter Way to Manage Your Fuel Business." & vbCrLf & vbCrLf & _
                   "You are already running the latest version (" & APP_VERSION & ")." & vbCrLf & _
                   "Manifest Version: " & latestVer & vbCrLf & _
                   "WhatsApp Support: " & SUPPORT_WHATSAPP, vbInformation, "BuildX Pump Manager — About & Updates"
        End If
    End If
    Exit Sub

ErrHandler:
    gUpdLastError = Err.Description
    If Not silentMode Then
        MsgBox "Update check stopped safely (you can keep working offline):" & vbCrLf & _
               Err.Description & vbCrLf & vbCrLf & _
               "BuildX Support WhatsApp: " & SUPPORT_WHATSAPP, vbExclamation, "BuildX Pump Manager — Update Checker"
    End If
End Sub

Private Function ExtractFileNameFromUrlOrPath(ByVal srcLoc As String, ByVal verTag As String) As String
    Dim s As String
    s = Trim(srcLoc)
    Dim qPos As Long
    qPos = InStr(1, s, "?")
    If qPos > 0 Then s = Left(s, qPos - 1)
    qPos = InStr(1, s, "#")
    If qPos > 0 Then s = Left(s, qPos - 1)
    s = Replace(s, "/", "\")
    Dim sep As Long
    sep = InStrRev(s, "\")
    Dim fname As String
    If sep > 0 Then fname = Trim(Mid(s, sep + 1)) Else fname = Trim(s)

    Dim badChars As Variant, bc As Variant
    badChars = Array("<", ">", ":", """", "|", "*", "?", "/")
    For Each bc In badChars
        fname = Replace(fname, CStr(bc), "_")
    Next bc

    Dim lowerFn As String
    lowerFn = LCase(fname)
    If fname = "" Or (Right(lowerFn, 5) <> ".xlsm" And Right(lowerFn, 4) <> ".zip") Then
        Dim cleanV As String
        cleanV = Trim(verTag)
        If cleanV = "" Then cleanV = "latest"
        fname = "BuildX_Pump_Manager_" & cleanV & "_RELEASE.xlsm"
    End If
    ExtractFileNameFromUrlOrPath = fname
End Function

Private Function FindFirstXlsmRecursive(ByVal fso As Object, ByVal folderObj As Object, ByVal depth As Long) As String
    On Error Resume Next
    Dim fl As Object, sf As Object
    For Each fl In folderObj.Files
        If LCase(Right(fl.Name, 5)) = ".xlsm" And Left(fl.Name, 2) <> "~$" Then
            FindFirstXlsmRecursive = fl.Path
            Exit Function
        End If
    Next fl
    If depth < 2 Then
        For Each sf In folderObj.SubFolders
            Dim foundSub As String
            foundSub = FindFirstXlsmRecursive(fso, sf, depth + 1)
            If foundSub <> "" Then
                FindFirstXlsmRecursive = foundSub
                Exit Function
            End If
        Next sf
    End If
End Function

Private Function CreateUpdateRunnerVbs(ByVal updatesDir As String, ByVal targetXlsmPath As String, _
                                       ByVal backupDir As String, ByVal targetVer As String) As String
    On Error GoTo ErrHandler
    Dim vbsPath As String
    vbsPath = updatesDir & "\Update_Runner.vbs"

    Dim escXlsm As String, escName As String, escPrev As String, escBk As String, escVer As String
    escXlsm = Replace(targetXlsmPath, """", """""")
    escName = Replace(Mid(targetXlsmPath, InStrRev(targetXlsmPath, "\") + 1), """", """""")
    escPrev = Replace(ThisWorkbook.FullName, """", """""")
    escBk = Replace(backupDir, """", """""")
    escVer = Replace(IIf(Trim(targetVer) <> "", targetVer, "New Release"), """", """""")

    Dim sb As String
    sb = "' BuildX Safe Release Launcher & Migration Helper" & vbCrLf & _
         "Option Explicit" & vbCrLf & _
         "WScript.Sleep 1500" & vbCrLf & _
         "Dim fso, xlApp, wbNew, msg" & vbCrLf & _
         "Set fso = CreateObject(""Scripting.FileSystemObject"")" & vbCrLf & _
         "If Not fso.FileExists(""" & escXlsm & """) Then" & vbCrLf & _
         "    MsgBox ""Downloaded update file was not found:"" & vbCrLf & """ & escXlsm & """ & vbCrLf & vbCrLf & ""Support WhatsApp: " & SUPPORT_WHATSAPP & """, vbCritical, ""BuildX Update Runner""" & vbCrLf & _
         "    WScript.Quit 1" & vbCrLf & _
         "End If" & vbCrLf & _
         "msg = ""Downloaded Update Ready (" & escVer & "):"" & vbCrLf & """ & escName & """ & vbCrLf & vbCrLf & _" & vbCrLf & _
         "      ""Safe Migration Steps:"" & vbCrLf & _" & vbCrLf & _
         "      ""1. Log in to the new workbook when Excel opens."" & vbCrLf & _" & vbCrLf & _
         "      ""2. Open Settings -> Click 'Import Old Data' (ImportDataFromPreviousVersion)."" & vbCrLf & _" & vbCrLf & _
         "      ""3. Pick your previous workbook or latest backup from:"" & vbCrLf & _" & vbCrLf & _
         "      ""   " & escPrev & """ & vbCrLf & _" & vbCrLf & _
         "      ""   Backups Folder: " & escBk & """ & vbCrLf & vbCrLf & _" & vbCrLf & _
         "      ""Need help? BuildX Support WhatsApp: " & SUPPORT_WHATSAPP & """" & vbCrLf & _
         "MsgBox msg, vbInformation, ""BuildX Safe Update Runner""" & vbCrLf & _
         "Set xlApp = CreateObject(""Excel.Application"")" & vbCrLf & _
         "xlApp.Visible = True" & vbCrLf & _
         "Set wbNew = xlApp.Workbooks.Open(""" & escXlsm & """)" & vbCrLf

    Dim fNum As Integer
    fNum = FreeFile
    Open vbsPath For Output As #fNum
    Print #fNum, sb
    Close #fNum

    CreateUpdateRunnerVbs = vbsPath
    Exit Function
ErrHandler:
    CreateUpdateRunnerVbs = ""
End Function

Public Function DownloadUpdateToFolder(Optional ByVal dlUrl As String = "", _
                                       Optional ByVal targetVer As String = "", _
                                       Optional ByVal silentMode As Boolean = False) As String
    On Error GoTo ErrHandler
    DownloadUpdateToFolder = ""
    gUpdLastError = ""

    If StrComp(Trim(modSecurity.gCurrentRole), "Cashier", vbTextCompare) = 0 Then
        gUpdLastError = "Access Denied: Cashier role cannot download software updates."
        modSecurity.LogAudit "Updates", "ACCESS_DENIED_UPDATE", gUpdLastError
        If Not silentMode Then MsgBox gUpdLastError, vbExclamation, "Access Control"
        Exit Function
    End If
    If Not (modSecurity.HasPermission("Can_Settings", Not silentMode) Or StrComp(Trim(modSecurity.gCurrentRole), "Admin", vbTextCompare) = 0) Then
        gUpdLastError = "Access Denied: Admin or Manager role required to download updates."
        Exit Function
    End If

    If ThisWorkbook.Path = "" Then
        gUpdLastError = "Please save this workbook locally before downloading updates."
        If Not silentMode Then MsgBox gUpdLastError, vbExclamation, "BuildX Downloader"
        Exit Function
    End If

    Dim srcUrl As String
    srcUrl = Trim(dlUrl)
    If srcUrl = "" Then srcUrl = Trim(gUpdDownloadUrl)
    If srcUrl = "" Then
        CheckForAppUpdate True
        srcUrl = Trim(gUpdDownloadUrl)
    End If
    Dim verTag As String
    verTag = Trim(targetVer)
    If verTag = "" Then verTag = Trim(gUpdLatestVer)
    If verTag = "" Then verTag = "latest"

    If srcUrl = "" Then
        gUpdLastError = "Download URL or package path is missing from latest.json manifest."
        If Not silentMode Then
            MsgBox gUpdLastError & vbCrLf & vbCrLf & _
                   "Contact BuildX Support on WhatsApp: " & SUPPORT_WHATSAPP, vbExclamation, "BuildX Downloader"
        End If
        Exit Function
    End If

    ' 1. Pre-update Backup FIRST (keep newest 15 snapshots)
    Dim backupDir As String
    backupDir = ThisWorkbook.Path & "\Backups"
    If Dir(backupDir, vbDirectory) = "" Then MkDir backupDir
    Dim curClean As String
    curClean = APP_VERSION
    If Left(LCase(curClean), 1) = "v" Then curClean = Mid(curClean, 2)
    Dim preSnap As String
    preSnap = backupDir & "\BuildX_PreUpdate_v" & curClean & "_" & Format(Now, "yyyymmdd_hhnnss") & ".xlsm"
    ThisWorkbook.SaveCopyAs preSnap
    ThisWorkbook.SaveCopyAs backupDir & "\BuildX_Pump_Manager_LATEST_BACKUP.xlsm"
    RotateNamedBackups backupDir, "BuildX_PreUpdate_*.xlsm", 15

    ' 2. Prepare Updates\ folder (NEVER overwrite currently open workbook in place)
    Dim updatesDir As String
    updatesDir = ThisWorkbook.Path & "\Updates"
    If Dir(updatesDir, vbDirectory) = "" Then MkDir updatesDir

    Dim destName As String
    destName = ExtractFileNameFromUrlOrPath(srcUrl, verTag)
    Dim destPath As String
    destPath = updatesDir & "\" & destName
    If StrComp(destPath, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        destPath = updatesDir & "\New_" & destName
    End If

    ' 3. Download over HTTP/HTTPS or copy from local/Google Drive path
    If LCase(Left(srcUrl, 7)) = "http://" Or LCase(Left(srcUrl, 8)) = "https://" Then
        If Not IsAllowedUpdateUrl(srcUrl) Then
            gUpdLastError = "Blocked untrusted update URL (only official GitHub buildxit/buildx-pump-billing URLs allowed): " & srcUrl
            modSecurity.LogAudit "Updates", "UPDATE_URL_BLOCKED", gUpdLastError
            If Not silentMode Then MsgBox gUpdLastError, vbCritical, "Update Security Policy"
            Exit Function
        End If
        Dim httpObj As Object, okHttp As Boolean
        okHttp = False
        On Error Resume Next
        Set httpObj = CreateObject("WinHttp.WinHttpRequest.5.1")
        If Not httpObj Is Nothing Then
            httpObj.SetTimeouts 4000, 5000, 15000, 30000
            httpObj.Open "GET", srcUrl, False
            httpObj.Send
            If Err.Number = 0 And httpObj.Status = 200 Then okHttp = True
        End If
        If Not okHttp Then
            Err.Clear
            Set httpObj = CreateObject("MSXML2.ServerXMLHTTP.6.0")
            If Not httpObj Is Nothing Then
                httpObj.setTimeouts 4000, 5000, 15000, 30000
                httpObj.Open "GET", srcUrl, False
                httpObj.Send
                If Err.Number = 0 And httpObj.Status = 200 Then okHttp = True
            End If
        End If
        On Error GoTo ErrHandler

        If Not okHttp Or httpObj Is Nothing Then
            gUpdLastError = "Download failed (offline or server unreachable): " & srcUrl
            modSecurity.LogAudit "Updates", "UPDATE_DOWNLOAD_OFFLINE", gUpdLastError
            If Not silentMode Then
                MsgBox "Could not download the update package (check internet connection):" & vbCrLf & _
                       srcUrl & vbCrLf & vbCrLf & _
                       "Your pre-update backup is safe in Backups\. Contact BuildX Support on WhatsApp: " & SUPPORT_WHATSAPP, _
                       vbExclamation, "Download Update (Offline-Safe)"
            End If
            Exit Function
        End If

        Dim stmBin As Object
        Set stmBin = CreateObject("ADODB.Stream")
        stmBin.Type = 1  ' adTypeBinary
        stmBin.Open
        stmBin.Write httpObj.ResponseBody
        stmBin.SaveToFile destPath, 2  ' adSaveCreateOverWrite
        stmBin.Close
        Set stmBin = Nothing
    Else
        If Dir(srcUrl) = "" Then
            gUpdLastError = "Release package file not found: " & srcUrl
            If Not silentMode Then
                MsgBox gUpdLastError & vbCrLf & vbCrLf & "BuildX Support WhatsApp: " & SUPPORT_WHATSAPP, vbExclamation, "Download Update"
            End If
            Exit Function
        End If
        If StrComp(srcUrl, destPath, vbTextCompare) <> 0 Then
            FileCopy srcUrl, destPath
        End If
    End If

    If Dir(destPath) = "" Or FileLen(destPath) = 0 Then
        gUpdLastError = "Downloaded update file is empty or missing at: " & destPath
        If Not silentMode Then MsgBox gUpdLastError & vbCrLf & "WhatsApp: " & SUPPORT_WHATSAPP, vbExclamation, "Download Update"
        Exit Function
    End If

    gUpdDownloadedPath = destPath
    Dim runnableXlsm As String
    runnableXlsm = ""

    If LCase(Right(destPath, 4)) = ".zip" Then
        Dim fsoObj As Object
        Set fsoObj = CreateObject("Scripting.FileSystemObject")
        Dim extractDir As String
        extractDir = updatesDir & "\Extracted_" & Replace(verTag, ".", "_")
        If Dir(extractDir, vbDirectory) = "" Then MkDir extractDir
        Dim shApp As Object
        Set shApp = CreateObject("Shell.Application")
        shApp.NameSpace(CVar(extractDir)).CopyHere shApp.NameSpace(CVar(destPath)).Items, 16
        Dim waitLim As Long
        For waitLim = 1 To 10
            runnableXlsm = FindFirstXlsmRecursive(fsoObj, fsoObj.GetFolder(extractDir), 0)
            If runnableXlsm <> "" Then Exit For
            DoEvents
        Next waitLim
    ElseIf LCase(Right(destPath, 5)) = ".xlsm" Then
        runnableXlsm = destPath
    End If

    Dim expHash As String
    expHash = LCase(Trim(gUpdExpectedSha256))
    If LCase(Left(srcUrl, 4)) = "http" Or expHash <> "" Then
        If Len(expHash) <> 64 Then
            On Error Resume Next
            Kill destPath
            On Error GoTo ErrHandler
            Err.Raise vbObjectError + 5202, "DownloadUpdateToFolder", _
                "Missing or invalid expected SHA-256 digest in release manifest. Download aborted for safety."
        End If
        Dim actualHash As String
        actualHash = LCase(Trim(ComputeFileSha256(destPath)))
        If actualHash = "" Or StrComp(actualHash, expHash, vbTextCompare) <> 0 Then
            On Error Resume Next
            Kill destPath
            If runnableXlsm <> "" And StrComp(runnableXlsm, destPath, vbTextCompare) <> 0 Then Kill runnableXlsm
            On Error GoTo ErrHandler
            modSecurity.LogAudit "Updates", "UPDATE_SHA256_MISMATCH", _
                "Expected=" & expHash & " | Actual=" & actualHash & " | File=" & destName
            Err.Raise vbObjectError + 5203, "DownloadUpdateToFolder", _
                "SHA-256 checksum mismatch! Expected " & Left(expHash, 16) & "... but got " & _
                IIf(actualHash = "", "<unreadable>", Left(actualHash, 16) & "...") & ". Downloaded file was removed."
        End If
    End If

    gUpdExtractedXlsm = runnableXlsm
    If runnableXlsm <> "" Then
        gUpdRunnerPath = CreateUpdateRunnerVbs(updatesDir, runnableXlsm, backupDir, verTag)
    End If

    modSecurity.LogAudit "Updates", "UPDATE_DOWNLOADED", _
        "Ver=" & verTag & " | Saved=Updates\" & destName & IIf(gUpdRunnerPath <> "", " | Runner=Updates\Update_Runner.vbs", "")

    DownloadUpdateToFolder = destPath
    Exit Function

ErrHandler:
    gUpdLastError = Err.Description
    If Not silentMode Then
        MsgBox "Download stopped safely (your existing workbook is untouched):" & vbCrLf & _
               Err.Description & vbCrLf & vbCrLf & _
               "BuildX Support WhatsApp: " & SUPPORT_WHATSAPP, vbExclamation, "BuildX Downloader"
    End If
    DownloadUpdateToFolder = ""
End Function

Public Sub LaunchUpdateRunnerScript(Optional ByVal silentMode As Boolean = False)
    On Error GoTo ErrHandler
    If Trim(gUpdRunnerPath) = "" Or Dir(gUpdRunnerPath) = "" Then
        If Not silentMode Then
            MsgBox "Update_Runner.vbs is not generated yet. Download the update first or contact BuildX Support WhatsApp: " & SUPPORT_WHATSAPP, vbExclamation, "Update Runner"
        End If
        Exit Sub
    End If

    modSecurity.LogAudit "Updates", "UPDATE_RUNNER_LAUNCHED", gUpdRunnerPath
    Shell "wscript.exe """ & gUpdRunnerPath & """", vbNormalFocus
    Exit Sub
ErrHandler:
    If Not silentMode Then
        MsgBox "Could not launch Update_Runner.vbs (" & Err.Description & ")." & vbCrLf & _
               "You can open the downloaded file manually from: " & gUpdExtractedXlsm & vbCrLf & _
               "WhatsApp Support: " & SUPPORT_WHATSAPP, vbExclamation, "Update Runner"
    End If
End Sub

Public Function IsAllowedUpdateUrl(ByVal rawUrl As String) As Boolean
    Dim u As String
    u = LCase$(Trim$(rawUrl))
    IsAllowedUpdateUrl = False
    If u = "" Or InStr(1, u, "..", vbBinaryCompare) > 0 Then Exit Function
    If Left$(u, 8) <> "https://" Then Exit Function

    Const P_RAW_MANIFEST As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/release/latest.json"
    Const P_GH_DL As String = "https://github.com/buildxit/buildx-pump-billing/releases/download/"
    Const P_GH_REPO As String = "https://github.com/buildxit/buildx-pump-billing/"
    Const P_RAW_REPO As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/"

    IsAllowedUpdateUrl = (u = P_RAW_MANIFEST) Or _
                         (Left$(u, Len(P_GH_DL)) = P_GH_DL) Or _
                         (Left$(u, Len(P_GH_REPO)) = P_GH_REPO) Or _
                         (Left$(u, Len(P_RAW_REPO)) = P_RAW_REPO)
End Function

Private Function ComputeFileSha256(ByVal filePath As String) As String
    On Error GoTo ErrHandler
    ComputeFileSha256 = ""
    If Trim(filePath) = "" Or Dir(filePath) = "" Then Exit Function
    Dim tmpOut As String
    tmpOut = Environ("TEMP") & "\bx_sha_" & Format(Now, "yyyymmddhhnnss") & ".txt"
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    wsh.Run "cmd.exe /c certutil -hashfile """ & filePath & """ SHA256 > """ & tmpOut & """", 0, True
    If Dir(tmpOut) = "" Then Exit Function

    Dim ff As Integer, ln As String, cleaned As String
    ff = FreeFile
    Open tmpOut For Input As #ff
    Do While Not EOF(ff)
        Line Input #ff, ln
        cleaned = LCase(Replace(Replace(Trim(ln), " ", ""), vbTab, ""))
        If Len(cleaned) = 64 And InStr(1, cleaned, "certutil", vbTextCompare) = 0 Then
            Dim i As Long, okHex As Boolean, ch As String
            okHex = True
            For i = 1 To 64
                ch = Mid(cleaned, i, 1)
                If InStr(1, "0123456789abcdef", ch, vbBinaryCompare) = 0 Then
                    okHex = False
                    Exit For
                End If
            Next i
            If okHex Then
                ComputeFileSha256 = cleaned
                Exit Do
            End If
        End If
    Loop
    Close #ff
    On Error Resume Next
    Kill tmpOut
    Exit Function
ErrHandler:
    On Error Resume Next
    Close #ff
    If tmpOut <> "" And Dir(tmpOut) <> "" Then Kill tmpOut
    ComputeFileSha256 = ""
End Function

Private Sub RotateNamedBackups(ByVal backupDir As String, ByVal patternMask As String, Optional ByVal keepCount As Long = 15)
    On Error Resume Next
    Dim colFiles As New Collection
    Dim fName As String
    fName = Dir(backupDir & "\" & patternMask)
    Do While fName <> ""
        colFiles.Add fName
        fName = Dir()
    Loop
    If colFiles.Count <= keepCount Then Exit Sub

    Dim arr() As String
    ReDim arr(1 To colFiles.Count)
    Dim i As Long, j As Long, tmp As String
    For i = 1 To colFiles.Count
        arr(i) = colFiles(i)
    Next i
    ' Lexicographic sort on _YYYYMMDD_HHNNSS puts newest filenames last
    For i = 1 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If StrComp(arr(i), arr(j), vbTextCompare) > 0 Then
                tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            End If
        Next j
    Next i
    Dim delLim As Long
    delLim = UBound(arr) - keepCount
    For i = 1 To delLim
        Kill backupDir & "\" & arr(i)
    Next i
    Err.Clear
End Sub

Private Function NormalizeImpHeader(ByVal rawHdr As String) As String
    Dim s As String
    s = LCase(Trim(rawHdr))
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, ChrW(&H9F3), " ")
    Dim chArr As Variant, chItem As Variant
    chArr = Array("_", "-", ".", "/", "\", "(", ")", ":", "#", "%", vbCr, vbLf, vbTab)
    For Each chItem In chArr
        s = Replace(s, CStr(chItem), " ")
    Next chItem
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeImpHeader = Trim(s)
End Function

Private Function MatchImpAlias(ByVal hKey As String, ByVal pipeAliases As String, Optional ByVal exactOnly As Boolean = False) As Boolean
    If hKey = "" Then Exit Function
    Dim aliases() As String, a As Variant, cand As String
    aliases = Split(pipeAliases, "|")
    For Each a In aliases
        cand = Trim(CStr(a))
        If cand <> "" Then
            If StrComp(hKey, cand, vbTextCompare) = 0 Then
                MatchImpAlias = True
                Exit Function
            End If
            If Not exactOnly Then
                If InStr(1, " " & hKey & " ", " " & cand & " ", vbTextCompare) > 0 Then
                    MatchImpAlias = True
                    Exit Function
                End If
            End If
        End If
    Next a
End Function

Private Function CleanImpText(ByVal rawVal As Variant) As String
    If IsError(rawVal) Or IsEmpty(rawVal) Or IsNull(rawVal) Then
        CleanImpText = ""
        Exit Function
    End If
    Dim s As String
    s = Trim(CStr(rawVal & ""))
    s = Replace(s, ChrW(&H9F3), "")
    s = Replace(s, ChrW(239) & ChrW(187) & ChrW(191), "")
    s = Replace(s, ChrW(160), " ")
    CleanImpText = Trim(s)
End Function

Private Function CleanImpMoney(ByVal rawVal As Variant, ByRef hasValueOut As Boolean) As Double
    hasValueOut = False
    CleanImpMoney = 0#
    Dim s As String
    s = CleanImpText(rawVal)
    If s = "" Then Exit Function
    s = Replace(s, "BDT", "", 1, -1, vbTextCompare)
    s = Replace(s, "Tk.", "", 1, -1, vbTextCompare)
    s = Replace(s, "Tk", "", 1, -1, vbTextCompare)
    s = Replace(s, ChrW(224) & ChrW(167) & ChrW(179), "")
    s = Replace(s, ",", "")
    s = Trim(s)
    If Left(s, 1) = "(" And Right(s, 1) = ")" And Len(s) > 2 Then
        s = "-" & Trim(Mid(s, 2, Len(s) - 2))
    End If
    If IsNumeric(s) Then
        CleanImpMoney = CDbl(s)
        hasValueOut = True
    End If
End Function

Private Function CleanImpRate(ByVal rawVal As Variant, ByRef hasValueOut As Boolean, Optional ByVal headerHasPct As Boolean = False) As Double
    hasValueOut = False
    CleanImpRate = 0#
    Dim s As String
    s = CleanImpText(rawVal)
    If s = "" Then Exit Function
    Dim hadPct As Boolean
    hadPct = (InStr(1, s, "%") > 0)
    s = Replace(s, "%", "")
    s = Replace(s, ",", "")
    s = Trim(s)
    If IsNumeric(s) Then
        Dim v As Double
        v = CDbl(s)
        If hadPct Or headerHasPct Or v > 1# Then v = v / 100#
        If v < 0# Then v = 0#
        CleanImpRate = v
        hasValueOut = True
    End If
End Function

Private Function CleanImpCustId(ByVal rawVal As Variant, ByRef isNumericOut As Boolean) As String
    isNumericOut = False
    Dim s As String
    s = CleanImpText(rawVal)
    If Left(s, 1) = "'" Then s = Trim(Mid(s, 2))
    If Len(s) > 2 Then
        If Right(s, 2) = ".0" Then
            If IsNumeric(Left(s, Len(s) - 2)) Then s = Left(s, Len(s) - 2)
        End If
    End If
    If s = "" Then
        CleanImpCustId = ""
        Exit Function
    End If
    Dim i As Long, ch As String, allDigits As Boolean
    allDigits = True
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch < "0" Or ch > "9" Then
            allDigits = False
            Exit For
        End If
    Next i
    If allDigits And Len(s) <= 12 Then
        isNumericOut = True
        CleanImpCustId = CStr(CLng(Val(s)))
    Else
        CleanImpCustId = s
    End If
End Function

Private Function SplitVehicleTokens(ByVal rawVeh As String) As Variant
    Dim s As String
    s = Trim(rawVeh)
    If s = "" Then
        SplitVehicleTokens = Array()
        Exit Function
    End If
    s = Replace(s, vbCrLf, ",")
    s = Replace(s, vbCr, ",")
    s = Replace(s, vbLf, ",")
    s = Replace(s, ";", ",")
    s = Replace(s, "|", ",")
    Dim parts() As String
    parts = Split(s, ",")
    Dim tmp() As String
    ReDim tmp(0 To UBound(parts))
    Dim cnt As Long, p As Variant, tok As String
    cnt = 0
    For Each p In parts
        tok = CleanImpText(p)
        If tok <> "" Then
            tmp(cnt) = tok
            cnt = cnt + 1
        End If
    Next p
    If cnt = 0 Then
        SplitVehicleTokens = Array()
    Else
        ReDim Preserve tmp(0 To cnt - 1)
        SplitVehicleTokens = tmp
    End If
End Function

Private Function FindImportSourceSheet(ByVal srcWb As Workbook, ByRef hdrRowOut As Long, _
                                       ByRef colMap As Variant) As Worksheet
    ' colMap indices:
    ' 0=Cid, 1=Name, 2=Attn, 3=Phone, 4=Addr, 5=BF, 6=BFDt, 7=VAT, 8=IT, 9=Status, 10=TIN, 11=BIN, 12=Veh, 13=VehType
    Dim mapArr(0 To 13) As Long
    Dim ws As Worksheet
    For Each ws In srcWb.Worksheets
        Dim maxC As Long
        maxC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        Dim rScan As Long, cScan As Long
        For rScan = 1 To 15
            Dim m(0 To 13) As Long
            Dim rLastC As Long
            rLastC = ws.Cells(rScan, ws.Columns.Count).End(xlToLeft).Column
            If rLastC > 40 Then rLastC = 40
            For cScan = 1 To rLastC
                Dim hk As String
                hk = NormalizeImpHeader(CStr(ws.Cells(rScan, cScan).Value & ""))
                If hk <> "" Then
                    If m(13) = 0 And MatchImpAlias(hk, "vehicle type|gari type|veh type") Then
                        m(13) = cScan
                    ElseIf m(12) = 0 And MatchImpAlias(hk, "vehicle no|vehicle number|gari no|reg no|registration no|vehicle list|vehicles|vehicle|gari") Then
                        m(12) = cScan
                    ElseIf m(0) = 0 And MatchImpAlias(hk, "cust id|customer id|client id|party id|cid|account id|id", False) And Not MatchImpAlias(hk, "nid|national id") Then
                        m(0) = cScan
                    ElseIf m(1) = 0 And MatchImpAlias(hk, "customer name|organization|company name|client name|party name|account name|customer|name") Then
                        m(1) = cScan
                    ElseIf m(2) = 0 And MatchImpAlias(hk, "attn desig|attn|desig|designation|attention|contact person") Then
                        m(2) = cScan
                    ElseIf m(3) = 0 And MatchImpAlias(hk, "phone|phone no|mobile|mobile no|contact no|cell|telephone|tel") Then
                        m(3) = cScan
                    ElseIf m(4) = 0 And MatchImpAlias(hk, "address|addr|office address|location") Then
                        m(4) = cScan
                    ElseIf m(6) = 0 And MatchImpAlias(hk, "bf date|b f date|opening date|opening bf date|balance date") Then
                        m(6) = cScan
                    ElseIf m(5) = 0 And MatchImpAlias(hk, "opening bf|opening b f|opening balance|opening due|prev due|previous due|bf|b f") Then
                        m(5) = cScan
                    ElseIf m(7) = 0 And MatchImpAlias(hk, "default vat|vat pct|vat|vat rate") Then
                        m(7) = cScan
                    ElseIf m(8) = 0 And MatchImpAlias(hk, "default it|it pct|ait|it rate|it", True) Or (m(8) = 0 And MatchImpAlias(hk, "default it|it pct|ait")) Then
                        m(8) = cScan
                    ElseIf m(9) = 0 And MatchImpAlias(hk, "status|active status") Then
                        m(9) = cScan
                    ElseIf m(10) = 0 And MatchImpAlias(hk, "tin|tin no|etin|e tin") Then
                        m(10) = cScan
                    ElseIf m(11) = 0 And MatchImpAlias(hk, "bin|bin no|vat reg|vat reg no") Then
                        m(11) = cScan
                    End If
                End If
            Next cScan

            ' Valid header row if at least Customer Name or (Customer ID + Vehicle No.) is mapped
            If m(1) > 0 Or (m(0) > 0 And m(12) > 0) Or m(0) > 0 Then
                hdrRowOut = rScan
                Dim k As Long
                For k = 0 To 13
                    mapArr(k) = m(k)
                Next k
                colMap = mapArr
                Set FindImportSourceSheet = ws
                Exit Function
            End If
        Next rScan
    Next ws
    Set FindImportSourceSheet = Nothing
End Function

Public Sub ImportCustomersAndVehicles()
    ImportCustomersAndVehiclesCore "", False
End Sub

Public Sub ImportCustomersAndVehiclesFromFile(ByVal srcPath As String, Optional ByVal silentMode As Boolean = False)
    ImportCustomersAndVehiclesCore srcPath, silentMode
End Sub

Private Sub ImportCustomersAndVehiclesCore(ByVal explicitPath As String, ByVal silentMode As Boolean)
    On Error GoTo ErrHandler
    If StrComp(Trim(modSecurity.gCurrentRole), "Cashier", vbTextCompare) = 0 Then
        If Not silentMode Then
            MsgBox "Access Denied: Cashier role cannot perform bulk Customer / Vehicle master imports.", vbExclamation, "Access Control"
        End If
        modSecurity.LogAudit "Customers", "ACCESS_DENIED_IMPORT", "Blocked bulk Customer/Vehicle import for Cashier role"
        Exit Sub
    End If
    If Not modSecurity.HasPermission("Can_Customers_BF", Not silentMode) Then Exit Sub

    If ThisWorkbook.Path = "" Then
        If Not silentMode Then
            MsgBox "Please save this workbook to a local folder before importing Customers & Vehicles.", vbExclamation, "Import Customers & Vehicles"
        End If
        Exit Sub
    End If

    Dim srcPath As String
    srcPath = Trim(explicitPath)
    If srcPath = "" Then
        Dim fd As FileDialog
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .Title = "Select External Customer & Vehicle List (.xlsx, .xlsm, .csv)"
            .AllowMultiSelect = False
            .Filters.Clear
            .Filters.Add "Excel & CSV Files", "*.xlsx; *.xlsm; *.xls; *.csv"
            If .Show <> -1 Then Exit Sub
        End With
        srcPath = Trim(fd.SelectedItems(1))
    End If
    If srcPath = "" Then Exit Sub

    If Dir(srcPath) = "" Then
        If Not silentMode Then MsgBox "Selected file was not found:" & vbCrLf & srcPath, vbExclamation, "Import Customers & Vehicles"
        Exit Sub
    End If

    If StrComp(srcPath, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        If Not silentMode Then MsgBox "Please select an external source file, not the currently open workbook.", vbExclamation, "Import Customers & Vehicles"
        Exit Sub
    End If

    ' 1. Automatic Safety Backup first (keep newest 15 snapshots)
    Dim backupDir As String
    backupDir = ThisWorkbook.Path & "\Backups"
    If Dir(backupDir, vbDirectory) = "" Then MkDir backupDir
    Dim verTag As String
    verTag = APP_VERSION
    If Left(LCase(verTag), 1) = "v" Then verTag = Mid(verTag, 2)
    Dim snapName As String
    snapName = "BuildX_PreCustImport_v" & verTag & "_" & Format(Now, "yyyymmdd_hhnnss") & ".xlsm"
    Dim snapPath As String
    snapPath = backupDir & "\" & snapName
    ThisWorkbook.SaveCopyAs snapPath
    ThisWorkbook.SaveCopyAs backupDir & "\BuildX_Pump_Manager_LATEST_BACKUP.xlsm"
    RotateNamedBackups backupDir, "BuildX_PreCustImport_*.xlsm", 15

    Dim prevScreen As Boolean, prevAlerts As Boolean, prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim prevSec As MsoAutomationSecurity
    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    prevSec = Application.AutomationSecurity

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutomationSecurity = msoAutomationSecurityForceDisable

    Dim srcWb As Workbook
    If LCase(Right(srcPath, 4)) = ".csv" Then
        Application.Workbooks.OpenText Filename:=srcPath, Origin:=65001, StartRow:=1, DataType:=xlDelimited, _
                                       TextQualifier:=xlDoubleQuote, ConsecutiveDelimiter:=False, Tab:=False, _
                                       Semicolon:=False, Comma:=True, Space:=False, Other:=False, Local:=True
        Set srcWb = Application.ActiveWorkbook
    Else
        Set srcWb = Application.Workbooks.Open(Filename:=srcPath, UpdateLinks:=0, ReadOnly:=True, Local:=True)
    End If

    Dim hdrRow As Long
    Dim colMap As Variant
    Dim wsSrc As Worksheet
    Set wsSrc = FindImportSourceSheet(srcWb, hdrRow, colMap)
    If wsSrc Is Nothing Then
        srcWb.Close SaveChanges:=False
        Set srcWb = Nothing
        Application.Calculation = prevCalc
        Application.AutomationSecurity = prevSec
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
        If Not silentMode Then
            MsgBox "Could not find Customer/Vehicle column headers (e.g. 'Cust ID', 'Customer Name', 'Vehicle No.') in the selected file.", vbExclamation, "Invalid Import File"
        End If
        Exit Sub
    End If

    Dim wsCust As Worksheet, wsVeh As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")
    Dim tblCust As ListObject, tblVeh As ListObject
    Set tblCust = wsCust.ListObjects("tblCustomers")
    Set tblVeh = wsVeh.ListObjects("tblVehicles")

    Dim wasProtCust As Boolean, wasProtVeh As Boolean
    wasProtCust = wsCust.ProtectContents
    wasProtVeh = wsVeh.ProtectContents
    If wasProtCust Then wsCust.Unprotect modSecurity.SHEET_PASS()
    If wasProtVeh Then wsVeh.Unprotect modSecurity.SHEET_PASS()

    ' Index existing Customers by ID and Name + find max numeric Cust ID
    Dim dictCidRow As Object, dictNameRow As Object
    Set dictCidRow = CreateObject("Scripting.Dictionary")
    Set dictNameRow = CreateObject("Scripting.Dictionary")
    dictCidRow.CompareMode = 1
    dictNameRow.CompareMode = 1

    Dim maxCustId As Long
    maxCustId = 1000
    Dim tr As Long, tCidRaw As String, tNameRaw As String, cidNumTmp As Boolean, cidNorm As String
    If Not tblCust.DataBodyRange Is Nothing Then
        For tr = 1 To tblCust.DataBodyRange.Rows.Count
            cidNorm = CleanImpCustId(tblCust.DataBodyRange.Cells(tr, 1).Value, cidNumTmp)
            tNameRaw = CleanImpText(tblCust.DataBodyRange.Cells(tr, 3).Value)
            If cidNorm <> "" Then
                If Not dictCidRow.Exists(cidNorm) Then dictCidRow.Add cidNorm, tr
                If cidNumTmp Then
                    If CLng(Val(cidNorm)) > maxCustId Then maxCustId = CLng(Val(cidNorm))
                End If
            End If
            If tNameRaw <> "" Then
                If Not dictNameRow.Exists(UCase(tNameRaw)) Then dictNameRow.Add UCase(tNameRaw), tr
            End If
        Next tr
    End If

    ' Index existing Vehicles by "CUSTID|UCASE(VEHNO)"
    Dim dictVehRow As Object
    Set dictVehRow = CreateObject("Scripting.Dictionary")
    dictVehRow.CompareMode = 1
    If Not tblVeh.DataBodyRange Is Nothing Then
        For tr = 1 To tblVeh.DataBodyRange.Rows.Count
            Dim vCid As String, vNo As String, vNumTmp As Boolean
            vCid = CleanImpCustId(tblVeh.DataBodyRange.Cells(tr, 2).Value, vNumTmp)
            vNo = CleanImpText(tblVeh.DataBodyRange.Cells(tr, 4).Value)
            If vCid <> "" And vNo <> "" Then
                Dim vk As String
                vk = UCase(vCid) & "|" & UCase(vNo)
                If Not dictVehRow.Exists(vk) Then dictVehRow.Add vk, tr
            End If
        Next tr
    End If

    ' Find true last data row across mapped source columns
    Dim lastSrcRow As Long, cIdx As Long, colEndRow As Long
    lastSrcRow = hdrRow
    For cIdx = 0 To 13
        If CLng(colMap(cIdx)) > 0 Then
            colEndRow = wsSrc.Cells(wsSrc.Rows.Count, CLng(colMap(cIdx))).End(xlUp).Row
            If colEndRow > lastSrcRow Then lastSrcRow = colEndRow
        End If
    Next cIdx

    Dim custAdded As Long, custUpdated As Long, vehAdded As Long, skippedRows As Long
    custAdded = 0: custUpdated = 0: vehAdded = 0: skippedRows = 0

    Dim sr As Long
    For sr = hdrRow + 1 To lastSrcRow
        Dim rawCidVal As Variant, isNumCid As Boolean, impCid As String, impName As String
        If CLng(colMap(0)) > 0 Then
            rawCidVal = wsSrc.Cells(sr, CLng(colMap(0))).Value
            impCid = CleanImpCustId(rawCidVal, isNumCid)
        Else
            impCid = ""
            isNumCid = False
        End If
        If CLng(colMap(1)) > 0 Then
            impName = CleanImpText(wsSrc.Cells(sr, CLng(colMap(1))).Value)
        Else
            impName = ""
        End If

        Dim rawVehStr As String
        If CLng(colMap(12)) > 0 Then
            rawVehStr = CleanImpText(wsSrc.Cells(sr, CLng(colMap(12))).Value)
        Else
            rawVehStr = ""
        End If

        If impCid = "" And impName = "" And rawVehStr = "" Then
            GoTo NextSrcRow
        End If
        If impCid = "" And impName = "" Then
            skippedRows = skippedRows + 1
            GoTo NextSrcRow
        End If

        Dim targetCustRowIdx As Long
        targetCustRowIdx = 0
        If impCid <> "" And dictCidRow.Exists(impCid) Then
            targetCustRowIdx = CLng(dictCidRow(impCid))
        ElseIf impName <> "" And dictNameRow.Exists(UCase(impName)) Then
            targetCustRowIdx = CLng(dictNameRow(UCase(impName)))
        End If

        Dim lrCust As ListRow
        Dim resolvedCid As String, resolvedIsNum As Boolean
        Dim isNewCust As Boolean
        isNewCust = False

        If targetCustRowIdx > 0 Then
            Set lrCust = tblCust.ListRows(targetCustRowIdx)
            resolvedCid = CleanImpCustId(lrCust.Range.Cells(1, 1).Value, resolvedIsNum)
            If impCid <> "" And resolvedCid = "" Then resolvedCid = impCid: resolvedIsNum = isNumCid
            custUpdated = custUpdated + 1
        Else
            If impName = "" Then
                ' Vehicle-only row referencing unknown Cust ID
                skippedRows = skippedRows + 1
                GoTo NextSrcRow
            End If

            isNewCust = True
            If impCid = "" Then
                maxCustId = maxCustId + 1
                impCid = CStr(maxCustId)
                isNumCid = True
            ElseIf isNumCid Then
                If CLng(Val(impCid)) > maxCustId Then maxCustId = CLng(Val(impCid))
            End If
            resolvedCid = impCid
            resolvedIsNum = isNumCid

            If tblCust.ListRows.Count = 1 And Trim(CStr(tblCust.DataBodyRange.Cells(1, 1).Value & "")) = "" And Trim(CStr(tblCust.DataBodyRange.Cells(1, 3).Value & "")) = "" Then
                Set lrCust = tblCust.ListRows(1)
            Else
                Set lrCust = tblCust.ListRows.Add
            End If

            Dim cRowNum As Long
            cRowNum = lrCust.Range.Row
            If resolvedIsNum Then
                lrCust.Range.Cells(1, 1).NumberFormat = "0"
                lrCust.Range.Cells(1, 1).Value = CLng(Val(resolvedCid))
            Else
                lrCust.Range.Cells(1, 1).NumberFormat = "@"
                lrCust.Range.Cells(1, 1).Value = resolvedCid
            End If
            lrCust.Range.Cells(1, 1).Locked = True
            lrCust.Range.Cells(1, 1).FormulaHidden = True

            lrCust.Range.Cells(1, 3).Value = impName
            lrCust.Range.Cells(1, 6).Value = "Active"

            lrCust.Range.Cells(1, 7).Formula = "=SUMIFS('06_Bill_Register'!$N$7:$N$5002,'06_Bill_Register'!$G$7:$G$5002,D" & cRowNum & ")"
            lrCust.Range.Cells(1, 7).NumberFormat = "#,##0.00"
            lrCust.Range.Cells(1, 7).HorizontalAlignment = xlRight
            LockHideFormula lrCust.Range.Cells(1, 7)

            lrCust.Range.Cells(1, 8).NumberFormat = "0.0%"
            lrCust.Range.Cells(1, 8).Value = 0#
            lrCust.Range.Cells(1, 8).HorizontalAlignment = xlRight
            lrCust.Range.Cells(1, 9).NumberFormat = "0.0%"
            lrCust.Range.Cells(1, 9).Value = 0#
            lrCust.Range.Cells(1, 9).HorizontalAlignment = xlRight
            lrCust.Range.Cells(1, 10).NumberFormat = "#,##0.00"
            lrCust.Range.Cells(1, 10).Value = 0#
            lrCust.Range.Cells(1, 10).HorizontalAlignment = xlRight
            lrCust.Range.Cells(1, 11).NumberFormat = "dd-mmm-yyyy"
            lrCust.Range.Cells(1, 11).HorizontalAlignment = xlCenter

            lrCust.Range.Range("B1:F1").Locked = False
            lrCust.Range.Range("B1:F1").FormulaHidden = False
            lrCust.Range.Range("B1:F1").Interior.Color = RGB(254, 249, 195)
            lrCust.Range.Range("H1:M1").Locked = False
            lrCust.Range.Range("H1:M1").FormulaHidden = False
            lrCust.Range.Range("H1:M1").Interior.Color = RGB(254, 249, 195)

            Dim newIdx As Long
            newIdx = lrCust.Index
            If Not dictCidRow.Exists(resolvedCid) Then dictCidRow.Add resolvedCid, newIdx
            If Not dictNameRow.Exists(UCase(impName)) Then dictNameRow.Add UCase(impName), newIdx
            custAdded = custAdded + 1
        End If

        ' Populate / update customer attributes cleanly when non-blank in source
        If impName <> "" Then lrCust.Range.Cells(1, 3).Value = impName
        If CLng(colMap(2)) > 0 Then
            Dim vAttn As String: vAttn = CleanImpText(wsSrc.Cells(sr, CLng(colMap(2))).Value)
            If vAttn <> "" Then lrCust.Range.Cells(1, 2).Value = vAttn
        End If
        If CLng(colMap(4)) > 0 Then
            Dim vAddr As String: vAddr = CleanImpText(wsSrc.Cells(sr, CLng(colMap(4))).Value)
            If vAddr <> "" Then lrCust.Range.Cells(1, 4).Value = vAddr
        End If
        If CLng(colMap(3)) > 0 Then
            Dim vPh As String: vPh = CleanImpText(wsSrc.Cells(sr, CLng(colMap(3))).Value)
            If vPh <> "" Then
                lrCust.Range.Cells(1, 5).NumberFormat = "@"
                lrCust.Range.Cells(1, 5).Value = vPh
            End If
        End If
        If CLng(colMap(9)) > 0 Then
            Dim vSt As String: vSt = CleanImpText(wsSrc.Cells(sr, CLng(colMap(9))).Value)
            If vSt <> "" Then lrCust.Range.Cells(1, 6).Value = vSt
        End If
        If CLng(colMap(7)) > 0 Then
            Dim okVat As Boolean, vatVal As Double, vatHdrPct As Boolean
            vatHdrPct = (InStr(1, CStr(wsSrc.Cells(hdrRow, CLng(colMap(7))).Value & ""), "%") > 0)
            vatVal = CleanImpRate(wsSrc.Cells(sr, CLng(colMap(7))).Value, okVat, vatHdrPct)
            If okVat Then
                lrCust.Range.Cells(1, 8).NumberFormat = "0.0%"
                lrCust.Range.Cells(1, 8).Value = vatVal
            End If
        End If
        If CLng(colMap(8)) > 0 Then
            Dim okIt As Boolean, itVal As Double, itHdrPct As Boolean
            itHdrPct = (InStr(1, CStr(wsSrc.Cells(hdrRow, CLng(colMap(8))).Value & ""), "%") > 0)
            itVal = CleanImpRate(wsSrc.Cells(sr, CLng(colMap(8))).Value, okIt, itHdrPct)
            If okIt Then
                lrCust.Range.Cells(1, 9).NumberFormat = "0.0%"
                lrCust.Range.Cells(1, 9).Value = itVal
            End If
        End If
        If CLng(colMap(5)) > 0 Then
            Dim okBf As Boolean, bfVal As Double
            bfVal = CleanImpMoney(wsSrc.Cells(sr, CLng(colMap(5))).Value, okBf)
            If okBf Then
                lrCust.Range.Cells(1, 10).NumberFormat = "#,##0.00"
                lrCust.Range.Cells(1, 10).Value = bfVal
            End If
        End If
        If CLng(colMap(6)) > 0 Then
            Dim rawDt As Variant: rawDt = wsSrc.Cells(sr, CLng(colMap(6))).Value
            If Trim(CStr(rawDt & "")) <> "" Then
                lrCust.Range.Cells(1, 11).NumberFormat = "dd-mmm-yyyy"
                If IsDate(rawDt) Then
                    lrCust.Range.Cells(1, 11).Value = CDate(rawDt)
                Else
                    lrCust.Range.Cells(1, 11).Value = CleanImpText(rawDt)
                End If
            End If
        End If
        If tblCust.ListColumns.Count >= 13 Then
            If CLng(colMap(10)) > 0 Then
                Dim vTin As String: vTin = CleanImpText(wsSrc.Cells(sr, CLng(colMap(10))).Value)
                If vTin <> "" Then
                    lrCust.Range.Cells(1, 12).NumberFormat = "@"
                    lrCust.Range.Cells(1, 12).Value = vTin
                End If
            End If
            If CLng(colMap(11)) > 0 Then
                Dim vBin As String: vBin = CleanImpText(wsSrc.Cells(sr, CLng(colMap(11))).Value)
                If vBin <> "" Then
                    lrCust.Range.Cells(1, 13).NumberFormat = "@"
                    lrCust.Range.Cells(1, 13).Value = vBin
                End If
            End If
        End If

        ' Upsert associated Vehicle(s) cleanly with duplicate prevention
        If rawVehStr <> "" And resolvedCid <> "" Then
            Dim vTypeStr As String
            vTypeStr = ""
            If CLng(colMap(13)) > 0 Then vTypeStr = CleanImpText(wsSrc.Cells(sr, CLng(colMap(13))).Value)

            Dim vTokens As Variant
            vTokens = SplitVehicleTokens(rawVehStr)
            Dim tIdx As Long
            If Not IsEmpty(vTokens) Then
                On Error Resume Next
                Dim lb As Long, ub As Long
                lb = LBound(vTokens): ub = UBound(vTokens)
                If Err.Number = 0 And ub >= lb Then
                    On Error GoTo ErrHandler
                    For tIdx = lb To ub
                        Dim tokVeh As String
                        tokVeh = Trim(CStr(vTokens(tIdx)))
                        If tokVeh <> "" Then
                            Dim dedupKey As String
                            dedupKey = UCase(resolvedCid) & "|" & UCase(tokVeh)
                            If Not dictVehRow.Exists(dedupKey) Then
                                Dim lrVeh As ListRow
                                If tblVeh.ListRows.Count = 1 And Trim(CStr(tblVeh.DataBodyRange.Cells(1, 2).Value & "")) = "" And Trim(CStr(tblVeh.DataBodyRange.Cells(1, 4).Value & "")) = "" Then
                                    Set lrVeh = tblVeh.ListRows(1)
                                Else
                                    Set lrVeh = tblVeh.ListRows.Add
                                End If
                                Dim vRowNum As Long
                                vRowNum = lrVeh.Range.Row
                                lrVeh.Range.Cells(1, 1).Formula = "=IF(OR(E" & vRowNum & "="""",G" & vRowNum & "=""""),"""",E" & vRowNum & "&""|""&UPPER(TRIM(G" & vRowNum & ")))"
                                LockHideFormula lrVeh.Range.Cells(1, 1)
                                If resolvedIsNum Then
                                    lrVeh.Range.Cells(1, 2).NumberFormat = "0"
                                    lrVeh.Range.Cells(1, 2).Value = CLng(Val(resolvedCid))
                                Else
                                    lrVeh.Range.Cells(1, 2).NumberFormat = "@"
                                    lrVeh.Range.Cells(1, 2).Value = resolvedCid
                                End If
                                lrVeh.Range.Cells(1, 3).Formula = "=IF(E" & vRowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(E" & vRowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""""))"
                                LockHideFormula lrVeh.Range.Cells(1, 3)
                                lrVeh.Range.Cells(1, 4).NumberFormat = "@"
                                lrVeh.Range.Cells(1, 4).Value = tokVeh
                                lrVeh.Range.Cells(1, 5).Value = vTypeStr
                                lrVeh.Range.Cells(1, 6).Value = "Active"

                                lrVeh.Range.Cells(1, 2).Locked = False
                                lrVeh.Range.Cells(1, 2).FormulaHidden = False
                                lrVeh.Range.Range("D1:F1").Locked = False
                                lrVeh.Range.Range("D1:F1").FormulaHidden = False
                                lrVeh.Range.Cells(1, 2).Interior.Color = RGB(254, 249, 195)
                                lrVeh.Range.Range("D1:F1").Interior.Color = RGB(254, 249, 195)

                                dictVehRow.Add dedupKey, lrVeh.Index
                                vehAdded = vehAdded + 1
                            ElseIf vTypeStr <> "" Then
                                Dim existingVehIdx As Long
                                existingVehIdx = CLng(dictVehRow(dedupKey))
                                If Trim(CStr(tblVeh.ListRows(existingVehIdx).Range.Cells(1, 5).Value & "")) = "" Then
                                    tblVeh.ListRows(existingVehIdx).Range.Cells(1, 5).Value = vTypeStr
                                End If
                            End If
                        End If
                    Next tIdx
                Else
                    Err.Clear
                    On Error GoTo ErrHandler
                End If
            End If
        End If

NextSrcRow:
    Next sr

    srcWb.Close SaveChanges:=False
    Set srcWb = Nothing

    Application.Calculation = xlCalculationAutomatic
    Application.CalculateFull

    On Error Resume Next
    modAutoBill.SyncMemoVehicleDropdown
    modAutoBill.RefreshMemoOwnerInspector
    modAccounting.RefreshDueReport
    modAccounting.GenerateCustomerLedger
    On Error GoTo ErrHandler

    If wasProtCust Then ProtectTargetSheet wsCust
    If wasProtVeh Then ProtectTargetSheet wsVeh

    Dim srcFileName As String
    srcFileName = Mid(srcPath, InStrRev(srcPath, "\") + 1)
    Dim logDet As String
    logDet = "File=" & srcFileName & " | CustAdded=" & custAdded & ", CustUpdated=" & custUpdated & ", VehAdded=" & vehAdded & ", Skipped=" & skippedRows
    modSecurity.LogAudit "Customers", "IMPORT_CUSTOMERS_VEHICLES", logDet

    Application.AutomationSecurity = prevSec
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    SafeAutoSaveWorkbook

    If Not silentMode Then
        MsgBox "Customer & Vehicle import completed cleanly!" & vbCrLf & vbCrLf & _
               "Source File: " & srcFileName & vbCrLf & _
               "Pre-Import Backup: Backups\" & snapName & vbCrLf & vbCrLf & _
               "Summary:" & vbCrLf & _
               "  - New Customers Added: " & custAdded & vbCrLf & _
               "  - Existing Customers Updated: " & custUpdated & vbCrLf & _
               "  - New Vehicles Added (Deduplicated): " & vehAdded & vbCrLf & _
               "  - Skipped Blank/Invalid Rows: " & skippedRows, _
               vbInformation, "Import Customers & Vehicles"
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not srcWb Is Nothing Then
        srcWb.Close SaveChanges:=False
        Set srcWb = Nothing
    End If
    Application.Calculation = prevCalc
    Application.AutomationSecurity = prevSec
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    If Not wsCust Is Nothing Then ProtectTargetSheet wsCust
    If Not wsVeh Is Nothing Then ProtectTargetSheet wsVeh
    If Not silentMode Then
        MsgBox "Customer & Vehicle import error (" & Err.Number & "): " & Err.Description, vbCritical, "Import Error"
    End If
End Sub

Public Sub DownloadCustomerSampleTemplate()
    Dim csvFallback As String
    csvFallback = "Customer ID,Designation / Attn,Customer / Organization Name,Address,Phone,Status,Default VAT %,Default IT %,Opening B/F,B/F Date,TIN,BIN,Vehicle No." & vbCrLf & _
                  "1001,Deputy Commissioner,Deputy Commissioner Office,Patuakhali-8600,01737-119903,Active,5.0,1.0,0.00,,,,Patuakhali-Gha-11-0021" & vbCrLf & _
                  "1125,Executive Engineer,LGED Patuakhali,Patuakhali-8600,01711-000000,Active,0.0,0.0,15000.00,2026-12-01,123456789012,001234567-0806,""Dhaka-Metro-Ga-12-3456, Patuakhali-Kha-05-1122""" & vbCrLf
    DownloadSampleCsvCore CUSTOMER_SAMPLE_URL, "BuildX_Customer_Import_Sample.csv", csvFallback, "Customer & Vehicle Sample CSV", ""
End Sub

Public Function DownloadCustomerSampleTemplateToFile(ByVal destPath As String) As String
    Dim csvFallback As String
    csvFallback = "Customer ID,Designation / Attn,Customer / Organization Name,Address,Phone,Status,Default VAT %,Default IT %,Opening B/F,B/F Date,TIN,BIN,Vehicle No." & vbCrLf & _
                  "1001,Deputy Commissioner,Deputy Commissioner Office,Patuakhali-8600,01737-119903,Active,5.0,1.0,0.00,,,,Patuakhali-Gha-11-0021" & vbCrLf & _
                  "1125,Executive Engineer,LGED Patuakhali,Patuakhali-8600,01711-000000,Active,0.0,0.0,15000.00,2026-12-01,123456789012,001234567-0806,""Dhaka-Metro-Ga-12-3456, Patuakhali-Kha-05-1122""" & vbCrLf
    DownloadCustomerSampleTemplateToFile = DownloadSampleCsvCore(CUSTOMER_SAMPLE_URL, "BuildX_Customer_Import_Sample.csv", csvFallback, "Customer & Vehicle Sample CSV", destPath)
End Function

Public Sub DownloadVehicleSampleTemplate()
    Dim csvFallback As String
    csvFallback = "Customer_Name,Phone,Vehicle_No,Vehicle_Type,Fuel_Type,Opening_Due,Credit_Limit,Status" & vbCrLf & _
                  "Deputy Commissioner Office,01737-119903,Patuakhali-Gha-11-0214,Jeep,Octen,0.00,150000.00,Active" & vbCrLf & _
                  "Deputy Commissioner Office,01737-119903,Patuakhali-Tha-11-3173,Microbus,Diesel,0.00,150000.00,Active" & vbCrLf & _
                  "LGED Patuakhali,01711-000000,Dhaka-Metro-Ga-12-3456,Pickup,Petrol,15000.00,100000.00,Active" & vbCrLf & _
                  "District Police Patuakhali,01713-373900,Patuakhali-Ta-02-0411,Patrol Van,Diesel,8500.00,200000.00,Active" & vbCrLf
    DownloadSampleCsvCore VEHICLE_SAMPLE_URL, "BuildX_Vehicle_Import_Sample.csv", csvFallback, "Vehicle Sample CSV", ""
End Sub

Public Function DownloadVehicleSampleTemplateToFile(ByVal destPath As String) As String
    Dim csvFallback As String
    csvFallback = "Customer_Name,Phone,Vehicle_No,Vehicle_Type,Fuel_Type,Opening_Due,Credit_Limit,Status" & vbCrLf & _
                  "Deputy Commissioner Office,01737-119903,Patuakhali-Gha-11-0214,Jeep,Octen,0.00,150000.00,Active" & vbCrLf & _
                  "Deputy Commissioner Office,01737-119903,Patuakhali-Tha-11-3173,Microbus,Diesel,0.00,150000.00,Active" & vbCrLf & _
                  "LGED Patuakhali,01711-000000,Dhaka-Metro-Ga-12-3456,Pickup,Petrol,15000.00,100000.00,Active" & vbCrLf & _
                  "District Police Patuakhali,01713-373900,Patuakhali-Ta-02-0411,Patrol Van,Diesel,8500.00,200000.00,Active" & vbCrLf
    DownloadVehicleSampleTemplateToFile = DownloadSampleCsvCore(VEHICLE_SAMPLE_URL, "BuildX_Vehicle_Import_Sample.csv", csvFallback, "Vehicle Sample CSV", destPath)
End Function

Public Sub DownloadProductSampleTemplate()
    Dim csvFallback As String
    csvFallback = "Code,Product Name,Category,Unit,Standard Price (BDT),Status" & vbCrLf & _
                  "1,Octen,Fuel,Liter,146.50,Active" & vbCrLf & _
                  "2,Petrol,Fuel,Liter,141.50,Active" & vbCrLf & _
                  "3,Diesel,Fuel,Liter,116.00,Active" & vbCrLf & _
                  "52,BuildX Servo 20W50,Lubricants & Mobil,Liter/Can,580.00,Active" & vbCrLf
    DownloadSampleCsvCore PRODUCT_SAMPLE_URL, "BuildX_Product_Import_Sample.csv", csvFallback, "Product Catalog Sample CSV", ""
End Sub

Public Function DownloadProductSampleTemplateToFile(ByVal destPath As String) As String
    Dim csvFallback As String
    csvFallback = "Code,Product Name,Category,Unit,Standard Price (BDT),Status" & vbCrLf & _
                  "1,Octen,Fuel,Liter,146.50,Active" & vbCrLf & _
                  "2,Petrol,Fuel,Liter,141.50,Active" & vbCrLf & _
                  "3,Diesel,Fuel,Liter,116.00,Active" & vbCrLf & _
                  "52,BuildX Servo 20W50,Lubricants & Mobil,Liter/Can,580.00,Active" & vbCrLf
    DownloadProductSampleTemplateToFile = DownloadSampleCsvCore(PRODUCT_SAMPLE_URL, "BuildX_Product_Import_Sample.csv", csvFallback, "Product Catalog Sample CSV", destPath)
End Function

Public Sub ImportProductsFromCSV()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub

    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Product Catalog File (.csv / .xlsx / .xlsm)"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "CSV & Excel Files", "*.csv;*.xlsx;*.xlsm"
        If .Show <> -1 Then Exit Sub
    End With

    Dim summaryMsg As String
    summaryMsg = ImportProductsFromCSVCore(fd.SelectedItems(1), False)
    If summaryMsg <> "" Then
        MsgBox "Product Catalog import completed!" & vbCrLf & vbCrLf & summaryMsg, vbInformation, "Import Products"
    End If
    Exit Sub

ErrHandler:
    MsgBox "Error picking product import file (" & Err.Number & "): " & Err.Description, vbCritical, "Import Products"
End Sub

Public Function ImportProductsFromCSVCore(ByVal srcPath As String, Optional ByVal silentMode As Boolean = False) As String
    On Error GoTo ErrHandler
    ImportProductsFromCSVCore = ""
    If Not silentMode Then
        If Not modSecurity.HasPermission("Can_Products") Then Exit Function
    End If
    srcPath = Trim(srcPath)
    If srcPath = "" Or Dir(srcPath) = "" Then
        If Not silentMode Then MsgBox "Selected file does not exist.", vbExclamation, "File Not Found"
        Exit Function
    End If

    If Trim(ThisWorkbook.Path) <> "" Then
        Dim backupDir As String
        backupDir = ThisWorkbook.Path & "\Backups"
        If Dir(backupDir, vbDirectory) = "" Then MkDir backupDir
        Dim snapName As String
        snapName = "BuildX_PreProdImport_" & Format(Now, "yyyymmdd_hhnnss") & ".xlsm"
        ThisWorkbook.SaveCopyAs backupDir & "\" & snapName
        ThisWorkbook.SaveCopyAs backupDir & "\BuildX_Pump_Manager_LATEST_BACKUP.xlsm"
        RotateNamedBackups backupDir, "BuildX_PreProdImport_*.xlsm", 15
    End If

    Dim prevScreen As Boolean, prevAlerts As Boolean, prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim prevSec As MsoAutomationSecurity
    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    prevSec = Application.AutomationSecurity

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutomationSecurity = msoAutomationSecurityForceDisable

    Dim srcWb As Workbook
    If LCase(Right(srcPath, 4)) = ".csv" Then
        Application.Workbooks.OpenText Filename:=srcPath, Origin:=65001, StartRow:=1, DataType:=xlDelimited, _
                                       TextQualifier:=xlDoubleQuote, ConsecutiveDelimiter:=False, Tab:=False, _
                                       Semicolon:=False, Comma:=True, Space:=False, Other:=False, Local:=True
        Set srcWb = Application.ActiveWorkbook
    Else
        Set srcWb = Application.Workbooks.Open(Filename:=srcPath, UpdateLinks:=0, ReadOnly:=True, Local:=True)
    End If

    Dim wsSrc As Worksheet, hdrRow As Long
    Dim cCode As Long, cName As Long, cCat As Long, cUnit As Long, cPrice As Long, cStat As Long
    Set wsSrc = Nothing
    Dim wsCand As Worksheet
    For Each wsCand In srcWb.Worksheets
        Dim rScan As Long, cScan As Long, rLastC As Long
        For rScan = 1 To 12
            Dim fCode As Long, fName As Long, fCat As Long, fUnit As Long, fPrice As Long, fStat As Long
            fCode = 0: fName = 0: fCat = 0: fUnit = 0: fPrice = 0: fStat = 0
            rLastC = wsCand.Cells(rScan, wsCand.Columns.Count).End(xlToLeft).Column
            If rLastC > 30 Then rLastC = 30
            For cScan = 1 To rLastC
                Dim hk As String
                hk = NormalizeImpHeader(CStr(wsCand.Cells(rScan, cScan).Value & ""))
                If hk <> "" Then
                    If fName = 0 And MatchImpAlias(hk, "product name|item name|product|fuel name|name", False) Then
                        fName = cScan
                    ElseIf fCode = 0 And MatchImpAlias(hk, "code|product code|prod code|item code|sl|no", False) Then
                        fCode = cScan
                    ElseIf fCat = 0 And MatchImpAlias(hk, "category|group|type") Then
                        fCat = cScan
                    ElseIf fUnit = 0 And MatchImpAlias(hk, "unit|uom|measure") Then
                        fUnit = cScan
                    ElseIf fPrice = 0 And MatchImpAlias(hk, "standard price bdt|standard price|unit price|price|rate|selling price") Then
                        fPrice = cScan
                    ElseIf fStat = 0 And MatchImpAlias(hk, "status|active|state") Then
                        fStat = cScan
                    End If
                End If
            Next cScan
            If fName > 0 And (fPrice > 0 Or fCat > 0 Or fUnit > 0) Then
                Set wsSrc = wsCand
                hdrRow = rScan
                cCode = fCode: cName = fName: cCat = fCat: cUnit = fUnit: cPrice = fPrice: cStat = fStat
                Exit For
            End If
        Next rScan
        If Not wsSrc Is Nothing Then Exit For
    Next wsCand

    If wsSrc Is Nothing Then
        srcWb.Close SaveChanges:=False
        Set srcWb = Nothing
        Application.Calculation = prevCalc
        Application.AutomationSecurity = prevSec
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
        If Not silentMode Then MsgBox "Could not find 'Product Name' / 'Standard Price' headers in the selected file.", vbExclamation, "Invalid Product CSV"
        Exit Function
    End If

    Dim wsProd As Worksheet, tblProd As ListObject
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")
    Set tblProd = wsProd.ListObjects("tblProducts")
    Dim wasProt As Boolean
    wasProt = wsProd.ProtectContents
    If wasProt Then wsProd.Unprotect modSecurity.SHEET_PASS()

    Dim dictNameRow As Object, dictCodeUsed As Object
    Set dictNameRow = CreateObject("Scripting.Dictionary")
    dictNameRow.CompareMode = 1
    Set dictCodeUsed = CreateObject("Scripting.Dictionary")
    Dim maxCode As Long
    maxCode = 0
    If Not tblProd.DataBodyRange Is Nothing Then
        Dim tr As Long, exCode As Variant, exName As String
        For tr = 1 To tblProd.DataBodyRange.Rows.Count
            exCode = tblProd.DataBodyRange.Cells(tr, 1).Value
            If IsNumeric(exCode) And Trim(CStr(exCode & "")) <> "" Then
                If CLng(Val(exCode)) > maxCode Then maxCode = CLng(Val(exCode))
                dictCodeUsed(CStr(CLng(Val(exCode)))) = tr
            End If
            exName = CleanImpText(tblProd.DataBodyRange.Cells(tr, 2).Value)
            If exName <> "" Then dictNameRow(UCase(exName)) = tr
        Next tr
    End If

    Dim lastSrcRow As Long, sr As Long
    lastSrcRow = wsSrc.Cells(wsSrc.Rows.Count, cName).End(xlUp).Row
    Dim prodAdded As Long, prodUpdated As Long, prodSkipped As Long
    prodAdded = 0: prodUpdated = 0: prodSkipped = 0

    For sr = hdrRow + 1 To lastSrcRow
        Dim pName As String, pCat As String, pUnit As String, pStat As String, pCodeRaw As String
        Dim pPrice As Double, hasPrice As Boolean
        pName = CleanImpText(wsSrc.Cells(sr, cName).Value)
        If pName = "" Then GoTo NextProdRow

        If cCat > 0 Then pCat = CleanImpText(wsSrc.Cells(sr, cCat).Value) Else pCat = ""
        If cUnit > 0 Then pUnit = CleanImpText(wsSrc.Cells(sr, cUnit).Value) Else pUnit = ""
        If cStat > 0 Then pStat = CleanImpText(wsSrc.Cells(sr, cStat).Value) Else pStat = ""
        If cCode > 0 Then pCodeRaw = CleanImpText(wsSrc.Cells(sr, cCode).Value) Else pCodeRaw = ""

        hasPrice = False
        If cPrice > 0 Then
            pPrice = Round(CleanImpMoney(wsSrc.Cells(sr, cPrice).Value, hasPrice), 2)
        End If
        If hasPrice And pPrice < 0# Then
            prodSkipped = prodSkipped + 1
            GoTo NextProdRow
        End If

        If pStat <> "" Then
            If StrComp(pStat, "inactive", vbTextCompare) = 0 Or StrComp(pStat, "0", vbTextCompare) = 0 Then
                pStat = "Inactive"
            Else
                pStat = "Active"
            End If
        End If

        Dim lrTgt As ListRow, tgtRowNum As Long
        If dictNameRow.Exists(UCase(pName)) Then
            Set lrTgt = tblProd.ListRows(CLng(dictNameRow(UCase(pName))))
            tgtRowNum = lrTgt.Range.Row
            If pCat <> "" Then lrTgt.Range.Cells(1, 3).Value = pCat
            If pUnit <> "" Then lrTgt.Range.Cells(1, 4).Value = pUnit
            If hasPrice Then
                lrTgt.Range.Cells(1, 5).NumberFormat = "#,##0.00"
                lrTgt.Range.Cells(1, 5).Value = pPrice
            End If
            If pStat <> "" Then lrTgt.Range.Cells(1, 6).Value = pStat
            prodUpdated = prodUpdated + 1
        Else
            If Not hasPrice Then pPrice = 0#
            If pStat = "" Then pStat = "Active"
            If tblProd.ListRows.Count = 1 And Not tblProd.DataBodyRange Is Nothing And _
               CleanImpText(tblProd.DataBodyRange.Cells(1, 2).Value) = "" Then
                Set lrTgt = tblProd.ListRows(1)
            Else
                Set lrTgt = tblProd.ListRows.Add
            End If
            tgtRowNum = lrTgt.Range.Row

            Dim assignCode As Long
            If IsNumeric(pCodeRaw) And Val(pCodeRaw) > 0 Then
                assignCode = CLng(Val(pCodeRaw))
                If dictCodeUsed.Exists(CStr(assignCode)) Then
                    maxCode = maxCode + 1
                    assignCode = maxCode
                End If
            Else
                maxCode = maxCode + 1
                assignCode = maxCode
            End If
            If assignCode > maxCode Then maxCode = assignCode
            dictCodeUsed(CStr(assignCode)) = lrTgt.Index

            lrTgt.Range.Cells(1, 1).NumberFormat = "0"
            lrTgt.Range.Cells(1, 1).Value = assignCode
            lrTgt.Range.Cells(1, 1).HorizontalAlignment = xlCenter
            lrTgt.Range.Cells(1, 2).NumberFormat = "@"
            lrTgt.Range.Cells(1, 2).Value = pName
            lrTgt.Range.Cells(1, 3).Value = pCat
            lrTgt.Range.Cells(1, 4).Value = pUnit
            lrTgt.Range.Cells(1, 5).NumberFormat = "#,##0.00"
            lrTgt.Range.Cells(1, 5).HorizontalAlignment = xlRight
            lrTgt.Range.Cells(1, 5).Value = pPrice
            lrTgt.Range.Cells(1, 6).HorizontalAlignment = xlCenter
            lrTgt.Range.Cells(1, 6).Value = pStat
            lrTgt.Range.Cells(1, 7).Formula = "=SUMIFS('07_Bill_Items_DB'!$I$7:$I$15002,'07_Bill_Items_DB'!$G$7:$G$15002,E" & tgtRowNum & ")"
            lrTgt.Range.Cells(1, 7).NumberFormat = "#,##0.00"
            lrTgt.Range.Cells(1, 7).HorizontalAlignment = xlRight

            dictNameRow(UCase(pName)) = lrTgt.Index
            prodAdded = prodAdded + 1
        End If

        lrTgt.Range.Locked = True
        lrTgt.Range.Range("A1:F1").FormulaHidden = False
        lrTgt.Range.Cells(1, 7).FormulaHidden = True
        If (tgtRowNum Mod 2) = 0 Then
            lrTgt.Range.Interior.Color = RGB(248, 250, 252)
        Else
            lrTgt.Range.Interior.Color = RGB(255, 255, 255)
        End If

NextProdRow:
    Next sr

    srcWb.Close SaveChanges:=False
    Set srcWb = Nothing
    ProtectTargetSheet wsProd

    Application.Calculation = prevCalc
    Application.AutomationSecurity = prevSec
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    Application.Calculate

    ImportProductsFromCSVCore = "Products Added: " & prodAdded & vbCrLf & _
                                "Products Updated: " & prodUpdated & vbCrLf & _
                                "Rows Skipped: " & prodSkipped
    modSecurity.LogAudit "Products", "PRODUCTS_IMPORTED", "Added:" & prodAdded & " | Updated:" & prodUpdated & " | Skipped:" & prodSkipped
    SafeAutoSaveWorkbook
    Exit Function

ErrHandler:
    On Error Resume Next
    If Not srcWb Is Nothing Then
        srcWb.Close SaveChanges:=False
        Set srcWb = Nothing
    End If
    Application.Calculation = prevCalc
    Application.AutomationSecurity = prevSec
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    If Not wsProd Is Nothing Then ProtectTargetSheet wsProd
    If Not silentMode Then
        MsgBox "Product import error (" & Err.Number & "): " & Err.Description, vbCritical, "Import Error"
    End If
End Function

Private Function DownloadSampleCsvCore(ByVal remoteUrl As String, ByVal defaultFileName As String, _
                                       ByVal fallbackCsvBody As String, ByVal sampleTitle As String, _
                                       ByVal silentDestPath As String) As String
    On Error GoTo ErrHandler
    DownloadSampleCsvCore = ""
    Dim silentMode As Boolean
    silentMode = (Trim(silentDestPath) <> "")

    If Not silentMode Then
        If Not (modSecurity.HasPermission("Can_Customers_BF", False) Or modSecurity.HasPermission("Can_Products", False) Or modSecurity.HasPermission("Can_Dashboard", False)) Then
            MsgBox "Access Denied.", vbExclamation, "Access Control"
            Exit Function
        End If
    End If

    Dim savePath As String
    If silentMode Then
        savePath = Trim(silentDestPath)
    Else
        Dim baseFolder As String
        baseFolder = Trim(ThisWorkbook.Path)
        If baseFolder = "" Then baseFolder = Environ("USERPROFILE") & "\Downloads"
        Dim initPath As String
        initPath = baseFolder & "\" & defaultFileName

        Dim picked As Variant
        picked = Application.GetSaveAsFilename(InitialFileName:=initPath, FileFilter:="CSV (Comma delimited) (*.csv), *.csv", Title:="Save " & sampleTitle)
        If VarType(picked) = vbBoolean Then
            If picked = False Then Exit Function
        End If
        savePath = Trim(CStr(picked))
        If savePath = "" Then Exit Function
        If LCase(Right(savePath, 4)) <> ".csv" Then savePath = savePath & ".csv"
    End If

    Dim srcUsed As String
    srcUsed = ""

    ' 1. Try online download via MSXML2.ServerXMLHTTP.6.0 + ADODB.Stream
    On Error Resume Next
    Dim httpObj As Object
    Set httpObj = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If Not httpObj Is Nothing Then
        httpObj.setTimeouts 3500, 4000, 8000, 12000
        httpObj.Open "GET", remoteUrl, False
        httpObj.Send
        If Err.Number = 0 And httpObj.Status = 200 Then
            Dim stmBin As Object
            Set stmBin = CreateObject("ADODB.Stream")
            If Not stmBin Is Nothing Then
                stmBin.Type = 1  ' adTypeBinary
                stmBin.Open
                stmBin.Write httpObj.ResponseBody
                stmBin.SaveToFile savePath, 2  ' adSaveCreateOverWrite
                stmBin.Close
                If Err.Number = 0 And Dir(savePath) <> "" Then
                    If FileLen(savePath) > 0 Then srcUsed = "Online GitHub Raw"
                End If
            End If
        End If
    End If
    Err.Clear
    On Error GoTo ErrHandler

    ' 2. Offline fallback: copy from Release\ / workbook folder, or write bundled UTF-8 template
    If srcUsed = "" And Trim(ThisWorkbook.Path) <> "" Then
        Dim localCand1 As String, localCand2 As String
        localCand1 = ThisWorkbook.Path & "\Release\" & defaultFileName
        localCand2 = ThisWorkbook.Path & "\" & defaultFileName
        If Dir(localCand1) <> "" Then
            If StrComp(localCand1, savePath, vbTextCompare) <> 0 Then FileCopy localCand1, savePath
            srcUsed = "Local Release Folder (Offline Fallback)"
        ElseIf Dir(localCand2) <> "" Then
            If StrComp(localCand2, savePath, vbTextCompare) <> 0 Then FileCopy localCand2, savePath
            srcUsed = "Local Workbook Folder (Offline Fallback)"
        End If
    End If

    If srcUsed = "" Then
        On Error Resume Next
        Dim stmTxt As Object
        Set stmTxt = CreateObject("ADODB.Stream")
        If Not stmTxt Is Nothing Then
            stmTxt.Type = 2  ' adTypeText
            stmTxt.Charset = "utf-8"
            stmTxt.Open
            stmTxt.WriteText fallbackCsvBody
            stmTxt.SaveToFile savePath, 2
            stmTxt.Close
            If Err.Number = 0 And Dir(savePath) <> "" Then srcUsed = "Built-in Offline Template"
        End If
        Err.Clear
        On Error GoTo ErrHandler

        If srcUsed = "" Then
            Dim fNum As Integer
            fNum = FreeFile
            Open savePath For Output As #fNum
            Print #fNum, fallbackCsvBody;
            Close #fNum
            srcUsed = "Built-in Offline Template"
        End If
    End If

    modSecurity.LogAudit "Templates", "SAMPLE_CSV_DOWNLOADED", defaultFileName & " -> " & savePath & " (" & srcUsed & ")"
    DownloadSampleCsvCore = savePath

    If Not silentMode Then
        Dim ansOpen As VbMsgBoxResult
        ansOpen = MsgBox(sampleTitle & " saved successfully!" & vbCrLf & vbCrLf & _
                         "Source: " & srcUsed & vbCrLf & _
                         "Saved File: " & savePath & vbCrLf & vbCrLf & _
                         "Do you want to open the containing folder now?", _
                         vbYesNo + vbInformation, "Sample CSV Downloaded")
        If ansOpen = vbYes Then
            Shell "explorer.exe /select,""" & savePath & """", vbNormalFocus
        End If
    End If
    Exit Function

ErrHandler:
    If Not silentMode Then
        MsgBox "Error saving sample CSV (" & Err.Number & "): " & Err.Description & vbCrLf & vbCrLf & _
               "BuildX Support WhatsApp: " & SUPPORT_WHATSAPP, vbCritical, "Sample Download Error"
    End If
    DownloadSampleCsvCore = ""
End Function
'''

SETTINGS_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("F27:H27")) Is Nothing Then
        Application.EnableEvents = False
        modBackupVersion.EnsureLockedManifestCell
        Application.EnableEvents = True
        modSecurity.LogAudit "Settings", "ACCESS_DENIED_EDIT", "Restored locked Update Manifest URL at F27"
        MsgBox "Locked by BuildX: Update Manifest URL cannot be modified or deleted.", vbExclamation, "Locked Setting"
        Exit Sub
    End If
    If Not Intersect(Target, Me.Range("F6:I19,F25:H25,E43:M50")) Is Nothing Then
        If modSecurity.gIsLoggedIn Then
            If Not (modSecurity.HasPermission("Can_Settings", False) Or StrComp(Trim(modSecurity.gCurrentRole), "Admin", vbTextCompare) = 0) Then
                Application.EnableEvents = False
                Application.Undo
                Application.EnableEvents = True
                modSecurity.LogAudit "Settings", "ACCESS_DENIED_EDIT", "Blocked unauthorized edit at " & Target.Address(False, False)
                MsgBox "Access Denied: Only Manager or Admin can modify Settings or Business Owner Accounts.", vbExclamation, "Access Control"
                Exit Sub
            End If
        End If
        modSecurity.LogAudit "Settings", "SETTINGS_UPDATED", "Cell " & Target.Address(False, False) & " updated"
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub
'''

USER_ADMIN_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Row < 7 Then Exit Sub

    Dim uidTxt As String
    If Target.Column >= 5 And Target.Column <= 8 Then
        uidTxt = Trim(CStr(Me.Cells(Target.Row, 4).Value & ""))
        If uidTxt = "" Then Exit Sub
        If Target.Column = 6 Then
            Dim newRole As String
            newRole = Trim(CStr(Target.Value & ""))
            modSecurity.LogAudit "UserAdmin", "ROLE_CHANGED", "User '" & uidTxt & "' role set to '" & newRole & "'"
            Dim tblA As ListObject
            Set tblA = Me.ListObjects("tblAccessMatrix")
            If Not tblA.DataBodyRange Is Nothing Then
                Dim rA As Long, perms As Variant, cIdx As Long
                For rA = 1 To tblA.DataBodyRange.Rows.Count
                    If StrComp(Trim(CStr(tblA.DataBodyRange.Cells(rA, 1).Value & "")), uidTxt, vbTextCompare) = 0 Then
                        perms = modSecurity.DefaultPermsForRole(newRole)
                        Application.EnableEvents = False
                        For cIdx = 0 To 9
                            tblA.DataBodyRange.Cells(rA, cIdx + 2).Value = perms(cIdx)
                        Next cIdx
                        Application.EnableEvents = True
                        modSecurity.LogAudit "UserAdmin", "PERMISSION_SYNCED", "Synced matrix for '" & uidTxt & "' (" & newRole & ")"
                        Exit For
                    End If
                Next rA
            End If
        ElseIf Target.Column = 8 Then
            modSecurity.LogAudit "UserAdmin", "STATUS_CHANGED", "User '" & uidTxt & "' status set to '" & Trim(CStr(Target.Value & "")) & "'"
        End If
    ElseIf Target.Column >= 12 And Target.Column <= 21 Then
        uidTxt = Trim(CStr(Me.Cells(Target.Row, 11).Value & ""))
        Dim permColNm As String
        permColNm = Trim(CStr(Me.Cells(6, Target.Column).Value & ""))
        If uidTxt <> "" And permColNm <> "" Then
            modSecurity.LogAudit "UserAdmin", "PERMISSION_CHANGED", "User '" & uidTxt & "' -> " & permColNm & " = '" & Trim(CStr(Target.Value & "")) & "'"
        End If
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub
'''

FRM_LOGIN_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.lblErr.Caption = ""
    Me.txtPass.Text = ""
    Me.txtPass.PasswordChar = "*"

    Dim remFlag As Boolean
    Dim remUser As String
    remUser = modSecurity.GetRememberedUser(remFlag)
    If remFlag And remUser <> "" Then
        Me.txtUser.Text = remUser
        Me.chkRememberUser.Value = True
        Me.txtPass.SetFocus
    Else
        Me.txtUser.Text = ""
        Me.chkRememberUser.Value = False
        Me.txtUser.SetFocus
    End If
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    If Trim(Me.txtUser.Text) <> "" And CBool(Me.chkRememberUser.Value) Then
        Me.txtPass.SetFocus
    Else
        Me.txtUser.SetFocus
    End If
End Sub

Private Sub btnLogin_Click()
    On Error GoTo ErrHandler
    Dim uid As String, pwd As String
    Dim roleOut As String, errOut As String
    uid = Trim(Me.txtUser.Text)
    pwd = Me.txtPass.Text

    If modSecurity.AuthenticateUser(uid, pwd, roleOut, errOut) Then
        modSecurity.SaveRememberedUser uid, CBool(Me.chkRememberUser.Value)
        Me.lblErr.Caption = ""
        Unload Me
    Else
        Me.lblErr.Caption = errOut
        Me.txtPass.Text = ""
        Me.txtPass.SetFocus
    End If
    Exit Sub
ErrHandler:
    Me.lblErr.Caption = "Error: " & Err.Description
End Sub

Private Sub btnExit_Click()
    modSecurity.gIsLoggedIn = False
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        modSecurity.gIsLoggedIn = False
    End If
End Sub
'''

FRM_CHANGE_PASS_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.lblChgUser.Caption = "Active User: " & modSecurity.gCurrentUser & " (" & modSecurity.gCurrentRole & ")"
    Me.lblChgErr.Caption = ""
    Me.txtOldPass.PasswordChar = "*"
    Me.txtNewPass.PasswordChar = "*"
    Me.txtConfPass.PasswordChar = "*"
    Me.txtOldPass.SetFocus
End Sub

Private Sub btnChgSave_Click()
    On Error GoTo ErrHandler
    Dim oldP As String, newP As String, confP As String
    oldP = Me.txtOldPass.Text
    newP = Me.txtNewPass.Text
    confP = Me.txtConfPass.Text

    If oldP = "" Or newP = "" Or confP = "" Then
        Me.lblChgErr.Caption = "All password fields are required."
        Exit Sub
    End If
    If Len(newP) < 4 Then
        Me.lblChgErr.Caption = "New password must be at least 4 characters."
        Me.txtNewPass.SetFocus
        Exit Sub
    End If
    If StrComp(newP, confP, vbBinaryCompare) <> 0 Then
        Me.lblChgErr.Caption = "New password and confirmation do not match."
        Me.txtConfPass.Text = ""
        Me.txtConfPass.SetFocus
        Exit Sub
    End If

    Dim wsUsers As Worksheet
    Set wsUsers = ThisWorkbook.Worksheets("14_User_Admin")
    Dim tbl As ListObject
    Set tbl = wsUsers.ListObjects("tblUsers")

    Dim wasProt As Boolean
    wasProt = wsUsers.ProtectContents
    If wasProt Then wsUsers.Unprotect modSecurity.SHEET_PASS()

    Dim r As Long, foundRow As Long
    foundRow = 0
    If Not tbl.DataBodyRange Is Nothing Then
        For r = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & "")), modSecurity.gCurrentUser, vbTextCompare) = 0 Then
                foundRow = r
                Exit For
            End If
        Next r
    End If

    If foundRow = 0 Then
        Me.lblChgErr.Caption = "Active user record not found."
        GoTo CleanUp
    End If

    If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(foundRow, 4).Value & "")), modSecurity.EncodePass(oldP), vbBinaryCompare) <> 0 Then
        Me.lblChgErr.Caption = "Current (old) password is incorrect."
        Me.txtOldPass.Text = ""
        Me.txtOldPass.SetFocus
        GoTo CleanUp
    End If

    tbl.DataBodyRange.Cells(foundRow, 4).Value = modSecurity.EncodePass(newP)
    tbl.DataBodyRange.Cells(foundRow, 4).Locked = True
    tbl.DataBodyRange.Cells(foundRow, 4).FormulaHidden = True

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If

    modSecurity.LogAudit "Security", "PASSWORD_CHANGED", "Password changed by " & modSecurity.gCurrentUser
    MsgBox "Your password has been updated successfully!", vbInformation, "Password Changed"
    Unload Me
    Exit Sub

CleanUp:
    If wasProt And Not wsUsers.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsUsers Is Nothing And wasProt And Not wsUsers.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If
    Me.lblChgErr.Caption = "Error: " & Err.Description
End Sub

Private Sub btnChgCancel_Click()
    Unload Me
End Sub
'''

MOD_DAILY_SALES_VBA = r'''Option Explicit

Public gSuppressDailyEvents As Boolean
Public gPopupEditRow As Long

Public Function SearchCustomersForDailyPopup(ByVal queryTxt As String) As Variant
    On Error GoTo ErrHandler
    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")
    If tbl.DataBodyRange Is Nothing Then
        SearchCustomersForDailyPopup = Empty
        Exit Function
    End If

    Dim q As String
    q = LCase$(Trim$(queryTxt))

    Dim maxN As Long
    maxN = tbl.DataBodyRange.Rows.Count
    Dim prefIds() As String, prefNames() As String, prefPhones() As String
    Dim subIds() As String, subNames() As String, subPhones() As String
    ReDim prefIds(1 To maxN)
    ReDim prefNames(1 To maxN)
    ReDim prefPhones(1 To maxN)
    ReDim subIds(1 To maxN)
    ReDim subNames(1 To maxN)
    ReDim subPhones(1 To maxN)

    Dim pCnt As Long, sCnt As Long
    pCnt = 0
    sCnt = 0

    Dim r As Long
    For r = 1 To maxN
        Dim cid As String, cnm As String, cph As String, cst As String
        cid = Trim$(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        cnm = Trim$(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
        cph = Trim$(CStr(tbl.DataBodyRange.Cells(r, 5).Value & ""))
        cst = Trim$(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))

        If cid <> "" And cnm <> "" And StrComp(cid, "Customer ID", vbTextCompare) <> 0 Then
            If StrComp(cst, "Inactive", vbTextCompare) <> 0 Then
                If q = "" Then
                    pCnt = pCnt + 1
                    prefIds(pCnt) = cid
                    prefNames(pCnt) = cnm
                    prefPhones(pCnt) = cph
                Else
                    Dim lnm As String, lcid As String
                    lnm = LCase$(cnm)
                    lcid = LCase$(cid)
                    If Left$(lnm, Len(q)) = q Or lcid = q Then
                        pCnt = pCnt + 1
                        prefIds(pCnt) = cid
                        prefNames(pCnt) = cnm
                        prefPhones(pCnt) = cph
                    ElseIf InStr(1, lnm, q, vbTextCompare) > 0 Or _
                           InStr(1, lcid, q, vbTextCompare) > 0 Or _
                           InStr(1, LCase$(cph), q, vbTextCompare) > 0 Then
                        sCnt = sCnt + 1
                        subIds(sCnt) = cid
                        subNames(sCnt) = cnm
                        subPhones(sCnt) = cph
                    End If
                End If
            End If
        End If
    Next r

    Dim tot As Long
    tot = pCnt + sCnt
    If tot = 0 Then
        SearchCustomersForDailyPopup = Empty
        Exit Function
    End If

    Dim res() As Variant
    ReDim res(0 To tot - 1, 0 To 2)
    Dim idx As Long
    idx = 0
    Dim i As Long
    For i = 1 To pCnt
        res(idx, 0) = prefIds(i)
        res(idx, 1) = prefNames(i)
        res(idx, 2) = prefPhones(i)
        idx = idx + 1
    Next i
    For i = 1 To sCnt
        res(idx, 0) = subIds(i)
        res(idx, 1) = subNames(i)
        res(idx, 2) = subPhones(i)
        idx = idx + 1
    Next i

    SearchCustomersForDailyPopup = res
    Exit Function
ErrHandler:
    SearchCustomersForDailyPopup = Empty
End Function

Public Sub OpenDailySaleEntryPopup(Optional ByVal editRow As Long = 0)
    On Error GoTo ErrHandler
    If editRow >= 11 Then
        If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub
    Else
        If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub
    End If

    ThisWorkbook.Worksheets("17_Daily_Sales_Log").Activate
    gPopupEditRow = editRow
    frmDailySaleEntry.Show vbModal
    gPopupEditRow = 0
    Exit Sub
ErrHandler:
    gPopupEditRow = 0
    MsgBox "Error opening Daily Sales Entry popup (" & Err.Number & "): " & Err.Description, vbCritical, "Daily Sales Entry"
End Sub

Public Sub EditSelectedDailySalePopup()
    On Error GoTo ErrHandler
    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Dim targetRow As Long
    targetRow = 0

    If ActiveSheet.Name = "17_Daily_Sales_Log" And ActiveCell.Row >= 11 Then
        If Trim$(CStr(wsDaily.Cells(ActiveCell.Row, "D").Value & "")) <> "" Then
            targetRow = ActiveCell.Row
        End If
    End If
    If targetRow < 11 Then
        targetRow = CLng(Val(wsDaily.Range("O7").Value))
    End If
    If targetRow < 11 Or Trim$(CStr(wsDaily.Cells(targetRow, "D").Value & "")) = "" Then
        MsgBox "Please click or select a Daily Sales row in the table below (or double-click any row) to modify it.", vbExclamation, "Select Entry"
        Exit Sub
    End If

    OpenDailySaleEntryPopup targetRow
    Exit Sub
ErrHandler:
    MsgBox "Error opening selected entry (" & Err.Number & "): " & Err.Description, vbCritical, "Modify Daily Entry"
End Sub

Public Function SaveDailySaleFromPopup(ByVal editRow As Long, ByVal dtText As String, ByVal cidText As String, _
                                       ByVal vehNo As String, ByVal prodName As String, ByVal slipNo As String, _
                                       ByVal qtyVal As Double, ByVal rateVal As Double, _
                                       ByRef outEntryId As String, ByRef outErr As String) As Boolean
    On Error GoTo ErrHandler
    SaveDailySaleFromPopup = False
    outEntryId = ""
    outErr = ""

    If Not IsDate(dtText) Then
        outErr = "Please enter a valid Entry Date."
        Exit Function
    End If
    Dim cidClean As String
    cidClean = Trim$(cidText)
    If cidClean = "" Or Not IsNumeric(cidClean) Then
        outErr = "Please select or enter a valid Customer ID."
        Exit Function
    End If

    ' Confirm customer exists in tblCustomers
    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Dim tblCust As ListObject
    Set tblCust = wsCust.ListObjects("tblCustomers")
    Dim custFound As Boolean
    custFound = False
    If Not tblCust.DataBodyRange Is Nothing Then
        Dim rc As Long
        For rc = 1 To tblCust.DataBodyRange.Rows.Count
            If StrComp(Trim$(CStr(tblCust.DataBodyRange.Cells(rc, 1).Value & "")), cidClean, vbTextCompare) = 0 Then
                custFound = True
                Exit For
            End If
        Next rc
    End If
    If Not custFound Then
        outErr = "Customer ID '" & cidClean & "' was not found in 08_Customer_Master."
        Exit Function
    End If

    Dim prodClean As String
    prodClean = Trim$(prodName)
    If prodClean = "" Then
        outErr = "Please select a Product."
        Exit Function
    End If
    If qtyVal <= 0 Then
        outErr = "Quantity must be greater than 0."
        Exit Function
    End If
    If rateVal < 0 Then
        outErr = "Unit Rate cannot be negative."
        Exit Function
    End If

    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Dim tbl As ListObject
    Set tbl = wsDaily.ListObjects("tblDailySales")
    Dim entryDt As Date
    entryDt = CDate(dtText)

    Dim wasProt As Boolean
    wasProt = wsDaily.ProtectContents
    If wasProt Then wsDaily.Unprotect modSecurity.SHEET_PASS()

    If editRow >= 11 Then
        Dim existingId As String
        existingId = Trim$(CStr(wsDaily.Cells(editRow, "D").Value & ""))
        If existingId = "" Then
            outErr = "Target row " & editRow & " has no Entry ID."
            GoTo CleanUp
        End If
        Dim curStat As String
        curStat = Trim$(CStr(wsDaily.Cells(editRow, "O").Value & ""))
        If StrComp(curStat, "Billed", vbTextCompare) = 0 Then
            If MsgBox("Entry '" & existingId & "' is already marked 'Billed'. Update it anyway?", vbQuestion + vbYesNo, "Confirm Modify Billed Entry") <> vbYes Then
                outErr = "Update canceled by user."
                GoTo CleanUp
            End If
        End If

        wsDaily.Cells(editRow, "E").NumberFormat = "dd-mmm-yyyy"
        wsDaily.Cells(editRow, "E").Value = entryDt
        wsDaily.Cells(editRow, "G").NumberFormat = "0"
        wsDaily.Cells(editRow, "G").Value = CLng(Val(cidClean))
        wsDaily.Cells(editRow, "I").Value = Trim$(vehNo)
        wsDaily.Cells(editRow, "J").Value = prodClean
        wsDaily.Cells(editRow, "K").NumberFormat = "@"
        wsDaily.Cells(editRow, "K").Value = Trim$(slipNo)
        wsDaily.Cells(editRow, "L").NumberFormat = "#,##0.00"
        wsDaily.Cells(editRow, "L").Value = qtyVal
        wsDaily.Cells(editRow, "M").NumberFormat = "#,##0.00"
        wsDaily.Cells(editRow, "M").Value = rateVal
        outEntryId = existingId
    Else
        Dim entryId As String
        entryId = GetNextDailyEntryID(tbl)
        Dim lr As ListRow
        If Not tbl.DataBodyRange Is Nothing Then
            If tbl.ListRows.Count = 1 And Trim$(CStr(tbl.DataBodyRange.Cells(1, 1).Value & "")) = "" Then
                Set lr = tbl.ListRows(1)
            Else
                Set lr = tbl.ListRows.Add
            End If
        Else
            Set lr = tbl.ListRows.Add
        End If

        Dim rowNum As Long
        rowNum = lr.Range.Row
        lr.Range.Cells(1, 1).Value = entryId
        lr.Range.Cells(1, 1).HorizontalAlignment = xlCenter
        lr.Range.Cells(1, 2).NumberFormat = "dd-mmm-yyyy"
        lr.Range.Cells(1, 2).Value = entryDt
        lr.Range.Cells(1, 2).HorizontalAlignment = xlCenter
        lr.Range.Cells(1, 3).NumberFormat = "General"
        lr.Range.Cells(1, 3).Formula = "=IF(AND(E" & rowNum & "<>"""",ISNUMBER(E" & rowNum & ")),TEXT(E" & rowNum & ",""mmmm yyyy""),"""")"
        lr.Range.Cells(1, 3).HorizontalAlignment = xlCenter
        lr.Range.Cells(1, 4).NumberFormat = "0"
        lr.Range.Cells(1, 4).Value = CLng(Val(cidClean))
        lr.Range.Cells(1, 4).HorizontalAlignment = xlCenter
        lr.Range.Cells(1, 5).Formula = "=IF(G" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(G" & rowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""Unknown""))"
        lr.Range.Cells(1, 6).Value = Trim$(vehNo)
        lr.Range.Cells(1, 7).Value = prodClean
        lr.Range.Cells(1, 8).NumberFormat = "@"
        lr.Range.Cells(1, 8).Value = Trim$(slipNo)
        lr.Range.Cells(1, 9).NumberFormat = "#,##0.00"
        lr.Range.Cells(1, 9).HorizontalAlignment = xlRight
        lr.Range.Cells(1, 9).Value = qtyVal
        lr.Range.Cells(1, 10).NumberFormat = "#,##0.00"
        lr.Range.Cells(1, 10).HorizontalAlignment = xlRight
        lr.Range.Cells(1, 10).Value = rateVal
        lr.Range.Cells(1, 11).NumberFormat = "#,##0.00"
        lr.Range.Cells(1, 11).HorizontalAlignment = xlRight
        lr.Range.Cells(1, 11).Formula = "=IF(OR(L" & rowNum & "="""",M" & rowNum & "=""""),0,ROUND(L" & rowNum & "*M" & rowNum & ",2))"
        lr.Range.Cells(1, 12).Value = "Pending Monthly"
        lr.Range.Cells(1, 12).HorizontalAlignment = xlCenter
        lr.Range.Locked = True
        lr.Range.FormulaHidden = True
        outEntryId = entryId
    End If

CleanUp:
    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
    If outErr <> "" Then Exit Function

    If Trim$(vehNo) <> "" Then
        modAutoBill.SyncVehicleToMaster CLng(Val(cidClean)), Trim$(vehNo)
        SyncDailyVehicleDropdown
    End If

    gSuppressDailyEvents = True
    wsDaily.Range("G8").Value = CLng(Val(cidClean))
    wsDaily.Range("I8").Value = Year(entryDt)
    wsDaily.Range("K8").Value = Format(entryDt, "mmmm")
    gSuppressDailyEvents = False
    RefreshDailyCustomerReport entryDt
    Application.Calculate

    If editRow >= 11 Then
        modSecurity.LogAudit "DailySales", "DAILY_SALE_MODIFIED", outEntryId & " | Cust:" & cidClean & " | " & prodClean & " x " & Format(qtyVal, "#,##0.00")
    Else
        modSecurity.LogAudit "DailySales", "DAILY_SALE_ADDED", outEntryId & " | Cust:" & cidClean & " | " & prodClean & " x " & Format(qtyVal, "#,##0.00")
    End If
    modBackupVersion.SafeAutoSaveWorkbook
    SaveDailySaleFromPopup = True
    Exit Function

ErrHandler:
    gSuppressDailyEvents = False
    On Error Resume Next
    If Not wsDaily Is Nothing And wasProt And Not wsDaily.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
    outErr = "Error saving daily entry: " & Err.Description
End Function

Public Sub SyncDailyVehicleDropdown()
    On Error GoTo ErrHandler
    Dim wsDaily As Worksheet
    Dim wsVeh As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Set wsVeh = ThisWorkbook.Worksheets("10_Vehicle_Master")

    Dim cidStr As String
    cidStr = Trim(CStr(wsDaily.Range("F7").Value & ""))

    Dim listStr As String
    listStr = ""
    If cidStr <> "" Then
        Dim tbl As ListObject
        Set tbl = wsVeh.ListObjects("tblVehicles")
        If Not tbl.DataBodyRange Is Nothing Then
            Dim r As Long
            For r = 1 To tbl.DataBodyRange.Rows.Count
                Dim rowCid As String, vehNo As String, stVal As String
                rowCid = Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & ""))
                vehNo = Trim(CStr(tbl.DataBodyRange.Cells(r, 4).Value & ""))
                stVal = Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
                If StrComp(rowCid, cidStr, vbTextCompare) = 0 And vehNo <> "" And StrComp(stVal, "Inactive", vbTextCompare) <> 0 Then
                    If InStr(1, "," & listStr & ",", "," & vehNo & ",", vbTextCompare) = 0 Then
                        If listStr = "" Then listStr = vehNo Else listStr = listStr & "," & vehNo
                    End If
                End If
            Next r
        End If
    End If

    Dim wasProt As Boolean
    wasProt = wsDaily.ProtectContents
    If wasProt Then wsDaily.Unprotect modSecurity.SHEET_PASS()

    With wsDaily.Range("H7").Validation
        .Delete
        If listStr <> "" And Len(listStr) <= 250 Then
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Operator:=xlBetween, Formula1:=listStr
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowError = False
        End If
    End With

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsDaily Is Nothing And wasProt And Not wsDaily.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
End Sub

Public Sub SyncDailyProductRate()
    On Error GoTo ErrHandler
    Dim wsDaily As Worksheet
    Dim wsProd As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")

    Dim prodName As String
    prodName = Trim(CStr(wsDaily.Range("I7").Value & ""))
    If prodName = "" Then Exit Sub

    Dim tbl As ListObject
    Set tbl = wsProd.ListObjects("tblProducts")
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & "")), prodName, vbTextCompare) = 0 Then
                gSuppressDailyEvents = True
                wsDaily.Range("L7").Value = Val(tbl.DataBodyRange.Cells(r, 5).Value)
                gSuppressDailyEvents = False
                Exit For
            End If
        Next r
    End If
    Exit Sub
ErrHandler:
    gSuppressDailyEvents = False
End Sub

Public Sub ClearDailySalesForm()
    On Error GoTo ErrHandler
    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    gSuppressDailyEvents = True
    wsDaily.Range("D7").Value = "(Auto New)"
    wsDaily.Range("E7").Value = Date
    wsDaily.Range("F7").ClearContents
    wsDaily.Range("H7:L7").ClearContents
    wsDaily.Range("O7").ClearContents
    gSuppressDailyEvents = False
    SyncDailyVehicleDropdown
    Application.Calculate
    wsDaily.Range("E7").Select
    Exit Sub
ErrHandler:
    gSuppressDailyEvents = False
End Sub

Public Sub LoadDailyRowToForm(ByVal sheetRow As Long)
    On Error GoTo ErrHandler
    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")

    If sheetRow < 11 Then Exit Sub
    Dim eid As String
    eid = Trim(CStr(wsDaily.Cells(sheetRow, "D").Value & ""))
    If eid = "" Then Exit Sub

    gSuppressDailyEvents = True
    wsDaily.Range("D7").Value = eid
    wsDaily.Range("E7").Value = wsDaily.Cells(sheetRow, "E").Value
    wsDaily.Range("F7").Value = wsDaily.Cells(sheetRow, "G").Value
    wsDaily.Range("H7").Value = wsDaily.Cells(sheetRow, "I").Value
    wsDaily.Range("I7").Value = wsDaily.Cells(sheetRow, "J").Value
    wsDaily.Range("J7").Value = wsDaily.Cells(sheetRow, "K").Value
    wsDaily.Range("K7").Value = wsDaily.Cells(sheetRow, "L").Value
    wsDaily.Range("L7").Value = wsDaily.Cells(sheetRow, "M").Value
    wsDaily.Range("O7").Value = sheetRow
    gSuppressDailyEvents = False

    SyncDailyVehicleDropdown
    Application.Calculate
    Exit Sub
ErrHandler:
    gSuppressDailyEvents = False
End Sub

Private Function GetNextDailyEntryID(ByVal tbl As ListObject) As String
    Dim maxSeq As Long
    maxSeq = 0
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            Dim idStr As String
            idStr = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
            If Left(UCase(idStr), 4) = "DSL-" Then
                Dim n As Long
                n = CLng(Val(Mid(idStr, 5)))
                If n > maxSeq Then maxSeq = n
            End If
        Next r
    End If
    GetNextDailyEntryID = "DSL-" & Format(maxSeq + 1, "00000")
End Function

Public Sub AddDailySalesEntry()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub

    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")

    Dim dtVal As Variant, cidVal As Variant, custCheck As String
    Dim vehNo As String, prodName As String, slipNo As String
    Dim qtyVal As Variant, rateVal As Variant

    dtVal = wsDaily.Range("E7").Value
    cidVal = wsDaily.Range("F7").Value
    wsDaily.Range("G7").Calculate
    custCheck = Trim(CStr(wsDaily.Range("G7").Value & ""))
    vehNo = Trim(CStr(wsDaily.Range("H7").Value & ""))
    prodName = Trim(CStr(wsDaily.Range("I7").Value & ""))
    slipNo = Trim(CStr(wsDaily.Range("J7").Value & ""))
    qtyVal = wsDaily.Range("K7").Value
    rateVal = wsDaily.Range("L7").Value

    If Not IsDate(dtVal) Then
        MsgBox "Please enter a valid Entry Date in E7.", vbExclamation, "Validation"
        wsDaily.Range("E7").Select
        Exit Sub
    End If
    If Trim(CStr(cidVal & "")) = "" Or custCheck = "" Or StrComp(custCheck, "Not Found", vbTextCompare) = 0 Then
        MsgBox "Please enter a valid Customer ID in F7.", vbExclamation, "Validation"
        wsDaily.Range("F7").Select
        Exit Sub
    End If
    If prodName = "" Then
        MsgBox "Please select a Product Name in I7.", vbExclamation, "Validation"
        wsDaily.Range("I7").Select
        Exit Sub
    End If
    If Not IsNumeric(qtyVal) Or Trim(CStr(qtyVal & "")) = "" Or Val(qtyVal) <= 0 Then
        MsgBox "Please enter Qty > 0 in K7.", vbExclamation, "Validation"
        wsDaily.Range("K7").Select
        Exit Sub
    End If
    If Not IsNumeric(rateVal) Or Trim(CStr(rateVal & "")) = "" Or Val(rateVal) < 0 Then
        SyncDailyProductRate
        rateVal = wsDaily.Range("L7").Value
        If Not IsNumeric(rateVal) Or Trim(CStr(rateVal & "")) = "" Or Val(rateVal) < 0 Then
            MsgBox "Please enter a valid Rate (>= 0) in L7.", vbExclamation, "Validation"
            wsDaily.Range("L7").Select
            Exit Sub
        End If
    End If

    Dim entryDt As Date
    entryDt = CDate(dtVal)

    Dim wasProt As Boolean
    wasProt = wsDaily.ProtectContents
    If wasProt Then wsDaily.Unprotect modSecurity.SHEET_PASS()

    Dim tbl As ListObject
    Set tbl = wsDaily.ListObjects("tblDailySales")
    Dim entryId As String
    entryId = GetNextDailyEntryID(tbl)

    Dim lr As ListRow
    If Not tbl.DataBodyRange Is Nothing Then
        If tbl.ListRows.Count = 1 And Trim(CStr(tbl.DataBodyRange.Cells(1, 1).Value & "")) = "" Then
            Set lr = tbl.ListRows(1)
        Else
            Set lr = tbl.ListRows.Add
        End If
    Else
        Set lr = tbl.ListRows.Add
    End If

    Dim rowNum As Long
    rowNum = lr.Range.Row

    lr.Range.Cells(1, 1).Value = entryId
    lr.Range.Cells(1, 1).HorizontalAlignment = xlCenter
    lr.Range.Cells(1, 2).NumberFormat = "dd-mmm-yyyy"
    lr.Range.Cells(1, 2).Value = entryDt
    lr.Range.Cells(1, 2).HorizontalAlignment = xlCenter
    lr.Range.Cells(1, 3).NumberFormat = "General"
    lr.Range.Cells(1, 3).Formula = "=IF(AND(E" & rowNum & "<>"""",ISNUMBER(E" & rowNum & ")),TEXT(E" & rowNum & ",""mmmm yyyy""),"""")"
    lr.Range.Cells(1, 3).HorizontalAlignment = xlCenter
    lr.Range.Cells(1, 4).NumberFormat = "0"
    lr.Range.Cells(1, 4).Value = CLng(Val(cidVal))
    lr.Range.Cells(1, 4).HorizontalAlignment = xlCenter
    lr.Range.Cells(1, 5).Formula = "=IF(G" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(G" & rowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""Unknown""))"
    lr.Range.Cells(1, 6).Value = vehNo
    lr.Range.Cells(1, 7).Value = prodName
    lr.Range.Cells(1, 8).NumberFormat = "@"
    lr.Range.Cells(1, 8).Value = slipNo
    lr.Range.Cells(1, 9).NumberFormat = "#,##0.00"
    lr.Range.Cells(1, 9).HorizontalAlignment = xlRight
    lr.Range.Cells(1, 9).Value = CDbl(qtyVal)
    lr.Range.Cells(1, 10).NumberFormat = "#,##0.00"
    lr.Range.Cells(1, 10).HorizontalAlignment = xlRight
    lr.Range.Cells(1, 10).Value = CDbl(rateVal)
    lr.Range.Cells(1, 11).NumberFormat = "#,##0.00"
    lr.Range.Cells(1, 11).HorizontalAlignment = xlRight
    lr.Range.Cells(1, 11).Formula = "=IF(OR(L" & rowNum & "="""",M" & rowNum & "=""""),0,ROUND(L" & rowNum & "*M" & rowNum & ",2))"
    lr.Range.Cells(1, 12).Value = "Pending Monthly"
    lr.Range.Cells(1, 12).HorizontalAlignment = xlCenter
    lr.Range.Locked = True
    lr.Range.FormulaHidden = True

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If

    If vehNo <> "" Then
        modAutoBill.SyncVehicleToMaster cidVal, vehNo
        SyncDailyVehicleDropdown
    End If

    gSuppressDailyEvents = True
    wsDaily.Range("G8").Value = CLng(Val(cidVal))
    wsDaily.Range("I8").Value = Year(entryDt)
    wsDaily.Range("K8").Value = Format(entryDt, "mmmm")
    wsDaily.Range("D7").Value = "(Auto New)"
    wsDaily.Range("I7:L7").ClearContents
    wsDaily.Range("O7").ClearContents
    gSuppressDailyEvents = False
    RefreshDailyCustomerReport entryDt
    Application.Calculate

    modSecurity.LogAudit "DailySales", "DAILY_SALE_ADDED", entryId & " | Cust:" & CStr(cidVal) & " | " & prodName & " x " & Format(CDbl(qtyVal), "#,##0.00")
    modBackupVersion.SafeAutoSaveWorkbook
    MsgBox "Daily entry saved!" & vbCrLf & "Entry ID: " & entryId & vbCrLf & "Amount: " & Format(CDbl(qtyVal) * CDbl(rateVal), "#,##0.00"), vbInformation, "Daily Sales Log"
    Exit Sub

ErrHandler:
    gSuppressDailyEvents = False
    On Error Resume Next
    If Not wsDaily Is Nothing And wasProt And Not wsDaily.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
    MsgBox "Error adding daily entry (" & Err.Number & "): " & Err.Description, vbCritical, "Daily Sales Log"
End Sub

Public Sub ModifyDailySalesEntry()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub

    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")

    Dim targetId As String
    Dim targetRow As Long
    targetId = Trim(CStr(wsDaily.Range("D7").Value & ""))
    targetRow = CLng(Val(wsDaily.Range("O7").Value))

    If targetId = "" Or targetId = "(Auto New)" Or targetRow < 11 Then
        MsgBox "Please click an existing row in the table below first to load it for modification.", vbExclamation, "No Entry Selected"
        Exit Sub
    End If

    If StrComp(Trim(CStr(wsDaily.Cells(targetRow, "D").Value & "")), targetId, vbTextCompare) <> 0 Then
        MsgBox "Selected row no longer matches Entry ID '" & targetId & "'. Please re-select the row.", vbExclamation, "Row Mismatch"
        Exit Sub
    End If

    Dim curStatus As String
    curStatus = Trim(CStr(wsDaily.Cells(targetRow, "O").Value & ""))
    If StrComp(curStatus, "Billed", vbTextCompare) = 0 Then
        If MsgBox("Entry '" & targetId & "' is already marked 'Billed'. Update it anyway?", vbQuestion + vbYesNo, "Confirm Modify Billed Entry") <> vbYes Then
            Exit Sub
        End If
    End If

    Dim dtVal As Variant, cidVal As Variant, custCheck As String
    Dim vehNo As String, prodName As String, slipNo As String
    Dim qtyVal As Variant, rateVal As Variant

    dtVal = wsDaily.Range("E7").Value
    cidVal = wsDaily.Range("F7").Value
    wsDaily.Range("G7").Calculate
    custCheck = Trim(CStr(wsDaily.Range("G7").Value & ""))
    vehNo = Trim(CStr(wsDaily.Range("H7").Value & ""))
    prodName = Trim(CStr(wsDaily.Range("I7").Value & ""))
    slipNo = Trim(CStr(wsDaily.Range("J7").Value & ""))
    qtyVal = wsDaily.Range("K7").Value
    rateVal = wsDaily.Range("L7").Value

    If Not IsDate(dtVal) Or Trim(CStr(cidVal & "")) = "" Or custCheck = "" Or StrComp(custCheck, "Not Found", vbTextCompare) = 0 Or prodName = "" Then
        MsgBox "Please ensure Entry Date, valid Customer ID, and Product Name are filled.", vbExclamation, "Validation"
        Exit Sub
    End If
    If Not IsNumeric(qtyVal) Or Trim(CStr(qtyVal & "")) = "" Or Val(qtyVal) <= 0 Then
        MsgBox "Please enter Qty > 0 in K7.", vbExclamation, "Validation"
        Exit Sub
    End If
    If Not IsNumeric(rateVal) Or Trim(CStr(rateVal & "")) = "" Or Val(rateVal) < 0 Then
        MsgBox "Please enter Rate >= 0 in L7.", vbExclamation, "Validation"
        Exit Sub
    End If

    Dim wasProt As Boolean
    wasProt = wsDaily.ProtectContents
    If wasProt Then wsDaily.Unprotect modSecurity.SHEET_PASS()

    wsDaily.Cells(targetRow, "E").NumberFormat = "dd-mmm-yyyy"
    wsDaily.Cells(targetRow, "E").Value = CDate(dtVal)
    wsDaily.Cells(targetRow, "G").NumberFormat = "0"
    wsDaily.Cells(targetRow, "G").Value = CLng(Val(cidVal))
    wsDaily.Cells(targetRow, "I").Value = vehNo
    wsDaily.Cells(targetRow, "J").Value = prodName
    wsDaily.Cells(targetRow, "K").NumberFormat = "@"
    wsDaily.Cells(targetRow, "K").Value = slipNo
    wsDaily.Cells(targetRow, "L").NumberFormat = "#,##0.00"
    wsDaily.Cells(targetRow, "L").Value = CDbl(qtyVal)
    wsDaily.Cells(targetRow, "M").NumberFormat = "#,##0.00"
    wsDaily.Cells(targetRow, "M").Value = CDbl(rateVal)

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If

    If vehNo <> "" Then
        modAutoBill.SyncVehicleToMaster cidVal, vehNo
        SyncDailyVehicleDropdown
    End If

    RefreshDailyCustomerReport CDate(dtVal)
    Application.Calculate
    modSecurity.LogAudit "DailySales", "DAILY_SALE_MODIFIED", targetId & " | Cust:" & CStr(cidVal) & " | " & prodName & " x " & Format(CDbl(qtyVal), "#,##0.00")
    ClearDailySalesForm
    modBackupVersion.SafeAutoSaveWorkbook
    MsgBox "Daily entry '" & targetId & "' modified successfully!", vbInformation, "Daily Entry Updated"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsDaily Is Nothing And wasProt And Not wsDaily.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
    MsgBox "Error modifying daily entry (" & Err.Number & "): " & Err.Description, vbCritical, "Modify Error"
End Sub

Public Sub MarkDailyEntriesBilled(ByVal idCsv As String)
    On Error GoTo ErrHandler
    If Trim(idCsv) = "" Then Exit Sub

    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Dim tbl As ListObject
    Set tbl = wsDaily.ListObjects("tblDailySales")
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    Dim wasProt As Boolean
    wasProt = wsDaily.ProtectContents
    If wasProt Then wsDaily.Unprotect modSecurity.SHEET_PASS()

    Dim ids As Variant
    ids = Split(idCsv, ",")
    Dim r As Long, k As Long
    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim eid As String
        eid = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        If eid <> "" Then
            For k = LBound(ids) To UBound(ids)
                If StrComp(eid, Trim(CStr(ids(k))), vbTextCompare) = 0 Then
                    tbl.DataBodyRange.Cells(r, 12).Value = "Billed"
                    Exit For
                End If
            Next k
        End If
    Next r

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsDaily Is Nothing And wasProt And Not wsDaily.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsDaily
    End If
End Sub

Public Sub OpenMonthlyBillGenerator()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub
    frmMonthlyBillGen.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Monthly Bill Generator (" & Err.Number & "): " & Err.Description, vbCritical, "Monthly Bill Generator"
End Sub

Private Function NormalizeTargetMonthYear(ByVal rawStr As String) As String
    On Error GoTo ErrHandler
    Dim s As String
    s = Trim$(rawStr)
    NormalizeTargetMonthYear = s
    If s = "" Then Exit Function

    Dim cleanS As String
    cleanS = Replace(Replace(s, "-", " "), "/", " ")
    Do While InStr(cleanS, "  ") > 0
        cleanS = Replace(cleanS, "  ", " ")
    Loop

    Dim parts() As String
    parts = Split(cleanS, " ")
    If UBound(parts) >= 1 Then
        If IsNumeric(parts(0)) And IsNumeric(parts(1)) Then
            Dim moNum As Long, yrNum As Long
            moNum = CLng(Val(parts(0)))
            yrNum = CLng(Val(parts(1)))
            If moNum >= 1 And moNum <= 12 And yrNum >= 2000 Then
                NormalizeTargetMonthYear = Format(DateSerial(yrNum, moNum, 1), "mmmm yyyy")
                Exit Function
            End If
        End If
        If IsDate("1 " & parts(0) & " " & parts(1)) Then
            NormalizeTargetMonthYear = Format(CDate("1 " & parts(0) & " " & parts(1)), "mmmm yyyy")
            Exit Function
        End If
    End If
    If IsDate(s) Then
        NormalizeTargetMonthYear = Format(CDate(s), "mmmm yyyy")
    End If
    Exit Function
ErrHandler:
    NormalizeTargetMonthYear = Trim$(rawStr)
End Function

Public Sub GenerateMonthlyBillFromDailyLog(Optional ByVal targetCID As Variant, Optional ByVal targetMonth As String = "", Optional ByVal pendingOnly As Boolean = True)
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Create_Bill") Then Exit Sub

    If IsMissing(targetCID) Then
        frmMonthlyBillGen.Show vbModal
        Exit Sub
    End If
    If Trim(CStr(targetCID & "")) = "" Or Trim(targetMonth) = "" Then
        frmMonthlyBillGen.Show vbModal
        Exit Sub
    End If

    Dim wsDaily As Worksheet
    Dim wsMemo As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim tbl As ListObject
    Set tbl = wsDaily.ListObjects("tblDailySales")
    If tbl.DataBodyRange Is Nothing Then
        MsgBox "No daily sales entries found in 17_Daily_Sales_Log.", vbInformation, "No Entries Found"
        Exit Sub
    End If

    Dim cidNum As Long
    cidNum = CLng(Val(targetCID))
    Dim normTarget As String
    normTarget = NormalizeTargetMonthYear(targetMonth)

    ' Aggregate matching daily entries by unique Product Name
    Dim prodNames() As String
    Dim prodQty() As Double
    Dim prodAmt() As Double
    Dim prodSlips() As String
    Dim prodDays() As Long
    Dim prodCount As Long
    prodCount = 0

    Dim entryCount As Long
    entryCount = 0
    Dim alreadyBilledHits As Long
    alreadyBilledHits = 0
    Dim skippedEntryCount As Long
    skippedEntryCount = 0
    Dim dictSkippedProds As Object
    Set dictSkippedProds = CreateObject("Scripting.Dictionary")
    dictSkippedProds.CompareMode = 1
    Dim idCsv As String
    idCsv = ""
    Dim latestDt As Date
    latestDt = 0
    Dim singleVeh As String
    singleVeh = ""
    Dim multiVeh As Boolean
    multiVeh = False

    Dim r As Long
    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim eid As String
        eid = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        If eid <> "" Then
            Dim rCid As Long
            Dim rMon As String
            Dim rStat As String
            rCid = CLng(Val(tbl.DataBodyRange.Cells(r, 4).Value))
            rMon = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
            If (rMon = "" Or InStr(1, rMon, "TEXT(", vbTextCompare) > 0) And IsDate(tbl.DataBodyRange.Cells(r, 2).Value) Then
                rMon = Format(CDate(tbl.DataBodyRange.Cells(r, 2).Value), "mmmm yyyy")
            Else
                rMon = NormalizeTargetMonthYear(rMon)
            End If
            rStat = Trim(CStr(tbl.DataBodyRange.Cells(r, 12).Value & ""))

            Dim statusMatch As Boolean
            statusMatch = (Not pendingOnly) Or (rStat = "") Or (StrComp(rStat, "Pending Monthly", vbTextCompare) = 0)

            If rCid = cidNum And StrComp(rMon, normTarget, vbTextCompare) = 0 And statusMatch Then
                If StrComp(rStat, "Billed", vbTextCompare) = 0 Then
                    alreadyBilledHits = alreadyBilledHits + 1
                End If

                Dim pName As String, slp As String
                Dim qv As Double, rv As Double
                pName = Trim(CStr(tbl.DataBodyRange.Cells(r, 7).Value & ""))
                slp = Trim(CStr(tbl.DataBodyRange.Cells(r, 8).Value & ""))
                qv = Val(tbl.DataBodyRange.Cells(r, 9).Value)
                rv = Val(tbl.DataBodyRange.Cells(r, 10).Value)

                Dim pIdx As Long, k As Long
                pIdx = 0
                For k = 1 To prodCount
                    If StrComp(prodNames(k), pName, vbTextCompare) = 0 Then
                        pIdx = k
                        Exit For
                    End If
                Next k

                If pIdx = 0 And prodCount >= 15 Then
                    ' Do NOT append eid to idCsv or mark skipped product #16+ entries as Billed
                    skippedEntryCount = skippedEntryCount + 1
                    If Not dictSkippedProds.Exists(pName) Then dictSkippedProds.Add pName, 1
                Else
                    entryCount = entryCount + 1
                    If idCsv = "" Then idCsv = eid Else idCsv = idCsv & "," & eid

                    If IsDate(tbl.DataBodyRange.Cells(r, 2).Value) Then
                        Dim ed As Date
                        ed = CDate(tbl.DataBodyRange.Cells(r, 2).Value)
                        If ed > latestDt Then latestDt = ed
                    End If

                    Dim rVeh As String
                    rVeh = Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
                    If rVeh <> "" Then
                        If singleVeh = "" And Not multiVeh Then
                            singleVeh = rVeh
                        ElseIf StrComp(singleVeh, rVeh, vbTextCompare) <> 0 Then
                            multiVeh = True
                            singleVeh = ""
                        End If
                    End If

                    If pIdx = 0 Then
                        prodCount = prodCount + 1
                        ReDim Preserve prodNames(1 To prodCount)
                        ReDim Preserve prodQty(1 To prodCount)
                        ReDim Preserve prodAmt(1 To prodCount)
                        ReDim Preserve prodSlips(1 To prodCount)
                        ReDim Preserve prodDays(1 To prodCount)
                        prodNames(prodCount) = pName
                        prodQty(prodCount) = qv
                        prodAmt(prodCount) = Round(qv * rv, 2)
                        prodDays(prodCount) = 1
                        If slp <> "" Then prodSlips(prodCount) = slp Else prodSlips(prodCount) = ""
                    Else
                        prodQty(pIdx) = prodQty(pIdx) + qv
                        prodAmt(pIdx) = prodAmt(pIdx) + Round(qv * rv, 2)
                        prodDays(pIdx) = prodDays(pIdx) + 1
                        If slp <> "" Then
                            If prodSlips(pIdx) = "" Then
                                prodSlips(pIdx) = slp
                            ElseIf InStr(1, ", " & prodSlips(pIdx) & ", ", ", " & slp & ", ", vbTextCompare) = 0 Then
                                If Len(prodSlips(pIdx)) < 75 Then
                                    prodSlips(pIdx) = prodSlips(pIdx) & ", " & slp
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next r

    If entryCount = 0 Or prodCount = 0 Then
        MsgBox "No matching daily sales entries found for Customer " & CStr(cidNum) & " in " & targetMonth & ".", vbInformation, "No Entries Found"
        Exit Sub
    End If

    If Not pendingOnly And alreadyBilledHits > 0 Then
        If MsgBox(alreadyBilledHits & " already-Billed daily entry(ies) match your 'Pending Only = Unchecked' filter for Customer " & CStr(cidNum) & " (" & targetMonth & ")." & vbCrLf & vbCrLf & _
                  "Generating a bill from already-Billed entries can duplicate charges on the ledger. Proceed anyway?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, "Confirm Re-Billing Billed Entries") <> vbYes Then
            Exit Sub
        End If
    End If

    If skippedEntryCount > 0 Then
        If MsgBox("Found " & (15 + dictSkippedProds.Count) & " unique products for " & normTarget & " (" & skippedEntryCount & " extra entries exceed the 15-line memo capacity)." & vbCrLf & vbCrLf & _
                  "Only the first 15 products (" & entryCount & " entries) will be loaded onto this bill; the remaining " & dictSkippedProds.Count & " product(s) (" & skippedEntryCount & " entries) will stay 'Pending Monthly' for a separate bill. Continue?", _
                  vbYesNo + vbQuestion, "15-Product Memo Limit") <> vbYes Then
            Exit Sub
        End If
    End If

    Dim refDt As Date
    If latestDt > 0 Then
        refDt = latestDt
    Else
        Dim pParts() As String
        pParts = Split(normTarget, " ")
        If UBound(pParts) >= 1 And IsDate("1 " & pParts(0) & " " & pParts(1)) Then
            refDt = CDate("1 " & pParts(0) & " " & pParts(1))
        Else
            refDt = Date
        End If
    End If

    Dim monChoice As String
    monChoice = modAutoBill.PromptSameMonthBillChoice(cidNum, refDt, "")
    If monChoice = "CANCEL" Then Exit Sub
    If monChoice = "MERGE" And Trim(modAutoBill.gSameMonthSelectedMemo) <> "" Then
        If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub
        Dim mDescs() As String, mRates() As Double
        ReDim mDescs(1 To prodCount)
        ReDim mRates(1 To prodCount)
        For k = 1 To prodCount
            If prodSlips(k) <> "" Then
                mDescs(k) = "Daily slips: " & prodSlips(k) & " (" & prodDays(k) & " entries)"
            Else
                mDescs(k) = "Monthly daily supply (" & prodDays(k) & " entries)"
            End If
            If prodQty(k) > 0 Then
                mRates(k) = Round(prodAmt(k) / prodQty(k), 2)
            Else
                mRates(k) = 0
            End If
        Next k
        modAutoBill.MergeItemsIntoExistingBill modAutoBill.gSameMonthSelectedMemo, prodNames, mDescs, prodQty, mRates, prodCount, CDbl(entryCount), idCsv, singleVeh
        Exit Sub
    End If

    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    wsMemo.Range("M11").MergeArea.ClearContents
    wsMemo.Range("M12").MergeArea.ClearContents
    wsMemo.Range("M13").MergeArea.ClearContents
    wsMemo.Range("M15").MergeArea.ClearContents
    wsMemo.Range("F35").MergeArea.ClearContents
    wsMemo.Range("R7").MergeArea.ClearContents
    For r = 20 To 34
        wsMemo.Cells(r, "E").MergeArea.ClearContents
        wsMemo.Cells(r, "H").MergeArea.ClearContents
    Next r
    wsMemo.Range("K20:K34").ClearContents
    wsMemo.Range("P20:P34").ClearContents

    wsMemo.Range("M11").Value = cidNum
    wsMemo.Range("R6").Calculate
    wsMemo.Range("M12").Value = Trim(CStr(wsMemo.Range("R6").Value & ""))
    If latestDt > 0 Then
        wsMemo.Range("M13").Value = latestDt
    Else
        wsMemo.Range("M13").Value = Date
    End If
    wsMemo.Range("M15").Value = singleVeh
    wsMemo.Range("F35").Value = entryCount
    wsMemo.Range("R7").Value = idCsv
    wsMemo.Range("R43").Value = 0

    modAutoBill.gIsLoadingBill = False
    modAutoBill.SyncCustomerTaxRates

    For k = 1 To prodCount
        Dim mr As Long
        mr = 19 + k
        wsMemo.Cells(mr, "E").Value = prodNames(k)
        If prodSlips(k) <> "" Then
            wsMemo.Cells(mr, "H").Value = "Daily slips: " & prodSlips(k) & " (" & prodDays(k) & " entries)"
        Else
            wsMemo.Cells(mr, "H").Value = "Monthly daily supply (" & prodDays(k) & " entries)"
        End If
        wsMemo.Cells(mr, "K").Value = prodQty(k)

        If prodQty(k) > 0 Then
            Dim effRate As Double, mastPrice As Double
            effRate = Round(prodAmt(k) / prodQty(k), 2)
            wsMemo.Range("Q" & mr).Calculate
            mastPrice = Val(wsMemo.Range("Q" & mr).Value)
            If Abs(effRate - mastPrice) > 0.005 Then
                wsMemo.Cells(mr, "P").Value = effRate
            End If
        End If
    Next k

    If Trim(CStr(wsMemo.Range("R37").Value & "")) = "" Then
        wsMemo.Range("R37").Value = "ACC-01"
    End If
    modAutoBill.RefreshMemoItemBorders
    modAutoBill.SyncMemoVehicleDropdown
    modAutoBill.RefreshMemoOwnerInspector
    modAutoBill.RefreshMemoTaxButtonStyle
    Application.Calculate
    modAutoBill.SyncMemoDiscountRowVisibility wsMemo

    wsMemo.Activate
    wsMemo.Range("D1").Select
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen

    modSecurity.LogAudit "DailySales", "MONTHLY_BILL_GENERATED", "Cust:" & CStr(cidNum) & " | Month:" & targetMonth & " | Entries:" & CStr(entryCount) & " | Products:" & CStr(prodCount)
    MsgBox "Monthly Bill generated and loaded into Credit Memo (" & entryCount & " daily entries, " & prodCount & " unique products)!" & vbCrLf & vbCrLf & _
           "Review, Save, or click Print.", _
           vbInformation, "Monthly Bill Ready"
    Exit Sub

ErrHandler:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    MsgBox "Error generating monthly bill (" & Err.Number & "): " & Err.Description, vbCritical, "Monthly Bill Error"
End Sub


Private Function ColLetterFromNum(ByVal colNum As Long) As String
    Dim c As Long, remC As Long, s As String
    c = colNum
    Do While c > 0
        remC = (c - 1) Mod 26
        s = Chr(65 + remC) & s
        c = (c - remC - 1) \ 26
    Loop
    ColLetterFromNum = s
End Function


Public Sub PickDailyReportDate()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub
    Dim wsRpt As Worksheet
    Set wsRpt = ThisWorkbook.Worksheets("18_Daily_Summary_Report")
    wsRpt.Activate
    modAutoBill.PickDateForCell wsRpt.Range("F8")
    RefreshDailyCustomerReport
    Exit Sub
ErrHandler:
    MsgBox "Error picking report date: " & Err.Description, vbExclamation, "Daily Report Date"
End Sub


Public Sub RefreshDailyCustomerReport(Optional ByVal overrideDate As Variant)
    On Error GoTo ErrHandler

    Dim wsRpt As Worksheet, wsDaily As Worksheet, wsProd As Worksheet, wsCust As Worksheet
    Set wsRpt = ThisWorkbook.Worksheets("18_Daily_Summary_Report")
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")

    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim wasProtRpt As Boolean
    wasProtRpt = wsRpt.ProtectContents
    If wasProtRpt Then wsRpt.Unprotect modSecurity.SHEET_PASS()

    ' Determine Report Date (override -> existing C8 -> latest date in tblDailySales -> Date)
    Dim rptDt As Date, hasOvDt As Boolean
    hasOvDt = False
    If Not IsMissing(overrideDate) Then
        If IsDate(overrideDate) Then hasOvDt = True
    End If
    If hasOvDt Then
        rptDt = Int(CDate(overrideDate))
        wsRpt.Range("C8").NumberFormat = "dd-mmm-yyyy"
        wsRpt.Range("C8").Value = rptDt
    ElseIf IsDate(wsRpt.Range("C8").Value) Then
        rptDt = Int(CDate(wsRpt.Range("C8").Value))
    Else
        rptDt = 0
        Dim tblTmp As ListObject
        Set tblTmp = wsDaily.ListObjects("tblDailySales")
        If Not tblTmp.DataBodyRange Is Nothing Then
            Dim rr As Long
            For rr = 1 To tblTmp.DataBodyRange.Rows.Count
                If Trim$(CStr(tblTmp.DataBodyRange.Cells(rr, 1).Value & "")) <> "" And IsDate(tblTmp.DataBodyRange.Cells(rr, 2).Value) Then
                    Dim candDt As Date
                    candDt = Int(CDate(tblTmp.DataBodyRange.Cells(rr, 2).Value))
                    If candDt > rptDt Then rptDt = candDt
                End If
            Next rr
        End If
        If rptDt = 0 Then rptDt = Date
        wsRpt.Range("C8").NumberFormat = "dd-mmm-yyyy"
        wsRpt.Range("C8").Value = rptDt
    End If

    ' Collect ONLY products with Qty > 0 on rptDt (ordered by 09_Product_Master catalog, then first appearance)
    Dim tblDaily As ListObject
    Set tblDaily = wsDaily.ListObjects("tblDailySales")
    Dim dictActiveProd As Object
    Set dictActiveProd = CreateObject("Scripting.Dictionary")
    Dim firstSeenOrder() As String, fsCount As Long
    fsCount = 0

    Dim r As Long, k As Long
    If Not tblDaily.DataBodyRange Is Nothing Then
        For r = 1 To tblDaily.DataBodyRange.Rows.Count
            If Trim$(CStr(tblDaily.DataBodyRange.Cells(r, 1).Value & "")) <> "" And IsDate(tblDaily.DataBodyRange.Cells(r, 2).Value) Then
                If Int(CDate(tblDaily.DataBodyRange.Cells(r, 2).Value)) = rptDt Then
                    Dim candProd As String, candQty As Double, candKey As String
                    candProd = Trim$(CStr(tblDaily.DataBodyRange.Cells(r, 7).Value & ""))
                    candQty = Val(tblDaily.DataBodyRange.Cells(r, 9).Value)
                    If candProd <> "" And candQty > 0 Then
                        candKey = LCase(candProd)
                        If Not dictActiveProd.Exists(candKey) Then
                            dictActiveProd(candKey) = candProd
                            fsCount = fsCount + 1
                            ReDim Preserve firstSeenOrder(1 To fsCount)
                            firstSeenOrder(fsCount) = candKey
                        End If
                    End If
                End If
            End If
        Next r
    End If

    Dim prodNames() As String
    Dim prodCount As Long
    prodCount = 0
    Dim dictIncluded As Object
    Set dictIncluded = CreateObject("Scripting.Dictionary")

    Dim tblProd As ListObject
    Set tblProd = wsProd.ListObjects("tblProducts")
    If Not tblProd.DataBodyRange Is Nothing And fsCount > 0 Then
        For r = 1 To tblProd.DataBodyRange.Rows.Count
            Dim pNm As String, pKey As String
            pNm = Trim$(CStr(tblProd.DataBodyRange.Cells(r, 2).Value & ""))
            pKey = LCase(pNm)
            If pNm <> "" And dictActiveProd.Exists(pKey) And Not dictIncluded.Exists(pKey) Then
                dictIncluded(pKey) = True
                prodCount = prodCount + 1
                ReDim Preserve prodNames(1 To prodCount)
                prodNames(prodCount) = pNm
            End If
        Next r
    End If

    ' Append any active entry product not listed in tblProducts in order of first appearance
    For k = 1 To fsCount
        If Not dictIncluded.Exists(firstSeenOrder(k)) Then
            dictIncluded(firstSeenOrder(k)) = True
            prodCount = prodCount + 1
            ReDim Preserve prodNames(1 To prodCount)
            prodNames(prodCount) = CStr(dictActiveProd(firstSeenOrder(k)))
        End If
    Next k

    ' Build Customer Map from 08_Customer_Master for name lookup
    Dim dictCustName As Object
    Set dictCustName = CreateObject("Scripting.Dictionary")
    Dim tblCust As ListObject
    Set tblCust = wsCust.ListObjects("tblCustomers")
    If Not tblCust.DataBodyRange Is Nothing Then
        For r = 1 To tblCust.DataBodyRange.Rows.Count
            Dim cK As String, cN As String
            cK = Trim$(CStr(tblCust.DataBodyRange.Cells(r, 1).Value & ""))
            cN = Trim$(CStr(tblCust.DataBodyRange.Cells(r, 3).Value & ""))
            If cK <> "" And cN <> "" Then dictCustName(cK) = cN
        Next r
    End If

    ' Aggregate matching daily entries for rptDt (Qty > 0)
    Dim custIds() As String, custNames() As String
    Dim custSlips() As Long, custAmts() As Double
    Dim custCount As Long
    custCount = 0

    Dim qtyMatrix() As Double
    Dim grandSlips As Long, grandAmt As Double
    grandSlips = 0: grandAmt = 0

    If Not tblDaily.DataBodyRange Is Nothing Then
        For r = 1 To tblDaily.DataBodyRange.Rows.Count
            Dim eid As String
            eid = Trim$(CStr(tblDaily.DataBodyRange.Cells(r, 1).Value & ""))
            If eid <> "" And IsDate(tblDaily.DataBodyRange.Cells(r, 2).Value) Then
                If Int(CDate(tblDaily.DataBodyRange.Cells(r, 2).Value)) = rptDt Then
                    Dim rowCid As String, rowCName As String, rowProd As String
                    Dim rowQty As Double, rowAmt As Double
                    rowCid = Trim$(CStr(tblDaily.DataBodyRange.Cells(r, 4).Value & ""))
                    rowCName = Trim$(CStr(tblDaily.DataBodyRange.Cells(r, 5).Value & ""))
                    If (rowCName = "" Or rowCName = "Unknown") And dictCustName.Exists(rowCid) Then
                        rowCName = CStr(dictCustName(rowCid))
                    End If
                    rowProd = Trim$(CStr(tblDaily.DataBodyRange.Cells(r, 7).Value & ""))
                    rowQty = Val(tblDaily.DataBodyRange.Cells(r, 9).Value)
                    If rowQty > 0 And rowProd <> "" Then
                        rowAmt = Val(tblDaily.DataBodyRange.Cells(r, 11).Value)
                        If rowAmt = 0 Then
                            rowAmt = Round(rowQty * Val(tblDaily.DataBodyRange.Cells(r, 10).Value), 2)
                        End If

                        Dim cIdx As Long
                        cIdx = 0
                        For k = 1 To custCount
                            If StrComp(custIds(k), rowCid, vbTextCompare) = 0 Then cIdx = k: Exit For
                        Next k
                        If cIdx = 0 Then
                            custCount = custCount + 1
                            ReDim Preserve custIds(1 To custCount)
                            ReDim Preserve custNames(1 To custCount)
                            ReDim Preserve custSlips(1 To custCount)
                            ReDim Preserve custAmts(1 To custCount)
                            ReDim Preserve qtyMatrix(1 To WorksheetFunction.Max(1, prodCount), 1 To custCount)
                            custIds(custCount) = rowCid
                            custNames(custCount) = rowCName
                            custSlips(custCount) = 0
                            custAmts(custCount) = 0
                            cIdx = custCount
                        End If

                        custSlips(cIdx) = custSlips(cIdx) + 1
                        custAmts(cIdx) = custAmts(cIdx) + rowAmt
                        grandSlips = grandSlips + 1
                        grandAmt = grandAmt + rowAmt

                        For k = 1 To prodCount
                            If StrComp(prodNames(k), rowProd, vbTextCompare) = 0 Then
                                qtyMatrix(k, cIdx) = qtyMatrix(k, cIdx) + rowQty
                                Exit For
                            End If
                        Next k
                    End If
                End If
            End If
        Next r
    End If

    ' Sort customers ascending by Customer ID (numeric first, then alpha)
    Dim i As Long, j As Long
    If custCount > 1 Then
        For i = 1 To custCount - 1
            For j = i + 1 To custCount
                Dim doSwap As Boolean
                doSwap = False
                If IsNumeric(custIds(i)) And IsNumeric(custIds(j)) Then
                    If Val(custIds(j)) < Val(custIds(i)) Then doSwap = True
                ElseIf StrComp(custIds(j), custIds(i), vbTextCompare) < 0 Then
                    doSwap = True
                End If
                If doSwap Then
                    Dim tS As String, tL As Long, tD As Double
                    tS = custIds(i): custIds(i) = custIds(j): custIds(j) = tS
                    tS = custNames(i): custNames(i) = custNames(j): custNames(j) = tS
                    tL = custSlips(i): custSlips(i) = custSlips(j): custSlips(j) = tL
                    tD = custAmts(i): custAmts(i) = custAmts(j): custAmts(j) = tD
                    For k = 1 To prodCount
                        tD = qtyMatrix(k, i): qtyMatrix(k, i) = qtyMatrix(k, j): qtyMatrix(k, j) = tD
                    Next k
                End If
            Next j
        Next i
    End If

    ' Determine exact dynamic column count with SB_OFF = 3 sidebar columns (A:C):
    Const SB_OFF As Long = 3
    Dim totCols As Long
    totCols = 5 + prodCount
    Dim lastColIdx As Long
    lastColIdx = SB_OFF + totCols
    Dim lastColLet As String, lastProdLet As String
    lastColLet = ColLetterFromNum(lastColIdx)
    If prodCount > 0 Then
        lastProdLet = ColLetterFromNum(SB_OFF + 4 + prodCount)
    Else
        lastProdLet = "H"
    End If

    ' Clean canvas D3:DC600 for monochrome report rendering (supports up to 100 dynamic products, leaves A:C sidebar intact)
    Dim ed As Variant
    With wsRpt.Range("D3:DC6")
        .UnMerge
        .Borders(xlEdgeBottom).LineStyle = xlNone
    End With
    With wsRpt.Range("G8:DC8")
        .UnMerge
        .ClearContents
    End With
    With wsRpt.Range("D10:DC600")
        .UnMerge
        .ClearContents
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 9.5
        .Font.Bold = False
        .Font.Italic = False
        .Font.Color = RGB(0, 0, 0)
        For Each ed In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            .Borders(CLng(ed)).LineStyle = xlNone
        Next ed
    End With

    ' Strict 4-Tier Corporate Print Header across D..lastColLet (Rows 3-6) synced to Active Owner Account
    If totCols <= 5 Then
        wsRpt.Rows(3).RowHeight = 32.0
    Else
        wsRpt.Rows(3).RowHeight = 25.0
    End If
    wsRpt.Range("D3:" & lastColLet & "3").Merge
    wsRpt.Range("D3").Formula = "=IFERROR(INDEX(Settings!$F$43:$F$50,MATCH('03_Credit_Memo'!$R$37,Settings!$E$43:$E$50,0)),Settings!F6)"
    wsRpt.Range("D3:" & lastColLet & "3").Font.Size = 16
    wsRpt.Range("D3:" & lastColLet & "3").Font.Bold = True
    wsRpt.Range("D3:" & lastColLet & "3").Font.Color = RGB(0, 0, 0)
    wsRpt.Range("D3:" & lastColLet & "3").WrapText = True
    wsRpt.Range("D3:" & lastColLet & "3").HorizontalAlignment = xlCenter
    wsRpt.Range("D3:" & lastColLet & "3").VerticalAlignment = xlCenter

    If totCols <= 5 Then
        wsRpt.Rows(4).RowHeight = 32.0
    Else
        wsRpt.Rows(4).RowHeight = 28.0
    End If
    wsRpt.Range("D4:" & lastColLet & "4").Merge
    wsRpt.Range("D4").Formula = "=IF(TRIM(Settings!F18)<>"""",Settings!F18&CHAR(10),"""")&IFERROR(INDEX(Settings!$G$43:$G$50,MATCH('03_Credit_Memo'!$R$37,Settings!$E$43:$E$50,0)),Settings!F7)"
    wsRpt.Range("D4:" & lastColLet & "4").Font.Size = 9.5
    wsRpt.Range("D4:" & lastColLet & "4").Font.Bold = False
    wsRpt.Range("D4:" & lastColLet & "4").Font.Color = RGB(51, 65, 85)
    wsRpt.Range("D4:" & lastColLet & "4").WrapText = True
    wsRpt.Range("D4:" & lastColLet & "4").HorizontalAlignment = xlCenter
    wsRpt.Range("D4:" & lastColLet & "4").VerticalAlignment = xlCenter

    If totCols <= 6 Then
        wsRpt.Rows(5).RowHeight = 32.0
    Else
        wsRpt.Rows(5).RowHeight = 28.0
    End If
    wsRpt.Range("D5:" & lastColLet & "5").Merge
    wsRpt.Range("D5").Formula = "=IFERROR(INDEX(Settings!$H$43:$H$50,MATCH('03_Credit_Memo'!$R$37,Settings!$E$43:$E$50,0)),Settings!F8&""  |  ""&Settings!F9&CHAR(10)&""TIN: ""&Settings!F10&""  •  BIN: ""&Settings!F11&IF(TRIM(Settings!F19)<>"""",""  •  Trade License: ""&Settings!F19,""""))"
    wsRpt.Range("D5:" & lastColLet & "5").Font.Size = IIf(totCols <= 7, 8.5, 9.0)
    wsRpt.Range("D5:" & lastColLet & "5").Font.Color = RGB(71, 85, 105)
    wsRpt.Range("D5:" & lastColLet & "5").WrapText = True
    wsRpt.Range("D5:" & lastColLet & "5").HorizontalAlignment = xlCenter
    wsRpt.Range("D5:" & lastColLet & "5").VerticalAlignment = xlCenter

    wsRpt.Rows(6).RowHeight = 22.0
    wsRpt.Range("D6:" & lastColLet & "6").Merge
    wsRpt.Range("D6").Value = "CUSTOMER-WISE DAILY ENTRY REPORT"
    wsRpt.Range("D6:" & lastColLet & "6").Font.Size = 13
    wsRpt.Range("D6:" & lastColLet & "6").Font.Bold = True
    wsRpt.Range("D6:" & lastColLet & "6").Font.Color = RGB(0, 0, 0)
    wsRpt.Range("D6:" & lastColLet & "6").WrapText = True
    wsRpt.Range("D6:" & lastColLet & "6").HorizontalAlignment = xlCenter
    wsRpt.Range("D6:" & lastColLet & "6").VerticalAlignment = xlCenter
    With wsRpt.Range("D6:" & lastColLet & "6").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(0, 0, 0)
    End With

    wsRpt.Rows(7).RowHeight = 5.0

    ' Row 8: Non-clipping Report Date (D8:E8 Label, F8 Date) & Wrapped Summary Line (G8:lastCol8)
    If totCols <= 6 Then
        wsRpt.Rows(8).RowHeight = 38.0
    Else
        wsRpt.Rows(8).RowHeight = 24.0
    End If
    wsRpt.Range("D8:E8").UnMerge
    wsRpt.Range("D8:E8").Merge
    wsRpt.Range("D8").Value = "Report Date:"
    wsRpt.Range("D8:E8").Font.Size = 9.0
    wsRpt.Range("D8:E8").Font.Bold = True
    wsRpt.Range("D8:E8").Font.Color = RGB(15, 23, 42)
    wsRpt.Range("D8:E8").HorizontalAlignment = xlRight
    wsRpt.Range("D8:E8").VerticalAlignment = xlCenter

    wsRpt.Range("F8").NumberFormat = "dd-mmm-yyyy"
    wsRpt.Range("F8").Font.Size = 10.0
    wsRpt.Range("F8").Font.Bold = True
    wsRpt.Range("F8").Font.Color = RGB(0, 0, 0)
    wsRpt.Range("F8").HorizontalAlignment = xlCenter
    wsRpt.Range("F8").VerticalAlignment = xlCenter

    wsRpt.Range("G8:" & lastColLet & "8").Merge
    wsRpt.Range("G8").Value = "Day: " & Format(rptDt, "ddd, dd-mmm-yyyy") & _
        "   |   Customers: " & CStr(custCount) & _
        "   |   Slips: " & CStr(grandSlips) & _
        "   |   Sales (BDT): " & Format(grandAmt, "#,##0.00")
    wsRpt.Range("G8").Font.Size = IIf(totCols <= 6, 8.2, 8.8)
    wsRpt.Range("G8").Font.Bold = True
    wsRpt.Range("G8").Font.Color = RGB(15, 23, 42)
    wsRpt.Range("G8").WrapText = True
    wsRpt.Range("G8").HorizontalAlignment = xlLeft
    wsRpt.Range("G8").VerticalAlignment = xlCenter
    wsRpt.Range("G8").IndentLevel = 1

    wsRpt.Rows(9).RowHeight = 26.0

    ' Set standardized compact Column Widths for A4 Portrait & reset unused trailing columns (..DC)
    Dim prodW As Double
    If prodCount <= 1 Then
        prodW = 11.5
    ElseIf prodCount <= 5 Then
        prodW = 8.5
    ElseIf prodCount <= 7 Then
        prodW = 8.0
    Else
        prodW = 7.0
    End If
    wsRpt.Columns("D").ColumnWidth = IIf(totCols <= 6, 5.0, 4.5)
    wsRpt.Columns("E").ColumnWidth = IIf(totCols <= 6, 9.5, 9.0)
    wsRpt.Columns("F").ColumnWidth = IIf(totCols <= 6, 25.5, 23.0)
    wsRpt.Columns("G").ColumnWidth = IIf(totCols <= 6, 11.0, 6.5)
    For k = 1 To prodCount
        wsRpt.Columns(SB_OFF + 4 + k).ColumnWidth = prodW
    Next k
    wsRpt.Columns(SB_OFF + 5 + prodCount).ColumnWidth = IIf(totCols <= 6, 13.5, 9.0)
    If lastColIdx < 107 Then
        wsRpt.Range(wsRpt.Columns(lastColIdx + 1), wsRpt.Columns(107)).ColumnWidth = 8.5
    End If

    ' Row 10: Dynamic Monochrome Table Headers (28pt, centered product headers w/ WrapText)
    wsRpt.Rows(10).RowHeight = 28.0
    wsRpt.Cells(10, SB_OFF + 1).Value = "SL"
    wsRpt.Cells(10, SB_OFF + 2).Value = "Customer ID"
    wsRpt.Cells(10, SB_OFF + 3).Value = "Customer Name"
    wsRpt.Cells(10, SB_OFF + 4).Value = "Slip Qty"
    For k = 1 To prodCount
        wsRpt.Cells(10, SB_OFF + 4 + k).Value = prodNames(k)
    Next k
    wsRpt.Cells(10, SB_OFF + 5 + prodCount).Value = "Total"

    With wsRpt.Range("D10:" & lastColLet & "10")
        .Interior.Color = RGB(243, 244, 246)
        .Font.Size = 8.8
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter
        .WrapText = True
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(0, 0, 0)
    End With
    wsRpt.Cells(10, SB_OFF + 3).HorizontalAlignment = xlLeft

    ' Populate Data Rows (starting Row 11)
    Dim curRow As Long
    curRow = 11
    If custCount = 0 Then
        wsRpt.Rows(curRow).RowHeight = 22.0
        wsRpt.Range("D" & curRow & ":" & lastColLet & curRow).Merge
        wsRpt.Range("D" & curRow).Value = "No entries found for selected date (" & Format(rptDt, "dd-mmm-yyyy") & ")."
        wsRpt.Range("D" & curRow).Font.Italic = True
        wsRpt.Range("D" & curRow).Font.Color = RGB(75, 85, 99)
        wsRpt.Range("D" & curRow).HorizontalAlignment = xlCenter
        wsRpt.Range("D" & curRow).VerticalAlignment = xlCenter
        curRow = curRow + 1
    Else
        For i = 1 To custCount
            If Len(custNames(i)) > 26 Then
                wsRpt.Rows(curRow).RowHeight = 28.0
            Else
                wsRpt.Rows(curRow).RowHeight = 19.0
            End If
            wsRpt.Cells(curRow, SB_OFF + 1).Value = i
            wsRpt.Cells(curRow, SB_OFF + 1).NumberFormat = "0"
            wsRpt.Cells(curRow, SB_OFF + 1).HorizontalAlignment = xlCenter

            wsRpt.Cells(curRow, SB_OFF + 2).NumberFormat = "0"
            wsRpt.Cells(curRow, SB_OFF + 2).Value = IIf(IsNumeric(custIds(i)), CLng(Val(custIds(i))), custIds(i))
            wsRpt.Cells(curRow, SB_OFF + 2).HorizontalAlignment = xlCenter

            wsRpt.Cells(curRow, SB_OFF + 3).Value = custNames(i)
            wsRpt.Cells(curRow, SB_OFF + 3).WrapText = True
            wsRpt.Cells(curRow, SB_OFF + 3).HorizontalAlignment = xlLeft

            wsRpt.Cells(curRow, SB_OFF + 4).Value = custSlips(i)
            wsRpt.Cells(curRow, SB_OFF + 4).NumberFormat = "#,##0"
            wsRpt.Cells(curRow, SB_OFF + 4).HorizontalAlignment = xlCenter

            For k = 1 To prodCount
                wsRpt.Cells(curRow, SB_OFF + 4 + k).Value = qtyMatrix(k, i)
                wsRpt.Cells(curRow, SB_OFF + 4 + k).NumberFormat = "#,##0.00;(#,##0.00);""-"""
                wsRpt.Cells(curRow, SB_OFF + 4 + k).HorizontalAlignment = xlRight
            Next k

            Dim totalColIdx As Long
            totalColIdx = SB_OFF + 5 + prodCount
            If prodCount > 0 Then
                wsRpt.Cells(curRow, totalColIdx).Formula = "=SUM(H" & curRow & ":" & lastProdLet & curRow & ")"
            Else
                wsRpt.Cells(curRow, totalColIdx).Value = 0
            End If
            wsRpt.Cells(curRow, totalColIdx).NumberFormat = "#,##0.00"
            wsRpt.Cells(curRow, totalColIdx).HorizontalAlignment = xlRight
            wsRpt.Cells(curRow, totalColIdx).Font.Bold = True

            wsRpt.Range("D" & curRow & ":" & lastColLet & curRow).VerticalAlignment = xlCenter
            With wsRpt.Range("D" & curRow & ":" & lastColLet & curRow).Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = RGB(209, 213, 219)
            End With
            curRow = curRow + 1
        Next i
    End If

    ' Bottom Total Summary Row (22pt)
    Dim totRow As Long
    totRow = curRow
    wsRpt.Rows(totRow).RowHeight = 22.0
    wsRpt.Range("D" & totRow & ":F" & totRow).Merge
    wsRpt.Range("D" & totRow).Value = "Total"
    wsRpt.Range("D" & totRow).HorizontalAlignment = xlLeft
    If custCount > 0 Then
        wsRpt.Cells(totRow, SB_OFF + 4).Formula = "=SUM(G11:G" & (totRow - 1) & ")"
        For k = 1 To prodCount + 1
            Dim cLet As String
            cLet = ColLetterFromNum(SB_OFF + 4 + k)
            wsRpt.Cells(totRow, SB_OFF + 4 + k).Formula = "=SUM(" & cLet & "11:" & cLet & (totRow - 1) & ")"
        Next k
    Else
        wsRpt.Cells(totRow, SB_OFF + 4).Value = 0
        For k = 1 To prodCount + 1
            wsRpt.Cells(totRow, SB_OFF + 4 + k).Value = 0
        Next k
    End If
    wsRpt.Cells(totRow, SB_OFF + 4).NumberFormat = "#,##0"
    wsRpt.Cells(totRow, SB_OFF + 4).HorizontalAlignment = xlCenter
    wsRpt.Range("H" & totRow & ":" & lastColLet & totRow).NumberFormat = "#,##0.00"
    wsRpt.Range("H" & totRow & ":" & lastColLet & totRow).HorizontalAlignment = xlRight
    With wsRpt.Range("D" & totRow & ":" & lastColLet & totRow)
        .Interior.Color = RGB(243, 244, 246)
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
        .Borders(xlEdgeBottom).LineStyle = xlDouble
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(0, 0, 0)
    End With

    ' Owner-Review 4-Column Signature Block (Cashier | Junior Manager | Manager | Checked / Seen by Owner)
    wsRpt.Rows(totRow + 1).RowHeight = 10.0
    wsRpt.Rows(totRow + 2).RowHeight = 32.0
    Dim sigRow As Long
    sigRow = totRow + 3
    wsRpt.Rows(sigRow).RowHeight = 32.0
    wsRpt.Rows(sigRow + 1).RowHeight = 20.0

    Dim blkStart(1 To 4) As Long, blkEnd(1 To 4) As Long
    Dim baseW As Long, remW As Long, curC As Long
    baseW = totCols \ 4
    remW = totCols Mod 4
    curC = SB_OFF + 1
    Dim bIdx As Long
    For bIdx = 1 To 4
        Dim spanLen As Long
        spanLen = baseW + IIf(bIdx <= remW, 1, 0)
        blkStart(bIdx) = curC
        blkEnd(bIdx) = curC + spanLen - 1
        curC = blkEnd(bIdx) + 1
    Next bIdx

    Dim sigTitles As Variant
    sigTitles = Array("Cashier", "Junior Manager", "Manager", "Checked / Seen by Owner")
    For bIdx = 1 To 4
        Dim sL As String, eL As String
        sL = ColLetterFromNum(blkStart(bIdx))
        eL = ColLetterFromNum(blkEnd(bIdx))
        Dim sigRng As Range, subRng As Range
        Set sigRng = wsRpt.Range(sL & sigRow & ":" & eL & sigRow)
        sigRng.Merge
        sigRng.Cells(1, 1).Value = CStr(sigTitles(bIdx - 1))
        sigRng.Font.Size = IIf(totCols <= 6, 8.5, 9.0)
        sigRng.Font.Bold = True
        sigRng.Font.Color = RGB(0, 0, 0)
        sigRng.WrapText = True
        sigRng.HorizontalAlignment = xlCenter
        sigRng.VerticalAlignment = xlCenter
        With sigRng.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .Color = RGB(0, 0, 0)
        End With

        Set subRng = wsRpt.Range(sL & (sigRow + 1) & ":" & eL & (sigRow + 1))
        subRng.Merge
        subRng.Cells(1, 1).Value = "Signature & Date"
        subRng.Font.Size = IIf(totCols <= 6, 7.5, 8.0)
        subRng.Font.Color = RGB(75, 85, 99)
        subRng.WrapText = True
        subRng.HorizontalAlignment = xlCenter
        subRng.VerticalAlignment = xlCenter
    Next bIdx

    wsRpt.Range("D3:DC600").Locked = True
    wsRpt.Range("D3:DC600").FormulaHidden = True
    wsRpt.Range("F8").Locked = False
    wsRpt.Range("F8").FormulaHidden = False
    wsRpt.Range("F8").Interior.Color = RGB(254, 249, 195)

    With wsRpt.PageSetup
        .PrintArea = "$D$3:$" & lastColLet & "$" & (sigRow + 1)
        .PaperSize = 9   ' xlPaperA4
        .Orientation = 1 ' xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        If sigRow <= 42 Then
            .FitToPagesTall = 1
            .PrintTitleRows = ""
        Else
            .FitToPagesTall = False
            .PrintTitleRows = "$3:$10"
        End If
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With
    modAutoBill.ApplyBrandPrintFooter wsRpt

    Application.Calculation = prevCalc
    Application.Calculate
    If wasProtRpt Then
        modSecurity.ProtectSheetUIOnly wsRpt
    End If
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsRpt Is Nothing And wasProtRpt And Not wsRpt.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsRpt
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Application.Visible Then
        MsgBox "Error refreshing Daily Entry Report (" & Err.Number & "): " & Err.Description, vbCritical, "Daily Summary Report"
    End If
End Sub


Public Sub PrintDailyCustomerReport()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub

    Dim wsRpt As Worksheet
    Set wsRpt = ThisWorkbook.Worksheets("18_Daily_Summary_Report")
    RefreshDailyCustomerReport
    With wsRpt.PageSetup
        .PaperSize = 9   ' xlPaperA4
        .Orientation = 1 ' xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With
    wsRpt.Activate
    wsRpt.Range("D1").Select

    modAutoBill.PrepareForCleanPrint wsRpt
    Application.Calculate

    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    modSecurity.RestoreExcelChrome
    Application.ScreenUpdating = True

    Dim pvErrNum As Long, pvErrDesc As String
    On Error Resume Next
    wsRpt.PrintPreview
    pvErrNum = Err.Number
    pvErrDesc = Err.Description
    Err.Clear
    On Error GoTo ErrHandler

    modAutoBill.RestoreInputHighlights wsRpt
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = prevScreen

    Dim dtTag As String
    dtTag = Format(CDate(wsRpt.Range("F8").Value), "dd-mmm-yyyy")
    If pvErrNum <> 0 Then
        MsgBox "Print Preview could not be opened (" & pvErrNum & "): " & pvErrDesc, vbExclamation, "Daily Report Preview"
    Else
        modSecurity.LogAudit "DailyReport", "DAILY_REPORT_PREVIEWED", "Date:" & dtTag
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    modAutoBill.RestoreInputHighlights ThisWorkbook.Worksheets("18_Daily_Summary_Report")
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = True
    MsgBox "Error previewing Daily Report (" & Err.Number & "): " & Err.Description, vbCritical, "Daily Report Preview Error"
End Sub
'''

DAILY_SUMMARY_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("F8")) Is Nothing Then
        Application.EnableEvents = False
        modDailySales.RefreshDailyCustomerReport
        Application.EnableEvents = True
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("F8")) Is Nothing Then
        Cancel = True
        modAutoBill.PickDateForCell Me.Range("F8")
        modDailySales.RefreshDailyCustomerReport
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub
'''

DISCOUNT_LEDGER_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Activate()
    On Error GoTo ErrHandler
    If modAccounting.gSuppressDiscountEvents Then Exit Sub
    modAccounting.RefreshDiscountLedger True
    Exit Sub
ErrHandler:
    ' Non-fatal refresh guard
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error GoTo ErrHandler
    If modAccounting.gSuppressDiscountEvents Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Row < 12 Or Target.Column < 4 Or Target.Column > 9 Then Exit Sub

    Dim r As Long, topEndRow As Long
    topEndRow = 11
    For r = 12 To 600
        Dim aVal As String
        aVal = Trim(CStr(Me.Cells(r, "D").Value & ""))
        If aVal = "" Or UCase(aVal) = "GRAND TOTAL" Then Exit For
        topEndRow = r
    Next r

    If Target.Row >= 12 And Target.Row <= topEndRow Then
        Dim selMon As String
        selMon = Trim(CStr(Me.Cells(Target.Row, "D").Value & ""))
        If selMon <> "" Then
            modAccounting.PopulateDiscountBreakdown selMon
        End If
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Or Target.Row < 14 Then Exit Sub
    Dim memoTxt As String
    memoTxt = Trim(CStr(Me.Cells(Target.Row, "E").Value & ""))
    If memoTxt <> "" And UCase(Left(memoTxt, 3)) = "SB-" Then
        Cancel = True
        modAutoBill.LoadBillByMemo memoTxt
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub
'''

DAILY_SALES_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error GoTo ErrHandler
    If modDailySales.gSuppressDailyEvents Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Row >= 11 And Target.Column >= 4 And Target.Column <= 15 Then
        If Trim(CStr(Me.Cells(Target.Row, "D").Value & "")) <> "" Then
            modDailySales.LoadDailyRowToForm Target.Row
        End If
    End If
    Exit Sub
ErrHandler:
    ' Non-fatal row load guard
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If modDailySales.gSuppressDailyEvents Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("E7")) Is Nothing Then
        Cancel = True
        modAutoBill.PickDateForCell Me.Range("E7")
        Exit Sub
    End If
    If Target.Row >= 11 And Target.Column >= 4 And Target.Column <= 15 Then
        If Trim$(CStr(Me.Cells(Target.Row, "D").Value & "")) <> "" Then
            Cancel = True
            modDailySales.OpenDailySaleEntryPopup Target.Row
        End If
    End If
    Exit Sub
ErrHandler:
    ' Non-fatal dblclick guard
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If modDailySales.gSuppressDailyEvents Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("F7")) Is Nothing Then
        modDailySales.SyncDailyVehicleDropdown
    End If
    If Not Intersect(Target, Me.Range("I7")) Is Nothing Then
        modDailySales.SyncDailyProductRate
    End If
    Exit Sub
ErrHandler:
    ' Non-fatal daily change guard
End Sub
'''

FRM_MONTHLY_GEN_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")

    Me.cboCust.Clear
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            Dim cId As String, cNm As String
            cId = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
            cNm = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
            If cId <> "" And cNm <> "" Then
                Me.cboCust.AddItem cId & " - " & cNm
            End If
        Next r
    End If

    Dim y As Long
    Me.cboYear.Clear
    For y = 2025 To 2045
        Me.cboYear.AddItem CStr(y)
    Next y

    Dim mArr As Variant, m As Variant
    mArr = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
    Me.cboMonth.Clear
    For Each m In mArr
        Me.cboMonth.AddItem CStr(m)
    Next m

    Dim wsDaily As Worksheet
    Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
    Dim defCid As String, defYr As String, defMo As String
    defCid = Trim(CStr(wsDaily.Range("G8").Value & ""))
    If defCid = "" Then defCid = Trim(CStr(ThisWorkbook.Worksheets("03_Credit_Memo").Range("M11").Value & ""))
    defYr = Trim(CStr(wsDaily.Range("I8").Value & ""))
    If defYr = "" Then defYr = CStr(Year(Date))
    defMo = Trim(CStr(wsDaily.Range("K8").Value & ""))
    If IsNumeric(defMo) And Val(defMo) >= 1 And Val(defMo) <= 12 Then
        defMo = Format(DateSerial(2026, CLng(Val(defMo)), 1), "mmmm")
    End If
    If defMo = "" Then defMo = Format(Date, "mmmm")

    Me.cboYear.Value = defYr
    Me.cboMonth.Value = defMo
    Me.chkPendingOnly.Value = True

    If defCid <> "" Then
        Dim i As Long
        For i = 0 To Me.cboCust.ListCount - 1
            If Left(Me.cboCust.List(i), Len(defCid) + 3) = defCid & " - " Then
                Me.cboCust.ListIndex = i
                Exit For
            End If
        Next i
    End If
    Exit Sub
ErrHandler:
    ' Non-fatal init guard
End Sub

Private Sub btnGenRun_Click()
    On Error GoTo ErrHandler
    Dim pick As String, cidStr As String
    pick = Trim(CStr(Me.cboCust.Value & ""))
    If pick = "" Then
        MsgBox "Please select a Customer.", vbExclamation, "Validation"
        Me.cboCust.SetFocus
        Exit Sub
    End If
    If InStr(pick, " - ") > 0 Then
        cidStr = Trim(Left(pick, InStr(pick, " - ") - 1))
    Else
        cidStr = pick
    End If
    If Not IsNumeric(cidStr) Then
        MsgBox "Please select a valid Customer ID.", vbExclamation, "Validation"
        Exit Sub
    End If

    Dim yrStr As String, moStr As String
    yrStr = Trim(CStr(Me.cboYear.Value & ""))
    moStr = Trim(CStr(Me.cboMonth.Value & ""))
    If yrStr = "" Or moStr = "" Then
        MsgBox "Please select both Year and Month.", vbExclamation, "Validation"
        Exit Sub
    End If

    Dim pendFlag As Boolean
    pendFlag = CBool(Me.chkPendingOnly.Value)
    Unload Me
    modDailySales.GenerateMonthlyBillFromDailyLog CLng(Val(cidStr)), moStr & " " & yrStr, pendFlag
    Exit Sub
ErrHandler:
    MsgBox "Error generating bill: " & Err.Description, vbCritical, "Monthly Bill Generator"
End Sub

Private Sub btnGenCancel_Click()
    Unload Me
End Sub
'''

FRM_SELECT_OWNER_ACCOUNT_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    PopulateOwnerAccounts
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim activeAcc As String
    activeAcc = Trim(CStr(wsMemo.Range("R37").Value & ""))
    If activeAcc = "" Then activeAcc = "ACC-01"

    Dim i As Long
    For i = 0 To Me.lstOwnerAccounts.ListCount - 1
        If StrComp(Trim(CStr(Me.lstOwnerAccounts.List(i, 0))), activeAcc, vbTextCompare) = 0 Then
            Me.lstOwnerAccounts.ListIndex = i
            Exit For
        End If
    Next i
    If Me.lstOwnerAccounts.ListIndex < 0 And Me.lstOwnerAccounts.ListCount > 0 Then
        Me.lstOwnerAccounts.ListIndex = 0
    End If
    UpdateOwnerPreviewFromSelection
    Exit Sub
ErrHandler:
    ' Non-fatal init guard
End Sub

Private Sub PopulateOwnerAccounts()
    On Error GoTo ErrHandler
    Dim wsSet As Worksheet
    Set wsSet = ThisWorkbook.Worksheets("Settings")
    Dim tbl As ListObject
    Set tbl = wsSet.ListObjects("tblOwnerAccounts")
    Me.lstOwnerAccounts.Clear
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    Dim r As Long
    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim accId As String, bizName As String, addrStr As String
        Dim bankNo As String, bankBr As String
        accId = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        bizName = Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & ""))
        addrStr = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
        bankNo = Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
        bankBr = Trim(CStr(tbl.DataBodyRange.Cells(r, 7).Value & ""))

        If accId <> "" And bizName <> "" And StrComp(accId, "Account ID", vbTextCompare) <> 0 Then
            Dim idx As Long
            idx = Me.lstOwnerAccounts.ListCount
            Me.lstOwnerAccounts.AddItem accId
            Me.lstOwnerAccounts.List(idx, 1) = bizName
            Me.lstOwnerAccounts.List(idx, 2) = bankNo
            Me.lstOwnerAccounts.List(idx, 3) = bankBr
            Me.lstOwnerAccounts.List(idx, 4) = addrStr
        End If
    Next r

    Me.lblOwnerCount.Caption = CStr(Me.lstOwnerAccounts.ListCount) & " Owner Account(s)"
    Exit Sub
ErrHandler:
    Me.lblOwnerPreview.Caption = "Error loading owner accounts: " & Err.Description
End Sub

Private Sub UpdateOwnerPreviewFromSelection()
    On Error GoTo ErrHandler
    Dim idx As Long
    idx = Me.lstOwnerAccounts.ListIndex
    If idx < 0 Then
        Me.lblOwnerPreview.Caption = "Select a Business Owner Account above to inspect its full print details."
        Exit Sub
    End If

    Dim selId As String
    selId = Trim(CStr(Me.lstOwnerAccounts.List(idx, 0)))
    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("Settings").ListObjects("tblOwnerAccounts")
    Dim r As Long
    For r = 1 To tbl.DataBodyRange.Rows.Count
        If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & "")), selId, vbTextCompare) = 0 Then
            Me.lblOwnerPreview.Caption = _
                "Account ID: " & selId & "   |   Display Name: " & Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & "")) & vbCrLf & _
                "Address: " & Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & "")) & vbCrLf & _
                "Contact: " & Trim(CStr(tbl.DataBodyRange.Cells(r, 4).Value & "")) & vbCrLf & _
                "Bank A/C: " & Trim(CStr(tbl.DataBodyRange.Cells(r, 5).Value & "")) & "  (No: " & Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & "")) & " | " & Trim(CStr(tbl.DataBodyRange.Cells(r, 7).Value & "")) & " | Routing: " & Trim(CStr(tbl.DataBodyRange.Cells(r, 8).Value & "")) & ")" & vbCrLf & _
                "Issued By / Note: " & Trim(CStr(tbl.DataBodyRange.Cells(r, 9).Value & ""))
            Exit Sub
        End If
    Next r
    Exit Sub
ErrHandler:
    ' Non-fatal preview guard
End Sub

Private Sub lstOwnerAccounts_Click()
    UpdateOwnerPreviewFromSelection
End Sub

Private Sub lstOwnerAccounts_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnUseOwnerAccount_Click
End Sub

Private Sub btnUseOwnerAccount_Click()
    On Error GoTo ErrHandler
    Dim idx As Long
    idx = Me.lstOwnerAccounts.ListIndex
    If idx < 0 Then
        MsgBox "Please select a Business Owner Account from the list first.", vbExclamation, "No Account Selected"
        Exit Sub
    End If

    Dim selId As String, bizName As String
    selId = Trim(CStr(Me.lstOwnerAccounts.List(idx, 0)))
    bizName = Trim(CStr(Me.lstOwnerAccounts.List(idx, 1)))

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False

    wsMemo.Range("R37").Value = selId
    modAutoBill.RefreshMemoOwnerInspector
    Application.Calculate
    Application.EnableEvents = prevEvents

    modSecurity.LogAudit "CreditMemo", "OWNER_ACCOUNT_SELECTED", "OwnerAccount=" & selId & " | " & bizName
    Unload Me
    Exit Sub

ErrHandler:
    Application.EnableEvents = True
    MsgBox "Error applying Owner Account (" & Err.Number & "): " & Err.Description, vbCritical, "Owner Account Selector"
End Sub

Private Sub btnCloseOwnerAcc_Click()
    Unload Me
End Sub
'''

FRM_DAILY_SALE_ENTRY_VBA = r'''Option Explicit

Private mEditRow As Long
Private mSuppress As Boolean

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    mSuppress = True
    LoadProductList

    mEditRow = modDailySales.gPopupEditRow
    modDailySales.gPopupEditRow = 0
    Me.lblDailyErr.Caption = ""

    If mEditRow >= 11 Then
        Dim wsDaily As Worksheet
        Set wsDaily = ThisWorkbook.Worksheets("17_Daily_Sales_Log")
        Dim eid As String
        eid = Trim$(CStr(wsDaily.Cells(mEditRow, "D").Value & ""))
        Me.lblDailyMode.Caption = "EDIT MODE: " & eid
        Me.lblDailyMode.ForeColor = RGB(5, 150, 105)
        Me.cmdSaveEntry.Caption = "Update Daily Entry"
        Me.cmdSaveEntry.BackColor = RGB(5, 150, 105)

        If IsDate(wsDaily.Cells(mEditRow, "E").Value) Then
            Me.txtEntryDate.Text = Format(CDate(wsDaily.Cells(mEditRow, "E").Value), "dd-mmm-yyyy")
        Else
            Me.txtEntryDate.Text = Format(Date, "dd-mmm-yyyy")
        End If
        Me.txtCustomerID.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "G").Value & ""))
        Me.txtSearchName.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "H").Value & ""))
        LoadCustomerVehicles Me.txtCustomerID.Text
        Me.cboVehicleNo.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "I").Value & ""))
        Me.cboProduct.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "J").Value & ""))
        Me.txtSlipNo.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "K").Value & ""))
        Me.txtQty.Text = CStr(Val(wsDaily.Cells(mEditRow, "L").Value))
        Me.txtRate.Text = CStr(Val(wsDaily.Cells(mEditRow, "M").Value))
        FilterCustomerMatches Me.txtSearchName.Text
    Else
        mEditRow = 0
        Me.lblDailyMode.Caption = "MODE: NEW ENTRY"
        Me.lblDailyMode.ForeColor = RGB(255, 85, 7)
        Me.cmdSaveEntry.Caption = "+ Save Daily Entry"
        Me.cmdSaveEntry.BackColor = RGB(255, 85, 7)
        Me.txtEntryDate.Text = Format(Date, "dd-mmm-yyyy")
        Me.txtCustomerID.Text = ""
        Me.txtSearchName.Text = ""
        Me.cboVehicleNo.Clear
        Me.cboVehicleNo.Text = ""
        Me.cboProduct.Text = ""
        Me.txtSlipNo.Text = ""
        Me.txtQty.Text = ""
        Me.txtRate.Text = ""
        FilterCustomerMatches ""
    End If

    UpdateLiveAmount
    mSuppress = False
    Exit Sub
ErrHandler:
    mSuppress = False
    Me.lblDailyErr.Caption = "Init warning: " & Err.Description
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    If mEditRow >= 11 Then
        Me.txtQty.SetFocus
    Else
        Me.txtSearchName.SetFocus
    End If
End Sub

Private Sub LoadProductList()
    On Error Resume Next
    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("09_Product_Master").ListObjects("tblProducts")
    Me.cboProduct.Clear
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    Dim r As Long
    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim pn As String, st As String
        pn = Trim$(CStr(tbl.DataBodyRange.Cells(r, 2).Value & ""))
        st = Trim$(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
        If pn <> "" And StrComp(st, "Inactive", vbTextCompare) <> 0 Then
            Me.cboProduct.AddItem pn
        End If
    Next r
End Sub

Private Sub LoadCustomerVehicles(ByVal cidStr As String)
    On Error Resume Next
    Me.cboVehicleNo.Clear
    Dim cClean As String
    cClean = Trim$(cidStr)
    If cClean = "" Then Exit Sub

    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("10_Vehicle_Master").ListObjects("tblVehicles")
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    Dim r As Long
    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim rowCid As String, vehNo As String, st As String
        rowCid = Trim$(CStr(tbl.DataBodyRange.Cells(r, 2).Value & ""))
        vehNo = Trim$(CStr(tbl.DataBodyRange.Cells(r, 4).Value & ""))
        st = Trim$(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
        If StrComp(rowCid, cClean, vbTextCompare) = 0 And vehNo <> "" And StrComp(st, "Inactive", vbTextCompare) <> 0 Then
            Me.cboVehicleNo.AddItem vehNo
        End If
    Next r
End Sub

Private Sub FilterCustomerMatches(ByVal queryTxt As String)
    On Error GoTo ErrHandler
    Me.lstCustomerMatches.Clear
    Dim matches As Variant
    matches = modDailySales.SearchCustomersForDailyPopup(queryTxt)
    If IsEmpty(matches) Then
        Me.lblMatchCount.Caption = "0 matches"
        Me.lblMatchCount.ForeColor = RGB(220, 38, 38)
        Exit Sub
    End If

    Dim i As Long, ub As Long
    ub = UBound(matches, 1)
    For i = 0 To ub
        Me.lstCustomerMatches.AddItem CStr(matches(i, 0))
        Me.lstCustomerMatches.List(i, 1) = CStr(matches(i, 1))
        Me.lstCustomerMatches.List(i, 2) = CStr(matches(i, 2))
    Next i
    Me.lblMatchCount.Caption = CStr(ub + 1) & " match(es)"
    Me.lblMatchCount.ForeColor = RGB(5, 150, 105)
    Exit Sub
ErrHandler:
    Me.lblMatchCount.Caption = "Search error"
End Sub

Private Sub txtSearchName_Change()
    If mSuppress Then Exit Sub
    FilterCustomerMatches Me.txtSearchName.Text
End Sub

Private Sub ApplySelectedCustomerFromList()
    On Error Resume Next
    Dim idx As Long
    idx = Me.lstCustomerMatches.ListIndex
    If idx < 0 Then Exit Sub

    mSuppress = True
    Me.txtCustomerID.Text = Trim$(CStr(Me.lstCustomerMatches.List(idx, 0)))
    Me.txtSearchName.Text = Trim$(CStr(Me.lstCustomerMatches.List(idx, 1)))
    mSuppress = False

    LoadCustomerVehicles Me.txtCustomerID.Text
    Me.lblDailyErr.Caption = ""
End Sub

Private Sub lstCustomerMatches_Click()
    ApplySelectedCustomerFromList
End Sub

Private Sub lstCustomerMatches_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    ApplySelectedCustomerFromList
    On Error Resume Next
    Me.cboVehicleNo.SetFocus
End Sub

Private Sub txtCustomerID_AfterUpdate()
    On Error Resume Next
    If mSuppress Then Exit Sub
    Dim cidClean As String
    cidClean = Trim$(Me.txtCustomerID.Text)
    If cidClean = "" Then Exit Sub

    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("08_Customer_Master").ListObjects("tblCustomers")
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim$(CStr(tbl.DataBodyRange.Cells(r, 1).Value & "")), cidClean, vbTextCompare) = 0 Then
                mSuppress = True
                Me.txtSearchName.Text = Trim$(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
                mSuppress = False
                Exit For
            End If
        Next r
    End If
    LoadCustomerVehicles cidClean
End Sub

Private Sub cboProduct_Change()
    On Error Resume Next
    If mSuppress Then Exit Sub
    Dim pn As String
    pn = Trim$(Me.cboProduct.Text)
    If pn = "" Then Exit Sub

    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("09_Product_Master").ListObjects("tblProducts")
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim$(CStr(tbl.DataBodyRange.Cells(r, 2).Value & "")), pn, vbTextCompare) = 0 Then
                Me.txtRate.Text = CStr(Val(tbl.DataBodyRange.Cells(r, 5).Value))
                UpdateLiveAmount
                Exit For
            End If
        Next r
    End If
End Sub

Private Sub txtQty_Change()
    UpdateLiveAmount
End Sub

Private Sub txtRate_Change()
    UpdateLiveAmount
End Sub

Private Sub UpdateLiveAmount()
    On Error Resume Next
    Dim qv As Double, rv As Double
    qv = Val(Me.txtQty.Text)
    rv = Val(Me.txtRate.Text)
    Me.lblAmount.Caption = "Amount Preview: " & Format(Round(qv * rv, 2), "#,##0.00")
End Sub

Private Sub btnDailyDatePick_Click()
    On Error Resume Next
    Dim initDt As Variant, res As Variant
    If IsDate(Me.txtEntryDate.Text) Then initDt = CDate(Me.txtEntryDate.Text) Else initDt = Date
    res = modAutoBill.PickDateValue(initDt)
    If Not IsEmpty(res) And IsDate(res) Then
        Me.txtEntryDate.Text = Format(CDate(res), "dd-mmm-yyyy")
    End If
End Sub

Private Sub cmdSaveEntry_Click()
    On Error GoTo ErrHandler
    Me.lblDailyErr.Caption = ""
    Dim qv As Double, rv As Double
    If Not IsNumeric(Me.txtQty.Text) Or Trim$(Me.txtQty.Text) = "" Then
        Me.lblDailyErr.Caption = "Please enter a numeric Quantity (> 0)."
        Me.txtQty.SetFocus
        Exit Sub
    End If
    qv = CDbl(Me.txtQty.Text)
    If Not IsNumeric(Me.txtRate.Text) Or Trim$(Me.txtRate.Text) = "" Then
        Me.lblDailyErr.Caption = "Please enter a valid numeric Unit Rate (>= 0)."
        Me.txtRate.SetFocus
        Exit Sub
    End If
    rv = CDbl(Me.txtRate.Text)

    Dim savedId As String, errMsg As String
    If Not modDailySales.SaveDailySaleFromPopup(mEditRow, Me.txtEntryDate.Text, Me.txtCustomerID.Text, _
            Me.cboVehicleNo.Text, Me.cboProduct.Text, Me.txtSlipNo.Text, qv, rv, savedId, errMsg) Then
        Me.lblDailyErr.Caption = errMsg
        Exit Sub
    End If

    If mEditRow >= 11 Then
        MsgBox "Daily entry '" & savedId & "' modified successfully!", vbInformation, "Daily Entry Updated"
        Unload Me
    Else
        If MsgBox("Saved Daily Entry '" & savedId & "' (Amount: " & Format(Round(qv * rv, 2), "#,##0.00") & ")!" & vbCrLf & vbCrLf & _
                  "Do you want to add another entry?", vbYesNo + vbQuestion, "Daily Entry Saved") = vbYes Then
            mSuppress = True
            Me.cboProduct.Text = ""
            Me.txtSlipNo.Text = ""
            Me.txtQty.Text = ""
            Me.txtRate.Text = ""
            UpdateLiveAmount
            mSuppress = False
            Me.cboProduct.SetFocus
        Else
            Unload Me
        End If
    End If
    Exit Sub
ErrHandler:
    mSuppress = False
    Me.lblDailyErr.Caption = "Save error: " & Err.Description
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
'''

FRM_ADD_USER_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.lblAddErr.Caption = ""
    With Me.cboRole
        .Clear
        .AddItem "Admin"
        .AddItem "Manager"
        .AddItem "Jr. Manager"
        .AddItem "Operator"
        .AddItem "Cashier"
        .AddItem "Viewer"
        .Value = "Cashier"
    End With
    Me.txtInitPass.PasswordChar = "*"
    Me.txtNewUserID.SetFocus
End Sub

Private Sub btnAddSave_Click()
    On Error GoTo ErrHandler
    Dim uid As String, fn As String, rl As String, pwd As String
    uid = Trim(Me.txtNewUserID.Text)
    fn = Trim(Me.txtFullName.Text)
    rl = Trim(CStr(Me.cboRole.Value & ""))
    pwd = Me.txtInitPass.Text

    If uid = "" Or fn = "" Or rl = "" Or pwd = "" Then
        Me.lblAddErr.Caption = "All fields are required."
        Exit Sub
    End If
    If InStr(uid, " ") > 0 Then
        Me.lblAddErr.Caption = "User ID cannot contain spaces."
        Me.txtNewUserID.SetFocus
        Exit Sub
    End If
    If Len(pwd) < 4 Then
        Me.lblAddErr.Caption = "Initial password must be at least 4 characters."
        Me.txtInitPass.SetFocus
        Exit Sub
    End If

    Dim wsUsers As Worksheet
    Set wsUsers = ThisWorkbook.Worksheets("14_User_Admin")
    Dim tblU As ListObject, tblA As ListObject
    Set tblU = wsUsers.ListObjects("tblUsers")
    Set tblA = wsUsers.ListObjects("tblAccessMatrix")

    If Not tblU.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tblU.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tblU.DataBodyRange.Cells(r, 1).Value & "")), uid, vbTextCompare) = 0 Then
                Me.lblAddErr.Caption = "User ID '" & uid & "' already exists."
                Me.txtNewUserID.SetFocus
                Exit Sub
            End If
        Next r
    End If

    Dim wasProt As Boolean
    wasProt = wsUsers.ProtectContents
    If wasProt Then wsUsers.Unprotect modSecurity.SHEET_PASS()

    Dim lrU As ListRow
    Set lrU = tblU.ListRows.Add
    lrU.Range.Cells(1, 1).Value = uid
    lrU.Range.Cells(1, 2).Value = fn
    lrU.Range.Cells(1, 3).Value = rl
    lrU.Range.Cells(1, 4).Value = modSecurity.EncodePass(pwd)
    lrU.Range.Cells(1, 5).Value = "Active"
    lrU.Range.Cells(1, 6).Value = ""
    lrU.Range.Cells(1, 1).Locked = True
    lrU.Range.Cells(1, 2).Locked = False
    lrU.Range.Cells(1, 3).Locked = False
    lrU.Range.Cells(1, 4).Locked = True
    lrU.Range.Cells(1, 4).FormulaHidden = True
    lrU.Range.Cells(1, 5).Locked = False
    lrU.Range.Cells(1, 6).Locked = True

    Dim lrA As ListRow
    Set lrA = tblA.ListRows.Add
    lrA.Range.Cells(1, 1).Value = uid
    lrA.Range.Cells(1, 1).Locked = True

    Dim perms As Variant
    perms = modSecurity.DefaultPermsForRole(rl)

    Dim idx As Long
    For idx = 0 To 9
        lrA.Range.Cells(1, idx + 2).Value = perms(idx)
        lrA.Range.Cells(1, idx + 2).Locked = False
        lrA.Range.Cells(1, idx + 2).Interior.Color = RGB(254, 249, 195)
    Next idx

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If

    modSecurity.LogAudit "UserAdmin", "USER_ADDED", "Added user '" & uid & "' with role " & rl
    modBackupVersion.SafeAutoSaveWorkbook
    MsgBox "User '" & uid & "' (" & rl & ") created and permissions assigned!", vbInformation, "User Created"
    Unload Me
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsUsers Is Nothing And wasProt And Not wsUsers.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsUsers
    End If
    Me.lblAddErr.Caption = "Error: " & Err.Description
End Sub

Private Sub btnAddCancel_Click()
    Unload Me
End Sub
'''

EXPLORER_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("D11:D22")) Is Nothing Then
        Dim monthName As String
        Dim yrStr As String
        Dim fullMonth As String
        monthName = Trim(CStr(Target.Value & ""))
        yrStr = Trim(CStr(Me.Range("E7").Value & ""))
        If yrStr = "" Then yrStr = CStr(Year(Date))
        If monthName <> "" Then
            If InStr(monthName, " ") > 0 Then
                fullMonth = monthName
            Else
                fullMonth = monthName & " " & yrStr
            End If
            If CStr(Me.Range("F7").Value & "") <> fullMonth Then
                Application.EnableEvents = False
                Me.Range("F7").NumberFormat = "@"
                Me.Range("F7").Value = fullMonth
                Application.EnableEvents = True
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("E7")) Is Nothing Then
        Dim yrStr As String
        Dim curVal As String
        Dim curMonth As String
        Dim spPos As Long
        yrStr = Trim(CStr(Me.Range("E7").Value & ""))
        If yrStr <> "" Then
            curVal = Trim(CStr(Me.Range("F7").Value & ""))
            spPos = InStr(curVal, " ")
            If spPos > 1 Then
                curMonth = Left(curVal, spPos - 1)
            ElseIf curVal <> "" Then
                curMonth = curVal
            Else
                curMonth = "July"
            End If
            Application.EnableEvents = False
            Me.Range("F7").NumberFormat = "@"
            Me.Range("F7").Value = curMonth & " " & yrStr
            Application.EnableEvents = True
        End If
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("I11:I45")) Is Nothing Then
        Cancel = True
        Dim memoNo As String
        memoNo = Trim(CStr(Target.Value & ""))
        If memoNo <> "" Then
            modAutoBill.LoadBillByMemo memoNo
        Else
            MsgBox "No bill in this row. Double-click a row with a Memo No. in column F.", vbInformation, "Bill Explorer"
        End If
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error opening bill: " & Err.Description, vbExclamation, "Bill Explorer"
End Sub
'''

MEMO_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Not modAutoBill.gIsLoadingBill Then
        If Not Intersect(Target, Me.Range("M11,E20:P34")) Is Nothing Then
            Application.EnableEvents = False
            Me.Range("R7").MergeArea.ClearContents
            Application.EnableEvents = True
        End If
    End If
    If Not Intersect(Target, Me.Range("E20:E34")) Is Nothing Then
        Application.EnableEvents = False
        modAutoBill.RefreshMemoItemBorders
        Application.EnableEvents = True
    End If
    If Not Intersect(Target, Me.Range("M11")) Is Nothing Then
        Application.EnableEvents = False
        modAutoBill.SyncMemoVehicleDropdown
        If Not modAutoBill.gIsLoadingBill Then
            modAutoBill.SyncCustomerTaxRates
        End If
        Application.Calculate
        modAutoBill.AdjustMemoWrapRowHeights Me
        Application.EnableEvents = True
    End If
    If Not Intersect(Target, Me.Range("M15")) Is Nothing Then
        Application.EnableEvents = False
        Application.Calculate
        modAutoBill.AdjustMemoWrapRowHeights Me
        Application.EnableEvents = True
    End If
    If Not Intersect(Target, Me.Range("R37")) Is Nothing Then
        Application.EnableEvents = False
        If Trim(CStr(Me.Range("R37").Value & "")) = "" Then
            Me.Range("R37").Value = "ACC-01"
        End If
        modAutoBill.RefreshMemoOwnerInspector
        Application.Calculate
        modSecurity.LogAudit "CreditMemo", "OWNER_ACCOUNT_SELECTED", "OwnerAccount=" & Trim(CStr(Me.Range("R37").Value & ""))
        Application.EnableEvents = True
    End If
    If Not Intersect(Target, Me.Range("R43:S43")) Is Nothing Then
        Application.EnableEvents = False
        If Trim(CStr(Me.Range("R43").Value & "")) = "" Then
            Me.Range("R43").Value = 0#
        ElseIf IsNumeric(Me.Range("R43").Value) Then
            If CDbl(Me.Range("R43").Value) < 0# Then Me.Range("R43").Value = 0#
        End If
        Application.Calculate
        modAutoBill.SyncMemoDiscountRowVisibility Me
        Application.EnableEvents = True
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 And Target.MergeArea.Address <> Me.Range("M15").MergeArea.Address Then Exit Sub
    If Not Intersect(Target, Me.Range("M15").MergeArea) Is Nothing Then
        Application.EnableEvents = False
        modAutoBill.SyncMemoVehicleDropdown
        Application.EnableEvents = True
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Target.Row >= 20 And Target.Row <= 34 And Target.Column >= 4 And Target.Column <= 14 And Target.Rows.Count = 1 Then
        If Trim(CStr(Me.Cells(Target.Row, "E").Value & "")) <> "" Then
            Cancel = True
            modAutoBill.OpenMemoItemEditorAtRow Target.Row
            Exit Sub
        End If
    End If
    If Target.CountLarge > 1 And Target.MergeArea.Address <> Me.Range("M13").MergeArea.Address And Target.MergeArea.Address <> Me.Range("M11").MergeArea.Address Then Exit Sub
    If Not Intersect(Target, Me.Range("M13").MergeArea) Is Nothing Then
        Cancel = True
        modAutoBill.PickMemoBillDate
        Exit Sub
    End If
    If Not Intersect(Target, Me.Range("M11").MergeArea) Is Nothing Then
        Cancel = True
        modAutoBill.OpenMemoCustomerSearch
        Exit Sub
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub
'''

TOPSHEET_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Not Intersect(Target, Me.Range("E8,L8,N8")) Is Nothing Then
        Application.EnableEvents = False
        modAutoBill.GenerateDynamicTopsheet
        Application.EnableEvents = True
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub
'''

FRM_ITEM_ENTRY_VBA = r'''Option Explicit

Private mUpdating As Boolean

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")

    Dim r As Long
    Dim prodName As String
    Dim statusTxt As String

    mUpdating = True
    Me.cboProduct.Clear
    Dim lastPRow As Long
    lastPRow = wsProd.Cells(wsProd.Rows.Count, "E").End(xlUp).Row
    If lastPRow < 12 Then lastPRow = 12
    For r = 12 To lastPRow
        prodName = Trim(CStr(wsProd.Cells(r, "E").Value & ""))
        statusTxt = LCase(Trim(CStr(wsProd.Cells(r, "I").Value & "")))
        If prodName <> "" And statusTxt <> "inactive" Then
            Me.cboProduct.AddItem prodName
        End If
    Next r
    Me.lblStatus.ForeColor = RGB(100, 116, 139)
    Me.lblStatus.Caption = "Enter Product Code or select Product Name."
    mUpdating = False
    Exit Sub

ErrHandler:
    mUpdating = False
End Sub

Private Sub txtCode_Change()
    SyncByCode False
End Sub

Private Sub txtCode_AfterUpdate()
    SyncByCode True
End Sub

Private Sub SyncByCode(ByVal warnMissing As Boolean)
    On Error GoTo ErrHandler
    If mUpdating Then Exit Sub

    Dim codeTxt As String
    codeTxt = Trim(Me.txtCode.Text)
    If codeTxt = "" Then Exit Sub

    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")

    Dim r As Long, lastPRow As Long
    lastPRow = wsProd.Cells(wsProd.Rows.Count, "E").End(xlUp).Row
    If lastPRow < 12 Then lastPRow = 12
    Dim rowCode As String, statusTxt As String
    Dim found As Boolean
    found = False

    For r = 12 To lastPRow
        rowCode = Trim(CStr(wsProd.Cells(r, "D").Value & ""))
        If rowCode <> "" And StrComp(rowCode, codeTxt, vbTextCompare) = 0 Then
            statusTxt = LCase(Trim(CStr(wsProd.Cells(r, "I").Value & "")))
            If statusTxt = "inactive" Then
                Me.lblStatus.ForeColor = RGB(220, 38, 38)
                Me.lblStatus.Caption = "Product '" & Trim(CStr(wsProd.Cells(r, "E").Value & "")) & "' is INACTIVE."
                found = True
                Exit For
            End If
            mUpdating = True
            Me.cboProduct.Value = Trim(CStr(wsProd.Cells(r, "E").Value & ""))
            Me.txtPrice.Text = CStr(wsProd.Cells(r, "H").Value)
            Me.lblStatus.ForeColor = RGB(5, 150, 105)
            Me.lblStatus.Caption = "Selected: " & Me.cboProduct.Value
            mUpdating = False
            found = True
            Exit For
        End If
    Next r

    If Not found And warnMissing Then
        Me.lblStatus.ForeColor = RGB(234, 88, 12)
        Me.lblStatus.Caption = "Product Code '" & codeTxt & "' not found."
    End If
    Exit Sub

ErrHandler:
    mUpdating = False
End Sub

Private Sub cboProduct_Change()
    On Error GoTo ErrHandler
    If mUpdating Then Exit Sub

    Dim pName As String
    pName = Trim(Me.cboProduct.Text)
    If pName = "" Then Exit Sub

    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")

    Dim r As Long, lastPRow As Long
    lastPRow = wsProd.Cells(wsProd.Rows.Count, "E").End(xlUp).Row
    If lastPRow < 12 Then lastPRow = 12
    For r = 12 To lastPRow
        If StrComp(Trim(CStr(wsProd.Cells(r, "E").Value & "")), pName, vbTextCompare) = 0 Then
            If LCase(Trim(CStr(wsProd.Cells(r, "I").Value & ""))) = "inactive" Then
                Me.lblStatus.ForeColor = RGB(220, 38, 38)
                Me.lblStatus.Caption = "Product '" & pName & "' is INACTIVE."
                Exit Sub
            End If
            mUpdating = True
            Me.txtCode.Text = Trim(CStr(wsProd.Cells(r, "D").Value & ""))
            Me.txtPrice.Text = CStr(wsProd.Cells(r, "H").Value)
            Me.lblStatus.ForeColor = RGB(5, 150, 105)
            Me.lblStatus.Caption = "Code " & Me.txtCode.Text & " | Std Rate: " & Format(Val(Me.txtPrice.Text), "#,##0.00")
            mUpdating = False
            Exit For
        End If
    Next r
    Exit Sub

ErrHandler:
    mUpdating = False
End Sub

Private Sub btnAdd_Click()
    On Error GoTo ErrHandler

    Dim prodName As String
    Dim codeTxt As String
    Dim descTxt As String
    Dim qtyVal As Double
    Dim priceVal As Double

    prodName = Trim(Me.cboProduct.Text)
    codeTxt = Trim(Me.txtCode.Text)
    descTxt = Trim(Me.txtDesc.Text)

    If prodName = "" Then
        MsgBox "Please enter a valid Product Code or select a Product Name.", vbExclamation, "Product Required"
        Me.txtCode.SetFocus
        Exit Sub
    End If

    If Not IsNumeric(Me.txtQty.Text) Or Trim(Me.txtQty.Text) = "" Then
        MsgBox "Please enter a valid numeric Quantity (> 0).", vbExclamation, "Quantity Required"
        Me.txtQty.SetFocus
        Exit Sub
    End If
    qtyVal = CDbl(Me.txtQty.Text)
    If qtyVal <= 0 Then
        MsgBox "Quantity must be greater than 0.", vbExclamation, "Invalid Quantity"
        Me.txtQty.SetFocus
        Exit Sub
    End If

    If Not IsNumeric(Me.txtPrice.Text) Or Trim(Me.txtPrice.Text) = "" Then
        MsgBox "Please enter a valid numeric Unit Price (>= 0).", vbExclamation, "Unit Price Required"
        Me.txtPrice.SetFocus
        Exit Sub
    End If
    priceVal = CDbl(Me.txtPrice.Text)
    If priceVal < 0 Then
        MsgBox "Unit Price cannot be negative.", vbExclamation, "Invalid Price"
        Me.txtPrice.SetFocus
        Exit Sub
    End If

    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False

    Dim r As Long
    Dim matchRow As Long
    Dim emptyRow As Long
    Dim rowProd As String
    Dim rowCode As String
    Dim newQty As Double
    Dim masterPrice As Double

    matchRow = 0
    emptyRow = 0

    For r = 20 To 34
        rowProd = Trim(CStr(wsMemo.Cells(r, "E").Value & ""))
        rowCode = Trim(CStr(wsMemo.Cells(r, "D").Value & ""))
        If rowProd <> "" Then
            If StrComp(rowProd, prodName, vbTextCompare) = 0 Or _
               (codeTxt <> "" And rowCode <> "" And StrComp(rowCode, codeTxt, vbTextCompare) = 0) Then
                matchRow = r
                Exit For
            End If
        ElseIf emptyRow = 0 Then
            emptyRow = r
        End If
    Next r

    If matchRow > 0 Then
        newQty = Val(wsMemo.Cells(matchRow, "K").Value) + qtyVal
        wsMemo.Cells(matchRow, "K").Value = newQty
        If descTxt <> "" Then
            wsMemo.Cells(matchRow, "H").Value = descTxt
        End If
        wsMemo.Range("Q" & matchRow).Calculate
        masterPrice = Val(wsMemo.Range("Q" & matchRow).Value)
        If Abs(priceVal - masterPrice) > 0.0001 Then
            wsMemo.Cells(matchRow, "P").Value = priceVal
        Else
            wsMemo.Cells(matchRow, "P").ClearContents
        End If
        Me.lblStatus.ForeColor = RGB(234, 88, 12)
        Me.lblStatus.Caption = "Updated: " & prodName & " (Total Qty: " & Format(newQty, "#,##0.00") & ")"
    Else
        If emptyRow = 0 Then
            Application.EnableEvents = prevEvents
            MsgBox "Maximum 15 unique products per Credit Memo reached.", vbExclamation, "Item Limit"
            Exit Sub
        End If
        wsMemo.Cells(emptyRow, "E").Value = prodName
        wsMemo.Cells(emptyRow, "H").Value = descTxt
        wsMemo.Cells(emptyRow, "K").Value = qtyVal
        wsMemo.Range("Q" & emptyRow).Calculate
        masterPrice = Val(wsMemo.Range("Q" & emptyRow).Value)
        If Abs(priceVal - masterPrice) > 0.0001 Then
            wsMemo.Cells(emptyRow, "P").Value = priceVal
        Else
            wsMemo.Cells(emptyRow, "P").ClearContents
        End If
        Me.lblStatus.ForeColor = RGB(5, 150, 105)
        Me.lblStatus.Caption = "Added: " & prodName & " (Qty: " & Format(qtyVal, "#,##0.00") & ")"
    End If

    wsMemo.Range("R7").MergeArea.ClearContents
    modAutoBill.RefreshMemoItemBorders
    Application.Calculate
    Application.EnableEvents = prevEvents

    mUpdating = True
    Me.txtCode.Text = ""
    Me.cboProduct.Value = ""
    Me.txtDesc.Text = ""
    Me.txtQty.Text = ""
    Me.txtPrice.Text = ""
    mUpdating = False
    Me.txtCode.SetFocus
    Exit Sub

ErrHandler:
    Application.EnableEvents = prevEvents
    mUpdating = False
    MsgBox "Error adding item (" & Err.Number & "): " & Err.Description, vbCritical, "Item Entry Error"
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
'''

FRM_MEMO_ITEM_EDIT_VBA = r'''Option Explicit

Private mTargetRow As Long
Private mSuppress As Boolean
Private mCatCodes() As String
Private mCatNames() As String
Private mCatRates() As Double
Private mCatCount As Long

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    mSuppress = True
    LoadProductCatalog
    FilterProductList ""

    mTargetRow = modAutoBill.gMemoEditTargetRow
    modAutoBill.gMemoEditTargetRow = 0
    If mTargetRow < 20 Or mTargetRow > 34 Then
        Dim wsMemo As Worksheet
        Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
        Dim k As Long
        mTargetRow = 20
        For k = 20 To 34
            If Trim(CStr(wsMemo.Cells(k, "E").Value & "")) = "" Then
                mTargetRow = k
                Exit For
            End If
        Next k
    End If

    LoadCurrentRowIntoForm
    mSuppress = False
    Exit Sub
ErrHandler:
    mSuppress = False
    Me.lblEditStatus.ForeColor = RGB(220, 38, 38)
    Me.lblEditStatus.Caption = "Init error: " & Err.Description
End Sub

Private Sub LoadProductCatalog()
    Dim wsProd As Worksheet
    Set wsProd = ThisWorkbook.Worksheets("09_Product_Master")
    Dim tbl As ListObject
    Set tbl = wsProd.ListObjects("tblProducts")

    mCatCount = 0
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    Dim r As Long, nm As String, cd As String, st As String, rt As Double
    For r = 1 To tbl.DataBodyRange.Rows.Count
        cd = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        nm = Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & ""))
        rt = Val(tbl.DataBodyRange.Cells(r, 5).Value)
        st = LCase(Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & "")))
        If nm <> "" And st <> "inactive" Then
            mCatCount = mCatCount + 1
            ReDim Preserve mCatCodes(1 To mCatCount)
            ReDim Preserve mCatNames(1 To mCatCount)
            ReDim Preserve mCatRates(1 To mCatCount)
            mCatCodes(mCatCount) = cd
            mCatNames(mCatCount) = nm
            mCatRates(mCatCount) = rt
        End If
    Next r
End Sub

Private Sub FilterProductList(ByVal qText As String)
    On Error GoTo ErrHandler
    Dim q As String
    q = LCase(Trim(qText))
    Me.lstProducts.Clear
    If mCatCount = 0 Then Exit Sub

    Dim i As Long, idx As Long
    ' Pass 1: Prefix match on Product Name or Code
    For i = 1 To mCatCount
        If q = "" Or Left(LCase(mCatNames(i)), Len(q)) = q Or Left(LCase(mCatCodes(i)), Len(q)) = q Then
            idx = Me.lstProducts.ListCount
            Me.lstProducts.AddItem mCatCodes(i)
            Me.lstProducts.List(idx, 1) = mCatNames(i)
            Me.lstProducts.List(idx, 2) = Format(mCatRates(i), "#,##0.00")
        End If
    Next i
    ' Pass 2: Substring match
    If q <> "" Then
        For i = 1 To mCatCount
            If Not (Left(LCase(mCatNames(i)), Len(q)) = q Or Left(LCase(mCatCodes(i)), Len(q)) = q) Then
                If InStr(1, LCase(mCatNames(i)), q, vbBinaryCompare) > 0 Or InStr(1, LCase(mCatCodes(i)), q, vbBinaryCompare) > 0 Then
                    idx = Me.lstProducts.ListCount
                    Me.lstProducts.AddItem mCatCodes(i)
                    Me.lstProducts.List(idx, 1) = mCatNames(i)
                    Me.lstProducts.List(idx, 2) = Format(mCatRates(i), "#,##0.00")
                End If
            End If
        Next i
    End If
    Exit Sub
ErrHandler:
End Sub

Private Sub LoadCurrentRowIntoForm()
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim curProd As String, curCode As String, curDesc As String, curQty As Double, curRate As Double
    curProd = Trim(CStr(wsMemo.Cells(mTargetRow, "E").Value & ""))
    curCode = Trim(CStr(wsMemo.Cells(mTargetRow, "D").Value & ""))
    curDesc = Trim(CStr(wsMemo.Cells(mTargetRow, "H").Value & ""))
    curQty = Val(wsMemo.Cells(mTargetRow, "K").Value)
    If Trim(CStr(wsMemo.Cells(mTargetRow, "P").Value & "")) <> "" Then
        curRate = Val(wsMemo.Cells(mTargetRow, "P").Value)
    Else
        wsMemo.Range("Q" & mTargetRow).Calculate
        curRate = Val(wsMemo.Range("Q" & mTargetRow).Value)
    End If

    mSuppress = True
    Me.txtCode.Text = curCode
    Me.txtProdName.Text = curProd
    Me.txtDesc.Text = curDesc
    If curProd <> "" Then
        Me.txtQty.Text = CStr(curQty)
        Me.txtRate.Text = CStr(curRate)
        Me.lblRowBadge.Caption = "Line #" & CStr(mTargetRow - 19) & " (Sheet Row " & CStr(mTargetRow) & ")  •  Mode: EDIT EXISTING"
        Me.btnUpdateLine.Caption = "Update Line"
        Me.lblEditStatus.ForeColor = RGB(51, 65, 85)
        Me.lblEditStatus.Caption = "Loaded existing line. Edit fields or pick another product above."
        Dim i As Long
        For i = 0 To Me.lstProducts.ListCount - 1
            If StrComp(Trim(CStr(Me.lstProducts.List(i, 1))), curProd, vbTextCompare) = 0 Then
                Me.lstProducts.ListIndex = i
                Exit For
            End If
        Next i
    Else
        Me.txtQty.Text = ""
        Me.txtRate.Text = ""
        Me.lblRowBadge.Caption = "Line #" & CStr(mTargetRow - 19) & " (Sheet Row " & CStr(mTargetRow) & ")  •  Mode: ADD NEW LINE"
        Me.btnUpdateLine.Caption = "Save New Line"
        Me.lblEditStatus.ForeColor = RGB(5, 150, 105)
        Me.lblEditStatus.Caption = "Empty slot selected. Filter/pick a product and enter Qty."
        Me.lstProducts.ListIndex = -1
    End If
    mSuppress = False
    UpdateAmountPreview
End Sub

Private Sub UpdateAmountPreview()
    Dim qVal As Double, rVal As Double
    qVal = Val(Me.txtQty.Text)
    rVal = Val(Me.txtRate.Text)
    Me.lblAmtPreview.Caption = Format(WorksheetFunction.Round(qVal * rVal, 2), "#,##0.00")
End Sub

Private Sub txtSearch_Change()
    If mSuppress Then Exit Sub
    FilterProductList Me.txtSearch.Text
End Sub

Private Sub txtCode_AfterUpdate()
    If mSuppress Then Exit Sub
    Dim codeTxt As String, i As Long
    codeTxt = Trim(Me.txtCode.Text)
    If codeTxt = "" Then Exit Sub
    For i = 1 To mCatCount
        If StrComp(mCatCodes(i), codeTxt, vbTextCompare) = 0 Then
            mSuppress = True
            Me.txtProdName.Text = mCatNames(i)
            Me.txtRate.Text = CStr(mCatRates(i))
            mSuppress = False
            UpdateAmountPreview
            Me.lblEditStatus.ForeColor = RGB(5, 150, 105)
            Me.lblEditStatus.Caption = "Matched Code " & mCatCodes(i) & ": " & mCatNames(i)
            Exit Sub
        End If
    Next i
    Me.lblEditStatus.ForeColor = RGB(234, 88, 12)
    Me.lblEditStatus.Caption = "Code '" & codeTxt & "' not found in Product Master."
End Sub

Private Sub lstProducts_Click()
    On Error GoTo ErrHandler
    If mSuppress Then Exit Sub
    Dim idx As Long
    idx = Me.lstProducts.ListIndex
    If idx < 0 Then Exit Sub

    mSuppress = True
    Me.txtCode.Text = Trim(CStr(Me.lstProducts.List(idx, 0)))
    Me.txtProdName.Text = Trim(CStr(Me.lstProducts.List(idx, 1)))
    Dim stdVal As Double
    stdVal = CDbl(Replace(Trim(CStr(Me.lstProducts.List(idx, 2))), ",", ""))
    Me.txtRate.Text = CStr(stdVal)
    mSuppress = False
    UpdateAmountPreview
    Me.lblEditStatus.ForeColor = RGB(5, 150, 105)
    Me.lblEditStatus.Caption = "Selected: " & Me.txtProdName.Text & " (Std Rate: " & Format(stdVal, "#,##0.00") & ")"
    Exit Sub
ErrHandler:
    mSuppress = False
End Sub

Private Sub txtQty_Change()
    If Not mSuppress Then UpdateAmountPreview
End Sub

Private Sub txtRate_Change()
    If Not mSuppress Then UpdateAmountPreview
End Sub

Private Function ValidateFields(ByRef pName As String, ByRef pDesc As String, ByRef qVal As Double, ByRef rVal As Double) As Boolean
    ValidateFields = False
    pName = Trim(Me.txtProdName.Text)
    pDesc = Trim(Me.txtDesc.Text)
    If pName = "" Then
        MsgBox "Please pick a product from the list or enter a valid Product Code.", vbExclamation, "Product Required"
        Me.txtSearch.SetFocus
        Exit Function
    End If
    If Not IsNumeric(Me.txtQty.Text) Or Trim(Me.txtQty.Text) = "" Then
        MsgBox "Please enter a valid numeric Quantity (> 0).", vbExclamation, "Quantity Required"
        Me.txtQty.SetFocus
        Exit Function
    End If
    qVal = CDbl(Me.txtQty.Text)
    If qVal <= 0 Then
        MsgBox "Quantity must be greater than 0.", vbExclamation, "Invalid Quantity"
        Me.txtQty.SetFocus
        Exit Function
    End If
    If Not IsNumeric(Me.txtRate.Text) Or Trim(Me.txtRate.Text) = "" Then
        MsgBox "Please enter a valid numeric Unit Rate (>= 0).", vbExclamation, "Rate Required"
        Me.txtRate.SetFocus
        Exit Function
    End If
    rVal = CDbl(Me.txtRate.Text)
    If rVal < 0 Then
        MsgBox "Unit Rate cannot be negative.", vbExclamation, "Invalid Rate"
        Me.txtRate.SetFocus
        Exit Function
    End If
    ValidateFields = True
End Function

Private Sub btnUpdateLine_Click()
    Dim pName As String, pDesc As String, qVal As Double, rVal As Double
    If Not ValidateFields(pName, pDesc, qVal, rVal) Then Exit Sub
    If modAutoBill.MemoApplyRowEdit(mTargetRow, pName, pDesc, qVal, rVal, "EDIT") Then
        Unload Me
    End If
End Sub

Private Sub btnAddNewLine_Click()
    Dim pName As String, pDesc As String, qVal As Double, rVal As Double
    If Not ValidateFields(pName, pDesc, qVal, rVal) Then Exit Sub
    If modAutoBill.MemoApplyRowEdit(0, pName, pDesc, qVal, rVal, "ADD") Then
        Unload Me
    End If
End Sub

Private Sub btnInsertAbove_Click()
    Dim pName As String, pDesc As String, qVal As Double, rVal As Double
    If Not ValidateFields(pName, pDesc, qVal, rVal) Then Exit Sub
    If modAutoBill.MemoApplyRowEdit(mTargetRow, pName, pDesc, qVal, rVal, "INSERT") Then
        Unload Me
    End If
End Sub

Private Sub btnMoveUp_Click()
    If modAutoBill.MemoMoveRow(mTargetRow, -1) Then
        mTargetRow = mTargetRow - 1
        LoadCurrentRowIntoForm
        Me.lblEditStatus.ForeColor = RGB(5, 150, 105)
        Me.lblEditStatus.Caption = "Moved up to Line #" & CStr(mTargetRow - 19)
    Else
        Me.lblEditStatus.ForeColor = RGB(234, 88, 12)
        Me.lblEditStatus.Caption = "Cannot move up (top of table or blank)."
    End If
End Sub

Private Sub btnMoveDown_Click()
    If modAutoBill.MemoMoveRow(mTargetRow, 1) Then
        mTargetRow = mTargetRow + 1
        LoadCurrentRowIntoForm
        Me.lblEditStatus.ForeColor = RGB(5, 150, 105)
        Me.lblEditStatus.Caption = "Moved down to Line #" & CStr(mTargetRow - 19)
    Else
        Me.lblEditStatus.ForeColor = RGB(234, 88, 12)
        Me.lblEditStatus.Caption = "Cannot move down (last populated row or empty)."
    End If
End Sub

Private Sub btnDeleteLine_Click()
    Dim wsMemo As Worksheet
    Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")
    Dim pNm As String
    pNm = Trim(CStr(wsMemo.Cells(mTargetRow, "E").Value & ""))
    If pNm = "" Then
        Me.lblEditStatus.ForeColor = RGB(234, 88, 12)
        Me.lblEditStatus.Caption = "Nothing to delete on this empty slot."
        Exit Sub
    End If
    If MsgBox("Delete Line #" & (mTargetRow - 19) & " (" & pNm & ") and shift remaining rows up?", vbYesNo + vbQuestion, "Confirm Delete Line") <> vbYes Then
        Exit Sub
    End If
    If modAutoBill.MemoDeleteRowShiftUp(mTargetRow) Then
        Unload Me
    End If
End Sub

Private Sub btnCloseEdit_Click()
    Unload Me
End Sub
'''

MOD_ACCOUNTING_VBA = r'''Option Explicit

Public gDueFilterMode As String
Public gActiveOperator As String
Public gSuppressDiscountEvents As Boolean

Public Function GetActiveOperator() As String
    If Trim(modSecurity.gCurrentUser) <> "" Then
        GetActiveOperator = Trim(modSecurity.gCurrentUser)
    ElseIf Trim(gActiveOperator) <> "" Then
        GetActiveOperator = Trim(gActiveOperator)
    ElseIf Trim(Application.UserName) <> "" Then
        GetActiveOperator = Trim(Application.UserName)
    Else
        GetActiveOperator = "Admin"
    End If
End Function

Public Sub SafeLogAudit(ByVal actionName As String, ByVal detailsText As String)
    On Error Resume Next
    modSecurity.LogAudit "Accounting", actionName, detailsText
End Sub

Public Sub OpenPaymentEntryBox()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Payments") Then Exit Sub
    frmPaymentEntry.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Error opening Payment Entry Box (" & Err.Number & "): " & Err.Description, vbCritical, "Payment Entry"
End Sub

Public Function GetNextReceiptNo(ByVal payDate As Date) As String
    On Error GoTo ErrHandler
    Dim wsPay As Worksheet
    Set wsPay = ThisWorkbook.Worksheets("11_Payment_Register")
    Dim tbl As ListObject
    Set tbl = wsPay.ListObjects("tblPayments")

    Dim ym As String
    ym = Format(payDate, "yyyymm")
    Dim maxSeq As Long
    maxSeq = 0

    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            Dim rc As String
            rc = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
            If Left(rc, 11) = "PAY-" & ym & "-" Then
                Dim sq As Long
                sq = CLng(Val(Mid(rc, 12)))
                If sq > maxSeq Then maxSeq = sq
            End If
        Next r
    End If

    GetNextReceiptNo = "PAY-" & ym & "-" & Format(maxSeq + 1, "000")
    Exit Function
ErrHandler:
    GetNextReceiptNo = "PAY-" & Format(payDate, "yyyymm") & "-001"
End Function

Public Function GetCustomerMasterInfo(ByVal custIdStr As String, ByRef outName As String, ByRef outStatus As String) As Boolean
    On Error GoTo ErrHandler
    GetCustomerMasterInfo = False
    outName = ""
    outStatus = ""
    Dim cleanCid As String
    cleanCid = Trim(custIdStr)
    If cleanCid = "" Then Exit Function

    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")
    If tbl.DataBodyRange Is Nothing Then Exit Function

    Dim r As Long
    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim rCid As String
        rCid = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        If rCid <> "" Then
            If StrComp(rCid, cleanCid, vbTextCompare) = 0 Or _
               (IsNumeric(rCid) And IsNumeric(cleanCid) And CLng(Val(rCid)) = CLng(Val(cleanCid))) Then
                outName = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
                outStatus = Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
                GetCustomerMasterInfo = True
                Exit Function
            End If
        End If
    Next r
    Exit Function
ErrHandler:
    GetCustomerMasterInfo = False
End Function

Public Function GetCustomerCurrentDue(ByVal custIdStr As String) As Double
    On Error GoTo ErrHandler
    GetCustomerCurrentDue = 0#
    Dim cleanCid As String
    cleanCid = Trim(custIdStr)
    If cleanCid = "" Or Not IsNumeric(cleanCid) Then Exit Function
    Dim cidNum As Long
    cidNum = CLng(Val(cleanCid))

    Dim openBF As Double
    openBF = 0#
    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Dim tblC As ListObject
    Set tblC = wsCust.ListObjects("tblCustomers")
    If Not tblC.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tblC.DataBodyRange.Rows.Count
            If Trim(CStr(tblC.DataBodyRange.Cells(r, 1).Value & "")) <> "" Then
                If CLng(Val(tblC.DataBodyRange.Cells(r, 1).Value)) = cidNum Then
                    openBF = Val(tblC.DataBodyRange.Cells(r, 10).Value)
                    Exit For
                End If
            End If
        Next r
    End If

    Dim totBilled As Double
    totBilled = 0#
    Dim wsReg As Worksheet
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Dim lastReg As Long
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If lastReg >= 7 Then
        Dim rr As Long
        For rr = 7 To lastReg
            If Trim(CStr(wsReg.Cells(rr, "D").Value & "")) <> "" Then
                If CLng(Val(wsReg.Cells(rr, "G").Value)) = cidNum Then
                    totBilled = totBilled + Val(wsReg.Cells(rr, "N").Value)
                End If
            End If
        Next rr
    End If

    Dim totPaid As Double, totIT As Double
    totPaid = 0#: totIT = 0#
    Dim wsPay As Worksheet
    Set wsPay = ThisWorkbook.Worksheets("11_Payment_Register")
    Dim tblP As ListObject
    Set tblP = wsPay.ListObjects("tblPayments")
    If Not tblP.DataBodyRange Is Nothing Then
        Dim rp As Long
        For rp = 1 To tblP.DataBodyRange.Rows.Count
            If Trim(CStr(tblP.DataBodyRange.Cells(rp, 1).Value & "")) <> "" Then
                If CLng(Val(tblP.DataBodyRange.Cells(rp, 3).Value)) = cidNum Then
                    totPaid = totPaid + Val(tblP.DataBodyRange.Cells(rp, 9).Value)
                    totIT = totIT + Val(tblP.DataBodyRange.Cells(rp, 11).Value)
                End If
            End If
        Next rp
    End If

    GetCustomerCurrentDue = Round(openBF + totBilled - totPaid - totIT, 2)
    Exit Function
ErrHandler:
    GetCustomerCurrentDue = 0#
End Function

Public Sub LoadLedgerFromSheet()
    GenerateCustomerLedger
End Sub

Public Sub OpenCustomerLedgerByID(ByVal targetCID As Variant)
    On Error GoTo ErrHandler
    Dim wsLed As Worksheet
    Set wsLed = ThisWorkbook.Worksheets("12_Customer_Ledger")
    wsLed.Activate
    GenerateCustomerLedger targetCID
    wsLed.Range("E7").Select
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error opening ledger (" & Err.Number & "): " & Err.Description, vbCritical, "Customer Ledger"
End Sub

Public Sub GenerateCustomerLedger(Optional ByVal targetCID As Variant)
    On Error GoTo ErrHandler

    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim wsLed As Worksheet, wsCust As Worksheet, wsReg As Worksheet, wsPay As Worksheet
    Set wsLed = ThisWorkbook.Worksheets("12_Customer_Ledger")
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsPay = ThisWorkbook.Worksheets("11_Payment_Register")

    Dim wasProt As Boolean
    wasProt = wsLed.ProtectContents
    If wasProt Then wsLed.Unprotect modSecurity.SHEET_PASS()

    If Not IsMissing(targetCID) Then
        If Trim(CStr(targetCID & "")) <> "" Then
            wsLed.Range("E7").Value = targetCID
        End If
    End If

    Dim custStr As String
    custStr = Trim(CStr(wsLed.Range("E7").Value & ""))

    Dim hasFrom As Boolean, hasTo As Boolean
    Dim fromDt As Date, toDt As Date
    hasFrom = IsDate(wsLed.Range("K7").Value) And Trim(CStr(wsLed.Range("K7").Value & "")) <> ""
    hasTo = IsDate(wsLed.Range("L7").Value) And Trim(CStr(wsLed.Range("L7").Value & "")) <> ""
    If hasFrom Then fromDt = CDate(wsLed.Range("K7").Value)
    If hasTo Then toDt = CDate(wsLed.Range("L7").Value)

    ' Reset Statement Grid (D12:L600)
    Dim ed As Variant
    With wsLed.Range("D12:L600")
        .UnMerge
        .ClearContents
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 9.5
        .Font.Bold = False
        .Font.Italic = False
        .Font.Underline = xlUnderlineStyleNone
        .Font.Color = RGB(0, 0, 0)
        .WrapText = False
        For Each ed In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            .Borders(CLng(ed)).LineStyle = xlNone
        Next ed
    End With

    ' Pull Customer Opening B/F & B/F Date from 08_Customer_Master
    Dim openingBF As Double, bfDateVal As Variant, custFound As Boolean
    openingBF = 0
    bfDateVal = ""
    custFound = False

    Dim tblCust As ListObject
    Set tblCust = wsCust.ListObjects("tblCustomers")
    If custStr <> "" And Not tblCust.DataBodyRange Is Nothing Then
        Dim rc As Long
        For rc = 1 To tblCust.DataBodyRange.Rows.Count
            If Trim(CStr(tblCust.DataBodyRange.Cells(rc, 1).Value & "")) = custStr Then
                custFound = True
                If IsNumeric(tblCust.DataBodyRange.Cells(rc, 10).Value) Then
                    openingBF = Val(tblCust.DataBodyRange.Cells(rc, 10).Value)
                End If
                bfDateVal = tblCust.DataBodyRange.Cells(rc, 11).Value
                Exit For
            End If
        Next rc
    End If

    ' Collect transactions for this customer: 0=Date(Double), 1=Ref, 2=Type, 3=Veh/Chq, 4=Desc, 5=Debit, 6=Credit, 7=SortOrder
    Dim txDate() As Double, txRef() As String, txType() As String, txRef2() As String
    Dim txDesc() As String, txDebit() As Double, txCredit() As Double, txKind() As Long
    Dim txCount As Long
    txCount = 0

    Dim effectiveBF As Double
    effectiveBF = openingBF

    Dim totalBilledPeriod As Double, totalPaidPeriod As Double
    totalBilledPeriod = 0
    totalPaidPeriod = 0

    ' Scan 06_Bill_Register
    Dim lastReg As Long, r As Long
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If custStr <> "" And lastReg >= 7 Then
        For r = 7 To lastReg
            If Trim(CStr(wsReg.Cells(r, "D").Value & "")) <> "" And _
               Trim(CStr(wsReg.Cells(r, "G").Value & "")) = custStr Then
                wsReg.Cells(r, "F").Calculate
                wsReg.Cells(r, "N").Calculate
                If IsDate(wsReg.Cells(r, "E").Value) Then
                    Dim bDt As Date, bAmt As Double
                    bDt = CDate(wsReg.Cells(r, "E").Value)
                    bAmt = Val(wsReg.Cells(r, "N").Value)
                    If hasFrom And bDt < fromDt Then
                        effectiveBF = effectiveBF + bAmt
                    ElseIf (Not hasTo Or bDt <= toDt) Then
                        txCount = txCount + 1
                        ReDim Preserve txDate(1 To txCount): ReDim Preserve txRef(1 To txCount)
                        ReDim Preserve txType(1 To txCount): ReDim Preserve txRef2(1 To txCount)
                        ReDim Preserve txDesc(1 To txCount): ReDim Preserve txDebit(1 To txCount)
                        ReDim Preserve txCredit(1 To txCount): ReDim Preserve txKind(1 To txCount)
                        txDate(txCount) = CDbl(bDt)
                        txRef(txCount) = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
                        txType(txCount) = "Bill"
                        txRef2(txCount) = Trim(CStr(wsReg.Cells(r, "I").Value & ""))
                        txDesc(txCount) = Trim(CStr(wsReg.Cells(r, "F").Value & "")) & " (" & Val(wsReg.Cells(r, "J").Value) & " Indent)"
                        txDebit(txCount) = bAmt
                        txCredit(txCount) = 0
                        txKind(txCount) = 1
                        totalBilledPeriod = totalBilledPeriod + bAmt
                    End If
                End If
            End If
        Next r
    End If

    ' Scan 11_Payment_Register (tblPayments)
    Dim tblPay As ListObject
    Set tblPay = wsPay.ListObjects("tblPayments")
    If custStr <> "" And Not tblPay.DataBodyRange Is Nothing Then
        For r = 1 To tblPay.DataBodyRange.Rows.Count
            If Trim(CStr(tblPay.DataBodyRange.Cells(r, 3).Value & "")) = custStr Then
                Dim pAmt As Double, pIT As Double
                pAmt = Val(tblPay.DataBodyRange.Cells(r, 9).Value)
                pIT = 0
                If tblPay.ListColumns.Count >= 11 Then
                    pIT = Val(tblPay.DataBodyRange.Cells(r, 11).Value)
                End If
                If (pAmt <> 0 Or pIT <> 0) And IsDate(tblPay.DataBodyRange.Cells(r, 2).Value) Then
                    Dim pDt As Date
                    pDt = CDate(tblPay.DataBodyRange.Cells(r, 2).Value)
                    If hasFrom And pDt < fromDt Then
                        effectiveBF = effectiveBF - (pAmt + pIT)
                    ElseIf (Not hasTo Or pDt <= toDt) Then
                        Dim recRef As String, bnkTxt As String, rmkTxt As String, pModeTxt As String, chqTxt As String
                        recRef = Trim(CStr(tblPay.DataBodyRange.Cells(r, 1).Value & ""))
                        pModeTxt = Trim(CStr(tblPay.DataBodyRange.Cells(r, 5).Value & ""))
                        If pModeTxt = "" Then pModeTxt = "Cash"
                        chqTxt = Trim(CStr(tblPay.DataBodyRange.Cells(r, 6).Value & ""))
                        bnkTxt = Trim(CStr(tblPay.DataBodyRange.Cells(r, 7).Value & ""))
                        rmkTxt = Trim(CStr(tblPay.DataBodyRange.Cells(r, 8).Value & ""))
                        If pAmt <> 0 Then
                            txCount = txCount + 1
                            ReDim Preserve txDate(1 To txCount): ReDim Preserve txRef(1 To txCount)
                            ReDim Preserve txType(1 To txCount): ReDim Preserve txRef2(1 To txCount)
                            ReDim Preserve txDesc(1 To txCount): ReDim Preserve txDebit(1 To txCount)
                            ReDim Preserve txCredit(1 To txCount): ReDim Preserve txKind(1 To txCount)
                            txDate(txCount) = CDbl(pDt)
                            txRef(txCount) = recRef
                            txType(txCount) = pModeTxt
                            txRef2(txCount) = chqTxt
                            If bnkTxt <> "" And rmkTxt <> "" Then
                                txDesc(txCount) = bnkTxt & " — " & rmkTxt
                            ElseIf bnkTxt <> "" Then
                                txDesc(txCount) = bnkTxt
                            Else
                                txDesc(txCount) = IIf(rmkTxt <> "", rmkTxt, "Payment Receipt")
                            End If
                            txDebit(txCount) = 0
                            txCredit(txCount) = pAmt
                            txKind(txCount) = 2
                            totalPaidPeriod = totalPaidPeriod + pAmt
                        End If
                        If pIT <> 0 Then
                            txCount = txCount + 1
                            ReDim Preserve txDate(1 To txCount): ReDim Preserve txRef(1 To txCount)
                            ReDim Preserve txType(1 To txCount): ReDim Preserve txRef2(1 To txCount)
                            ReDim Preserve txDesc(1 To txCount): ReDim Preserve txDebit(1 To txCount)
                            ReDim Preserve txCredit(1 To txCount): ReDim Preserve txKind(1 To txCount)
                            txDate(txCount) = CDbl(pDt)
                            txRef(txCount) = recRef & " (IT)"
                            txType(txCount) = "IT Ded"
                            txRef2(txCount) = chqTxt
                            txDesc(txCount) = "IT Deduction — " & IIf(rmkTxt <> "", rmkTxt, "Receipt " & recRef)
                            txDebit(txCount) = 0
                            txCredit(txCount) = pIT
                            txKind(txCount) = 3
                            totalPaidPeriod = totalPaidPeriod + pIT
                        End If
                    End If
                End If
            End If
        Next r
    End If

    ' Sort chronologically by Date -> Kind (Bill before Payment) -> Ref No
    Dim i As Long, j As Long
    If txCount > 1 Then
        For i = 1 To txCount - 1
            For j = i + 1 To txCount
                Dim swapIt As Boolean
                swapIt = False
                If txDate(j) < txDate(i) Then
                    swapIt = True
                ElseIf txDate(j) = txDate(i) Then
                    If txKind(j) < txKind(i) Then
                        swapIt = True
                    ElseIf txKind(j) = txKind(i) And StrComp(txRef(j), txRef(i), vbTextCompare) < 0 Then
                        swapIt = True
                    End If
                End If
                If swapIt Then
                    Dim td As Double, ts As String, tk As Long
                    td = txDate(i): txDate(i) = txDate(j): txDate(j) = td
                    ts = txRef(i): txRef(i) = txRef(j): txRef(j) = ts
                    ts = txType(i): txType(i) = txType(j): txType(j) = ts
                    ts = txRef2(i): txRef2(i) = txRef2(j): txRef2(j) = ts
                    ts = txDesc(i): txDesc(i) = txDesc(j): txDesc(j) = ts
                    td = txDebit(i): txDebit(i) = txDebit(j): txDebit(j) = td
                    td = txCredit(i): txCredit(i) = txCredit(j): txCredit(j) = td
                    tk = txKind(i): txKind(i) = txKind(j): txKind(j) = tk
                End If
            Next j
        Next i
    End If

    ' Populate Top KPI Strip (Row 10)
    wsLed.Range("D10").Value = effectiveBF
    wsLed.Range("F10").Value = totalBilledPeriod
    wsLed.Range("H10").Value = totalPaidPeriod
    wsLed.Range("K10").Value = effectiveBF + totalBilledPeriod - totalPaidPeriod

    ' Render Statement Rows starting at Row 12 (D..L with A:C Sidebar offset)
    Dim curRow As Long
    Dim runBal As Double
    curRow = 12
    runBal = 0

    If Abs(effectiveBF) > 0.0001 Then
        wsLed.Rows(curRow).RowHeight = 20.0
        wsLed.Range("H" & curRow & ":I" & curRow).Merge
        If hasFrom Then
            wsLed.Cells(curRow, 4).Value = fromDt
            wsLed.Cells(curRow, 4).NumberFormat = "dd-mmm-yyyy"
        ElseIf IsDate(bfDateVal) And Trim(CStr(bfDateVal & "")) <> "" Then
            wsLed.Cells(curRow, 4).Value = CDate(bfDateVal)
            wsLed.Cells(curRow, 4).NumberFormat = "dd-mmm-yyyy"
        Else
            wsLed.Cells(curRow, 4).Value = "Opening"
        End If
        wsLed.Cells(curRow, 4).HorizontalAlignment = xlCenter
        wsLed.Cells(curRow, 5).Value = "B/F"
        wsLed.Cells(curRow, 5).HorizontalAlignment = xlLeft
        wsLed.Cells(curRow, 6).Value = "B/F"
        wsLed.Cells(curRow, 6).HorizontalAlignment = xlCenter
        wsLed.Cells(curRow, 7).Value = "—"
        wsLed.Cells(curRow, 7).HorizontalAlignment = xlLeft
        wsLed.Cells(curRow, 8).Value = "Opening Balance (B/F)"
        wsLed.Cells(curRow, 8).HorizontalAlignment = xlLeft
        If effectiveBF >= 0 Then
            wsLed.Cells(curRow, 10).Value = effectiveBF
            wsLed.Cells(curRow, 11).Value = 0
        Else
            wsLed.Cells(curRow, 10).Value = 0
            wsLed.Cells(curRow, 11).Value = Abs(effectiveBF)
        End If
        runBal = effectiveBF
        wsLed.Cells(curRow, 12).Value = runBal
        wsLed.Range("J" & curRow & ":L" & curRow).NumberFormat = "#,##0.00"
        wsLed.Range("J" & curRow & ":L" & curRow).HorizontalAlignment = xlRight
        wsLed.Range("D" & curRow & ":L" & curRow).Font.Bold = True
        wsLed.Range("D" & curRow & ":L" & curRow).VerticalAlignment = xlCenter
        With wsLed.Range("D" & curRow & ":L" & curRow).Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(229, 231, 235)
        End With
        curRow = curRow + 1
    End If

    If txCount = 0 And Abs(effectiveBF) <= 0.0001 Then
        wsLed.Rows(curRow).RowHeight = 22.0
        wsLed.Range("D" & curRow & ":L" & curRow).Merge
        If custStr = "" Then
            wsLed.Cells(curRow, 4).Value = "Enter a Customer ID in E7 and click Load Ledger."
        Else
            wsLed.Cells(curRow, 4).Value = "No B/F balance, bills, or payments found for Customer ID '" & custStr & "'."
        End If
        wsLed.Cells(curRow, 4).Font.Italic = True
        wsLed.Cells(curRow, 4).Font.Color = RGB(75, 85, 99)
        wsLed.Cells(curRow, 4).HorizontalAlignment = xlCenter
        wsLed.Cells(curRow, 4).VerticalAlignment = xlCenter
        curRow = curRow + 1
    Else
        For i = 1 To txCount
            wsLed.Rows(curRow).RowHeight = 19.5
            wsLed.Range("H" & curRow & ":I" & curRow).Merge
            wsLed.Cells(curRow, 4).Value = CDate(txDate(i))
            wsLed.Cells(curRow, 4).NumberFormat = "dd-mmm-yyyy"
            wsLed.Cells(curRow, 4).HorizontalAlignment = xlCenter

            wsLed.Cells(curRow, 5).Value = txRef(i)
            wsLed.Cells(curRow, 5).HorizontalAlignment = xlLeft
            If txKind(i) = 1 Then
                wsLed.Cells(curRow, 5).Font.Color = RGB(3, 105, 161)
                wsLed.Cells(curRow, 5).Font.Underline = xlUnderlineStyleSingle
            End If

            wsLed.Cells(curRow, 6).Value = txType(i)
            wsLed.Cells(curRow, 6).HorizontalAlignment = xlCenter
            wsLed.Cells(curRow, 7).Value = IIf(txRef2(i) <> "", txRef2(i), "—")
            wsLed.Cells(curRow, 7).HorizontalAlignment = xlLeft
            wsLed.Cells(curRow, 8).Value = txDesc(i)
            wsLed.Cells(curRow, 8).HorizontalAlignment = xlLeft

            wsLed.Cells(curRow, 10).Value = txDebit(i)
            wsLed.Cells(curRow, 11).Value = txCredit(i)
            runBal = runBal + txDebit(i) - txCredit(i)
            wsLed.Cells(curRow, 12).Value = runBal

            wsLed.Range("J" & curRow & ":L" & curRow).NumberFormat = "#,##0.00"
            wsLed.Range("J" & curRow & ":L" & curRow).HorizontalAlignment = xlRight
            wsLed.Cells(curRow, 12).Font.Bold = True
            wsLed.Range("D" & curRow & ":L" & curRow).Font.Size = 11
            wsLed.Range("D" & curRow & ":L" & curRow).VerticalAlignment = xlCenter

            With wsLed.Range("D" & curRow & ":L" & curRow).Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = RGB(229, 231, 235)
            End With
            curRow = curRow + 1
        Next i
    End If

    ' Totals Row
    Dim totRow As Long
    totRow = curRow
    wsLed.Rows(totRow).RowHeight = 24.0
    wsLed.Range("D" & totRow & ":I" & totRow).Merge
    wsLed.Range("D" & totRow).Value = "TOTAL / PRESENT DUE:"
    wsLed.Range("D" & totRow).HorizontalAlignment = xlLeft

    If totRow > 12 Then
        wsLed.Cells(totRow, 10).Formula = "=SUM(J12:J" & (totRow - 1) & ")"
        wsLed.Cells(totRow, 11).Formula = "=SUM(K12:K" & (totRow - 1) & ")"
        wsLed.Cells(totRow, 12).Formula = "=J" & totRow & "-K" & totRow
    Else
        wsLed.Cells(totRow, 10).Value = 0
        wsLed.Cells(totRow, 11).Value = 0
        wsLed.Cells(totRow, 12).Value = 0
    End If
    wsLed.Range("J" & totRow & ":L" & totRow).NumberFormat = "#,##0.00"
    wsLed.Range("J" & totRow & ":L" & totRow).HorizontalAlignment = xlRight
    With wsLed.Range("D" & totRow & ":L" & totRow)
        .Font.Size = 12.0
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
        .Borders(xlEdgeBottom).LineStyle = xlDouble
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(0, 0, 0)
    End With

    ' Signature line 3 rows below Total
    Dim sigRow As Long
    sigRow = totRow + 3
    wsLed.Rows(totRow + 1).RowHeight = 10.0
    wsLed.Rows(totRow + 2).RowHeight = 14.0
    wsLed.Rows(sigRow).RowHeight = 20.0
    wsLed.Range("D" & sigRow & ":I" & sigRow).Merge
    wsLed.Range("D" & sigRow).Value = "Statement generated on " & Format(Date, "dd-mmm-yyyy") & " — Please verify and report any discrepancy within 15 days."
    wsLed.Range("D" & sigRow).Font.Size = 9
    wsLed.Range("D" & sigRow).Font.Italic = True
    wsLed.Range("D" & sigRow).Font.Color = RGB(75, 85, 99)
    wsLed.Range("J" & sigRow & ":L" & sigRow).Merge
    wsLed.Range("J" & sigRow).Value = "Authorized Signature"
    With wsLed.Range("J" & sigRow & ":L" & sigRow)
        .Font.Size = 11
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
    End With

    wsLed.Range("D11:L600").Locked = True
    wsLed.Range("D11:L600").FormulaHidden = True
    wsLed.Range("E7,K7,L7").Locked = False
    wsLed.Range("E7,K7,L7").FormulaHidden = False

    Dim printEndRow As Long
    printEndRow = IIf(sigRow < 45, 45, sigRow)
    With wsLed.PageSetup
        .PrintArea = "$D$3:$L$" & printEndRow
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        If sigRow <= 42 Then
            .FitToPagesTall = 1
            .PrintTitleRows = ""
        Else
            .FitToPagesTall = False
            .PrintTitleRows = "$3:$11"
        End If
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With
    modAutoBill.ApplyBrandPrintFooter wsLed

    Application.Calculation = prevCalc
    Application.Calculate
    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsLed
    End If
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsLed Is Nothing And wasProt And Not wsLed.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsLed
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Error in GenerateCustomerLedger (" & Err.Number & "): " & Err.Description, vbCritical, "Ledger Error"
End Sub

Public Sub ExportLedgerPDF()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    Dim wsLed As Worksheet
    Set wsLed = ThisWorkbook.Worksheets("12_Customer_Ledger")
    If ThisWorkbook.Path = "" Then
        MsgBox "Please save the workbook to disk before exporting PDF.", vbExclamation, "Workbook Not Saved"
        Exit Sub
    End If
    Dim cid As String
    cid = Trim(CStr(wsLed.Range("E7").Value & ""))
    If cid = "" Then cid = "Customer"
    Dim pdfPath As String
    pdfPath = ThisWorkbook.Path & "\Ledger_" & cid & "_" & Format(Date, "yyyymmdd") & ".pdf"

    modAutoBill.PrepareForCleanPrint wsLed
    Application.Calculate
    wsLed.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
                              IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    modAutoBill.RestoreInputHighlights wsLed
    modSecurity.LogAudit "Ledger", "LEDGER_PDF_EXPORTED", "Customer ID: " & cid
    Exit Sub
ErrHandler:
    modAutoBill.RestoreInputHighlights ThisWorkbook.Worksheets("12_Customer_Ledger")
    MsgBox "Error in ExportLedgerPDF (" & Err.Number & "): " & Err.Description, vbCritical, "PDF Export Error"
End Sub

Public Sub SortDueReportAZ()
    RefreshDueReport "AZ"
End Sub

Public Sub SortDueReportHigh()
    RefreshDueReport "HIGH"
End Sub

Public Sub SortDueReportLow()
    RefreshDueReport "LOW"
End Sub

Public Sub FilterDueOnly()
    RefreshDueReport "DUE_ONLY"
End Sub

Public Sub ShowAllDueReport()
    RefreshDueReport "ALL"
End Sub

Private Function MonthNameToNum(ByVal mName As String) As Long
    Dim s As String
    s = LCase(Left(Trim(mName), 3))
    Select Case s
        Case "jan": MonthNameToNum = 1
        Case "feb": MonthNameToNum = 2
        Case "mar": MonthNameToNum = 3
        Case "apr": MonthNameToNum = 4
        Case "may": MonthNameToNum = 5
        Case "jun": MonthNameToNum = 6
        Case "jul": MonthNameToNum = 7
        Case "aug": MonthNameToNum = 8
        Case "sep": MonthNameToNum = 9
        Case "oct": MonthNameToNum = 10
        Case "nov": MonthNameToNum = 11
        Case "dec": MonthNameToNum = 12
        Case Else
            If IsNumeric(Trim(mName)) Then
                Dim n As Long
                n = CLng(Val(mName))
                If n >= 1 And n <= 12 Then MonthNameToNum = n Else MonthNameToNum = 0
            Else
                MonthNameToNum = 0
            End If
    End Select
End Function

Public Sub RefreshDueReport(Optional ByVal mode As String = "")
    On Error GoTo ErrHandler

    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If Trim(mode) <> "" Then
        gDueFilterMode = UCase(Trim(mode))
    ElseIf Trim(gDueFilterMode) = "" Then
        gDueFilterMode = "HIGH"
    End If

    Dim wsDue As Worksheet, wsCust As Worksheet, wsReg As Worksheet, wsPay As Worksheet
    Set wsDue = ThisWorkbook.Worksheets("13_Due_Report")
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsPay = ThisWorkbook.Worksheets("11_Payment_Register")

    Dim wasProt As Boolean
    wasProt = wsDue.ProtectContents
    If wasProt Then wsDue.Unprotect modSecurity.SHEET_PASS()

    ' Read Running Year (E10) & Running Month (G10)
    Dim runYr As Long, runMo As Long
    runYr = CLng(Val(wsDue.Range("E10").Value))
    runMo = MonthNameToNum(CStr(wsDue.Range("G10").Value & ""))
    If runYr < 2000 Or runYr > 2100 Then
        runYr = Year(Date)
        wsDue.Range("E10").Value = runYr
    End If
    If runMo < 1 Or runMo > 12 Then
        runMo = Month(Date)
        wsDue.Range("G10").Value = Format(DateSerial(runYr, runMo, 1), "mmmm")
    End If
    Dim runStart As Date, runEnd As Date
    runStart = DateSerial(runYr, runMo, 1)
    runEnd = DateSerial(runYr, runMo + 1, 0)

    ' Reset table rows (12..600) across D:N
    Dim ed As Variant
    With wsDue.Range("D12:N600")
        .UnMerge
        .ClearContents
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 9.5
        .Font.Bold = False
        .Font.Underline = xlUnderlineStyleNone
        .Font.Color = RGB(15, 23, 42)
        For Each ed In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            .Borders(CLng(ed)).LineStyle = xlNone
        Next ed
    End With

    ' Aggregate Billed by Customer ID from 06_Bill_Register (Before vs Running Month)
    Dim dictBillBefore As Object, dictBillRun As Object
    Dim dictPaidBefore As Object, dictPaidRun As Object, dictITRun As Object
    Set dictBillBefore = CreateObject("Scripting.Dictionary")
    Set dictBillRun = CreateObject("Scripting.Dictionary")
    Set dictPaidBefore = CreateObject("Scripting.Dictionary")
    Set dictPaidRun = CreateObject("Scripting.Dictionary")
    Set dictITRun = CreateObject("Scripting.Dictionary")

    Dim lastReg As Long, r As Long, kId As String, bAmt As Double, bDt As Date
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If lastReg >= 7 Then
        For r = 7 To lastReg
            If Trim(CStr(wsReg.Cells(r, "D").Value & "")) <> "" Then
                wsReg.Cells(r, "N").Calculate
                kId = Trim(CStr(wsReg.Cells(r, "G").Value & ""))
                bAmt = Val(wsReg.Cells(r, "N").Value)
                If kId <> "" Then
                    If IsDate(wsReg.Cells(r, "E").Value) Then
                        bDt = CDate(wsReg.Cells(r, "E").Value)
                    Else
                        bDt = runStart
                    End If
                    If bDt < runStart Then
                        dictBillBefore(kId) = Val(dictBillBefore(kId)) + bAmt
                    ElseIf bDt <= runEnd Then
                        dictBillRun(kId) = Val(dictBillRun(kId)) + bAmt
                    End If
                End If
            End If
        Next r
    End If

    ' Aggregate Received & IT Deduction from 11_Payment_Register (Before vs Running Month)
    Dim tblPay As ListObject
    Set tblPay = wsPay.ListObjects("tblPayments")
    Dim pAmt As Double, pIT As Double, pDt As Date
    If Not tblPay.DataBodyRange Is Nothing Then
        For r = 1 To tblPay.DataBodyRange.Rows.Count
            kId = Trim(CStr(tblPay.DataBodyRange.Cells(r, 3).Value & ""))
            If kId <> "" Then
                pAmt = Val(tblPay.DataBodyRange.Cells(r, 9).Value)
                pIT = 0
                If tblPay.ListColumns.Count >= 11 Then
                    pIT = Val(tblPay.DataBodyRange.Cells(r, 11).Value)
                End If
                If (pAmt <> 0 Or pIT <> 0) Then
                    If IsDate(tblPay.DataBodyRange.Cells(r, 2).Value) Then
                        pDt = CDate(tblPay.DataBodyRange.Cells(r, 2).Value)
                    Else
                        pDt = runStart
                    End If
                    If pDt < runStart Then
                        dictPaidBefore(kId) = Val(dictPaidBefore(kId)) + pAmt + pIT
                    ElseIf pDt <= runEnd Then
                        dictPaidRun(kId) = Val(dictPaidRun(kId)) + pAmt
                        dictITRun(kId) = Val(dictITRun(kId)) + pIT
                    End If
                End If
            End If
        Next r
    End If

    ' Build array from tblCustomers
    Dim tblCust As ListObject
    Set tblCust = wsCust.ListObjects("tblCustomers")
    Dim cIDs() As String, cNames() As String
    Dim cBF() As Double, cRec() As Double, cIT() As Double, cRunBill() As Double, cTotDue() As Double
    Dim cnt As Long
    cnt = 0

    Dim kpiDueCust As Long, kpiBF As Double, kpiRecIT As Double, kpiRunBill As Double, kpiDue As Double
    kpiDueCust = 0: kpiBF = 0: kpiRecIT = 0: kpiRunBill = 0: kpiDue = 0

    If Not tblCust.DataBodyRange Is Nothing Then
        For r = 1 To tblCust.DataBodyRange.Rows.Count
            Dim idStr As String, nmStr As String, stStr As String
            Dim vOpenBF As Double, vBF As Double, vRec As Double, vIT As Double
            Dim vRem As Double, vRunBill As Double, vTotDue As Double
            idStr = Trim(CStr(tblCust.DataBodyRange.Cells(r, 1).Value & ""))
            nmStr = Trim(CStr(tblCust.DataBodyRange.Cells(r, 3).Value & ""))
            stStr = Trim(CStr(tblCust.DataBodyRange.Cells(r, 6).Value & ""))
            vOpenBF = Val(tblCust.DataBodyRange.Cells(r, 10).Value)
            vBF = vOpenBF + Val(dictBillBefore(idStr)) - Val(dictPaidBefore(idStr))
            vRec = Val(dictPaidRun(idStr))
            vIT = Val(dictITRun(idStr))
            vRem = vBF - vRec - vIT
            vRunBill = Val(dictBillRun(idStr))
            vTotDue = vRem + vRunBill

            kpiBF = kpiBF + vBF
            kpiRecIT = kpiRecIT + vRec + vIT
            kpiRunBill = kpiRunBill + vRunBill
            kpiDue = kpiDue + vTotDue
            If vTotDue > 0.005 Then kpiDueCust = kpiDueCust + 1

            Dim includeRow As Boolean
            If gDueFilterMode = "DUE_ONLY" Then
                includeRow = (vTotDue > 0.005)
            Else
                includeRow = (Abs(vBF) > 0.005 Or Abs(vRec) > 0.005 Or Abs(vIT) > 0.005 Or Abs(vRunBill) > 0.005 Or Abs(vTotDue) > 0.005 Or StrComp(stStr, "Active", vbTextCompare) = 0)
            End If

            If includeRow And idStr <> "" Then
                cnt = cnt + 1
                ReDim Preserve cIDs(1 To cnt): ReDim Preserve cNames(1 To cnt)
                ReDim Preserve cBF(1 To cnt): ReDim Preserve cRec(1 To cnt)
                ReDim Preserve cIT(1 To cnt): ReDim Preserve cRunBill(1 To cnt)
                ReDim Preserve cTotDue(1 To cnt)
                cIDs(cnt) = idStr: cNames(cnt) = nmStr
                cBF(cnt) = vBF: cRec(cnt) = vRec: cIT(cnt) = vIT
                cRunBill(cnt) = vRunBill: cTotDue(cnt) = vTotDue
            End If
        Next r
    End If

    ' Sort according to gDueFilterMode
    Dim i As Long, j As Long
    If cnt > 1 Then
        For i = 1 To cnt - 1
            For j = i + 1 To cnt
                Dim sw As Boolean
                sw = False
                If gDueFilterMode = "AZ" Then
                    If StrComp(cNames(j), cNames(i), vbTextCompare) < 0 Then sw = True
                ElseIf gDueFilterMode = "LOW" Then
                    If cTotDue(j) < cTotDue(i) Then sw = True
                Else
                    If cTotDue(j) > cTotDue(i) Then
                        sw = True
                    ElseIf Abs(cTotDue(j) - cTotDue(i)) <= 0.0001 And StrComp(cNames(j), cNames(i), vbTextCompare) < 0 Then
                        sw = True
                    End If
                End If
                If sw Then
                    Dim ts As String, td As Double
                    ts = cIDs(i): cIDs(i) = cIDs(j): cIDs(j) = ts
                    ts = cNames(i): cNames(i) = cNames(j): cNames(j) = ts
                    td = cBF(i): cBF(i) = cBF(j): cBF(j) = td
                    td = cRec(i): cRec(i) = cRec(j): cRec(j) = td
                    td = cIT(i): cIT(i) = cIT(j): cIT(j) = td
                    td = cRunBill(i): cRunBill(i) = cRunBill(j): cRunBill(j) = td
                    td = cTotDue(i): cTotDue(i) = cTotDue(j): cTotDue(j) = td
                End If
            Next j
        Next i
    End If

    ' Update Summary KPI Strip (Row 8)
    wsDue.Range("D8").Value = kpiDueCust
    wsDue.Range("F8").Value = kpiBF
    wsDue.Range("H8").Value = kpiRecIT
    wsDue.Range("J8").Value = kpiRunBill
    wsDue.Range("L8").Value = kpiDue

    ' Populate Rows starting at Row 12 (D..N with A:C Sidebar offset)
    Dim curRow As Long
    curRow = 12
    If cnt = 0 Then
        wsDue.Rows(12).RowHeight = 22.0
        wsDue.Range("D12:N12").Merge
        wsDue.Range("D12").Value = "No matching customer records."
        wsDue.Range("D12").HorizontalAlignment = xlCenter
        curRow = 13
    Else
        For i = 1 To cnt
            wsDue.Rows(curRow).RowHeight = 19.5
            If i Mod 2 = 0 Then
                wsDue.Range("D" & curRow & ":N" & curRow).Interior.Color = RGB(248, 250, 252)
            Else
                wsDue.Range("D" & curRow & ":N" & curRow).Interior.Color = RGB(255, 255, 255)
            End If
            wsDue.Cells(curRow, 4).Value = i
            wsDue.Cells(curRow, 4).NumberFormat = "0"
            wsDue.Cells(curRow, 4).HorizontalAlignment = xlCenter

            wsDue.Cells(curRow, 5).NumberFormat = "0"
            wsDue.Cells(curRow, 5).Value = IIf(IsNumeric(cIDs(i)), CLng(Val(cIDs(i))), cIDs(i))
            wsDue.Cells(curRow, 5).HorizontalAlignment = xlCenter

            wsDue.Cells(curRow, 6).Value = cNames(i)
            wsDue.Cells(curRow, 6).Font.Color = RGB(3, 105, 161)
            wsDue.Cells(curRow, 6).Font.Underline = xlUnderlineStyleSingle
            wsDue.Cells(curRow, 6).Font.Bold = True
            wsDue.Cells(curRow, 6).HorizontalAlignment = xlLeft

            wsDue.Cells(curRow, 7).Value = cBF(i)
            wsDue.Cells(curRow, 8).Value = cRec(i)
            wsDue.Cells(curRow, 9).Value = cIT(i)
            wsDue.Cells(curRow, 10).Formula = "=G" & curRow & "-H" & curRow & "-I" & curRow
            wsDue.Cells(curRow, 11).Value = cRunBill(i)
            wsDue.Cells(curRow, 12).Formula = "=J" & curRow & "+K" & curRow
            wsDue.Range("G" & curRow & ":L" & curRow).NumberFormat = "#,##0.00"
            wsDue.Range("G" & curRow & ":L" & curRow).HorizontalAlignment = xlRight
            wsDue.Cells(curRow, 10).Font.Bold = True
            wsDue.Cells(curRow, 12).Font.Bold = True

            With wsDue.Cells(curRow, 13)
                .HorizontalAlignment = xlCenter
                .Font.Bold = True
                If cTotDue(i) > 0.005 Then
                    .Value = "Due"
                    .Font.Color = RGB(220, 38, 38)
                    .Interior.Color = RGB(254, 242, 242)
                ElseIf cTotDue(i) < -0.005 Then
                    .Value = "Advance"
                    .Font.Color = RGB(37, 99, 235)
                    .Interior.Color = RGB(239, 246, 255)
                Else
                    .Value = "Cleared"
                    .Font.Color = RGB(5, 150, 105)
                    .Interior.Color = RGB(236, 253, 245)
                End If
            End With

            With wsDue.Cells(curRow, 14)
                .Value = "Open Ledger >"
                .Font.Color = RGB(255, 85, 7)
                .Font.Bold = True
                .Font.Underline = xlUnderlineStyleSingle
                .HorizontalAlignment = xlCenter
            End With

            wsDue.Range("D" & curRow & ":N" & curRow).VerticalAlignment = xlCenter
            With wsDue.Range("D" & curRow & ":N" & curRow).Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = RGB(226, 232, 240)
            End With
            curRow = curRow + 1
        Next i
    End If

    ' Report Totals Row
    Dim totRow As Long
    totRow = curRow
    wsDue.Rows(totRow).RowHeight = 23.0
    wsDue.Range("D" & totRow & ":F" & totRow).Merge
    wsDue.Range("D" & totRow).Value = "TOTAL (" & cnt & " Customers):"
    wsDue.Range("D" & totRow).HorizontalAlignment = xlLeft
    If cnt > 0 Then
        wsDue.Cells(totRow, 7).Formula = "=SUM(G12:G" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 8).Formula = "=SUM(H12:H" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 9).Formula = "=SUM(I12:I" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 10).Formula = "=SUM(J12:J" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 11).Formula = "=SUM(K12:K" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 12).Formula = "=SUM(L12:L" & (totRow - 1) & ")"
    Else
        wsDue.Range("G" & totRow & ":L" & totRow).Value = 0
    End If
    wsDue.Range("G" & totRow & ":L" & totRow).NumberFormat = "#,##0.00"
    wsDue.Range("G" & totRow & ":L" & totRow).HorizontalAlignment = xlRight
    With wsDue.Range("D" & totRow & ":N" & totRow)
        .Interior.Color = RGB(255, 243, 236)
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(255, 85, 7)
        .Borders(xlEdgeBottom).LineStyle = xlDouble
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(15, 23, 42)
    End With

    wsDue.Range("D12:N600").Locked = True
    wsDue.Range("D12:N600").FormulaHidden = True

    With wsDue.PageSetup
        .PrintArea = "$D$3:$M$" & totRow
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$3:$11"
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With
    modAutoBill.ApplyBrandPrintFooter wsDue

    Application.Calculation = prevCalc
    Application.Calculate
    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsDue
    End If
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsDue Is Nothing And wasProt And Not wsDue.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsDue
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Error in RefreshDueReport (" & Err.Number & "): " & Err.Description, vbCritical, "Due Report Error"
End Sub

Public Sub ExportDueReportPDF()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    Dim wsDue As Worksheet
    Set wsDue = ThisWorkbook.Worksheets("13_Due_Report")
    If ThisWorkbook.Path = "" Then
        MsgBox "Please save the workbook to disk before exporting PDF.", vbExclamation, "Workbook Not Saved"
        Exit Sub
    End If
    Dim pdfPath As String
    pdfPath = ThisWorkbook.Path & "\Due_Report_" & Format(Date, "yyyymmdd") & ".pdf"
    modAutoBill.PrepareForCleanPrint wsDue
    Application.Calculate
    wsDue.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
                              IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    modAutoBill.RestoreInputHighlights wsDue
    modSecurity.LogAudit "DueReport", "DUE_REPORT_PDF_EXPORTED", "Due Report PDF exported"
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not wsDue Is Nothing Then modAutoBill.RestoreInputHighlights wsDue
    MsgBox "Error in ExportDueReportPDF (" & Err.Number & "): " & Err.Description, vbCritical, "PDF Export Error"
End Sub

Public Sub RefreshDiscountLedger(Optional ByVal preserveSelected As Boolean = False)
    On Error GoTo ErrHandler

    Dim wsReg As Worksheet, wsDisc As Worksheet
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsDisc = ThisWorkbook.Worksheets("19_Discount_Ledger")

    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation
    Dim wasProt As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    gSuppressDiscountEvents = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    wasProt = modSecurity.UnprotectSheetTemp(wsDisc)
    Dim prevSelectedMonth As String
    prevSelectedMonth = Trim(CStr(wsDisc.Range("H9").Value & ""))

    ' Aggregate bills with Less Amt (Col T) > 0 by Bill Month (Col F)
    Dim dictCnt As Object, dictDisc As Object, dictOrder As Object
    Set dictCnt = CreateObject("Scripting.Dictionary")
    Set dictDisc = CreateObject("Scripting.Dictionary")
    Set dictOrder = CreateObject("Scripting.Dictionary")

    Dim lastReg As Long, r As Long
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    For r = 7 To lastReg
        Dim mNo As String
        mNo = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
        If mNo <> "" Then
            Dim lAmt As Double
            lAmt = Round(Val(wsReg.Cells(r, "T").Value), 2)
            If lAmt > 0.0001 Then
                Dim mTxt As String
                mTxt = Trim(CStr(wsReg.Cells(r, "F").Value & ""))
                If mTxt = "" And IsDate(wsReg.Cells(r, "E").Value) Then
                    mTxt = Format(CDate(wsReg.Cells(r, "E").Value), "mmmm yyyy")
                End If
                If mTxt = "" Then mTxt = "Unspecified"

                If Not dictCnt.Exists(mTxt) Then
                    dictCnt.Add mTxt, 1&
                    dictDisc.Add mTxt, lAmt
                    If IsDate("01 " & mTxt) Then
                        dictOrder.Add mTxt, CDbl(CDate("01 " & mTxt))
                    Else
                        dictOrder.Add mTxt, CDbl(r)
                    End If
                Else
                    dictCnt(mTxt) = CLng(dictCnt(mTxt)) + 1&
                    dictDisc(mTxt) = Round(CDbl(dictDisc(mTxt)) + lAmt, 2)
                End If
            End If
        End If
    Next r

    Dim mKeys() As String, mOrd() As Double, mCnt As Long
    mCnt = dictCnt.Count
    If mCnt > 0 Then
        ReDim mKeys(1 To mCnt)
        ReDim mOrd(1 To mCnt)
        Dim kVar As Variant, idx As Long, i As Long, j As Long
        idx = 0
        For Each kVar In dictCnt.Keys
            idx = idx + 1
            mKeys(idx) = CStr(kVar)
            mOrd(idx) = CDbl(dictOrder(kVar))
        Next kVar
        For i = 1 To mCnt - 1
            For j = i + 1 To mCnt
                If mOrd(j) > mOrd(i) Or (mOrd(j) = mOrd(i) And StrComp(mKeys(j), mKeys(i), vbTextCompare) < 0) Then
                    Dim ts As String, td As Double
                    ts = mKeys(i): mKeys(i) = mKeys(j): mKeys(j) = ts
                    td = mOrd(i): mOrd(i) = mOrd(j): mOrd(j) = td
                End If
            Next j
        Next i
    End If

    ' Clear dynamic area Rows 10..600 cleanly (D:I with A:C Sidebar offset)
    Dim clrRng As Range
    Set clrRng = wsDisc.Range("D10:I600")
    clrRng.UnMerge
    clrRng.ClearContents
    clrRng.Borders.LineStyle = xlLineStyleNone
    clrRng.Interior.Color = RGB(255, 255, 255)
    clrRng.Font.Name = "Calibri"
    clrRng.Font.Color = RGB(15, 23, 42)
    clrRng.Font.Bold = False
    clrRng.Font.Italic = False
    wsDisc.Rows("12:600").RowHeight = 19.0

    ' Row 10: Top Table Title
    wsDisc.Rows(10).RowHeight = 22.0
    wsDisc.Range("D10:I10").Merge
    wsDisc.Range("D10").Value = "MONTH-WISE DISCOUNT SUMMARY  (Click Any Month Row Below to View Customer Breakdown)"
    With wsDisc.Range("D10:I10")
        .Interior.Color = RGB(238, 242, 246)
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Color = RGB(15, 23, 42)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(203, 213, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(255, 85, 7)
    End With
    wsDisc.Range("D10").IndentLevel = 1

    ' Row 11: Top Table Headers
    wsDisc.Rows(11).RowHeight = 24.0
    wsDisc.Range("G11:I11").Merge
    wsDisc.Range("D11").Value = "Bill Month"
    wsDisc.Range("E11").Value = "Discounted Bills"
    wsDisc.Range("F11").Value = "Total Discount (Tk)"
    wsDisc.Range("G11").Value = "Action / Drilldown"
    With wsDisc.Range("D11:I11")
        .Interior.Color = RGB(226, 232, 240)
        .Font.Size = 9.0
        .Font.Bold = True
        .Font.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(203, 213, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(15, 23, 42)
        .Borders(xlInsideVertical).LineStyle = xlContinuous
        .Borders(xlInsideVertical).Weight = xlThin
        .Borders(xlInsideVertical).Color = RGB(203, 213, 225)
    End With
    wsDisc.Range("D11").HorizontalAlignment = xlLeft
    wsDisc.Range("D11").IndentLevel = 1
    wsDisc.Range("E11").HorizontalAlignment = xlCenter
    wsDisc.Range("F11").HorizontalAlignment = xlRight
    wsDisc.Range("G11").HorizontalAlignment = xlCenter

    Dim curRow As Long
    curRow = 12
    If mCnt = 0 Then
        wsDisc.Rows(curRow).RowHeight = 22.0
        wsDisc.Range("D" & curRow & ":I" & curRow).Merge
        wsDisc.Range("D" & curRow).Value = "No discounted bills found yet (Bills with Less / Discount > 0.00 appear here automatically)."
        With wsDisc.Range("D" & curRow & ":I" & curRow)
            .Font.Size = 9.5
            .Font.Italic = True
            .Font.Color = RGB(100, 116, 139)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
        End With
        curRow = curRow + 1
    Else
        For i = 1 To mCnt
            wsDisc.Rows(curRow).RowHeight = 20.0
            wsDisc.Range("G" & curRow & ":I" & curRow).Merge
            wsDisc.Cells(curRow, "D").NumberFormat = "@"
            wsDisc.Cells(curRow, "D").Value = mKeys(i)
            wsDisc.Cells(curRow, "E").NumberFormat = "#,##0"
            wsDisc.Cells(curRow, "E").Value = CLng(dictCnt(mKeys(i)))
            wsDisc.Cells(curRow, "F").NumberFormat = "#,##0.00"
            wsDisc.Cells(curRow, "F").Value = CDbl(dictDisc(mKeys(i)))
            wsDisc.Cells(curRow, "G").Value = "Click row to view " & CStr(dictCnt(mKeys(i))) & " discounted bill(s)"

            With wsDisc.Range("D" & curRow & ":I" & curRow)
                .Interior.Color = IIf(i Mod 2 = 0, RGB(248, 250, 252), RGB(255, 255, 255))
                .Font.Size = 9.5
                .Font.Color = RGB(15, 23, 42)
                .VerticalAlignment = xlCenter
                .Borders(xlEdgeBottom).LineStyle = xlContinuous
                .Borders(xlEdgeBottom).Weight = xlThin
                .Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
                .Borders(xlInsideVertical).LineStyle = xlContinuous
                .Borders(xlInsideVertical).Weight = xlThin
                .Borders(xlInsideVertical).Color = RGB(241, 245, 249)
            End With
            wsDisc.Cells(curRow, "D").HorizontalAlignment = xlLeft
            wsDisc.Cells(curRow, "D").IndentLevel = 1
            wsDisc.Cells(curRow, "D").Font.Bold = True
            wsDisc.Cells(curRow, "E").HorizontalAlignment = xlCenter
            wsDisc.Cells(curRow, "F").HorizontalAlignment = xlRight
            wsDisc.Cells(curRow, "F").Font.Bold = True
            wsDisc.Cells(curRow, "G").HorizontalAlignment = xlCenter
            wsDisc.Cells(curRow, "G").Font.Size = 8.5
            wsDisc.Cells(curRow, "G").Font.Color = RGB(100, 116, 139)
            curRow = curRow + 1
        Next i
    End If

    ' Top Table GRAND TOTAL row
    Dim topTotRow As Long
    topTotRow = curRow
    wsDisc.Rows(topTotRow).RowHeight = 23.0
    wsDisc.Range("G" & topTotRow & ":I" & topTotRow).Merge
    wsDisc.Cells(topTotRow, "D").Value = "GRAND TOTAL"
    If mCnt > 0 Then
        wsDisc.Cells(topTotRow, "E").Formula = "=SUM(E12:E" & (topTotRow - 1) & ")"
        wsDisc.Cells(topTotRow, "F").Formula = "=SUM(F12:F" & (topTotRow - 1) & ")"
    Else
        wsDisc.Cells(topTotRow, "E").Value = 0
        wsDisc.Cells(topTotRow, "F").Value = 0
    End If
    wsDisc.Cells(topTotRow, "E").NumberFormat = "#,##0"
    wsDisc.Cells(topTotRow, "F").NumberFormat = "#,##0.00"
    wsDisc.Cells(topTotRow, "G").Value = CStr(mCnt) & " Month(s) with Discounts"
    With wsDisc.Range("D" & topTotRow & ":I" & topTotRow)
        .Interior.Color = RGB(255, 243, 236)
        .Font.Size = 10.0
        .Font.Bold = True
        .Font.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(255, 85, 7)
        .Borders(xlEdgeBottom).LineStyle = xlDouble
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(15, 23, 42)
    End With
    wsDisc.Cells(topTotRow, "D").HorizontalAlignment = xlLeft
    wsDisc.Cells(topTotRow, "D").IndentLevel = 1
    wsDisc.Cells(topTotRow, "E").HorizontalAlignment = xlCenter
    wsDisc.Cells(topTotRow, "F").HorizontalAlignment = xlRight
    wsDisc.Cells(topTotRow, "G").HorizontalAlignment = xlCenter
    wsDisc.Cells(topTotRow, "G").Font.Size = 8.5
    wsDisc.Cells(topTotRow, "G").Font.Color = RGB(100, 116, 139)

    Dim targetMonth As String
    targetMonth = ""
    If mCnt > 0 Then
        If preserveSelected And prevSelectedMonth <> "" And dictCnt.Exists(prevSelectedMonth) Then
            targetMonth = prevSelectedMonth
        Else
            targetMonth = mKeys(1)
        End If
    End If

    Application.Calculation = prevCalc
    PopulateDiscountBreakdown targetMonth

    wsDisc.Range("D10:I600").Locked = True
    wsDisc.Range("D10:I600").FormulaHidden = True
    modSecurity.RestoreSheetUIOnly wsDisc, wasProt
    Application.Calculate
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    gSuppressDiscountEvents = False
    Exit Sub

ErrHandler:
    On Error Resume Next
    gSuppressDiscountEvents = False
    If Not wsDisc Is Nothing Then modSecurity.RestoreSheetUIOnly wsDisc, wasProt
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Error in RefreshDiscountLedger (" & Err.Number & "): " & Err.Description, vbCritical, "Discount Ledger Error"
End Sub


Public Sub PopulateDiscountBreakdown(Optional ByVal selectedMonth As String = "")
    On Error GoTo ErrHandler
    Dim wsReg As Worksheet, wsDisc As Worksheet
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsDisc = ThisWorkbook.Worksheets("19_Discount_Ledger")

    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation
    Dim wasProt As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    gSuppressDiscountEvents = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    wasProt = modSecurity.UnprotectSheetTemp(wsDisc)
    selectedMonth = Trim(selectedMonth)
    wsDisc.Range("H9").NumberFormat = "@"
    wsDisc.Range("H9").Value = IIf(selectedMonth <> "", selectedMonth, "None")

    ' Locate Top Table GRAND TOTAL row (scan from row 12)
    Dim r As Long, topTotRow As Long
    topTotRow = 13
    For r = 12 To 600
        Dim aTxt As String
        aTxt = Trim(CStr(wsDisc.Cells(r, "D").Value & ""))
        If UCase(aTxt) = "GRAND TOTAL" Then
            topTotRow = r
            Exit For
        End If
    Next r

    ' Highlight selected month row in Top Table (rows 12 .. topTotRow - 1)
    For r = 12 To topTotRow - 1
        Dim rowMon As String
        rowMon = Trim(CStr(wsDisc.Cells(r, "D").Value & ""))
        If IsNumeric(wsDisc.Cells(r, "E").Value) Then
            Dim isSel As Boolean
            isSel = (selectedMonth <> "" And StrComp(rowMon, selectedMonth, vbTextCompare) = 0)
            With wsDisc.Range("D" & r & ":I" & r)
                If isSel Then
                    .Interior.Color = RGB(255, 243, 236)
                    wsDisc.Cells(r, "D").Font.Color = RGB(255, 85, 7)
                    wsDisc.Cells(r, "F").Font.Color = RGB(255, 85, 7)
                Else
                    .Interior.Color = IIf((r - 11) Mod 2 = 0, RGB(248, 250, 252), RGB(255, 255, 255))
                    wsDisc.Cells(r, "D").Font.Color = RGB(15, 23, 42)
                    wsDisc.Cells(r, "F").Font.Color = RGB(15, 23, 42)
                End If
            End With
        End If
    Next r

    ' Clear Bottom Table area below Top Table GRAND TOTAL
    Dim botClr As Range
    Set botClr = wsDisc.Range("D" & (topTotRow + 1) & ":I600")
    botClr.UnMerge
    botClr.ClearContents
    botClr.Borders.LineStyle = xlLineStyleNone
    botClr.Interior.Color = RGB(255, 255, 255)
    botClr.Font.Name = "Calibri"
    botClr.Font.Color = RGB(15, 23, 42)
    botClr.Font.Bold = False
    botClr.Font.Italic = False

    wsDisc.Rows(topTotRow + 1).RowHeight = 10.0

    Dim botTitleRow As Long, botHdrRow As Long
    botTitleRow = topTotRow + 2
    botHdrRow = topTotRow + 3

    wsDisc.Rows(botTitleRow).RowHeight = 22.0
    wsDisc.Range("D" & botTitleRow & ":I" & botTitleRow).Merge
    wsDisc.Range("D" & botTitleRow).Value = "CUSTOMER DISCOUNT BREAKDOWN  —  " & _
        IIf(selectedMonth <> "" And StrComp(selectedMonth, "None", vbTextCompare) <> 0, selectedMonth, "No Discounted Bills") & _
        "  (Double-Click Any Bill Row to Open Memo)"
    With wsDisc.Range("D" & botTitleRow & ":I" & botTitleRow)
        .Interior.Color = RGB(238, 242, 246)
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Color = RGB(15, 23, 42)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(203, 213, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(255, 85, 7)
    End With
    wsDisc.Range("D" & botTitleRow).IndentLevel = 1

    wsDisc.Rows(botHdrRow).RowHeight = 24.0
    wsDisc.Cells(botHdrRow, 4).Value = "Bill Date"
    wsDisc.Cells(botHdrRow, 5).Value = "Memo No."
    wsDisc.Cells(botHdrRow, 6).Value = "Customer Name"
    wsDisc.Cells(botHdrRow, 7).Value = "Gross Total"
    wsDisc.Cells(botHdrRow, 8).Value = "Discount Given"
    wsDisc.Cells(botHdrRow, 9).Value = "Net Grand Total"
    With wsDisc.Range("D" & botHdrRow & ":I" & botHdrRow)
        .Interior.Color = RGB(226, 232, 240)
        .Font.Size = 9.0
        .Font.Bold = True
        .Font.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(203, 213, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(15, 23, 42)
        .Borders(xlInsideVertical).LineStyle = xlContinuous
        .Borders(xlInsideVertical).Weight = xlThin
        .Borders(xlInsideVertical).Color = RGB(203, 213, 225)
    End With
    wsDisc.Cells(botHdrRow, 4).HorizontalAlignment = xlCenter
    wsDisc.Cells(botHdrRow, 5).HorizontalAlignment = xlCenter
    wsDisc.Cells(botHdrRow, 6).HorizontalAlignment = xlLeft
    wsDisc.Range("G" & botHdrRow & ":I" & botHdrRow).HorizontalAlignment = xlRight

    ' Collect matching discounted bills for selectedMonth
    Dim bDt() As Date, bMemo() As String, bCust() As String
    Dim bGross() As Double, bDisc() As Double, bNet() As Double
    Dim dCnt As Long, lastReg As Long
    dCnt = 0
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If selectedMonth <> "" And StrComp(selectedMonth, "None", vbTextCompare) <> 0 Then
        For r = 7 To lastReg
            Dim mNo As String
            mNo = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
            If mNo <> "" Then
                Dim lAmt As Double
                lAmt = Round(Val(wsReg.Cells(r, "T").Value), 2)
                If lAmt > 0.0001 Then
                    Dim rMon As String
                    rMon = Trim(CStr(wsReg.Cells(r, "F").Value & ""))
                    If rMon = "" And IsDate(wsReg.Cells(r, "E").Value) Then
                        rMon = Format(CDate(wsReg.Cells(r, "E").Value), "mmmm yyyy")
                    End If
                    If StrComp(rMon, selectedMonth, vbTextCompare) = 0 Then
                        dCnt = dCnt + 1
                        ReDim Preserve bDt(1 To dCnt): ReDim Preserve bMemo(1 To dCnt): ReDim Preserve bCust(1 To dCnt)
                        ReDim Preserve bGross(1 To dCnt): ReDim Preserve bDisc(1 To dCnt): ReDim Preserve bNet(1 To dCnt)
                        bDt(dCnt) = IIf(IsDate(wsReg.Cells(r, "E").Value), CDate(wsReg.Cells(r, "E").Value), Date)
                        bMemo(dCnt) = mNo
                        bCust(dCnt) = Trim(CStr(wsReg.Cells(r, "H").Value & ""))
                        bGross(dCnt) = Round(Val(wsReg.Cells(r, "U").Value), 2)
                        bDisc(dCnt) = lAmt
                        bNet(dCnt) = Round(Val(wsReg.Cells(r, "N").Value), 2)
                    End If
                End If
            End If
        Next r
    End If

    If dCnt > 1 Then
        Dim i As Long, j As Long
        For i = 1 To dCnt - 1
            For j = i + 1 To dCnt
                If bDt(j) < bDt(i) Or (bDt(j) = bDt(i) And StrComp(bMemo(j), bMemo(i), vbTextCompare) < 0) Then
                    Dim tdDate As Date, tsVal As String, tdNum As Double
                    tdDate = bDt(i): bDt(i) = bDt(j): bDt(j) = tdDate
                    tsVal = bMemo(i): bMemo(i) = bMemo(j): bMemo(j) = tsVal
                    tsVal = bCust(i): bCust(i) = bCust(j): bCust(j) = tsVal
                    tdNum = bGross(i): bGross(i) = bGross(j): bGross(j) = tdNum
                    tdNum = bDisc(i): bDisc(i) = bDisc(j): bDisc(j) = tdNum
                    tdNum = bNet(i): bNet(i) = bNet(j): bNet(j) = tdNum
                End If
            Next j
        Next i
    End If

    Dim curRow As Long, dataStart As Long
    dataStart = botHdrRow + 1
    curRow = dataStart
    If dCnt = 0 Then
        wsDisc.Rows(curRow).RowHeight = 22.0
        wsDisc.Range("D" & curRow & ":I" & curRow).Merge
        wsDisc.Range("D" & curRow).Value = "No discounted customer bills for the selected month."
        With wsDisc.Range("D" & curRow & ":I" & curRow)
            .Font.Size = 9.5
            .Font.Italic = True
            .Font.Color = RGB(100, 116, 139)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
        End With
        curRow = curRow + 1
    Else
        For i = 1 To dCnt
            wsDisc.Rows(curRow).RowHeight = 20.0
            wsDisc.Cells(curRow, 4).NumberFormat = "dd-mmm-yyyy"
            wsDisc.Cells(curRow, 4).Value = bDt(i)
            wsDisc.Cells(curRow, 5).NumberFormat = "@"
            wsDisc.Cells(curRow, 5).Value = bMemo(i)
            wsDisc.Cells(curRow, 6).Value = bCust(i)
            wsDisc.Cells(curRow, 7).NumberFormat = "#,##0.00"
            wsDisc.Cells(curRow, 7).Value = bGross(i)
            wsDisc.Cells(curRow, 8).NumberFormat = "#,##0.00"
            wsDisc.Cells(curRow, 8).Value = bDisc(i)
            wsDisc.Cells(curRow, 9).NumberFormat = "#,##0.00"
            wsDisc.Cells(curRow, 9).Value = bNet(i)

            With wsDisc.Range("D" & curRow & ":I" & curRow)
                .Interior.Color = IIf(i Mod 2 = 0, RGB(248, 250, 252), RGB(255, 255, 255))
                .Font.Size = 9.5
                .Font.Color = RGB(15, 23, 42)
                .VerticalAlignment = xlCenter
                .Borders(xlEdgeBottom).LineStyle = xlContinuous
                .Borders(xlEdgeBottom).Weight = xlThin
                .Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
                .Borders(xlInsideVertical).LineStyle = xlContinuous
                .Borders(xlInsideVertical).Weight = xlThin
                .Borders(xlInsideVertical).Color = RGB(241, 245, 249)
            End With
            wsDisc.Cells(curRow, 4).HorizontalAlignment = xlCenter
            wsDisc.Cells(curRow, 5).HorizontalAlignment = xlCenter
            wsDisc.Cells(curRow, 5).Font.Bold = True
            wsDisc.Cells(curRow, 5).Font.Color = RGB(37, 99, 235)
            wsDisc.Cells(curRow, 6).HorizontalAlignment = xlLeft
            wsDisc.Cells(curRow, 6).WrapText = True
            wsDisc.Range("G" & curRow & ":I" & curRow).HorizontalAlignment = xlRight
            wsDisc.Cells(curRow, 8).Font.Bold = True
            wsDisc.Cells(curRow, 8).Font.Color = RGB(185, 28, 28)
            wsDisc.Cells(curRow, 9).Font.Bold = True
            curRow = curRow + 1
        Next i
    End If

    Dim botTotRow As Long
    botTotRow = curRow
    wsDisc.Rows(botTotRow).RowHeight = 23.0
    wsDisc.Range("D" & botTotRow & ":F" & botTotRow).Merge
    wsDisc.Range("D" & botTotRow).Value = "Month Total (" & CStr(dCnt) & " Bills):"
    If dCnt > 0 Then
        wsDisc.Cells(botTotRow, 7).Formula = "=SUM(G" & dataStart & ":G" & (botTotRow - 1) & ")"
        wsDisc.Cells(botTotRow, 8).Formula = "=SUM(H" & dataStart & ":H" & (botTotRow - 1) & ")"
        wsDisc.Cells(botTotRow, 9).Formula = "=SUM(I" & dataStart & ":I" & (botTotRow - 1) & ")"
    Else
        wsDisc.Range("G" & botTotRow & ":I" & botTotRow).Value = 0
    End If
    wsDisc.Range("G" & botTotRow & ":I" & botTotRow).NumberFormat = "#,##0.00"
    wsDisc.Range("G" & botTotRow & ":I" & botTotRow).HorizontalAlignment = xlRight
    With wsDisc.Range("D" & botTotRow & ":I" & botTotRow)
        .Interior.Color = RGB(255, 243, 236)
        .Font.Size = 10.0
        .Font.Bold = True
        .Font.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).Color = RGB(255, 85, 7)
        .Borders(xlEdgeBottom).LineStyle = xlDouble
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(15, 23, 42)
    End With
    wsDisc.Cells(botTotRow, 4).HorizontalAlignment = xlLeft
    wsDisc.Cells(botTotRow, 4).IndentLevel = 1

    wsDisc.Range("D10:I600").Locked = True
    wsDisc.Range("D10:I600").FormulaHidden = True

    With wsDisc.PageSetup
        .PrintArea = "$D$3:$I$" & botTotRow
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$3:$6"
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With
    modAutoBill.ApplyBrandPrintFooter wsDisc

    Application.Calculation = prevCalc
    Application.Calculate
    modSecurity.RestoreSheetUIOnly wsDisc, wasProt
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    gSuppressDiscountEvents = False
    Exit Sub

ErrHandler:
    On Error Resume Next
    gSuppressDiscountEvents = False
    If Not wsDisc Is Nothing Then modSecurity.RestoreSheetUIOnly wsDisc, wasProt
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Error in PopulateDiscountBreakdown (" & Err.Number & "): " & Err.Description, vbCritical, "Discount Breakdown Error"
End Sub


Public Sub PrintDiscountLedger()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    Dim wsDisc As Worksheet
    Set wsDisc = ThisWorkbook.Worksheets("19_Discount_Ledger")
    wsDisc.Activate
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    modAutoBill.PrepareForCleanPrint wsDisc
    Application.Calculate
    On Error Resume Next
    Application.DisplayFullScreen = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    On Error GoTo ErrHandler
    Application.ScreenUpdating = True
    On Error Resume Next
    wsDisc.PrintPreview EnableChanges:=False
    Err.Clear
    On Error GoTo ErrHandler
    modAutoBill.RestoreInputHighlights wsDisc
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = prevScreen
    modSecurity.LogAudit "DiscountLedger", "DISCOUNT_LEDGER_PREVIEWED", Trim(CStr(wsDisc.Range("H9").Value & ""))
    Exit Sub
ErrHandler:
    On Error Resume Next
    modAutoBill.RestoreInputHighlights ThisWorkbook.Worksheets("19_Discount_Ledger")
    modSecurity.EnableAppModeChrome
    Application.ScreenUpdating = True
    MsgBox "Error previewing Discount Ledger (" & Err.Number & "): " & Err.Description, vbCritical, "Print Preview"
End Sub
'''

LEDGER_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("E7,K7,L7")) Is Nothing Then
        Application.EnableEvents = False
        modAccounting.GenerateCustomerLedger
        Application.EnableEvents = True
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("K7,L7")) Is Nothing Then
        Cancel = True
        modAutoBill.PickDateForCell Target
        Application.EnableEvents = False
        modAccounting.GenerateCustomerLedger
        Application.EnableEvents = True
        Exit Sub
    End If
    If Target.Row >= 12 And Not Intersect(Target, Me.Range("E12:E600")) Is Nothing Then
        Dim rowType As String, refNo As String
        rowType = Trim(CStr(Me.Cells(Target.Row, 6).Value & ""))
        refNo = Trim(CStr(Target.Value & ""))
        If StrComp(rowType, "Bill", vbTextCompare) = 0 And refNo <> "" Then
            Cancel = True
            modAutoBill.LoadBillByMemo refNo
        End If
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
    MsgBox "Error in Customer Ledger action: " & Err.Description, vbExclamation, "Customer Ledger"
End Sub
'''

DUE_REPORT_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("E10,G10")) Is Nothing Then
        Application.EnableEvents = False
        modAccounting.RefreshDueReport
        Application.EnableEvents = True
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Row >= 12 And (Target.Column = 6 Or Target.Column = 14) Then
        Dim cidVal As Variant
        cidVal = Me.Cells(Target.Row, 5).Value
        If Trim(CStr(cidVal & "")) <> "" Then
            If Target.Column = 6 Or StrComp(Trim(CStr(Target.Value & "")), "Open Ledger >", vbTextCompare) = 0 Then
                modAccounting.OpenCustomerLedgerByID cidVal
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    ' Non-fatal drilldown guard
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Row >= 10 And (Target.Column = 5 Or Target.Column = 6 Or Target.Column = 14) Then
        Dim cidVal As Variant
        cidVal = Me.Cells(Target.Row, 5).Value
        If Trim(CStr(cidVal & "")) <> "" Then
            Cancel = True
            modAccounting.OpenCustomerLedgerByID cidVal
        End If
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error opening ledger: " & Err.Description, vbExclamation, "Due Report"
End Sub
'''

FRM_DATE_PICKER_VBA = r'''Option Explicit

Private mYear As Long
Private mMonth As Long
Private mDay As Long
Private mInitLock As Boolean

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    mInitLock = True
    Dim y As Long, m As Long
    Me.cboYear.Clear
    For y = 2020 To 2050
        Me.cboYear.AddItem CStr(y)
    Next y
    Me.cboMonth.Clear
    For m = 1 To 12
        Me.cboMonth.AddItem Format(DateSerial(2026, m, 1), "mmmm")
    Next m

    Dim initDt As Date
    If IsDate(modAutoBill.gPickedDate) Then
        initDt = CDate(modAutoBill.gPickedDate)
    Else
        initDt = Date
    End If
    mYear = Year(initDt)
    mMonth = Month(initDt)
    mDay = Day(initDt)
    If mYear < 2020 Then mYear = 2020
    If mYear > 2050 Then mYear = 2050

    SyncCombos
    RenderCalendar
    mInitLock = False
    Exit Sub
ErrHandler:
    mInitLock = False
End Sub

Private Sub SyncCombos()
    On Error Resume Next
    mInitLock = True
    Me.cboYear.Value = CStr(mYear)
    Me.cboMonth.ListIndex = mMonth - 1
    mInitLock = False
End Sub

Private Sub RenderCalendar()
    On Error Resume Next
    Dim firstDt As Date, daysInMo As Long, startOff As Long
    firstDt = DateSerial(mYear, mMonth, 1)
    daysInMo = Day(DateSerial(mYear, mMonth + 1, 0))
    startOff = Weekday(firstDt, vbSunday) - 1
    If mDay > daysInMo Then mDay = daysInMo
    If mDay < 1 Then mDay = 1

    Dim idx As Long, dNum As Long
    For idx = 1 To 42
        Dim btn As MSForms.CommandButton
        Set btn = Me.Controls("cmdDay" & idx)
        dNum = idx - startOff
        If dNum >= 1 And dNum <= daysInMo Then
            btn.Caption = CStr(dNum)
            btn.Enabled = True
            If dNum = mDay Then
                btn.BackColor = RGB(255, 85, 7)
                btn.ForeColor = RGB(255, 255, 255)
            ElseIf (idx Mod 7 = 6) Or (idx Mod 7 = 0) Then
                btn.BackColor = RGB(255, 247, 237)
                btn.ForeColor = RGB(15, 23, 42)
            Else
                btn.BackColor = RGB(255, 255, 255)
                btn.ForeColor = RGB(15, 23, 42)
            End If
        Else
            btn.Caption = ""
            btn.Enabled = False
            btn.BackColor = RGB(232, 238, 245)
            btn.ForeColor = RGB(148, 163, 184)
        End If
    Next idx

    Me.lblDatePreview.Caption = Format(DateSerial(mYear, mMonth, mDay), "ddd, dd-mmm-yyyy")
End Sub

Private Sub PickDayIdx(ByVal idx As Long)
    On Error Resume Next
    Dim cap As String
    cap = Trim(CStr(Me.Controls("cmdDay" & idx).Caption))
    If IsNumeric(cap) And Val(cap) >= 1 Then
        mDay = CLng(Val(cap))
        RenderCalendar
    End If
End Sub

Private Sub cboMonth_Change()
    If mInitLock Then Exit Sub
    If Me.cboMonth.ListIndex >= 0 Then
        mMonth = Me.cboMonth.ListIndex + 1
        RenderCalendar
    End If
End Sub

Private Sub cboYear_Change()
    If mInitLock Then Exit Sub
    If IsNumeric(Me.cboYear.Value) Then
        mYear = CLng(Val(Me.cboYear.Value))
        RenderCalendar
    End If
End Sub

Private Sub cmdPrevMo_Click()
    mMonth = mMonth - 1
    If mMonth < 1 Then
        mMonth = 12
        If mYear > 2020 Then mYear = mYear - 1
    End If
    SyncCombos
    RenderCalendar
End Sub

Private Sub cmdNextMo_Click()
    mMonth = mMonth + 1
    If mMonth > 12 Then
        mMonth = 1
        If mYear < 2050 Then mYear = mYear + 1
    End If
    SyncCombos
    RenderCalendar
End Sub

Private Sub cmdToday_Click()
    mYear = Year(Date)
    mMonth = Month(Date)
    mDay = Day(Date)
    SyncCombos
    RenderCalendar
End Sub

Private Sub cmdDateOK_Click()
    modAutoBill.gPickedDate = DateSerial(mYear, mMonth, mDay)
    modAutoBill.gDateConfirmed = True
    Unload Me
End Sub

Private Sub cmdDateCancel_Click()
    modAutoBill.gDateConfirmed = False
    Unload Me
End Sub
''' + "\n".join(
    f"Private Sub cmdDay{d}_Click()\n    PickDayIdx {d}\nEnd Sub\n"
    f"Private Sub cmdDay{d}_DblClick(ByVal Cancel As MSForms.ReturnBoolean)\n    PickDayIdx {d}\n    cmdDateOK_Click\nEnd Sub"
    for d in range(1, 43)
)

FRM_CUSTOMER_SEARCH_VBA = r'''Option Explicit

Private mCount As Long
Private mIds() As String
Private mNames() As String
Private mAttns() As String
Private mPhones() As String
Private mAddrs() As String
Private mVats() As Double
Private mITs() As Double
Private mDues() As Double
Private mViewIds() As String

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    LoadCustomerCatalog
    RefreshMatches ""
    Me.txtQuery.Text = ""
    Me.lblCustErr.Caption = ""
    Exit Sub
ErrHandler:
    Me.lblCustErr.Caption = "Init error: " & Err.Description
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    Me.txtQuery.SetFocus
End Sub

Private Sub LoadCustomerCatalog()
    Dim wsCust As Worksheet, wsReg As Worksheet, wsPay As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Set wsReg = ThisWorkbook.Worksheets("06_Bill_Register")
    Set wsPay = ThisWorkbook.Worksheets("11_Payment_Register")

    Dim dictBill As Object, dictPaid As Object
    Set dictBill = CreateObject("Scripting.Dictionary")
    Set dictPaid = CreateObject("Scripting.Dictionary")

    Dim lastReg As Long, r As Long, kId As String
    lastReg = wsReg.Cells(wsReg.Rows.Count, "D").End(xlUp).Row
    If lastReg >= 7 Then
        For r = 7 To lastReg
            If Trim(CStr(wsReg.Cells(r, "D").Value & "")) <> "" Then
                kId = Trim(CStr(wsReg.Cells(r, "G").Value & ""))
                If kId <> "" Then
                    dictBill(kId) = Val(dictBill(kId)) + Val(wsReg.Cells(r, "N").Value)
                End If
            End If
        Next r
    End If

    Dim tblPay As ListObject
    Set tblPay = wsPay.ListObjects("tblPayments")
    If Not tblPay.DataBodyRange Is Nothing Then
        For r = 1 To tblPay.DataBodyRange.Rows.Count
            kId = Trim(CStr(tblPay.DataBodyRange.Cells(r, 3).Value & ""))
            If kId <> "" Then
                Dim pAmt As Double, pIt As Double
                pAmt = Val(tblPay.DataBodyRange.Cells(r, 9).Value)
                pIt = 0
                If tblPay.ListColumns.Count >= 11 Then pIt = Val(tblPay.DataBodyRange.Cells(r, 11).Value)
                dictPaid(kId) = Val(dictPaid(kId)) + pAmt + pIt
            End If
        Next r
    End If

    mCount = 0
    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    For r = 1 To tbl.DataBodyRange.Rows.Count
        Dim cid As String, cnm As String, st As String
        cid = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
        cnm = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
        st = Trim(CStr(tbl.DataBodyRange.Cells(r, 6).Value & ""))
        If cid <> "" And cnm <> "" And StrComp(st, "Inactive", vbTextCompare) <> 0 Then
            mCount = mCount + 1
            ReDim Preserve mIds(1 To mCount)
            ReDim Preserve mNames(1 To mCount)
            ReDim Preserve mAttns(1 To mCount)
            ReDim Preserve mPhones(1 To mCount)
            ReDim Preserve mAddrs(1 To mCount)
            ReDim Preserve mVats(1 To mCount)
            ReDim Preserve mITs(1 To mCount)
            ReDim Preserve mDues(1 To mCount)
            mIds(mCount) = cid
            mNames(mCount) = cnm
            mAttns(mCount) = Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & ""))
            mAddrs(mCount) = Trim(CStr(tbl.DataBodyRange.Cells(r, 4).Value & ""))
            mPhones(mCount) = Trim(CStr(tbl.DataBodyRange.Cells(r, 5).Value & ""))
            mVats(mCount) = Val(tbl.DataBodyRange.Cells(r, 8).Value)
            mITs(mCount) = Val(tbl.DataBodyRange.Cells(r, 9).Value)
            mDues(mCount) = Val(tbl.DataBodyRange.Cells(r, 10).Value) + Val(dictBill(cid)) - Val(dictPaid(cid))
        End If
    Next r
End Sub

Private Sub RefreshMatches(ByVal qRaw As String)
    On Error GoTo ErrHandler
    Me.lstCustomers.Clear
    Dim q As String
    q = LCase(Trim(qRaw))
    If mCount = 0 Then
        Me.lblCustCount.Caption = "0 customers"
        Me.lblCustDetails.Caption = "No customers found in 08_Customer_Master."
        Exit Sub
    End If

    Dim pass As Long, i As Long, hitCount As Long
    Dim added() As Boolean
    ReDim added(1 To mCount)
    hitCount = 0

    For pass = 1 To 2
        For i = 1 To mCount
            If Not added(i) Then
                Dim ok As Boolean
                If q = "" Then
                    ok = (pass = 1)
                ElseIf pass = 1 Then
                    ok = (LCase(Left(mNames(i), Len(q))) = q) Or (LCase(Left(mIds(i), Len(q))) = q)
                Else
                    ok = (InStr(1, mNames(i), q, vbTextCompare) > 0) Or _
                         (InStr(1, mIds(i), q, vbTextCompare) > 0) Or _
                         (InStr(1, mPhones(i), q, vbTextCompare) > 0) Or _
                         (InStr(1, mAttns(i), q, vbTextCompare) > 0)
                End If
                If ok Then
                    added(i) = True
                    hitCount = hitCount + 1
                    ReDim Preserve mViewIds(1 To hitCount)
                    mViewIds(hitCount) = mIds(i)
                    Dim rIdx As Long
                    Me.lstCustomers.AddItem mIds(i)
                    rIdx = Me.lstCustomers.ListCount - 1
                    Me.lstCustomers.List(rIdx, 1) = mNames(i)
                    Me.lstCustomers.List(rIdx, 2) = IIf(mPhones(i) <> "", mPhones(i), "-")
                    Me.lstCustomers.List(rIdx, 3) = Format(mDues(i), "#,##0.00")
                    If hitCount >= 120 Then Exit For
                End If
            End If
        Next i
        If hitCount >= 120 Then Exit For
    Next pass

    Me.lblCustCount.Caption = CStr(hitCount) & " match(es)"
    If hitCount > 0 Then
        Me.lstCustomers.ListIndex = 0
        UpdatePreviewFromSelection
    Else
        Me.lblCustDetails.Caption = "No matching customer found. Try fewer characters."
    End If
    Exit Sub
ErrHandler:
    Me.lblCustErr.Caption = "Search error: " & Err.Description
End Sub

Private Sub UpdatePreviewFromSelection()
    On Error Resume Next
    Dim idx As Long
    idx = Me.lstCustomers.ListIndex
    If idx < 0 Then Exit Sub
    Dim selId As String
    selId = Trim(CStr(Me.lstCustomers.List(idx, 0)))
    Dim i As Long
    For i = 1 To mCount
        If mIds(i) = selId Then
            Me.lblCustDetails.Caption = "Addr: " & IIf(mAddrs(i) <> "", mAddrs(i), "-") & _
                "  |  VAT: " & Format(mVats(i) * 100, "0.0") & "%  •  IT: " & Format(mITs(i) * 100, "0.0") & "%  •  Due: " & Format(mDues(i), "#,##0.00")
            Exit For
        End If
    Next i
End Sub

Private Sub txtQuery_Change()
    RefreshMatches Me.txtQuery.Text
End Sub

Private Sub lstCustomers_Click()
    UpdatePreviewFromSelection
End Sub

Private Sub lstCustomers_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnApplyCust_Click
End Sub

Private Sub btnApplyCust_Click()
    On Error GoTo ErrHandler
    Dim idx As Long
    idx = Me.lstCustomers.ListIndex
    If idx < 0 Then
        Me.lblCustErr.Caption = "Please select a customer from the list."
        Exit Sub
    End If
    Dim selId As String
    selId = Trim(CStr(Me.lstCustomers.List(idx, 0)))
    Unload Me
    modAutoBill.ApplyCustomerToCreditMemo selId
    Exit Sub
ErrHandler:
    Me.lblCustErr.Caption = "Apply error: " & Err.Description
End Sub

Private Sub btnCloseCust_Click()
    Unload Me
End Sub
'''

FRM_SAME_MONTH_CHOICE_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    Me.lblSameSub.Caption = "Customer: " & modAutoBill.gSameMonthCustLabel & "   |   Bill Month: " & modAutoBill.gSameMonthLabel
    Me.lstExistingBills.Clear
    If IsArray(modAutoBill.gSameMonthMemoList) Then
        Dim r As Long, rIdx As Long
        For r = LBound(modAutoBill.gSameMonthMemoList, 1) To UBound(modAutoBill.gSameMonthMemoList, 1)
            Me.lstExistingBills.AddItem CStr(modAutoBill.gSameMonthMemoList(r, 0))
            rIdx = Me.lstExistingBills.ListCount - 1
            Me.lstExistingBills.List(rIdx, 1) = CStr(modAutoBill.gSameMonthMemoList(r, 1))
            Me.lstExistingBills.List(rIdx, 2) = CStr(modAutoBill.gSameMonthMemoList(r, 2))
            Me.lstExistingBills.List(rIdx, 3) = CStr(modAutoBill.gSameMonthMemoList(r, 3))
            Me.lstExistingBills.List(rIdx, 4) = CStr(modAutoBill.gSameMonthMemoList(r, 4))
        Next r
        If Me.lstExistingBills.ListCount > 0 Then
            Me.lstExistingBills.ListIndex = Me.lstExistingBills.ListCount - 1
        End If
    End If
    Exit Sub
ErrHandler:
End Sub

Private Sub btnMergeExisting_Click()
    Dim idx As Long
    idx = Me.lstExistingBills.ListIndex
    If idx < 0 Then
        MsgBox "Please select an existing bill from the list to merge into.", vbExclamation, "Select Existing Bill"
        Exit Sub
    End If
    modAutoBill.gSameMonthSelectedMemo = Trim(CStr(Me.lstExistingBills.List(idx, 0)))
    modAutoBill.gSameMonthAction = "MERGE"
    Unload Me
End Sub

Private Sub lstExistingBills_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnMergeExisting_Click
End Sub

Private Sub btnCreateNew_Click()
    modAutoBill.gSameMonthSelectedMemo = ""
    modAutoBill.gSameMonthAction = "NEW"
    Unload Me
End Sub

Private Sub btnChoiceCancel_Click()
    modAutoBill.gSameMonthSelectedMemo = ""
    modAutoBill.gSameMonthAction = "CANCEL"
    Unload Me
End Sub
'''

PAYMENT_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Row >= 7 And Target.Column = 5 Then
        If Not modSecurity.HasPermission("Can_Payments") Then
            Cancel = True
            Exit Sub
        End If
        Cancel = True
        If Trim(CStr(Me.Cells(Target.Row, 4).Value & "")) <> "" Then
            modAutoBill.PickDateForCell Target
        Else
            modAccounting.OpenPaymentEntryBox
        End If
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error in Payment Date Picker: " & Err.Description, vbExclamation, "Payment Register"
End Sub
'''

FRM_PAYMENT_ENTRY_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler
    Me.txtPayDate.Text = Format(Date, "dd-mmm-yyyy")
    Me.txtITDed.Text = "0"

    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")
    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")

    Me.cboCustomer.Clear
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            Dim cId As String, cNm As String
            cId = Trim(CStr(tbl.DataBodyRange.Cells(r, 1).Value & ""))
            cNm = Trim(CStr(tbl.DataBodyRange.Cells(r, 3).Value & ""))
            If cId <> "" And cNm <> "" Then
                Me.cboCustomer.AddItem cId & " - " & cNm
            End If
        Next r
    End If

    With Me.cboMode
        .Clear
        .AddItem "Cash"
        .AddItem "Cheque"
        .AddItem "Bank Transfer"
        .Value = "Cash"
    End With
    UpdateChequeState
    UpdateCustomerDuePreview
    Exit Sub
ErrHandler:
    ' Non-fatal init guard
End Sub

Private Sub cboCustomer_Change()
    UpdateCustomerDuePreview
End Sub

Private Sub cboCustomer_Click()
    UpdateCustomerDuePreview
End Sub

Private Sub UpdateCustomerDuePreview()
    On Error Resume Next
    Dim custPick As String, custIdStr As String
    custPick = Trim(CStr(Me.cboCustomer.Value & ""))
    If custPick = "" Then
        Me.lblCustDue.ForeColor = RGB(71, 85, 105)
        Me.lblCustDue.Caption = "Current Customer Due: (select customer)"
        Exit Sub
    End If
    If InStr(custPick, " - ") > 0 Then
        custIdStr = Trim(Left(custPick, InStr(custPick, " - ") - 1))
    Else
        custIdStr = custPick
    End If
    Dim cNm As String, cSt As String
    If Not modAccounting.GetCustomerMasterInfo(custIdStr, cNm, cSt) Then
        Me.lblCustDue.ForeColor = RGB(185, 28, 28)
        Me.lblCustDue.Caption = "Customer ID not found in Customer Master"
        Exit Sub
    End If
    Dim curDue As Double
    curDue = modAccounting.GetCustomerCurrentDue(custIdStr)
    If curDue > 0.01 Then
        Me.lblCustDue.ForeColor = RGB(180, 83, 9)
        Me.lblCustDue.Caption = "Current Due: " & Format(curDue, "#,##0.00") & IIf(StrComp(cSt, "Inactive", vbTextCompare) = 0, "  [INACTIVE]", "")
    ElseIf curDue < -0.01 Then
        Me.lblCustDue.ForeColor = RGB(5, 150, 105)
        Me.lblCustDue.Caption = "Advance Balance: " & Format(Abs(curDue), "#,##0.00") & IIf(StrComp(cSt, "Inactive", vbTextCompare) = 0, "  [INACTIVE]", "")
    Else
        Me.lblCustDue.ForeColor = RGB(5, 150, 105)
        Me.lblCustDue.Caption = "Current Due: 0.00 (Settled)" & IIf(StrComp(cSt, "Inactive", vbTextCompare) = 0, "  [INACTIVE]", "")
    End If
End Sub

Private Sub cboMode_Change()
    UpdateChequeState
End Sub

Private Sub UpdateChequeState()
    Dim m As String
    m = LCase(Trim(CStr(Me.cboMode.Value & "")))
    If m = "cheque" Or m = "bank transfer" Then
        Me.txtChequeNo.Enabled = True
        Me.txtChequeNo.BackColor = RGB(254, 249, 195)
        Me.txtBankName.Enabled = True
        Me.txtBankName.BackColor = RGB(254, 249, 195)
    Else
        Me.txtChequeNo.Enabled = False
        Me.txtChequeNo.BackColor = RGB(238, 242, 246)
        Me.txtChequeNo.Text = ""
        Me.txtBankName.Enabled = True
        Me.txtBankName.BackColor = RGB(255, 255, 255)
    End If
End Sub

Private Sub btnPayDatePick_Click()
    On Error Resume Next
    Dim initDt As Variant, res As Variant
    If IsDate(Me.txtPayDate.Text) Then initDt = CDate(Me.txtPayDate.Text) Else initDt = Date
    res = modAutoBill.PickDateValue(initDt)
    If Not IsEmpty(res) And IsDate(res) Then
        Me.txtPayDate.Text = Format(CDate(res), "dd-mmm-yyyy")
    End If
End Sub

Private Sub btnSavePay_Click()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Payments") Then Exit Sub

    Dim dtStr As String
    dtStr = Trim(Me.txtPayDate.Text)
    If Not IsDate(dtStr) Then
        MsgBox "Please enter a valid Payment Date (e.g. 16-Dec-2026).", vbExclamation, "Validation"
        Me.txtPayDate.SetFocus
        Exit Sub
    End If
    Dim payDt As Date
    payDt = CDate(dtStr)

    Dim custPick As String, custIdStr As String
    custPick = Trim(CStr(Me.cboCustomer.Value & ""))
    If custPick = "" Then
        MsgBox "Please select a Customer.", vbExclamation, "Validation"
        Me.cboCustomer.SetFocus
        Exit Sub
    End If
    If InStr(custPick, " - ") > 0 Then
        custIdStr = Trim(Left(custPick, InStr(custPick, " - ") - 1))
    Else
        custIdStr = custPick
    End If
    If Not IsNumeric(custIdStr) Then
        MsgBox "Invalid Customer ID '" & custIdStr & "'. Please select from the list.", vbExclamation, "Validation"
        Me.cboCustomer.SetFocus
        Exit Sub
    End If

    Dim cNameCheck As String, cStatCheck As String
    If Not modAccounting.GetCustomerMasterInfo(custIdStr, cNameCheck, cStatCheck) Then
        MsgBox "Customer ID '" & custIdStr & "' does not exist in 08_Customer_Master." & vbCrLf & _
               "Please add the customer first before posting a payment.", vbExclamation, "Unknown Customer"
        Me.cboCustomer.SetFocus
        Exit Sub
    End If
    If StrComp(cStatCheck, "Inactive", vbTextCompare) = 0 Then
        If MsgBox("Customer '" & cNameCheck & "' (ID: " & custIdStr & ") is marked Inactive." & vbCrLf & _
                  "Do you still want to record this payment?", vbYesNo + vbExclamation + vbDefaultButton2, "Inactive Customer") <> vbYes Then
            Exit Sub
        End If
    End If

    Dim payMode As String
    payMode = Trim(CStr(Me.cboMode.Value & ""))
    If payMode = "" Then payMode = "Cash"

    Dim amtStr As String, itStr As String
    amtStr = Replace(Trim(Me.txtAmount.Text), ",", "")
    itStr = Replace(Trim(Me.txtITDed.Text), ",", "")
    If amtStr = "" Then amtStr = "0"
    If itStr = "" Then itStr = "0"
    If Not IsNumeric(amtStr) Or Not IsNumeric(itStr) Then
        MsgBox "Please enter valid numeric amounts for Amount Received / IT Deduction.", vbExclamation, "Validation"
        Me.txtAmount.SetFocus
        Exit Sub
    End If
    Dim payAmt As Double, itDed As Double
    payAmt = CDbl(amtStr)
    itDed = CDbl(itStr)
    If payAmt < 0 Or itDed < 0 Or (payAmt <= 0 And itDed <= 0) Then
        MsgBox "Please enter Amount Received (> 0) or IT Deduction (> 0).", vbExclamation, "Validation"
        Me.txtAmount.SetFocus
        Exit Sub
    End If

    Dim chqNo As String, bnkName As String, remTxt As String
    chqNo = Trim(Me.txtChequeNo.Text)
    bnkName = Trim(Me.txtBankName.Text)
    remTxt = Trim(Me.txtDesc.Text)

    If StrComp(payMode, "Cheque", vbTextCompare) = 0 And chqNo = "" Then
        MsgBox "Please enter Cheque No. for Cheque payment.", vbExclamation, "Validation"
        Me.txtChequeNo.SetFocus
        Exit Sub
    End If

    Dim wsPay As Worksheet
    Set wsPay = ThisWorkbook.Worksheets("11_Payment_Register")
    Dim tbl As ListObject
    Set tbl = wsPay.ListObjects("tblPayments")

    If chqNo <> "" And Not tbl.DataBodyRange Is Nothing Then
        Dim rDup As Long
        For rDup = 1 To tbl.DataBodyRange.Rows.Count
            Dim existChq As String
            existChq = Trim(CStr(tbl.DataBodyRange.Cells(rDup, 6).Value & ""))
            If existChq <> "" And StrComp(existChq, chqNo, vbTextCompare) = 0 Then
                Dim dupRec As String
                dupRec = Trim(CStr(tbl.DataBodyRange.Cells(rDup, 1).Value & ""))
                MsgBox "Duplicate Cheque / Ref No. '" & chqNo & "' already exists on Receipt " & dupRec & "." & vbCrLf & _
                       "Payment blocked to prevent double entry.", vbExclamation, "Duplicate Cheque / Ref No."
                Me.txtChequeNo.SetFocus
                Exit Sub
            End If
        Next rDup
    End If

    Dim curDue As Double
    curDue = modAccounting.GetCustomerCurrentDue(custIdStr)
    If (payAmt + itDed) > (curDue + 0.01) Then
        If MsgBox("Total collection (" & Format(payAmt + itDed, "#,##0.00") & ") exceeds " & cNameCheck & _
                  "'s current due (" & Format(curDue, "#,##0.00") & ") by " & Format((payAmt + itDed) - curDue, "#,##0.00") & "." & vbCrLf & _
                  "Record as advance / overpayment anyway?", vbYesNo + vbExclamation + vbDefaultButton2, "Confirm Over-Collection") <> vbYes Then
            Exit Sub
        End If
    End If

    Dim wasProt As Boolean
    wasProt = wsPay.ProtectContents
    If wasProt Then wsPay.Unprotect modSecurity.SHEET_PASS()

    Dim recNo As String
    recNo = modAccounting.GetNextReceiptNo(payDt)

    Dim lr As ListRow
    If Not tbl.DataBodyRange Is Nothing Then
        If tbl.ListRows.Count = 1 And Trim(CStr(tbl.DataBodyRange.Cells(1, 1).Value & "")) = "" Then
            Set lr = tbl.ListRows(1)
        Else
            Set lr = tbl.ListRows.Add
        End If
    Else
        Set lr = tbl.ListRows.Add
    End If
    Dim rowNum As Long
    rowNum = lr.Range.Row

    lr.Range.Cells(1, 1).Value = recNo
    lr.Range.Cells(1, 2).NumberFormat = "dd-mmm-yyyy"
    lr.Range.Cells(1, 2).Value = payDt
    lr.Range.Cells(1, 3).NumberFormat = "0"
    lr.Range.Cells(1, 3).Value = CLng(Val(custIdStr))
    lr.Range.Cells(1, 4).Formula = "=IF(F" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$F$11:$F$502,MATCH(F" & rowNum & ",'08_Customer_Master'!$D$11:$D$502,0)),""Unknown""))"
    lr.Range.Cells(1, 5).Value = payMode
    lr.Range.Cells(1, 6).NumberFormat = "@"
    lr.Range.Cells(1, 6).Value = chqNo
    lr.Range.Cells(1, 7).Value = bnkName
    lr.Range.Cells(1, 8).Value = remTxt
    lr.Range.Cells(1, 9).NumberFormat = "#,##0.00"
    lr.Range.Cells(1, 9).HorizontalAlignment = xlRight
    lr.Range.Cells(1, 9).Value = payAmt
    lr.Range.Cells(1, 10).Value = modAccounting.GetActiveOperator()
    lr.Range.Cells(1, 11).NumberFormat = "#,##0.00"
    lr.Range.Cells(1, 11).HorizontalAlignment = xlRight
    lr.Range.Cells(1, 11).Value = itDed
    lr.Range.Locked = True
    lr.Range.FormulaHidden = True

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsPay
    End If

    modSecurity.LogAudit "Payments", "PAYMENT_RECEIVED", recNo & " | Cust:" & custIdStr & " | Mode:" & payMode & " | Amt:" & Format(payAmt, "#,##0.00") & " | IT:" & Format(itDed, "#,##0.00")
    modBackupVersion.SafeAutoSaveWorkbook

    If ActiveSheet.Name = "12_Customer_Ledger" Then
        modAccounting.GenerateCustomerLedger CLng(Val(custIdStr))
    ElseIf ActiveSheet.Name = "13_Due_Report" Then
        modAccounting.RefreshDueReport
    End If

    Application.Calculate
    UpdateCustomerDuePreview
    Me.lblPayStatus.ForeColor = RGB(5, 150, 105)
    Me.lblPayStatus.Caption = "Saved: " & recNo & " (Rec: " & Format(payAmt, "#,##0.00") & ", IT: " & Format(itDed, "#,##0.00") & ")"
    Me.txtAmount.Text = ""
    Me.txtITDed.Text = "0"
    Me.txtChequeNo.Text = ""
    Me.txtBankName.Text = ""
    Me.txtDesc.Text = ""

    MsgBox "Payment Receipt Saved!" & vbCrLf & _
           "Receipt No: " & recNo & vbCrLf & _
           "Amount Received: " & Format(payAmt, "#,##0.00") & vbCrLf & _
           "IT Deduction: " & Format(itDed, "#,##0.00"), vbInformation, "Payment Saved"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsPay Is Nothing And wasProt And Not wsPay.ProtectContents Then
        modSecurity.ProtectSheetUIOnly wsPay
    End If
    MsgBox "Error saving payment (" & Err.Number & "): " & Err.Description, vbCritical, "Save Payment Error"
End Sub

Private Sub btnClosePay_Click()
    Unload Me
End Sub
'''

FRM_UPDATE_CENTER_VBA = r'''Option Explicit

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.lblUpdVersions.Caption = "Current: " & modBackupVersion.APP_VERSION & "   ->   New Release: " & modBackupVersion.gUpdLatestVer & _
                                IIf(modBackupVersion.gUpdReleaseDate <> "", "  (" & modBackupVersion.gUpdReleaseDate & ")", "")
    Me.lblUpdSource.Caption = "Manifest: " & modBackupVersion.gUpdManifestSource
    If Trim(modBackupVersion.gUpdChangelog) <> "" Then
        Me.txtChangelog.Text = modBackupVersion.gUpdChangelog
    Else
        Me.txtChangelog.Text = "- General stability, performance and security enhancements."
    End If
    Me.lblSupportNote.Caption = "Offline / Manual Help? BuildX Support WhatsApp: " & modBackupVersion.SUPPORT_WHATSAPP
    Me.lblUpdStatus.Caption = "Click 'Backup & Download Update' to save release to Updates\ (open workbook is never overwritten)."
    Me.lblUpdStatus.ForeColor = RGB(71, 85, 105)
    Me.btnDownloadUpdate.Enabled = (Trim(modBackupVersion.gUpdDownloadUrl) <> "")
    Me.btnLaunchRunner.Enabled = False
End Sub

Private Sub btnDownloadUpdate_Click()
    On Error GoTo ErrHandler
    Me.lblUpdStatus.Caption = "Creating safety backup in Backups\ and downloading update to Updates\..."
    Me.lblUpdStatus.ForeColor = RGB(180, 83, 9)
    Me.Repaint

    Dim savedPath As String
    savedPath = modBackupVersion.DownloadUpdateToFolder(modBackupVersion.gUpdDownloadUrl, modBackupVersion.gUpdLatestVer, False)
    If savedPath = "" Then
        Me.lblUpdStatus.Caption = "Download incomplete. " & modBackupVersion.gUpdLastError & " (WhatsApp: " & modBackupVersion.SUPPORT_WHATSAPP & ")"
        Me.lblUpdStatus.ForeColor = RGB(185, 28, 28)
        Exit Sub
    End If

    Me.lblUpdStatus.ForeColor = RGB(5, 150, 105)
    Me.lblUpdStatus.Caption = "Saved to: " & savedPath & IIf(modBackupVersion.gUpdRunnerPath <> "", vbCrLf & "Ready: Updates\Update_Runner.vbs (pre-update backup safe in Backups\).", "")
    Me.btnDownloadUpdate.Enabled = False
    Me.btnLaunchRunner.Enabled = (Trim(modBackupVersion.gUpdRunnerPath) <> "")
    MsgBox "Release package downloaded safely!" & vbCrLf & vbCrLf & _
           "Saved Package: " & savedPath & vbCrLf & _
           "Pre-Update Backup: Backups\BuildX_Pump_Manager_LATEST_BACKUP.xlsm" & vbCrLf & vbCrLf & _
           "Next: Click 'Launch Update_Runner.vbs' (or open the new workbook from Updates\ and run Settings -> Import Old Data / ImportDataFromPreviousVersion).", _
           vbInformation, "BuildX Release Downloader"
    Exit Sub
ErrHandler:
    Me.lblUpdStatus.Caption = "Error: " & Err.Description & " (WhatsApp: " & modBackupVersion.SUPPORT_WHATSAPP & ")"
    Me.lblUpdStatus.ForeColor = RGB(185, 28, 28)
End Sub

Private Sub btnLaunchRunner_Click()
    On Error Resume Next
    If MsgBox("Launch Update_Runner.vbs to open the new version and guide safe data migration (ImportDataFromPreviousVersion)?", vbYesNo + vbQuestion, "Launch Update Runner") = vbYes Then
        modBackupVersion.LaunchUpdateRunnerScript False
        Unload Me
    End If
End Sub

Private Sub btnCloseUpd_Click()
    Unload Me
End Sub
'''


# ---------------------------------------------------------------------------
# Shape & VBA Injection Helpers
# ---------------------------------------------------------------------------
def remove_shapes_by_prefix(ws, prefixes: tuple[str, ...]) -> None:
    """Idempotently remove existing shapes matching any given name prefix."""
    for idx in range(ws.Shapes.Count, 0, -1):
        shp = ws.Shapes.Item(idx)
        if any(shp.Name.startswith(p) for p in prefixes):
            shp.Delete()


def create_styled_button(
    ws,
    shape_name: str,
    caption: str,
    macro_name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: str,
    text_hex: str,
    border_hex: str | None = None,
    border_pt: float = 1.0,
    font_size: float = 10.0,
    bold: bool = True,
    align: int = 2,
    margin_left: float = 6.0,
    margin_right: float = 6.0,
    corner_radius: float = 0.20,
    placement: int = 2,
    print_object: bool = False,
) -> None:
    """Create a crisp modern rounded-rectangle macro button using exact BGR colors."""
    remove_shapes_by_prefix(ws, (shape_name,))
    shp = ws.Shapes.AddShape(5, left, top, width, height)  # msoShapeRoundedRectangle=5
    shp.Name = shape_name
    if macro_name:
        shp.OnAction = macro_name
    shp.Placement = placement
    try:
        shp.DrawingObject.PrintObject = print_object
    except Exception:
        pass

    if shp.Adjustments.Count >= 1:
        shp.Adjustments.SetItem(1, corner_radius) if hasattr(shp.Adjustments, "SetItem") else shp.Adjustments.__setitem__(1, corner_radius)

    shp.Fill.Visible = -1
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = bgr(fill_hex)

    if border_hex:
        shp.Line.Visible = -1
        shp.Line.ForeColor.RGB = bgr(border_hex)
        shp.Line.Weight = border_pt
    else:
        shp.Line.Visible = 0

    # Soft Neumorphic 3D Tactile Bevel & Drop Shadow
    try:
        shp.ThreeD.BevelTopType = 1  # msoBevelCircle
        shp.ThreeD.BevelTopInset = 3.0
        shp.ThreeD.BevelTopDepth = 2.5
    except Exception:
        pass
    try:
        shp.Shadow.Visible = -1
        shp.Shadow.Type = 21
        shp.Shadow.OffsetX = 1.5
        shp.Shadow.OffsetY = 2.5
        shp.Shadow.Blur = 5.0
        shp.Shadow.Transparency = 0.78
    except Exception:
        pass

    tf = shp.TextFrame2
    tf.VerticalAnchor = 3  # msoAnchorMiddle
    tf.WordWrap = 0
    tf.MarginLeft = margin_left
    tf.MarginRight = margin_right
    tf.MarginTop = 1
    tf.MarginBottom = 1

    tr = tf.TextRange
    tr.Text = caption
    tr.ParagraphFormat.Alignment = align
    tr.Font.Name = "Calibri"
    tr.Font.Size = font_size
    tr.Font.Bold = -1 if bold else 0
    tr.Font.Fill.ForeColor.RGB = bgr(text_hex)


def add_button_over_range(
    ws,
    cell_range_str: str,
    shape_name: str,
    caption: str,
    macro_name: str,
    fill_hex: str,
    text_hex: str = PURE_WHITE,
    border_hex: str | None = None,
    border_pt: float = 1.25,
    font_size: float = 10.0,
    print_object: bool = False,
) -> None:
    """Clear placeholder cell styling and draw a rounded-rectangle button over cell_range_str."""
    rng = ws.Range(cell_range_str)
    rng.ClearContents()
    rng.Interior.Pattern = -4142
    rng.Borders.LineStyle = -4142

    pad_x, pad_y = 1.5, 1.0
    create_styled_button(
        ws=ws,
        shape_name=shape_name,
        caption=caption,
        macro_name=macro_name,
        left=float(rng.Left) + pad_x,
        top=float(rng.Top) + pad_y,
        width=max(10.0, float(rng.Width) - 2 * pad_x),
        height=max(10.0, float(rng.Height) - 2 * pad_y),
        fill_hex=fill_hex,
        text_hex=text_hex,
        border_hex=border_hex,
        border_pt=border_pt,
        font_size=font_size,
        bold=True,
        align=2,
        corner_radius=0.22,
        placement=2,
        print_object=print_object,
    )


def add_sidebar_label(ws, shape_name: str, text: str, left: float, top: float, width: float) -> None:
    """Add a crisp transparent section label in the navigation sidebar."""
    remove_shapes_by_prefix(ws, (shape_name,))
    shp = ws.Shapes.AddShape(1, left, top, width, 14.0)
    shp.Name = shape_name
    shp.Placement = 2
    shp.Fill.Visible = 0
    shp.Line.Visible = 0
    tf = shp.TextFrame2
    tf.VerticalAnchor = 4
    tf.WordWrap = 0
    tf.MarginLeft = 4
    tf.MarginRight = 2
    tf.MarginTop = 0
    tf.MarginBottom = 1
    tr = tf.TextRange
    tr.Text = text
    tr.ParagraphFormat.Alignment = 1
    tr.Font.Name = "Calibri"
    tr.Font.Size = 8.0
    tr.Font.Bold = -1
    tr.Font.Fill.ForeColor.RGB = bgr(MUTED_SLATE)


def inject_or_replace_module(vb_proj, module_name: str, code: str) -> None:
    """Create or replace a standard VBA module in VBProject."""
    comp = None
    for c in vb_proj.VBComponents:
        if c.Name == module_name:
            comp = c
            break
    if comp is None:
        comp = vb_proj.VBComponents.Add(1)
        comp.Name = module_name
    else:
        cm = comp.CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
    comp.CodeModule.AddFromString(code)


def inject_code_into_component(vb_proj, component_name: str, code: str) -> None:
    """Replace VBA code in an existing worksheet or ThisWorkbook component."""
    comp = vb_proj.VBComponents(component_name)
    cm = comp.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(code)


def build_item_entry_form(vb_proj) -> None:
    """Programmatically create frmItemEntry MSForms UserForm and inject its VBA code."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmItemEntry":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)  # vbext_ct_MSForm
    uf.Name = "frmItemEntry"
    uf.Properties("Caption").Value = "Product Item Entry — M/S Sarker Brothers"
    uf.Properties("Width").Value = 340
    uf.Properties("Height").Value = 275
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0  # fmBackStyleTransparent
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    def add_txt(name: str, left: float, top: float, width: float, height: float, tab_idx: int):
        c = des.Controls.Add("Forms.TextBox.1", name)
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackColor = bgr(PURE_WHITE)
        c.ForeColor = bgr(DEEP_SLATE)
        c.Font.Name = "Calibri"
        c.Font.Size = 10
        c.TabIndex = tab_idx
        return c

    add_lbl("lblHeader", "ADD / UPDATE BILL ITEM", 16, 12, 300, 18, size=11.0, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblCode", "Product Code", 16, 40, 85, 14)
    add_txt("txtCode", 16, 56, 85, 22, tab_idx=1)

    add_lbl("lblProduct", "Product Name (Searchable)", 112, 40, 204, 14)
    cbo = des.Controls.Add("Forms.ComboBox.1", "cboProduct")
    cbo.Left = 112
    cbo.Top = 56
    cbo.Width = 204
    cbo.Height = 22
    cbo.BackColor = bgr(PURE_WHITE)
    cbo.ForeColor = bgr(DEEP_SLATE)
    cbo.Font.Name = "Calibri"
    cbo.Font.Size = 10
    cbo.MatchEntry = 1  # fmMatchEntryComplete
    cbo.Style = 0       # fmStyleDropDownCombo
    cbo.TabIndex = 2

    add_lbl("lblDesc", "Description / Slip Ref (Optional)", 16, 88, 300, 14)
    add_txt("txtDesc", 16, 104, 300, 22, tab_idx=3)

    add_lbl("lblQty", "Quantity", 16, 136, 142, 14)
    add_txt("txtQty", 16, 152, 142, 22, tab_idx=4)

    add_lbl("lblPrice", "Unit Price", 174, 136, 142, 14)
    add_txt("txtPrice", 174, 152, 142, 22, tab_idx=5)

    add_lbl("lblStatus", "", 16, 182, 300, 16, size=8.5, bold=False, color_hex=EMERALD_TEXT)

    btn_add = des.Controls.Add("Forms.CommandButton.1", "btnAdd")
    btn_add.Caption = "+ Add / Update Item"
    btn_add.Left = 16
    btn_add.Top = 206
    btn_add.Width = 184
    btn_add.Height = 28
    btn_add.BackColor = bgr(BUILDX_ORANGE)
    btn_add.ForeColor = bgr(PURE_WHITE)
    btn_add.Font.Name = "Calibri"
    btn_add.Font.Size = 10
    btn_add.Font.Bold = True
    btn_add.Default = True
    btn_add.TabIndex = 6

    btn_close = des.Controls.Add("Forms.CommandButton.1", "btnClose")
    btn_close.Caption = "Close Entry"
    btn_close.Left = 210
    btn_close.Top = 206
    btn_close.Width = 106
    btn_close.Height = 28
    btn_close.BackColor = bgr(PURE_WHITE)
    btn_close.ForeColor = bgr(SLATE_700)
    btn_close.Font.Name = "Calibri"
    btn_close.Font.Size = 9.5
    btn_close.Font.Bold = True
    btn_close.Cancel = True
    btn_close.TabIndex = 7

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_ITEM_ENTRY_VBA)


def build_payment_entry_form(vb_proj) -> None:
    """Programmatically create frmPaymentEntry MSForms UserForm for Cash/Cheque/Bank receipts."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmPaymentEntry":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)  # vbext_ct_MSForm
    uf.Name = "frmPaymentEntry"
    uf.Properties("Caption").Value = "Receive Customer Payment — Cash / Cheque"
    uf.Properties("Width").Value = 360
    uf.Properties("Height").Value = 358
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    def add_txt(name: str, left: float, top: float, width: float, height: float, tab_idx: int):
        c = des.Controls.Add("Forms.TextBox.1", name)
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackColor = bgr(INPUT_YELLOW)
        c.ForeColor = bgr(DEEP_SLATE)
        c.Font.Name = "Calibri"
        c.Font.Size = 10
        c.TabIndex = tab_idx
        return c

    add_lbl("lblPayHeader", "RECEIVE CUSTOMER PAYMENT", 16, 10, 320, 18, size=11.0, bold=True, color_hex=DEEP_SLATE)

    add_lbl("lblPayDate", "Payment Date", 16, 36, 112, 14)
    add_txt("txtPayDate", 16, 52, 78, 22, tab_idx=1)

    btn_pd = des.Controls.Add("Forms.CommandButton.1", "btnPayDatePick")
    btn_pd.Caption = "Pick"
    btn_pd.Left = 96
    btn_pd.Top = 52
    btn_pd.Width = 32
    btn_pd.Height = 22
    btn_pd.BackColor = bgr(BUILDX_ORANGE_SOFT)
    btn_pd.ForeColor = bgr(BUILDX_ORANGE)
    btn_pd.Font.Name = "Calibri"
    btn_pd.Font.Size = 8.5
    btn_pd.Font.Bold = True
    btn_pd.TabStop = False

    add_lbl("lblPayMode", "Payment Mode", 138, 36, 198, 14)
    cbo_m = des.Controls.Add("Forms.ComboBox.1", "cboMode")
    cbo_m.Left = 138
    cbo_m.Top = 52
    cbo_m.Width = 198
    cbo_m.Height = 22
    cbo_m.BackColor = bgr(INPUT_YELLOW)
    cbo_m.ForeColor = bgr(DEEP_SLATE)
    cbo_m.Font.Name = "Calibri"
    cbo_m.Font.Size = 10
    cbo_m.Style = 2  # fmStyleDropDownList
    cbo_m.TabIndex = 2

    add_lbl("lblPayCust", "Customer (ID - Name)", 16, 82, 320, 14)
    cbo_c = des.Controls.Add("Forms.ComboBox.1", "cboCustomer")
    cbo_c.Left = 16
    cbo_c.Top = 98
    cbo_c.Width = 320
    cbo_c.Height = 22
    cbo_c.BackColor = bgr(INPUT_YELLOW)
    cbo_c.ForeColor = bgr(DEEP_SLATE)
    cbo_c.Font.Name = "Calibri"
    cbo_c.Font.Size = 10
    cbo_c.MatchEntry = 1
    cbo_c.Style = 0
    cbo_c.TabIndex = 3

    add_lbl("lblCustDue", "Current Customer Due: (select customer)", 16, 124, 320, 16, size=8.5, bold=True, color_hex=SLATE_700)

    add_lbl("lblChequeNo", "Cheque / Ref No.", 16, 148, 152, 14)
    add_txt("txtChequeNo", 16, 164, 152, 22, tab_idx=4)

    add_lbl("lblBankName", "Bank Name", 180, 148, 156, 14)
    add_txt("txtBankName", 180, 164, 156, 22, tab_idx=5)

    add_lbl("lblAmount", "Amount Received", 16, 194, 105, 14)
    add_txt("txtAmount", 16, 210, 105, 22, tab_idx=6)

    add_lbl("lblITDed", "IT Deduction", 128, 194, 88, 14)
    add_txt("txtITDed", 128, 210, 88, 22, tab_idx=7)

    add_lbl("lblDesc", "Description / Remarks", 224, 194, 112, 14)
    add_txt("txtDesc", 224, 210, 112, 22, tab_idx=8)

    add_lbl("lblPayStatus", "", 16, 242, 320, 16, size=8.5, bold=False, color_hex=EMERALD_TEXT)

    btn_save = des.Controls.Add("Forms.CommandButton.1", "btnSavePay")
    btn_save.Caption = "Save Receipt"
    btn_save.Left = 16
    btn_save.Top = 268
    btn_save.Width = 196
    btn_save.Height = 28
    btn_save.BackColor = bgr(BUILDX_ORANGE)
    btn_save.ForeColor = bgr(PURE_WHITE)
    btn_save.Font.Name = "Calibri"
    btn_save.Font.Size = 10
    btn_save.Font.Bold = True
    btn_save.Default = True
    btn_save.TabIndex = 9

    btn_close = des.Controls.Add("Forms.CommandButton.1", "btnClosePay")
    btn_close.Caption = "Close"
    btn_close.Left = 222
    btn_close.Top = 268
    btn_close.Width = 114
    btn_close.Height = 28
    btn_close.BackColor = bgr(PURE_WHITE)
    btn_close.ForeColor = bgr(SLATE_700)
    btn_close.Font.Name = "Calibri"
    btn_close.Font.Size = 9.5
    btn_close.Font.Bold = True
    btn_close.Cancel = True
    btn_close.TabIndex = 10

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_PAYMENT_ENTRY_VBA)


def build_login_form(vb_proj, base_dir: Optional[Path] = None, excel=None) -> Optional[Path]:
    """Programmatically create frmLogin MSForms UserForm with prominent BuildX Pump Manager logo, taglines, and Remember User ID."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmLogin":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmLogin"
    uf.Properties("Caption").Value = f"{SOFTWARE_NAME} — Secure Login"
    uf.Properties("Width").Value = 412
    uf.Properties("Height").Value = 442
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    hdr_bg = des.Controls.Add("Forms.Label.1", "lblBannerBg")
    hdr_bg.Caption = ""
    hdr_bg.Left = 0
    hdr_bg.Top = 0
    hdr_bg.Width = 412
    hdr_bg.Height = 194
    hdr_bg.BackStyle = 1
    hdr_bg.BackColor = bgr(PURE_WHITE)

    logo_ctl = des.Controls.Add("Forms.Image.1", "imgBrandLogo")
    logo_ctl.Left = 68
    logo_ctl.Top = 6
    logo_ctl.Width = 260
    logo_ctl.Height = 130
    logo_ctl.PictureSizeMode = 3  # fmPictureSizeModeZoom (preserve aspect ratio)
    logo_ctl.PictureAlignment = 2  # fmPictureAlignmentCenter
    logo_ctl.BackStyle = 0
    logo_ctl.BorderStyle = 0

    resolved_root = base_dir if base_dir is not None else Path(__file__).resolve().parent
    logo_path = find_buildx_logo_image(resolved_root)
    if logo_path is not None and logo_path.exists():
        raw_bytes = logo_path.read_bytes()
        with Image.open(BytesIO(raw_bytes)) as raw_im:
            if raw_im.mode in ("RGBA", "LA") or (raw_im.mode == "P" and "transparency" in raw_im.info):
                rgba_im = raw_im.convert("RGBA")
                white_bg = Image.new("RGB", rgba_im.size, (255, 255, 255))
                white_bg.paste(rgba_im, mask=rgba_im.split()[3])
                clean_im = white_bg
            else:
                clean_im = raw_im.convert("RGB")
            clean_im.thumbnail((780, 390), Image.Resampling.LANCZOS)
            with tempfile.NamedTemporaryFile(delete=False, suffix=".bmp") as tf:
                clean_im.save(tf.name, format="BMP")
                bmp_path = tf.name

        loader_mod = None
        try:
            excel_app = excel if excel is not None else getattr(vb_proj, "Application", None)
            loader_mod = vb_proj.VBComponents.Add(1)
            loader_mod.Name = "zzTmpLoginLogoLoader"
            loader_mod.CodeModule.AddFromString(
                "Public Sub LoadLoginLogoTmp()\n"
                "    Dim c As Object\n"
                '    Set c = ThisWorkbook.VBProject.VBComponents("frmLogin").Designer.Controls("imgBrandLogo")\n'
                f'    Set c.Picture = stdole.LoadPicture("{bmp_path}")\n'
                "End Sub\n"
            )
            if excel_app is not None:
                excel_app.Run("zzTmpLoginLogoLoader.LoadLoginLogoTmp")
            print(f"  [LoginLogo] Embedded Buildx Logo from: {logo_path} ({len(raw_bytes)} bytes)", flush=True)
        finally:
            if loader_mod is not None:
                try:
                    vb_proj.VBComponents.Remove(loader_mod)
                except Exception:
                    pass
            try:
                os.remove(bmp_path)
            except Exception:
                pass

    accent = des.Controls.Add("Forms.Label.1", "lblBannerAccent")
    accent.Caption = ""
    accent.Left = 0
    accent.Top = 194
    accent.Width = 412
    accent.Height = 3
    accent.BackStyle = 1
    accent.BackColor = bgr(BUILDX_ORANGE)

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700, align: int = 1):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        c.TextAlign = align
        return c

    add_lbl("lblTitle", SOFTWARE_NAME, 14, 138, 368, 16, size=10.5, bold=True, color_hex=DEEP_SLATE, align=2)
    add_lbl("lblWelcome", SOFTWARE_TAGLINE, 14, 155, 368, 14, size=8.5, bold=True, color_hex=BUILDX_ORANGE, align=2)
    add_lbl("lblSub", f"{SOFTWARE_SUBTITLE}  •  M/S. Sarker Brothers  •  {APP_VERSION}", 14, 171, 368, 14, size=7.8, bold=False, color_hex=MUTED_SLATE, align=2)

    add_lbl("lblUser", "User ID", 28, 208, 340, 14)
    tu = des.Controls.Add("Forms.TextBox.1", "txtUser")
    tu.Left = 28
    tu.Top = 224
    tu.Width = 340
    tu.Height = 23
    tu.BackColor = bgr(INPUT_YELLOW)
    tu.ForeColor = bgr(DEEP_SLATE)
    tu.Font.Name = "Calibri"
    tu.Font.Size = 10
    tu.TabIndex = 1

    add_lbl("lblPass", "Password", 28, 255, 340, 14)
    tp = des.Controls.Add("Forms.TextBox.1", "txtPass")
    tp.Left = 28
    tp.Top = 271
    tp.Width = 340
    tp.Height = 23
    tp.BackColor = bgr(INPUT_YELLOW)
    tp.ForeColor = bgr(DEEP_SLATE)
    tp.Font.Name = "Calibri"
    tp.Font.Size = 10
    tp.PasswordChar = "*"
    tp.TabIndex = 2

    chk = des.Controls.Add("Forms.CheckBox.1", "chkRememberUser")
    chk.Caption = "Remember User ID"
    chk.Left = 28
    chk.Top = 301
    chk.Width = 180
    chk.Height = 18
    chk.BackStyle = 0
    chk.ForeColor = bgr(SLATE_700)
    chk.Font.Name = "Calibri"
    chk.Font.Size = 9
    chk.TabIndex = 3

    add_lbl("lblErr", "", 28, 323, 340, 16, size=8.5, bold=True, color_hex=CRIMSON_TEXT)

    b_in = des.Controls.Add("Forms.CommandButton.1", "btnLogin")
    b_in.Caption = "Login"
    b_in.Left = 28
    b_in.Top = 345
    b_in.Width = 226
    b_in.Height = 28
    b_in.BackColor = bgr(BUILDX_ORANGE)
    b_in.ForeColor = bgr(PURE_WHITE)
    b_in.Font.Name = "Calibri"
    b_in.Font.Size = 10
    b_in.Font.Bold = True
    b_in.Default = True
    b_in.TabIndex = 4

    b_ex = des.Controls.Add("Forms.CommandButton.1", "btnExit")
    b_ex.Caption = "Exit"
    b_ex.Left = 264
    b_ex.Top = 345
    b_ex.Width = 104
    b_ex.Height = 28
    b_ex.BackColor = bgr(PURE_WHITE)
    b_ex.ForeColor = bgr(SLATE_700)
    b_ex.Font.Name = "Calibri"
    b_ex.Font.Size = 9.5
    b_ex.Font.Bold = True
    b_ex.Cancel = True
    b_ex.TabIndex = 5

    sf = add_lbl("lblSupportFooter", "BuildX Engineering Ltd.  •  WhatsApp: 01711-370852", 14, 384, 368, 14, size=7.8, bold=False, color_hex=MUTED_SLATE, align=2)
    sf.Font.Italic = True

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_LOGIN_VBA)
    return logo_path


def build_change_password_form(vb_proj) -> None:
    """Programmatically create frmChangePassword MSForms UserForm."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmChangePassword":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmChangePassword"
    uf.Properties("Caption").Value = "Change Account Password"
    uf.Properties("Width").Value = 320
    uf.Properties("Height").Value = 275
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    def add_pw(name: str, top: float, tab_idx: int):
        c = des.Controls.Add("Forms.TextBox.1", name)
        c.Left = 16
        c.Top = top
        c.Width = 280
        c.Height = 22
        c.BackColor = bgr(INPUT_YELLOW)
        c.ForeColor = bgr(DEEP_SLATE)
        c.Font.Name = "Calibri"
        c.Font.Size = 10
        c.PasswordChar = "*"
        c.TabIndex = tab_idx
        return c

    add_lbl("lblChgHdr", "CHANGE MY PASSWORD", 16, 10, 280, 16, size=11.0, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblChgUser", "Active User:", 16, 28, 280, 14, size=8.5, bold=False, color_hex=MUTED_SLATE)

    add_lbl("lblOld", "Current Password", 16, 48, 280, 14)
    add_pw("txtOldPass", 64, 1)

    add_lbl("lblNew", "New Password (min 4 chars)", 16, 92, 280, 14)
    add_pw("txtNewPass", 108, 2)

    add_lbl("lblConf", "Confirm New Password", 16, 136, 280, 14)
    add_pw("txtConfPass", 152, 3)

    add_lbl("lblChgErr", "", 16, 180, 280, 16, size=8.5, bold=True, color_hex=CRIMSON_TEXT)

    b_save = des.Controls.Add("Forms.CommandButton.1", "btnChgSave")
    b_save.Caption = "Update Password"
    b_save.Left = 16
    b_save.Top = 204
    b_save.Width = 176
    b_save.Height = 26
    b_save.BackColor = bgr(BUILDX_ORANGE)
    b_save.ForeColor = bgr(PURE_WHITE)
    b_save.Font.Name = "Calibri"
    b_save.Font.Size = 9.5
    b_save.Font.Bold = True
    b_save.Default = True
    b_save.TabIndex = 4

    b_can = des.Controls.Add("Forms.CommandButton.1", "btnChgCancel")
    b_can.Caption = "Cancel"
    b_can.Left = 200
    b_can.Top = 204
    b_can.Width = 96
    b_can.Height = 26
    b_can.BackColor = bgr(PURE_WHITE)
    b_can.ForeColor = bgr(SLATE_700)
    b_can.Font.Name = "Calibri"
    b_can.Font.Size = 9.5
    b_can.Font.Bold = True
    b_can.Cancel = True
    b_can.TabIndex = 5

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_CHANGE_PASS_VBA)


def build_add_user_form(vb_proj) -> None:
    """Programmatically create frmAddUser MSForms UserForm for User Admin."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmAddUser":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmAddUser"
    uf.Properties("Caption").Value = "Add New System User — BuildX Security"
    uf.Properties("Width").Value = 330
    uf.Properties("Height").Value = 285
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    def add_txt(name: str, left: float, top: float, width: float, tab_idx: int, is_pw: bool = False):
        c = des.Controls.Add("Forms.TextBox.1", name)
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = 22
        c.BackColor = bgr(INPUT_YELLOW)
        c.ForeColor = bgr(DEEP_SLATE)
        c.Font.Name = "Calibri"
        c.Font.Size = 10
        if is_pw:
            c.PasswordChar = "*"
        c.TabIndex = tab_idx
        return c

    add_lbl("lblAddHdr", "ADD NEW USER & ACCESS PROFILE", 16, 10, 296, 16, size=11.0, bold=True, color_hex=DEEP_SLATE)

    add_lbl("lblAddUid", "User ID (no spaces)", 16, 36, 138, 14)
    add_txt("txtNewUserID", 16, 52, 138, 1)

    add_lbl("lblAddRole", "Role", 166, 36, 140, 14)
    cbo = des.Controls.Add("Forms.ComboBox.1", "cboRole")
    cbo.Left = 166
    cbo.Top = 52
    cbo.Width = 140
    cbo.Height = 22
    cbo.BackColor = bgr(INPUT_YELLOW)
    cbo.ForeColor = bgr(DEEP_SLATE)
    cbo.Font.Name = "Calibri"
    cbo.Font.Size = 10
    cbo.Style = 2
    cbo.TabIndex = 2

    add_lbl("lblAddFull", "Full Name", 16, 82, 290, 14)
    add_txt("txtFullName", 16, 98, 290, 3)

    add_lbl("lblAddPw", "Initial Password (min 4 chars)", 16, 128, 290, 14)
    add_txt("txtInitPass", 16, 144, 290, 4, is_pw=True)

    add_lbl("lblAddErr", "", 16, 174, 290, 16, size=8.5, bold=True, color_hex=CRIMSON_TEXT)

    b_save = des.Controls.Add("Forms.CommandButton.1", "btnAddSave")
    b_save.Caption = "Create User"
    b_save.Left = 16
    b_save.Top = 202
    b_save.Width = 184
    b_save.Height = 28
    b_save.BackColor = bgr(BUILDX_ORANGE)
    b_save.ForeColor = bgr(PURE_WHITE)
    b_save.Font.Name = "Calibri"
    b_save.Font.Size = 10
    b_save.Font.Bold = True
    b_save.Default = True
    b_save.TabIndex = 5

    b_can = des.Controls.Add("Forms.CommandButton.1", "btnAddCancel")
    b_can.Caption = "Cancel"
    b_can.Left = 208
    b_can.Top = 202
    b_can.Width = 98
    b_can.Height = 28
    b_can.BackColor = bgr(PURE_WHITE)
    b_can.ForeColor = bgr(SLATE_700)
    b_can.Font.Name = "Calibri"
    b_can.Font.Size = 9.5
    b_can.Font.Bold = True
    b_can.Cancel = True
    b_can.TabIndex = 6

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_ADD_USER_VBA)


def build_monthly_gen_form(vb_proj) -> None:
    """Programmatically create frmMonthlyBillGen MSForms UserForm for Month-End Auto Monthly Bill generation."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmMonthlyBillGen":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmMonthlyBillGen"
    uf.Properties("Caption").Value = "Month-End Auto Monthly Bill Generator"
    uf.Properties("Width").Value = 340
    uf.Properties("Height").Value = 235
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    add_lbl("lblGenHdr", "GENERATE MONTHLY BILL FROM DAILY LOG", 16, 10, 308, 16, size=10.5, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblGenSub", "Merges daily entries by Product into 03_Credit_Memo.", 16, 28, 308, 14, size=8.5, bold=False, color_hex=MUTED_SLATE)

    add_lbl("lblGenCust", "Select Customer", 16, 48, 300, 14)
    cbo_c = des.Controls.Add("Forms.ComboBox.1", "cboCust")
    cbo_c.Left = 16
    cbo_c.Top = 64
    cbo_c.Width = 300
    cbo_c.Height = 22
    cbo_c.BackColor = bgr(INPUT_YELLOW)
    cbo_c.ForeColor = bgr(DEEP_SLATE)
    cbo_c.Font.Name = "Calibri"
    cbo_c.Font.Size = 10
    cbo_c.MatchEntry = 1
    cbo_c.Style = 0
    cbo_c.TabIndex = 1

    add_lbl("lblGenYear", "Year", 16, 94, 142, 14)
    cbo_y = des.Controls.Add("Forms.ComboBox.1", "cboYear")
    cbo_y.Left = 16
    cbo_y.Top = 110
    cbo_y.Width = 142
    cbo_y.Height = 22
    cbo_y.BackColor = bgr(INPUT_YELLOW)
    cbo_y.ForeColor = bgr(DEEP_SLATE)
    cbo_y.Font.Name = "Calibri"
    cbo_y.Font.Size = 10
    cbo_y.Style = 2
    cbo_y.TabIndex = 2

    add_lbl("lblGenMonth", "Month", 170, 94, 146, 14)
    cbo_m = des.Controls.Add("Forms.ComboBox.1", "cboMonth")
    cbo_m.Left = 170
    cbo_m.Top = 110
    cbo_m.Width = 146
    cbo_m.Height = 22
    cbo_m.BackColor = bgr(INPUT_YELLOW)
    cbo_m.ForeColor = bgr(DEEP_SLATE)
    cbo_m.Font.Name = "Calibri"
    cbo_m.Font.Size = 10
    cbo_m.Style = 2
    cbo_m.TabIndex = 3

    chk = des.Controls.Add("Forms.CheckBox.1", "chkPendingOnly")
    chk.Caption = "Include only 'Pending Monthly' entries (uncheck to re-pull Billed)"
    chk.Left = 16
    chk.Top = 140
    chk.Width = 304
    chk.Height = 18
    chk.BackStyle = 0
    chk.ForeColor = bgr(SLATE_700)
    chk.Font.Name = "Calibri"
    chk.Font.Size = 8.5
    chk.Value = True
    chk.TabIndex = 4

    b_run = des.Controls.Add("Forms.CommandButton.1", "btnGenRun")
    b_run.Caption = "Generate Monthly Bill"
    b_run.Left = 16
    b_run.Top = 166
    b_run.Width = 196
    b_run.Height = 28
    b_run.BackColor = bgr(BUILDX_ORANGE)
    b_run.ForeColor = bgr(PURE_WHITE)
    b_run.Font.Name = "Calibri"
    b_run.Font.Size = 10
    b_run.Font.Bold = True
    b_run.Default = True
    b_run.TabIndex = 5

    b_can = des.Controls.Add("Forms.CommandButton.1", "btnGenCancel")
    b_can.Caption = "Cancel"
    b_can.Left = 220
    b_can.Top = 166
    b_can.Width = 96
    b_can.Height = 28
    b_can.BackColor = bgr(PURE_WHITE)
    b_can.ForeColor = bgr(SLATE_700)
    b_can.Font.Name = "Calibri"
    b_can.Font.Size = 9.5
    b_can.Font.Bold = True
    b_can.Cancel = True
    b_can.TabIndex = 6

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_MONTHLY_GEN_VBA)


def build_select_owner_account_form(vb_proj) -> None:
    """Programmatically create frmSelectOwnerAccount MSForms UserForm for Business Owner Multi-Account Selection."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name in ("frmSelectOwnerAccount", "frmSelectAccount"):
            vb_proj.VBComponents.Remove(comp)

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmSelectOwnerAccount"
    uf.Properties("Caption").Value = "Select Business Owner Account for Bill — BuildX"
    uf.Properties("Width").Value = 540
    uf.Properties("Height").Value = 340
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    add_lbl("lblOwnerHdr", "SELECT BUSINESS OWNER ACCOUNT FOR BILL", 14, 10, 360, 16, size=10.5, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblOwnerCount", "", 380, 12, 140, 14, size=8.5, bold=True, color_hex=BUILDX_ORANGE)
    add_lbl("lblOwnerSub", "Choose which Business Owner account / bank profile appears on 03_Credit_Memo:", 14, 28, 506, 14, size=8.5, bold=False, color_hex=MUTED_SLATE)

    add_lbl("lblOwnerColsHdr", "Account ID  |  Business / Account Display Name           |  Bank A/C No.   |  Bank & Branch                     |  Address", 14, 48, 510, 14, size=8.0, bold=True, color_hex=MUTED_SLATE)

    lb = des.Controls.Add("Forms.ListBox.1", "lstOwnerAccounts")
    lb.Left = 14
    lb.Top = 64
    lb.Width = 508
    lb.Height = 132
    lb.ColumnCount = 5
    lb.ColumnWidths = "54;156;82;118;96"
    lb.BackColor = bgr(PURE_WHITE)
    lb.ForeColor = bgr(DEEP_SLATE)
    lb.Font.Name = "Calibri"
    lb.Font.Size = 8.5
    lb.TabIndex = 1

    pv = des.Controls.Add("Forms.Label.1", "lblOwnerPreview")
    pv.Caption = "Select a Business Owner Account above to inspect its full print details."
    pv.Left = 14
    pv.Top = 202
    pv.Width = 508
    pv.Height = 72
    pv.BackStyle = 1
    pv.BackColor = bgr(PURE_WHITE)
    pv.ForeColor = bgr(DEEP_SLATE)
    pv.Font.Name = "Calibri"
    pv.Font.Size = 8.5
    pv.BorderStyle = 1
    pv.BorderColor = bgr(BORDER_SLATE)

    bu = des.Controls.Add("Forms.CommandButton.1", "btnUseOwnerAccount")
    bu.Caption = "Use This Account on Bill"
    bu.Left = 14
    bu.Top = 282
    bu.Width = 220
    bu.Height = 28
    bu.BackColor = bgr(BUILDX_ORANGE)
    bu.ForeColor = bgr(PURE_WHITE)
    bu.Font.Name = "Calibri"
    bu.Font.Size = 10
    bu.Font.Bold = True
    bu.Default = True
    bu.TabIndex = 2

    bc = des.Controls.Add("Forms.CommandButton.1", "btnCloseOwnerAcc")
    bc.Caption = "Close"
    bc.Left = 422
    bc.Top = 282
    bc.Width = 100
    bc.Height = 28
    bc.BackColor = bgr(PURE_WHITE)
    bc.ForeColor = bgr(SLATE_700)
    bc.Font.Name = "Calibri"
    bc.Font.Size = 9.5
    bc.Font.Bold = True
    bc.Cancel = True
    bc.TabIndex = 3

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_SELECT_OWNER_ACCOUNT_VBA)


def build_daily_sale_entry_form(vb_proj) -> None:
    """Programmatically create frmDailySaleEntry MSForms UserForm with live 2-char Customer Name search."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmDailySaleEntry":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmDailySaleEntry"
    uf.Properties("Caption").Value = "Day-Wise Sales Entry — BuildX"
    uf.Properties("Width").Value = 474
    uf.Properties("Height").Value = 442
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)

    des = uf.Designer

    hdr_bg = des.Controls.Add("Forms.Label.1", "lblDailyBanner")
    hdr_bg.Caption = ""
    hdr_bg.Left = 0
    hdr_bg.Top = 0
    hdr_bg.Width = 474
    hdr_bg.Height = 42
    hdr_bg.BackStyle = 1
    hdr_bg.BackColor = bgr(PEARL_SLATE)

    accent = des.Controls.Add("Forms.Label.1", "lblDailyAccent")
    accent.Caption = ""
    accent.Left = 0
    accent.Top = 42
    accent.Width = 474
    accent.Height = 3
    accent.BackStyle = 1
    accent.BackColor = bgr(BUILDX_ORANGE)

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700, align: int = 1):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        c.TextAlign = align
        return c

    add_lbl("lblDailyHdr", "DAY-WISE SALES ENTRY (POPUP)", 14, 10, 290, 18, size=11.0, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblDailyMode", "MODE: NEW ENTRY", 310, 12, 146, 16, size=9.0, bold=True, color_hex=BUILDX_ORANGE, align=3)

    add_lbl("lblSearchName", "Search Customer Name (Type 2+ letters):", 14, 52, 260, 14)
    add_lbl("lblMatchCount", "", 330, 52, 126, 14, size=8.5, bold=True, color_hex=EMERALD_TEXT, align=3)

    ts = des.Controls.Add("Forms.TextBox.1", "txtSearchName")
    ts.Left = 14
    ts.Top = 68
    ts.Width = 442
    ts.Height = 22
    ts.BackColor = bgr(INPUT_YELLOW)
    ts.ForeColor = bgr(DEEP_SLATE)
    ts.Font.Name = "Calibri"
    ts.Font.Size = 10
    ts.TabIndex = 1

    add_lbl("lblMatchHdr", "ID      |  Customer / Organization Name                                |  Phone", 14, 94, 442, 13, size=8.0, bold=True, color_hex=MUTED_SLATE)

    lb = des.Controls.Add("Forms.ListBox.1", "lstCustomerMatches")
    lb.Left = 14
    lb.Top = 108
    lb.Width = 442
    lb.Height = 98
    lb.ColumnCount = 3
    lb.ColumnWidths = "46;264;122"
    lb.BackColor = bgr(PURE_WHITE)
    lb.ForeColor = bgr(DEEP_SLATE)
    lb.Font.Name = "Calibri"
    lb.Font.Size = 9.0
    lb.TabIndex = 2

    # Row: Customer ID + Entry Date + Vehicle No
    add_lbl("lblCustID", "Customer ID *", 14, 214, 96, 14)
    tc = des.Controls.Add("Forms.TextBox.1", "txtCustomerID")
    tc.Left = 14
    tc.Top = 230
    tc.Width = 96
    tc.Height = 22
    tc.BackColor = bgr(INPUT_YELLOW)
    tc.ForeColor = bgr(DEEP_SLATE)
    tc.Font.Name = "Calibri"
    tc.Font.Size = 10
    tc.TabIndex = 3

    add_lbl("lblEntryDate", "Entry Date *", 120, 214, 120, 14)
    td = des.Controls.Add("Forms.TextBox.1", "txtEntryDate")
    td.Left = 120
    td.Top = 230
    td.Width = 86
    td.Height = 22
    td.BackColor = bgr(INPUT_YELLOW)
    td.ForeColor = bgr(DEEP_SLATE)
    td.Font.Name = "Calibri"
    td.Font.Size = 10
    td.TabIndex = 4

    bdp = des.Controls.Add("Forms.CommandButton.1", "btnDailyDatePick")
    bdp.Caption = "Pick"
    bdp.Left = 208
    bdp.Top = 230
    bdp.Width = 32
    bdp.Height = 22
    bdp.BackColor = bgr(BUILDX_ORANGE_SOFT)
    bdp.ForeColor = bgr(BUILDX_ORANGE)
    bdp.Font.Name = "Calibri"
    bdp.Font.Size = 8.5
    bdp.Font.Bold = True
    bdp.TabStop = False

    add_lbl("lblVehNo", "Vehicle / Gari No.", 250, 214, 206, 14)
    cv = des.Controls.Add("Forms.ComboBox.1", "cboVehicleNo")
    cv.Left = 250
    cv.Top = 230
    cv.Width = 206
    cv.Height = 22
    cv.BackColor = bgr(INPUT_YELLOW)
    cv.ForeColor = bgr(DEEP_SLATE)
    cv.Font.Name = "Calibri"
    cv.Font.Size = 10
    cv.MatchEntry = 1
    cv.TabIndex = 5

    # Row: Product + Slip No
    add_lbl("lblProd", "Product *", 14, 258, 226, 14)
    cp = des.Controls.Add("Forms.ComboBox.1", "cboProduct")
    cp.Left = 14
    cp.Top = 274
    cp.Width = 226
    cp.Height = 22
    cp.BackColor = bgr(INPUT_YELLOW)
    cp.ForeColor = bgr(DEEP_SLATE)
    cp.Font.Name = "Calibri"
    cp.Font.Size = 10
    cp.MatchEntry = 1
    cp.TabIndex = 6

    add_lbl("lblSlip", "Slip / Challan No.", 250, 258, 206, 14)
    tsl = des.Controls.Add("Forms.TextBox.1", "txtSlipNo")
    tsl.Left = 250
    tsl.Top = 274
    tsl.Width = 206
    tsl.Height = 22
    tsl.BackColor = bgr(INPUT_YELLOW)
    tsl.ForeColor = bgr(DEEP_SLATE)
    tsl.Font.Name = "Calibri"
    tsl.Font.Size = 10
    tsl.TabIndex = 7

    # Row: Qty + Rate + Live Amount Preview
    add_lbl("lblQty", "Quantity *", 14, 302, 110, 14)
    tq = des.Controls.Add("Forms.TextBox.1", "txtQty")
    tq.Left = 14
    tq.Top = 318
    tq.Width = 110
    tq.Height = 22
    tq.BackColor = bgr(INPUT_YELLOW)
    tq.ForeColor = bgr(DEEP_SLATE)
    tq.Font.Name = "Calibri"
    tq.Font.Size = 10
    tq.TabIndex = 8

    add_lbl("lblRate", "Unit Rate *", 134, 302, 110, 14)
    tr = des.Controls.Add("Forms.TextBox.1", "txtRate")
    tr.Left = 134
    tr.Top = 318
    tr.Width = 110
    tr.Height = 22
    tr.BackColor = bgr(INPUT_YELLOW)
    tr.ForeColor = bgr(DEEP_SLATE)
    tr.Font.Name = "Calibri"
    tr.Font.Size = 10
    tr.TabIndex = 9

    la = des.Controls.Add("Forms.Label.1", "lblAmount")
    la.Caption = "Amount Preview: 0.00"
    la.Left = 254
    la.Top = 318
    la.Width = 202
    la.Height = 22
    la.BackStyle = 1
    la.BackColor = bgr(BUILDX_ORANGE_SOFT)
    la.ForeColor = bgr(BUILDX_ORANGE)
    la.BorderStyle = 1
    la.BorderColor = bgr(BUILDX_ORANGE_BORDER)
    la.Font.Name = "Calibri"
    la.Font.Size = 10
    la.Font.Bold = True
    la.TextAlign = 2

    add_lbl("lblDailyErr", "", 14, 348, 442, 16, size=8.5, bold=True, color_hex=CRIMSON_TEXT)

    bs = des.Controls.Add("Forms.CommandButton.1", "cmdSaveEntry")
    bs.Caption = "+ Save Daily Entry"
    bs.Left = 14
    bs.Top = 370
    bs.Width = 210
    bs.Height = 28
    bs.BackColor = bgr(BUILDX_ORANGE)
    bs.ForeColor = bgr(PURE_WHITE)
    bs.Font.Name = "Calibri"
    bs.Font.Size = 10
    bs.Font.Bold = True
    bs.Default = True
    bs.TabIndex = 10

    bc = des.Controls.Add("Forms.CommandButton.1", "cmdCancel")
    bc.Caption = "Close"
    bc.Left = 356
    bc.Top = 370
    bc.Width = 100
    bc.Height = 28
    bc.BackColor = bgr(PURE_WHITE)
    bc.ForeColor = bgr(SLATE_700)
    bc.Font.Name = "Calibri"
    bc.Font.Size = 9.5
    bc.Font.Bold = True
    bc.Cancel = True
    bc.TabIndex = 11

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_DAILY_SALE_ENTRY_VBA)


def build_date_picker_form(vb_proj) -> None:
    """Programmatically create frmDatePicker zero-ActiveX 7x6 interactive calendar picker."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmDatePicker":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmDatePicker"
    uf.Properties("Caption").Value = "Select Date — BuildX Date Picker"
    uf.Properties("Width").Value = 250
    uf.Properties("Height").Value = 278
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)
    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700, align: int = 1):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        c.TextAlign = align
        return c

    add_lbl("lblDateHdr", "SELECT DATE", 12, 8, 92, 16, size=10.5, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblDatePreview", "dd-mmm-yyyy", 104, 9, 132, 16, size=9.5, bold=True, color_hex=BUILDX_ORANGE, align=3)

    b_prev = des.Controls.Add("Forms.CommandButton.1", "cmdPrevMo")
    b_prev.Caption = "<"
    b_prev.Left = 12
    b_prev.Top = 30
    b_prev.Width = 24
    b_prev.Height = 22
    b_prev.BackColor = bgr(PURE_WHITE)
    b_prev.ForeColor = bgr(DEEP_SLATE)
    b_prev.Font.Name = "Calibri"
    b_prev.Font.Bold = True

    cbo_m = des.Controls.Add("Forms.ComboBox.1", "cboMonth")
    cbo_m.Left = 38
    cbo_m.Top = 30
    cbo_m.Width = 104
    cbo_m.Height = 22
    cbo_m.Style = 2
    cbo_m.BackColor = bgr(PURE_WHITE)
    cbo_m.ForeColor = bgr(DEEP_SLATE)
    cbo_m.Font.Name = "Calibri"
    cbo_m.Font.Size = 9.5

    cbo_y = des.Controls.Add("Forms.ComboBox.1", "cboYear")
    cbo_y.Left = 144
    cbo_y.Top = 30
    cbo_y.Width = 66
    cbo_y.Height = 22
    cbo_y.Style = 2
    cbo_y.BackColor = bgr(PURE_WHITE)
    cbo_y.ForeColor = bgr(DEEP_SLATE)
    cbo_y.Font.Name = "Calibri"
    cbo_y.Font.Size = 9.5

    b_next = des.Controls.Add("Forms.CommandButton.1", "cmdNextMo")
    b_next.Caption = ">"
    b_next.Left = 212
    b_next.Top = 30
    b_next.Width = 24
    b_next.Height = 22
    b_next.BackColor = bgr(PURE_WHITE)
    b_next.ForeColor = bgr(DEEP_SLATE)
    b_next.Font.Name = "Calibri"
    b_next.Font.Bold = True

    for d_idx, d_lbl in enumerate(("Su", "Mo", "Tu", "We", "Th", "Fr", "Sa")):
        add_lbl(f"lblWk{d_idx}", d_lbl, 12 + d_idx * 32, 58, 30, 14, size=8.5, bold=True,
                color_hex=BUILDX_ORANGE if d_idx >= 5 else MUTED_SLATE, align=2)

    for idx in range(1, 43):
        row_i = (idx - 1) // 7
        col_i = (idx - 1) % 7
        b = des.Controls.Add("Forms.CommandButton.1", f"cmdDay{idx}")
        b.Left = 12 + col_i * 32
        b.Top = 74 + row_i * 22
        b.Width = 30
        b.Height = 20
        b.BackColor = bgr(PURE_WHITE)
        b.ForeColor = bgr(DEEP_SLATE)
        b.Font.Name = "Calibri"
        b.Font.Size = 9.0
        b.Font.Bold = True
        b.Caption = ""

    bt = des.Controls.Add("Forms.CommandButton.1", "cmdToday")
    bt.Caption = "Today"
    bt.Left = 12
    bt.Top = 214
    bt.Width = 62
    bt.Height = 26
    bt.BackColor = bgr(BUILDX_ORANGE_SOFT)
    bt.ForeColor = bgr(BUILDX_ORANGE)
    bt.Font.Name = "Calibri"
    bt.Font.Size = 9.5
    bt.Font.Bold = True

    bok = des.Controls.Add("Forms.CommandButton.1", "cmdDateOK")
    bok.Caption = "OK"
    bok.Left = 82
    bok.Top = 214
    bok.Width = 84
    bok.Height = 26
    bok.BackColor = bgr(BUILDX_ORANGE)
    bok.ForeColor = bgr(PURE_WHITE)
    bok.Font.Name = "Calibri"
    bok.Font.Size = 9.5
    bok.Font.Bold = True
    bok.Default = True

    bc = des.Controls.Add("Forms.CommandButton.1", "cmdDateCancel")
    bc.Caption = "Cancel"
    bc.Left = 174
    bc.Top = 214
    bc.Width = 62
    bc.Height = 26
    bc.BackColor = bgr(PURE_WHITE)
    bc.ForeColor = bgr(SLATE_700)
    bc.Font.Name = "Calibri"
    bc.Font.Size = 9.5
    bc.Font.Bold = True
    bc.Cancel = True

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_DATE_PICKER_VBA)


def build_customer_search_form(vb_proj) -> None:
    """Programmatically create frmCustomerSearch for live Credit Memo customer lookup."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmCustomerSearch":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmCustomerSearch"
    uf.Properties("Caption").Value = "Search & Select Customer — Credit Memo"
    uf.Properties("Width").Value = 472
    uf.Properties("Height").Value = 324
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)
    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700, align: int = 1):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        c.TextAlign = align
        return c

    add_lbl("lblCustTitle", "SEARCH CUSTOMER BY NAME, ID, OR PHONE", 14, 10, 320, 16, size=10.5, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblCustCount", "0 match(es)", 344, 11, 112, 14, size=8.5, bold=True, color_hex=EMERALD_TEXT, align=3)

    add_lbl("lblQuery", "Type Name / ID / Phone (live filter):", 14, 32, 300, 14, size=8.8)
    tq = des.Controls.Add("Forms.TextBox.1", "txtQuery")
    tq.Left = 14
    tq.Top = 48
    tq.Width = 442
    tq.Height = 22
    tq.BackColor = bgr(INPUT_YELLOW)
    tq.ForeColor = bgr(DEEP_SLATE)
    tq.Font.Name = "Calibri"
    tq.Font.Size = 10.5
    tq.TabIndex = 0

    add_lbl("lblListHdr", "ID      | Customer Name                                        | Phone                  | Present Due", 14, 76, 442, 14, size=8.5, bold=True, color_hex=SLATE_700)
    lb = des.Controls.Add("Forms.ListBox.1", "lstCustomers")
    lb.Left = 14
    lb.Top = 92
    lb.Width = 442
    lb.Height = 140
    lb.ColumnCount = 4
    lb.ColumnWidths = "48 pt;196 pt;88 pt;86 pt"
    lb.BackColor = bgr(PURE_WHITE)
    lb.ForeColor = bgr(DEEP_SLATE)
    lb.Font.Name = "Calibri"
    lb.Font.Size = 9.5
    lb.TabIndex = 1

    prev = add_lbl("lblCustDetails", "", 14, 238, 442, 15, size=8.5, bold=False, color_hex=SLATE_700)
    prev.BackStyle = 1
    prev.BackColor = bgr(PURE_WHITE)
    add_lbl("lblCustErr", "", 14, 255, 442, 13, size=8.2, bold=True, color_hex=CRIMSON_TEXT)

    ba = des.Controls.Add("Forms.CommandButton.1", "btnApplyCust")
    ba.Caption = "Select Customer"
    ba.Left = 14
    ba.Top = 270
    ba.Width = 220
    ba.Height = 26
    ba.BackColor = bgr(BUILDX_ORANGE)
    ba.ForeColor = bgr(PURE_WHITE)
    ba.Font.Name = "Calibri"
    ba.Font.Size = 10
    ba.Font.Bold = True
    ba.Default = True
    ba.TabIndex = 2

    bc = des.Controls.Add("Forms.CommandButton.1", "btnCloseCust")
    bc.Caption = "Close"
    bc.Left = 346
    bc.Top = 270
    bc.Width = 110
    bc.Height = 26
    bc.BackColor = bgr(PURE_WHITE)
    bc.ForeColor = bgr(SLATE_700)
    bc.Font.Name = "Calibri"
    bc.Font.Size = 9.5
    bc.Font.Bold = True
    bc.Cancel = True
    bc.TabIndex = 3

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_CUSTOMER_SEARCH_VBA)


def build_same_month_choice_form(vb_proj) -> None:
    """Programmatically create frmSameMonthBillChoice for Create New vs Add to Existing Bill prompt."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmSameMonthBillChoice":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmSameMonthBillChoice"
    uf.Properties("Caption").Value = "Existing Bill Found in Same Month"
    uf.Properties("Width").Value = 450
    uf.Properties("Height").Value = 274
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)
    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    add_lbl("lblSameHdr", "SAME-MONTH EXISTING BILL DETECTED", 14, 10, 420, 18, size=11.0, bold=True, color_hex=AMBER_TEXT)
    add_lbl("lblSameSub", "Customer & Month", 14, 30, 420, 16, size=9.2, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblSameHint", "This customer already has bill(s) saved in this month. Select an action below:", 14, 48, 420, 14, size=8.5, bold=False, color_hex=SLATE_700)

    add_lbl("lblSameCols", "Memo No.         | Bill Date       | Vehicle No.            | Grand Total      | Status", 14, 68, 420, 14, size=8.5, bold=True, color_hex=SLATE_700)
    lb = des.Controls.Add("Forms.ListBox.1", "lstExistingBills")
    lb.Left = 14
    lb.Top = 84
    lb.Width = 420
    lb.Height = 112
    lb.ColumnCount = 5
    lb.ColumnWidths = "84 pt;68 pt;110 pt;84 pt;56 pt"
    lb.BackColor = bgr(PURE_WHITE)
    lb.ForeColor = bgr(DEEP_SLATE)
    lb.Font.Name = "Calibri"
    lb.Font.Size = 9.5
    lb.TabIndex = 0

    bm = des.Controls.Add("Forms.CommandButton.1", "btnMergeExisting")
    bm.Caption = "Add to Existing Bill"
    bm.Left = 14
    bm.Top = 208
    bm.Width = 158
    bm.Height = 28
    bm.BackColor = bgr(EMERALD_TEXT)
    bm.ForeColor = bgr(PURE_WHITE)
    bm.Font.Name = "Calibri"
    bm.Font.Size = 9.5
    bm.Font.Bold = True
    bm.TabIndex = 1

    bn = des.Controls.Add("Forms.CommandButton.1", "btnCreateNew")
    bn.Caption = "Create New Bill"
    bn.Left = 182
    bn.Top = 208
    bn.Width = 148
    bn.Height = 28
    bn.BackColor = bgr(BUILDX_ORANGE)
    bn.ForeColor = bgr(PURE_WHITE)
    bn.Font.Name = "Calibri"
    bn.Font.Size = 9.5
    bn.Font.Bold = True
    bn.Default = True
    bn.TabIndex = 2

    bc = des.Controls.Add("Forms.CommandButton.1", "btnChoiceCancel")
    bc.Caption = "Cancel"
    bc.Left = 340
    bc.Top = 208
    bc.Width = 94
    bc.Height = 28
    bc.BackColor = bgr(PURE_WHITE)
    bc.ForeColor = bgr(SLATE_700)
    bc.Font.Name = "Calibri"
    bc.Font.Size = 9.5
    bc.Font.Bold = True
    bc.Cancel = True
    bc.TabIndex = 3

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_SAME_MONTH_CHOICE_VBA)


def build_memo_item_edit_form(vb_proj) -> None:
    """Programmatically create frmMemoItemEdit for non-destructive Credit Memo row editing."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmMemoItemEdit":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)  # vbext_ct_MSForm
    uf.Name = "frmMemoItemEdit"
    uf.Properties("Caption").Value = "Credit Memo Item Line Editor — M/S. Sarker Brothers"
    uf.Properties("Width").Value = 420
    uf.Properties("Height").Value = 384
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)
    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700, align: int = 1):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        c.TextAlign = align
        return c

    def add_txt(name: str, left: float, top: float, width: float, height: float, tab_idx: int,
                locked: bool = False, bg_hex: str = PURE_WHITE):
        c = des.Controls.Add("Forms.TextBox.1", name)
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackColor = bgr(bg_hex)
        c.ForeColor = bgr(DEEP_SLATE)
        c.Font.Name = "Calibri"
        c.Font.Size = 10
        c.Locked = locked
        c.TabIndex = tab_idx
        return c

    def add_btn(name: str, caption: str, left: float, top: float, width: float, height: float,
                bg_hex: str, fg_hex: str, tab_idx: int, size: float = 9.5, is_def: bool = False, is_cancel: bool = False):
        b = des.Controls.Add("Forms.CommandButton.1", name)
        b.Caption = caption
        b.Left = left
        b.Top = top
        b.Width = width
        b.Height = height
        b.BackColor = bgr(bg_hex)
        b.ForeColor = bgr(fg_hex)
        b.Font.Name = "Calibri"
        b.Font.Size = size
        b.Font.Bold = True
        b.Default = is_def
        b.Cancel = is_cancel
        b.TabIndex = tab_idx
        return b

    add_lbl("lblEditHdr", "SMART CREDIT MEMO LINE EDITOR", 14, 10, 388, 17, size=11.0, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblRowBadge", "Line #1 (Sheet Row 20)", 14, 28, 388, 15, size=8.8, bold=True, color_hex=BUILDX_ORANGE)

    add_lbl("lblSearch", "Live Product Filter (Name or Code)", 14, 48, 282, 13, size=8.5)
    add_txt("txtSearch", 14, 62, 282, 20, tab_idx=1)

    add_lbl("lblCode", "Code", 306, 48, 96, 13, size=8.5)
    add_txt("txtCode", 306, 62, 96, 20, tab_idx=2)

    lb = des.Controls.Add("Forms.ListBox.1", "lstProducts")
    lb.Left = 14
    lb.Top = 86
    lb.Width = 388
    lb.Height = 86
    lb.ColumnCount = 3
    lb.ColumnWidths = "46 pt;246 pt;72 pt"
    lb.BackColor = bgr(PURE_WHITE)
    lb.ForeColor = bgr(DEEP_SLATE)
    lb.Font.Name = "Calibri"
    lb.Font.Size = 9.5
    lb.TabIndex = 3

    add_lbl("lblProdSel", "Selected Product", 14, 178, 240, 13, size=8.5)
    add_txt("txtProdName", 14, 192, 240, 20, tab_idx=4, locked=True, bg_hex=PEARL_SLATE)

    add_lbl("lblDesc", "Description / Slip Ref", 262, 178, 140, 13, size=8.5)
    add_txt("txtDesc", 262, 192, 140, 20, tab_idx=5)

    add_lbl("lblQty", "Quantity", 14, 220, 90, 13, size=8.5)
    add_txt("txtQty", 14, 234, 90, 22, tab_idx=6)

    add_lbl("lblRate", "Unit Rate (Editable)", 114, 220, 110, 13, size=8.5)
    add_txt("txtRate", 114, 234, 110, 22, tab_idx=7)

    add_lbl("lblAmtHdr", "Amount Preview (Qty * Rate)", 236, 220, 166, 13, size=8.5, align=3)
    add_lbl("lblAmtPreview", "0.00", 236, 235, 166, 20, size=11.5, bold=True, color_hex=DEEP_SLATE, align=3)

    add_lbl("lblEditStatus", "", 14, 264, 388, 15, size=8.5, bold=False, color_hex=SLATE_700)

    add_btn("btnUpdateLine", "Update Line", 14, 286, 122, 25, BUILDX_ORANGE, PURE_WHITE, tab_idx=8, is_def=True)
    add_btn("btnAddNewLine", "+ Add New", 142, 286, 104, 25, EMERALD_TEXT, PURE_WHITE, tab_idx=9)
    add_btn("btnInsertAbove", "Insert Line Above", 252, 286, 150, 25, BUILDX_ORANGE_SOFT, BUILDX_ORANGE, tab_idx=10)

    add_btn("btnMoveUp", "Move Up", 14, 318, 78, 24, PURE_WHITE, SLATE_700, tab_idx=11, size=9.0)
    add_btn("btnMoveDown", "Move Down", 98, 318, 88, 24, PURE_WHITE, SLATE_700, tab_idx=12, size=9.0)
    add_btn("btnDeleteLine", "Delete Line", 192, 318, 112, 24, CRIMSON_BG, CRIMSON_TEXT, tab_idx=13, size=9.0)
    add_btn("btnCloseEdit", "Close", 310, 318, 92, 24, PURE_WHITE, SLATE_700, tab_idx=14, size=9.0, is_cancel=True)

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_MEMO_ITEM_EDIT_VBA)


def build_update_center_form(vb_proj) -> None:
    """Programmatically create frmUpdateCenter UserForm for latest.json changelog & Updates\\ downloader."""
    for idx in range(vb_proj.VBComponents.Count, 0, -1):
        comp = vb_proj.VBComponents.Item(idx)
        if comp.Name == "frmUpdateCenter":
            vb_proj.VBComponents.Remove(comp)
            break

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmUpdateCenter"
    uf.Properties("Caption").Value = f"{SOFTWARE_NAME} — Update Center"
    uf.Properties("Width").Value = 470
    uf.Properties("Height").Value = 352
    uf.Properties("BackColor").Value = bgr(CANVAS_BG)
    des = uf.Designer

    def add_lbl(name: str, caption: str, left: float, top: float, width: float, height: float,
                size: float = 9.0, bold: bool = True, color_hex: str = SLATE_700):
        c = des.Controls.Add("Forms.Label.1", name)
        c.Caption = caption
        c.Left = left
        c.Top = top
        c.Width = width
        c.Height = height
        c.BackStyle = 0
        c.ForeColor = bgr(color_hex)
        c.Font.Name = "Calibri"
        c.Font.Size = size
        c.Font.Bold = bold
        return c

    add_lbl("lblUpdTitle", f"{SOFTWARE_NAME.upper()} — UPDATE AVAILABLE", 14, 10, 440, 18, size=11.0, bold=True, color_hex=BUILDX_ORANGE)
    add_lbl("lblUpdVersions", "Current -> Latest", 14, 29, 440, 16, size=9.5, bold=True, color_hex=DEEP_SLATE)
    add_lbl("lblUpdSource", f"{SOFTWARE_TAGLINE}  •  Manifest:", 14, 46, 440, 14, size=8.0, bold=False, color_hex=MUTED_SLATE)
    add_lbl("lblUpdClHdr", f"Release Changelog ({SOFTWARE_SUBTITLE}):", 14, 64, 440, 14, size=8.8, bold=True, color_hex=SLATE_700)

    txt = des.Controls.Add("Forms.TextBox.1", "txtChangelog")
    txt.Left = 14
    txt.Top = 80
    txt.Width = 438
    txt.Height = 136
    txt.MultiLine = True
    txt.WordWrap = True
    txt.ScrollBars = 2
    txt.Locked = True
    txt.BackColor = bgr(PURE_WHITE)
    txt.ForeColor = bgr(DEEP_SLATE)
    txt.Font.Name = "Calibri"
    txt.Font.Size = 9.5
    txt.TabIndex = 0

    add_lbl("lblSupportNote", "Offline / Manual Help? BuildX Support WhatsApp: 01711-370852", 14, 224, 438, 14, size=8.5, bold=True, color_hex=SLATE_700)
    add_lbl("lblUpdStatus", "", 14, 240, 438, 28, size=8.5, bold=False, color_hex=SLATE_700)

    bdl = des.Controls.Add("Forms.CommandButton.1", "btnDownloadUpdate")
    bdl.Caption = "Backup & Download Update"
    bdl.Left = 14
    bdl.Top = 278
    bdl.Width = 172
    bdl.Height = 28
    bdl.BackColor = bgr(BUILDX_ORANGE)
    bdl.ForeColor = bgr(PURE_WHITE)
    bdl.Font.Name = "Calibri"
    bdl.Font.Size = 9.5
    bdl.Font.Bold = True
    bdl.Default = True
    bdl.TabIndex = 1

    brun = des.Controls.Add("Forms.CommandButton.1", "btnLaunchRunner")
    brun.Caption = "Launch Update_Runner.vbs"
    brun.Left = 194
    brun.Top = 278
    brun.Width = 166
    brun.Height = 28
    brun.BackColor = bgr(EMERALD_TEXT)
    brun.ForeColor = bgr(PURE_WHITE)
    brun.Font.Name = "Calibri"
    brun.Font.Size = 9.5
    brun.Font.Bold = True
    brun.Enabled = False
    brun.TabIndex = 2

    bcls = des.Controls.Add("Forms.CommandButton.1", "btnCloseUpd")
    bcls.Caption = "Close"
    bcls.Left = 368
    bcls.Top = 278
    bcls.Width = 84
    bcls.Height = 28
    bcls.BackColor = bgr(PURE_WHITE)
    bcls.ForeColor = bgr(SLATE_700)
    bcls.Font.Name = "Calibri"
    bcls.Font.Size = 9.5
    bcls.Font.Bold = True
    bcls.Cancel = True
    bcls.TabIndex = 3

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_UPDATE_CENTER_VBA)


# ---------------------------------------------------------------------------
# Border & Formatting Helpers
# ---------------------------------------------------------------------------
def set_outer_border(rng, hex_color: str, weight: int = 2) -> None:
    """Apply uniform outer border (edges 7..10) using BGR color."""
    col = bgr(hex_color)
    for edge in (7, 8, 9, 10):
        b = rng.Borders(edge)
        b.LineStyle = 1
        b.Weight = weight
        b.Color = col


def set_neumorphic_card_borders(rng) -> None:
    """Apply soft raised 3D card borders (light top/left, soft cool shadow bottom/right)."""
    for edge, col_hex, wt in ((7, PURE_WHITE, 2), (8, CARD_BORDER, 2), (9, BORDER_SLATE, -4138), (10, BORDER_SLATE, 2)):
        b = rng.Borders(edge)
        b.LineStyle = 1
        b.Weight = wt
        b.Color = bgr(col_hex)


def set_grid_borders(rng, hex_color: str = BORDER_HAIRLINE, weight: int = 2) -> None:
    """Apply clean hairline outer and inner borders to a table range."""
    col = bgr(hex_color)
    for edge in (7, 8, 9, 10, 11, 12):
        try:
            b = rng.Borders(edge)
            b.LineStyle = 1
            b.Weight = weight
            b.Color = col
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Section 1: +2 Row Shift on all 8 Non-Dashboard Sheets
# ---------------------------------------------------------------------------
def insert_top_nav_rows_on_all_sheets(excel, wb) -> None:
    """Insert 2 rows at top of all 8 original non-dashboard sheets and clear prior Freeze Panes."""
    for sname in NON_DASHBOARD_SHEETS:
        ws = wb.Worksheets(sname)
        ws.Activate()
        excel.ActiveWindow.FreezePanes = False
        ws.Rows("1:2").Insert(Shift=-4121)  # xlShiftDown

    # Explicitly anchor company logo on 03_Credit_Memo inside A3:B6
    ws_memo = wb.Worksheets("03_Credit_Memo")
    for i in range(1, ws_memo.Shapes.Count + 1):
        shp = ws_memo.Shapes.Item(i)
        if shp.Name == "Image 1" or shp.Type == 13:
            shp.Placement = 2  # xlMove
            shp.Left = float(ws_memo.Range("A3").Left) + 4.0
            shp.Top = float(ws_memo.Range("A3").Top) + 4.0
            try:
                shp.DrawingObject.PrintObject = True
            except Exception:
                pass


def insert_left_sidebar_columns(excel, wb) -> None:
    """Insert 3 persistent Left Sidebar columns (A:C) on all 19 TOP_NAV_SHEETS late in the build.
    Excel COM shifts all cell addresses, cross-sheet formulas (including 02_Dashboard), merges,
    validations, conditional formats, ListObjects, and PrintArea (+3 columns) automatically,
    while existing non-nav shapes are translated by exact sidebar pixel width without distortion."""
    for sname in TOP_NAV_SHEETS:
        ws = wb.Worksheets(sname)
        ws.Activate()
        excel.ActiveWindow.FreezePanes = False

        # Snapshot original pixel Left/Width of shapes (temporarily xlFreeFloating so col resize won't warp them)
        remove_shapes_by_prefix(ws, ("btnBackToDashboard", "btnTopNav_", "lblTopNav_", "btnTopHdr_", "lblSidebar_", "btnNav_"))
        saved_shapes: list[tuple[object, float, float]] = []
        for idx in range(1, ws.Shapes.Count + 1):
            shp = ws.Shapes.Item(idx)
            saved_shapes.append((shp, float(shp.Left), float(shp.Width)))
            try:
                shp.Placement = 3  # xlFreeFloating during col insert + resize
            except Exception:
                pass

        # Insert A:C at left — Excel shifts all formulas/validations/CF/merges/PrintArea by +3 columns
        ws.Columns("A:C").Insert(Shift=-4161)  # xlShiftToRight
        ws.Columns("A").Hidden = False
        ws.Columns("B").Hidden = False
        ws.Columns("C").Hidden = False
        ws.Columns("A").ColumnWidth = 2.0
        ws.Columns("B").ColumnWidth = 25.0
        ws.Columns("C").ColumnWidth = 2.0

        sidebar_w = float(ws.Range("D1").Left)
        for shp, orig_left, orig_w in saved_shapes:
            try:
                shp.Left = orig_left + sidebar_w
                shp.Width = orig_w
                shp.Placement = 2  # xlMove
            except Exception:
                pass


# ---------------------------------------------------------------------------
# Section 2: Unified Persistent Left Sidebar (A:C) + Top Header Across All 20 Sheets
# ---------------------------------------------------------------------------
SIDEBAR_BG = DEEP_SLATE            # #0F172A Dark Navy Rail
SIDEBAR_BTN_INACTIVE = SLATE_800   # #1E293B Elevated Slate Button
SIDEBAR_BTN_BORDER = SLATE_700     # #334155 Subtle Button Border
SIDEBAR_BTN_TEXT = "#F1F5F9"       # Light Slate Button Label
SIDEBAR_ACTIVE_BG = "#EA580C"      # Deep BuildX Orange Active Pill
SIDEBAR_ACTIVE_BORDER = "#FB923C"  # Warm Orange Accent Border

SIDEBAR_NAV_ITEMS = (
    ("btnNav_Dashboard", "01  Dashboard", "Nav_Dashboard", "02_Dashboard"),
    ("btnNav_CreditMemo", "02  Credit Memo", "Nav_CreditMemo", "03_Credit_Memo"),
    ("btnNav_DailySales", "03  Daily Sales", "Nav_DailySales", "17_Daily_Sales_Log"),
    ("btnNav_DailyRpt", "04  Daily Entry Rpt", "Nav_DailySummaryReport", "18_Daily_Summary_Report"),
    ("btnNav_BillExplorer", "05  Monthly Bills", "Nav_BillExplorer", "05_Bill_Explorer"),
    ("btnNav_Topsheet", "06  Topsheet", "Nav_Topsheet", "04_Topsheet"),
    ("btnNav_DueReport", "07  Due Report", "Nav_DueReport", "13_Due_Report"),
    ("btnNav_Ledger", "08  Customer Ledger", "Nav_Ledger", "12_Customer_Ledger"),
    ("btnNav_DiscountLedger", "09  Discount Ledger", "Nav_DiscountLedger", "19_Discount_Ledger"),
    ("btnNav_Payments", "10  Payments", "Nav_Payments", "11_Payment_Register"),
    ("btnNav_Customers", "11  Customers (B/F)", "Nav_Customers", "08_Customer_Master"),
    ("btnNav_Vehicles", "12  Vehicles", "Nav_Vehicles", "10_Vehicle_Master"),
    ("btnNav_Products", "13  Products & Rates", "Nav_Products", "09_Product_Master"),
    ("btnNav_BillRegister", "14  Bill Register", "Nav_BillRegister", "06_Bill_Register"),
    ("btnNav_BillItems", "15  Bill Items DB", "Nav_BillItems", "07_Bill_Items_DB"),
    ("btnNav_Settings", "16  Settings & Logos", "Nav_Settings", "Settings"),
    ("btnNav_UserAdmin", "17  Users & Access", "Nav_UserAdmin", "14_User_Admin"),
    ("btnNav_AuditLog", "18  Audit Log", "Nav_AuditLog", "15_Audit_Log"),
    ("btnNav_Developer", "19  Developer Info", "Nav_Developer", "16_Developer_Info"),
    ("btnNav_ReadMe", "20  Setup & Guide", "Nav_ReadMe", "01_ReadMe_Setup"),
)

SIDEBAR_PAGE_TITLES = {
    "01_ReadMe_Setup": "Setup & User Guide",
    "03_Credit_Memo": "Credit Memo & Billing",
    "04_Topsheet": "Vehicle-Wise Monthly Topsheet",
    "05_Bill_Explorer": "Monthly Bills Explorer (2025-2045)",
    "06_Bill_Register": "Bill Register Database",
    "07_Bill_Items_DB": "Bill Line Items Database",
    "08_Customer_Master": "Customer Master & Opening Balances (B/F)",
    "09_Product_Master": "Product & Fuel Rate Master",
    "10_Vehicle_Master": "Customer Vehicle Registry",
    "11_Payment_Register": "Payment Receipts & IT Register",
    "12_Customer_Ledger": "Customer Statement & Ledger",
    "13_Due_Report": "Customer Receivables & Due Report",
    "Settings": "Station Settings, Logos & Accounts",
    "14_User_Admin": "User Management & Access Matrix",
    "15_Audit_Log": "System Audit Trail Log",
    "16_Developer_Info": "Developer Info & Software Profile",
    "17_Daily_Sales_Log": "Day-Wise Sales Entry Log",
    "18_Daily_Summary_Report": "Customer-Wise Daily Entry Report",
    "19_Discount_Ledger": "Month-Wise Discount Ledger",
}

FREEZE_ANCHORS = {
    "02_Dashboard": "D5",
    "01_ReadMe_Setup": "D3",
    "03_Credit_Memo": "D3",
    "04_Topsheet": "D3",
    "05_Bill_Explorer": "D11",
    "06_Bill_Register": "D7",
    "07_Bill_Items_DB": "D7",
    "08_Customer_Master": "D11",
    "09_Product_Master": "D12",
    "10_Vehicle_Master": "D11",
    "11_Payment_Register": "D7",
    "12_Customer_Ledger": "D12",
    "13_Due_Report": "D12",
    "Settings": "D3",
    "14_User_Admin": "D7",
    "15_Audit_Log": "D7",
    "16_Developer_Info": "D3",
    "17_Daily_Sales_Log": "D11",
    "18_Daily_Summary_Report": "D11",
    "19_Discount_Ledger": "D10",
}


def render_unified_sidebar_rail(
    ws,
    active_sheet_name: str,
    top_start_row: int = 3,
    is_dashboard: bool = False,
) -> None:
    """Paint A1:C1000 Dark Navy sidebar rail + orange divider + 20 numbered 3D floating buttons (PrintObject=False)."""
    remove_shapes_by_prefix(
        ws,
        (
            "btnBackToDashboard", "btnTopNav_", "lblTopNav_", "btnTopHdr_",
            "lblSidebar_", "btnNav_", "lblNav_", "lblDash_ActiveUser",
            "btnDash_SwitchUser", "btnDash_ChangePass", "btnDash_BackupNow",
            "lblDash_VersionBadge",
        ),
    )

    rail = ws.Range("A1:C1000")
    rail.UnMerge()
    if not is_dashboard:
        rail.ClearContents()
    rail.Interior.Color = bgr(SIDEBAR_BG)
    rail.Locked = True
    rail.FormulaHidden = True
    for edge in (7, 8, 9, 10, 11, 12):
        try:
            rail.Borders(edge).LineStyle = -4142
        except Exception:
            pass
    right_div = ws.Range("C1:C1000").Borders(10)
    right_div.LineStyle = 1
    right_div.Weight = -4138  # xlMedium BuildX Orange Accent Divider
    right_div.Color = bgr(BUILDX_ORANGE)

    sb_left = float(ws.Range("B1").Left)
    sb_width = float(ws.Range("B1").Width)

    if not is_dashboard:
        # Top-Left Frozen Brand Header inside A1:C2
        for l_name, l_top, l_h, l_txt, l_sz, l_col in (
            ("lblSidebar_Brand", 2.0, 17.0, SOFTWARE_NAME, 10.0, PURE_WHITE),
            ("lblSidebar_Ver", 18.0, 13.0, APP_VERSION, 8.0, SIDEBAR_ACTIVE_BORDER),
        ):
            lbl_s = ws.Shapes.AddShape(1, sb_left, l_top, sb_width, l_h)
            lbl_s.Name = l_name
            lbl_s.Placement = 3  # xlFreeFloating
            try:
                lbl_s.DrawingObject.PrintObject = False
            except Exception:
                pass
            lbl_s.Fill.Visible = 0
            lbl_s.Line.Visible = 0
            ltf = lbl_s.TextFrame2
            ltf.VerticalAnchor = 3
            ltf.WordWrap = 0
            ltf.MarginLeft = 2
            ltf.MarginRight = 2
            ltf.MarginTop = 0
            ltf.MarginBottom = 0
            ltr = ltf.TextRange
            ltr.Text = l_txt
            ltr.ParagraphFormat.Alignment = 1
            ltr.Font.Name = "Calibri"
            ltr.Font.Size = l_sz
            ltr.Font.Bold = -1
            ltr.Font.Fill.ForeColor.RGB = bgr(l_col)

        acc = ws.Range("B2").Borders(9)
        acc.LineStyle = 1
        acc.Weight = -4138
        acc.Color = bgr(BUILDX_ORANGE)

    y = float(ws.Range(f"B{top_start_row}").Top) + 4.0
    cta_h = 21.0 if is_dashboard else 22.0
    create_styled_button(
        ws=ws,
        shape_name="btnNav_CTA_NewMemo",
        caption="+ New Credit Memo",
        macro_name="Nav_NewCreditMemo",
        left=sb_left,
        top=y,
        width=sb_width,
        height=cta_h,
        fill_hex=BUILDX_ORANGE,
        text_hex=PURE_WHITE,
        border_hex=SIDEBAR_ACTIVE_BORDER,
        border_pt=1.25,
        font_size=9.2,
        bold=True,
        align=2,
        corner_radius=0.20,
        placement=3,
        print_object=False,
    )
    y += (25.0 if is_dashboard else 26.0)

    btn_h = 16.5 if is_dashboard else 17.5
    btn_pitch = 18.0 if is_dashboard else 19.0
    for shp_name, caption, macro_name, target_sheet in SIDEBAR_NAV_ITEMS:
        is_active = (target_sheet == active_sheet_name)
        create_styled_button(
            ws=ws,
            shape_name=shp_name,
            caption=caption,
            macro_name=macro_name,
            left=sb_left,
            top=y,
            width=sb_width,
            height=btn_h,
            fill_hex=SIDEBAR_ACTIVE_BG if is_active else SIDEBAR_BTN_INACTIVE,
            text_hex=PURE_WHITE if is_active else SIDEBAR_BTN_TEXT,
            border_hex=SIDEBAR_ACTIVE_BORDER if is_active else SIDEBAR_BTN_BORDER,
            border_pt=1.0 if is_active else 0.75,
            font_size=8.4,
            bold=is_active,
            align=1,
            margin_left=8.0,
            margin_right=4.0,
            corner_radius=0.16,
            placement=3,
            print_object=False,
        )
        y += btn_pitch

    y += 4.0
    if is_dashboard:
        sess_lbl = ws.Shapes.AddShape(5, sb_left, y, sb_width, 18.0)
        sess_lbl.Name = "lblDash_ActiveUser"
        sess_lbl.Placement = 3
        try:
            sess_lbl.DrawingObject.PrintObject = False
        except Exception:
            pass
        if sess_lbl.Adjustments.Count >= 1:
            sess_lbl.Adjustments.SetItem(1, 0.22) if hasattr(sess_lbl.Adjustments, "SetItem") else sess_lbl.Adjustments.__setitem__(1, 0.22)
        sess_lbl.Fill.Visible = -1
        sess_lbl.Fill.Solid()
        sess_lbl.Fill.ForeColor.RGB = bgr(SIDEBAR_BTN_INACTIVE)
        sess_lbl.Line.Visible = -1
        sess_lbl.Line.ForeColor.RGB = bgr(SIDEBAR_BTN_BORDER)
        sess_lbl.Line.Weight = 0.75
        stf = sess_lbl.TextFrame2
        stf.VerticalAnchor = 3
        stf.WordWrap = 0
        stf.MarginLeft = 6
        stf.MarginRight = 4
        str_rng = stf.TextRange
        str_rng.Text = "User: buildx (Admin)"
        str_rng.ParagraphFormat.Alignment = 1
        str_rng.Font.Name = "Calibri"
        str_rng.Font.Size = 8.2
        str_rng.Font.Bold = -1
        str_rng.Font.Fill.ForeColor.RGB = bgr(SIDEBAR_BTN_TEXT)
        y += 21.0

        half_w = (sb_width - 5.0) / 2.0
        create_styled_button(
            ws=ws,
            shape_name="btnDash_SwitchUser",
            caption="Switch User",
            macro_name="LogoutAndSwitchUser",
            left=sb_left,
            top=y,
            width=half_w,
            height=18.0,
            fill_hex=SIDEBAR_BTN_INACTIVE,
            text_hex=SIDEBAR_BTN_TEXT,
            border_hex=SIDEBAR_BTN_BORDER,
            border_pt=0.75,
            font_size=7.8,
            bold=True,
            align=2,
            corner_radius=0.20,
            placement=3,
            print_object=False,
        )
        create_styled_button(
            ws=ws,
            shape_name="btnDash_ChangePass",
            caption="Change Pass",
            macro_name="OpenChangePasswordForm",
            left=sb_left + half_w + 5.0,
            top=y,
            width=half_w,
            height=18.0,
            fill_hex=SIDEBAR_BTN_INACTIVE,
            text_hex=SIDEBAR_BTN_TEXT,
            border_hex=SIDEBAR_BTN_BORDER,
            border_pt=0.75,
            font_size=7.8,
            bold=True,
            align=2,
            corner_radius=0.20,
            placement=3,
            print_object=False,
        )
        y += 21.0

        create_styled_button(
            ws=ws,
            shape_name="btnDash_BackupNow",
            caption="Backup Now",
            macro_name="CreateManualBackup",
            left=sb_left,
            top=y,
            width=sb_width,
            height=19.5,
            fill_hex=EMERALD_TEXT,
            text_hex=PURE_WHITE,
            border_hex=EMERALD_DARK,
            border_pt=0.9,
            font_size=8.4,
            bold=True,
            align=2,
            corner_radius=0.20,
            placement=3,
            print_object=False,
        )
        y += 22.5

        ver_pill = ws.Shapes.AddShape(5, sb_left, y, sb_width, 16.5)
        ver_pill.Name = "lblDash_VersionBadge"
        ver_pill.Placement = 3
        try:
            ver_pill.DrawingObject.PrintObject = False
        except Exception:
            pass
        if ver_pill.Adjustments.Count >= 1:
            ver_pill.Adjustments.SetItem(1, 0.22) if hasattr(ver_pill.Adjustments, "SetItem") else ver_pill.Adjustments.__setitem__(1, 0.22)
        ver_pill.Fill.Visible = -1
        ver_pill.Fill.Solid()
        ver_pill.Fill.ForeColor.RGB = bgr(SIDEBAR_BTN_INACTIVE)
        ver_pill.Line.Visible = -1
        ver_pill.Line.ForeColor.RGB = bgr(SIDEBAR_ACTIVE_BG)
        ver_pill.Line.Weight = 0.75
        vtf = ver_pill.TextFrame2
        vtf.VerticalAnchor = 3
        vtf.WordWrap = 0
        vtf.MarginLeft = 4
        vtf.MarginRight = 4
        vtr = vtf.TextRange
        vtr.Text = f"{SOFTWARE_NAME} • {APP_VERSION}"
        vtr.ParagraphFormat.Alignment = 2
        vtr.Font.Name = "Calibri"
        vtr.Font.Size = 7.4
        vtr.Font.Bold = -1
        vtr.Font.Fill.ForeColor.RGB = bgr(SIDEBAR_ACTIVE_BORDER)
    else:
        create_styled_button(
            ws=ws,
            shape_name="btnNav_Backup",
            caption="Backup Now",
            macro_name="CreateManualBackup",
            left=sb_left,
            top=y,
            width=sb_width,
            height=20.0,
            fill_hex=EMERALD_TEXT,
            text_hex=PURE_WHITE,
            border_hex=EMERALD_DARK,
            border_pt=0.9,
            font_size=8.5,
            bold=True,
            align=2,
            corner_radius=0.20,
            placement=3,
            print_object=False,
        )


def build_sidebar_and_top_header_and_freeze_panes(excel, wb) -> None:
    """Create persistent Dark Navy Left Sidebar (A:C), Slim Top Header Bar (Row 1), and Dual Freeze Panes across all 19 sheets."""
    printable_set = {"03_Credit_Memo", "04_Topsheet", "12_Customer_Ledger", "13_Due_Report", "18_Daily_Summary_Report", "19_Discount_Ledger"}

    for sname in TOP_NAV_SHEETS:
        print(f"    [6.9] Sidebar+Header -> {sname}", flush=True)
        ws = wb.Worksheets(sname)
        ws.Activate()
        try:
            ws.DisplayPageBreaks = False
        except Exception:
            pass

        ws.Columns("A").Hidden = False
        ws.Columns("B").Hidden = False
        ws.Columns("C").Hidden = False
        ws.Columns("A").ColumnWidth = 2.0
        ws.Columns("B").ColumnWidth = 25.0
        ws.Columns("C").ColumnWidth = 2.0

        render_unified_sidebar_rail(ws, active_sheet_name=sname, top_start_row=3, is_dashboard=False)

        # Row 1 (D1:CZ1): Slim Crisp White Top Header Bar w/ #CBD5E1 bottom border
        ws.Rows(1).RowHeight = 30.0
        r1 = ws.Range("D1:CZ1")
        r1.UnMerge()
        r1.ClearContents()
        r1.Interior.Color = bgr(PURE_WHITE)
        r1.Locked = True
        r1.FormulaHidden = True
        for edge in (7, 8, 10, 11, 12):
            try:
                r1.Borders(edge).LineStyle = -4142
            except Exception:
                pass
        r1_bot = r1.Borders(9)
        r1_bot.LineStyle = 1
        r1_bot.Weight = 2
        r1_bot.Color = bgr(BORDER_SLATE)

        page_title = SIDEBAR_PAGE_TITLES.get(sname, sname)
        d1 = ws.Range("D1")
        d1.Formula = f'=Settings!$F$6 & "   •   " & "{page_title}"'
        d1.Font.Name = "Calibri"
        d1.Font.Size = 11.5
        d1.Font.Bold = True
        d1.Font.Color = bgr(DEEP_SLATE)
        d1.WrapText = False
        d1.VerticalAlignment = -4108
        d1.HorizontalAlignment = -4131
        d1.IndentLevel = 1

        # Row 2 (D2:CZ2): 6pt crisp canvas spacer
        ws.Rows(2).RowHeight = 6.0
        r2 = ws.Range("D2:CZ2")
        r2.UnMerge()
        r2.ClearContents()
        r2.Interior.Color = bgr(PURE_WHITE if sname in printable_set else CANVAS_BG)
        r2.Locked = True
        r2.FormulaHidden = True
        for edge in (7, 8, 9, 10, 11, 12):
            try:
                r2.Borders(edge).LineStyle = -4142
            except Exception:
                pass

        # Slim non-print Top Header Quick Actions on right (strictly excluded from PrintArea)
        create_styled_button(
            ws=ws,
            shape_name="btnTopHdr_NewBill",
            caption="+ New Credit Memo",
            macro_name="Nav_NewCreditMemo",
            left=560.0,
            top=5.0,
            width=90.0,
            height=20.0,
            fill_hex=BUILDX_ORANGE_SOFT,
            text_hex=BUILDX_ORANGE,
            border_hex=BUILDX_ORANGE,
            border_pt=0.9,
            font_size=8.0,
            bold=True,
            align=2,
            margin_left=2.0,
            margin_right=2.0,
            corner_radius=0.22,
            placement=3,
            print_object=False,
        )
        create_styled_button(
            ws=ws,
            shape_name="btnTopHdr_Backup",
            caption="BACKUP NOW",
            macro_name="CreateManualBackup",
            left=656.0,
            top=5.0,
            width=72.0,
            height=20.0,
            fill_hex=EMERALD_TEXT,
            text_hex=PURE_WHITE,
            border_hex=EMERALD_DARK,
            border_pt=1.0,
            font_size=7.8,
            bold=True,
            align=2,
            margin_left=2.0,
            margin_right=2.0,
            corner_radius=0.22,
            placement=3,
            print_object=False,
        )

        # Dual Freeze Panes (Pinned Left Sidebar A:C + Pinned Top Header/Table Banner)
        excel.ActiveWindow.FreezePanes = False
        excel.ActiveWindow.DisplayHeadings = False
        excel.ActiveWindow.DisplayGridlines = False
        excel.ActiveWindow.ScrollRow = 1
        excel.ActiveWindow.ScrollColumn = 1
        ws.Range(FREEZE_ANCHORS[sname]).Select()
        excel.ActiveWindow.FreezePanes = True


# ---------------------------------------------------------------------------
# Section 3: BuildX Executive Dashboard Redesign (02_Dashboard - NO row shift)
# ---------------------------------------------------------------------------
def redesign_dashboard(excel, wb, base_dir: Optional[Path] = None) -> None:
    """Rebuild 02_Dashboard with Light Pearl Slate sidebar + executive canvas referencing +2 shifted sheets."""
    ws = wb.Worksheets("02_Dashboard")
    ws.Activate()

    for idx in range(ws.ChartObjects().Count, 0, -1):
        ws.ChartObjects().Item(idx).Delete()
    for idx in range(ws.Shapes.Count, 0, -1):
        ws.Shapes.Item(idx).Delete()

    ws.Cells.UnMerge()
    ws.Cells.Clear()
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = bgr(DEEP_SLATE)

    excel.ActiveWindow.DisplayGridlines = False
    excel.ActiveWindow.DisplayHeadings = False

    col_widths = {
        "A": 2.0, "B": 25.0, "C": 2.0,
        "D": 2.5,
        "E": 16.5, "F": 8.5, "G": 13.5, "H": 14.5, "I": 10.5, "J": 12.0,
        "K": 2.5,
        "L": 19.5, "M": 10.5, "N": 13.5, "O": 10.0, "P": 13.5,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w
    ws.Columns("A:P").Hidden = False
    ws.Range("Q1:XFD1").EntireColumn.Hidden = True

    row_heights = {
        1: 8.0, 2: 22.0, 3: 22.0, 4: 22.0,
        5: 8.0, 6: 17.0, 7: 27.0, 8: 15.0, 9: 7.0,
        10: 8.0,
        25: 8.0,
        26: 21.0, 27: 20.0,
        40: 21.0, 41: 8.0, 42: 18.0, 43: 24.0, 44: 34.0,
    }
    for r in range(1, 45):
        if r in row_heights:
            ws.Rows(r).RowHeight = row_heights[r]
        elif 11 <= r <= 24:
            ws.Rows(r).RowHeight = 18.5
        elif 28 <= r <= 39:
            ws.Rows(r).RowHeight = 18.5
        else:
            ws.Rows(r).RowHeight = 16.0

    # 1. Left Navigation Sidebar (A1:C1000) — Unified Dark Navy Rail #0F172A w/ Orange Right Divider
    ws.Range("B2").Value = SOFTWARE_NAME
    ws.Range("B2").Font.Name = "Calibri"
    ws.Range("B2").Font.Size = 11.0
    ws.Range("B2").Font.Bold = True
    ws.Range("B2").WrapText = False
    ws.Range("B2").ShrinkToFit = True
    ws.Range("B2").Font.Color = bgr(PURE_WHITE)
    ws.Range("B2").VerticalAlignment = -4107

    ws.Range("B3").Formula = "=Settings!C21"
    ws.Range("B3").Font.Name = "Calibri"
    ws.Range("B3").Font.Size = 8.5
    ws.Range("B3").Font.Bold = True
    ws.Range("B3").WrapText = True
    ws.Range("B3").ShrinkToFit = True
    ws.Range("B3").Font.Color = bgr(SIDEBAR_ACTIVE_BORDER)
    ws.Range("B3").VerticalAlignment = -4160

    render_unified_sidebar_rail(ws, active_sheet_name="02_Dashboard", top_start_row=5, is_dashboard=True)
    accent_line = ws.Range("B4").Borders(9)
    accent_line.LineStyle = 1
    accent_line.Weight = -4138
    accent_line.Color = bgr(BUILDX_ORANGE)

    # 2. Executive Canvas Background (D1:P44)
    ws.Range("D1:P44").Interior.Color = bgr(CANVAS_BG)

    hdr_card = ws.Range("E2:P3")
    hdr_card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(hdr_card)

    ws.Range("E2:K2").Merge()
    ws.Range("E2").Formula = "=Settings!C6"
    ws.Range("E2").Font.Size = 13.5
    ws.Range("E2").Font.Bold = True
    ws.Range("E2").Font.Color = bgr(DEEP_SLATE)
    ws.Range("E2").IndentLevel = 1
    ws.Range("E2").WrapText = False
    ws.Range("E2").ShrinkToFit = True
    ws.Range("E2").VerticalAlignment = -4107

    ws.Range("E3:K3").Merge()
    ws.Range("E3").Formula = '=TRIM(Settings!C7)&IF(AND(TRIM(Settings!C7)<>"",TRIM(Settings!C18)<>""),"  |  ","")&TRIM(Settings!C18)'
    ws.Range("E3").Font.Size = 8.5
    ws.Range("E3").Font.Color = bgr(MUTED_SLATE)
    ws.Range("E3").IndentLevel = 1
    ws.Range("E3").WrapText = True
    ws.Range("E3").VerticalAlignment = -4160

    p_right = float(ws.Range("P2").Left) + float(ws.Range("P2").Width) - 8.0
    logo_reserved = 0.0
    search_root = base_dir if base_dir is not None else Path(__file__).resolve().parent
    dash_logo = find_buildx_logo_image(search_root)
    if dash_logo is not None and dash_logo.exists():
        card_h = float(ws.Range("P2:P3").Height)
        shp_logo = ws.Shapes.AddPicture(
            Filename=str(dash_logo),
            LinkToFile=0,
            SaveWithDocument=-1,
            Left=p_right - 34.0,
            Top=float(ws.Range("P2").Top) + 6.0,
            Width=-1,
            Height=-1,
        )
        shp_logo.Name = "imgDash_BuildxLogo"
        shp_logo.LockAspectRatio = -1
        shp_logo.Placement = 3
        try:
            shp_logo.DrawingObject.PrintObject = True
        except Exception:
            pass
        shp_logo.Height = 34.0
        if float(shp_logo.Width) > 36.0:
            shp_logo.Width = 36.0
        shp_logo.Left = p_right - float(shp_logo.Width)
        shp_logo.Top = float(ws.Range("P2").Top) + (card_h - float(shp_logo.Height)) / 2.0
        logo_reserved = float(shp_logo.Width) + 8.0

    btns_right = p_right - logo_reserved
    hdr_btn_h = 24.0
    hdr_top = float(ws.Range("P2").Top) + (float(ws.Range("P2:P3").Height) - hdr_btn_h) / 2.0
    bkp_w = 76.0
    exp_w = 80.0
    pay_w = 86.0
    cust_w = 78.0
    gap = 5.0

    x_pos = btns_right - bkp_w
    create_styled_button(
        ws=ws,
        shape_name="btnDash_TopBackup",
        caption="BACKUP NOW",
        macro_name="CreateManualBackup",
        left=x_pos,
        top=hdr_top,
        width=bkp_w,
        height=hdr_btn_h,
        fill_hex=EMERALD_TEXT,
        text_hex=PURE_WHITE,
        border_hex=EMERALD_DARK,
        border_pt=1.25,
        font_size=8.0,
        bold=True,
        align=2,
        corner_radius=0.22,
        placement=3,
        print_object=False,
    )
    x_pos -= (exp_w + gap)
    create_styled_button(
        ws=ws,
        shape_name="btnDash_BillExplorer",
        caption="A-Z Bill Explorer",
        macro_name="Nav_BillExplorer",
        left=x_pos,
        top=hdr_top,
        width=exp_w,
        height=hdr_btn_h,
        fill_hex=BUILDX_ORANGE,
        text_hex=PURE_WHITE,
        border_hex=BUILDX_ORANGE_DARK,
        border_pt=1.0,
        font_size=8.0,
        bold=True,
        align=2,
        corner_radius=0.22,
        placement=3,
        print_object=False,
    )
    x_pos -= (pay_w + gap)
    create_styled_button(
        ws=ws,
        shape_name="btnDash_ReceivePayment",
        caption="+ Receive Payment",
        macro_name="OpenPaymentEntryBox",
        left=x_pos,
        top=hdr_top,
        width=pay_w,
        height=hdr_btn_h,
        fill_hex=DEEP_SLATE,
        text_hex=PURE_WHITE,
        border_hex="#020617",
        border_pt=1.0,
        font_size=8.0,
        bold=True,
        align=2,
        corner_radius=0.22,
        placement=3,
        print_object=False,
    )
    x_pos -= (cust_w + gap)
    create_styled_button(
        ws=ws,
        shape_name="btnDash_AddCustomer",
        caption="+ Add Customer",
        macro_name="Nav_QuickAddCustomer",
        left=x_pos,
        top=hdr_top,
        width=cust_w,
        height=hdr_btn_h,
        fill_hex=BUILDX_ORANGE_SOFT,
        text_hex=BUILDX_ORANGE,
        border_hex=BUILDX_ORANGE_BORDER,
        border_pt=1.0,
        font_size=8.0,
        bold=True,
        align=2,
        corner_radius=0.22,
        placement=3,
        print_object=False,
    )

    # 2b. Dedicated Dashboard Heading Row (E4:P4)
    title_bar = ws.Range("E4:P4")
    title_bar.Merge()
    title_bar.Interior.Color = bgr(COOL_SLATE)
    set_grid_borders(title_bar, BORDER_SLATE, weight=2)
    title_btm = title_bar.Borders(9)
    title_btm.LineStyle = 1
    title_btm.Weight = -4138
    title_btm.Color = bgr(BUILDX_ORANGE)
    ws.Range("E4").Value = "EXECUTIVE BILLING DASHBOARD"
    ws.Range("E4").Font.Name = "Calibri"
    ws.Range("E4").Font.Size = 10.5
    ws.Range("E4").Font.Bold = True
    ws.Range("E4").Font.Color = bgr(DEEP_SLATE)
    ws.Range("E4").HorizontalAlignment = -4131
    ws.Range("E4").IndentLevel = 1
    ws.Range("E4").VerticalAlignment = -4108

    # 3. KPI Card Strip (Rows 6:9 -> 5 cards incl. TOTAL PRESENT DUE)
    kpi_specs = [
        (
            "E", "F", BUILDX_ORANGE, "TOTAL BILLED (NET)",
            "=SUM('06_Bill_Register'!$K$7:$K$5002)", "#,##0",
            '="Gross: "&TEXT(SUM(\'06_Bill_Register\'!$R$7:$R$5002),"#,##0")&" | Disc: "&TEXT(SUM(\'06_Bill_Register\'!$Q$7:$Q$5002),"#,##0")',
        ),
        (
            "G", "H", CRIMSON_TEXT, "TOTAL PRESENT DUE",
            "=SUM('08_Customer_Master'!$J$11:$J$502)+SUM('06_Bill_Register'!$K$7:$K$5002)-SUM('11_Payment_Register'!$I$7:$I$5002)-SUM('11_Payment_Register'!$K$7:$K$5002)", "#,##0",
            '="Collected: "&TEXT(SUM(\'11_Payment_Register\'!$I$7:$I$5002)+SUM(\'11_Payment_Register\'!$K$7:$K$5002),"#,##0")&" | B/F: "&TEXT(SUM(\'08_Customer_Master\'!$J$11:$J$502),"#,##0")',
        ),
        (
            "I", "J", SOFT_BLUE, "SAVED BILLS",
            "=COUNTA('06_Bill_Register'!$A$7:$A$5002)", "#,##0",
            '="Avg: "&TEXT(IFERROR(SUM(\'06_Bill_Register\'!$K$7:$K$5002)/COUNTA(\'06_Bill_Register\'!$A$7:$A$5002),0),"#,##0")',
        ),
        (
            "L", "M", EMERALD_TEXT, "ACTIVE CUSTOMERS",
            '=COUNTIF(\'08_Customer_Master\'!$F$11:$F$502,"Active")', "#,##0",
            '="Billed Clients: "&COUNTIF(\'08_Customer_Master\'!$G$11:$G$502,">0")',
        ),
        (
            "N", "P", AMBER_TEXT, "TOTAL FUEL SOLD (L)",
            '=SUMIFS(\'07_Bill_Items_DB\'!$F$7:$F$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Octen")'
            '+SUMIFS(\'07_Bill_Items_DB\'!$F$7:$F$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Petrol")'
            '+SUMIFS(\'07_Bill_Items_DB\'!$F$7:$F$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Diesel")',
            "#,##0.00",
            '="Active Products: "&COUNTIF(\'09_Product_Master\'!$F$12:$F$206,"Active")',
        ),
    ]

    for c1, c2, top_hex, title_txt, val_formula, num_fmt, sub_formula in kpi_specs:
        card = ws.Range(f"{c1}6:{c2}9")
        card.Interior.Color = bgr(PURE_WHITE)
        set_neumorphic_card_borders(card)
        top_bar = card.Borders(8)
        top_bar.LineStyle = 1
        top_bar.Weight = 4
        top_bar.Color = bgr(top_hex)

        ws.Range(f"{c1}6:{c2}6").Merge()
        t_cell = ws.Range(f"{c1}6")
        t_cell.Value = title_txt
        t_cell.Font.Size = 8.5
        t_cell.Font.Bold = True
        t_cell.Font.Color = bgr(MUTED_SLATE)
        t_cell.IndentLevel = 1
        t_cell.VerticalAlignment = -4107

        ws.Range(f"{c1}7:{c2}7").Merge()
        v_cell = ws.Range(f"{c1}7")
        v_cell.Formula = val_formula
        v_cell.NumberFormat = num_fmt
        v_cell.Font.Size = 16
        v_cell.Font.Bold = True
        v_cell.Font.Color = bgr(DEEP_SLATE)
        v_cell.HorizontalAlignment = -4131
        v_cell.IndentLevel = 1
        v_cell.VerticalAlignment = -4108

        ws.Range(f"{c1}8:{c2}8").Merge()
        s_cell = ws.Range(f"{c1}8")
        s_cell.Formula = sub_formula
        s_cell.Font.Size = 8.5
        s_cell.Font.Color = bgr(MUTED_SLATE)
        s_cell.IndentLevel = 1
        s_cell.VerticalAlignment = -4160

    # 4a. Left Card: Monthly Billing Performance (2026) -> E26:J40
    left_card = ws.Range("E26:J40")
    left_card.Interior.Color = bgr(PURE_WHITE)
    set_outer_border(left_card, BORDER_HAIRLINE, weight=2)

    ws.Range("E26:J26").Merge()
    ws.Range("E26").Value = "MONTHLY BILLING PERFORMANCE (2026)"
    ws.Range("E26").Font.Size = 10.5
    ws.Range("E26").Font.Bold = True
    ws.Range("E26").Font.Color = bgr(DEEP_SLATE)
    ws.Range("E26").IndentLevel = 1
    ws.Range("E26").VerticalAlignment = -4108
    m_bdr = ws.Range("E26:J26").Borders(9)
    m_bdr.LineStyle = 1
    m_bdr.Weight = -4138
    m_bdr.Color = bgr(BUILDX_ORANGE)

    m_headers = [
        ("E", "Month", -4131),
        ("F", "Bills", -4152),
        ("G", "Subtotal", -4152),
        ("H", "Grand Total", -4152),
        ("I", "Share %", -4152),
        ("J", "Avg Bill", -4152),
    ]
    ws.Range("E27:J27").Interior.Color = bgr(COOL_SLATE)
    set_grid_borders(ws.Range("E27:J27"), BORDER_SLATE, weight=2)
    for col, htxt, halign in m_headers:
        c = ws.Range(f"{col}27")
        c.Value = htxt
        c.Font.Size = 9.5
        c.Font.Bold = True
        c.Font.Color = bgr(DEEP_SLATE)
        c.HorizontalAlignment = halign
        c.VerticalAlignment = -4108
        if halign == -4131:
            c.IndentLevel = 1

    months = [
        "January 2026", "February 2026", "March 2026", "April 2026",
        "May 2026", "June 2026", "July 2026", "August 2026",
        "September 2026", "October 2026", "November 2026", "December 2026",
    ]
    for idx, mname in enumerate(months):
        r = 28 + idx
        bg_hex = PURE_WHITE if idx % 2 == 0 else CANVAS_BG
        ws.Range(f"E{r}:J{r}").Interior.Color = bgr(bg_hex)
        set_grid_borders(ws.Range(f"E{r}:J{r}"), BORDER_HAIRLINE, weight=2)

        ws.Range(f"E{r}").Value = mname
        ws.Range(f"E{r}").Font.Color = bgr(SLATE_700)
        ws.Range(f"E{r}").IndentLevel = 1

        ws.Range(f"F{r}").Formula = f"=COUNTIF('06_Bill_Register'!$C$7:$C$5002,E{r})"
        ws.Range(f"F{r}").NumberFormat = "#,##0"

        ws.Range(f"G{r}").Formula = f"=SUMIF('06_Bill_Register'!$C$7:$C$5002,E{r},'06_Bill_Register'!$H$7:$H$5002)"
        ws.Range(f"G{r}").NumberFormat = "#,##0.00"

        ws.Range(f"H{r}").Formula = f"=SUMIF('06_Bill_Register'!$C$7:$C$5002,E{r},'06_Bill_Register'!$K$7:$K$5002)"
        ws.Range(f"H{r}").NumberFormat = "#,##0.00"
        ws.Range(f"H{r}").Font.Bold = True

        ws.Range(f"I{r}").Formula = f"=IF($H$40=0,0,H{r}/$H$40)"
        ws.Range(f"I{r}").NumberFormat = "0.0%"
        ws.Range(f"I{r}").Font.Color = bgr(MUTED_SLATE)

        ws.Range(f"J{r}").Formula = f"=IF(F{r}=0,0,H{r}/F{r})"
        ws.Range(f"J{r}").NumberFormat = "#,##0"
        ws.Range(f"J{r}").Font.Color = bgr(MUTED_SLATE)

        ws.Range(f"F{r}:J{r}").HorizontalAlignment = -4152

    tot_rng = ws.Range("E40:J40")
    tot_rng.Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    set_grid_borders(tot_rng, BORDER_HAIRLINE, weight=2)
    tot_top = tot_rng.Borders(8)
    tot_top.LineStyle = 1
    tot_top.Weight = -4138
    tot_top.Color = bgr(BUILDX_ORANGE)

    ws.Range("E40").Value = "ANNUAL TOTAL"
    ws.Range("E40").IndentLevel = 1
    ws.Range("F40").Formula = "=SUM(F28:F39)"
    ws.Range("F40").NumberFormat = "#,##0"
    ws.Range("G40").Formula = "=SUM(G28:G39)"
    ws.Range("G40").NumberFormat = "#,##0.00"
    ws.Range("H40").Formula = "=SUM(H28:H39)"
    ws.Range("H40").NumberFormat = "#,##0.00"
    ws.Range("I40").Formula = "=SUM(I28:I39)"
    ws.Range("I40").NumberFormat = "0.0%"
    ws.Range("J40").Formula = "=IF(F40=0,0,H40/F40)"
    ws.Range("J40").NumberFormat = "#,##0"
    ws.Range("F40:J40").HorizontalAlignment = -4152
    tot_rng.Font.Bold = True
    tot_rng.Font.Color = bgr(DEEP_SLATE)

    # 4b. Right Card Top Block: Product Group Breakdown -> L26:P31
    pg_card = ws.Range("L26:P31")
    pg_card.Interior.Color = bgr(PURE_WHITE)
    set_outer_border(pg_card, BORDER_HAIRLINE, weight=2)

    ws.Range("L26:P26").Merge()
    ws.Range("L26").Value = "PRODUCT GROUP BREAKDOWN"
    ws.Range("L26").Font.Size = 10.5
    ws.Range("L26").Font.Bold = True
    ws.Range("L26").Font.Color = bgr(DEEP_SLATE)
    ws.Range("L26").IndentLevel = 1
    ws.Range("L26").VerticalAlignment = -4108
    pg_bdr = ws.Range("L26:P26").Borders(9)
    pg_bdr.LineStyle = 1
    pg_bdr.Weight = -4138
    pg_bdr.Color = bgr(BUILDX_ORANGE)

    pg_headers = [
        ("L", "Product Group", -4131),
        ("M", "Qty", -4152),
        ("N", "Revenue", -4152),
        ("O", "Share %", -4152),
        ("P", "Avg Rate", -4152),
    ]
    ws.Range("L27:P27").Interior.Color = bgr(COOL_SLATE)
    set_grid_borders(ws.Range("L27:P27"), BORDER_SLATE, weight=2)
    for col, htxt, halign in pg_headers:
        c = ws.Range(f"{col}27")
        c.Value = htxt
        c.Font.Size = 9.5
        c.Font.Bold = True
        c.Font.Color = bgr(DEEP_SLATE)
        c.HorizontalAlignment = halign
        c.VerticalAlignment = -4108
        if halign == -4131:
            c.IndentLevel = 1

    prod_groups = [
        (
            "Octen",
            '=SUMIFS(\'07_Bill_Items_DB\'!$F$7:$F$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Octen")',
            '=SUMIFS(\'07_Bill_Items_DB\'!$H$7:$H$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Octen")',
        ),
        (
            "Petrol",
            '=SUMIFS(\'07_Bill_Items_DB\'!$F$7:$F$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Petrol")',
            '=SUMIFS(\'07_Bill_Items_DB\'!$H$7:$H$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Petrol")',
        ),
        (
            "Diesel",
            '=SUMIFS(\'07_Bill_Items_DB\'!$F$7:$F$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Diesel")',
            '=SUMIFS(\'07_Bill_Items_DB\'!$H$7:$H$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"Diesel")',
        ),
        (
            "Lubricants & Others",
            '=SUMIFS(\'07_Bill_Items_DB\'!$F$7:$F$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"<>Octen",\'07_Bill_Items_DB\'!$D$7:$D$15002,"<>Petrol",\'07_Bill_Items_DB\'!$D$7:$D$15002,"<>Diesel")',
            '=SUMIFS(\'07_Bill_Items_DB\'!$H$7:$H$15002,\'07_Bill_Items_DB\'!$D$7:$D$15002,"<>Octen",\'07_Bill_Items_DB\'!$D$7:$D$15002,"<>Petrol",\'07_Bill_Items_DB\'!$D$7:$D$15002,"<>Diesel")',
        ),
    ]
    for idx, (gname, qty_f, rev_f) in enumerate(prod_groups):
        r = 28 + idx
        bg_hex = PURE_WHITE if idx % 2 == 0 else CANVAS_BG
        ws.Range(f"L{r}:P{r}").Interior.Color = bgr(bg_hex)
        set_grid_borders(ws.Range(f"L{r}:P{r}"), BORDER_HAIRLINE, weight=2)

        ws.Range(f"L{r}").Value = gname
        ws.Range(f"L{r}").IndentLevel = 1
        ws.Range(f"L{r}").Font.Color = bgr(SLATE_700)

        ws.Range(f"M{r}").Formula = qty_f
        ws.Range(f"M{r}").NumberFormat = "#,##0.00"
        ws.Range(f"N{r}").Formula = rev_f
        ws.Range(f"N{r}").NumberFormat = "#,##0.00"
        ws.Range(f"N{r}").Font.Bold = True
        ws.Range(f"O{r}").Formula = f"=IF(SUM($N$28:$N$31)=0,0,N{r}/SUM($N$28:$N$31))"
        ws.Range(f"O{r}").NumberFormat = "0.0%"
        ws.Range(f"O{r}").Font.Color = bgr(MUTED_SLATE)
        ws.Range(f"P{r}").Formula = f"=IF(M{r}=0,0,N{r}/M{r})"
        ws.Range(f"P{r}").NumberFormat = "#,##0.00"
        ws.Range(f"P{r}").Font.Color = bgr(MUTED_SLATE)
        ws.Range(f"M{r}:P{r}").HorizontalAlignment = -4152

    # 4c. Right Card Bottom Block: Top 5 Billed Customers -> L33:P40
    top_card = ws.Range("L33:P40")
    top_card.Interior.Color = bgr(PURE_WHITE)
    set_outer_border(top_card, BORDER_HAIRLINE, weight=2)

    ws.Range("L33:P33").Merge()
    ws.Range("L33").Value = "TOP 5 BILLED CUSTOMERS"
    ws.Range("L33").Font.Size = 10.5
    ws.Range("L33").Font.Bold = True
    ws.Range("L33").Font.Color = bgr(DEEP_SLATE)
    ws.Range("L33").IndentLevel = 1
    ws.Range("L33").VerticalAlignment = -4108
    tc_bdr = ws.Range("L33:P33").Borders(9)
    tc_bdr.LineStyle = 1
    tc_bdr.Weight = -4138
    tc_bdr.Color = bgr(BUILDX_ORANGE)

    ws.Range("L34:P34").Interior.Color = bgr(COOL_SLATE)
    set_grid_borders(ws.Range("L34:P34"), BORDER_SLATE, weight=2)
    ws.Range("L34:M34").Merge()
    ws.Range("L34").Value = "Customer Name"
    ws.Range("L34").HorizontalAlignment = -4131
    ws.Range("L34").IndentLevel = 1
    ws.Range("N34").Value = "Cust ID"
    ws.Range("N34").HorizontalAlignment = -4108
    ws.Range("O34").Value = "Bills"
    ws.Range("O34").HorizontalAlignment = -4152
    ws.Range("P34").Value = "Total Billed"
    ws.Range("P34").HorizontalAlignment = -4152
    ws.Range("L34:P34").Font.Size = 9.5
    ws.Range("L34:P34").Font.Bold = True
    ws.Range("L34:P34").Font.Color = bgr(DEEP_SLATE)
    ws.Range("L34:P34").VerticalAlignment = -4108

    for k in range(1, 6):
        r = 34 + k
        bg_hex = BUILDX_ORANGE_SOFT if k == 1 else (PURE_WHITE if k % 2 == 0 else CANVAS_BG)
        row_rng = ws.Range(f"L{r}:P{r}")
        row_rng.Interior.Color = bgr(bg_hex)
        set_grid_borders(row_rng, BORDER_HAIRLINE, weight=2)

        ws.Range(f"L{r}:M{r}").Merge()
        lg_expr = f"IFERROR(LARGE('08_Customer_Master'!$G$11:$G$502,{k}),0)"
        ws.Range(f"L{r}").Formula = (
            f'=IF({lg_expr}<=0,"",INDEX(\'08_Customer_Master\'!$C$11:$C$502,'
            f'MATCH({lg_expr},\'08_Customer_Master\'!$G$11:$G$502,0)))'
        )
        ws.Range(f"L{r}").IndentLevel = 1
        ws.Range(f"L{r}").Font.Color = bgr(DEEP_SLATE if k == 1 else SLATE_700)
        ws.Range(f"L{r}").Font.Bold = (k == 1)

        ws.Range(f"N{r}").Formula = (
            f'=IF(L{r}="","",INDEX(\'08_Customer_Master\'!$A$11:$A$502,'
            f'MATCH({lg_expr},\'08_Customer_Master\'!$G$11:$G$502,0)))'
        )
        ws.Range(f"N{r}").NumberFormat = "0"
        ws.Range(f"N{r}").HorizontalAlignment = -4108
        ws.Range(f"N{r}").Font.Color = bgr(MUTED_SLATE)

        ws.Range(f"O{r}").Formula = f'=IF(N{r}="","",COUNTIF(\'06_Bill_Register\'!$D$7:$D$5002,N{r}))'
        ws.Range(f"O{r}").NumberFormat = "#,##0"
        ws.Range(f"O{r}").HorizontalAlignment = -4152

        ws.Range(f"P{r}").Formula = f'=IF(L{r}="","",{lg_expr})'
        ws.Range(f"P{r}").NumberFormat = "#,##0.00"
        ws.Range(f"P{r}").HorizontalAlignment = -4152
        ws.Range(f"P{r}").Font.Bold = True
        ws.Range(f"P{r}").Font.Color = bgr(BUILDX_ORANGE if k == 1 else DEEP_SLATE)

    t5_tot = ws.Range("L40:P40")
    t5_tot.Interior.Color = bgr(CANVAS_BG)
    set_grid_borders(t5_tot, BORDER_HAIRLINE, weight=2)
    ws.Range("L40:O40").Merge()
    ws.Range("L40").Value = "TOP 5 CUSTOMERS SUBTOTAL"
    ws.Range("L40").IndentLevel = 1
    ws.Range("L40").Font.Size = 9
    ws.Range("L40").Font.Bold = True
    ws.Range("L40").Font.Color = bgr(SLATE_700)
    ws.Range("P40").Formula = "=SUM(P35:P39)"
    ws.Range("P40").NumberFormat = "#,##0.00"
    ws.Range("P40").HorizontalAlignment = -4152
    ws.Range("P40").Font.Bold = True
    ws.Range("P40").Font.Color = bgr(DEEP_SLATE)

    # 5. Charts Row (Rows 11:24)
    c1_left = float(ws.Range("E11").Left)
    c1_top = float(ws.Range("E11").Top)
    c1_width = float(ws.Range("J11").Left) + float(ws.Range("J11").Width) - c1_left
    c1_height = float(ws.Range("E24").Top) + float(ws.Range("E24").Height) - c1_top

    co1 = ws.ChartObjects().Add(c1_left, c1_top, c1_width, c1_height)
    co1.Name = "chtMonthlyRevenue"
    ch1 = co1.Chart
    ch1.ChartType = 51
    while ch1.SeriesCollection().Count > 0:
        ch1.SeriesCollection(1).Delete()
    s1 = ch1.SeriesCollection().NewSeries()
    s1.Name = "Grand Total"
    s1.XValues = ws.Range("E28:E39")
    s1.Values = ws.Range("H28:H39")
    s1.Format.Fill.Visible = -1
    s1.Format.Fill.Solid()
    s1.Format.Fill.ForeColor.RGB = bgr(BUILDX_ORANGE)
    s1.Format.Line.Visible = 0

    ch1.HasLegend = False
    ch1.HasTitle = True
    ch1.ChartTitle.Text = "Monthly Billed Revenue (2026)"
    ch1.ChartTitle.Font.Name = "Calibri"
    ch1.ChartTitle.Font.Size = 11
    ch1.ChartTitle.Font.Bold = True
    ch1.ChartTitle.Font.Color = bgr(DEEP_SLATE)

    ch1.ChartArea.Format.Fill.Solid()
    ch1.ChartArea.Format.Fill.ForeColor.RGB = bgr(PURE_WHITE)
    ch1.ChartArea.Format.Line.Visible = -1
    ch1.ChartArea.Format.Line.ForeColor.RGB = bgr(BORDER_HAIRLINE)
    ch1.ChartArea.Format.Line.Weight = 1.0
    ch1.PlotArea.Format.Fill.Solid()
    ch1.PlotArea.Format.Fill.ForeColor.RGB = bgr(PURE_WHITE)
    ch1.PlotArea.Format.Line.Visible = 0
    try:
        co1.RoundedCorners = True
        co1.ShapeRange.Shadow.Visible = -1
        co1.ShapeRange.Shadow.OffsetX = 1.5
        co1.ShapeRange.Shadow.OffsetY = 2.5
        co1.ShapeRange.Shadow.Blur = 6.0
        co1.ShapeRange.Shadow.Transparency = 0.80
    except Exception:
        pass

    ax_x = ch1.Axes(1)
    ax_x.TickLabels.Font.Name = "Calibri"
    ax_x.TickLabels.Font.Size = 8
    ax_x.TickLabels.Font.Color = bgr(MUTED_SLATE)
    ax_x.Format.Line.ForeColor.RGB = bgr(BORDER_HAIRLINE)

    ax_y = ch1.Axes(2)
    ax_y.TickLabels.NumberFormat = "#,##0"
    ax_y.TickLabels.Font.Name = "Calibri"
    ax_y.TickLabels.Font.Size = 8.5
    ax_y.TickLabels.Font.Color = bgr(MUTED_SLATE)
    ax_y.Format.Line.Visible = 0
    ax_y.HasMajorGridlines = True
    ax_y.MajorGridlines.Format.Line.ForeColor.RGB = bgr(BORDER_HAIRLINE)
    ax_y.MajorGridlines.Format.Line.Weight = 0.75

    c2_left = float(ws.Range("L11").Left)
    c2_top = float(ws.Range("L11").Top)
    c2_width = float(ws.Range("P11").Left) + float(ws.Range("P11").Width) - c2_left
    c2_height = float(ws.Range("L24").Top) + float(ws.Range("L24").Height) - c2_top

    co2 = ws.ChartObjects().Add(c2_left, c2_top, c2_width, c2_height)
    co2.Name = "chtSalesMix"
    ch2 = co2.Chart
    ch2.ChartType = -4120
    while ch2.SeriesCollection().Count > 0:
        ch2.SeriesCollection(1).Delete()
    s2 = ch2.SeriesCollection().NewSeries()
    s2.Name = "Sales Mix"
    s2.XValues = ws.Range("L28:L31")
    s2.Values = ws.Range("N28:N31")

    slice_colors = [BUILDX_ORANGE, CHART_BLUE, EMERALD_TEXT, MUTED_LIGHT]
    for pt_idx, hex_col in enumerate(slice_colors, start=1):
        pt = s2.Points(pt_idx)
        pt.Format.Fill.Visible = -1
        pt.Format.Fill.Solid()
        pt.Format.Fill.ForeColor.RGB = bgr(hex_col)
        pt.Format.Line.Visible = -1
        pt.Format.Line.ForeColor.RGB = bgr(PURE_WHITE)
        pt.Format.Line.Weight = 1.5

    s2.ApplyDataLabels()
    dl = s2.DataLabels()
    dl.ShowPercentage = True
    dl.ShowValue = False
    dl.ShowCategoryName = False
    dl.ShowSeriesName = False
    dl.Font.Name = "Calibri"
    dl.Font.Size = 8.5
    dl.Font.Bold = True
    dl.Font.Color = bgr(PURE_WHITE)

    ch2.HasLegend = True
    ch2.Legend.Position = -4107
    ch2.Legend.Font.Name = "Calibri"
    ch2.Legend.Font.Size = 8.5
    ch2.Legend.Font.Color = bgr(SLATE_700)

    ch2.HasTitle = True
    ch2.ChartTitle.Text = "Sales Mix by Product Group"
    ch2.ChartTitle.Font.Name = "Calibri"
    ch2.ChartTitle.Font.Size = 11
    ch2.ChartTitle.Font.Bold = True
    ch2.ChartTitle.Font.Color = bgr(DEEP_SLATE)

    ch2.ChartArea.Format.Fill.Solid()
    ch2.ChartArea.Format.Fill.ForeColor.RGB = bgr(PURE_WHITE)
    ch2.ChartArea.Format.Line.Visible = -1
    ch2.ChartArea.Format.Line.ForeColor.RGB = bgr(BORDER_HAIRLINE)
    ch2.ChartArea.Format.Line.Weight = 1.0
    ch2.PlotArea.Format.Fill.Solid()
    ch2.PlotArea.Format.Fill.ForeColor.RGB = bgr(PURE_WHITE)
    try:
        co2.RoundedCorners = True
        co2.ShapeRange.Shadow.Visible = -1
        co2.ShapeRange.Shadow.OffsetX = 1.5
        co2.ShapeRange.Shadow.OffsetY = 2.5
        co2.ShapeRange.Shadow.Blur = 6.0
        co2.ShapeRange.Shadow.Transparency = 0.80
    except Exception:
        pass

    # 6. Dashboard Landscape A4 Print Area ($E$2:$P$42, Fit to 1 Page Wide)
    ps_dash = ws.PageSetup
    ps_dash.PrintArea = "$E$2:$P$42"
    ps_dash.PaperSize = 9        # xlPaperA4
    ps_dash.Orientation = 2      # xlLandscape
    ps_dash.Zoom = False
    ps_dash.FitToPagesWide = 1
    ps_dash.FitToPagesTall = False
    ps_dash.CenterHorizontally = True
    ps_dash.LeftMargin = excel.InchesToPoints(0.25)
    ps_dash.RightMargin = excel.InchesToPoints(0.25)
    ps_dash.TopMargin = excel.InchesToPoints(0.30)
    ps_dash.BottomMargin = excel.InchesToPoints(0.40)
    ps_dash.HeaderMargin = excel.InchesToPoints(0.15)
    ps_dash.FooterMargin = excel.InchesToPoints(0.18)
    try:
        ws.DisplayPageBreaks = False
    except Exception:
        pass
    excel.ActiveWindow.FreezePanes = False
    excel.ActiveWindow.ScrollRow = 1
    excel.ActiveWindow.ScrollColumn = 1
    ws.Range("D5").Select()
    excel.ActiveWindow.FreezePanes = True


# ---------------------------------------------------------------------------
# Section 4: 15-Year Scaling, 10_Vehicle_Master, Banners, Print, Buttons & CF
# ---------------------------------------------------------------------------

def upgrade_product_master_sheet(wb) -> None:
    """Shift tblProducts to Row 11 (data Row 12+) and build Add/Edit/Import/Sample management panel in Rows 5-9."""
    ws_prod = wb.Worksheets("09_Product_Master")

    # Shift original Row 7 tblProducts down 4 rows -> Header at Row 11, Data at Row 12+ (matches Customer & Vehicle Master)
    if str(ws_prod.Range("A7").Value or "").strip().lower() == "code":
        ws_prod.Range("A7:G10").EntireRow.Insert(Shift=-4121)

    for col_l, w in (("A", 11.0), ("B", 29.0), ("C", 21.0), ("D", 14.0), ("E", 19.0), ("F", 13.0), ("G", 17.0)):
        ws_prod.Columns(col_l).ColumnWidth = w

    ws_prod.Rows(3).RowHeight = 20.0
    ws_prod.Rows(4).RowHeight = 20.0
    ws_prod.Rows(5).RowHeight = 26.0
    ws_prod.Rows(6).RowHeight = 22.0
    ws_prod.Rows(7).RowHeight = 21.0
    ws_prod.Rows(8).RowHeight = 25.0
    ws_prod.Rows(9).RowHeight = 28.0
    ws_prod.Rows(10).RowHeight = 8.0
    ws_prod.Rows(11).RowHeight = 22.0

    ws_prod.Columns("Z").Hidden = True
    ws_prod.Range("Z8").Value = 0

    ws_prod.Range("A5:G10").UnMerge()
    ws_prod.Range("A5:G10").ClearContents()
    for edge in (7, 8, 9, 10, 11, 12):
        try:
            ws_prod.Range("A5:G10").Borders(edge).LineStyle = -4142
        except Exception:
            pass
    ws_prod.Range("A5:G10").Interior.Color = bgr(CANVAS_BG)
    ws_prod.Range("A5:G10").Font.Name = "Calibri"
    ws_prod.Range("A5:G10").Font.Size = 10.0
    ws_prod.Range("A5:G10").Font.Bold = False
    ws_prod.Range("A5:G10").Font.Italic = False
    ws_prod.Range("A5:G10").Font.Underline = False
    ws_prod.Range("A5:G10").Font.Color = bgr(DEEP_SLATE)

    # Row 5: Sample CSV link (A5:D5) + Download button slot (E5:G5)
    ws_prod.Range("A5:D5").Merge()
    ws_prod.Hyperlinks.Add(
        Anchor=ws_prod.Range("A5"),
        Address="https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Product_Import_Sample.csv",
        TextToDisplay="Sample CSV Link: BuildX_Product_Import_Sample.csv",
    )
    ws_prod.Range("A5").Font.Name = "Calibri"
    ws_prod.Range("A5").Font.Size = 8.5
    ws_prod.Range("A5").Font.Italic = True
    ws_prod.Range("A5").Font.Underline = True
    ws_prod.Range("A5").Font.Color = bgr(SLATE_700)
    ws_prod.Range("A5").HorizontalAlignment = -4152
    ws_prod.Range("A5").VerticalAlignment = -4108

    # Row 6: Add / Edit Strip Banner
    ws_prod.Range("A6:G6").UnMerge()
    ws_prod.Range("A6:G6").Merge()
    ws_prod.Range("A6").Value = "ADD / EDIT PRODUCT (Read-Only Grid Below — Use Form Above or Select Row + 'Edit Selected')"
    ws_prod.Range("A6:G6").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws_prod.Range("A6:G6").Font.Color = bgr(DEEP_SLATE)
    ws_prod.Range("A6:G6").Font.Bold = True
    ws_prod.Range("A6:G6").Font.Size = 9.5
    ws_prod.Range("A6").IndentLevel = 1
    ws_prod.Range("A6:G6").VerticalAlignment = -4108

    # Row 7: Form Headers
    prod_form_hdrs = (
        ("A7", "Code (Auto)"),
        ("B7", "Product Name"),
        ("C7", "Category"),
        ("D7", "Unit"),
        ("E7", "Standard Price (BDT)"),
        ("F7", "Status"),
        ("G7", "Action"),
    )
    for addr, txt in prod_form_hdrs:
        ws_prod.Range(addr).Value = txt
    ws_prod.Range("A7:G7").HorizontalAlignment = -4108
    ws_prod.Range("A7:G7").VerticalAlignment = -4108

    # Row 8: Form Entry Fields
    ws_prod.Range("A8:F8").Interior.Color = bgr(PURE_WHITE)
    ws_prod.Range("G8").Interior.Color = bgr(CANVAS_BG)
    set_grid_borders(ws_prod.Range("A7:G8"), BORDER_SLATE, weight=2)
    ws_prod.Range("A9:G9").Interior.Color = bgr(CANVAS_BG)

    ws_prod.Range("A8").NumberFormat = "0"
    ws_prod.Range("A8").Formula = "=IF(COUNTA(B12:B206)=0,1,MAX(A12:A206)+1)"
    ws_prod.Range("A8").HorizontalAlignment = -4108
    ws_prod.Range("A8").Font.Bold = True
    ws_prod.Range("B8").NumberFormat = "@"
    ws_prod.Range("B8").HorizontalAlignment = -4131
    ws_prod.Range("B8").IndentLevel = 1
    ws_prod.Range("C8:D8").NumberFormat = "@"
    ws_prod.Range("C8:D8").HorizontalAlignment = -4131

    dv_cat = ws_prod.Range("C8").Validation
    dv_cat.Delete()
    dv_cat.Add(Type=3, AlertStyle=2, Operator=1, Formula1="Fuel,Lubricants & Mobil,Specialty Oil,Consumables,Coolant & Water")
    dv_cat.IgnoreBlank = True
    dv_cat.InCellDropdown = True
    dv_cat.ShowError = False

    dv_unit = ws_prod.Range("D8").Validation
    dv_unit.Delete()
    dv_unit.Add(Type=3, AlertStyle=2, Operator=1, Formula1="Liter,Liter/Can,Liter/Pcs,Pcs/Kg,Bottle,Pcs,Kg,Drum")
    dv_unit.IgnoreBlank = True
    dv_unit.InCellDropdown = True
    dv_unit.ShowError = False

    ws_prod.Range("E8").NumberFormat = "#,##0.00"
    ws_prod.Range("E8").HorizontalAlignment = -4152
    dv_pr = ws_prod.Range("E8").Validation
    dv_pr.Delete()
    dv_pr.Add(Type=2, AlertStyle=1, Operator=7, Formula1="0")  # xlValidateDecimal, xlGreaterEqual
    dv_pr.IgnoreBlank = True
    dv_pr.ErrorTitle = "Invalid Price"
    dv_pr.ErrorMessage = "Standard Price must be 0 or greater."

    ws_prod.Range("F8").Value = "Active"
    ws_prod.Range("F8").HorizontalAlignment = -4108
    dv_st = ws_prod.Range("F8").Validation
    dv_st.Delete()
    dv_st.Add(Type=3, AlertStyle=1, Operator=1, Formula1="Active,Inactive")
    dv_st.IgnoreBlank = True
    dv_st.InCellDropdown = True

    # Ensure tblProducts Col G formula points to B12+ & fill cleanly
    tbl_prod = ws_prod.ListObjects("tblProducts")
    if tbl_prod.DataBodyRange is not None:
        n_prod = tbl_prod.DataBodyRange.Rows.Count
        ws_prod.Range("G12").Formula = "=SUMIFS('07_Bill_Items_DB'!$F$7:$F$15002,'07_Bill_Items_DB'!$D$7:$D$15002,B12)"
        if n_prod > 1:
            ws_prod.Range("G12").AutoFill(Destination=ws_prod.Range(f"G12:G{11 + n_prod}"))

    # Keep cross-sheet 09_Product_Master references synchronized to rows 12..206
    ws_memo = wb.Worksheets("03_Credit_Memo")
    for r_m in range(20, 35):
        ws_memo.Range(f"A{r_m}").Formula = f'=IF(B{r_m}="","",IFERROR(INDEX(\'09_Product_Master\'!$A$12:$A$206,MATCH(B{r_m},\'09_Product_Master\'!$B$12:$B$206,0)),""))'
        ws_memo.Range(f"N{r_m}").Formula = f'=IF(B{r_m}="","",IFERROR(INDEX(\'09_Product_Master\'!$E$12:$E$206,MATCH(B{r_m},\'09_Product_Master\'!$B$12:$B$206,0)),0))'


def scale_workbook_ranges_and_explorer(wb) -> None:
    """Scale 06_Bill_Register (rows 7..5002) & formulas (to 15002 items) and upgrade 05_Bill_Explorer (2025-2045)."""
    ws_reg = wb.Worksheets("06_Bill_Register")
    ws_reg.Range("Q6").Value = "Less Amt"
    ws_reg.Range("R6").Value = "Gross Total"
    ws_reg.Columns("Q").ColumnWidth = 11.5
    ws_reg.Columns("R").ColumnWidth = 13.0
    ws_reg.Range("C7").Formula = '=IF(B7="","",TEXT(B7,"mmmm yyyy"))'
    ws_reg.Range("E7").Formula = '=IF(D7="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(D7,\'08_Customer_Master\'!$A$11:$A$502,0)),"Unknown"))'
    ws_reg.Range("H7").Formula = '=IF(A7="","",ROUND(SUMIFS(\'07_Bill_Items_DB\'!$H$7:$H$15002,\'07_Bill_Items_DB\'!$B$7:$B$15002,A7),2))'
    ws_reg.Range("J7").Formula = '=IF(A7="","",ROUND(H7*I7,2))'
    ws_reg.Range("K7").Formula = '=IF(A7="","",ROUND(MAX(0,R7-MAX(0,N(Q7))),2))'
    ws_reg.Range("M7").Formula = '=IF(A7="","",ROUND(H7*L7,2))'
    ws_reg.Range("O7").Formula = '=IF(A7="","",UPPER(E7)&"|"&UPPER(F7)&"|"&A7)'
    ws_reg.Range("P7").Formula = '=IF(AND(A7<>"",C7=\'05_Bill_Explorer\'!$C$7),COUNTIFS($C$7:$C$5002,\'05_Bill_Explorer\'!$C$7,$O$7:$O$5002,"<"&O7)+1,"")'
    ws_reg.Range("R7").Formula = '=IF(A7="","",ROUND(H7+J7+M7,2))'

    for col in ("C", "E", "H", "J", "K", "M", "O", "P", "R"):
        ws_reg.Range(f"{col}7").AutoFill(Destination=ws_reg.Range(f"{col}7:{col}5002"))

    ws_reg.Range("D7:D5002").NumberFormat = "0"
    ws_reg.Range("G7:G5002").NumberFormat = "#,##0"
    ws_reg.Range("H7:H5002").NumberFormat = "#,##0.00"
    ws_reg.Range("J7:K5002").NumberFormat = "#,##0.00"
    ws_reg.Range("M7:M5002").NumberFormat = "#,##0.00"
    ws_reg.Range("Q7:R5002").NumberFormat = "#,##0.00"
    ws_reg.Range("Q7:R5002").HorizontalAlignment = -4152

    ws_cust = wb.Worksheets("08_Customer_Master")
    ws_cust.Range("A8").Formula = "=IF(COUNTA(A11:A5002)=0,1001,MAX(A11:A5002)+1)"
    tbl_cust = ws_cust.ListObjects("tblCustomers")
    if tbl_cust.DataBodyRange is not None:
        n_cust = tbl_cust.DataBodyRange.Rows.Count
        ws_cust.Range("G11").Formula = "=SUMIFS('06_Bill_Register'!$K$7:$K$5002,'06_Bill_Register'!$D$7:$D$5002,A11)"
        if n_cust > 1:
            ws_cust.Range("G11").AutoFill(Destination=ws_cust.Range(f"G11:G{10 + n_cust}"))

    # 09_Product_Master Total Qty Sold is refreshed inside upgrade_product_master_sheet() after shifting tblProducts to Row 11

    # Upgrade 05_Bill_Explorer -> Year Selector (B7: 2025-2045) + Month Name list (A11:A22)
    ws_exp = wb.Worksheets("05_Bill_Explorer")
    ws_exp.Range("A7:B7").UnMerge()
    ws_exp.Range("A7").Value = "YEAR:"
    ws_exp.Range("A7").Font.Size = 9.5
    ws_exp.Range("A7").Font.Bold = True
    ws_exp.Range("A7").Font.Color = bgr(SLATE_700)
    ws_exp.Range("A7").HorizontalAlignment = -4152  # xlRight
    ws_exp.Range("A7").VerticalAlignment = -4108

    ws_exp.Range("B7").NumberFormat = "0"
    ws_exp.Range("B7").Value = 2026
    ws_exp.Range("B7").HorizontalAlignment = -4108
    ws_exp.Range("B7").VerticalAlignment = -4108
    year_list = ",".join(str(y) for y in range(2025, 2046))
    val_b7 = ws_exp.Range("B7").Validation
    val_b7.Delete()
    val_b7.Add(Type=3, AlertStyle=1, Operator=1, Formula1=year_list)
    val_b7.IgnoreBlank = True
    val_b7.InCellDropdown = True

    ws_exp.Range("C7").NumberFormat = "@"
    ws_exp.Range("C7").Value = "July 2026"
    ws_exp.Range("G7").Formula = "=COUNTIF('06_Bill_Register'!$C$7:$C$5002,$C$7)"
    ws_exp.Range("J7").Formula = "=SUMIF('06_Bill_Register'!$C$7:$C$5002,$C$7,'06_Bill_Register'!$K$7:$K$5002)"

    month_names = [
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December",
    ]
    for idx, mname in enumerate(month_names):
        r_m = 11 + idx
        ws_exp.Range(f"A{r_m}").NumberFormat = "@"
        ws_exp.Range(f"A{r_m}").Value = mname
        ws_exp.Range(f"B{r_m}").Formula = f'=COUNTIF(\'06_Bill_Register\'!$C$7:$C$5002,A{r_m}&" "&$B$7)'
        ws_exp.Range(f"C{r_m}").Formula = f'=SUMIF(\'06_Bill_Register\'!$C$7:$C$5002,A{r_m}&" "&$B$7,\'06_Bill_Register\'!$K$7:$K$5002)'

    for idx in range(1, 36):
        r_b = 10 + idx
        ws_exp.Range(f"F{r_b}").Formula = f'=IFERROR(INDEX(\'06_Bill_Register\'!$A$7:$A$5002,MATCH({idx},\'06_Bill_Register\'!$P$7:$P$5002,0)),"")'
        ws_exp.Range(f"G{r_b}").Formula = f'=IFERROR(INDEX(\'06_Bill_Register\'!$E$7:$E$5002,MATCH({idx},\'06_Bill_Register\'!$P$7:$P$5002,0)),"")'
        ws_exp.Range(f"H{r_b}").Formula = f'=IFERROR(INDEX(\'06_Bill_Register\'!$F$7:$F$5002,MATCH({idx},\'06_Bill_Register\'!$P$7:$P$5002,0)),"")'
        ws_exp.Range(f"I{r_b}").Formula = f'=IFERROR(INDEX(\'06_Bill_Register\'!$B$7:$B$5002,MATCH({idx},\'06_Bill_Register\'!$P$7:$P$5002,0)),"")'
        ws_exp.Range(f"J{r_b}").Formula = f'=IFERROR(INDEX(\'06_Bill_Register\'!$K$7:$K$5002,MATCH({idx},\'06_Bill_Register\'!$P$7:$P$5002,0)),"")'
        ws_exp.Range(f"K{r_b}").Formula = f'=IFERROR(INDEX(\'06_Bill_Register\'!$N$7:$N$5002,MATCH({idx},\'06_Bill_Register\'!$P$7:$P$5002,0)),"")'


def create_vehicle_master_sheet(wb) -> None:
    """Create 10_Vehicle_Master with tblVehicles Excel Table seeded from 06_Bill_Register."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "10_Vehicle_Master":
            wb.Worksheets(idx).Delete()
            break

    ws_prod = wb.Worksheets("09_Product_Master")
    ws_veh = wb.Worksheets.Add()
    ws_veh.Name = "10_Vehicle_Master"
    ws_veh.Move(None, wb.Worksheets("09_Product_Master"))
    ws_veh.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = True

    ws_veh.Cells.Font.Name = "Calibri"
    ws_veh.Cells.Font.Size = 10
    ws_veh.Cells.Font.Color = bgr(DEEP_SLATE)

    for col, w in (("A", 22.0), ("B", 13.0), ("C", 32.0), ("D", 26.0), ("E", 20.0), ("F", 18.0)):
        ws_veh.Columns(col).ColumnWidth = w

    ws_veh.Rows(3).RowHeight = 20.0
    ws_veh.Rows(4).RowHeight = 20.0
    ws_veh.Rows(5).RowHeight = 26.0
    ws_veh.Rows(6).RowHeight = 20.0
    ws_veh.Rows(7).RowHeight = 20.0
    ws_veh.Rows(8).RowHeight = 24.0
    ws_veh.Rows(9).RowHeight = 28.0
    ws_veh.Rows(10).RowHeight = 22.0
    ws_veh.Columns("Z").Hidden = True
    ws_veh.Range("Z8").Value = 0

    # Banner (Row 3-4)
    ws_veh.Range("A3:F4").Merge()
    ws_veh.Range("A3").Value = "M/S SARKER BROTHERS FILLING STATION — CUSTOMER VEHICLE REGISTRY"
    ws_veh.Range("A3:F4").VerticalAlignment = -4108
    ws_veh.Range("A3:F4").HorizontalAlignment = -4131
    ws_veh.Range("A3").IndentLevel = 1

    # Row 5: Subtle GitHub Sample CSV Hyperlink Fallback (C5:D5) + Canvas Bar for Download Button (E5:F5)
    ws_veh.Range("A5:F5").Interior.Color = bgr(CANVAS_BG)
    ws_veh.Range("C5:D5").Merge()
    ws_veh.Hyperlinks.Add(
        Anchor=ws_veh.Range("C5"),
        Address="https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Vehicle_Import_Sample.csv",
        TextToDisplay="Sample CSV Link: BuildX_Vehicle_Import_Sample.csv",
    )
    ws_veh.Range("C5").Font.Name = "Calibri"
    ws_veh.Range("C5").Font.Size = 8.5
    ws_veh.Range("C5").Font.Italic = True
    ws_veh.Range("C5").Font.Underline = True
    ws_veh.Range("C5").Font.Color = bgr(SLATE_700)
    ws_veh.Range("C5").HorizontalAlignment = -4152
    ws_veh.Range("C5").VerticalAlignment = -4108

    # Quick Add Strip (Rows 6-8) + Action Toolbar (Row 9)
    ws_veh.Range("A6:F6").Merge()
    ws_veh.Range("A6").Value = "ADD / EDIT VEHICLE (Read-Only Grid Below — Select a row & click 'Edit Selected' or enter new above)"
    ws_veh.Range("A6:F6").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws_veh.Range("A6:F6").Font.Color = bgr(DEEP_SLATE)
    ws_veh.Range("A6:F6").Font.Bold = True
    ws_veh.Range("A6:F6").Font.Size = 9.5
    ws_veh.Range("A6").IndentLevel = 1
    ws_veh.Range("A6:F6").VerticalAlignment = -4108
    ws_veh.Range("A9:F9").Interior.Color = bgr(CANVAS_BG)

    qa_headers = (
        ("A7", "Customer ID"),
        ("B7", "Customer Name"),
        ("C7", "Vehicle / Gari No."),
        ("D7", "Vehicle Type / Note"),
        ("E7", "Status"),
        ("F7", "Action"),
    )
    for addr, txt in qa_headers:
        ws_veh.Range(addr).Value = txt
    ws_veh.Range("A7:F7").HorizontalAlignment = -4108
    ws_veh.Range("A7:F7").VerticalAlignment = -4108

    ws_veh.Range("A8:E8").Interior.Color = bgr(PURE_WHITE)
    ws_veh.Range("F8").Interior.Color = bgr(CANVAS_BG)
    set_grid_borders(ws_veh.Range("A7:F8"), BORDER_SLATE, weight=2)

    ws_veh.Range("A8").NumberFormat = "0"
    ws_veh.Range("A8").HorizontalAlignment = -4108
    val_a8 = ws_veh.Range("A8").Validation
    val_a8.Delete()
    val_a8.Add(Type=3, AlertStyle=2, Operator=1, Formula1="='08_Customer_Master'!$A$11:$A$502")
    val_a8.IgnoreBlank = True
    val_a8.InCellDropdown = True
    val_a8.ShowError = False

    ws_veh.Range("B8").Formula = '=IF(A8="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(A8,\'08_Customer_Master\'!$A$11:$A$502,0)),"Not Found"))'
    ws_veh.Range("B8").HorizontalAlignment = -4131
    ws_veh.Range("C8:D8").NumberFormat = "@"
    ws_veh.Range("C8:D8").HorizontalAlignment = -4131
    ws_veh.Range("E8").Value = "Active"
    ws_veh.Range("E8").HorizontalAlignment = -4108
    val_e8 = ws_veh.Range("E8").Validation
    val_e8.Delete()
    val_e8.Add(Type=3, AlertStyle=1, Operator=1, Formula1="Active,Inactive")
    val_e8.IgnoreBlank = True
    val_e8.InCellDropdown = True

    # Table Header Row 10
    tbl_headers = ("Vehicle Key", "Customer ID", "Customer Name", "Vehicle / Gari No.", "Vehicle Type / Note", "Status")
    for idx, htxt in enumerate(tbl_headers, start=1):
        c = ws_veh.Cells(10, idx)
        c.Value = htxt
        c.Font.Size = 9.5
        c.Font.Bold = True
        c.HorizontalAlignment = -4108 if idx in (2, 6) else -4131
        c.VerticalAlignment = -4108

    # Pre-seed unique (Customer ID, Vehicle No) pairs from 06_Bill_Register
    ws_reg = wb.Worksheets("06_Bill_Register")
    last_reg = ws_reg.Cells(ws_reg.Rows.Count, "A").End(-4162).Row
    reg_vals = ws_reg.Range(f"D7:F{max(7, last_reg)}").Value
    if reg_vals is not None and not isinstance(reg_vals, tuple):
        reg_vals = ((reg_vals,),)

    seen_pairs: set[tuple[str, str]] = set()
    seeded_rows: list[tuple[int | str, str]] = []
    if reg_vals:
        for row_tup in reg_vals:
            if not isinstance(row_tup, tuple) or len(row_tup) < 3:
                continue
            cid, _, veh = row_tup[0], row_tup[1], row_tup[2]
            if cid is None or veh is None:
                continue
            cid_s = str(int(cid)) if isinstance(cid, float) and cid.is_integer() else str(cid).strip()
            veh_s = str(veh).strip()
            if not cid_s or not veh_s:
                continue
            key = (cid_s, veh_s.upper())
            if key not in seen_pairs:
                seen_pairs.add(key)
                cid_val: int | str = int(cid_s) if cid_s.isdigit() else cid_s
                seeded_rows.append((cid_val, veh_s))

    for offset, (cid_val, veh_s) in enumerate(seeded_rows):
        r_num = 11 + offset
        ws_veh.Rows(r_num).RowHeight = 20.0
        ws_veh.Cells(r_num, 1).Formula = f'=IF(OR(B{r_num}="",D{r_num}=""),"",B{r_num}&"|"&UPPER(TRIM(D{r_num})))'
        ws_veh.Cells(r_num, 2).NumberFormat = "0"
        ws_veh.Cells(r_num, 2).Value = cid_val
        ws_veh.Cells(r_num, 2).HorizontalAlignment = -4108
        ws_veh.Cells(r_num, 3).Formula = f'=IF(B{r_num}="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(B{r_num},\'08_Customer_Master\'!$A$11:$A$502,0)),"Unknown"))'
        ws_veh.Cells(r_num, 4).NumberFormat = "@"
        ws_veh.Cells(r_num, 4).Value = veh_s
        ws_veh.Cells(r_num, 5).Value = ""
        ws_veh.Cells(r_num, 6).Value = "Active"
        ws_veh.Cells(r_num, 6).HorizontalAlignment = -4108

    last_tbl_row = max(11, 10 + len(seeded_rows))
    tbl_obj = ws_veh.ListObjects.Add(1, ws_veh.Range(f"A10:F{last_tbl_row}"), None, 1)
    tbl_obj.Name = "tblVehicles"
    try:
        tbl_obj.TableStyle = "TableStyleLight1"
    except Exception:
        pass
    tbl_obj.Range.Font.Name = "Calibri"


def expand_customer_master_tax_columns(wb) -> None:
    """Append Default VAT % (H), Default IT % (I), Opening B/F (J), B/F Date (K), TIN (L), BIN (M) to 08_Customer_Master."""
    ws = wb.Worksheets("08_Customer_Master")
    tbl = ws.ListObjects("tblCustomers")

    existing_cols = [tbl.ListColumns(i).Name for i in range(1, tbl.ListColumns.Count + 1)]
    for col_name in ("Default VAT %", "Default IT %", "Opening B/F", "B/F Date", "TIN", "BIN"):
        if col_name not in existing_cols:
            c = tbl.ListColumns.Add()
            c.Name = col_name

    ws.Columns("H").ColumnWidth = 13.0
    ws.Columns("I").ColumnWidth = 13.0
    ws.Columns("J").ColumnWidth = 15.0
    ws.Columns("K").ColumnWidth = 13.5
    ws.Columns("L").ColumnWidth = 17.0
    ws.Columns("M").ColumnWidth = 17.5

    # Initialize tax & B/F defaults (0.0% VAT/IT for all; 5%/1% for Customer 1001; Opening B/F = 0.00; blank TIN/BIN)
    if tbl.DataBodyRange is not None:
        n_rows = tbl.DataBodyRange.Rows.Count
        tax_rng = ws.Range(f"H11:I{10 + n_rows}")
        tax_rng.Value = 0.0
        tax_rng.NumberFormat = "0.0%"
        tax_rng.HorizontalAlignment = -4152

        bf_rng = ws.Range(f"J11:J{10 + n_rows}")
        bf_rng.Value = 0.0
        bf_rng.NumberFormat = "#,##0.00"
        bf_rng.HorizontalAlignment = -4152

        bfd_rng = ws.Range(f"K11:K{10 + n_rows}")
        bfd_rng.ClearContents()
        bfd_rng.NumberFormat = "dd-mmm-yyyy"
        bfd_rng.HorizontalAlignment = -4108

        tb_rng = ws.Range(f"L11:M{10 + n_rows}")
        tb_rng.ClearContents()
        tb_rng.NumberFormat = "@"
        tb_rng.HorizontalAlignment = -4131

        cust_ids = ws.Range(f"A11:A{10 + n_rows}").Value
        if not isinstance(cust_ids, tuple):
            cust_ids = ((cust_ids,),)
        for idx, row_t in enumerate(cust_ids, start=11):
            val = row_t[0] if isinstance(row_t, tuple) else row_t
            if val is not None and str(val).split(".")[0].strip() == "1001":
                ws.Range(f"H{idx}").Value = 0.05
                ws.Range(f"I{idx}").Value = 0.01

    # Row 5: Subtle GitHub Sample CSV Hyperlink Fallback (H5:K5) + Canvas Bar for Download Button (L5:M5)
    ws.Rows(5).RowHeight = 26.0
    ws.Range("A5:M5").Interior.Color = bgr(CANVAS_BG)
    ws.Range("H5:K5").Merge()
    ws.Hyperlinks.Add(
        Anchor=ws.Range("H5"),
        Address="https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Customer_Import_Sample.csv",
        TextToDisplay="Sample CSV Link: BuildX_Customer_Import_Sample.csv",
    )
    ws.Range("H5").Font.Name = "Calibri"
    ws.Range("H5").Font.Size = 8.5
    ws.Range("H5").Font.Italic = True
    ws.Range("H5").Font.Underline = True
    ws.Range("H5").Font.Color = bgr(SLATE_700)
    ws.Range("H5").HorizontalAlignment = -4152
    ws.Range("H5").VerticalAlignment = -4108

    # Update Banner (A3:M4) and Quick Add Strip (Rows 6:8)
    ws.Range("A3:M4").UnMerge()
    ws.Range("A3:M4").Merge()
    ws.Range("A6:M6").UnMerge()
    ws.Range("A6:M6").Merge()

    ws.Range("G7").Value = "Auto Billed"
    ws.Range("H7").Value = "Default VAT %"
    ws.Range("I7").Value = "Default IT %"
    ws.Range("J7").Value = "Opening B/F"
    ws.Range("K7").Value = "B/F Date"
    ws.Range("L7").Value = "Action"
    ws.Range("M7").Value = "Bulk Import"
    ws.Range("G7:M7").HorizontalAlignment = -4108
    ws.Range("G7:M7").VerticalAlignment = -4108

    ws.Range("G8").ClearContents()
    ws.Range("G8").Interior.Color = bgr(CANVAS_BG)
    ws.Range("H8").Value = 0.0
    ws.Range("I8").Value = 0.0
    ws.Range("H8:I8").NumberFormat = "0.0%"
    ws.Range("H8:I8").HorizontalAlignment = -4152
    ws.Range("J8").Value = 0.0
    ws.Range("J8").NumberFormat = "#,##0.00"
    ws.Range("J8").HorizontalAlignment = -4152
    ws.Range("K8").ClearContents()
    ws.Range("K8").NumberFormat = "dd-mmm-yyyy"
    ws.Range("K8").HorizontalAlignment = -4108
    ws.Range("L8:M8").Interior.Color = bgr(CANVAS_BG)


def create_payment_register_sheet(wb) -> None:
    """Create 11_Payment_Register with tblPayments Excel Table for Cash/Cheque/Bank Transfer receipts."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "11_Payment_Register":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "11_Payment_Register"
    ws.Move(None, wb.Worksheets("10_Vehicle_Master"))
    ws.Activate()

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:P60").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 16.0, "B": 13.5, "C": 12.0, "D": 28.0, "E": 14.0,
        "F": 18.0, "G": 20.0, "H": 24.0, "I": 16.0, "J": 15.0, "K": 14.0,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    ws.Rows(3).RowHeight = 20.0
    ws.Rows(4).RowHeight = 20.0
    ws.Rows(5).RowHeight = 28.0
    ws.Rows(6).RowHeight = 22.0
    ws.Rows(7).RowHeight = 20.0

    ws.Range("A3:K4").Merge()
    ws.Range("A3").Value = "CUSTOMER PAYMENT REGISTER — CASH, CHEQUE & IT DEDUCTION"
    ws.Range("A3:K4").VerticalAlignment = -4108
    ws.Range("A3:K4").HorizontalAlignment = -4131
    ws.Range("A3").IndentLevel = 1

    ws.Range("C5:K5").Merge()
    ws.Range("C5").Value = "Click '+ Receive Payment' to record Cash, Cheque, Bank Transfer & IT Deduction (automatically updates Customer Ledger & Due Report)."
    ws.Range("C5").Font.Size = 9.0
    ws.Range("C5").Font.Color = bgr(SLATE_700)
    ws.Range("C5").VerticalAlignment = -4108

    headers = (
        "Receipt No", "Payment Date", "Customer ID", "Customer Name", "Payment Mode",
        "Cheque / Ref No", "Bank Name", "Description / Remarks", "Amount Received", "Entered By", "IT Deduction",
    )
    for col_idx, htxt in enumerate(headers, start=1):
        c = ws.Cells(6, col_idx)
        c.Value = htxt
        c.Font.Size = 9.5
        c.Font.Bold = True
        c.HorizontalAlignment = -4152 if col_idx in (9, 11) else (-4108 if col_idx in (2, 3, 5) else -4131)
        c.VerticalAlignment = -4108

    # Seed row 7 empty placeholder so tblPayments initializes cleanly with proper formats
    ws.Range("B7").NumberFormat = "dd-mmm-yyyy"
    ws.Range("C7").NumberFormat = "0"
    ws.Range("D7").Formula = '=IF(C7="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(C7,\'08_Customer_Master\'!$A$11:$A$502,0)),"Unknown"))'
    ws.Range("F7").NumberFormat = "@"
    ws.Range("I7").NumberFormat = "#,##0.00"
    ws.Range("I7").HorizontalAlignment = -4152
    ws.Range("K7").NumberFormat = "#,##0.00"
    ws.Range("K7").HorizontalAlignment = -4152

    tbl = ws.ListObjects.Add(1, ws.Range("A6:K7"), None, 1)
    tbl.Name = "tblPayments"
    try:
        tbl.TableStyle = "TableStyleLight1"
    except Exception:
        pass
    tbl.Range.Font.Name = "Calibri"


def create_customer_ledger_sheet(wb) -> None:
    """Create 12_Customer_Ledger with monochrome printable A4 Portrait statement (A3:I45+)."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "12_Customer_Ledger":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "12_Customer_Ledger"
    ws.Move(None, wb.Worksheets("11_Payment_Register"))
    ws.Activate()

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 9.5
    ws.Cells.Font.Color = bgr(PURE_BLACK)
    ws.Range("A3:I60").Interior.Color = bgr(PURE_WHITE)
    ws.Range("J3:P60").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 12.5, "B": 16.0, "C": 10.5, "D": 18.0,
        "E": 15.0, "F": 15.0, "G": 14.0, "H": 14.0, "I": 15.5,
        "J": 2.5, "K": 14.0, "L": 14.0,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    ws.Rows(3).RowHeight = 25.0
    ws.Rows(4).RowHeight = 19.0
    ws.Rows(5).RowHeight = 20.0
    ws.Rows(6).RowHeight = 22.0
    ws.Rows(7).RowHeight = 22.0
    ws.Rows(8).RowHeight = 6.0
    ws.Rows(9).RowHeight = 16.0
    ws.Rows(10).RowHeight = 22.0
    ws.Rows(11).RowHeight = 24.0

    # Strict 4-Tier Corporate Print Header synced to Active Owner Account (Rows 3-6)
    ws.Range("A3:I3").Merge()
    ws.Range("A3").Formula = "=IFERROR(INDEX(Settings!$C$43:$C$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C6)"
    ws.Range("A3:I3").Font.Size = 16
    ws.Range("A3:I3").Font.Bold = True
    ws.Range("A3:I3").Font.Color = bgr(PURE_BLACK)
    ws.Range("A3:I3").WrapText = True
    ws.Range("A3:I3").HorizontalAlignment = -4108
    ws.Range("A3:I3").VerticalAlignment = -4108

    ws.Rows(4).RowHeight = 28.0
    ws.Rows(5).RowHeight = 28.0
    ws.Range("A4:I4").Merge()
    ws.Range("A4").Formula = '=IF(TRIM(Settings!C18)<>"",Settings!C18&CHAR(10),"")&IFERROR(INDEX(Settings!$D$43:$D$50,MATCH(\'03_Credit_Memo\'!$O$37,Settings!$B$43:$B$50,0)),Settings!C7)'
    ws.Range("A4:I4").Font.Size = 9.5
    ws.Range("A4:I4").Font.Bold = False
    ws.Range("A4:I4").Font.Color = bgr("#334155")
    ws.Range("A4:I4").WrapText = True
    ws.Range("A4:I4").HorizontalAlignment = -4108
    ws.Range("A4:I4").VerticalAlignment = -4108

    ws.Range("A5:I5").Merge()
    ws.Range("A5").Formula = '=IFERROR(INDEX(Settings!$E$43:$E$50,MATCH(\'03_Credit_Memo\'!$O$37,Settings!$B$43:$B$50,0)),Settings!C8&"  |  "&Settings!C9&CHAR(10)&"TIN: "&Settings!C10&"  •  BIN: "&Settings!C11&IF(TRIM(Settings!C19)<>"","  •  Trade License: "&Settings!C19,""))'
    ws.Range("A5:I5").Font.Size = 9.0
    ws.Range("A5:I5").Font.Color = bgr("#475569")
    ws.Range("A5:I5").WrapText = True
    ws.Range("A5:I5").HorizontalAlignment = -4108
    ws.Range("A5:I5").VerticalAlignment = -4108

    ws.Range("A6:I6").Merge()
    ws.Range("A6").Value = "CUSTOMER LEDGER"
    ws.Range("A6:I6").Font.Size = 13.0
    ws.Range("A6:I6").Font.Bold = True
    ws.Range("A6:I6").Font.Color = bgr(PURE_BLACK)
    ws.Range("A6:I6").WrapText = True
    ws.Range("A6:I6").HorizontalAlignment = -4108
    ws.Range("A6:I6").VerticalAlignment = -4108
    b_hdr = ws.Range("A6:I6").Borders(9)
    b_hdr.LineStyle = 1
    b_hdr.Weight = -4138
    b_hdr.Color = bgr(PURE_BLACK)

    # Row 7: Filter Inputs (B7 Cust ID, D7:F7 Name formula, H7 From, I7 To)
    ws.Range("A7").Value = "Cust ID:"
    ws.Range("A7").Font.Size = 9
    ws.Range("A7").Font.Bold = True
    ws.Range("A7").Font.Color = bgr(PRINT_GRAY_600)
    ws.Range("A7").HorizontalAlignment = -4152

    ws.Range("B7").NumberFormat = "0"
    ws.Range("B7").Value = 1001
    ws.Range("B7").Font.Size = 10
    ws.Range("B7").Font.Bold = True
    ws.Range("B7").HorizontalAlignment = -4108
    val_b7 = ws.Range("B7").Validation
    val_b7.Delete()
    val_b7.Add(Type=3, AlertStyle=2, Operator=1, Formula1="='08_Customer_Master'!$A$11:$A$502")
    val_b7.IgnoreBlank = True
    val_b7.InCellDropdown = True
    val_b7.ShowError = False

    ws.Range("C7").Value = "Customer:"
    ws.Range("C7").Font.Size = 9
    ws.Range("C7").Font.Bold = True
    ws.Range("C7").Font.Color = bgr(PRINT_GRAY_600)
    ws.Range("C7").HorizontalAlignment = -4152

    ws.Range("D7:F7").Merge()
    ws.Range("D7").Formula = '=IF(B7="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(B7,\'08_Customer_Master\'!$A$11:$A$502,0)),"Not Found"))'
    ws.Range("D7:F7").Font.Size = 10
    ws.Range("D7:F7").Font.Bold = True
    ws.Range("D7:F7").HorizontalAlignment = -4131

    ws.Range("G7").Value = "From / To:"
    ws.Range("G7").Font.Size = 8.5
    ws.Range("G7").Font.Bold = True
    ws.Range("G7").Font.Color = bgr(PRINT_GRAY_600)
    ws.Range("G7").HorizontalAlignment = -4152

    ws.Range("H7:I7").NumberFormat = "dd-mmm-yyyy"
    ws.Range("H7:I7").HorizontalAlignment = -4108
    ws.Range("H7:I7").Font.Size = 9
    ws.Range("A7:I7").VerticalAlignment = -4108
    b_r7 = ws.Range("A7:I7").Borders(9)
    b_r7.LineStyle = 1
    b_r7.Weight = 2
    b_r7.Color = bgr(PRINT_BORDER_200)

    # Row 9-10: Clean Monochrome KPI Summary Strip
    kpi_blocks = (
        ("A9:B9", "A10:B10", "OPENING B/F", "#,##0.00"),
        ("C9:D9", "C10:D10", "TOTAL BILLED (DEBIT)", "#,##0.00"),
        ("E9:G9", "E10:G10", "TOTAL PAID & IT (CREDIT)", "#,##0.00"),
        ("H9:I9", "H10:I10", "PRESENT DUE BALANCE", "#,##0.00"),
    )
    for lbl_a, val_a, title_t, nfmt in kpi_blocks:
        ws.Range(lbl_a).Merge()
        ws.Range(lbl_a.split(":")[0]).Value = title_t
        ws.Range(lbl_a).Font.Size = 8
        ws.Range(lbl_a).Font.Bold = True
        ws.Range(lbl_a).Font.Color = bgr(PRINT_GRAY_600)
        ws.Range(lbl_a).HorizontalAlignment = -4108

        ws.Range(val_a).Merge()
        top_c = ws.Range(val_a.split(":")[0])
        top_c.Value = 0.0
        top_c.NumberFormat = nfmt
        ws.Range(val_a).Font.Size = 11.5
        ws.Range(val_a).Font.Bold = True
        ws.Range(val_a).Font.Color = bgr(PURE_BLACK)
        ws.Range(val_a).HorizontalAlignment = -4108
        set_outer_border(ws.Range(f"{lbl_a.split(':')[0]}:{val_a.split(':')[1]}"), PRINT_BORDER_300, weight=2)

    # Row 11: Table Headers
    ws.Range("E11:F11").Merge()
    hdrs = (
        ("A11", "DATE", -4108),
        ("B11", "REF / MEMO NO.", -4131),
        ("C11", "TYPE", -4108),
        ("D11", "VEHICLE / CHEQUE", -4131),
        ("E11", "DESCRIPTION / MONTH", -4131),
        ("G11", "DEBIT (BILL)", -4152),
        ("H11", "CREDIT (PAID)", -4152),
        ("I11", "BALANCE", -4152),
    )
    for addr, txt, ha in hdrs:
        c = ws.Range(addr)
        c.Value = txt
        c.Font.Size = 11.0
        c.Font.Bold = True
        c.HorizontalAlignment = ha
        c.VerticalAlignment = -4108
    for edge, wt in ((8, -4138), (9, -4138)):
        b = ws.Range("A11:I11").Borders(edge)
        b.LineStyle = 1
        b.Weight = wt
        b.Color = bgr(PURE_BLACK)

    # Non-print Action Panel Header (K3:L4)
    ws.Range("K3:L4").Merge()
    ws.Range("K3").Value = "LEDGER ACTIONS"
    ws.Range("K3").Font.Size = 10
    ws.Range("K3").Font.Bold = True
    ws.Range("K3").Font.Color = bgr(DEEP_SLATE)
    ws.Range("K3").HorizontalAlignment = -4108
    ws.Range("K3").VerticalAlignment = -4108
    ws.Range("K3:L4").Interior.Color = bgr(PEARL_SLATE)
    b_p = ws.Range("K4:L4").Borders(9)
    b_p.LineStyle = 1
    b_p.Weight = -4138
    b_p.Color = bgr(BUILDX_ORANGE)


def create_due_report_sheet(wb) -> None:
    """Create 13_Due_Report with KPI summary, filter/sort buttons, and click-to-ledger grid."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "13_Due_Report":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "13_Due_Report"
    ws.Move(None, wb.Worksheets("12_Customer_Ledger"))
    ws.Activate()

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 9.5
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:P60").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 6.5, "B": 10.5, "C": 27.0, "D": 14.0, "E": 14.5,
        "F": 13.5, "G": 14.5, "H": 18.5, "I": 14.5, "J": 10.5, "K": 13.5,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    ws.Rows(3).RowHeight = 25.0
    ws.Rows(4).RowHeight = 19.0
    ws.Rows(5).RowHeight = 20.0
    ws.Rows(6).RowHeight = 22.0
    ws.Rows(7).RowHeight = 16.0
    ws.Rows(8).RowHeight = 23.0
    ws.Rows(9).RowHeight = 28.0
    ws.Rows(10).RowHeight = 24.0
    ws.Rows(11).RowHeight = 28.0

    # Strict 4-Tier Corporate Print Header across printable width A3:J6 (synced to Active Owner Account)
    ws.Range("A3:J6").Interior.Color = bgr(PURE_WHITE)
    ws.Range("A3:J3").Merge()
    ws.Range("A3").Formula = "=IFERROR(INDEX(Settings!$C$43:$C$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C6)"
    ws.Range("A3:J3").Font.Size = 16
    ws.Range("A3:J3").Font.Bold = True
    ws.Range("A3:J3").Font.Color = bgr(PURE_BLACK)
    ws.Range("A3:J3").WrapText = True
    ws.Range("A3:J3").HorizontalAlignment = -4108
    ws.Range("A3:J3").VerticalAlignment = -4108

    ws.Rows(4).RowHeight = 28.0
    ws.Rows(5).RowHeight = 28.0
    ws.Range("A4:J4").Merge()
    ws.Range("A4").Formula = '=IF(TRIM(Settings!C18)<>"",Settings!C18&CHAR(10),"")&IFERROR(INDEX(Settings!$D$43:$D$50,MATCH(\'03_Credit_Memo\'!$O$37,Settings!$B$43:$B$50,0)),Settings!C7)'
    ws.Range("A4:J4").Font.Size = 9.5
    ws.Range("A4:J4").Font.Bold = False
    ws.Range("A4:J4").Font.Color = bgr("#334155")
    ws.Range("A4:J4").WrapText = True
    ws.Range("A4:J4").HorizontalAlignment = -4108
    ws.Range("A4:J4").VerticalAlignment = -4108

    ws.Range("A5:J5").Merge()
    ws.Range("A5").Formula = '=IFERROR(INDEX(Settings!$E$43:$E$50,MATCH(\'03_Credit_Memo\'!$O$37,Settings!$B$43:$B$50,0)),Settings!C8&"  |  "&Settings!C9&CHAR(10)&"TIN: "&Settings!C10&"  •  BIN: "&Settings!C11&IF(TRIM(Settings!C19)<>"","  •  Trade License: "&Settings!C19,""))'
    ws.Range("A5:J5").Font.Size = 9.0
    ws.Range("A5:J5").Font.Color = bgr("#475569")
    ws.Range("A5:J5").WrapText = True
    ws.Range("A5:J5").HorizontalAlignment = -4108
    ws.Range("A5:J5").VerticalAlignment = -4108

    ws.Range("A6:J6").Merge()
    ws.Range("A6").Value = "DUE REPORT"
    ws.Range("A6:J6").Font.Size = 13.0
    ws.Range("A6:J6").Font.Bold = True
    ws.Range("A6:J6").Font.Color = bgr(PURE_BLACK)
    ws.Range("A6:J6").WrapText = True
    ws.Range("A6:J6").HorizontalAlignment = -4108
    ws.Range("A6:J6").VerticalAlignment = -4108
    b_due_hdr = ws.Range("A6:J6").Borders(9)
    b_due_hdr.LineStyle = 1
    b_due_hdr.Weight = -4138
    b_due_hdr.Color = bgr(PURE_BLACK)

    # Row 7-8: 5 Summary KPI Cards across A:K
    due_kpis = (
        ("A7:B7", "A8:B8", "CUSTOMERS WITH DUE", "0", BUILDX_ORANGE),
        ("C7:D7", "C8:D8", "TOTAL B/F", "#,##0.00", SLATE_700),
        ("E7:F7", "E8:F8", "RECEIVED & IT DED", "#,##0.00", EMERALD_TEXT),
        ("G7:H7", "G8:H8", "BILL AMT (MONTH)", "#,##0.00", SOFT_BLUE),
        ("I7:K7", "I8:K8", "TOTAL PRESENT DUE", "#,##0.00", CRIMSON_TEXT),
    )
    for l_addr, v_addr, lbl_t, nfmt, top_c in due_kpis:
        card = ws.Range(f"{l_addr.split(':')[0]}:{v_addr.split(':')[1]}")
        card.Interior.Color = bgr(PURE_WHITE)
        set_neumorphic_card_borders(card)
        tb = card.Borders(8)
        tb.LineStyle = 1
        tb.Weight = 4
        tb.Color = bgr(top_c)

        ws.Range(l_addr).Merge()
        lc = ws.Range(l_addr.split(":")[0])
        lc.Value = lbl_t
        lc.Font.Size = 8
        lc.Font.Bold = True
        lc.Font.Color = bgr(MUTED_SLATE)
        lc.HorizontalAlignment = -4108

        ws.Range(v_addr).Merge()
        vc = ws.Range(v_addr.split(":")[0])
        vc.Value = 0
        vc.NumberFormat = nfmt
        vc.Font.Size = 12
        vc.Font.Bold = True
        vc.Font.Color = bgr(DEEP_SLATE)
        vc.HorizontalAlignment = -4108

    # Row 10: Running Month / Year Selector
    now_dt = datetime.today()
    ws.Range("A10").Value = "Year:"
    ws.Range("A10").Font.Size = 9.0
    ws.Range("A10").Font.Bold = True
    ws.Range("A10").Font.Color = bgr(SLATE_700)
    ws.Range("A10").HorizontalAlignment = -4152
    ws.Range("A10").VerticalAlignment = -4108

    ws.Range("B10").NumberFormat = "0"
    ws.Range("B10").Value = now_dt.year
    ws.Range("B10").Font.Size = 9.5
    ws.Range("B10").Font.Bold = True
    ws.Range("B10").HorizontalAlignment = -4108
    ws.Range("B10").VerticalAlignment = -4108
    val_y = ws.Range("B10").Validation
    val_y.Delete()
    val_y.Add(Type=3, AlertStyle=1, Operator=1, Formula1=",".join(str(y) for y in range(2025, 2046)))

    ws.Range("C10").Value = "Running Month:"
    ws.Range("C10").Font.Size = 9.0
    ws.Range("C10").Font.Bold = True
    ws.Range("C10").Font.Color = bgr(SLATE_700)
    ws.Range("C10").HorizontalAlignment = -4152
    ws.Range("C10").VerticalAlignment = -4108

    ws.Range("D10").NumberFormat = "@"
    ws.Range("D10").Value = now_dt.strftime("%B")
    ws.Range("D10").Font.Size = 9.5
    ws.Range("D10").Font.Bold = True
    ws.Range("D10").HorizontalAlignment = -4108
    ws.Range("D10").VerticalAlignment = -4108
    val_m = ws.Range("D10").Validation
    val_m.Delete()
    val_m.Add(
        Type=3, AlertStyle=1, Operator=1,
        Formula1="January,February,March,April,May,June,July,August,September,October,November,December",
    )

    ws.Range("E10:K10").Merge()
    ws.Range("E10").Formula = '="Active Period: "&D10&" "&B10&"  •  B/F = Balance Before 01-"&LEFT(D10,3)&"-"&B10&"  •  Click Customer Name or Open Ledger >"'
    ws.Range("E10").Font.Size = 8.5
    ws.Range("E10").Font.Italic = True
    ws.Range("E10").Font.Color = bgr(SLATE_700)
    ws.Range("E10").HorizontalAlignment = -4131
    ws.Range("E10").VerticalAlignment = -4108
    ws.Range("E10").IndentLevel = 1

    # Row 11: Table Headers (11 Columns A:K)
    headers = (
        ("A11", "SL", -4108),
        ("B11", "Cust ID", -4108),
        ("C11", "Customer Name", -4131),
        ("D11", "B/F", -4152),
        ("E11", "Received Amount", -4152),
        ("F11", "IT Deduction", -4152),
        ("G11", "Remaining Due", -4152),
        ("H11", "Bill Amount (Running Month)", -4152),
        ("I11", "Total Due", -4152),
        ("J11", "Status", -4108),
        ("K11", "Action", -4108),
    )
    for addr, txt, ha in headers:
        c = ws.Range(addr)
        c.Value = txt
        c.Font.Size = 8.8
        c.Font.Bold = True
        c.HorizontalAlignment = ha
        c.VerticalAlignment = -4108
        c.WrapText = True
    ws.Range("A11:K11").Interior.Color = bgr(COOL_SLATE)
    ws.Range("A11:K11").Font.Color = bgr(DEEP_SLATE)
    set_grid_borders(ws.Range("A11:K11"), BORDER_SLATE, weight=2)
    set_grid_borders(ws.Range("A12:K40"), BORDER_HAIRLINE, weight=2)


def create_settings_sheet(wb) -> None:
    """Create Settings sheet (Company Profile C6:C17 + Dual-Logo preview cards H5:N15)."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "Settings":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "Settings"
    ws.Move(None, wb.Worksheets("09_Product_Master"))
    ws.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:P54").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 2.5, "B": 24.5, "C": 18.0, "D": 18.0, "E": 16.0, "F": 16.0,
        "G": 14.0,
        "H": 14.0, "I": 12.0, "J": 14.0,
        "K": 2.5,
        "L": 12.0, "M": 12.0, "N": 12.0,
        "O": 2.5, "P": 2.5,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    ws.Rows(3).RowHeight = 20.0
    ws.Rows(4).RowHeight = 20.0
    ws.Rows(5).RowHeight = 22.0
    for r in range(6, 17):
        ws.Rows(r).RowHeight = 21.0
    ws.Rows(17).RowHeight = 36.0
    ws.Rows(18).RowHeight = 21.0
    ws.Rows(19).RowHeight = 21.0

    # Banner A3:N4
    ws.Range("A3:N4").Merge()
    ws.Range("A3").Value = f"M/S SARKER BROTHERS FILLING STATION — {SOFTWARE_NAME.upper()} ({SOFTWARE_TAGLINE})"
    ws.Range("A3:N4").VerticalAlignment = -4108
    ws.Range("A3:N4").HorizontalAlignment = -4131
    ws.Range("A3").IndentLevel = 1

    # Section A: Business Setup & Company Profile Card (B5:F19)
    card_a = ws.Range("B5:F19")
    card_a.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(card_a)
    top_bar_a = card_a.Borders(8)
    top_bar_a.LineStyle = 1
    top_bar_a.Weight = 4
    top_bar_a.Color = bgr(BUILDX_ORANGE)

    ws.Range("B5:F5").Merge()
    ws.Range("B5").Value = "BUSINESS SETUP & CENTRALIZED HEADER SETTINGS"
    ws.Range("B5").Font.Size = 10
    ws.Range("B5").Font.Bold = True
    ws.Range("B5").Font.Color = bgr(DEEP_SLATE)
    ws.Range("B5").IndentLevel = 1
    ws.Range("B5").VerticalAlignment = -4108
    ws.Range("B5:F5").Interior.Color = bgr(COOL_SLATE)

    profile_fields = [
        (6, "Business Name", "M/S. SARKER BROTHERS FILLING STATION", False),
        (7, "Address", "Kalikapur, Chowrasta, Patuakhali Sadar - 8600", False),
        (8, "Mobile", "01733027630", True),
        (9, "Email", "sbfellingstation@gmail.com", False),
        (10, "TIN", "217335746921", True),
        (11, "BIN", "005683741-0806", True),
        (12, "Issued By / From", "Manager, M/S Sarker Brothers Filling Station", False),
        (13, "Bank Account Name", "M/S Sarker Brothers Filling Station", False),
        (14, "Bank Account No.", "0200001336920", True),
        (15, "Bank & Branch", "Agrani Bank Ltd., Nutan Bazar Branch, Patuakhali", False),
        (16, "Routing No.", "010781001", True),
        (
            17,
            "Bill Footer Note",
            "Note: In case of any discrepancy related to this bill, please inform the authorities within 15 days of submission. The authorities will not be responsible for claims raised thereafter.",
            False,
        ),
        (18, "Dealer Line", "Authorised Dealer: Jamuna Oil Company Ltd.", False),
        (19, "TRADE LICENSE No.", "", True),
    ]
    for r_num, lbl, val, is_text_code in profile_fields:
        lbl_cell = ws.Range(f"B{r_num}")
        lbl_cell.Value = lbl
        lbl_cell.Font.Size = 9
        lbl_cell.Font.Bold = True
        lbl_cell.Font.Color = bgr(SLATE_700)
        lbl_cell.Interior.Color = bgr(PEARL_SLATE)
        lbl_cell.IndentLevel = 1
        lbl_cell.VerticalAlignment = -4108
        set_grid_borders(lbl_cell, BORDER_SLATE, weight=2)

        val_rng = ws.Range(f"C{r_num}:F{r_num}")
        val_rng.Merge()
        if is_text_code:
            ws.Range(f"C{r_num}").NumberFormat = "@"
        ws.Range(f"C{r_num}").Value = val
        val_rng.Font.Size = 9.5 if r_num == 17 else 10
        val_rng.Font.Bold = (r_num == 6)
        val_rng.Font.Color = bgr(DEEP_SLATE)
        val_rng.Interior.Color = bgr(PURE_WHITE)
        val_rng.HorizontalAlignment = -4131
        val_rng.VerticalAlignment = -4108
        val_rng.WrapText = (r_num == 17)
        set_grid_borders(val_rng, BORDER_SLATE, weight=2)

    # Section B: Dual Header Logo Manager (H5:N15)
    logo_cards = [
        ("H", "J", "LEFT LOGO (Owner / Station)"),
        ("L", "N", "RIGHT LOGO (Main Company)"),
    ]
    for c1, c2, title_txt in logo_cards:
        card_l = ws.Range(f"{c1}5:{c2}14")
        card_l.Interior.Color = bgr(PURE_WHITE)
        set_neumorphic_card_borders(card_l)
        tb = card_l.Borders(8)
        tb.LineStyle = 1
        tb.Weight = 4
        tb.Color = bgr(BUILDX_ORANGE)

        hdr = ws.Range(f"{c1}5:{c2}5")
        hdr.Merge()
        ws.Range(f"{c1}5").Value = title_txt
        hdr.Font.Size = 9.5
        hdr.Font.Bold = True
        hdr.Font.Color = bgr(DEEP_SLATE)
        hdr.HorizontalAlignment = -4108
        hdr.VerticalAlignment = -4108
        hdr.Interior.Color = bgr(COOL_SLATE)

        box = ws.Range(f"{c1}6:{c2}12")
        box.Merge()
        box.Interior.Color = bgr(PURE_WHITE)
        set_outer_border(box, BORDER_SLATE, weight=2)

        btn_row = ws.Range(f"{c1}14:{c2}14")
        btn_row.Interior.Color = bgr(PEARL_SLATE)

    ws.Range("H15:N15").Merge()
    ws.Range("H15").Value = "Tip: Uploaded PNG/JPG logos embed permanently inside this .xlsm file and auto-sync to Credit Memo & Topsheet."
    ws.Range("H15").Font.Size = 8.5
    ws.Range("H15").Font.Italic = True
    ws.Range("H15").Font.Color = bgr(MUTED_SLATE)
    ws.Range("H15").HorizontalAlignment = -4131

    ws.Rows(20).RowHeight = 22.0
    for r in range(21, 26):
        ws.Rows(r).RowHeight = 22.0
    ws.Rows(26).RowHeight = 22.0
    ws.Rows(27).RowHeight = 23.0
    ws.Rows(28).RowHeight = 22.0

    # Section C: Version Control & Backup Metadata Card (B20:F28)
    ver_card = ws.Range("B20:F28")
    ver_card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(ver_card)
    v_top = ver_card.Borders(8)
    v_top.LineStyle = 1
    v_top.Weight = 4
    v_top.Color = bgr(BUILDX_ORANGE)

    ws.Range("B20:F20").Merge()
    ws.Range("B20").Value = f"{SOFTWARE_NAME.upper()} — VERSION & BACKUP SETTINGS"
    ws.Range("B20").Font.Size = 9.5
    ws.Range("B20").Font.Bold = True
    ws.Range("B20").Font.Color = bgr(DEEP_SLATE)
    ws.Range("B20").IndentLevel = 1
    ws.Range("B20").VerticalAlignment = -4108
    ws.Range("B20:F20").Interior.Color = bgr(COOL_SLATE)

    ver_fields = [
        (21, "App Version", APP_VERSION, True, BUILDX_ORANGE),
        (22, "Release Date", RELEASE_DATE, True, DEEP_SLATE),
        (23, "Product & Edition", f"{SOFTWARE_NAME}  •  {SOFTWARE_SUBTITLE}", False, SLATE_700),
        (24, "Auto Save & Backup", "On Transaction Save + 30 Rolling AutoBackup_*.xlsm", False, EMERALD_TEXT),
    ]
    for r_num, lbl, val, is_b, col_h in ver_fields:
        lc = ws.Range(f"B{r_num}")
        lc.Value = lbl
        lc.Font.Size = 9
        lc.Font.Bold = True
        lc.Font.Color = bgr(SLATE_700)
        lc.Interior.Color = bgr(PEARL_SLATE)
        lc.IndentLevel = 1
        lc.VerticalAlignment = -4108
        set_grid_borders(lc, BORDER_SLATE, weight=2)

        vr = ws.Range(f"C{r_num}:F{r_num}")
        vr.Merge()
        ws.Range(f"C{r_num}").NumberFormat = "@"
        ws.Range(f"C{r_num}").Value = val
        vr.Font.Size = 10 if r_num == 21 else 9.5
        vr.Font.Bold = is_b
        vr.Font.Color = bgr(col_h)
        vr.Interior.Color = bgr(PURE_WHITE)
        vr.HorizontalAlignment = -4131
        vr.VerticalAlignment = -4108
        set_grid_borders(vr, BORDER_SLATE, weight=2)

    # Row 25: Google Drive Backup Path (C25:E25 editable, F25 Browse button)
    ws.Rows(25).RowHeight = 23.0
    gd_lbl = ws.Range("B25")
    gd_lbl.Value = "Google Drive Backup Path"
    gd_lbl.Font.Size = 9
    gd_lbl.Font.Bold = True
    gd_lbl.Font.Color = bgr(SLATE_700)
    gd_lbl.Interior.Color = bgr(PEARL_SLATE)
    gd_lbl.IndentLevel = 1
    gd_lbl.VerticalAlignment = -4108
    set_grid_borders(gd_lbl, BORDER_SLATE, weight=2)

    gd_val = ws.Range("C25:E25")
    gd_val.Merge()
    ws.Range("C25").NumberFormat = "@"
    ws.Range("C25").Value = ""
    gd_val.Font.Size = 9.0
    gd_val.Font.Color = bgr(DEEP_SLATE)
    gd_val.HorizontalAlignment = -4131
    gd_val.VerticalAlignment = -4108
    set_grid_borders(gd_val, BORDER_SLATE, weight=2)

    ws.Range("F25").Interior.Color = bgr(PEARL_SLATE)
    ws.Rows(26).RowHeight = 22.0
    ws.Range("B26:F26").Merge()
    ws.Range("B26").Value = "Optional: Set Google Drive sync folder (e.g. G:\\My Drive\\BuildX_Backups) or leave blank for local Backups\\ only."
    ws.Range("B26").Font.Size = 8.0
    ws.Range("B26").Font.Italic = True
    ws.Range("B26").Font.Color = bgr(MUTED_SLATE)
    ws.Range("B26").WrapText = True
    ws.Range("B26").IndentLevel = 1
    ws.Range("B26").VerticalAlignment = -4108

    # Row 27: Update Manifest URL / Path (C27:E27 editable, F27 Check Update button)
    ws.Rows(27).RowHeight = 23.0
    upd_lbl = ws.Range("B27")
    upd_lbl.Value = "Update Manifest URL / Path"
    upd_lbl.Font.Size = 9
    upd_lbl.Font.Bold = True
    upd_lbl.Font.Color = bgr(SLATE_700)
    upd_lbl.Interior.Color = bgr(PEARL_SLATE)
    upd_lbl.IndentLevel = 1
    upd_lbl.VerticalAlignment = -4108
    set_grid_borders(upd_lbl, BORDER_SLATE, weight=2)

    upd_val = ws.Range("C27:E27")
    upd_val.Merge()
    ws.Range("C27").NumberFormat = "@"
    ws.Range("C27").Value = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/latest.json"
    upd_val.Font.Size = 8.5
    upd_val.Font.Color = bgr(SLATE_700)
    upd_val.Interior.Color = bgr(PEARL_SLATE)
    upd_val.HorizontalAlignment = -4131
    upd_val.VerticalAlignment = -4108
    upd_val.Locked = True
    set_grid_borders(upd_val, BORDER_SLATE, weight=2)

    ws.Range("F27").Interior.Color = bgr(PEARL_SLATE)
    ws.Rows(28).RowHeight = 22.0
    ws.Range("B28:F28").Merge()
    ws.Range("B28").Value = "Locked by BuildX: Auto-checks BuildX official release manifest (offline-safe). Support WhatsApp: 01711-370852."
    ws.Range("B28").Font.Size = 8.0
    ws.Range("B28").Font.Italic = True
    ws.Range("B28").Font.Color = bgr(MUTED_SLATE)
    ws.Range("B28").WrapText = True
    ws.Range("B28").IndentLevel = 1
    ws.Range("B28").VerticalAlignment = -4108

    # Row 29: Official Support Contact (Md. Sohel Rana, WhatsApp 01711-370852)
    ws.Rows(29).RowHeight = 22.0
    sup_lbl = ws.Range("B29")
    sup_lbl.Value = "Support Contact"
    sup_lbl.Font.Size = 9
    sup_lbl.Font.Bold = True
    sup_lbl.Font.Color = bgr(SLATE_700)
    sup_lbl.Interior.Color = bgr(PEARL_SLATE)
    sup_lbl.IndentLevel = 1
    sup_lbl.VerticalAlignment = -4108
    set_grid_borders(sup_lbl, BORDER_SLATE, weight=2)

    sup_val = ws.Range("C29:F29")
    sup_val.Merge()
    ws.Range("C29").NumberFormat = "@"
    ws.Range("C29").Value = "Md. Sohel Rana  •  WhatsApp: 01711-370852"
    sup_val.Font.Size = 9.0
    sup_val.Font.Bold = True
    sup_val.Font.Color = bgr(DEEP_SLATE)
    sup_val.Interior.Color = bgr(PURE_WHITE)
    sup_val.HorizontalAlignment = -4131
    sup_val.VerticalAlignment = -4108
    set_grid_borders(sup_val, BORDER_SLATE, weight=2)

    # Signatory Setup Card (B31:F35 — Credit Memo Dynamic Signature; clean/blank in RELEASE)
    sig_card = ws.Range("B31:F35")
    sig_card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(sig_card)
    sig_top = sig_card.Borders(8)
    sig_top.LineStyle = 1
    sig_top.Weight = 4
    sig_top.Color = bgr(BUILDX_ORANGE)

    ws.Range("B31:F31").Merge()
    ws.Range("B31").Value = "SIGNATORY SETUP (CREDIT MEMO SIGNATURE)"
    ws.Range("B31").Font.Size = 9.5
    ws.Range("B31").Font.Bold = True
    ws.Range("B31").Font.Color = bgr(DEEP_SLATE)
    ws.Range("B31").IndentLevel = 1
    ws.Range("B31").VerticalAlignment = -4108
    ws.Range("B31:F31").Interior.Color = bgr(COOL_SLATE)

    signatory_fields = [
        (32, "Signatory Name", "Authorized Officer"),
        (33, "Signatory Designation", "Manager"),
        (34, "Signatory Mobile", "01733027630"),
    ]
    for r_num, lbl, val in signatory_fields:
        sl = ws.Range(f"B{r_num}")
        sl.Value = lbl
        sl.Font.Size = 9.0
        sl.Font.Bold = True
        sl.Font.Color = bgr(SLATE_700)
        sl.Interior.Color = bgr(PEARL_SLATE)
        sl.IndentLevel = 1
        sl.VerticalAlignment = -4108
        set_grid_borders(sl, BORDER_SLATE, weight=2)

        sv = ws.Range(f"C{r_num}:F{r_num}")
        sv.Merge()
        ws.Range(f"C{r_num}").NumberFormat = "@"
        ws.Range(f"C{r_num}").Value = val
        sv.Font.Size = 10.0
        sv.Font.Bold = (r_num == 32)
        sv.Font.Color = bgr(DEEP_SLATE)
        sv.Interior.Color = bgr(PURE_WHITE)
        sv.HorizontalAlignment = -4131
        sv.VerticalAlignment = -4108
        set_grid_borders(sv, BORDER_SLATE, weight=2)

    ws.Range("B35:F35").Merge()
    ws.Range("B35").Value = "Leave Signatory Name blank to show 'Authorized Signature'. Designation & Mob appear when Name is filled."
    ws.Range("B35").Font.Size = 8.0
    ws.Range("B35").Font.Italic = True
    ws.Range("B35").Font.Color = bgr(MUTED_SLATE)
    ws.Range("B35").WrapText = True
    ws.Range("B35").IndentLevel = 1
    ws.Range("B35").VerticalAlignment = -4108

    # Section D: Version History Log Card (H20:N37)
    hist_card = ws.Range("H20:N37")
    hist_card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(hist_card)
    h_top = hist_card.Borders(8)
    h_top.LineStyle = 1
    h_top.Weight = 4
    h_top.Color = bgr(BUILDX_ORANGE)

    ws.Range("H20:N20").Merge()
    ws.Range("H20").Value = "VERSION HISTORY LOG & CHANGELOG"
    ws.Range("H20").Font.Size = 10
    ws.Range("H20").Font.Bold = True
    ws.Range("H20").Font.Color = bgr(DEEP_SLATE)
    ws.Range("H20").IndentLevel = 1
    ws.Range("H20").VerticalAlignment = -4108
    ws.Range("H20:N20").Interior.Color = bgr(COOL_SLATE)

    ws.Range("H21").Value = "Version"
    ws.Range("I21").Value = "Release Date"
    ws.Range("J21:N21").Merge()
    ws.Range("J21").Value = "Summary of Changes"
    ws.Range("H21:N21").Font.Size = 9.0
    ws.Range("H21:N21").Font.Bold = True
    ws.Range("H21:N21").Font.Color = bgr(DEEP_SLATE)
    ws.Range("H21:N21").Interior.Color = bgr(PEARL_SLATE)
    ws.Range("H21:I21").HorizontalAlignment = -4108
    ws.Range("J21").HorizontalAlignment = -4131
    set_grid_borders(ws.Range("H21:N21"), BORDER_SLATE, weight=2)

    for idx_v, (vh_ver, vh_dt, vh_desc) in enumerate(VERSION_HISTORY[:16]):
        rr = 22 + idx_v
        ws.Rows(rr).RowHeight = 25.0
        ws.Range(f"H{rr}").NumberFormat = "@"
        ws.Range(f"H{rr}").Value = vh_ver
        ws.Range(f"H{rr}").Font.Bold = (idx_v == 0)
        ws.Range(f"H{rr}").Font.Color = bgr(BUILDX_ORANGE if idx_v == 0 else DEEP_SLATE)
        ws.Range(f"H{rr}").HorizontalAlignment = -4108

        ws.Range(f"I{rr}").NumberFormat = "@"
        ws.Range(f"I{rr}").Value = vh_dt
        ws.Range(f"I{rr}").Font.Color = bgr(MUTED_SLATE)
        ws.Range(f"I{rr}").HorizontalAlignment = -4108

        ws.Range(f"J{rr}:N{rr}").Merge()
        ws.Range(f"J{rr}").Value = vh_desc
        ws.Range(f"J{rr}").Font.Size = 8.5
        ws.Range(f"J{rr}").Font.Color = bgr(SLATE_700)
        ws.Range(f"J{rr}").WrapText = True
        ws.Range(f"J{rr}").HorizontalAlignment = -4131
        ws.Range(f"H{rr}:N{rr}").VerticalAlignment = -4108
        ws.Range(f"H{rr}:N{rr}").Interior.Color = bgr(BUILDX_ORANGE_SOFT if idx_v == 0 else PURE_WHITE)
        set_grid_borders(ws.Range(f"H{rr}:N{rr}"), BORDER_HAIRLINE, weight=2)

    ws.Rows(38).RowHeight = 10.0
    ws.Rows(39).RowHeight = 26.0
    ws.Range("F39:G39").Merge()
    ws.Range("F39").Value = "Import old .xlsm data or external Customer/Vehicle Excel/CSV."
    ws.Range("F39").Font.Size = 8.0
    ws.Range("F39").Font.Italic = True
    ws.Range("F39").Font.Color = bgr(MUTED_SLATE)
    ws.Range("F39").WrapText = True
    ws.Range("D39").VerticalAlignment = -4108
    ws.Range("K39:N39").Merge()
    ws.Range("K39").Value = "Click 'Backup Now' to save to local Backups\\ (and Google Drive folder if configured above)."
    ws.Range("K39").Font.Size = 8.5
    ws.Range("K39").Font.Italic = True
    ws.Range("K39").Font.Color = bgr(MUTED_SLATE)
    ws.Range("K39").VerticalAlignment = -4108

    # Section E: Business Owner Multi-Account Profiles (tblOwnerAccounts: B42:J45)
    ws.Rows(40).RowHeight = 10.0
    ws.Rows(41).RowHeight = 22.0
    ws.Range("B41:N41").Merge()
    ws.Range("B41").Value = "BUSINESS OWNER MULTI-ACCOUNT PROFILES (Select which account prints per bill on 03_Credit_Memo)"
    ws.Range("B41").Font.Size = 10
    ws.Range("B41").Font.Bold = True
    ws.Range("B41").Font.Color = bgr(DEEP_SLATE)
    ws.Range("B41").IndentLevel = 1
    ws.Range("B41").VerticalAlignment = -4108
    ws.Range("B41:N41").Interior.Color = bgr(COOL_SLATE)
    b_sec_e = ws.Range("B41:N41").Borders(9)
    b_sec_e.LineStyle = 1
    b_sec_e.Weight = 4
    b_sec_e.Color = bgr(BUILDX_ORANGE)

    owner_headers = [
        "Account ID",
        "Business / Account Name",
        "Address",
        "Contact / Mobile / TIN / BIN",
        "Bank Account Name",
        "Bank Account No.",
        "Bank & Branch",
        "Routing No.",
        "Issued By / Bill Note",
    ]
    ws.Rows(42).RowHeight = 22.0
    for c_off, h_txt in enumerate(owner_headers):
        hc = ws.Cells(42, 2 + c_off)
        hc.Value = h_txt
        hc.Font.Size = 8.5
        hc.Font.Bold = True
        hc.Font.Color = bgr(DEEP_SLATE)
        hc.Interior.Color = bgr(PEARL_SLATE)
        hc.VerticalAlignment = -4108
        hc.HorizontalAlignment = -4108 if c_off in (0, 5, 7) else -4131
    set_grid_borders(ws.Range("B42:J42"), BORDER_SLATE, weight=2)

    owner_rows = [
        (
            "ACC-01",
            "=C6",
            "=C7",
            '=C8&"  |  "&C9&CHAR(10)&"TIN: "&C10&"  •  BIN: "&C11&IF(TRIM(C19)<>"","  •  Trade License: "&C19,"")',
            "=C13",
            "=C14",
            "=C15",
            "=C16",
            "=C12",
        ),
        (
            "ACC-02",
            "M/S. SARKER BROTHERS FILLING STATION (A/C-2)",
            "Kalikapur, Chowrasta, Patuakhali Sadar - 8600",
            "Mobile: 01733027630  •  Email: sbfellingstation@gmail.com  •  TIN: 217335746921  •  BIN: 005683741-0806",
            "M/S Sarker Brothers Filling Station (Collection A/C)",
            "0200009945112",
            "Sonali Bank PLC, Patuakhali Corporate Branch",
            "200780799",
            "Accounts Officer, M/S Sarker Brothers (A/C-2)",
        ),
        (
            "ACC-03",
            "SARKER BROTHERS ENTERPRISE",
            "Nutan Bazar, Patuakhali Sadar - 8600",
            "Mobile: 01733027630  •  Email: sbfellingstation@gmail.com  •  TIN: 217335746921  •  BIN: 005683741-0806",
            "Sarker Brothers Enterprise",
            "0108100452310",
            "Islami Bank Bangladesh PLC, Patuakhali Branch",
            "125780432",
            "Proprietor, Sarker Brothers Enterprise",
        ),
    ]
    for r_off, r_vals in enumerate(owner_rows):
        rr = 43 + r_off
        ws.Rows(rr).RowHeight = 24.0
        for c_off, val in enumerate(r_vals):
            cc = ws.Cells(rr, 2 + c_off)
            if isinstance(val, str) and val.startswith("="):
                cc.NumberFormat = "General"
                cc.Formula = val
            else:
                if c_off in (0, 5, 7):
                    cc.NumberFormat = "@"
                cc.Value = val
            cc.Font.Size = 8.5
            cc.Font.Bold = (c_off in (0, 1))
            cc.Font.Color = bgr(DEEP_SLATE)
            cc.VerticalAlignment = -4108
            cc.HorizontalAlignment = -4108 if c_off in (0, 5, 7) else -4131
            cc.WrapText = True
        set_grid_borders(ws.Range(f"B{rr}:J{rr}"), BORDER_HAIRLINE, weight=2)

    tbl_own = ws.ListObjects.Add(1, ws.Range("B42:J45"), None, 1)
    tbl_own.Name = "tblOwnerAccounts"
    try:
        tbl_own.TableStyle = "TableStyleLight1"
    except Exception:
        pass
    tbl_own.Range.Font.Name = "Calibri"

    guide_card = ws.Range("L42:N45")
    guide_card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(guide_card)
    ws.Range("L42:N42").Merge()
    ws.Range("L42").Value = "OWNER ACCOUNT GUIDE"
    ws.Range("L42").Font.Size = 8.5
    ws.Range("L42").Font.Bold = True
    ws.Range("L42").Font.Color = bgr(DEEP_SLATE)
    ws.Range("L42").Interior.Color = bgr(COOL_SLATE)
    ws.Range("L42").HorizontalAlignment = -4108
    ws.Range("L42").VerticalAlignment = -4108
    ws.Range("L43:N45").Merge()
    ws.Range("L43").Value = (
        "Edit ACC-01..ACC-03 or add new owner accounts in tblOwnerAccounts. "
        "On 03_Credit_Memo, click 'Select Owner Account' (or use cell O37) to pick which business account appears on the bill."
    )
    ws.Range("L43").Font.Size = 8.0
    ws.Range("L43").Font.Color = bgr(SLATE_700)
    ws.Range("L43").WrapText = True
    ws.Range("L43").VerticalAlignment = -4108


def place_logo_picture(ws, img_path: str, target_addr: str, shape_name: str, print_object: bool) -> None:
    """Embed a PNG logo inside target_addr preserving aspect ratio and centering cleanly."""
    for i in range(ws.Shapes.Count, 0, -1):
        shp = ws.Shapes.Item(i)
        if shp.Name == shape_name or (shape_name == "Logo_Left" and shp.Name == "Image 1"):
            shp.Delete()

    rng = ws.Range(target_addr)
    shp = ws.Shapes.AddPicture(
        Filename=img_path,
        LinkToFile=0,
        SaveWithDocument=-1,
        Left=float(rng.Left),
        Top=float(rng.Top),
        Width=-1,
        Height=-1,
    )
    shp.Name = shape_name
    shp.Placement = 2  # xlMove
    shp.LockAspectRatio = -1
    try:
        shp.DrawingObject.PrintObject = print_object
    except Exception:
        pass

    max_w = max(10.0, min(110.0, float(rng.Width) - (10.0 if ws.Name in ("03_Credit_Memo", "04_Topsheet") else 6.0)))
    max_h = max(10.0, float(rng.Height) - (8.0 if ws.Name in ("03_Credit_Memo", "04_Topsheet") else 6.0))
    shp.Width = max_w
    if float(shp.Height) > max_h:
        shp.Height = max_h

    shp.Left = float(rng.Left) + (float(rng.Width) - float(shp.Width)) / 2.0
    shp.Top = float(rng.Top) + (float(rng.Height) - float(shp.Height)) / 2.0


def _extract_named_picture_bytes(xlsx_path: Path, target_shape_name: str) -> Optional[tuple[bytes, str]]:
    """Extract embedded image bytes + extension for a named picture shape inside an existing workbook."""
    if not xlsx_path.exists():
        return None
    import xml.etree.ElementTree as ET
    ns_xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            names = set(zf.namelist())
            for drw in sorted(n for n in names if n.startswith("xl/drawings/drawing") and n.endswith(".xml")):
                root = ET.fromstring(zf.read(drw))
                for pic in root.findall(f".//{{{ns_xdr}}}pic"):
                    cnv = pic.find(f"./{{{ns_xdr}}}nvPicPr/{{{ns_xdr}}}cNvPr")
                    if cnv is None or cnv.attrib.get("name") != target_shape_name:
                        continue
                    blip = pic.find(f".//{{{ns_a}}}blip")
                    if blip is None:
                        continue
                    rid = blip.attrib.get(f"{{{ns_r}}}embed")
                    if not rid:
                        continue
                    rels_path = "xl/drawings/_rels/" + drw.split("/")[-1] + ".rels"
                    if rels_path not in names:
                        continue
                    rels_root = ET.fromstring(zf.read(rels_path))
                    for rel in rels_root:
                        if rel.attrib.get("Id") == rid:
                            tgt = rel.attrib.get("Target", "").replace("../", "xl/")
                            if tgt in names:
                                return zf.read(tgt), Path(tgt).suffix or ".png"
    except Exception:
        return None
    return None


def find_right_logo_image(base_dir: Path) -> Optional[Path]:
    """Locate an optional right-side brand logo file (e.g., jamuna_logo.png) in workspace root."""
    img_exts = {".png", ".jpg", ".jpeg", ".bmp"}
    for p in sorted(base_dir.iterdir()):
        if p.is_file() and p.suffix.lower() in img_exts:
            nm = p.name.lower()
            if "jamuna" in nm or "logo_right" in nm or "right_logo" in nm:
                return p
    return None


def embed_default_sbfs_logos(wb, src_path: Path, preserved_right_logo: Optional[tuple[bytes, str]] = None) -> None:
    """Embed Logo_Left (SBFS) and preserve/embed Logo_Right (Jamuna if supplied) across Settings, Credit Memo & Topsheet."""
    with zipfile.ZipFile(src_path, "r") as zf:
        media_files = [n for n in zf.namelist() if n.startswith("xl/media/")]
        if media_files:
            data = zf.read(media_files[0])
            suffix = Path(media_files[0]).suffix or ".png"
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                tmp.write(data)
                tmp_path = tmp.name
            try:
                place_logo_picture(wb.Worksheets("Settings"), tmp_path, "K6:M12", "Logo_Left", print_object=False)
                place_logo_picture(wb.Worksheets("03_Credit_Memo"), tmp_path, "D3:E6", "Logo_Left", print_object=True)
                place_logo_picture(wb.Worksheets("04_Topsheet"), tmp_path, "D3:E6", "Logo_Left", print_object=True)
            finally:
                try:
                    os.remove(tmp_path)
                except Exception:
                    pass

    right_disk = find_right_logo_image(src_path.parent)
    if right_disk is not None:
        r_path = str(right_disk)
        place_logo_picture(wb.Worksheets("Settings"), r_path, "O6:Q12", "Logo_Right", print_object=False)
        place_logo_picture(wb.Worksheets("03_Credit_Memo"), r_path, "M3:N6", "Logo_Right", print_object=True)
        place_logo_picture(wb.Worksheets("04_Topsheet"), r_path, "M3:N6", "Logo_Right", print_object=True)
    elif preserved_right_logo is not None:
        r_bytes, r_sfx = preserved_right_logo
        with tempfile.NamedTemporaryFile(delete=False, suffix=r_sfx) as rtmp:
            rtmp.write(r_bytes)
            rtmp_path = rtmp.name
        try:
            place_logo_picture(wb.Worksheets("Settings"), rtmp_path, "O6:Q12", "Logo_Right", print_object=False)
            place_logo_picture(wb.Worksheets("03_Credit_Memo"), rtmp_path, "M3:N6", "Logo_Right", print_object=True)
            place_logo_picture(wb.Worksheets("04_Topsheet"), rtmp_path, "M3:N6", "Logo_Right", print_object=True)
        finally:
            try:
                os.remove(rtmp_path)
            except Exception:
                pass


def find_buildx_logo_image(base_dir: Path) -> Optional[Path]:
    """Recursively locate Buildx Logo.png (case-insensitive / space-tolerant) in workspace or subfolders."""
    img_exts = {".png", ".jpg", ".jpeg", ".bmp"}
    skip_dirs = {".git", "backups", "updates", "__pycache__", ".venv", "venv"}
    candidates: list[Path] = []
    for p in base_dir.rglob("*"):
        if not p.is_file() or p.suffix.lower() not in img_exts:
            continue
        rel_parts = {part.lower() for part in p.relative_to(base_dir).parts[:-1]}
        if rel_parts & skip_dirs:
            continue
        candidates.append(p)
    # Sort root files before subfolders, then alphabetically
    candidates.sort(key=lambda p: (len(p.relative_to(base_dir).parts), p.name.lower()))
    for p in candidates:
        norm = re.sub(r"[\s_-]+", "", p.name.lower())
        if norm == "buildxlogo.png":
            return p
    for p in candidates:
        norm = re.sub(r"[\s_-]+", "", p.stem.lower())
        if "buildx" in norm and "logo" in norm:
            return p
    for p in candidates:
        nm = p.name.lower()
        if "sohel" not in nm and "jamuna" not in nm and "right_logo" not in nm and ("buildx" in nm or "logo" in nm):
            return p
    return None


def find_workspace_images(base_dir: Path) -> tuple[Optional[Path], Optional[Path]]:
    """Discover developer photo (*SOHEL*) and BuildX logo (Buildx Logo.png) across workspace & subfolders."""
    img_exts = {".png", ".jpg", ".jpeg", ".bmp"}
    files = [p for p in base_dir.iterdir() if p.is_file() and p.suffix.lower() in img_exts]

    dev_photo: Optional[Path] = None
    exact_dev = base_dir / "Developed by_MD SOHEL RANA.jpeg"
    if exact_dev.exists():
        dev_photo = exact_dev
    else:
        for p in files:
            if "sohel" in p.name.lower():
                dev_photo = p
                break

    logo_img = find_buildx_logo_image(base_dir)
    if logo_img is not None and dev_photo is not None and logo_img == dev_photo:
        logo_img = None

    return dev_photo, logo_img


def create_user_admin_sheet(wb) -> None:
    """Create 14_User_Admin with tblUsers and tblAccessMatrix (Admin default buildx / 123456)."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "14_User_Admin":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "14_User_Admin"
    ws.Move(None, wb.Worksheets("Settings"))
    ws.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:S40").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 14.0, "B": 22.0, "C": 14.5, "D": 24.0, "E": 11.0, "F": 17.0,
        "G": 2.5,
        "H": 13.0, "I": 13.5, "J": 14.0, "K": 12.5, "L": 15.5,
        "M": 13.0, "N": 14.5, "O": 13.0, "P": 12.5, "Q": 15.0, "R": 14.5,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    ws.Rows(3).RowHeight = 20.0
    ws.Rows(4).RowHeight = 20.0
    ws.Rows(5).RowHeight = 30.0
    ws.Rows(6).RowHeight = 24.0
    ws.Rows(7).RowHeight = 20.0

    ws.Range("A3:R4").Merge()
    ws.Range("A3").Value = "USER ADMINISTRATION & ACCESS CONTROL MATRIX"
    ws.Range("A3:R4").VerticalAlignment = -4108
    ws.Range("A3:R4").HorizontalAlignment = -4131
    ws.Range("A3").IndentLevel = 1

    ws.Range("H5:R5").Merge()
    ws.Range("H5").Value = "Role-Based & Per-User Access Control (Roles: Admin, Manager, Jr. Manager, Operator, Cashier, Viewer). Passwords are stored encoded."
    ws.Range("H5").Font.Size = 9.0
    ws.Range("H5").Font.Color = bgr(SLATE_700)
    ws.Range("H5").VerticalAlignment = -4108

    user_headers = ("User ID", "Full Name", "Role", "Password Code", "Status", "Last Login")
    for ci, htxt in enumerate(user_headers, start=1):
        c = ws.Cells(6, ci)
        c.Value = htxt
        c.Font.Size = 9.5
        c.Font.Bold = True
        c.HorizontalAlignment = -4108 if ci in (3, 5, 6) else -4131
        c.VerticalAlignment = -4108

    ws.Range("A7").Value = "buildx"
    ws.Range("B7").Value = "System Administrator"
    ws.Range("C7").Value = "Admin"
    ws.Range("D7").NumberFormat = "@"
    ws.Range("D7").Value = encode_pass("123456")
    ws.Range("E7").Value = "Active"
    ws.Range("F7").NumberFormat = "dd-mmm-yyyy hh:mm"
    ws.Range("F7").Value = ""
    ws.Range("C7").HorizontalAlignment = -4108
    ws.Range("E7").HorizontalAlignment = -4108
    ws.Range("F7").HorizontalAlignment = -4108

    tbl_u = ws.ListObjects.Add(1, ws.Range("A6:F7"), None, 1)
    tbl_u.Name = "tblUsers"
    try:
        tbl_u.TableStyle = "TableStyleLight1"
    except Exception:
        pass
    tbl_u.Range.Font.Name = "Calibri"

    dv_role = ws.Range("C7:C100").Validation
    dv_role.Delete()
    dv_role.Add(Type=3, AlertStyle=1, Operator=1, Formula1="Admin,Manager,Jr. Manager,Operator,Cashier,Viewer")
    dv_stat = ws.Range("E7:E100").Validation
    dv_stat.Delete()
    dv_stat.Add(Type=3, AlertStyle=1, Operator=1, Formula1="Active,Disabled")

    acc_headers = (
        "User ID", "Can_Dashboard", "Can_Create_Bill", "Can_Edit_Bill",
        "Can_Customers_BF", "Can_Payments", "Can_Ledger_Due", "Can_Products",
        "Can_Settings", "Can_Admin_Audit", "Can_Daily_Sales",
    )
    for idx_c, htxt in enumerate(acc_headers):
        col_i = 8 + idx_c
        c = ws.Cells(6, col_i)
        c.Value = htxt
        c.Font.Size = 9.0
        c.Font.Bold = True
        c.HorizontalAlignment = -4131 if idx_c == 0 else -4108
        c.VerticalAlignment = -4108

    ws.Range("H7").Value = "buildx"
    for col_i in range(9, 19):
        cell = ws.Cells(7, col_i)
        cell.Value = "Yes"
        cell.HorizontalAlignment = -4108

    tbl_a = ws.ListObjects.Add(1, ws.Range("H6:R7"), None, 1)
    tbl_a.Name = "tblAccessMatrix"
    try:
        tbl_a.TableStyle = "TableStyleLight1"
    except Exception:
        pass
    tbl_a.Range.Font.Name = "Calibri"

    dv_yn = ws.Range("I7:R100").Validation
    dv_yn.Delete()
    dv_yn.Add(Type=3, AlertStyle=1, Operator=1, Formula1="Yes,No")


def create_audit_log_sheet(wb) -> None:
    """Create 15_Audit_Log for automated security & operational activity trail."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "15_Audit_Log":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "15_Audit_Log"
    ws.Move(None, wb.Worksheets("14_User_Admin"))
    ws.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:I40").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 14.0, "B": 20.0, "C": 14.0, "D": 12.0, "E": 15.0, "F": 20.0, "G": 56.0,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    ws.Rows(3).RowHeight = 20.0
    ws.Rows(4).RowHeight = 20.0
    ws.Rows(5).RowHeight = 22.0
    ws.Rows(6).RowHeight = 22.0
    ws.Rows(7).RowHeight = 19.0

    ws.Range("A3:G4").Merge()
    ws.Range("A3").Value = "SYSTEM AUDIT LOG — COMPLETE ACTIVITY TRAIL"
    ws.Range("A3:G4").VerticalAlignment = -4108
    ws.Range("A3:G4").HorizontalAlignment = -4131
    ws.Range("A3").IndentLevel = 1

    ws.Range("A5:G5").Merge()
    ws.Range("A5").Value = "Automated tamper-proof activity trail (Login, Logout, Passwords, Bills, Payments, Customers, Vehicles & Settings)."
    ws.Range("A5").Font.Size = 9.0
    ws.Range("A5").Font.Color = bgr(SLATE_700)
    ws.Range("A5").IndentLevel = 1
    ws.Range("A5").VerticalAlignment = -4108

    headers = ("Log ID", "Timestamp", "User ID", "Role", "Module", "Action", "Details")
    for ci, htxt in enumerate(headers, start=1):
        c = ws.Cells(6, ci)
        c.Value = htxt
        c.Font.Size = 9.5
        c.Font.Bold = True
        c.HorizontalAlignment = -4108 if ci in (1, 2, 4) else -4131
        c.VerticalAlignment = -4108

    ws.Range("A7").Value = "LOG-00001"
    ws.Range("B7").NumberFormat = "dd-mmm-yyyy hh:mm:ss"
    ws.Range("B7").Value = datetime.now().strftime("%d-%b-%Y %H:%M:%S")
    ws.Range("C7").Value = "buildx"
    ws.Range("D7").Value = "Admin"
    ws.Range("E7").Value = "System"
    ws.Range("F7").Value = "SYSTEM_BUILT"
    ws.Range("G7").Value = "Enterprise Security, Audit Log & Developer Profile initialized"

    ws.Range("A8").Value = "LOG-00002"
    ws.Range("B8").NumberFormat = "dd-mmm-yyyy hh:mm:ss"
    ws.Range("B8").Value = datetime.now().strftime("%d-%b-%Y %H:%M:%S")
    ws.Range("C8").Value = "buildx"
    ws.Range("D8").Value = "Admin"
    ws.Range("E8").Value = "Version"
    ws.Range("F8").Value = "VERSION_DEPLOYED"
    ws.Range("G8").Value = f"Deployed {APP_VERSION} (Released: {RELEASE_DATE} | Channel: {BUILD_CHANNEL})"

    for ar in (7, 8):
        ws.Rows(ar).RowHeight = 19.0
        ws.Range(f"A{ar}").HorizontalAlignment = -4108
        ws.Range(f"B{ar}").HorizontalAlignment = -4108
        ws.Range(f"D{ar}").HorizontalAlignment = -4108
        ws.Range(f"A{ar}:G{ar}").Font.Size = 9.5
        ws.Range(f"A{ar}:G{ar}").Interior.Color = bgr(PURE_WHITE)

    tbl = ws.ListObjects.Add(1, ws.Range("A6:G8"), None, 1)
    tbl.Name = "tblAuditLog"
    try:
        tbl.TableStyle = "TableStyleLight1"
    except Exception:
        pass
    tbl.Range.Font.Name = "Calibri"


def create_developer_info_sheet(wb, base_dir: Path) -> tuple[bool, bool, str, str]:
    """Create 16_Developer_Info with centered 3D white card, BuildX logo, developer photo & credits."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "16_Developer_Info":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "16_Developer_Info"
    ws.Move(None, wb.Worksheets("15_Audit_Log"))
    ws.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = False
    wb.Application.ActiveWindow.DisplayHeadings = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:P47").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 5.0, "B": 5.0, "C": 5.0,
        "D": 4.0, "E": 14.0, "F": 14.0, "G": 8.0,
        "H": 16.0, "I": 16.0, "J": 14.0, "K": 4.0,
        "L": 5.0, "M": 5.0, "N": 5.0,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    for r in range(3, 30):
        ws.Rows(r).RowHeight = 18.0
    ws.Rows(3).RowHeight = 10.0
    ws.Rows(4).RowHeight = 10.0
    for r in range(6, 10):
        ws.Rows(r).RowHeight = 22.0
    ws.Rows(10).RowHeight = 26.0
    ws.Rows(11).RowHeight = 20.0
    ws.Rows(12).RowHeight = 10.0
    for r in range(13, 23):
        ws.Rows(r).RowHeight = 19.0
    ws.Rows(24).RowHeight = 22.0
    ws.Rows(25).RowHeight = 12.0

    # Raised 3D White Card (D5:K25)
    card = ws.Range("D5:K25")
    card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(card)
    tb = card.Borders(8)
    tb.LineStyle = 1
    tb.Weight = 4
    tb.Color = bgr(BUILDX_ORANGE)

    ws.Range("D6:K9").Merge()
    ws.Range("D10:K10").Merge()
    ws.Range("D10").Value = SOFTWARE_NAME
    ws.Range("D10").Font.Size = 15
    ws.Range("D10").Font.Bold = True
    ws.Range("D10").Font.Color = bgr(DEEP_SLATE)
    ws.Range("D10").HorizontalAlignment = -4108
    ws.Range("D10").VerticalAlignment = -4108

    ws.Range("D11:K11").Merge()
    ws.Range("D11").Value = f"{SOFTWARE_TAGLINE}  •  {APP_VERSION} ({RELEASE_DATE})"
    ws.Range("D11").Font.Size = 10.0
    ws.Range("D11").Font.Bold = True
    ws.Range("D11").Font.Color = bgr(BUILDX_ORANGE)
    ws.Range("D11").HorizontalAlignment = -4108
    ws.Range("D11").VerticalAlignment = -4160

    div_b = ws.Range("E12:J12").Borders(9)
    div_b.LineStyle = 1
    div_b.Weight = -4138
    div_b.Color = bgr(BUILDX_ORANGE)

    # Developer Portrait Frame (E13:G22)
    frame = ws.Range("E13:G22")
    frame.Merge()
    frame.Interior.Color = bgr(BTN_INACTIVE_BG)
    set_outer_border(frame, BORDER_SLATE, weight=2)

    # Developer Details (H14:J21)
    detail_rows = [
        (14, "DEVELOPED BY", 9.0, True, BUILDX_ORANGE),
        (15, "MD. SOHEL RANA", 15.0, True, DEEP_SLATE),
        (16, "Lead Software Architect & Automation Engineer", 9.5, False, SLATE_700),
        (17, "BuildX Engineering Ltd.", 10.0, True, DEEP_SLATE),
        (19, "WhatsApp: +880 1711-370852  |  Mail: buildxengineeringltd@gmail.com", 9.5, True, EMERALD_TEXT),
        (20, f"Version: {APP_VERSION} (Released: {RELEASE_DATE})", 9.5, True, DEEP_SLATE),
        (21, f"Channel: {BUILD_CHANNEL}", 9.0, False, MUTED_SLATE),
    ]
    for r_num, txt, fsz, is_b, col_h in detail_rows:
        ws.Range(f"H{r_num}:J{r_num}").Merge()
        c = ws.Range(f"H{r_num}")
        c.Value = txt
        c.Font.Size = fsz
        c.Font.Bold = is_b
        c.Font.Color = bgr(col_h)
        c.HorizontalAlignment = -4131
        c.VerticalAlignment = -4108
        c.IndentLevel = 1
        if r_num == 19:
            c.WrapText = True
            ws.Rows(19).RowHeight = 28.0

    ws.Range("D24:K24").Merge()
    ws.Range("D24").Value = f"{SOFTWARE_SUBTITLE}  •  Protected Formulas  •  RBAC  •  Audit Trail  •  Auto Save & Backup"
    ws.Range("D24").Font.Size = 8.5
    ws.Range("D24").Font.Italic = True
    ws.Range("D24").Font.Color = bgr(MUTED_SLATE)
    ws.Range("D24").HorizontalAlignment = -4108
    ws.Range("D24").VerticalAlignment = -4108

    # Compact Version Changelog Summary Card below profile (D27:K43)
    ws.Rows(26).RowHeight = 10.0
    ws.Rows(27).RowHeight = 20.0
    chg_card = ws.Range("D27:K43")
    chg_card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(chg_card)
    ws.Range("D27:K27").Merge()
    ws.Range("D27").Value = f"RELEASE CHANGELOG SUMMARY ({APP_VERSION})"
    ws.Range("D27").Font.Size = 9.0
    ws.Range("D27").Font.Bold = True
    ws.Range("D27").Font.Color = bgr(DEEP_SLATE)
    ws.Range("D27").IndentLevel = 1
    ws.Range("D27").VerticalAlignment = -4108
    ws.Range("D27:K27").Interior.Color = bgr(COOL_SLATE)
    for idx_c, (cv_ver, cv_dt, cv_desc) in enumerate(VERSION_HISTORY[:16]):
        rc = 28 + idx_c
        ws.Rows(rc).RowHeight = 20.0
        ws.Range(f"D{rc}:E{rc}").Merge()
        ws.Range(f"D{rc}").Value = f"{cv_ver} ({cv_dt})"
        ws.Range(f"D{rc}").Font.Size = 8.5
        ws.Range(f"D{rc}").Font.Bold = (idx_c == 0)
        ws.Range(f"D{rc}").Font.Color = bgr(BUILDX_ORANGE if idx_c == 0 else DEEP_SLATE)
        ws.Range(f"D{rc}").IndentLevel = 1
        ws.Range(f"F{rc}:K{rc}").Merge()
        ws.Range(f"F{rc}").Value = cv_desc
        ws.Range(f"F{rc}").Font.Size = 8.5
        ws.Range(f"F{rc}").Font.Color = bgr(SLATE_700)
        ws.Range(f"D{rc}:K{rc}").VerticalAlignment = -4108
        set_grid_borders(ws.Range(f"D{rc}:K{rc}"), BORDER_HAIRLINE, weight=2)

    # Discover & embed BuildX Logo + Developer Photo
    dev_photo, logo_img = find_workspace_images(base_dir)
    if logo_img is not None:
        place_logo_picture(ws, str(logo_img), "D6:K9", "imgBuildXLogo", print_object=False)
    else:
        ws.Range("D6").Value = "[Place BuildX Logo (logo New-2 copy.jpg / Buildx Logo.png) in workspace & re-run build_final_xlsm.py]"
        ws.Range("D6").Font.Size = 8.5
        ws.Range("D6").Font.Italic = True
        ws.Range("D6").Font.Color = bgr(MUTED_SLATE)
        ws.Range("D6").HorizontalAlignment = -4108
        ws.Range("D6").VerticalAlignment = -4108

    if dev_photo is not None:
        place_logo_picture(ws, str(dev_photo), "E13:G22", "imgDeveloperPhoto", print_object=False)
    else:
        ws.Range("E13").Value = "[Place Developed by_MD SOHEL RANA.jpeg in workspace & re-run build_final_xlsm.py]"
        ws.Range("E13").Font.Size = 8.5
        ws.Range("E13").Font.Italic = True
        ws.Range("E13").Font.Color = bgr(MUTED_SLATE)
        ws.Range("E13").WrapText = True
        ws.Range("E13").HorizontalAlignment = -4108
        ws.Range("E13").VerticalAlignment = -4108

    return (
        dev_photo is not None,
        logo_img is not None,
        dev_photo.name if dev_photo else "",
        logo_img.name if logo_img else "",
    )


def create_daily_sales_log_sheet(wb) -> None:
    """Create 17_Daily_Sales_Log with Quick Entry/Edit Bar (Rows 6-8) and tblDailySales (Row 10+)."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "17_Daily_Sales_Log":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "17_Daily_Sales_Log"
    ws.Move(None, wb.Worksheets("16_Developer_Info"))
    ws.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:N60").Interior.Color = bgr(CANVAS_BG)

    col_widths = {
        "A": 14.0, "B": 13.0, "C": 18.5, "D": 24.0, "E": 18.0,
        "F": 19.0, "G": 15.0, "H": 11.0, "I": 12.0, "J": 13.5,
        "K": 18.5, "L": 16.0,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    ws.Rows(3).RowHeight = 20.0
    ws.Rows(4).RowHeight = 20.0
    ws.Rows(5).RowHeight = 28.0
    ws.Rows(6).RowHeight = 20.0
    ws.Rows(7).RowHeight = 22.0
    ws.Rows(8).RowHeight = 22.0
    ws.Rows(9).RowHeight = 8.0
    ws.Rows(10).RowHeight = 23.0
    ws.Rows(11).RowHeight = 20.0

    # Banner A3:L4
    ws.Range("A3:L4").Merge()
    ws.Range("A3").Value = "DAY-WISE SALES ENTRY LOG — ADD, MODIFY & GENERATE MONTHLY BILL"
    ws.Range("A3:L4").VerticalAlignment = -4108
    ws.Range("A3:L4").HorizontalAlignment = -4131
    ws.Range("A3").IndentLevel = 1

    # Row 5: Toolbar note on right side (buttons placed by apply_action_buttons)
    ws.Range("H5:L5").Merge()
    ws.Range("H5").Value = "Use '+ New Daily Entry' popup or double-click any row below to edit."
    ws.Range("H5").Font.Size = 8.5
    ws.Range("H5").Font.Italic = True
    ws.Range("H5").Font.Color = bgr(SLATE_700)
    ws.Range("H5").HorizontalAlignment = -4152
    ws.Range("H5").VerticalAlignment = -4108

    # Row 6: Quick Entry/Edit Bar Headers
    entry_hdrs = (
        "Editing Entry ID", "Entry Date", "Customer ID", "Customer Name (Auto)",
        "Vehicle No.", "Product Name", "Slip / Challan No.", "Qty",
        "Rate (Auto/Custom)", "Amount (Auto)", "Bill Month (Auto)", "Selected Row #",
    )
    for ci, htxt in enumerate(entry_hdrs, start=1):
        c = ws.Cells(6, ci)
        c.Value = htxt
        c.Font.Size = 8.5
        c.Font.Bold = True
        c.Font.Color = bgr(DEEP_SLATE)
        c.Interior.Color = bgr(BUILDX_ORANGE_SOFT)
        c.HorizontalAlignment = -4108
        c.VerticalAlignment = -4108

    # Row 7: Entry / Edit Bar Values & Formulas
    ws.Range("A7").Value = "(Auto New)"
    ws.Range("A7").Font.Bold = True
    ws.Range("A7").HorizontalAlignment = -4108
    ws.Range("A7").Interior.Color = bgr(PURE_WHITE)

    ws.Range("B7").NumberFormat = "dd-mmm-yyyy"
    ws.Range("B7").Value = datetime.now().strftime("%d-%b-%Y")
    ws.Range("B7").HorizontalAlignment = -4108

    ws.Range("C7").NumberFormat = "0"
    ws.Range("C7").HorizontalAlignment = -4108
    dv_cid = ws.Range("C7").Validation
    dv_cid.Delete()
    dv_cid.Add(Type=3, AlertStyle=2, Operator=1, Formula1="='08_Customer_Master'!$A$11:$A$502")
    dv_cid.IgnoreBlank = True
    dv_cid.InCellDropdown = True
    dv_cid.ShowError = False

    ws.Range("D7").Formula = '=IF(C7="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(C7,\'08_Customer_Master\'!$A$11:$A$502,0)),"Not Found"))'
    ws.Range("D7").Font.Bold = True
    ws.Range("D7").Interior.Color = bgr(PURE_WHITE)

    dv_prod = ws.Range("F7").Validation
    dv_prod.Delete()
    dv_prod.Add(Type=3, AlertStyle=2, Operator=1, Formula1="='09_Product_Master'!$B$12:$B$206")
    dv_prod.IgnoreBlank = True
    dv_prod.InCellDropdown = True
    dv_prod.ShowError = False

    ws.Range("G7").NumberFormat = "@"
    ws.Range("H7:I7").NumberFormat = "#,##0.00"
    ws.Range("H7:I7").HorizontalAlignment = -4152

    ws.Range("J7").Formula = '=IF(OR(H7="",I7=""),0,ROUND(H7*I7,2))'
    ws.Range("J7").NumberFormat = "#,##0.00"
    ws.Range("J7").Font.Bold = True
    ws.Range("J7").HorizontalAlignment = -4152
    ws.Range("J7").Interior.Color = bgr(PURE_WHITE)

    ws.Range("K7").NumberFormat = "General"
    ws.Range("K7").Formula = '=IF(AND(B7<>"",ISNUMBER(B7)),TEXT(B7,"mmmm yyyy"),"")'
    ws.Range("K7").HorizontalAlignment = -4108
    ws.Range("K7").Interior.Color = bgr(PURE_WHITE)

    ws.Range("L7").NumberFormat = "0"
    ws.Range("L7").HorizontalAlignment = -4108
    ws.Range("L7").Interior.Color = bgr(PURE_WHITE)

    # Row 8: Month-End Quick Generator Filter Strip
    ws.Range("A8:B8").Merge()
    ws.Range("A8").Value = "MONTH-END BILL FILTER:"
    ws.Range("A8").Font.Size = 8.5
    ws.Range("A8").Font.Bold = True
    ws.Range("A8").Font.Color = bgr(DEEP_SLATE)
    ws.Range("A8:B8").Interior.Color = bgr(PEARL_SLATE)
    ws.Range("A8").HorizontalAlignment = -4152

    ws.Range("C8").Value = "Cust ID:"
    ws.Range("C8").Font.Size = 8.5
    ws.Range("C8").Font.Bold = True
    ws.Range("C8").HorizontalAlignment = -4152
    ws.Range("C8").Interior.Color = bgr(PEARL_SLATE)

    ws.Range("D8").NumberFormat = "0"
    ws.Range("D8").Value = 1001
    ws.Range("D8").HorizontalAlignment = -4108
    dv_d8 = ws.Range("D8").Validation
    dv_d8.Delete()
    dv_d8.Add(Type=3, AlertStyle=2, Operator=1, Formula1="='08_Customer_Master'!$A$11:$A$502")
    dv_d8.IgnoreBlank = True
    dv_d8.InCellDropdown = True
    dv_d8.ShowError = False

    ws.Range("E8").Value = "Year:"
    ws.Range("E8").Font.Size = 8.5
    ws.Range("E8").Font.Bold = True
    ws.Range("E8").HorizontalAlignment = -4152
    ws.Range("E8").Interior.Color = bgr(PEARL_SLATE)

    ws.Range("F8").NumberFormat = "0"
    ws.Range("F8").Value = 2026
    ws.Range("F8").HorizontalAlignment = -4108
    dv_f8 = ws.Range("F8").Validation
    dv_f8.Delete()
    dv_f8.Add(Type=3, AlertStyle=1, Operator=1, Formula1=",".join(str(y) for y in range(2025, 2046)))

    ws.Range("G8").Value = "Month:"
    ws.Range("G8").Font.Size = 8.5
    ws.Range("G8").Font.Bold = True
    ws.Range("G8").HorizontalAlignment = -4152
    ws.Range("G8").Interior.Color = bgr(PEARL_SLATE)

    ws.Range("H8").NumberFormat = "@"
    ws.Range("H8").Value = "December"
    ws.Range("H8").HorizontalAlignment = -4108
    dv_h8 = ws.Range("H8").Validation
    dv_h8.Delete()
    dv_h8.Add(Type=3, AlertStyle=2, Operator=1, Formula1="January,February,March,April,May,June,July,August,September,October,November,December")
    dv_h8.ShowError = False

    ws.Range("I8:L8").Merge()
    m_key_expr = 'IF(IFERROR(ISNUMBER(VALUE(H8)),FALSE),TEXT(DATE(F8,VALUE(H8),1),"mmmm yyyy"),IFERROR(TEXT(DATEVALUE("1 "&TRIM(H8)&" "&F8),"mmmm yyyy"),TRIM(H8)&" "&F8))'
    ws.Range("I8").Formula = (
        f'=IF(D8="","","Pending in "&{m_key_expr}&": "&'
        f'(COUNTIFS(L11:L5000,"Pending Monthly",D11:D5000,D8,C11:C5000,{m_key_expr})'
        f'+COUNTIFS(A11:A5000,"<>",L11:L5000,"",D11:D5000,D8,C11:C5000,{m_key_expr}))&" entries")'
    )
    ws.Range("I8").Font.Size = 8.5
    ws.Range("I8").Font.Bold = True
    ws.Range("I8").Font.Color = bgr(BUILDX_ORANGE)
    ws.Range("I8").HorizontalAlignment = -4108
    ws.Range("I8:L8").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws.Range("A6:L8").VerticalAlignment = -4108
    set_grid_borders(ws.Range("A6:L8"), BORDER_SLATE, weight=2)

    # Row 10: Table Headers for tblDailySales
    tbl_hdrs = (
        ("A10", "Entry ID", -4108),
        ("B10", "Entry Date", -4108),
        ("C10", "Bill Month", -4108),
        ("D10", "Customer ID", -4108),
        ("E10", "Customer Name", -4131),
        ("F10", "Vehicle No.", -4131),
        ("G10", "Product Name", -4131),
        ("H10", "Slip / Challan No.", -4131),
        ("I10", "Qty", -4152),
        ("J10", "Rate", -4152),
        ("K10", "Amount", -4152),
        ("L10", "Status", -4108),
    )
    for addr, htxt, ha in tbl_hdrs:
        c = ws.Range(addr)
        c.Value = htxt
        c.Font.Size = 9.0
        c.Font.Bold = True
        c.HorizontalAlignment = ha
        c.VerticalAlignment = -4108

    # Placeholder Row 11 so tblDailySales initializes cleanly with formulas & formats
    ws.Range("A11").HorizontalAlignment = -4108
    ws.Range("B11").NumberFormat = "dd-mmm-yyyy"
    ws.Range("B11").HorizontalAlignment = -4108
    ws.Range("C11").NumberFormat = "General"
    ws.Range("C11").Formula = '=IF(AND(B11<>"",ISNUMBER(B11)),TEXT(B11,"mmmm yyyy"),"")'
    ws.Range("C11").HorizontalAlignment = -4108
    ws.Range("D11").NumberFormat = "0"
    ws.Range("D11").HorizontalAlignment = -4108
    ws.Range("E11").Formula = '=IF(D11="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(D11,\'08_Customer_Master\'!$A$11:$A$502,0)),"Unknown"))'
    ws.Range("H11").NumberFormat = "@"
    ws.Range("I11:K11").NumberFormat = "#,##0.00"
    ws.Range("I11:K11").HorizontalAlignment = -4152
    ws.Range("K11").Formula = '=IF(OR(I11="",J11=""),0,ROUND(I11*J11,2))'
    ws.Range("L11").HorizontalAlignment = -4108

    tbl = ws.ListObjects.Add(1, ws.Range("A10:L11"), None, 1)
    tbl.Name = "tblDailySales"
    try:
        tbl.TableStyle = "TableStyleLight1"
    except Exception:
        pass
    tbl.Range.Font.Name = "Calibri"


def create_daily_summary_report_sheet(wb) -> None:
    """Create 18_Daily_Summary_Report (Customer-Wise Daily Entry Report w/ dynamic product cols & 4-signer review block)."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "18_Daily_Summary_Report":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "18_Daily_Summary_Report"
    ws.Move(None, wb.Worksheets("17_Daily_Sales_Log"))
    ws.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 9.5
    ws.Cells.Font.Color = bgr(PURE_BLACK)
    ws.Range("A3:CZ60").Interior.Color = bgr(PURE_WHITE)

    ws.Rows(3).RowHeight = 25.0
    ws.Rows(4).RowHeight = 19.0
    ws.Rows(5).RowHeight = 22.0
    ws.Rows(6).RowHeight = 22.0
    ws.Rows(7).RowHeight = 5.0
    ws.Rows(8).RowHeight = 22.0
    ws.Rows(9).RowHeight = 26.0
    ws.Rows(10).RowHeight = 28.0

    ws.Range("A8:B8").Merge()
    ws.Range("A8").Value = "Report Date:"
    ws.Range("A8:B8").Font.Size = 9.0
    ws.Range("A8:B8").Font.Bold = True
    ws.Range("A8:B8").Font.Color = bgr(DEEP_SLATE)
    ws.Range("A8:B8").HorizontalAlignment = -4152
    ws.Range("A8:B8").VerticalAlignment = -4108

    ws.Range("C8").NumberFormat = "dd-mmm-yyyy"
    ws.Range("C8").Value = None
    ws.Range("C8").Font.Size = 10.0
    ws.Range("C8").Font.Bold = True
    ws.Range("C8").Font.Color = bgr(PURE_BLACK)
    ws.Range("C8").HorizontalAlignment = -4108
    ws.Range("C8").VerticalAlignment = -4108

    ps = ws.PageSetup
    ps.PaperSize = 9   # xlPaperA4
    ps.Orientation = 1 # xlPortrait
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = 1
    ps.CenterHorizontally = True
    ps.BlackAndWhite = True
    ps.LeftMargin = wb.Application.InchesToPoints(0.30)
    ps.RightMargin = wb.Application.InchesToPoints(0.30)
    ps.TopMargin = wb.Application.InchesToPoints(0.35)
    ps.BottomMargin = wb.Application.InchesToPoints(0.35)
    ps.HeaderMargin = wb.Application.InchesToPoints(0.15)
    ps.FooterMargin = wb.Application.InchesToPoints(0.15)
    try:
        ws.DisplayPageBreaks = False
    except Exception:
        pass


def create_discount_ledger_sheet(wb) -> None:
    """Create 19_Discount_Ledger (Month-Wise Discount Summary & Click-to-Drilldown Customer Breakdown)."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(idx).Name == "19_Discount_Ledger":
            wb.Worksheets(idx).Delete()
            break

    ws = wb.Worksheets.Add()
    ws.Name = "19_Discount_Ledger"
    ws.Move(None, wb.Worksheets("18_Daily_Summary_Report"))
    ws.Activate()
    wb.Application.ActiveWindow.DisplayGridlines = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 9.5
    ws.Cells.Font.Color = bgr(DEEP_SLATE)
    ws.Range("A3:F60").Interior.Color = bgr(PURE_WHITE)

    disc_widths = {
        "A": 15.0,
        "B": 19.0,
        "C": 32.0,
        "D": 16.0,
        "E": 16.0,
        "F": 17.0,
    }
    for col_l, col_w in disc_widths.items():
        ws.Columns(col_l).ColumnWidth = col_w

    ws.Rows(2).RowHeight = 6.0
    ws.Rows(3).RowHeight = 25.0
    ws.Rows(4).RowHeight = 28.0
    ws.Rows(5).RowHeight = 28.0
    ws.Rows(6).RowHeight = 22.0
    ws.Rows(7).RowHeight = 16.0
    ws.Rows(8).RowHeight = 23.0
    ws.Rows(9).RowHeight = 28.0

    # Strict 4-Tier Corporate Print Header across A3:F6 (synced to Active Owner Account)
    ws.Range("A3:F6").Interior.Color = bgr(PURE_WHITE)
    ws.Range("A3:F3").Merge()
    ws.Range("A3").Formula = "=IFERROR(INDEX(Settings!$C$43:$C$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C6)"
    ws.Range("A3:F3").Font.Size = 16
    ws.Range("A3:F3").Font.Bold = True
    ws.Range("A3:F3").Font.Color = bgr(PURE_BLACK)
    ws.Range("A3:F3").WrapText = True
    ws.Range("A3:F3").HorizontalAlignment = -4108
    ws.Range("A3:F3").VerticalAlignment = -4108

    ws.Range("A4:F4").Merge()
    ws.Range("A4").Formula = '=IF(TRIM(Settings!C18)<>"",Settings!C18&CHAR(10),"")&IFERROR(INDEX(Settings!$D$43:$D$50,MATCH(\'03_Credit_Memo\'!$O$37,Settings!$B$43:$B$50,0)),Settings!C7)'
    ws.Range("A4:F4").Font.Size = 9.5
    ws.Range("A4:F4").Font.Color = bgr("#334155")
    ws.Range("A4:F4").WrapText = True
    ws.Range("A4:F4").HorizontalAlignment = -4108
    ws.Range("A4:F4").VerticalAlignment = -4108

    ws.Range("A5:F5").Merge()
    ws.Range("A5").Formula = '=IFERROR(INDEX(Settings!$E$43:$E$50,MATCH(\'03_Credit_Memo\'!$O$37,Settings!$B$43:$B$50,0)),Settings!C8&"  |  "&Settings!C9&CHAR(10)&"TIN: "&Settings!C10&"  •  BIN: "&Settings!C11&IF(TRIM(Settings!C19)<>"","  •  Trade License: "&Settings!C19,""))'
    ws.Range("A5:F5").Font.Size = 9.0
    ws.Range("A5:F5").Font.Color = bgr("#475569")
    ws.Range("A5:F5").WrapText = True
    ws.Range("A5:F5").HorizontalAlignment = -4108
    ws.Range("A5:F5").VerticalAlignment = -4108

    ws.Range("A6:F6").Merge()
    ws.Range("A6").Value = "MONTH-WISE DISCOUNT LEDGER"
    ws.Range("A6:F6").Font.Size = 13.0
    ws.Range("A6:F6").Font.Bold = True
    ws.Range("A6:F6").Font.Color = bgr(PURE_BLACK)
    ws.Range("A6:F6").HorizontalAlignment = -4108
    ws.Range("A6:F6").VerticalAlignment = -4108
    b_disc_hdr = ws.Range("A6:F6").Borders(9)
    b_disc_hdr.LineStyle = 1
    b_disc_hdr.Weight = -4138
    b_disc_hdr.Color = bgr(PURE_BLACK)

    # Row 7-8: 3 Summary KPI Cards across A:F (Gross - Discount = Net Receivable)
    disc_kpis = (
        ("A7:B7", "A8:B8", "GROSS BILLED (ALL)", "=SUM('06_Bill_Register'!$R$7:$R$5002)", DEEP_SLATE),
        ("C7:D7", "C8:D8", "TOTAL DISCOUNT ALLOWED", "=SUM('06_Bill_Register'!$Q$7:$Q$5002)", CRIMSON_TEXT),
        ("E7:F7", "E8:F8", "NET RECEIVABLE BILLED", "=SUM('06_Bill_Register'!$K$7:$K$5002)", EMERALD_TEXT),
    )
    for l_addr, v_addr, lbl_t, fml_t, top_c in disc_kpis:
        card = ws.Range(f"{l_addr.split(':')[0]}:{v_addr.split(':')[1]}")
        card.Interior.Color = bgr(PURE_WHITE)
        set_neumorphic_card_borders(card)
        tb = card.Borders(8)
        tb.LineStyle = 1
        tb.Weight = 4
        tb.Color = bgr(top_c)

        ws.Range(l_addr).Merge()
        lc = ws.Range(l_addr.split(":")[0])
        lc.Value = lbl_t
        lc.Font.Size = 8.0
        lc.Font.Bold = True
        lc.Font.Color = bgr(MUTED_SLATE)
        lc.HorizontalAlignment = -4108
        lc.VerticalAlignment = -4108

        ws.Range(v_addr).Merge()
        vc = ws.Range(v_addr.split(":")[0])
        vc.Formula = fml_t
        vc.NumberFormat = "#,##0.00"
        vc.Font.Size = 11.5
        vc.Font.Bold = True
        vc.Font.Color = bgr(top_c)
        vc.HorizontalAlignment = -4108
        vc.VerticalAlignment = -4108

    # Row 9: Action & Selected Month Display Bar
    ws.Range("D9").Value = "Selected Month:"
    ws.Range("D9").Font.Size = 9.0
    ws.Range("D9").Font.Bold = True
    ws.Range("D9").Font.Color = bgr(SLATE_700)
    ws.Range("D9").HorizontalAlignment = -4152
    ws.Range("D9").VerticalAlignment = -4108

    ws.Range("E9:F9").Merge()
    ws.Range("E9").NumberFormat = "@"
    ws.Range("E9").Value = "None"
    ws.Range("E9:F9").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws.Range("E9").Font.Size = 9.5
    ws.Range("E9").Font.Bold = True
    ws.Range("E9").Font.Color = bgr(BUILDX_ORANGE)
    ws.Range("E9").HorizontalAlignment = -4108
    ws.Range("E9").VerticalAlignment = -4108
    set_outer_border(ws.Range("E9:F9"), BUILDX_ORANGE, weight=2)

    ps = ws.PageSetup
    ps.PaperSize = 9   # xlPaperA4
    ps.Orientation = 1 # xlPortrait
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = False
    ps.CenterHorizontally = True
    ps.BlackAndWhite = True
    ps.LeftMargin = wb.Application.InchesToPoints(0.30)
    ps.RightMargin = wb.Application.InchesToPoints(0.30)
    ps.TopMargin = wb.Application.InchesToPoints(0.35)
    ps.BottomMargin = wb.Application.InchesToPoints(0.35)
    ps.HeaderMargin = wb.Application.InchesToPoints(0.15)
    ps.FooterMargin = wb.Application.InchesToPoints(0.15)
    try:
        ws.DisplayPageBreaks = False
    except Exception:
        pass


def apply_software_footers(wb) -> None:
    """Place subtle 8pt Italic software footer on interactive/system sheets and brand-identity PageSetup footers on printable sheets."""
    footer_text = f"{SOFTWARE_NAME} ({APP_VERSION}) — {SOFTWARE_SUBTITLE}  |  Developed by MD. Sohel Rana (WhatsApp: +880 1711-370852 | Mail: buildxengineeringltd@gmail.com)"
    targets = (
        ("02_Dashboard", "E42:P42"),
        ("Settings", "B52:N52"),
        ("01_ReadMe_Setup", "A27:G27"),
        ("14_User_Admin", "A50:R50"),
        ("15_Audit_Log", "A50:G50"),
        ("16_Developer_Info", "D45:K45"),
        ("17_Daily_Sales_Log", "A50:L50"),
    )
    for sname, addr in targets:
        ws = wb.Worksheets(sname)
        rng = ws.Range(addr)
        rng.UnMerge()
        rng.Merge()
        top_left = ws.Range(addr.split(":")[0])
        top_left.Value = footer_text
        rng.Font.Name = "Calibri"
        rng.Font.Size = 8
        rng.Font.Italic = True
        rng.Font.Color = bgr(MUTED_SLATE)
        rng.HorizontalAlignment = -4108
        rng.VerticalAlignment = -4108

    print_footer = (
        '&"Calibri,Italic"&9'
        f"Copyright © {SOFTWARE_NAME}  •  "
        f"{SOFTWARE_SUBTITLE}  •  "
        "Developed by Md. Sohel Rana  •  "
        "WhatsApp: 01711-370852"
    )
    printable_sheets = (
        "03_Credit_Memo",
        "04_Topsheet",
        "05_Bill_Explorer",
        "12_Customer_Ledger",
        "13_Due_Report",
        "18_Daily_Summary_Report",
        "19_Discount_Ledger",
    )
    for sname in printable_sheets:
        ws_p = wb.Worksheets(sname)
        ps = ws_p.PageSetup
        ps.LeftFooter = ""
        ps.RightFooter = ""
        ps.CenterFooter = print_footer
        ps.LeftMargin = wb.Application.InchesToPoints(0.30)
        ps.RightMargin = wb.Application.InchesToPoints(0.30)
        ps.TopMargin = wb.Application.InchesToPoints(0.35)
        ps.BottomMargin = wb.Application.InchesToPoints(0.35)
        ps.HeaderMargin = wb.Application.InchesToPoints(0.15)
        ps.FooterMargin = wb.Application.InchesToPoints(0.15)


def style_sheet_banners_and_tables(wb) -> None:
    """Apply Light Pearl Slate banners (+2 shifted), #FF5507 bottom accents, and Cool Slate table headers."""
    banner_sheets = {
        "01_ReadMe_Setup": ("A3:G4", None, [(6, "A6:G6"), (16, "A16:G16")], "A6:G25"),
        "05_Bill_Explorer": ("A3:K4", "A5:K5", [(10, "A10:C10"), (10, "E10:K10")], "A10:K45"),
        "06_Bill_Register": ("A3:R4", None, [(6, "A6:R6")], "A6:R252"),
        "07_Bill_Items_DB": ("A3:I4", None, [(6, "A6:I6")], "A6:I21"),
        "08_Customer_Master": ("A3:M4", None, [(7, "A7:M7"), (10, "A10:M10")], "A10:M134"),
        "09_Product_Master": ("A3:G4", None, [(7, "A7:G7"), (11, "A11:G11")], "A11:G62"),
        "10_Vehicle_Master": ("A3:F4", None, [(7, "A7:F7"), (10, "A10:F10")], "A10:F30"),
        "11_Payment_Register": ("A3:K4", None, [(6, "A6:K6")], "A6:K25"),
        "Settings": ("A3:N4", None, [], "B6:F19"),
        "14_User_Admin": ("A3:R4", None, [(6, "A6:F6"), (6, "H6:R6")], "A6:F7"),
        "15_Audit_Log": ("A3:G4", "A5:G5", [(6, "A6:G6")], "A6:G8"),
        "17_Daily_Sales_Log": ("A3:L4", None, [(10, "A10:L10")], "A10:L11"),
    }

    for sname, (banner_addr, sub_addr, hdr_rows, table_addr) in banner_sheets.items():
        ws = wb.Worksheets(sname)
        ws.UsedRange.Font.Name = "Calibri"

        banner = ws.Range(banner_addr)
        banner.Interior.Color = bgr(PEARL_SLATE)
        banner.Font.Color = bgr(DEEP_SLATE)
        banner.Font.Size = 14
        banner.Font.Bold = True
        b_edge = banner.Borders(9)
        b_edge.LineStyle = 1
        b_edge.Weight = -4138
        b_edge.Color = bgr(BUILDX_ORANGE)

        if sub_addr:
            sub = ws.Range(sub_addr)
            sub.Interior.Color = bgr(CANVAS_BG)
            sub.Font.Color = bgr(SLATE_700)
            sub.Font.Size = 9.5

        for _, h_addr in hdr_rows:
            hr = ws.Range(h_addr)
            hr.Interior.Color = bgr(COOL_SLATE)
            hr.Font.Color = bgr(DEEP_SLATE)
            hr.Font.Bold = True

        tbl_rng = ws.Range(table_addr)
        set_grid_borders(tbl_rng, BORDER_HAIRLINE, weight=2)
        for _, h_addr in hdr_rows:
            set_grid_borders(ws.Range(h_addr), BORDER_SLATE, weight=2)

    ws_cust = wb.Worksheets("08_Customer_Master")
    ws_cust.Range("A6:M6").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws_cust.Range("A6:M6").Font.Color = bgr(DEEP_SLATE)
    ws_cust.Range("A6:M6").Font.Bold = True
    set_grid_borders(ws_cust.Range("A7:M8"), BORDER_SLATE, weight=2)
    ws_cust.Range("A8:F8").Interior.Color = bgr(PURE_WHITE)
    ws_cust.Range("H8:K8").Interior.Color = bgr(PURE_WHITE)

    ws_prod_st = wb.Worksheets("09_Product_Master")
    ws_prod_st.Range("A6:G6").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws_prod_st.Range("A6:G6").Font.Color = bgr(DEEP_SLATE)
    ws_prod_st.Range("A6:G6").Font.Bold = True
    set_grid_borders(ws_prod_st.Range("A7:G8"), BORDER_SLATE, weight=2)

    ws_exp = wb.Worksheets("05_Bill_Explorer")
    ws_exp.Range("A9:C9").Interior.Color = bgr(PEARL_SLATE)
    ws_exp.Range("A9:C9").Font.Color = bgr(DEEP_SLATE)
    ws_exp.Range("A9:C9").Font.Bold = True
    ws_exp.Range("E9:K9").Interior.Color = bgr(PEARL_SLATE)
    ws_exp.Range("E9:K9").Font.Color = bgr(DEEP_SLATE)
    ws_exp.Range("E9:K9").Font.Bold = True
    ws_exp.Range("B7").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws_exp.Range("B7").Font.Color = bgr(BUILDX_ORANGE)
    ws_exp.Range("B7").Font.Bold = True
    set_outer_border(ws_exp.Range("B7"), BUILDX_ORANGE, weight=2)
    ws_exp.Range("C7:D7").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws_exp.Range("C7:D7").Font.Color = bgr(BUILDX_ORANGE)
    ws_exp.Range("C7:D7").Font.Bold = True
    set_outer_border(ws_exp.Range("C7:D7"), BUILDX_ORANGE, weight=2)


def _shift_addr_cols(addr: str, offset: int) -> str:
    """Shift Excel A1-style column letters inside an address/range string by +offset columns."""
    if offset == 0:
        return addr

    def _col_to_idx(c_str: str) -> int:
        res = 0
        for ch in c_str.upper():
            res = res * 26 + (ord(ch) - 64)
        return res

    def _idx_to_col(idx: int) -> str:
        out = ""
        while idx > 0:
            idx, rem = divmod(idx - 1, 26)
            out = chr(65 + rem) + out
        return out

    return re.sub(
        r"(\$?)([A-Z]+)(\$?\d*)",
        lambda m: f"{m.group(1)}{_idx_to_col(_col_to_idx(m.group(2)) + offset)}{m.group(3)}",
        addr,
    )


def _apply_memo_totals_borders(ws_memo, col_off: int = 0) -> None:
    """Apply continuous, enterprise-aligned monochrome borders to 03_Credit_Memo Totals, Less / Discount & IT % block."""
    def _r(a: str):
        return ws_memo.Range(_shift_addr_cols(a, col_off))

    def _edge(rng, edge: int, hex_color: str, line_style: int = 1, weight: int = 2) -> None:
        b = rng.Borders(edge)
        b.LineStyle = line_style
        b.Weight = weight
        b.Color = bgr(hex_color)

    for edge in (7, 8, 9, 10, 11, 12):
        try:
            _r("A35:K39").Borders(edge).LineStyle = -4142
        except Exception:
            pass

    set_outer_border(_r("A35:G39"), BORDER_SLATE, weight=2)
    _edge(_r("A35:G35"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    set_outer_border(_r("H35:K39"), BORDER_SLATE, weight=2)
    for r_num in (35, 36, 37, 38):
        _edge(_r(f"H{r_num}:K{r_num}"), 9, PRINT_BORDER_200, line_style=1, weight=2)
    _edge(_r("I35:I39"), 10, PRINT_BORDER_200, line_style=1, weight=2)
    _edge(_r("H39:K39"), 8, PURE_BLACK, line_style=1, weight=-4138)
    _edge(_r("H39:K39"), 9, PURE_BLACK, line_style=-4119, weight=4)

    # Continuous uniform top rule across Totals block
    _edge(_r("A35:K35"), 8, PURE_BLACK, line_style=1, weight=-4138)


def _apply_memo_cell_padding(ws_memo, col_off: int = 0) -> None:
    """Enforce IndentLevel=1 on all left/right aligned text & numbers in print grid and IndentLevel=0 on centered cells."""
    for addr in (
        "A10:F15", "H10:I15", "A17:K17",
        "B19:G34", "A35:B35", "A36:G39",
        "H35:I39", "A41:G45", "A47:K48",
    ):
        ws_memo.Range(_shift_addr_cols(addr, col_off)).IndentLevel = 1
    for addr in ("J11:K15", "H19:K34", "E35:G35", "I36:I37", "J35:K39"):
        ws_memo.Range(_shift_addr_cols(addr, col_off)).IndentLevel = 1
    for addr in ("C3:I6", "A8:K8", "A19:A34", "C35:D35", "I44:K45", "A49:K49"):
        ws_memo.Range(_shift_addr_cols(addr, col_off)).IndentLevel = 0


def polish_printable_sheets(wb) -> None:
    """Apply International Enterprise-Grade Minimalist Monochrome styling to 03_Credit_Memo and 04_Topsheet."""
    excel_app = wb.Application

    def clear_borders(rng) -> None:
        for edge in (7, 8, 9, 10, 11, 12):
            try:
                rng.Borders(edge).LineStyle = -4142  # xlNone
            except Exception:
                pass

    def set_edge(rng, edge: int, hex_color: str, line_style: int = 1, weight: int = 2) -> None:
        b = rng.Borders(edge)
        b.LineStyle = line_style
        b.Weight = weight
        b.Color = bgr(hex_color)

    # -----------------------------------------------------------------------
    # 1. 03_Credit_Memo (Print Area A3:K48 — 2050-Ready Modern Enterprise Monochrome)
    # -----------------------------------------------------------------------
    ws_memo = wb.Worksheets("03_Credit_Memo")
    ws_memo.UsedRange.Font.Name = "Calibri"

    memo_col_widths = {
        "A": 7.0, "B": 13.0, "C": 10.0, "D": 10.0, "E": 13.0, "F": 9.0,
        "G": 11.0, "H": 10.5, "I": 13.0, "J": 13.0, "K": 12.0, "L": 13.0,
    }
    for col_l, col_w in memo_col_widths.items():
        ws_memo.Columns(col_l).ColumnWidth = col_w

    pa_memo = ws_memo.Range("A3:K49")
    clear_borders(pa_memo)
    pa_memo.Interior.Color = bgr(PURE_WHITE)
    pa_memo.Font.Name = "Calibri"
    pa_memo.Font.Color = bgr(PURE_BLACK)

    # Header Band (A3:K6): Left-aligned SBFS Logo (A3:B6) + Right Logo slot (J3:K6) w/ dividers; C3:I6 centered 4-tier corporate identity
    ws_memo.Rows(3).RowHeight = 23.0
    ws_memo.Rows(4).RowHeight = 17.0
    ws_memo.Rows(5).RowHeight = 18.0
    ws_memo.Rows(6).RowHeight = 27.0
    ws_memo.Range("A3:K6").UnMerge()
    ws_memo.Range("A3:B6").ClearContents()
    ws_memo.Range("J3:K6").ClearContents()
    set_edge(ws_memo.Range("B3:B6"), 10, BORDER_SLATE, line_style=1, weight=2)  # Crisp left logo divider
    set_edge(ws_memo.Range("J3:J6"), 7, BORDER_SLATE, line_style=1, weight=2)   # Crisp right logo divider

    ws_memo.Range("C3:I3").Merge()
    ws_memo.Range("C3").Formula = '=IFERROR(INDEX(Settings!$C$43:$C$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C6)'
    ws_memo.Range("C3:I3").Font.Size = 15.5
    ws_memo.Range("C3:I3").Font.Bold = True
    ws_memo.Range("C3:I3").Font.Italic = False
    ws_memo.Range("C3:I3").Font.Color = bgr(PURE_BLACK)
    ws_memo.Range("C3:I3").WrapText = False
    ws_memo.Range("C3:I3").HorizontalAlignment = -4108
    ws_memo.Range("C3:I3").VerticalAlignment = -4108
    ws_memo.Range("C3").IndentLevel = 0

    ws_memo.Range("C4:I4").Merge()
    ws_memo.Range("C4").Formula = '=IF(TRIM(Settings!C18)="","",Settings!C18)'
    ws_memo.Range("C4:I4").Font.Size = 10.5
    ws_memo.Range("C4:I4").Font.Bold = True
    ws_memo.Range("C4:I4").Font.Italic = True
    ws_memo.Range("C4:I4").Font.Color = bgr("#1E293B")
    ws_memo.Range("C4:I4").WrapText = False
    ws_memo.Range("C4:I4").HorizontalAlignment = -4108
    ws_memo.Range("C4:I4").VerticalAlignment = -4108
    ws_memo.Range("C4").IndentLevel = 0

    ws_memo.Range("C5:I5").Merge()
    ws_memo.Range("C5").Formula = '=IFERROR(INDEX(Settings!$D$43:$D$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C7)'
    ws_memo.Range("C5:I5").Font.Size = 10.0
    ws_memo.Range("C5:I5").Font.Bold = False
    ws_memo.Range("C5:I5").Font.Color = bgr("#334155")
    ws_memo.Range("C5:I5").WrapText = True
    ws_memo.Range("C5:I5").HorizontalAlignment = -4108
    ws_memo.Range("C5:I5").VerticalAlignment = -4108
    ws_memo.Range("C5").IndentLevel = 0

    ws_memo.Range("C6:I6").Merge()
    ws_memo.Range("C6").Formula = '=IFERROR(INDEX(Settings!$E$43:$E$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C8&"  |  "&Settings!C9&CHAR(10)&"TIN: "&Settings!C10&"  •  BIN: "&Settings!C11&IF(TRIM(Settings!C19)<>"","  •  Trade License: "&Settings!C19,""))'
    ws_memo.Range("C6:I6").Font.Size = 9.0
    ws_memo.Range("C6:I6").Font.Bold = False
    ws_memo.Range("C6:I6").Font.Color = bgr("#475569")
    ws_memo.Range("C6:I6").HorizontalAlignment = -4108
    ws_memo.Range("C6:I6").VerticalAlignment = -4108
    ws_memo.Range("C6:I6").WrapText = True
    ws_memo.Range("C6:I6").ShrinkToFit = False
    ws_memo.Range("C6").IndentLevel = 0
    set_edge(ws_memo.Range("A6:K6"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    ws_memo.Rows(7).RowHeight = 4.0
    ws_memo.Rows(8).RowHeight = 24.0
    ws_memo.Rows(9).RowHeight = 5.0

    ws_memo.Range("A8:K8").Merge()
    ws_memo.Range("A8").Value = "CREDIT MEMO"
    ws_memo.Range("A8:K8").Font.Size = 13.0
    ws_memo.Range("A8:K8").Font.Bold = True
    ws_memo.Range("A8:K8").Font.Color = bgr(PURE_BLACK)
    ws_memo.Range("A8:K8").HorizontalAlignment = -4108
    ws_memo.Range("A8:K8").VerticalAlignment = -4108
    set_edge(ws_memo.Range("A8:K8"), 9, PURE_BLACK, line_style=1, weight=-4138)

    # Balanced Equal-Height Party & Memo Cards (Rows 10:15)
    ws_memo.Rows(10).RowHeight = 20.0
    ws_memo.Range("A10").Value = "BILL TO"
    ws_memo.Range("A10:F10").Interior.Color = bgr("#F3F4F6")
    ws_memo.Range("A10:F10").Font.Size = 10.5
    ws_memo.Range("A10:F10").Font.Bold = True
    ws_memo.Range("A10:F10").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("A10:F10").HorizontalAlignment = -4131
    ws_memo.Range("A10:F10").VerticalAlignment = -4108
    ws_memo.Range("A10").IndentLevel = 1
    set_edge(ws_memo.Range("A10:F10"), 8, PURE_BLACK, line_style=1, weight=2)
    set_edge(ws_memo.Range("A10:F10"), 9, PURE_BLACK, line_style=1, weight=2)

    ws_memo.Range("H10").Value = "BILL DETAILS"
    ws_memo.Range("H10:K10").Interior.Color = bgr("#F3F4F6")
    ws_memo.Range("H10:K10").Font.Size = 10.5
    ws_memo.Range("H10:K10").Font.Bold = True
    ws_memo.Range("H10:K10").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("H10:K10").HorizontalAlignment = -4131
    ws_memo.Range("H10:K10").VerticalAlignment = -4108
    ws_memo.Range("H10").IndentLevel = 1
    set_edge(ws_memo.Range("H10:K10"), 8, PURE_BLACK, line_style=1, weight=2)
    set_edge(ws_memo.Range("H10:K10"), 9, PURE_BLACK, line_style=1, weight=2)

    left_labels = ((11, "Attn:"), (12, "Customer:"), (13, "Address:"), (14, "Phone:"), (15, "Issued By:"))
    for r_num, lbl in left_labels:
        ws_memo.Rows(r_num).RowHeight = 21.5
        ws_memo.Range(f"A{r_num}").Value = lbl
        lbl_rng = ws_memo.Range(f"A{r_num}:B{r_num}")
        lbl_rng.Font.Size = 10.5
        lbl_rng.Font.Bold = False
        lbl_rng.Font.Color = bgr(PRINT_GRAY_600)
        lbl_rng.HorizontalAlignment = -4131
        lbl_rng.VerticalAlignment = -4108
        ws_memo.Range(f"A{r_num}").IndentLevel = 1

        val_rng = ws_memo.Range(f"C{r_num}:F{r_num}")
        val_rng.Font.Size = 11.0
        val_rng.Font.Bold = (r_num == 12)
        val_rng.Font.Color = bgr(PURE_BLACK)
        val_rng.WrapText = True
        val_rng.HorizontalAlignment = -4131
        val_rng.VerticalAlignment = -4108
        val_rng.IndentLevel = 1
        set_edge(ws_memo.Range(f"A{r_num}:F{r_num}"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    for memo_row, master_col in ((11, "B"), (12, "C"), (13, "D"), (14, "E")):
        ws_memo.Range(f"C{memo_row}").Formula = (
            f'=IF(J11="","",IF(IFERROR(INDEX(\'08_Customer_Master\'!${master_col}$11:${master_col}$502,'
            f'MATCH(J11,\'08_Customer_Master\'!$A$11:$A$502,0)),"")="","",'
            f'INDEX(\'08_Customer_Master\'!${master_col}$11:${master_col}$502,'
            f'MATCH(J11,\'08_Customer_Master\'!$A$11:$A$502,0))))'
        )
    ws_memo.Range("C15").Formula = '=IFERROR(INDEX(Settings!$J$43:$J$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C12)'

    right_labels = ((11, "Customer ID:"), (12, "Memo No.:"), (13, "Bill Date:"), (14, "Bill Month:"), (15, "Vehicle No.:"))
    for r_num, lbl in right_labels:
        ws_memo.Range(f"H{r_num}").Value = lbl
        rl_rng = ws_memo.Range(f"H{r_num}:I{r_num}")
        rl_rng.Font.Size = 10.5
        rl_rng.Font.Bold = False
        rl_rng.Font.Color = bgr(PRINT_GRAY_600)
        rl_rng.HorizontalAlignment = -4131
        rl_rng.VerticalAlignment = -4108
        ws_memo.Range(f"H{r_num}").IndentLevel = 1

        rv_rng = ws_memo.Range(f"J{r_num}:K{r_num}")
        rv_rng.Font.Size = 11.0
        rv_rng.Font.Bold = True
        rv_rng.Font.Color = bgr(PURE_BLACK)
        rv_rng.WrapText = True
        rv_rng.HorizontalAlignment = -4152
        rv_rng.VerticalAlignment = -4108
        rv_rng.IndentLevel = 1
        set_edge(ws_memo.Range(f"H{r_num}:K{r_num}"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    set_outer_border(ws_memo.Range("A10:F15"), BORDER_SLATE, weight=2)
    set_outer_border(ws_memo.Range("H10:K15"), BORDER_SLATE, weight=2)
    ws_memo.Range("J11:K11").NumberFormat = "0"
    ws_memo.Range("J12:K12").NumberFormat = "@"
    ws_memo.Range("J13:K13").NumberFormat = "dd-mmm-yyyy"
    ws_memo.Range("J14:K14").NumberFormat = "General"
    ws_memo.Range("J15:K15").NumberFormat = "@"
    ws_memo.Range("J14").Formula = '=IF(J13="","",TEXT(J13,"mmmm yyyy"))'

    # Clean Subject Line (Row 17)
    ws_memo.Rows(16).RowHeight = 5.0
    ws_memo.Rows(17).RowHeight = 25.0
    ws_memo.Rows(18).RowHeight = 5.0

    ws_memo.Range("A17").Value = "Subject:"
    ws_memo.Range("A17:B17").Interior.Color = bgr("#F8FAFC")
    ws_memo.Range("A17:B17").Font.Size = 10.5
    ws_memo.Range("A17:B17").Font.Bold = True
    ws_memo.Range("A17:B17").Font.Color = bgr("#334155")
    ws_memo.Range("A17:B17").HorizontalAlignment = -4131
    ws_memo.Range("A17:B17").VerticalAlignment = -4108
    ws_memo.Range("A17").IndentLevel = 1

    subj_rng = ws_memo.Range("C17:K17")
    ws_memo.Range("C17").Formula = (
        '=IF(TRIM(J15)="","Bill of fuel & lubricants supplied to your motor vehicle(s)",'
        '"Bill of fuel & lubricants supplied to your motor vehicle (Vehicle No: "&TRIM(J15)&")")'
    )
    subj_rng.Font.Size = 11.0
    subj_rng.Font.Bold = True
    subj_rng.Font.Color = bgr(PURE_BLACK)
    subj_rng.HorizontalAlignment = -4131
    subj_rng.VerticalAlignment = -4108
    subj_rng.WrapText = True
    ws_memo.Range("C17").IndentLevel = 1
    set_edge(ws_memo.Range("A17:K17"), 8, BORDER_SLATE, line_style=1, weight=2)
    set_edge(ws_memo.Range("A17:K17"), 9, BORDER_SLATE, line_style=1, weight=2)

    # Modern Enterprise Item Table (Rows 19:34) — continuous outer box & column dividers down to Total row
    ws_memo.Rows(19).RowHeight = 25.0
    ws_memo.Range("A19:K19").Interior.Color = bgr("#F3F4F6")
    item_headers = (
        ("A19", "CODE", -4108, 0),
        ("B19:D19", "ITEM / PRODUCT", -4131, 1),
        ("E19:G19", "DESCRIPTION", -4131, 1),
        ("H19", "QTY", -4152, 1),
        ("I19", "UNIT PRICE", -4152, 1),
        ("J19:K19", "AMOUNT", -4152, 1),
    )
    for addr, htxt, halign, hind in item_headers:
        top_cell = addr.split(":")[0]
        ws_memo.Range(top_cell).Value = htxt
        hr = ws_memo.Range(addr)
        hr.Font.Size = 11.0
        hr.Font.Bold = True
        hr.Font.Color = bgr(PURE_BLACK)
        hr.HorizontalAlignment = halign
        hr.VerticalAlignment = -4108
        hr.IndentLevel = hind

    for r_num in range(20, 35):
        ws_memo.Rows(r_num).RowHeight = 19.5
        ws_memo.Range(f"A{r_num}").NumberFormat = "0"
        ws_memo.Range(f"A{r_num}").HorizontalAlignment = -4108
        ws_memo.Range(f"A{r_num}").IndentLevel = 0
        ws_memo.Range(f"A{r_num}").Font.Size = 11.0
        ws_memo.Range(f"A{r_num}").Font.Color = bgr(PRINT_GRAY_600)

        ws_memo.Range(f"B{r_num}:D{r_num}").HorizontalAlignment = -4131
        ws_memo.Range(f"B{r_num}:D{r_num}").IndentLevel = 1
        ws_memo.Range(f"B{r_num}:D{r_num}").Font.Size = 11.0
        ws_memo.Range(f"B{r_num}:D{r_num}").Font.Bold = False
        ws_memo.Range(f"B{r_num}:D{r_num}").Font.Color = bgr(PURE_BLACK)
        ws_memo.Range(f"B{r_num}:D{r_num}").WrapText = True

        ws_memo.Range(f"E{r_num}:G{r_num}").HorizontalAlignment = -4131
        ws_memo.Range(f"E{r_num}:G{r_num}").IndentLevel = 1
        ws_memo.Range(f"E{r_num}:G{r_num}").Font.Size = 11.0
        ws_memo.Range(f"E{r_num}:G{r_num}").Font.Bold = False
        ws_memo.Range(f"E{r_num}:G{r_num}").Font.Color = bgr("#374151")
        ws_memo.Range(f"E{r_num}:G{r_num}").WrapText = True

        ws_memo.Range(f"H{r_num}:I{r_num}").NumberFormat = "#,##0.00"
        ws_memo.Range(f"H{r_num}:I{r_num}").HorizontalAlignment = -4152
        ws_memo.Range(f"H{r_num}").IndentLevel = 1
        ws_memo.Range(f"I{r_num}").IndentLevel = 1
        ws_memo.Range(f"H{r_num}:I{r_num}").Font.Size = 11.0
        ws_memo.Range(f"H{r_num}:I{r_num}").Font.Bold = False
        ws_memo.Range(f"H{r_num}:I{r_num}").Font.Color = bgr(PURE_BLACK)

        ws_memo.Range(f"J{r_num}:K{r_num}").NumberFormat = "#,##0.00"
        ws_memo.Range(f"J{r_num}:K{r_num}").HorizontalAlignment = -4152
        ws_memo.Range(f"J{r_num}:K{r_num}").IndentLevel = 1
        ws_memo.Range(f"J{r_num}:K{r_num}").Font.Size = 11.0
        ws_memo.Range(f"J{r_num}:K{r_num}").Font.Bold = True
        ws_memo.Range(f"J{r_num}:K{r_num}").Font.Color = bgr(PURE_BLACK)

        ws_memo.Range(f"A{r_num}:K{r_num}").VerticalAlignment = -4108
        if r_num < 34:
            if str(ws_memo.Cells(r_num, 2).Value or "").strip() != "":
                set_edge(ws_memo.Range(f"A{r_num}:K{r_num}"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    set_edge(ws_memo.Range("A19:K19"), 8, PURE_BLACK, line_style=1, weight=-4138)
    set_edge(ws_memo.Range("A19:K19"), 9, PURE_BLACK, line_style=1, weight=-4138)
    set_edge(ws_memo.Range("A19:A34"), 7, DEEP_SLATE, line_style=1, weight=2)
    set_edge(ws_memo.Range("K19:K34"), 10, DEEP_SLATE, line_style=1, weight=2)
    for div_col in ("A", "D", "G", "H", "I"):
        set_edge(ws_memo.Range(f"{div_col}19:{div_col}34"), 10, DEEP_SLATE, line_style=1, weight=2)
    set_edge(ws_memo.Range("A34:K34"), 9, PURE_BLACK, line_style=1, weight=-4138)

    # Consolidated Summary & Totals Section (Rows 35:39 incl. auto-hiding Row 38 Discount)
    ws_memo.Rows(35).RowHeight = 20.0
    ws_memo.Rows(36).RowHeight = 19.5
    ws_memo.Rows(37).RowHeight = 19.5
    ws_memo.Rows(38).RowHeight = 19.5
    ws_memo.Rows(39).RowHeight = 23.5
    ws_memo.Range("A36:K49").UnMerge()
    ws_memo.Range("A36:K49").ClearContents()

    ws_memo.Range("A35:G35").Interior.Color = bgr("#F8FAFC")
    ws_memo.Range("A35").Value = "Total Indent:"
    ws_memo.Range("A35:B35").Font.Size = 10.5
    ws_memo.Range("A35:B35").Font.Bold = True
    ws_memo.Range("A35:B35").Font.Color = bgr(PRINT_GRAY_600)
    ws_memo.Range("A35:B35").HorizontalAlignment = -4131
    ws_memo.Range("A35").IndentLevel = 1

    ws_memo.Range("C35:D35").NumberFormat = "#,##0"
    ws_memo.Range("C35:D35").Font.Size = 11.0
    ws_memo.Range("C35:D35").Font.Bold = True
    ws_memo.Range("C35:D35").Font.Color = bgr(PURE_BLACK)
    ws_memo.Range("C35:D35").HorizontalAlignment = -4108

    ws_memo.Range("E35").Value = "Total Qty:"
    ws_memo.Range("E35:F35").Font.Size = 10.5
    ws_memo.Range("E35:F35").Font.Bold = True
    ws_memo.Range("E35:F35").Font.Color = bgr(PRINT_GRAY_600)
    ws_memo.Range("E35:F35").HorizontalAlignment = -4152
    ws_memo.Range("E35:F35").IndentLevel = 1

    ws_memo.Range("G35").Formula = "=SUM(H20:H34)"
    ws_memo.Range("G35").NumberFormat = "#,##0.00"
    ws_memo.Range("G35").Font.Size = 11.0
    ws_memo.Range("G35").Font.Bold = True
    ws_memo.Range("G35").Font.Color = bgr(PURE_BLACK)
    ws_memo.Range("G35").HorizontalAlignment = -4152
    ws_memo.Range("G35").IndentLevel = 1
    ws_memo.Range("A35:G35").VerticalAlignment = -4108
    ws_memo.Range("C35:D35").IndentLevel = 0
    set_edge(ws_memo.Range("A35:G35"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    ws_memo.Range("A36:B39").Merge()
    ws_memo.Range("A36").Value = "Amount in Words:"
    ws_memo.Range("A36:B39").Font.Size = 10.0
    ws_memo.Range("A36:B39").Font.Bold = True
    ws_memo.Range("A36:B39").Font.Color = bgr(PRINT_GRAY_600)
    ws_memo.Range("A36:B39").HorizontalAlignment = -4131
    ws_memo.Range("A36:B39").VerticalAlignment = -4160
    ws_memo.Range("A36:B39").IndentLevel = 1

    ws_memo.Range("C36:G39").Merge()
    ws_memo.Range("C36").Formula = '=IF(J39>0, SpellTaka(J39), "")'
    words_rng = ws_memo.Range("C36:G39")
    words_rng.Font.Size = 10.5
    words_rng.Font.Bold = False
    words_rng.Font.Italic = True
    words_rng.Font.Color = bgr(PURE_BLACK)
    words_rng.HorizontalAlignment = -4131
    words_rng.VerticalAlignment = -4160
    words_rng.WrapText = True
    words_rng.IndentLevel = 1
    set_outer_border(ws_memo.Range("A35:G39"), BORDER_SLATE, weight=2)

    for r_num in (35, 36, 37, 38):
        lbl_r = ws_memo.Range(f"H{r_num}:I{r_num}")
        lbl_r.Font.Size = 11.0
        lbl_r.Font.Bold = (r_num == 35)
        lbl_r.Font.Color = bgr(PURE_BLACK if r_num == 35 else "#334155")
        lbl_r.HorizontalAlignment = -4131
        lbl_r.VerticalAlignment = -4108
        ws_memo.Range(f"H{r_num}:I{r_num}").IndentLevel = 1
        if r_num in (36, 37):
            ws_memo.Range(f"I{r_num}").HorizontalAlignment = -4152
            ws_memo.Range(f"I{r_num}").IndentLevel = 1
            ws_memo.Range(f"I{r_num}").Font.Size = 11.0
            ws_memo.Range(f"I{r_num}").Font.Color = bgr("#334155")
        ws_memo.Range(f"J{r_num}:K{r_num}").Merge()
        val_r = ws_memo.Range(f"J{r_num}:K{r_num}")
        val_r.NumberFormat = "#,##0.00"
        val_r.Font.Size = 11.0
        val_r.Font.Bold = (r_num == 35)
        val_r.Font.Color = bgr(PURE_BLACK)
        val_r.HorizontalAlignment = -4152
        val_r.VerticalAlignment = -4108
        val_r.IndentLevel = 1
        set_edge(ws_memo.Range(f"H{r_num}:K{r_num}"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    ws_memo.Range("H35").Value = "Subtotal:"
    ws_memo.Range("H36").Value = "VAT %:"
    ws_memo.Range("H37").Value = "IT %:"
    ws_memo.Range("H38:I38").Merge()
    ws_memo.Range("H38").Value = "Discount:"
    ws_memo.Range("H38:I38").WrapText = False
    ws_memo.Range("H38:I38").IndentLevel = 1
    ws_memo.Range("I36:I37").NumberFormat = "0.0%"
    ws_memo.Range("H39:I39").Merge()
    ws_memo.Range("H39").Value = "GRAND TOTAL:"
    ws_memo.Range("J39:K39").Merge()
    ws_memo.Range("J35").Formula = "=ROUND(SUM(J20:J34),2)"
    ws_memo.Range("J36").Formula = "=ROUND(J35*I36,2)"
    ws_memo.Range("J37").Formula = "=ROUND(J35*I37,2)"
    ws_memo.Range("J38").Formula = "=ROUND(MAX(0,N(O43)),2)"
    ws_memo.Range("J39").Formula = "=ROUND(MAX(0,J35+J36+J37-J38),2)"

    gt_rng = ws_memo.Range("H39:K39")
    gt_rng.Interior.Color = bgr("#F3F4F6")
    gt_rng.Font.Size = 12.0
    gt_rng.Font.Bold = True
    gt_rng.Font.Color = bgr(PURE_BLACK)
    ws_memo.Range("H39:I39").HorizontalAlignment = -4131
    ws_memo.Range("H39:I39").IndentLevel = 1
    ws_memo.Range("J39:K39").HorizontalAlignment = -4152
    ws_memo.Range("J39:K39").IndentLevel = 1
    ws_memo.Range("J39:K39").NumberFormat = "#,##0.00"
    gt_rng.VerticalAlignment = -4108
    _apply_memo_totals_borders(ws_memo)

    # Bank Details Card (A41:G45) & Compact Single-Cell Signature Block (I44:K45 w/ wet-sign + rubber stamp space above)
    ws_memo.Rows(40).RowHeight = 7.0
    ws_memo.Rows(41).RowHeight = 20.0
    ws_memo.Range("A41:G41").Merge()
    ws_memo.Range("A41").Value = "PAYMENT / BANK DETAILS"
    ws_memo.Range("A41:G41").Interior.Color = bgr("#F3F4F6")
    ws_memo.Range("A41:G41").Font.Size = 10.5
    ws_memo.Range("A41:G41").Font.Bold = True
    ws_memo.Range("A41:G41").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("A41:G41").HorizontalAlignment = -4131
    ws_memo.Range("A41:G41").VerticalAlignment = -4108
    ws_memo.Range("A41").IndentLevel = 1
    set_edge(ws_memo.Range("A41:G41"), 9, PURE_BLACK, line_style=1, weight=2)

    bank_labels = {
        42: "Account Name",
        43: "Account No.",
        44: "Bank & Branch",
        45: "Routing No.",
    }
    bank_heights = {42: 20.0, 43: 21.0, 44: 26.0, 45: 23.0}
    for r_num in (42, 43, 44, 45):
        ws_memo.Rows(r_num).RowHeight = bank_heights[r_num]
        ws_memo.Range(f"A{r_num}:B{r_num}").Merge()
        ws_memo.Range(f"A{r_num}").Value = bank_labels[r_num]
        ws_memo.Range(f"A{r_num}:B{r_num}").Font.Size = 11.0
        ws_memo.Range(f"A{r_num}:B{r_num}").Font.Bold = False
        ws_memo.Range(f"A{r_num}:B{r_num}").Font.Color = bgr(PRINT_GRAY_600)
        ws_memo.Range(f"A{r_num}:B{r_num}").HorizontalAlignment = -4131
        ws_memo.Range(f"A{r_num}:B{r_num}").VerticalAlignment = -4108
        ws_memo.Range(f"A{r_num}").IndentLevel = 1

        ws_memo.Range(f"C{r_num}:G{r_num}").Merge()
        ws_memo.Range(f"C{r_num}:G{r_num}").Font.Size = 11.0
        ws_memo.Range(f"C{r_num}:G{r_num}").Font.Bold = (r_num == 43)
        ws_memo.Range(f"C{r_num}:G{r_num}").Font.Color = bgr(PURE_BLACK)
        ws_memo.Range(f"C{r_num}:G{r_num}").HorizontalAlignment = -4131
        ws_memo.Range(f"C{r_num}:G{r_num}").VerticalAlignment = -4108
        ws_memo.Range(f"C{r_num}:G{r_num}").WrapText = True
        ws_memo.Range(f"C{r_num}:G{r_num}").IndentLevel = 1
        if r_num < 45:
            set_edge(ws_memo.Range(f"A{r_num}:G{r_num}"), 9, PRINT_BORDER_200, line_style=1, weight=2)

    set_outer_border(ws_memo.Range("A41:G45"), BORDER_SLATE, weight=2)

    ws_memo.Range("C42").Formula = '=IFERROR(INDEX(Settings!$F$43:$F$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C13)'
    ws_memo.Range("C43").Formula = '=IFERROR(INDEX(Settings!$G$43:$G$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C14)'
    ws_memo.Range("C44").Formula = '=IFERROR(INDEX(Settings!$H$43:$H$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C15)'
    ws_memo.Range("C45").Formula = '=IFERROR(INDEX(Settings!$I$43:$I$50,MATCH($O$37,Settings!$B$43:$B$50,0)),Settings!C16)'

    # Compact single merged dynamic signature cell (I44:K45) aligned beside bottom 2 bank rows, leaving I41:K43 empty for stamp/wet-sign
    ws_memo.Range("I41:K45").UnMerge()
    ws_memo.Range("I41:K45").ClearContents()
    clear_borders(ws_memo.Range("I41:K45"))

    ws_memo.Range("I44:K45").Merge()
    ws_memo.Range("I44").Formula = (
        '=IF(TRIM(Settings!$C$32)="","Authorized Signature",'
        'TRIM(Settings!$C$32)'
        '&IF(TRIM(Settings!$C$33)="","",CHAR(10)&TRIM(Settings!$C$33))'
        '&IF(TRIM(Settings!$C$34)="","",CHAR(10)&"Mob: "&TRIM(Settings!$C$34)))'
    )
    sig_rng = ws_memo.Range("I44:K45")
    sig_rng.Font.Size = 10.5
    sig_rng.Font.Bold = True
    sig_rng.Font.Color = bgr(PURE_BLACK)
    sig_rng.HorizontalAlignment = -4108
    sig_rng.VerticalAlignment = -4160  # xlTop (compact directly beneath top signature rule)
    sig_rng.WrapText = True
    sig_rng.IndentLevel = 0
    set_edge(sig_rng, 8, PURE_BLACK, line_style=1, weight=-4138)

    # Clean Note & Compact Thank-You / Version Footer (Rows 47:49) inside PrintArea
    ws_memo.Rows(46).RowHeight = 5.0
    ws_memo.Rows(47).RowHeight = 16.0
    ws_memo.Rows(48).RowHeight = 16.0
    ws_memo.Rows(49).RowHeight = 18.5
    ws_memo.Range("A47:K48").Merge()
    ws_memo.Range("A47").Formula = "=Settings!C17"
    note_rng = ws_memo.Range("A47:K48")
    note_rng.Font.Size = 9.0
    note_rng.Font.Bold = False
    note_rng.Font.Italic = True
    note_rng.Font.Color = bgr(PRINT_GRAY_600)
    note_rng.HorizontalAlignment = -4131
    note_rng.VerticalAlignment = -4108
    note_rng.WrapText = True
    note_rng.IndentLevel = 1
    set_edge(ws_memo.Range("A47:K48"), 8, BORDER_SLATE, line_style=1, weight=2)

    ws_memo.Range("A49:K49").Merge()
    ws_memo.Range("A49").Formula = '="Thank you for your business with "&C3&"   •   "&Settings!C21'
    ws_memo.Range("A49:K49").Font.Size = 9.0
    ws_memo.Range("A49:K49").Font.Bold = True
    ws_memo.Range("A49:K49").Font.Italic = False
    ws_memo.Range("A49:K49").Font.Color = bgr(PURE_BLACK)
    ws_memo.Range("A49:K49").HorizontalAlignment = -4108
    ws_memo.Range("A49:K49").VerticalAlignment = -4108
    ws_memo.Range("A49:K49").IndentLevel = 0
    set_edge(ws_memo.Range("A49:K49"), 8, PRINT_BORDER_200, line_style=1, weight=2)
    _apply_memo_cell_padding(ws_memo)

    # Tight A4 Portrait Print Margins (near 95%-100% scale)
    ps_m = ws_memo.PageSetup
    ps_m.PrintArea = "$A$3:$K$49"
    ps_m.PaperSize = 9
    ps_m.Orientation = 1
    ps_m.Zoom = False
    ps_m.FitToPagesWide = 1
    ps_m.FitToPagesTall = 1
    ps_m.CenterHorizontally = True
    ps_m.BlackAndWhite = True
    ps_m.LeftMargin = excel_app.InchesToPoints(0.30)
    ps_m.RightMargin = excel_app.InchesToPoints(0.30)
    ps_m.TopMargin = excel_app.InchesToPoints(0.35)
    ps_m.BottomMargin = excel_app.InchesToPoints(0.35)
    ps_m.HeaderMargin = excel_app.InchesToPoints(0.15)
    ps_m.FooterMargin = excel_app.InchesToPoints(0.15)
    ps_m.LeftFooter = ""
    ps_m.RightFooter = ""
    ps_m.CenterFooter = (
        '&"Calibri,Italic"&9'
        f"Copyright © {SOFTWARE_NAME}  •  "
        f"{SOFTWARE_SUBTITLE}  •  "
        "Developed by Md. Sohel Rana  •  "
        "WhatsApp: 01711-370852"
    )

    # Non-print Automation Panel M3:P19 — Light Pearl Slate & Clean Status/Next-Memo Rows
    ws_memo.Range("M3:P4").Interior.Color = bgr(PEARL_SLATE)
    ws_memo.Range("M3:P4").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("M3:P4").Font.Bold = True
    set_edge(ws_memo.Range("M4:P4"), 9, BUILDX_ORANGE, line_style=1, weight=-4138)

    # Clear legacy rows M5:P18 before rebuilding Mode (Row 5), Next Memo (Row 6), and floating buttons (Rows 8..17)
    panel_body = ws_memo.Range("M5:P18")
    panel_body.UnMerge()
    panel_body.ClearContents()
    panel_body.Interior.Pattern = -4142
    clear_borders(panel_body)

    # Keep header row heights (Rows 5-6 = 20pt / 26pt) intact so wrapped Contact/BIN lines never clip!

    ws_memo.Range("M5:N5").Merge()
    ws_memo.Range("M5").Value = "Mode:"
    ws_memo.Range("M5").Font.Size = 8.5
    ws_memo.Range("M5").Font.Bold = True
    ws_memo.Range("M5").Font.Color = bgr(MUTED_SLATE)
    ws_memo.Range("M5:N5").Interior.Color = bgr(PEARL_SLATE)
    ws_memo.Range("O5:P5").Merge()
    ws_memo.Range("O5").Formula = '=IF(COUNTIF(\'06_Bill_Register\'!$A$7:$A$5002,J12)>0,"EDIT MODE","NEW BILL")'
    ws_memo.Range("O5").Font.Size = 8.5
    ws_memo.Range("O5").Font.Bold = True
    ws_memo.Range("O5").HorizontalAlignment = -4108
    set_grid_borders(ws_memo.Range("M5:P5"), BORDER_SLATE, weight=2)

    ws_memo.Range("M6:N6").Merge()
    ws_memo.Range("M6").Value = "Next Auto Memo:"
    ws_memo.Range("M6").Font.Size = 8.5
    ws_memo.Range("M6").Font.Bold = True
    ws_memo.Range("M6").Font.Color = bgr(MUTED_SLATE)
    ws_memo.Range("M6:N6").Interior.Color = bgr(PEARL_SLATE)
    ws_memo.Range("O6:P6").Merge()
    ws_memo.Range("O6").Formula = '="SB-"&TEXT(TODAY(),"yyyymm")&"-"&TEXT(COUNTA(\'06_Bill_Register\'!$A$7:$A$5002)+1,"000")'
    ws_memo.Range("O6").Font.Size = 8.5
    ws_memo.Range("O6").Font.Bold = True
    ws_memo.Range("O6").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("O6").HorizontalAlignment = -4108
    ws_memo.Range("O6:P6").Interior.Color = bgr(PURE_WHITE)
    set_grid_borders(ws_memo.Range("M6:P6"), BORDER_SLATE, weight=2)

    ws_memo.Rows(7).RowHeight = 15.0
    ws_memo.Range("M7:N7").Merge()
    ws_memo.Range("M7").Value = "Daily Log Ref:"
    ws_memo.Range("M7").Font.Size = 8.0
    ws_memo.Range("M7").Font.Bold = True
    ws_memo.Range("M7").Font.Color = bgr(MUTED_SLATE)
    ws_memo.Range("M7:N7").Interior.Color = bgr(PEARL_SLATE)
    ws_memo.Range("O7:P7").Merge()
    ws_memo.Range("O7").Value = ""
    ws_memo.Range("O7").Font.Size = 7.5
    ws_memo.Range("O7").Font.Color = bgr(MUTED_SLATE)
    ws_memo.Range("O7").HorizontalAlignment = -4108
    ws_memo.Range("O7:P7").Interior.Color = bgr(PURE_WHITE)
    set_grid_borders(ws_memo.Range("M7:P7"), BORDER_SLATE, weight=2)

    ws_memo.Range("M19:N19").Interior.Color = bgr(COOL_SLATE)
    ws_memo.Range("M19:N19").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("M19:N19").Font.Bold = True
    set_grid_borders(ws_memo.Range("M19:N34"), BORDER_SLATE, weight=2)

    # Non-Print Line Editor Card (O19:P34 — strictly outside PrintArea A3:K48)
    le_panel = ws_memo.Range("O19:P34")
    le_panel.UnMerge()
    le_panel.ClearContents()
    clear_borders(le_panel)
    le_panel.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(le_panel)

    ws_memo.Range("O19:P19").Merge()
    ws_memo.Range("O19").Value = "LINE EDITOR"
    ws_memo.Range("O19").Font.Size = 8.5
    ws_memo.Range("O19").Font.Bold = True
    ws_memo.Range("O19").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("O19").HorizontalAlignment = -4108
    ws_memo.Range("O19").VerticalAlignment = -4108
    ws_memo.Range("O19:P19").Interior.Color = bgr(COOL_SLATE)
    set_edge(ws_memo.Range("O19:P19"), 9, BUILDX_ORANGE, line_style=1, weight=-4138)

    ws_memo.Range("O30:P34").Merge()
    ws_memo.Range("O30").Value = "Tip: Double-click any item row (20-34) or use these buttons to Edit, Delete, or Reorder lines."
    ws_memo.Range("O30").Font.Size = 7.5
    ws_memo.Range("O30").Font.Italic = True
    ws_memo.Range("O30").Font.Color = bgr(MUTED_SLATE)
    ws_memo.Range("O30").WrapText = True
    ws_memo.Range("O30").HorizontalAlignment = -4108
    ws_memo.Range("O30").VerticalAlignment = -4108

    # Non-Print Business Owner Multi-Account Selector Panel (M35:P41 — strictly outside A3:K48)
    acc_panel = ws_memo.Range("M35:P48")
    acc_panel.UnMerge()
    acc_panel.ClearContents()
    clear_borders(acc_panel)
    ws_memo.Range("M35:P41").Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(ws_memo.Range("M35:P41"))

    ws_memo.Range("M35:P35").Merge()
    ws_memo.Range("M35").Value = "BILL OWNER ACCOUNT"
    ws_memo.Range("M35").Font.Size = 9.0
    ws_memo.Range("M35").Font.Bold = True
    ws_memo.Range("M35").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("M35").HorizontalAlignment = -4108
    ws_memo.Range("M35").VerticalAlignment = -4108
    ws_memo.Range("M35:P35").Interior.Color = bgr(COOL_SLATE)
    set_edge(ws_memo.Range("M35:P35"), 9, BUILDX_ORANGE, line_style=1, weight=-4138)

    # Row 36: Space for Select Owner Account 3D button
    ws_memo.Range("M36:P36").Interior.Color = bgr(PEARL_SLATE)

    ws_memo.Range("M37:N37").Merge()
    ws_memo.Range("M37").Value = "Active Owner ID:"
    ws_memo.Range("M37").Font.Size = 8.0
    ws_memo.Range("M37").Font.Bold = True
    ws_memo.Range("M37").Font.Color = bgr(MUTED_SLATE)
    ws_memo.Range("M37:N37").Interior.Color = bgr(PEARL_SLATE)
    ws_memo.Range("O37:P37").Merge()
    ws_memo.Range("O37").NumberFormat = "@"
    ws_memo.Range("O37").Value = "ACC-01"
    ws_memo.Range("O37").Font.Size = 8.5
    ws_memo.Range("O37").Font.Bold = True
    ws_memo.Range("O37").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("O37").HorizontalAlignment = -4108
    val_o37 = ws_memo.Range("O37").Validation
    val_o37.Delete()
    val_o37.Add(Type=3, AlertStyle=2, Operator=1, Formula1="=Settings!$B$43:$B$50")
    val_o37.IgnoreBlank = True
    val_o37.InCellDropdown = True
    set_grid_borders(ws_memo.Range("M37:P37"), BORDER_SLATE, weight=2)

    ws_memo.Range("M38:N38").Merge()
    ws_memo.Range("M38").Value = "Owner Accounts:"
    ws_memo.Range("M38").Font.Size = 8.0
    ws_memo.Range("M38").Font.Bold = True
    ws_memo.Range("M38").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("M38:N38").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    ws_memo.Range("O38:P38").Merge()
    ws_memo.Range("O38").Value = "3 Owner Accounts"
    ws_memo.Range("O38").Font.Size = 8.0
    ws_memo.Range("O38").Font.Bold = True
    ws_memo.Range("O38").Font.Color = bgr(BUILDX_ORANGE)
    ws_memo.Range("O38").HorizontalAlignment = -4108
    ws_memo.Range("O38:P38").Interior.Color = bgr(BUILDX_ORANGE_SOFT)
    set_grid_borders(ws_memo.Range("M38:P38"), BUILDX_ORANGE_BORDER, weight=2)

    for ar in range(39, 42):
        ws_memo.Range(f"M{ar}:P{ar}").Merge()
        ws_memo.Range(f"M{ar}").Font.Size = 7.5
        ws_memo.Range(f"M{ar}").Font.Color = bgr(SLATE_700)
        ws_memo.Range(f"M{ar}").HorizontalAlignment = -4131
        ws_memo.Range(f"M{ar}").VerticalAlignment = -4108
        ws_memo.Range(f"M{ar}:P{ar}").Interior.Color = bgr(PURE_WHITE if ar % 2 == 1 else BTN_INACTIVE_BG)
        set_grid_borders(ws_memo.Range(f"M{ar}:P{ar}"), BORDER_HAIRLINE, weight=2)

    # Non-Print Outside-of-Memo Less / Discount Control (M42:P48 — strictly outside A3:K49 PrintArea)
    ws_memo.Range("M42:P49").UnMerge()
    ws_memo.Range("M42:P49").ClearContents()
    clear_borders(ws_memo.Range("M42:P49"))
    ws_memo.Range("M42:P49").Interior.Color = bgr(CANVAS_BG)

    disc_card = ws_memo.Range("M42:P45")
    disc_card.Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(disc_card)
    ws_memo.Range("M47:P48").Interior.Color = bgr(PURE_WHITE)
    set_neumorphic_card_borders(ws_memo.Range("M47:P48"))

    ws_memo.Range("M42:P42").Merge()
    ws_memo.Range("M42").Value = "LESS / DISCOUNT (NON-PRINT)"
    ws_memo.Range("M42").Font.Size = 8.5
    ws_memo.Range("M42").Font.Bold = True
    ws_memo.Range("M42").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("M42").HorizontalAlignment = -4108
    ws_memo.Range("M42").VerticalAlignment = -4108
    ws_memo.Range("M42:P42").Interior.Color = bgr(COOL_SLATE)
    set_edge(ws_memo.Range("M42:P42"), 9, BUILDX_ORANGE, line_style=1, weight=-4138)

    ws_memo.Range("M43:N43").Merge()
    ws_memo.Range("M43").Value = "Less Amount:"
    ws_memo.Range("M43").Font.Size = 8.0
    ws_memo.Range("M43").Font.Bold = True
    ws_memo.Range("M43").Font.Color = bgr(SLATE_700)
    ws_memo.Range("M43:N43").Interior.Color = bgr(PEARL_SLATE)
    ws_memo.Range("M43:N43").VerticalAlignment = -4108
    ws_memo.Range("O43:P43").Merge()
    ws_memo.Range("O43").NumberFormat = "#,##0.00"
    ws_memo.Range("O43").Value = 0.0
    ws_memo.Range("O43").Font.Size = 9.0
    ws_memo.Range("O43").Font.Bold = True
    ws_memo.Range("O43").Font.Color = bgr(DEEP_SLATE)
    ws_memo.Range("O43").HorizontalAlignment = -4152
    ws_memo.Range("O43").VerticalAlignment = -4108
    set_grid_borders(ws_memo.Range("M43:P43"), BORDER_SLATE, weight=2)

    ws_memo.Range("M44:P45").Merge()
    ws_memo.Range("M44").Formula = '=IF(N(O43)<=0,"No discount (Row 38 hidden)","Active Discount: "&TEXT(ROUND(MAX(0,N(O43)),2),"#,##0.00")&" (Row 38 shown)")'
    ws_memo.Range("M44").Font.Size = 7.8
    ws_memo.Range("M44").Font.Bold = True
    ws_memo.Range("M44").Font.Color = bgr(EMERALD_DARK)
    ws_memo.Range("M44").HorizontalAlignment = -4108
    ws_memo.Range("M44").VerticalAlignment = -4108
    ws_memo.Range("M44").WrapText = True
    ws_memo.Range("M44:P45").Interior.Color = bgr(EMERALD_BG)
    set_grid_borders(ws_memo.Range("M44:P45"), BORDER_HAIRLINE, weight=2)

    ws_memo.Range("M47:P48").Interior.Color = bgr(PEARL_SLATE)

    # -----------------------------------------------------------------------
    # 2. 04_Topsheet — Setup Filter Bar Row 8 (Matrix body built by GenerateDynamicTopsheet)
    # -----------------------------------------------------------------------
    ws_top = wb.Worksheets("04_Topsheet")
    ws_top.UsedRange.Font.Name = "Calibri"
    ws_top.Range("I7:K8").UnMerge()
    ws_top.Range("O10:P260").ClearContents()

    top_hdr_area = ws_top.Range("A3:N9")
    clear_borders(top_hdr_area)
    top_hdr_area.Interior.Color = bgr(PURE_WHITE)
    top_hdr_area.Font.Name = "Calibri"
    top_hdr_area.Font.Color = bgr(PURE_BLACK)

    ws_top.Range("A7:N7").UnMerge()
    ws_top.Range("A7:N7").ClearContents()
    clear_borders(ws_top.Range("A7:N7"))
    ws_top.Range("A9:N9").UnMerge()
    ws_top.Range("A9:N9").ClearContents()
    clear_borders(ws_top.Range("A9:N9"))

    ws_top.Rows(7).RowHeight = 6.0
    ws_top.Rows(8).RowHeight = 24.0
    ws_top.Rows(9).RowHeight = 6.0

    for col_l, col_w in (("A", 11.0), ("B", 12.5), ("C", 11.5), ("D", 11.0), ("E", 11.0), ("F", 11.0), ("G", 11.0), ("H", 11.0), ("I", 11.0), ("J", 11.5), ("K", 14.0)):
        ws_top.Columns(col_l).ColumnWidth = col_w

    ws_top.Range("A8").Value = "Cust ID:"
    ws_top.Range("A8").IndentLevel = 1
    ws_top.Range("A8").HorizontalAlignment = -4131
    ws_top.Range("B8").NumberFormat = "0"
    ws_top.Range("B8").Value = 1001
    ws_top.Range("B8").HorizontalAlignment = -4108
    val_tb8 = ws_top.Range("B8").Validation
    val_tb8.Delete()
    val_tb8.Add(Type=3, AlertStyle=2, Operator=1, Formula1="='08_Customer_Master'!$A$11:$A$502")
    val_tb8.IgnoreBlank = True
    val_tb8.InCellDropdown = True
    val_tb8.ShowError = False

    ws_top.Range("C8").Value = "Customer:"
    ws_top.Range("C8").HorizontalAlignment = -4152
    ws_top.Range("D8:G8").Merge()
    ws_top.Range("D8").Formula = '=IF(B8="","",IFERROR(INDEX(\'08_Customer_Master\'!$C$11:$C$502,MATCH(B8,\'08_Customer_Master\'!$A$11:$A$502,0)),"Not Found"))'
    ws_top.Range("D8:G8").HorizontalAlignment = -4131
    ws_top.Range("D8:G8").WrapText = True
    ws_top.Range("D8").IndentLevel = 1

    ws_top.Range("H8").Value = "Year:"
    ws_top.Range("H8").HorizontalAlignment = -4152
    ws_top.Range("I8").NumberFormat = "0"
    ws_top.Range("I8").Value = 2026
    ws_top.Range("I8").HorizontalAlignment = -4108
    val_ti8 = ws_top.Range("I8").Validation
    val_ti8.Delete()
    val_ti8.Add(Type=3, AlertStyle=1, Operator=1, Formula1=",".join(str(y) for y in range(2025, 2046)))
    val_ti8.IgnoreBlank = True
    val_ti8.InCellDropdown = True

    ws_top.Range("J8").Value = "Month:"
    ws_top.Range("J8").HorizontalAlignment = -4152
    ws_top.Range("K8").NumberFormat = "@"
    ws_top.Range("K8").Value = "July"
    ws_top.Range("K8").HorizontalAlignment = -4108
    val_tk8 = ws_top.Range("K8").Validation
    val_tk8.Delete()
    val_tk8.Add(
        Type=3, AlertStyle=1, Operator=1,
        Formula1="January,February,March,April,May,June,July,August,September,October,November,December",
    )
    val_tk8.IgnoreBlank = True
    val_tk8.InCellDropdown = True

    for addr, sz, bld, col_hex in (
        ("A8", 9, True, PRINT_GRAY_600),
        ("B8", 10, True, PURE_BLACK),
        ("C8", 9, True, PRINT_GRAY_600),
        ("D8:G8", 10, True, PURE_BLACK),
        ("H8", 9, True, PRINT_GRAY_600),
        ("I8", 10, True, PURE_BLACK),
        ("J8", 9, True, PRINT_GRAY_600),
        ("K8", 10, True, PURE_BLACK),
    ):
        r = ws_top.Range(addr)
        r.Font.Size = sz
        r.Font.Bold = bld
        r.Font.Color = bgr(col_hex)
        r.VerticalAlignment = -4108
    set_edge(ws_top.Range("A8:K8"), 8, BORDER_SLATE, line_style=1, weight=2)
    set_edge(ws_top.Range("A8:K8"), 9, BORDER_SLATE, line_style=1, weight=2)

    ws_cust_id = wb.Worksheets("08_Customer_Master")
    ws_cust_id.Range("A8").NumberFormat = "0"
    ws_cust_id.Range("A11:A502").NumberFormat = "0"


def apply_action_buttons(wb) -> None:
    """Style and wire 3D tactile action buttons across 03_Credit_Memo, Customer/Vehicle Masters, Topsheet & Settings."""
    ws_memo = wb.Worksheets("03_Credit_Memo")
    remove_shapes_by_prefix(
        ws_memo,
        ("btnOpenItemEntry", "btnSearchMemoCustomer", "btnPickMemoDate", "btnGenMonthlyBill", "btnSaveUpdateBill", "btnPrintCreditMemo", "btnNewClearBill", "btnLoadBillByMemo", "btnExportMemoPDF", "btnSelectAccount", "btnOpenMonthlyBills", "btnOpenTopsheetFromMemo", "btnQuickAddVehicle", "btnAddVatIt", "btnResetMemoDiscount"),
    )
    add_button_over_range(
        ws_memo, "L15", "btnQuickAddVehicle", "Add Vehicle", "QuickAddMemoVehicle",
        fill_hex=EMERALD_TEXT, text_hex=PURE_WHITE, border_hex=EMERALD_DARK, border_pt=1.0,
        font_size=8.0, print_object=False,
    )
    add_button_over_range(
        ws_memo, "L36", "btnAddVatIt", "Add VAT & IT", "ToggleOrApplyCustomerVatIt",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.0,
        font_size=7.8, print_object=False,
    )

    panel_left = float(ws_memo.Range("M8").Left) + 2.0
    panel_width = float(ws_memo.Range("M8:P8").Width) - 4.0
    top_start = float(ws_memo.Range("M8").Top) + 2.0
    bot_end = float(ws_memo.Range("M18").Top) + float(ws_memo.Range("M18").Height) - 2.0
    btn_h = 20.5
    gap = max(2.5, (bot_end - top_start - 7 * btn_h) / 6.0)
    half_gap = 4.0
    half_w = (panel_width - half_gap) / 2.0
    search_w = panel_width * 0.57
    date_w = panel_width - search_w - half_gap

    memo_btn_rows = [
        [(0.0, panel_width, "btnOpenItemEntry", "+ Open Item Entry", "OpenItemEntryBox", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK, 1.25)],
        [
            (0.0, search_w, "btnSearchMemoCustomer", "Search Customer", "OpenMemoCustomerSearch", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 1.15),
            (search_w + half_gap, date_w, "btnPickMemoDate", "Pick Date", "PickMemoBillDate", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE, 0.9),
        ],
        [(0.0, panel_width, "btnGenMonthlyBill", "Gen. Monthly Bill", "OpenMonthlyBillGenerator", BUILDX_ORANGE_SOFT, BUILDX_ORANGE, BUILDX_ORANGE, 1.0)],
        [(0.0, panel_width, "btnSaveUpdateBill", "Save / Update Bill", "SaveOrUpdateBill", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK, 1.25)],
        [
            (0.0, half_w, "btnPrintCreditMemo", "Print Bill", "PrintCreditMemo", DEEP_SLATE, PURE_WHITE, "#020617", 1.25),
            (half_w + half_gap, half_w, "btnExportMemoPDF", "Export PDF", "ExportMemoPDF", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 1.25),
        ],
        [
            (0.0, half_w, "btnNewClearBill", "New / Clear", "NewClearBill", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE, 0.9),
            (half_w + half_gap, half_w, "btnLoadBillByMemo", "Load Bill", "LoadBillByMemo", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE, 0.9),
        ],
        [
            (0.0, half_w, "btnOpenMonthlyBills", "Monthly Bills", "OpenMonthlyBillsFromMemo", BUILDX_ORANGE_SOFT, BUILDX_ORANGE, BUILDX_ORANGE, 1.0),
            (half_w + half_gap, half_w, "btnOpenTopsheetFromMemo", "Topsheet", "OpenTopsheetFromMemo", DEEP_SLATE, PURE_WHITE, "#020617", 1.15),
        ],
    ]
    for r_idx, row_specs in enumerate(memo_btn_rows):
        y_pos = top_start + r_idx * (btn_h + gap)
        for x_off, b_w, shp_name, caption, macro, fill_h, txt_h, bdr_h, bdr_pt in row_specs:
            create_styled_button(
                ws=ws_memo,
                shape_name=shp_name,
                caption=caption,
                macro_name=macro,
                left=panel_left + x_off,
                top=y_pos,
                width=b_w,
                height=btn_h,
                fill_hex=fill_h,
                text_hex=txt_h,
                border_hex=bdr_h,
                border_pt=bdr_pt,
                font_size=9.0 if b_w < panel_width * 0.7 else 9.5,
                bold=True,
                align=2,
                corner_radius=0.22,
                placement=2,
                print_object=False,
            )

    remove_shapes_by_prefix(ws_memo, ("btnSelectAccount", "btnSelectOwnerAccount", "btnResetMemoDiscount", "btnMemoItem_"))
    add_button_over_range(
        ws_memo, "M36:P36", "btnSelectOwnerAccount", "Select Owner Account", "SelectBillOwnerAccount",
        fill_hex=BUILDX_ORANGE_SOFT, text_hex=BUILDX_ORANGE, border_hex=BUILDX_ORANGE, border_pt=1.0,
        print_object=False,
    )
    add_button_over_range(
        ws_memo, "M47:P48", "btnResetMemoDiscount", "Reset Less (0.00)", "ResetMemoDiscount",
        fill_hex=BTN_INACTIVE_BG, text_hex=SLATE_800, border_hex=BORDER_SLATE, border_pt=1.0,
        font_size=8.2, print_object=False,
    )

    le_left = float(ws_memo.Range("O20").Left) + 4.0
    le_w = float(ws_memo.Range("O20:P20").Width) - 8.0
    le_top = float(ws_memo.Range("O20").Top) + 6.0
    for l_idx, (sn, cap, mac, fh, th, bh) in enumerate((
        ("btnMemoItem_Edit", "Edit Item", "EditSelectedMemoItem", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK),
        ("btnMemoItem_Delete", "Delete Item", "DeleteSelectedMemoItem", CRIMSON_BG, CRIMSON_TEXT, CRIMSON_TEXT),
        ("btnMemoItem_MoveUp", "Move Up", "MoveMemoItemUp", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE),
        ("btnMemoItem_MoveDown", "Move Down", "MoveMemoItemDown", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE),
    )):
        create_styled_button(
            ws=ws_memo,
            shape_name=sn,
            caption=cap,
            macro_name=mac,
            left=le_left,
            top=le_top + l_idx * 34.0,
            width=le_w,
            height=26.0,
            fill_hex=fh,
            text_hex=th,
            border_hex=bh,
            border_pt=1.0,
            font_size=8.8,
            bold=True,
            align=2,
            corner_radius=0.22,
            placement=2,
            print_object=False,
        )

    ws_cust = wb.Worksheets("08_Customer_Master")
    remove_shapes_by_prefix(ws_cust, ("btnAddNewCustomer", "btnImportCustomersVehicles", "btnDownloadCustSample"))
    add_button_over_range(
        ws_cust, "L5:M5", "btnDownloadCustSample", "Download Sample CSV", "DownloadCustomerSampleTemplate",
        fill_hex=DEEP_SLATE, text_hex=PURE_WHITE, border_hex="#020617", border_pt=1.25,
        print_object=False,
    )
    add_button_over_range(
        ws_cust, "L8", "btnAddNewCustomer", "+ Add Customer", "AddNewCustomer",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.25,
        print_object=True,
    )
    add_button_over_range(
        ws_cust, "M8", "btnImportCustomersVehicles", "Import Customers", "ImportCustomersAndVehicles",
        fill_hex=EMERALD_TEXT, text_hex=PURE_WHITE, border_hex=EMERALD_DARK, border_pt=1.25,
        print_object=False,
    )

    ws_pay = wb.Worksheets("11_Payment_Register")
    remove_shapes_by_prefix(ws_pay, ("btnOpenPaymentEntry",))
    add_button_over_range(
        ws_pay, "A5:B5", "btnOpenPaymentEntry", "+ Receive Payment", "OpenPaymentEntryBox",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.25,
        print_object=False,
    )

    ws_led = wb.Worksheets("12_Customer_Ledger")
    remove_shapes_by_prefix(ws_led, ("btnLed_Load", "btnLed_Pay", "btnLed_PDF"))
    led_left = float(ws_led.Range("K6").Left) + 2.0
    led_w = float(ws_led.Range("K6:L6").Width) - 4.0
    led_top = float(ws_led.Range("K6").Top) + 2.0
    for idx, (sn, cap, mac, fh, th, bh) in enumerate((
        ("btnLed_Load", "Load Ledger", "LoadLedgerFromSheet", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK),
        ("btnLed_Pay", "+ Receive Payment", "OpenPaymentEntryBox", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK),
        ("btnLed_PDF", "Export Ledger PDF", "ExportLedgerPDF", DEEP_SLATE, PURE_WHITE, "#020617"),
    )):
        create_styled_button(
            ws=ws_led, shape_name=sn, caption=cap, macro_name=mac,
            left=led_left, top=led_top + idx * 30.0, width=led_w, height=24.0,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.25,
            font_size=9.5, bold=True, align=2, corner_radius=0.22, placement=2, print_object=False,
        )

    ws_due = wb.Worksheets("13_Due_Report")
    remove_shapes_by_prefix(ws_due, ("btnDue_",))
    due_btns = (
        ("btnDue_AZ", "Sort A–Z", "SortDueReportAZ", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE, 92.0),
        ("btnDue_High", "Due: High -> Low", "SortDueReportHigh", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK, 118.0),
        ("btnDue_Low", "Due: Low -> High", "SortDueReportLow", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE, 115.0),
        ("btnDue_Only", "Due Only (>0)", "FilterDueOnly", BUILDX_ORANGE_SOFT, BUILDX_ORANGE, BUILDX_ORANGE, 102.0),
        ("btnDue_All", "Show All", "ShowAllDueReport", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE, 84.0),
        ("btnDue_PDF", "Export Due PDF", "ExportDueReportPDF", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 110.0),
    )
    dx = float(ws_due.Range("A9").Left) + 2.0
    dy = float(ws_due.Range("A9").Top) + 2.0
    for sn, cap, mac, fh, th, bh, bw in due_btns:
        create_styled_button(
            ws=ws_due, shape_name=sn, caption=cap, macro_name=mac,
            left=dx, top=dy, width=bw, height=23.0,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.0,
            font_size=9.0, bold=True, align=2, corner_radius=0.22, placement=3, print_object=False,
        )
        dx += bw + 8.0

    ws_veh = wb.Worksheets("10_Vehicle_Master")
    remove_shapes_by_prefix(ws_veh, ("btnAddNewVehicle", "btnDownloadVehSample", "btnVeh_"))
    add_button_over_range(
        ws_veh, "E5:F5", "btnDownloadVehSample", "Download Vehicle Sample", "DownloadVehicleSampleTemplate",
        fill_hex=DEEP_SLATE, text_hex=PURE_WHITE, border_hex="#020617", border_pt=1.25,
        print_object=False,
    )
    add_button_over_range(
        ws_veh, "F8", "btnAddNewVehicle", "+ Add Vehicle", "AddNewVehicle",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.25,
        print_object=False,
    )
    vx = float(ws_veh.Range("A9").Left) + 2.0
    vy = float(ws_veh.Range("A9").Top) + 2.5
    for sn, cap, mac, fh, th, bh, bw in (
        ("btnVeh_EditSel", "Edit Selected", "EditSelectedVehicle", PEARL_SLATE, DEEP_SLATE, BORDER_SLATE, 130.0),
        ("btnVeh_Update", "Update Vehicle", "UpdateSelectedVehicle", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 134.0),
        ("btnVeh_Clear", "Cancel / Clear", "ClearVehicleForm", PURE_WHITE, SLATE_700, BORDER_SLATE, 120.0),
    ):
        create_styled_button(
            ws=ws_veh, shape_name=sn, caption=cap, macro_name=mac,
            left=vx, top=vy, width=bw, height=22.5,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.1,
            font_size=9.0, bold=True, align=2, corner_radius=0.22, placement=3, print_object=False,
        )
        vx += bw + 8.0

    ws_prod = wb.Worksheets("09_Product_Master")
    remove_shapes_by_prefix(ws_prod, ("btnAddNewProduct", "btnDownloadProdSample", "btnProd_"))
    add_button_over_range(
        ws_prod, "E5:G5", "btnDownloadProdSample", "Download Product Sample", "DownloadProductSampleTemplate",
        fill_hex=DEEP_SLATE, text_hex=PURE_WHITE, border_hex="#020617", border_pt=1.25,
        print_object=False,
    )
    add_button_over_range(
        ws_prod, "G8", "btnAddNewProduct", "+ Add Product", "AddNewProduct",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.25,
        print_object=False,
    )
    px = float(ws_prod.Range("A9").Left) + 2.0
    py = float(ws_prod.Range("A9").Top) + 2.5
    for sn, cap, mac, fh, th, bh, bw in (
        ("btnProd_EditSel", "Edit Selected", "EditSelectedProduct", PEARL_SLATE, DEEP_SLATE, BORDER_SLATE, 126.0),
        ("btnProd_Update", "Update Product", "UpdateSelectedProduct", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 134.0),
        ("btnProd_Clear", "Cancel / Clear", "ClearProductForm", PURE_WHITE, SLATE_700, BORDER_SLATE, 118.0),
        ("btnProd_Import", "Import Products (CSV)", "ImportProductsFromCSV", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 165.0),
    ):
        create_styled_button(
            ws=ws_prod, shape_name=sn, caption=cap, macro_name=mac,
            left=px, top=py, width=bw, height=22.5,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.1,
            font_size=9.0, bold=True, align=2, corner_radius=0.22, placement=3, print_object=False,
        )
        px += bw + 8.0

    ws_top = wb.Worksheets("04_Topsheet")
    remove_shapes_by_prefix(ws_top, ("btnGenerateTopsheet", "btnPrintTopsheet"))
    top_btn_x = float(ws_top.Columns("L").Left) + 10.0
    create_styled_button(
        ws=ws_top,
        shape_name="btnGenerateTopsheet",
        caption="Generate Topsheet",
        macro_name="GenerateDynamicTopsheet",
        left=top_btn_x,
        top=float(ws_top.Rows(8).Top) + 0.5,
        width=132.0,
        height=23.0,
        fill_hex=BUILDX_ORANGE,
        text_hex=PURE_WHITE,
        border_hex=BUILDX_ORANGE_DARK,
        border_pt=1.25,
        font_size=9.5,
        bold=True,
        align=2,
        margin_left=4.0,
        margin_right=4.0,
        corner_radius=0.22,
        placement=3,
        print_object=False,
    )
    create_styled_button(
        ws=ws_top,
        shape_name="btnPrintTopsheet",
        caption="Print Preview",
        macro_name="PrintTopsheetPreview",
        left=top_btn_x,
        top=float(ws_top.Rows(10).Top) + 2.0,
        width=132.0,
        height=24.0,
        fill_hex=DEEP_SLATE,
        text_hex=PURE_WHITE,
        border_hex="#020617",
        border_pt=1.25,
        font_size=9.5,
        bold=True,
        align=2,
        margin_left=4.0,
        margin_right=4.0,
        corner_radius=0.22,
        placement=3,
        print_object=False,
    )

    # Settings sheet Dual-Logo, Update Checker, Migration & Backup action buttons
    ws_set = wb.Worksheets("Settings")
    remove_shapes_by_prefix(ws_set, ("btnUploadLeftLogo", "btnRemoveLeftLogo", "btnUploadRightLogo", "btnRemoveRightLogo", "btnSettings_BackupNow", "btnSettings_PickGDrive", "btnImportOldData", "btnSettings_ImportCustVeh", "btnCheckUpdate"))
    add_button_over_range(
        ws_set, "H14:I14", "btnUploadLeftLogo", "Upload Left Logo", "UploadLeftLogo",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.25,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "J14", "btnRemoveLeftLogo", "Remove", "RemoveLeftLogo",
        fill_hex=BTN_INACTIVE_BG, text_hex=SLATE_800, border_hex=BORDER_SLATE, border_pt=0.75,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "L14:M14", "btnUploadRightLogo", "Upload Right Logo", "UploadRightLogo",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.25,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "N14", "btnRemoveRightLogo", "Remove", "RemoveRightLogo",
        fill_hex=BTN_INACTIVE_BG, text_hex=SLATE_800, border_hex=BORDER_SLATE, border_pt=0.75,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "F25", "btnSettings_PickGDrive", "Browse...", "PickGoogleDriveBackupFolder",
        fill_hex=BTN_INACTIVE_BG, text_hex=SLATE_800, border_hex=BORDER_SLATE, border_pt=0.9,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "F27", "btnCheckUpdate", "Check Update", "CheckForAppUpdate",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.0,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "B39:C39", "btnImportOldData", "Import Old Data", "MigrateFromOldWorkbook",
        fill_hex=DEEP_SLATE, text_hex=PURE_WHITE, border_hex="#020617", border_pt=1.25,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "D39:E39", "btnSettings_ImportCustVeh", "Import Cust / Veh", "ImportCustomersAndVehicles",
        fill_hex=BUILDX_ORANGE, text_hex=PURE_WHITE, border_hex=BUILDX_ORANGE_DARK, border_pt=1.25,
        print_object=False,
    )
    add_button_over_range(
        ws_set, "H39:J39", "btnSettings_BackupNow", "Backup Now", "CreateManualBackup",
        fill_hex=EMERALD_TEXT, text_hex=PURE_WHITE, border_hex=EMERALD_DARK, border_pt=1.25,
        print_object=False,
    )

    ws_daily = wb.Worksheets("17_Daily_Sales_Log")
    remove_shapes_by_prefix(ws_daily, ("btnDaily_", "btnNewDailySalePopup", "btnEditDailySalePopup"))
    dx_s = float(ws_daily.Range("A5").Left) + 2.0
    dy_s = float(ws_daily.Range("A5").Top) + 2.5
    for sn, cap, mac, fh, th, bh, bw in (
        ("btnNewDailySalePopup", "+ New Daily Entry", "OpenDailySaleEntryPopup", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK, 104.0),
        ("btnEditDailySalePopup", "Modify Entry", "EditSelectedDailySalePopup", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 86.0),
        ("btnDaily_GenMonthly", "Sync to Monthly Bill", "GenerateMonthlyBillFromDailyLog", DEEP_SLATE, PURE_WHITE, "#020617", 114.0),
        ("btnDaily_OpenExplorer", "Open Bill Explorer", "Nav_BillExplorer", BUILDX_ORANGE_SOFT, BUILDX_ORANGE, BUILDX_ORANGE, 98.0),
        ("btnDaily_OpenReport", "Daily Report", "Nav_DailySummaryReport", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 88.0),
        ("btnDaily_PreviewReport", "Preview Report", "PrintDailyCustomerReport", DEEP_SLATE, PURE_WHITE, "#020617", 94.0),
    ):
        create_styled_button(
            ws=ws_daily, shape_name=sn, caption=cap, macro_name=mac,
            left=dx_s, top=dy_s, width=bw, height=23.0,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.0,
            font_size=8.5, bold=True, align=2, corner_radius=0.22, placement=3, print_object=False,
        )
        dx_s += bw + 5.0

    ws_daily_rpt = wb.Worksheets("18_Daily_Summary_Report")
    remove_shapes_by_prefix(ws_daily_rpt, ("btnDailyRpt_",))
    rx_s = float(ws_daily_rpt.Range("A9").Left) + 2.0
    ry_s = float(ws_daily_rpt.Range("A9").Top) + 2.0
    for sn, cap, mac, fh, th, bh, bw in (
        ("btnDailyRpt_PickDate", "Pick Date", "PickDailyReportDate", BUILDX_ORANGE_SOFT, BUILDX_ORANGE, BUILDX_ORANGE, 78.0),
        ("btnDailyRpt_Refresh", "Refresh Report", "RefreshDailyCustomerReport", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK, 98.0),
        ("btnDailyRpt_Preview", "Preview Report", "PrintDailyCustomerReport", DEEP_SLATE, PURE_WHITE, "#020617", 98.0),
        ("btnDailyRpt_BackLog", "Daily Sales Log", "Nav_DailySales", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 96.0),
    ):
        create_styled_button(
            ws=ws_daily_rpt, shape_name=sn, caption=cap, macro_name=mac,
            left=rx_s, top=ry_s, width=bw, height=22.0,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.0,
            font_size=8.6, bold=True, align=2, corner_radius=0.22, placement=3, print_object=False,
        )
        rx_s += bw + 6.0

    ws_disc_rpt = wb.Worksheets("19_Discount_Ledger")
    remove_shapes_by_prefix(ws_disc_rpt, ("btnDisc_",))
    dl_x = float(ws_disc_rpt.Range("A9").Left) + 2.0
    dl_y = float(ws_disc_rpt.Range("A9").Top) + 3.0
    for sn, cap, mac, fh, th, bh, bw in (
        ("btnDisc_Refresh", "Refresh Ledger", "RefreshDiscountLedger", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK, 102.0),
        ("btnDisc_Print", "Print Preview", "PrintDiscountLedger", DEEP_SLATE, PURE_WHITE, "#020617", 96.0),
    ):
        create_styled_button(
            ws=ws_disc_rpt, shape_name=sn, caption=cap, macro_name=mac,
            left=dl_x, top=dl_y, width=bw, height=22.0,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.0,
            font_size=8.6, bold=True, align=2, corner_radius=0.22, placement=3, print_object=False,
        )
        dl_x += bw + 6.0

    ws_uadmin = wb.Worksheets("14_User_Admin")
    remove_shapes_by_prefix(ws_uadmin, ("btnUser_",))
    ua_x = float(ws_uadmin.Range("A5").Left) + 2.0
    ua_y = float(ws_uadmin.Range("A5").Top) + 3.0
    for sn, cap, mac, fh, th, bh, bw in (
        ("btnUser_Add", "+ Add User", "OpenAddUserForm", BUILDX_ORANGE, PURE_WHITE, BUILDX_ORANGE_DARK, 92.0),
        ("btnUser_ChgPass", "Change Password", "OpenChangePasswordForm", BTN_INACTIVE_BG, SLATE_800, BORDER_SLATE, 108.0),
        ("btnUser_ResetPass", "Reset Password", "ResetUserPassword", DEEP_SLATE, PURE_WHITE, "#020617", 100.0),
        ("btnUser_Backup", "Backup Now", "CreateManualBackup", EMERALD_TEXT, PURE_WHITE, EMERALD_DARK, 88.0),
        ("btnUser_ImportOld", "Import Old Data", "MigrateFromOldWorkbook", BUILDX_ORANGE_SOFT, BUILDX_ORANGE, BUILDX_ORANGE, 106.0),
    ):
        create_styled_button(
            ws=ws_uadmin, shape_name=sn, caption=cap, macro_name=mac,
            left=ua_x, top=ua_y, width=bw, height=23.0,
            fill_hex=fh, text_hex=th, border_hex=bh, border_pt=1.0,
            font_size=8.8, bold=True, align=2, corner_radius=0.22, placement=3, print_object=False,
        )
        ua_x += bw + 6.0


def apply_semantic_conditional_formatting(wb) -> None:
    """Replace conditional formatting status rules with BuildX semantic tokens (+2 shifted & scaled)."""
    status_targets = [
        (wb.Worksheets("06_Bill_Register"), "N7:N5002"),
        (wb.Worksheets("05_Bill_Explorer"), "K11:K45"),
    ]
    for ws, addr in status_targets:
        rng = ws.Range(addr)
        rng.FormatConditions.Delete()
        for status_txt, txt_hex, bg_hex in (
            ('"Paid"', EMERALD_TEXT, EMERALD_BG),
            ('"Saved"', AMBER_TEXT, AMBER_BG),
            ('"Due"', CRIMSON_TEXT, CRIMSON_BG),
        ):
            fc = rng.FormatConditions.Add(Type=1, Operator=3, Formula1=status_txt)
            fc.Font.Bold = True
            fc.Font.Color = bgr(txt_hex)
            fc.Interior.Color = bgr(bg_hex)

    # 09_Product_Master status highlight (F12:F206)
    ws_prod_cf = wb.Worksheets("09_Product_Master")
    prod_cf_rng = ws_prod_cf.Range("F12:F206")
    prod_cf_rng.FormatConditions.Delete()
    for status_txt, txt_hex, bg_hex in (
        ('"Active"', EMERALD_TEXT, EMERALD_BG),
        ('"Inactive"', CRIMSON_TEXT, CRIMSON_BG),
    ):
        fc = prod_cf_rng.FormatConditions.Add(Type=1, Operator=3, Formula1=status_txt)
        fc.Font.Bold = True
        fc.Font.Color = bgr(txt_hex)
        fc.Interior.Color = bgr(bg_hex)

    # 10_Vehicle_Master status highlight (F11:F1000)
    ws_veh = wb.Worksheets("10_Vehicle_Master")
    veh_rng = ws_veh.Range("F11:F1000")
    veh_rng.FormatConditions.Delete()
    for status_txt, txt_hex, bg_hex in (
        ('"Active"', EMERALD_TEXT, EMERALD_BG),
        ('"Inactive"', CRIMSON_TEXT, CRIMSON_BG),
    ):
        fc = veh_rng.FormatConditions.Add(Type=1, Operator=3, Formula1=status_txt)
        fc.Font.Bold = True
        fc.Font.Color = bgr(txt_hex)
        fc.Interior.Color = bgr(bg_hex)

    # 05_Bill_Explorer active month selector highlight (A11:C22) -> Solid #FF5507 + White Bold text
    ws_exp = wb.Worksheets("05_Bill_Explorer")
    ws_exp.Activate()
    exp_months = ws_exp.Range("A11:C22")
    exp_months.FormatConditions.Delete()
    fc_m = exp_months.FormatConditions.Add(2, None, '=$A11&" "&$B$7=$C$7')
    fc_m.Font.Bold = True
    fc_m.Font.Color = bgr(PURE_WHITE)
    fc_m.Interior.Color = bgr(BUILDX_ORANGE)

    # 03_Credit_Memo Mode Indicator (O5:P5)
    ws_memo = wb.Worksheets("03_Credit_Memo")
    ws_memo.Activate()
    mode_rng = ws_memo.Range("O5:P5")
    mode_rng.FormatConditions.Delete()
    fc_edit = mode_rng.FormatConditions.Add(2, None, '=LEFT(O5,4)="EDIT"')
    fc_edit.Font.Bold = True
    fc_edit.Font.Color = bgr(AMBER_TEXT)
    fc_edit.Interior.Color = bgr(AMBER_BG)

    fc_new = mode_rng.FormatConditions.Add(2, None, '=LEFT(O5,3)="NEW"')
    fc_new.Font.Bold = True
    fc_new.Font.Color = bgr(EMERALD_TEXT)
    fc_new.Interior.Color = bgr(EMERALD_BG)

    # 14_User_Admin Status & Yes/No Permission Matrix formatting
    ws_ua = wb.Worksheets("14_User_Admin")
    ua_stat = ws_ua.Range("E7:E100")
    ua_stat.FormatConditions.Delete()
    for st_txt, tx_h, bg_h in (('"Active"', EMERALD_TEXT, EMERALD_BG), ('"Disabled"', CRIMSON_TEXT, CRIMSON_BG)):
        fc = ua_stat.FormatConditions.Add(Type=1, Operator=3, Formula1=st_txt)
        fc.Font.Bold = True
        fc.Font.Color = bgr(tx_h)
        fc.Interior.Color = bgr(bg_h)

    ua_perm = ws_ua.Range("I7:R100")
    ua_perm.FormatConditions.Delete()
    for yn_txt, tx_h, bg_h in (('"Yes"', EMERALD_TEXT, EMERALD_BG), ('"No"', CRIMSON_TEXT, CRIMSON_BG)):
        fc = ua_perm.FormatConditions.Add(Type=1, Operator=3, Formula1=yn_txt)
        fc.Font.Bold = True
        fc.Font.Color = bgr(tx_h)
        fc.Interior.Color = bgr(bg_h)

    # 17_Daily_Sales_Log Status highlight (L11:L5000)
    ws_ds = wb.Worksheets("17_Daily_Sales_Log")
    ds_rng = ws_ds.Range("L11:L5000")
    ds_rng.FormatConditions.Delete()
    for ds_txt, tx_h, bg_h in (('"Billed"', EMERALD_TEXT, EMERALD_BG), ('"Pending Monthly"', AMBER_TEXT, AMBER_BG)):
        fc = ds_rng.FormatConditions.Add(Type=1, Operator=3, Formula1=ds_txt)
        fc.Font.Bold = True
        fc.Font.Color = bgr(tx_h)
        fc.Interior.Color = bgr(bg_h)


def _shift_addr_rows(addr: str, shift: int) -> str:
    return re.sub(r"([A-Z]+)(\d+)", lambda m: f"{m.group(1)}{int(m.group(2)) + shift}", addr)


def collect_taka_ranges(src_path: Path, shift: int = ROW_SHIFT) -> list[tuple[str, str, str]]:
    """Pre-scan source workbook with openpyxl to find all contiguous ranges containing ৳, shifted by +2."""
    wb_ox = openpyxl.load_workbook(src_path, data_only=False)
    out: list[tuple[str, str, str]] = []
    for name in wb_ox.sheetnames:
        if name == "02_Dashboard":
            continue
        ws = wb_ox[name]
        by_col: dict[tuple[str, str], list[int]] = {}
        for row in ws.iter_rows():
            for c in row:
                nf = c.number_format
                if nf and "৳" in nf:
                    new_nf = nf.replace("\\৳", "").replace('"৳"', "").replace("৳", "")
                    by_col.setdefault((c.column_letter, new_nf), []).append(c.row)
        for (col, new_nf), rows in sorted(by_col.items()):
            rows.sort()
            s = e = rows[0]
            for r in rows[1:]:
                if r == e + 1:
                    e = r
                else:
                    addr = f"{col}{s}:{col}{e}" if s != e else f"{col}{s}"
                    out.append((name, _shift_addr_rows(addr, shift), new_nf))
                    s = e = r
            addr = f"{col}{s}:{col}{e}" if s != e else f"{col}{s}"
            out.append((name, _shift_addr_rows(addr, shift), new_nf))
    wb_ox.close()
    return out


def enforce_tabular_alignment_and_strip_taka(wb, taka_ranges: list[tuple[str, str, str]]) -> int:
    """Apply plain comma NumberFormats to all shifted ৳ ranges and enforce right-aligned tabular layout."""
    for sname, addr, new_nf in taka_ranges:
        wb.Worksheets(sname).Range(addr).NumberFormat = new_nf

    numeric_cols = [
        ("03_Credit_Memo", "H20:K34"),
        ("03_Credit_Memo", "M20:N34"),
        ("03_Credit_Memo", "J35:K39"),
        ("05_Bill_Explorer", "B11:C22"),
        ("05_Bill_Explorer", "J11:J45"),
        ("06_Bill_Register", "G7:M5002"),
        ("06_Bill_Register", "Q7:R5002"),
        ("07_Bill_Items_DB", "F7:H21"),
        ("08_Customer_Master", "G11:G134"),
        ("09_Product_Master", "E12:E206"),
        ("09_Product_Master", "G12:G206"),
    ]
    for sname, addr in numeric_cols:
        wb.Worksheets(sname).Range(addr).HorizontalAlignment = -4152

    return len(taka_ranges)


def apply_formula_locking_yellow_inputs_and_protection(excel, wb, sheet_pass: str) -> None:
    """Lock & hide formulas globally, highlight screen-only manual inputs in Soft Yellow #FEF9C3,
    and protect every worksheet with UserInterfaceOnly=True."""
    if not sheet_pass:
        raise ValueError("Worksheet protection password cannot be empty.")
    sheet_names = {ws.Name for ws in wb.Worksheets}

    # 1. Default: lock & hide formulas across every sheet
    for ws in wb.Worksheets:
        if ws.ProtectContents:
            ws.Unprotect(sheet_pass)
        ws.Cells.Locked = True
        ws.Cells.FormulaHidden = True

    def mark_manual_input(ws, addr: str, add_recessed_border: bool = False) -> None:
        rng = ws.Range(addr)
        rng.Locked = False
        rng.FormulaHidden = False
        rng.Interior.Color = bgr(INPUT_YELLOW)
        if add_recessed_border:
            for edge in (7, 8, 9, 10):
                b = rng.Borders(edge)
                b.LineStyle = 1
                b.Weight = 2
                b.Color = bgr(INPUT_YELLOW_BORDER)

    # 2. Designate manual input cells per sheet (all non-dashboard sheets shifted +3 cols by A:C Sidebar)
    if "03_Credit_Memo" in sheet_names:
        ws_m = wb.Worksheets("03_Credit_Memo")
        mark_manual_input(ws_m, "M15:N15", add_recessed_border=True)
        for addr in ("F35:G35", "P20:P34"):
            mark_manual_input(ws_m, addr, add_recessed_border=False)
        mark_manual_input(ws_m, "R37:S37", add_recessed_border=True)
        mark_manual_input(ws_m, "R43:S43", add_recessed_border=True)
        # Item table manual columns (keep RefreshMemoItemBorders clean horizontal hairlines, no vertical cages)
        mark_manual_input(ws_m, "E20:K34", add_recessed_border=False)
        # Lock auto-generated Customer ID, Memo No., Bill Date, and Bill Month in non-input Pearl Slate
        ws_m.Range("M11:N13").Locked = True
        ws_m.Range("M11:N13").FormulaHidden = False
        ws_m.Range("M11:N13").Interior.Color = bgr(PEARL_SLATE)
        ws_m.Range("M14:N14").Locked = True
        ws_m.Range("M14:N14").FormulaHidden = True
        ws_m.Range("M14:N14").Interior.Color = bgr(PEARL_SLATE)
        # Lock VAT % & IT % cells (L36:L37) against manual/paisa overrides; synced strictly from Customer Master & Add VAT & IT button
        ws_m.Range("L36:L37").Locked = True
        ws_m.Range("L36:L37").FormulaHidden = False
        ws_m.Range("L36:L37").Interior.Color = bgr(PURE_WHITE)
        # Ensure formula & auto-sync cells remain Locked & Hidden (keep GRAND TOTAL K39:N39 subtle #F3F4F6)
        for lock_addr in ("F3:L6", "F11:I15", "F17:N17", "D20:D34", "L20:N34", "J35", "F36:J39", "M35:N38", "F42:J45", "L41:N45", "D47:N49"):
            lr = ws_m.Range(lock_addr)
            lr.Locked = True
            lr.FormulaHidden = True
            lr.Interior.Color = bgr(PURE_WHITE)
        gt_lock = ws_m.Range("M39:N39")
        gt_lock.Locked = True
        gt_lock.FormulaHidden = True
        gt_lock.Interior.Color = bgr("#F3F4F6")
        # Re-apply continuous Totals & IT % monochrome borders + inner cell padding after manual highlights
        _apply_memo_totals_borders(ws_m, col_off=3)
        _apply_memo_cell_padding(ws_m, col_off=3)

    if "04_Topsheet" in sheet_names:
        ws_t = wb.Worksheets("04_Topsheet")
        mark_manual_input(ws_t, "E8", add_recessed_border=True)
        mark_manual_input(ws_t, "L8", add_recessed_border=True)
        mark_manual_input(ws_t, "N8", add_recessed_border=True)

    if "05_Bill_Explorer" in sheet_names:
        ws_e = wb.Worksheets("05_Bill_Explorer")
        mark_manual_input(ws_e, "E7", add_recessed_border=False)
        ws_e.Range("F7:G7").Locked = False
        ws_e.Range("F7:G7").FormulaHidden = False

    if "08_Customer_Master" in sheet_names:
        ws_c = wb.Worksheets("08_Customer_Master")
        mark_manual_input(ws_c, "E8:I8", add_recessed_border=True)
        mark_manual_input(ws_c, "K8:N8", add_recessed_border=True)
        ws_c.Range("E11:I502").Locked = False
        ws_c.Range("E11:I502").FormulaHidden = False
        ws_c.Range("K11:P502").Locked = False
        ws_c.Range("K11:P502").FormulaHidden = False
        tbl_c = ws_c.ListObjects("tblCustomers")
        if tbl_c.DataBodyRange is not None:
            n_c = tbl_c.DataBodyRange.Rows.Count
            ws_c.Range(f"E11:I{10 + n_c}").Interior.Color = bgr(INPUT_YELLOW)
            ws_c.Range(f"K11:P{10 + n_c}").Interior.Color = bgr(INPUT_YELLOW)

    if "12_Customer_Ledger" in sheet_names:
        ws_l = wb.Worksheets("12_Customer_Ledger")
        mark_manual_input(ws_l, "E7", add_recessed_border=True)
        mark_manual_input(ws_l, "K7:L7", add_recessed_border=True)

    if "13_Due_Report" in sheet_names:
        ws_d = wb.Worksheets("13_Due_Report")
        mark_manual_input(ws_d, "E10", add_recessed_border=True)
        mark_manual_input(ws_d, "G10", add_recessed_border=True)

    if "09_Product_Master" in sheet_names:
        ws_p = wb.Worksheets("09_Product_Master")
        mark_manual_input(ws_p, "E8:I8", add_recessed_border=True)
        ws_p.Range("D8").Locked = True
        ws_p.Range("D8").FormulaHidden = True
        ws_p.Range("D8").Interior.Color = bgr(PEARL_SLATE)
        ws_p.Range("AC8").Locked = True
        ws_p.Range("AC8").FormulaHidden = True
        ws_p.Columns("AC").Hidden = True
        # Read-only main Product & Price Master grid (D12:J500 locked, non-yellow alternating fills)
        ws_p.Range("D12:J500").Locked = True
        ws_p.Range("D12:J500").Interior.Color = bgr(PURE_WHITE)
        ws_p.Range("D12:I500").FormulaHidden = False
        ws_p.Range("J12:J500").FormulaHidden = True
        ws_p.Range("H12:H500").NumberFormat = "#,##0.00"
        ws_p.Range("J12:J500").NumberFormat = "#,##0.00"
        tbl_p = ws_p.ListObjects("tblProducts")
        if tbl_p.DataBodyRange is not None:
            for r_off in range(1, tbl_p.DataBodyRange.Rows.Count + 1):
                rr = tbl_p.DataBodyRange.Rows(r_off)
                rr.Locked = True
                rr.Interior.Color = bgr("#F8FAFC" if (rr.Row % 2 == 0) else PURE_WHITE)

    if "10_Vehicle_Master" in sheet_names:
        ws_v = wb.Worksheets("10_Vehicle_Master")
        mark_manual_input(ws_v, "D8", add_recessed_border=True)
        mark_manual_input(ws_v, "F8:H8", add_recessed_border=True)
        ws_v.Range("E8").Locked = True
        ws_v.Range("E8").FormulaHidden = True
        ws_v.Range("E8").Interior.Color = bgr(PURE_WHITE)
        ws_v.Range("AC8").Locked = True
        ws_v.Range("AC8").FormulaHidden = True
        ws_v.Columns("AC").Hidden = True
        # Read-only main Vehicle Registry grid (D11:I2000 locked, non-yellow alternating fills)
        ws_v.Range("D11:I2000").Locked = True
        ws_v.Range("D11:I2000").Interior.Color = bgr(PURE_WHITE)
        ws_v.Range("D11:D500").FormulaHidden = True
        ws_v.Range("F11:F500").FormulaHidden = True
        ws_v.Range("E11:E500,G11:I500").FormulaHidden = False
        tbl_v = ws_v.ListObjects("tblVehicles")
        if tbl_v.DataBodyRange is not None:
            for r_off in range(1, tbl_v.DataBodyRange.Rows.Count + 1):
                rr = tbl_v.DataBodyRange.Rows(r_off)
                rr.Locked = True
                rr.Interior.Color = bgr("#F8FAFC" if (rr.Row % 2 == 0) else PURE_WHITE)

    if "Settings" in sheet_names:
        ws_s = wb.Worksheets("Settings")
        # Lock Signatory fields remain editable in Soft Yellow on Settings
        mark_manual_input(ws_s, "F6:I19", add_recessed_border=True)
        mark_manual_input(ws_s, "F25:H25", add_recessed_border=True)
        mark_manual_input(ws_s, "F32:I34", add_recessed_border=True)
        ws_s.Range("F27:H27").Locked = True
        ws_s.Range("F27:H27").FormulaHidden = False
        ws_s.Range("F27:H27").Interior.Color = bgr(PEARL_SLATE)
        ws_s.Range("F27:H27").Font.Color = bgr(SLATE_700)
        # Row 43 (ACC-01) auto-syncs F43:M43 directly from Settings Business Setup (locked formulas)
        ws_s.Range("E43").Locked = False
        ws_s.Range("E43").FormulaHidden = False
        ws_s.Range("E43").Interior.Color = bgr(INPUT_YELLOW)
        ws_s.Range("F43:M43").Locked = True
        ws_s.Range("F43:M43").FormulaHidden = True
        ws_s.Range("F43:M43").Interior.Color = bgr(PURE_WHITE)
        ws_s.Range("E44:M50").Locked = False
        ws_s.Range("E44:M50").FormulaHidden = False
        tbl_own = ws_s.ListObjects("tblOwnerAccounts")
        if tbl_own.DataBodyRange is not None:
            n_own = tbl_own.DataBodyRange.Rows.Count
            if n_own > 1:
                ws_s.Range(f"E44:M{42 + n_own}").Interior.Color = bgr(INPUT_YELLOW)

    if "14_User_Admin" in sheet_names:
        ws_ua = wb.Worksheets("14_User_Admin")
        ws_ua.Range("E7:F48").Locked = False
        ws_ua.Range("E7:F48").FormulaHidden = False
        ws_ua.Range("H7:H48").Locked = False
        ws_ua.Range("H7:H48").FormulaHidden = False
        ws_ua.Range("L7:U48").Locked = False
        ws_ua.Range("L7:U48").FormulaHidden = False
        tbl_u = ws_ua.ListObjects("tblUsers")
        if tbl_u.DataBodyRange is not None:
            n_u = tbl_u.DataBodyRange.Rows.Count
            ws_ua.Range(f"E7:F{6 + n_u}").Interior.Color = bgr(INPUT_YELLOW)
            ws_ua.Range(f"H7:H{6 + n_u}").Interior.Color = bgr(INPUT_YELLOW)
            ws_ua.Range(f"L7:U{6 + n_u}").Interior.Color = bgr(INPUT_YELLOW)
        # Ensure Password Code (Col G) & Audit Log remain strictly Locked + Hidden
        ws_ua.Range("G7:G48").Locked = True
        ws_ua.Range("G7:G48").FormulaHidden = True
        ws_ua.Range("G7:G48").Interior.Color = bgr(PURE_WHITE)

    if "17_Daily_Sales_Log" in sheet_names:
        ws_ds = wb.Worksheets("17_Daily_Sales_Log")
        mark_manual_input(ws_ds, "E7:F7", add_recessed_border=True)
        mark_manual_input(ws_ds, "H7:L7", add_recessed_border=True)
        mark_manual_input(ws_ds, "G8", add_recessed_border=True)
        mark_manual_input(ws_ds, "I8", add_recessed_border=True)
        mark_manual_input(ws_ds, "K8", add_recessed_border=True)
        for lock_addr in ("D7", "G7", "M7:O7"):
            lr = ws_ds.Range(lock_addr)
            lr.Locked = True
            lr.FormulaHidden = True
            lr.Interior.Color = bgr(PURE_WHITE)

    if "18_Daily_Summary_Report" in sheet_names:
        ws_dr = wb.Worksheets("18_Daily_Summary_Report")
        mark_manual_input(ws_dr, "F8", add_recessed_border=True)

    # Ensure persistent Dark Navy Sidebar A1:C1000 stays Locked + Hidden on ALL 20 sheets
    for ws_sb in wb.Worksheets:
        ws_sb.Range("A1:C1000").Locked = True
        ws_sb.Range("A1:C1000").FormulaHidden = True

    # 3. Apply Tamper-Proof Protection + Software View across EVERY sheet (preserving FreezePanes)
    for ws in wb.Worksheets:
        ws.Activate()
        excel.ActiveWindow.DisplayHeadings = False
        excel.ActiveWindow.DisplayGridlines = False
        ws.Protect(
            Password=sheet_pass,
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            UserInterfaceOnly=True,
            AllowFiltering=True,
            AllowSorting=True,
        )


def check_all_sheet_errors(wb) -> list[tuple[str, str, str]]:
    """Scan used ranges of all worksheets for Excel formula errors."""
    error_tokens = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
    found: list[tuple[str, str, str]] = []
    for ws in wb.Worksheets:
        used = ws.UsedRange
        vals = used.Value
        if vals is None:
            continue
        start_row = used.Row
        start_col = used.Column
        if not isinstance(vals, tuple):
            vals = ((vals,),)
        for r_idx, row in enumerate(vals):
            if not isinstance(row, tuple):
                row = (row,)
            for c_idx, cell_val in enumerate(row):
                if isinstance(cell_val, int) and cell_val in (
                    -2146826281, -2146826246, -2146826259, -2146826288,
                    -2146826252, -2146826265, -2146826273,
                ):
                    cell = ws.Cells(start_row + r_idx, start_col + c_idx)
                    found.append((ws.Name, str(cell.Address), str(cell.Text)))
                elif isinstance(cell_val, str) and any(cell_val.strip().upper() == err for err in error_tokens):
                    cell = ws.Cells(start_row + r_idx, start_col + c_idx)
                    found.append((ws.Name, str(cell.Address), cell_val))
    return found


def create_pre_update_backup(base_dir: Path, dst_path: Path) -> Optional[Path]:
    """Create timestamped + rolling pre-update backup in Backups\\ before overwriting FINAL.xlsm."""
    if not dst_path.exists():
        return None

    backup_dir = base_dir / "Backups"
    backup_dir.mkdir(parents=True, exist_ok=True)

    ver_tag = APP_VERSION.lstrip("v")
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    snap_path = backup_dir / f"BuildX_Pump_Manager_v{ver_tag}_{ts}.xlsm"
    latest_path = backup_dir / "BuildX_Pump_Manager_LATEST_BACKUP.xlsm"

    shutil.copy2(dst_path, snap_path)
    shutil.copy2(dst_path, latest_path)

    # Retain only the newest 15 timestamped snapshots
    snapshots = sorted(
        backup_dir.glob("BuildX_Pump_Manager_v*.xlsm"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    for stale in snapshots[15:]:
        try:
            stale.unlink()
        except Exception:
            pass

    return snap_path


def export_release_package(base_dir: Path, src_final_path: Path, sheet_pass: str) -> Path:
    """Export clean Release\\BuildX_Pump_Manager_<ver>_RELEASE.xlsm (demo transactions/vehicles cleared; masters/accounts/roles preserved), latest.json & README_RELEASE.md."""
    if not sheet_pass:
        raise ValueError("Worksheet protection password cannot be empty.")
    release_dir = base_dir / "Release"
    release_dir.mkdir(parents=True, exist_ok=True)
    rel_xlsm = release_dir / f"BuildX_Pump_Manager_{APP_VERSION}_RELEASE.xlsm"
    if rel_xlsm.exists():
        os.remove(rel_xlsm)
    shutil.copy2(src_final_path, rel_xlsm)

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False
        excel.AutomationSecurity = 1  # EnableEvents=False suppresses Workbook_Open while allowing macro Run()

        wb = excel.Workbooks.Open(str(rel_xlsm), UpdateLinks=0, ReadOnly=False)
        excel.Calculation = -4135  # xlCalculationManual

        for i in range(1, wb.Worksheets.Count + 1):
            ws_u = wb.Worksheets(i)
            if ws_u.ProtectContents:
                ws_u.Unprotect(sheet_pass)

        # 1. Clear demo bills on 06_Bill_Register (shifted +3 cols by A:C Sidebar)
        ws_reg = wb.Worksheets("06_Bill_Register")
        last_reg = max(7, ws_reg.Cells(ws_reg.Rows.Count, "D").End(-4162).Row)
        for col_l in ("D", "E", "G", "I", "J", "M", "O", "Q", "T"):
            ws_reg.Range(f"{col_l}7:{col_l}{last_reg}").ClearContents()

        # 2. Clear demo items on 07_Bill_Items_DB (preserve Col K formula)
        ws_itm = wb.Worksheets("07_Bill_Items_DB")
        last_itm = max(7, ws_itm.Cells(ws_itm.Rows.Count, "E").End(-4162).Row, ws_itm.Cells(ws_itm.Rows.Count, "D").End(-4162).Row)
        for col_l in ("D", "E", "F", "G", "H", "I", "J", "L"):
            ws_itm.Range(f"{col_l}7:{col_l}{last_itm}").ClearContents()

        # 3. Clear demo payments on 11_Payment_Register (keep tblPayments & Col 4 formula)
        ws_pay = wb.Worksheets("11_Payment_Register")
        tbl_pay = ws_pay.ListObjects("tblPayments")
        while tbl_pay.ListRows.Count > 1:
            tbl_pay.ListRows(tbl_pay.ListRows.Count).Delete()
        if not (tbl_pay.DataBodyRange is None):
            for c_idx in (1, 2, 3, 5, 6, 7, 8, 9, 10, 11):
                tbl_pay.DataBodyRange.Cells(1, c_idx).ClearContents()

        # 4. Clear demo daily entries on 17_Daily_Sales_Log (keep tblDailySales & Cols 3, 5, 11 formulas)
        ws_ds = wb.Worksheets("17_Daily_Sales_Log")
        tbl_ds = ws_ds.ListObjects("tblDailySales")
        while tbl_ds.ListRows.Count > 1:
            tbl_ds.ListRows(tbl_ds.ListRows.Count).Delete()
        if not (tbl_ds.DataBodyRange is None):
            for c_idx in (1, 2, 4, 6, 7, 8, 9, 10, 12):
                tbl_ds.DataBodyRange.Cells(1, c_idx).ClearContents()

        # 5. Clear demo-bill vehicles on 10_Vehicle_Master (keep tblVehicles & Cols 1, 3 formulas)
        ws_veh = wb.Worksheets("10_Vehicle_Master")
        tbl_veh = ws_veh.ListObjects("tblVehicles")
        while tbl_veh.ListRows.Count > 1:
            tbl_veh.ListRows(tbl_veh.ListRows.Count).Delete()
        if not (tbl_veh.DataBodyRange is None):
            for c_idx in (2, 4, 5, 6):
                tbl_veh.DataBodyRange.Cells(1, c_idx).ClearContents()
        ws_veh.Range("D8,F8:G8").ClearContents()
        ws_veh.Range("H8").Value = "Active"
        ws_veh.Range("AC8").Value = 0
        ws_veh.Range("D6").Value = "ADD / EDIT VEHICLE (Read-Only Grid Below — Select a row & click 'Edit Selected' or enter new above)"
        ws_veh.Range("D6:I6").Interior.Color = bgr(BUILDX_ORANGE_SOFT)

        # 5a-prod. Reset 09_Product_Master input form state (keep tblProducts catalog & Col J formulas)
        ws_pm_rel = wb.Worksheets("09_Product_Master")
        ws_pm_rel.Range("E8:H8").ClearContents()
        ws_pm_rel.Range("I8").Value = "Active"
        ws_pm_rel.Range("AC8").Value = 0
        ws_pm_rel.Range("D6").Value = "ADD / EDIT PRODUCT (Read-Only Grid Below — Use Form Above or Select Row + 'Edit Selected')"
        ws_pm_rel.Range("D6:J6").Interior.Color = bgr(BUILDX_ORANGE_SOFT)

        # 5b. Clear preloaded customers on 08_Customer_Master (keep tblCustomers & Col 7 SUMIFS formula)
        ws_cm = wb.Worksheets("08_Customer_Master")
        tbl_cm = ws_cm.ListObjects("tblCustomers")
        while tbl_cm.ListRows.Count > 1:
            tbl_cm.ListRows(tbl_cm.ListRows.Count).Delete()
        if not (tbl_cm.DataBodyRange is None):
            for c_idx in (1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13):
                tbl_cm.DataBodyRange.Cells(1, c_idx).ClearContents()

        # 5c. Reset station/bank PII in Settings & strip ACC-02/ACC-03 (keep ACC-01 live linked formulas)
        ws_set = wb.Worksheets("Settings")
        clean_profile = {
            6: "YOUR FILLING STATION NAME",
            7: "Station Address, City - Postcode",
            8: "01XXXXXXXXX",
            9: "billing@yourstation.com",
            10: "",
            11: "",
            12: "Manager",
            13: "YOUR STATION ACCOUNT NAME",
            14: "",
            15: "",
            16: "",
            18: "",
            19: "",
            32: "",
            33: "",
            34: "",
        }
        for r_idx, p_val in clean_profile.items():
            ws_set.Range(f"F{r_idx}").Value = p_val

        tbl_own = ws_set.ListObjects("tblOwnerAccounts")
        while tbl_own.ListRows.Count > 1:
            tbl_own.ListRows(tbl_own.ListRows.Count).Delete()
        wb.Worksheets("03_Credit_Memo").Range("R37").Value = "ACC-01"

        # 6. Clear demo pre-selected customer on Topsheet & Ledger, reset 03_Credit_Memo cleanly & refresh dependent reports
        wb.Worksheets("04_Topsheet").Range("E8").ClearContents()
        wb.Worksheets("12_Customer_Ledger").Range("E7").ClearContents()
        excel.Calculation = -4105  # xlCalculationAutomatic
        excel.Run("NewClearBill")
        excel.Run("GenerateDynamicTopsheet")
        excel.Run("GenerateCustomerLedger")
        excel.Run("RefreshDueReport", "HIGH")
        excel.Run("RefreshDiscountLedger")
        wb.Worksheets("18_Daily_Summary_Report").Activate()
        excel.Run("RefreshDailyCustomerReport")
        excel.Run("SyncMemoVehicleDropdown")
        excel.Run("RefreshMemoItemBorders")
        excel.Run("RefreshMemoOwnerInspector")
        excel.Run("SyncCustomerTaxRates")
        excel.Run("RefreshMemoTaxButtonStyle")

        # 7. Clear 15_Audit_Log to 0 rows AFTER refresh macros (zero operational/PII rows in clean client release)
        ws_aud = wb.Worksheets("15_Audit_Log")
        tbl_aud = ws_aud.ListObjects("tblAuditLog")
        while tbl_aud.ListRows.Count > 1:
            tbl_aud.ListRows(tbl_aud.ListRows.Count).Delete()
        if not (tbl_aud.DataBodyRange is None):
            tbl_aud.DataBodyRange.Rows(1).ClearContents()

        apply_formula_locking_yellow_inputs_and_protection(excel, wb, sheet_pass)
        excel.CalculateFull()

        errors = check_all_sheet_errors(wb)
        if errors:
            raise RuntimeError(f"Release workbook formula errors: {errors}")

        ws_dash = wb.Worksheets("02_Dashboard")
        ws_dash.Activate()
        ws_dash.Range("E5").Select()
        excel.ActiveWindow.ScrollRow = 1
        excel.ActiveWindow.ScrollColumn = 1
        excel.ActiveWindow.DisplayHeadings = False
        excel.ActiveWindow.DisplayGridlines = False
        excel.ActiveWindow.DisplayWorkbookTabs = False

        # Compile entire VBAProject to catch any syntax/compile errors and persist compiled p-code
        vbe = excel.VBE
        vbe.MainWindow.Visible = True
        vbe.ActiveVBProject = wb.VBProject
        comp_ctrl = None
        for ctrl in vbe.CommandBars("Menu Bar").Controls("&Debug").Controls:
            if ctrl.Id == 578:
                comp_ctrl = ctrl
                break
        if comp_ctrl is not None and comp_ctrl.Enabled:
            comp_ctrl.Execute()
            time.sleep(0.5)
        if comp_ctrl is not None and comp_ctrl.Enabled:
            raise RuntimeError("VBE Compile VBAProject did not complete cleanly (Id=578 still enabled).")
        vbe.MainWindow.Visible = False
        print("Verification: VBE Compile VBAProject passed (0 syntax/compile errors)!", flush=True)

        excel.ScreenUpdating = True
        excel.EnableEvents = True
        wb.Save()
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    sha256_hex = hashlib.sha256(rel_xlsm.read_bytes()).hexdigest()

    manifest = {
        "version": APP_VERSION,
        "filename": rel_xlsm.name,
        "released_at": RELEASE_DATE,
        "product": SOFTWARE_NAME,
        "tagline": SOFTWARE_TAGLINE,
        "subtitle": SOFTWARE_SUBTITLE,
        "station": "M/S. SARKER BROTHERS FILLING STATION",
        "download_url": f"https://github.com/buildxit/buildx-pump-billing/releases/download/{APP_VERSION}/{rel_xlsm.name}",
        "sha256": sha256_hex,
        "changelog": [
            "v2.4.7 Transparent Memo Discount & Month-Wise Discount Ledger: Added dedicated Less / Discount row (Row 38) inside Credit Memo printable summary (auto-hides on Print/PDF when 0.00) with J39 = MAX(0, Subtotal + VAT + IT - Less) & live SpellTaka sync",
            "Reconciled 06_Bill_Register columns: Subtotal (H) + VAT Amt (J) + IT Amt (M) = Gross Total (R), and Gross Total (R) - Less Amt (Q) = Net Grand Total (K), plus Dashboard TOTAL BILLED (NET) Gross & Discount breakdown",
            "Added protected 19_Discount_Ledger sheet (20/20 sheets protected w/ UserInterfaceOnly) showing Gross/Discount/Net KPIs, Month-Wise Discount Summary table, and Click-to-Drilldown Customer Discount Breakdown (double-click opens Memo)",
            "Retained locked Customer Master Auto VAT% & IT%, 1-click 'Add VAT & IT' button, BUILDX_SHEET_PASS protection & clean client release bundle in Releases/v2.4.7/",
        ],
        "migration_notes": (
            "Never overwrite your active workbook in place. Keep your existing file closed during launch, "
            "open the downloaded release from Updates\\, log in, and use Settings -> Import Old Data "
            "(ImportDataFromPreviousVersion) to safely transfer historical bills, items, customers, payments, daily sales, and owner accounts."
        ),
        "support": {
            "developer": "Md. Sohel Rana",
            "company": "BuildX Engineering Ltd.",
            "whatsapp": "01711-370852",
            "email": "buildxengineeringltd@gmail.com",
        },
    }
    latest_json_path = release_dir / "latest.json"
    latest_json_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")

    readme_txt = (
        f"# {SOFTWARE_NAME} — Release {APP_VERSION}\n\n"
        f"> **{SOFTWARE_TAGLINE}**  \n"
        f"> *{SOFTWARE_SUBTITLE}*\n\n"
        f"- **Station / Business:** M/S. SARKER BROTHERS FILLING STATION (Kalikapur, Chowrasta, Patuakhali Sadar - 8600)\n"
        f"- **Released:** {RELEASE_DATE}\n"
        f"- **Release File:** `{rel_xlsm.name}`\n"
        f"- **Primary Workbook Name:** `BuildX_Pump_Manager_FINAL.xlsm` *(legacy name: `Sarker_Brothers_Auto_Bill_System_FINAL.xlsm`)*\n"
        f"- **Sample CSV Templates:** `Release/BuildX_Customer_Import_Sample.csv`, `Release/BuildX_Vehicle_Import_Sample.csv`, `Release/BuildX_Product_Import_Sample.csv`\n"
        f"- **SHA-256:** `{sha256_hex}`\n"
        f"- **Support:** Md. Sohel Rana | WhatsApp: `01711-370852` | Email: `buildxengineeringltd@gmail.com`\n\n"
        "## Fresh Installation\n"
        f"1. Copy `{rel_xlsm.name}` into a dedicated local folder (e.g., `D:\\BuildX_Billing\\`).\n"
        "2. Enable Macros when Excel opens and sign in with default Admin (`buildx` / `123456` — change password in `Users` right away).\n"
        "3. The Update Manifest URL (`Settings!C27`) is pre-configured & locked by BuildX to `https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/latest.json`.\n\n"
        "## Data-Safe Upgrade from an Earlier Version\n"
        "1. Open your existing workbook (including legacy `Sarker_Brothers_Auto_Bill_System_*.xlsm`) and click `Settings -> Backup Now` (or `Check Update -> Backup & Download Update`, which saves the new release inside `Updates\\` and generates `Updates\\Update_Runner.vbs`).\n"
        f"2. Open `{rel_xlsm.name}` from `Updates\\` and log in as `Admin` or `Manager`.\n"
        "3. Open `Settings -> Import Old Data` (runs `ImportDataFromPreviousVersion`), select your previous `.xlsm` file, and confirm — all historical bills, line items, customers & Opening B/F, products, vehicles, payment receipts, daily sales, owner accounts, users, and audit logs transfer safely without overwriting formulas or VBA.\n"
    )
    readme_path = release_dir / "README_RELEASE.md"
    readme_path.write_text(readme_txt, encoding="utf-8")

    # Populate versioned release bundle directory (Releases/<version>/) with clean artifacts & SHA256SUMS.txt
    ver_release_dir = base_dir / "Releases" / APP_VERSION
    ver_release_dir.mkdir(parents=True, exist_ok=True)
    bundle_files = [
        rel_xlsm,
        latest_json_path,
        readme_path,
        release_dir / "BuildX_Customer_Import_Sample.csv",
        release_dir / "BuildX_Vehicle_Import_Sample.csv",
        release_dir / "BuildX_Product_Import_Sample.csv",
    ]
    sha_lines: list[str] = []
    for src_art in bundle_files:
        if src_art.exists():
            dst_art = ver_release_dir / src_art.name
            if src_art.resolve() != dst_art.resolve():
                shutil.copy2(src_art, dst_art)
            art_sha = hashlib.sha256(dst_art.read_bytes()).hexdigest()
            sha_lines.append(f"{art_sha}  {dst_art.name}")
    (ver_release_dir / "SHA256SUMS.txt").write_text("\n".join(sha_lines) + "\n", encoding="utf-8")

    print(f"Exported clean release package: {rel_xlsm} (SHA256={sha256_hex})", flush=True)
    print(f"Archived release bundle + SHA256SUMS.txt: {ver_release_dir}", flush=True)
    return rel_xlsm


def build_final_workbook(base_dir: Path) -> int:
    sheet_pass = resolve_sheet_pass()
    src_path = base_dir / "Sarker_Brothers_Auto_Bill_System_v1.xlsx"
    dst_path = base_dir / "BuildX_Pump_Manager_FINAL.xlsm"

    if not src_path.exists():
        print(f"ERROR: Source workbook not found: {src_path}", file=sys.stderr)
        return 1

    logo_src = dst_path if dst_path.exists() else (base_dir / "Sarker_Brothers_Auto_Bill_System_FINAL.xlsm")
    preserved_right_logo = _extract_named_picture_bytes(logo_src, "Logo_Right")
    backup_src = dst_path if dst_path.exists() else (base_dir / "Sarker_Brothers_Auto_Bill_System_FINAL.xlsm")
    backup_path = create_pre_update_backup(base_dir, backup_src)
    if backup_path is not None:
        print(f"[0/7] Pre-update backup saved: {backup_path}", flush=True)

    taka_ranges = collect_taka_ranges(src_path, shift=ROW_SHIFT)

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False
        excel.AutomationSecurity = 1  # EnableEvents=False suppresses Workbook_Open while allowing macro Run()

        print(f"[1/7] Loading workbook {src_path.name}...", flush=True)
        wb = excel.Workbooks.Open(str(src_path), UpdateLinks=0, ReadOnly=False)
        excel.Calculation = -4135  # xlCalculationManual

        if dst_path.exists():
            os.remove(dst_path)
        wb.SaveAs(str(dst_path), FileFormat=52)
        print(f"[2/7] Saved macro-enabled base: {dst_path.name}", flush=True)

        # Insert 2 rows at top of all 8 original non-dashboard sheets
        insert_top_nav_rows_on_all_sheets(excel, wb)
        scale_workbook_ranges_and_explorer(wb)
        upgrade_product_master_sheet(wb)
        expand_customer_master_tax_columns(wb)
        create_settings_sheet(wb)
        create_vehicle_master_sheet(wb)
        create_payment_register_sheet(wb)
        create_customer_ledger_sheet(wb)
        create_due_report_sheet(wb)
        create_user_admin_sheet(wb)
        create_audit_log_sheet(wb)
        has_dev_img, has_logo_img, dev_img_name, logo_img_name = create_developer_info_sheet(wb, base_dir)
        create_daily_sales_log_sheet(wb)
        create_daily_summary_report_sheet(wb)
        create_discount_ledger_sheet(wb)
        print(
            f"[3/7] Created Settings, Vehicles, Payments, Ledger, Due Report, User Admin, Audit Log, Developer Info & Daily Sales Log "
            f"(DevPhoto={dev_img_name or 'MISSING'}, BuildXLogo={logo_img_name or 'MISSING'})",
            flush=True,
        )

        # Inject VBA modules, events & UserForms
        vb_proj = wb.VBProject
        inject_or_replace_module(vb_proj, "modAutoBill", MOD_AUTO_BILL_VBA)
        inject_or_replace_module(vb_proj, "modNavigation", MOD_NAVIGATION_VBA)
        inject_or_replace_module(vb_proj, "modSettings", MOD_SETTINGS_VBA)
        inject_or_replace_module(vb_proj, "modAccounting", MOD_ACCOUNTING_VBA)
        mod_sec_code = MOD_SECURITY_VBA.replace("__BUILDX_SHEET_PASS_OBF__", encode_vba_xor_codes(sheet_pass))
        inject_or_replace_module(vb_proj, "modSecurity", mod_sec_code)
        inject_or_replace_module(vb_proj, "modBackupVersion", MOD_BACKUP_VERSION_VBA)
        inject_or_replace_module(vb_proj, "modDailySales", MOD_DAILY_SALES_VBA)
        inject_code_into_component(vb_proj, "ThisWorkbook", THIS_WORKBOOK_VBA)
        build_item_entry_form(vb_proj)
        build_payment_entry_form(vb_proj)
        build_login_form(vb_proj, base_dir, excel)
        build_change_password_form(vb_proj)
        build_add_user_form(vb_proj)
        build_monthly_gen_form(vb_proj)
        build_select_owner_account_form(vb_proj)
        build_daily_sale_entry_form(vb_proj)
        build_date_picker_form(vb_proj)
        build_customer_search_form(vb_proj)
        build_same_month_choice_form(vb_proj)
        build_memo_item_edit_form(vb_proj)
        build_update_center_form(vb_proj)

        ws_explorer = wb.Worksheets("05_Bill_Explorer")
        ws_explorer.Range("C7").NumberFormat = "@"
        inject_code_into_component(vb_proj, ws_explorer.CodeName, EXPLORER_EVENTS_VBA)

        ws_memo_ev = wb.Worksheets("03_Credit_Memo")
        inject_code_into_component(vb_proj, ws_memo_ev.CodeName, MEMO_EVENTS_VBA)

        ws_top_ev = wb.Worksheets("04_Topsheet")
        inject_code_into_component(vb_proj, ws_top_ev.CodeName, TOPSHEET_EVENTS_VBA)

        ws_pay_ev = wb.Worksheets("11_Payment_Register")
        inject_code_into_component(vb_proj, ws_pay_ev.CodeName, PAYMENT_EVENTS_VBA)

        ws_led_ev = wb.Worksheets("12_Customer_Ledger")
        inject_code_into_component(vb_proj, ws_led_ev.CodeName, LEDGER_EVENTS_VBA)

        ws_due_ev = wb.Worksheets("13_Due_Report")
        inject_code_into_component(vb_proj, ws_due_ev.CodeName, DUE_REPORT_EVENTS_VBA)

        ws_set_ev = wb.Worksheets("Settings")
        inject_code_into_component(vb_proj, ws_set_ev.CodeName, SETTINGS_EVENTS_VBA)

        ws_ua_ev = wb.Worksheets("14_User_Admin")
        inject_code_into_component(vb_proj, ws_ua_ev.CodeName, USER_ADMIN_EVENTS_VBA)

        ws_daily_ev = wb.Worksheets("17_Daily_Sales_Log")
        inject_code_into_component(vb_proj, ws_daily_ev.CodeName, DAILY_SALES_EVENTS_VBA)

        ws_daily_rpt_ev = wb.Worksheets("18_Daily_Summary_Report")
        inject_code_into_component(vb_proj, ws_daily_rpt_ev.CodeName, DAILY_SUMMARY_EVENTS_VBA)

        ws_disc_ev = wb.Worksheets("19_Discount_Ledger")
        inject_code_into_component(vb_proj, ws_disc_ev.CodeName, DISCOUNT_LEDGER_EVENTS_VBA)
        print(
            "[4/7] Injected VBA modules (incl. modSecurity & modDailySales), 6 UserForms, and sheet events",
            flush=True,
        )

        # Rebuild 02_Dashboard (NO row shift, references shifted sheets)
        redesign_dashboard(excel, wb, base_dir)
        print("[5/7] Built 02_Dashboard (sidebar w/ Security & Dev links, session controls, KPI cards, charts, tables)", flush=True)

        # Apply Light Banners, Monochrome Print, Action Buttons, CF, Footers, NumberFormats, then insert A:C Left Sidebar + Header + Dual Freeze
        print("  -> [6.1] style_sheet_banners_and_tables", flush=True)
        style_sheet_banners_and_tables(wb)
        print("  -> [6.2] polish_printable_sheets", flush=True)
        polish_printable_sheets(wb)
        print("  -> [6.3] apply_action_buttons", flush=True)
        apply_action_buttons(wb)
        print("  -> [6.4] apply_semantic_conditional_formatting", flush=True)
        apply_semantic_conditional_formatting(wb)
        print("  -> [6.5] apply_software_footers", flush=True)
        apply_software_footers(wb)
        print("  -> [6.6] enforce_tabular_alignment_and_strip_taka", flush=True)
        extra_cleaned = enforce_tabular_alignment_and_strip_taka(wb, taka_ranges)
        print("  -> [6.7] insert_left_sidebar_columns", flush=True)
        insert_left_sidebar_columns(excel, wb)
        print("  -> [6.8] build_sidebar_and_top_header_and_freeze_panes", flush=True)
        build_sidebar_and_top_header_and_freeze_panes(excel, wb)
        print(f"[6/7] Built Unified Left Sidebar, Slim Header, Dual Freeze Panes, Monochrome Print, Action Buttons & stripped Taka ({extra_cleaned} ranges)", flush=True)

        # Restore automatic calculation, embed logos, generate live Topsheet/Ledger/DueReport, protect & calculate
        excel.Calculation = -4105  # xlCalculationAutomatic
        excel.CalculateFull()
        embed_default_sbfs_logos(wb, src_path, preserved_right_logo)
        excel.Run("GenerateDynamicTopsheet")
        excel.Run("GenerateCustomerLedger", 1001)
        excel.Run("RefreshDueReport", "HIGH")
        excel.Run("RefreshDiscountLedger")
        wb.Worksheets("18_Daily_Summary_Report").Activate()
        excel.Run("RefreshDailyCustomerReport")
        excel.Run("SyncMemoVehicleDropdown")
        excel.Run("RefreshMemoItemBorders")
        excel.Run("RefreshMemoOwnerInspector")
        excel.Run("SyncCustomerTaxRates")
        excel.Run("RefreshMemoTaxButtonStyle")
        apply_formula_locking_yellow_inputs_and_protection(excel, wb, sheet_pass)
        excel.Run("SyncMemoDiscountRowVisibility")
        excel.CalculateFull()
        print("DailyRpt PrintArea:", repr(wb.Worksheets("18_Daily_Summary_Report").PageSetup.PrintArea), flush=True)

        ws_memo = wb.Worksheets("03_Credit_Memo")
        f36_val = str(ws_memo.Range("F36").Value)
        m39_val = ws_memo.Range("M39").Value
        print(f"[7/7] Recalculated & Protected: 03_Credit_Memo!M39 = {m39_val} | F36 = {f36_val!r}", flush=True)

        errors = check_all_sheet_errors(wb)
        if errors:
            print("FORMULA ERRORS FOUND:", errors, file=sys.stderr, flush=True)
        else:
            print("Verification: 0 formula errors across all worksheets!", flush=True)

        # Software / App Mode: Hide Formula Bar, Headings, Gridlines & Bottom Sheet Tabs, land on 02_Dashboard!E5
        ws_dash = wb.Worksheets("02_Dashboard")
        ws_dash.Activate()
        ws_dash.Range("E5").Select()
        excel.ActiveWindow.ScrollRow = 1
        excel.ActiveWindow.ScrollColumn = 1
        excel.ActiveWindow.DisplayHeadings = False
        excel.ActiveWindow.DisplayGridlines = False
        excel.ActiveWindow.DisplayWorkbookTabs = False

        # Compile entire VBAProject to catch any syntax/compile errors and persist compiled p-code
        vbe = excel.VBE
        vbe.MainWindow.Visible = True
        vbe.ActiveVBProject = vb_proj
        comp_ctrl = None
        for ctrl in vbe.CommandBars("Menu Bar").Controls("&Debug").Controls:
            if ctrl.Id == 578:
                comp_ctrl = ctrl
                break
        if comp_ctrl is not None and comp_ctrl.Enabled:
            comp_ctrl.Execute()
            time.sleep(0.5)
        if comp_ctrl is not None and comp_ctrl.Enabled:
            raise RuntimeError("VBE Compile VBAProject did not complete cleanly (Id=578 still enabled).")
        vbe.MainWindow.Visible = False
        print("Verification: VBE Compile VBAProject passed (0 syntax/compile errors)!", flush=True)

        excel.ScreenUpdating = True
        excel.EnableEvents = True
        wb.Save()
        wb.Close(SaveChanges=False)
        wb = None
        excel.Quit()
        excel = None
        pythoncom.CoUninitialize()
        print(f"Successfully saved final workbook (Software Mode + Protected): {dst_path}", flush=True)
        if not errors:
            export_release_package(base_dir, dst_path, sheet_pass)
        return 0 if not errors else 2

    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


if __name__ == "__main__":
    raise SystemExit(build_final_workbook(Path(__file__).resolve().parent))
