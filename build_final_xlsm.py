"""Automates conversion of Sarker_Brothers_Auto_Bill_System_v1.xlsx into
BuildX_Pump_Manager_FINAL.xlsm via Excel COM (win32com.client),
applying:
- Option 2 Global Navigation Architecture (Dashboard Left Sidebar + Frozen Top Nav Bar on all other sheets)
- Hidden Bottom Excel Sheet Tabs (App Mode) + ToggleSheetTabs() admin helper
- +2 row shift across all 8 original non-dashboard sheets
- BuildX Soft Neumorphic 3D Light-Theme UI (#FF5507 active accents, #E8EEF5 porcelain surfaces)
- 100% Pure Monochrome Print areas (03_Credit_Memo!A3:K48 and 04_Topsheet!A3:K35)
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
APP_VERSION = "v2.4.5"
RELEASE_DATE = "2026-12-20"
BUILD_CHANNEL = "Production / Neumorphic 3D"
VERSION_HISTORY = (
    ("v2.4.5", "2026-12-20", "BuildX Pump Manager v2.4.5 brand release naming (BuildX_Pump_Manager_FINAL.xlsm, BuildX_Pump_Manager_v2.4.5_RELEASE.xlsm, BuildX_Customer/Vehicle_Import_Sample.csv), login logo branding, Auto-Save & 30-file rolling AutoBackup, and zero-demo release export."),
    ("v2.4.4", "2026-12-19", "Locked Billing Details (Customer ID, Memo No., Bill Date/Month), dynamic Customer Vehicle dropdown + Credit Memo Add Vehicle button, uniform Totals/IT% borders, and centralized Business Setup (Dealer Line & Trade License) synced to all headers."),
    ("v2.4.3", "2026-12-19", "Added 1-click Sample CSV template downloaders & sheet buttons on Customer Master (DownloadCustomerSampleTemplate) and Vehicle Master (DownloadVehicleSampleTemplate) with GitHub raw download + offline fallback."),
    ("v2.4.2", "2026-12-19", "Final Enterprise Release: Standardized 4-tier monochrome headers & italic footer, frmUpdateCenter + latest.json downloader/Update_Runner.vbs, ImportDataFromPreviousVersion, ImportCustomersAndVehicles, Jr. Manager & Cashier RBAC, Car-Wise Topsheet & Smart Line Editor."),
    ("v2.4.1", "18-Dec-2026", "Standardized 4-tier corporate print header across Credit Memo, Topsheet, Ledger, Due & Daily Summary reports; fixed Row 5/6 height clipping, BIN wrapping, symmetrical logo frames & Topsheet spacer rows."),
    ("v2.4.0", "18-Dec-2026", "Added Smart Credit Memo Item Editor (frmMemoItemEdit w/ live product search, edit/add/insert/delete-shift-up/move up & down, row double-click & non-print Line Editor buttons + Audit Log)."),
    ("v2.3.9", "18-Dec-2026", "Redesigned 03_Credit_Memo into 2050-ready modern enterprise monochrome layout (crisp header vertical divider, equal-height BILL TO/DETAILS cards w/ auto-wrap Vehicle No., unified Totals & Words block, bank & footer polish)."),
    ("v2.3.8", "18-Dec-2026", "Standardized strict 4-tier print header (Name -> Address -> Contact -> Report Title) synced to active Owner Account across Credit Memo, Topsheet, Ledger, Due Report & Daily Entry Report."),
    ("v2.3.7", "18-Dec-2026", "Standardized 2-tier print header on 18_Daily_Summary_Report/04_Topsheet/12_Customer_Ledger, widened Report Date to C7 (fixes ### & label clip)."),
    ("v2.3.6", "18-Dec-2026", "Tuned 18_Daily_Summary_Report for compact A4 Portrait (6-7 active products on 1 page, 19pt/22pt/28pt/30pt heights, PrintTitleRows & CZ col reset)."),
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
    return f"BX1${h:08X}${''.join(out_hex)}"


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

    custIdVal = wsMemo.Range("J11").Value
    custNameCheck = Trim(CStr(wsMemo.Range("C12").Value & ""))
    memoNo = Trim(CStr(wsMemo.Range("J12").Value & ""))
    billDateVal = wsMemo.Range("J13").Value
    vehicleNo = Trim(CStr(wsMemo.Range("J15").Value & ""))

    If Trim(CStr(custIdVal & "")) = "" Then
        MsgBox "Please enter or select a Customer ID in cell J11.", vbExclamation, "Validation Error"
        wsMemo.Activate
        wsMemo.Range("J11").Select
        Exit Sub
    End If

    If custNameCheck = "" Or StrComp(custNameCheck, "Not Found", vbTextCompare) = 0 Then
        MsgBox "Customer ID '" & CStr(custIdVal) & "' was not found in 08_Customer_Master.", vbExclamation, "Invalid Customer ID"
        wsMemo.Activate
        wsMemo.Range("J11").Select
        Exit Sub
    End If

    If memoNo = "" Then
        MsgBox "Please enter a Memo No. in cell J12.", vbExclamation, "Validation Error"
        wsMemo.Activate
        wsMemo.Range("J12").Select
        Exit Sub
    End If

    If IsEmpty(billDateVal) Or Not IsDate(billDateVal) Then
        MsgBox "Please enter a valid Bill Date in cell J13.", vbExclamation, "Validation Error"
        wsMemo.Activate
        wsMemo.Range("J13").Select
        Exit Sub
    End If

    billDate = CDate(billDateVal)
    billMonth = Format(billDate, "mmmm yyyy")

    If IsNumeric(wsMemo.Range("C35").Value) And Trim(CStr(wsMemo.Range("C35").Value & "")) <> "" Then
        totalIndent = CDbl(wsMemo.Range("C35").Value)
    Else
        totalIndent = 0
    End If

    If IsNumeric(wsMemo.Range("I36").Value) And Trim(CStr(wsMemo.Range("I36").Value & "")) <> "" Then
        vatPct = CDbl(wsMemo.Range("I36").Value)
    Else
        vatPct = 0
    End If

    If IsNumeric(wsMemo.Range("I37").Value) And Trim(CStr(wsMemo.Range("I37").Value & "")) <> "" Then
        itPct = CDbl(wsMemo.Range("I37").Value)
    Else
        itPct = 0
    End If

    If vatPct < 0# Or vatPct > 0.5# Then
        MsgBox "VAT % (" & Format(vatPct, "0.0%") & ") must be between 0.0% and 50.0% (0.00 to 0.50)." & vbCrLf & _
               "Tip: Type '5%' or '0.05' for 5% (do not enter 5 without %).", vbExclamation, "Invalid VAT %"
        wsMemo.Activate
        wsMemo.Range("I36").Select
        Exit Sub
    End If

    If itPct < 0# Or itPct > 0.5# Then
        MsgBox "IT % (" & Format(itPct, "0.0%") & ") must be between 0.0% and 50.0% (0.00 to 0.50)." & vbCrLf & _
               "Tip: Type '1%' or '0.01' for 1% (do not enter 1 without %).", vbExclamation, "Invalid IT %"
        wsMemo.Activate
        wsMemo.Range("I37").Select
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
        wsMemo.Range("J11").Select
        Exit Sub
    End If
    If StrComp(custStatusStr, "Inactive", vbTextCompare) = 0 Then
        MsgBox "Customer '" & custNameCheck & "' (ID: " & CStr(custIdVal) & ") is INACTIVE in 08_Customer_Master. Billing is blocked.", vbExclamation, "Inactive Customer"
        wsMemo.Activate
        wsMemo.Range("J11").Select
        Exit Sub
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
        prodName = Trim(CStr(wsMemo.Cells(r, "B").Value & ""))
        qtyVal = wsMemo.Cells(r, "H").Value
        priceVal = wsMemo.Cells(r, "I").Value

        If prodName <> "" Then
            If dictProdStat.Exists(prodName) Then
                If StrComp(CStr(dictProdStat(prodName)), "Inactive", vbTextCompare) = 0 Then
                    MsgBox "Row " & r & ": Product '" & prodName & "' is marked INACTIVE in 09_Product_Master.", vbExclamation, "Inactive Product"
                    wsMemo.Activate
                    wsMemo.Cells(r, "B").Select
                    Exit Sub
                End If
            End If
            If Not IsNumeric(qtyVal) Or Trim(CStr(qtyVal & "")) = "" Or Val(qtyVal) <= 0 Then
                MsgBox "Row " & r & ": Please enter a valid quantity (> 0) for '" & prodName & "'.", vbExclamation, "Validation Error"
                wsMemo.Activate
                wsMemo.Cells(r, "H").Select
                Exit Sub
            End If
            If Not IsNumeric(priceVal) Or Trim(CStr(priceVal & "")) = "" Or Val(priceVal) < 0 Then
                MsgBox "Row " & r & ": Invalid unit price for '" & prodName & "'.", vbExclamation, "Validation Error"
                wsMemo.Activate
                wsMemo.Cells(r, "I").Select
                Exit Sub
            End If
            If Val(priceVal) <= 0# Then
                If Not dictProdStat.Exists(prodName) Then
                    MsgBox "Row " & r & ": Product '" & prodName & "' is not in 09_Product_Master and has a 0.00 unit rate. Select a valid product or enter an override rate in column M.", vbExclamation, "Unknown Product / Zero Rate"
                    wsMemo.Activate
                    wsMemo.Cells(r, "B").Select
                    Exit Sub
                ElseIf MsgBox("Row " & r & ": Unit Price for '" & prodName & "' is 0.00. Save this line item at zero rate?", vbExclamation + vbYesNo + vbDefaultButton2, "Confirm Zero Rate") <> vbYes Then
                    wsMemo.Activate
                    wsMemo.Cells(r, "M").Select
                    Exit Sub
                End If
            End If
            itemCount = itemCount + 1
        ElseIf Trim(CStr(qtyVal & "")) <> "" Then
            MsgBox "Row " & r & ": Quantity is entered without a Product Name in column B.", vbExclamation, "Validation Error"
            wsMemo.Activate
            wsMemo.Cells(r, "B").Select
            Exit Sub
        End If
    Next r

    If itemCount = 0 Then
        MsgBox "Please add at least one line item (rows 20-34) before saving.", vbExclamation, "No Line Items"
        wsMemo.Activate
        wsMemo.Range("B20").Select
        Exit Sub
    End If

    Dim lastRegRow As Long
    Dim existingRow As Long
    Dim targetRegRow As Long
    Dim isUpdate As Boolean
    Dim statusVal As String
    Dim resp As VbMsgBoxResult

    lastRegRow = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    If lastRegRow < 6 Then lastRegRow = 6

    existingRow = 0
    For r = 7 To lastRegRow
        If StrComp(Trim(CStr(wsReg.Cells(r, "A").Value & "")), memoNo, vbTextCompare) = 0 Then
            existingRow = r
            Exit For
        End If
    Next r

    ' Guard against silently losing line items 16+ in 07_Bill_Items_DB (both existing bills and multi-page splits)
    Dim chkLastItm As Long, dbExistingCnt As Long
    chkLastItm = wsItems.Cells(wsItems.Rows.Count, "B").End(xlUp).Row
    dbExistingCnt = 0
    If chkLastItm >= 7 Then
        For r = 7 To chkLastItm
            If StrComp(Trim(CStr(wsItems.Cells(r, "B").Value & "")), memoNo, vbTextCompare) = 0 Then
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
        statusVal = Trim(CStr(wsReg.Cells(targetRegRow, "N").Value & ""))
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
                prodName = Trim(CStr(wsMemo.Cells(r, "B").Value & ""))
                If prodName <> "" Then
                    mCnt = mCnt + 1
                    ReDim Preserve mNames(1 To mCnt)
                    ReDim Preserve mDescs(1 To mCnt)
                    ReDim Preserve mQtys(1 To mCnt)
                    ReDim Preserve mRates(1 To mCnt)
                    mNames(mCnt) = prodName
                    mDescs(mCnt) = Trim(CStr(wsMemo.Cells(r, "E").Value & ""))
                    mQtys(mCnt) = CDbl(wsMemo.Cells(r, "H").Value)
                    mRates(mCnt) = CDbl(wsMemo.Cells(r, "I").Value)
                End If
            Next r
            Dim dailyRefStr As String
            dailyRefStr = Trim(CStr(wsMemo.Range("O7").Value & ""))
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
        fCols = Array("C", "E", "H", "J", "K", "M", "O", "P")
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

    ' Update only non-formula header columns (A, B, D, F, G, I, L, N)
    wsReg.Cells(targetRegRow, "A").Value = memoNo
    wsReg.Cells(targetRegRow, "B").Value = billDate
    wsReg.Cells(targetRegRow, "D").Value = custIdVal
    wsReg.Cells(targetRegRow, "F").Value = vehicleNo
    wsReg.Cells(targetRegRow, "G").Value = totalIndent
    wsReg.Cells(targetRegRow, "I").Value = vatPct
    wsReg.Cells(targetRegRow, "L").Value = itPct
    wsReg.Cells(targetRegRow, "N").Value = statusVal

    ' Delete old line items for this Memo No in 07_Bill_Items_DB (Col B, from row 7)
    Dim lastItemRow As Long
    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "B").End(xlUp).Row
    If lastItemRow >= 7 Then
        For r = lastItemRow To 7 Step -1
            If StrComp(Trim(CStr(wsItems.Cells(r, "B").Value & "")), memoNo, vbTextCompare) = 0 Then
                wsItems.Rows(r).Delete xlShiftUp
            End If
        Next r
    End If

    ' Insert updated/new line items into 07_Bill_Items_DB with plain numeric format
    Dim nextItemRow As Long
    Dim itemSeq As Long

    nextItemRow = wsItems.Cells(wsItems.Rows.Count, "B").End(xlUp).Row + 1
    If nextItemRow < 7 Then nextItemRow = 7

    itemSeq = 0
    For r = 20 To 34
        prodName = Trim(CStr(wsMemo.Cells(r, "B").Value & ""))
        If prodName <> "" Then
            itemSeq = itemSeq + 1
            wsItems.Cells(nextItemRow, "A").Value = memoNo & "-" & Format(itemSeq, "00")
            wsItems.Cells(nextItemRow, "B").Value = memoNo
            wsItems.Cells(nextItemRow, "C").Value = wsMemo.Cells(r, "A").Value
            wsItems.Cells(nextItemRow, "D").Value = prodName
            wsItems.Cells(nextItemRow, "E").Value = Trim(CStr(wsMemo.Cells(r, "E").Value & ""))
            wsItems.Cells(nextItemRow, "F").Value = CDbl(wsMemo.Cells(r, "H").Value)
            wsItems.Cells(nextItemRow, "G").Value = CDbl(wsMemo.Cells(r, "I").Value)
            wsItems.Cells(nextItemRow, "H").Formula = "=ROUND(F" & nextItemRow & "*G" & nextItemRow & ",2)"

            wsItems.Cells(nextItemRow, "F").NumberFormat = "#,##0.00"
            wsItems.Cells(nextItemRow, "G").NumberFormat = "#,##0.00"
            wsItems.Cells(nextItemRow, "H").NumberFormat = "#,##0.00"
            wsItems.Cells(nextItemRow, "F").HorizontalAlignment = xlRight
            wsItems.Cells(nextItemRow, "G").HorizontalAlignment = xlRight
            wsItems.Cells(nextItemRow, "H").HorizontalAlignment = xlRight
            wsItems.Cells(nextItemRow, "I").NumberFormat = "@"
            wsItems.Cells(nextItemRow, "I").Value = billMonth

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
    dailyRefs = Trim(CStr(wsMemo.Range("O7").Value & ""))
    If dailyRefs <> "" Then
        modDailySales.MarkDailyEntriesBilled dailyRefs
        wsMemo.Range("O7").MergeArea.ClearContents
    End If

    Application.Calculation = prevCalc
    Application.Calculate
    Application.ScreenUpdating = prevScreen

    Dim actionLabel As String
    actionLabel = IIf(isUpdate, "updated", "saved")
    modSecurity.LogAudit "CreditMemo", IIf(isUpdate, "BILL_UPDATED", "BILL_SAVED"), memoNo & " | Cust:" & CStr(custIdVal) & " | Total:" & Format(Val(wsMemo.Range("J38").Value), "#,##0.00")
    modBackupVersion.SafeAutoSaveWorkbook
    MsgBox "Bill '" & memoNo & "' " & actionLabel & " successfully!" & vbCrLf & _
           "Line Items: " & itemSeq & vbCrLf & _
           "Grand Total: BDT " & Format(Val(wsMemo.Range("J38").Value), "#,##0.00"), _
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
                               "Load Bill to Edit", Trim(CStr(wsMemo.Range("J12").Value & ""))))
    End If
    If memoNo = "" Then Exit Sub

    Dim lastRegRow As Long
    Dim regRow As Long
    Dim r As Long

    lastRegRow = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    regRow = 0
    For r = 7 To lastRegRow
        If StrComp(Trim(CStr(wsReg.Cells(r, "A").Value & "")), memoNo, vbTextCompare) = 0 Then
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

    wsMemo.Range("J11").Value = wsReg.Cells(regRow, "D").Value
    wsMemo.Range("J12").Value = wsReg.Cells(regRow, "A").Value
    wsMemo.Range("J13").Value = wsReg.Cells(regRow, "B").Value
    wsMemo.Range("J15").Value = wsReg.Cells(regRow, "F").Value
    wsMemo.Range("C35").Value = wsReg.Cells(regRow, "G").Value

    If IsNumeric(wsReg.Cells(regRow, "I").Value) And Trim(CStr(wsReg.Cells(regRow, "I").Value & "")) <> "" Then
        wsMemo.Range("I36").Value = CDbl(wsReg.Cells(regRow, "I").Value)
    Else
        wsMemo.Range("I36").Value = 0
    End If

    If IsNumeric(wsReg.Cells(regRow, "L").Value) And Trim(CStr(wsReg.Cells(regRow, "L").Value & "")) <> "" Then
        wsMemo.Range("I37").Value = CDbl(wsReg.Cells(regRow, "L").Value)
    Else
        wsMemo.Range("I37").Value = 0
    End If

    Dim lastItemRow As Long
    Dim memoRow As Long
    Dim savedPrice As Double
    Dim masterPrice As Double
    Dim overflowWarned As Boolean

    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "B").End(xlUp).Row
    memoRow = 20
    overflowWarned = False

    If lastItemRow >= 7 Then
        For r = 7 To lastItemRow
            If StrComp(Trim(CStr(wsItems.Cells(r, "B").Value & "")), memoNo, vbTextCompare) = 0 Then
                If memoRow > 34 Then
                    overflowWarned = True
                    Exit For
                End If
                wsMemo.Cells(memoRow, "B").Value = wsItems.Cells(r, "D").Value
                wsMemo.Cells(memoRow, "E").Value = wsItems.Cells(r, "E").Value
                wsMemo.Cells(memoRow, "H").Value = wsItems.Cells(r, "F").Value

                wsMemo.Range("N" & memoRow).Calculate
                masterPrice = Val(wsMemo.Range("N" & memoRow).Value)
                savedPrice = Val(wsItems.Cells(r, "G").Value)

                If Abs(savedPrice - masterPrice) > 0.0001 Then
                    wsMemo.Cells(memoRow, "M").Value = savedPrice
                Else
                    wsMemo.Cells(memoRow, "M").ClearContents
                End If

                memoRow = memoRow + 1
            End If
        Next r
    End If

    Application.Calculation = prevCalc
    Application.Calculate
    RefreshMemoItemBorders
    SyncMemoVehicleDropdown
    If Trim(CStr(wsMemo.Range("O37").Value & "")) = "" Then
        wsMemo.Range("O37").Value = "ACC-01"
    End If
    RefreshMemoOwnerInspector
    gIsLoadingBill = False
    If wasProtMemo Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If

    wsMemo.Activate
    wsMemo.Range("J15").Select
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
    wsMemo.Range("J12").Value = Trim(CStr(wsMemo.Range("O6").Value & ""))
    wsMemo.Range("J13").Value = Date

    RefreshMemoItemBorders
    SyncMemoVehicleDropdown
    If Trim(CStr(wsMemo.Range("O37").Value & "")) = "" Then
        wsMemo.Range("O37").Value = "ACC-01"
    End If
    RefreshMemoOwnerInspector
    Application.Calculate
    If wasProtMemo Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If
    wsMemo.Activate
    wsMemo.Range("J15").Select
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

    Dim r As Long
    Dim edge As Variant
    Dim hairColor As Long
    Dim blackColor As Long
    Dim yellowColor As Long

    hairColor = RGB(229, 231, 235)   ' #E5E7EB
    blackColor = RGB(0, 0, 0)        ' #000000
    yellowColor = RGB(254, 249, 195) ' #FEF9C3 screen-only manual input

    With ws.Range("A20:K34")
        .Interior.Color = RGB(255, 255, 255)
        For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            .Borders(CLng(edge)).LineStyle = xlNone
        Next edge
    End With
    ws.Range("B20:H34").Interior.Color = yellowColor
    ws.Range("M20:M34").Interior.Color = yellowColor

    For r = 20 To 33
        If Trim(CStr(ws.Cells(r, "B").Value & "")) <> "" Then
            With ws.Range("A" & r & ":K" & r).Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = hairColor
            End With
        End If
    Next r

    With ws.Range("A34:K34").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = blackColor
    End With
    AdjustMemoWrapRowHeights ws
    ApplyBrandPrintFooter ws
    Exit Sub

ErrHandler:
    ' Non-fatal UI refresh guard
End Sub


Public Sub AdjustMemoWrapRowHeights(Optional ByVal wsMemo As Worksheet = Nothing)
    On Error GoTo ErrHandler
    If wsMemo Is Nothing Then Set wsMemo = ThisWorkbook.Worksheets("03_Credit_Memo")

    Dim lenCust As Long, lenAddr As Long, lenVeh As Long, lenSubj As Long
    lenCust = Len(Trim(CStr(wsMemo.Range("C12").Value & "")))
    lenAddr = Len(Trim(CStr(wsMemo.Range("C13").Value & "")))
    lenVeh = Len(Trim(CStr(wsMemo.Range("J15").Value & "")))
    lenSubj = Len(Trim(CStr(wsMemo.Range("C17").Value & "")))

    wsMemo.Rows(11).RowHeight = 21.0
    wsMemo.Rows(12).RowHeight = IIf(lenCust > 34, 30.0, 21.0)
    wsMemo.Rows(13).RowHeight = IIf(lenAddr > 36, 30.0, 21.0)
    wsMemo.Rows(14).RowHeight = 21.0
    If lenVeh > 42 Then
        wsMemo.Rows(15).RowHeight = 38.0
    ElseIf lenVeh > 20 Then
        wsMemo.Rows(15).RowHeight = 29.0
    Else
        wsMemo.Rows(15).RowHeight = 21.0
    End If
    wsMemo.Rows(17).RowHeight = IIf(lenSubj > 72, 32.0, 25.0)
ErrHandler:
End Sub


Public Sub AddNewCustomer()
    On Error GoTo ErrHandler
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub

    Dim wsCust As Worksheet
    Set wsCust = ThisWorkbook.Worksheets("08_Customer_Master")

    Dim custName As String
    custName = Trim(CStr(wsCust.Range("C8").Value & ""))
    If custName = "" Then
        MsgBox "Please enter Customer / Organization Name in cell C8 before adding.", vbExclamation, "Validation Error"
        wsCust.Activate
        wsCust.Range("C8").Select
        Exit Sub
    End If

    wsCust.Range("A8").Calculate
    Dim newId As Variant
    Dim desig As String
    Dim addr As String
    Dim phone As String
    Dim statusVal As String

    newId = wsCust.Range("A8").Value
    desig = Trim(CStr(wsCust.Range("B8").Value & ""))
    addr = Trim(CStr(wsCust.Range("D8").Value & ""))
    phone = Trim(CStr(wsCust.Range("E8").Value & ""))
    statusVal = Trim(CStr(wsCust.Range("F8").Value & ""))
    If statusVal = "" Then statusVal = "Active"

    Dim vatDef As Double
    Dim itDef As Double
    Dim bfAmt As Double
    Dim bfDateVal As Variant
    vatDef = IIf(IsNumeric(wsCust.Range("H8").Value) And Trim(CStr(wsCust.Range("H8").Value & "")) <> "", Val(wsCust.Range("H8").Value), 0)
    itDef = IIf(IsNumeric(wsCust.Range("I8").Value) And Trim(CStr(wsCust.Range("I8").Value & "")) <> "", Val(wsCust.Range("I8").Value), 0)
    bfAmt = IIf(IsNumeric(wsCust.Range("J8").Value) And Trim(CStr(wsCust.Range("J8").Value & "")) <> "", Val(wsCust.Range("J8").Value), 0)
    bfDateVal = wsCust.Range("K8").Value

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
        newRow.Range.Cells(1, 7).Formula = "=SUMIFS('06_Bill_Register'!$K$7:$K$5002,'06_Bill_Register'!$D$7:$D$5002,A" & newRow.Range.Row & ")"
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

    wsCust.Range("B8:E8").ClearContents
    wsCust.Range("H8:I8").Value = 0
    wsCust.Range("J8").Value = 0
    wsCust.Range("K8").ClearContents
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
    custStr = Trim(CStr(wsMemo.Range("J11").Value & ""))

    Dim vatRate As Double
    Dim itRate As Double
    vatRate = 0
    itRate = 0

    Dim tbl As ListObject
    Set tbl = wsCust.ListObjects("tblCustomers")
    If Not tbl.DataBodyRange Is Nothing And custStr <> "" Then
        Dim rIdx As Long
        For rIdx = 1 To tbl.DataBodyRange.Rows.Count
            Dim rowCid As String
            rowCid = Trim(CStr(tbl.DataBodyRange.Cells(rIdx, 1).Value & ""))
            If rowCid <> "" And StrComp(rowCid, "Customer ID", vbTextCompare) <> 0 Then
                If StrComp(rowCid, custStr, vbTextCompare) = 0 Then
                    If IsNumeric(tbl.DataBodyRange.Cells(rIdx, 8).Value) Then
                        vatRate = Val(tbl.DataBodyRange.Cells(rIdx, 8).Value)
                    End If
                    If IsNumeric(tbl.DataBodyRange.Cells(rIdx, 9).Value) Then
                        itRate = Val(tbl.DataBodyRange.Cells(rIdx, 9).Value)
                    End If
                    Exit For
                End If
            End If
        Next rIdx
    End If

    wsMemo.Range("I36").NumberFormat = "0.0%"
    wsMemo.Range("I36").Value = vatRate
    wsMemo.Range("I37").NumberFormat = "0.0%"
    wsMemo.Range("I37").Value = itRate
ErrHandler:
    ' Non-fatal tax sync guard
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
    activeAcc = Trim(CStr(wsMemo.Range("O37").Value & ""))
    If activeAcc = "" Then
        activeAcc = "ACC-01"
        wsMemo.Range("O37").Value = activeAcc
    End If

    Dim r As Long
    For r = 39 To 46
        wsMemo.Cells(r, "M").MergeArea.ClearContents
    Next r

    Dim tbl As ListObject
    Set tbl = wsSet.ListObjects("tblOwnerAccounts")
    If tbl.DataBodyRange Is Nothing Then
        wsMemo.Range("O38").Value = "0 Accounts"
        wsMemo.Cells(39, "M").Value = "Add Business Owner accounts in Settings (tblOwnerAccounts)."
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
            If outLineRow <= 46 Then
                Dim tagTxt As String
                If StrComp(accId, activeAcc, vbTextCompare) = 0 Then
                    tagTxt = "[ACTIVE] "
                Else
                    tagTxt = ""
                End If
                wsMemo.Cells(outLineRow, "M").Value = tagTxt & accId & " | " & Left(bizName, 25) & " | A/C:" & bankNo & " (" & Left(bankName, 14) & ")"
                outLineRow = outLineRow + 1
            End If
        End If
    Next r

    If totalCount = 0 Then
        wsMemo.Range("O38").Value = "0 Accounts"
        wsMemo.Cells(39, "M").Value = "No active Owner Accounts configured in Settings."
    ElseIf totalCount = 1 Then
        wsMemo.Range("O38").Value = "1 Owner Account"
    Else
        wsMemo.Range("O38").Value = CStr(totalCount) & " Owner Accounts"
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
        lr.Range.Cells(1, 1).Formula = "=IF(OR(B" & rowNum & "="""",D" & rowNum & "=""""),"""",B" & rowNum & "&""|""&UPPER(TRIM(D" & rowNum & ")))"
    End If
    If Not lr.Range.Cells(1, 3).HasFormula Then
        lr.Range.Cells(1, 3).Formula = "=IF(B" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(B" & rowNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""Unknown""))"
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
    custStr = Trim(CStr(wsMemo.Range("J11").Value & ""))

    Dim wasProtMemo As Boolean
    wasProtMemo = wsMemo.ProtectContents
    If wasProtMemo Then wsMemo.Unprotect modSecurity.SHEET_PASS()

    wsMemo.Range("AA100:AA350").ClearContents
    wsMemo.Columns("AA").Hidden = True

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
                            wsMemo.Cells(100 + matchCount, "AA").NumberFormat = "@"
                            wsMemo.Cells(100 + matchCount, "AA").Value = rowVeh
                            matchCount = matchCount + 1
                        End If
                    End If
                End If
            Next rIdx
        End If
    End If

    With wsMemo.Range("J15").Validation
        .Delete
        If matchCount > 0 Then
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Operator:=xlBetween, Formula1:="=$AA$100:$AA$" & (99 + matchCount)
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
    custStr = Trim(CStr(wsMemo.Range("J11").Value & ""))
    If custStr = "" Then
        MsgBox "Please select a Customer first (via Search Customer) before adding a vehicle.", vbExclamation, "Select Customer"
        Exit Sub
    End If

    Dim vehNo As String
    vehNo = Trim(InputBox("Enter new Vehicle / Gari No. for Customer ID " & custStr & " (" & Trim(CStr(wsMemo.Range("C12").Value & "")) & "):", "Quick Add Vehicle"))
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
    custStr = Trim(CStr(wsMemo.Range("J11").Value & ""))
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
        lr.Range.Cells(1, 1).Formula = "=IF(OR(B" & rowNum & "="""",D" & rowNum & "=""""),"""",B" & rowNum & "&""|""&UPPER(TRIM(D" & rowNum & ")))"
        lr.Range.Cells(1, 1).Locked = True
        lr.Range.Cells(1, 1).FormulaHidden = True
        If IsNumeric(custStr) Then
            lr.Range.Cells(1, 2).NumberFormat = "0"
            lr.Range.Cells(1, 2).Value = CLng(Val(custStr))
        Else
            lr.Range.Cells(1, 2).NumberFormat = "@"
            lr.Range.Cells(1, 2).Value = custStr
        End If
        lr.Range.Cells(1, 3).Formula = "=IF(B" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(B" & rowNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""""))"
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
    wsMemo.Range("J15").Value = vehNo
    If wasProtMemo Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If

    Application.Calculate
    AdjustMemoWrapRowHeights wsMemo
    wsMemo.Activate
    wsMemo.Range("J15").Select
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

    Dim custIdVal As Variant
    Dim custNameCheck As String
    Dim vehNo As String
    Dim vehType As String
    Dim statusVal As String

    custIdVal = wsVeh.Range("A8").Value
    wsVeh.Range("B8").Calculate
    custNameCheck = Trim(CStr(wsVeh.Range("B8").Value & ""))
    vehNo = Trim(CStr(wsVeh.Range("C8").Value & ""))
    vehType = Trim(CStr(wsVeh.Range("D8").Value & ""))
    statusVal = Trim(CStr(wsVeh.Range("E8").Value & ""))
    If statusVal = "" Then statusVal = "Active"

    If Trim(CStr(custIdVal & "")) = "" Or custNameCheck = "" Or StrComp(custNameCheck, "Not Found", vbTextCompare) = 0 Then
        MsgBox "Please select a valid Customer ID in cell A8.", vbExclamation, "Validation Error"
        wsVeh.Activate
        wsVeh.Range("A8").Select
        Exit Sub
    End If

    If vehNo = "" Then
        MsgBox "Please enter Vehicle / Gari No. in cell C8.", vbExclamation, "Validation Error"
        wsVeh.Activate
        wsVeh.Range("C8").Select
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
        newRow.Range.Cells(1, 1).Formula = "=IF(OR(B" & rowNum & "="""",D" & rowNum & "=""""),"""",B" & rowNum & "&""|""&UPPER(TRIM(D" & rowNum & ")))"
    End If
    If Not newRow.Range.Cells(1, 3).HasFormula Then
        newRow.Range.Cells(1, 3).Formula = "=IF(B" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(B" & rowNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""Unknown""))"
    End If
    newRow.Range.Cells(1, 1).Locked = True
    newRow.Range.Cells(1, 1).FormulaHidden = True
    newRow.Range.Cells(1, 3).Locked = True
    newRow.Range.Cells(1, 3).FormulaHidden = True

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsVeh
    End If

    wsVeh.Range("C8:D8").ClearContents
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

    custStr = Trim(CStr(wsTop.Range("B8").Value & ""))
    yrStr = Trim(CStr(wsTop.Range("I8").Value & ""))
    moStr = Trim(CStr(wsTop.Range("K8").Value & ""))
    targetMonth = Trim(moStr & " " & yrStr)

    ' Reset output grid cleanly (Rows 10:150, Cols A:T; plus clear any stale formulas in O10:P260)
    wsTop.Columns("A:T").Hidden = False
    With wsTop.Range("A10:T150")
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
    wsTop.Range("O10:P260").ClearContents

    ' Build Product Master lookup (name -> code)
    Dim lastProdMasterRow As Long
    lastProdMasterRow = wsProd.Cells(wsProd.Rows.Count, "B").End(xlUp).Row

    ' Collect matching bills from 06_Bill_Register and aggregate by Vehicle / Gari No.
    Dim lastRegRow As Long
    lastRegRow = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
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
        If Trim(CStr(wsReg.Cells(r, "A").Value & "")) <> "" Then
            wsReg.Cells(r, "C").Calculate
            wsReg.Cells(r, "K").Calculate
            If Trim(CStr(wsReg.Cells(r, "D").Value & "")) = custStr And _
               StrComp(Trim(CStr(wsReg.Cells(r, "C").Value & "")), targetMonth, vbTextCompare) = 0 Then
                Dim mNo As String, vRaw As String, vKey As String
                Dim bInd As Double, bGt As Double
                mNo = Trim(CStr(wsReg.Cells(r, "A").Value & ""))
                vRaw = Trim(CStr(wsReg.Cells(r, "F").Value & ""))
                If vRaw = "" Then
                    vRaw = mNo
                    vKey = "MEMO:" & UCase(mNo)
                Else
                    vKey = "VEH:" & UCase(vRaw)
                End If
                bInd = Val(wsReg.Cells(r, "G").Value)
                bGt = Val(wsReg.Cells(r, "K").Value)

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
    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "B").End(xlUp).Row
    Dim i As Long
    Dim p As Long

    If billCount > 0 And lastItemRow >= 7 Then
        For r = 7 To lastItemRow
            Dim itemMemo As String
            itemMemo = Trim(CStr(wsItems.Cells(r, "B").Value & ""))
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
                pName = Trim(CStr(wsItems.Cells(r, "D").Value & ""))
                pCode = CLng(Val(wsItems.Cells(r, "C").Value))
                If pCode = 0 And pName <> "" Then
                    Dim pr As Long
                    For pr = 8 To lastProdMasterRow
                        If StrComp(Trim(CStr(wsProd.Cells(pr, "B").Value & "")), pName, vbTextCompare) = 0 Then
                            pCode = CLng(Val(wsProd.Cells(pr, "A").Value))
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
                        qtyMatrix(targetVRow, pIdx) = qtyMatrix(targetVRow, pIdx) + Val(wsItems.Cells(r, "F").Value)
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

    totalCol = 4 + prodCount
    maxPrintCol = IIf(totalCol > 11, totalCol, 11)
    maxPrintLtr = ColNumToLetter(maxPrintCol)
    vehEndCol = 2 + IIf(totalCol < maxPrintCol, maxPrintCol - totalCol, 0)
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

    ' Set proportional column widths matching exact full printable width
    wsTop.Columns("A").ColumnWidth = 11.0
    If prodCount >= 7 Then
        wsTop.Columns("B").ColumnWidth = 24.0
        For p = 3 To maxPrintCol - 1
            wsTop.Columns(p).ColumnWidth = 11.5
        Next p
        wsTop.Columns(maxPrintCol).ColumnWidth = 14.0
    Else
        wsTop.Columns("B").ColumnWidth = 12.5
        wsTop.Columns("C").ColumnWidth = 11.5
        For p = 4 To 9
            wsTop.Columns(p).ColumnWidth = 11.0
        Next p
        wsTop.Columns("J").ColumnWidth = 11.5
        wsTop.Columns("K").ColumnWidth = 14.0
    End If
    If maxPrintCol < 20 Then
        wsTop.Columns(maxPrintCol + 1).ColumnWidth = 2.5
        For p = maxPrintCol + 2 To 20
            wsTop.Columns(p).ColumnWidth = IIf(p <= maxPrintCol + 3, 12.0, 8.5)
        Next p
    End If

    ' Strict 4-Tier Corporate Print Header (Rows 3-6) between Left Logo (A3:B6) & Right Logo (rightLogo..maxPrintCol)
    wsTop.Rows(3).RowHeight = 25.0
    wsTop.Rows(4).RowHeight = 19.0
    wsTop.Rows(5).RowHeight = 22.0
    wsTop.Rows(6).RowHeight = 22.0
    wsTop.Range("A3:T6").UnMerge
    wsTop.Range("A3:B6").ClearContents
    wsTop.Range(rightLogoLtr & "3:T6").ClearContents
    wsTop.Range("A7:T7").UnMerge
    wsTop.Range("A7:T7").ClearContents
    wsTop.Range("A9:T9").UnMerge
    wsTop.Range("A9:T9").ClearContents
    Dim spEd As Variant
    For Each spEd In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        wsTop.Range("A7:T7").Borders(CLng(spEd)).LineStyle = xlNone
        wsTop.Range("A9:T9").Borders(CLng(spEd)).LineStyle = xlNone
        wsTop.Range("A3:T6").Borders(CLng(spEd)).LineStyle = xlNone
        wsTop.Range("A8:T8").Borders(CLng(spEd)).LineStyle = xlNone
    Next spEd
    With wsTop.Range("B3:B6").Borders(xlEdgeRight)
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
    wsTop.Range("C3:" & hdrMidEndLtr & "3").Merge
    wsTop.Range("C3").Formula = "=IFERROR(INDEX(Settings!$C$43:$C$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C6)"
    With wsTop.Range("C3:" & hdrMidEndLtr & "3")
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
    wsTop.Range("C4:" & hdrMidEndLtr & "4").Merge
    wsTop.Range("C4").Formula = "=IF(TRIM(Settings!C18)<>"""",Settings!C18&CHAR(10),"""")&IFERROR(INDEX(Settings!$D$43:$D$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C7)"
    With wsTop.Range("C4:" & hdrMidEndLtr & "4")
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
    wsTop.Range("C5:" & hdrMidEndLtr & "5").Merge
    wsTop.Range("C5").Formula = "=IFERROR(INDEX(Settings!$E$43:$E$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C8&""  |  ""&Settings!C9&CHAR(10)&""TIN: ""&Settings!C10&""  •  BIN: ""&Settings!C11&IF(TRIM(Settings!C19)<>"""",""  •  Trade License: ""&Settings!C19,""""))"
    With wsTop.Range("C5:" & hdrMidEndLtr & "5")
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
    wsTop.Range("C6:" & hdrMidEndLtr & "6").Merge
    wsTop.Range("C6").Value = "CUSTOMER BILL TOPSHEET"
    With wsTop.Range("C6:" & hdrMidEndLtr & "6")
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "Calibri"
        .Font.Size = 12
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    With wsTop.Range("A3:" & maxPrintLtr & "6")
        .Interior.Color = RGB(255, 255, 255)
        .Borders(xlEdgeBottom).LineStyle = xlNone
    End With
    With wsTop.Range("A6:" & maxPrintLtr & "6").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(0, 0, 0)
    End With

    ' Re-center Logo_Left (A3:B6) and Logo_Right (rightLogo..maxPrintCol) if present without touching PrintObject
    On Error Resume Next
    Dim shLogo As Shape, rBox As Range, mw As Double, mh As Double
    Set shLogo = Nothing
    Set shLogo = wsTop.Shapes("Logo_Left")
    If Not shLogo Is Nothing Then
        Set rBox = wsTop.Range("A3:B6")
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
    wsTop.Range("A8").Value = "Cust ID:"
    wsTop.Range("A8").IndentLevel = 1
    wsTop.Range("A8").HorizontalAlignment = xlLeft
    wsTop.Range("C8").Value = "Customer:"
    wsTop.Range("C8").HorizontalAlignment = xlRight
    wsTop.Range("D8:G8").Merge
    wsTop.Range("D8").Formula = "=IF(B8="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(B8,'08_Customer_Master'!$A$11:$A$502,0)),""Not Found""))"
    With wsTop.Range("D8:G8")
        .WrapText = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
    End With
    wsTop.Rows(8).RowHeight = IIf(Len(Trim(CStr(wsTop.Range("D8").Value & ""))) > 36, 30.0, 24.0)
    With wsTop.Range("A8:" & maxPrintLtr & "8")
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(203, 213, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = RGB(203, 213, 225)
    End With

    ' Table Header Row 10 across exact full width A..maxPrintLtr
    wsTop.Rows(10).RowHeight = 28.0
    wsTop.Range("A10").Value = "SL No."
    wsTop.Range("A10").HorizontalAlignment = xlCenter
    If vehEndCol > 2 Then
        wsTop.Range("B10:" & vehEndLtr & "10").Merge
    End If
    wsTop.Range("B10").Value = "Gari / Vehicle No."
    wsTop.Range("B10:" & vehEndLtr & "10").HorizontalAlignment = xlLeft
    wsTop.Range("B10").IndentLevel = 1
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

    With wsTop.Range("A10:" & maxPrintLtr & "10")
        .Interior.Color = RGB(243, 244, 246)
        .Font.Size = 9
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
    If vehEndCol > 2 Then
        wsTop.Range("B11:" & vehEndLtr & "11").Merge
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
    With wsTop.Range("A11:" & maxPrintLtr & "11")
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
        wsTop.Range("A12:" & maxPrintLtr & "12").Merge
        wsTop.Range("A12").Value = "No bills recorded for Customer ID '" & custStr & "' in " & targetMonth & "."
        wsTop.Range("A12").Font.Size = 9.5
        wsTop.Range("A12").Font.Italic = True
        wsTop.Range("A12").Font.Color = RGB(75, 85, 99)
        wsTop.Range("A12").HorizontalAlignment = xlCenter
        wsTop.Range("A12").VerticalAlignment = xlCenter
        lastDataRow = 12
        totalRow = 13
    Else
        For i = 1 To vehCount
            r = 11 + i
            wsTop.Rows(r).RowHeight = IIf(Len(vehArr(i)) > 36 And prodCount >= 7, 29.0, 21.0)
            wsTop.Cells(r, 1).Value = i
            wsTop.Cells(r, 1).NumberFormat = "0"
            wsTop.Cells(r, 1).HorizontalAlignment = xlCenter

            If vehEndCol > 2 Then
                wsTop.Range("B" & r & ":" & vehEndLtr & r).Merge
            End If
            wsTop.Cells(r, 2).Value = vehArr(i)
            wsTop.Range("B" & r & ":" & vehEndLtr & r).HorizontalAlignment = xlLeft
            wsTop.Range("B" & r & ":" & vehEndLtr & r).WrapText = True
            wsTop.Cells(r, 2).IndentLevel = 1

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

            With wsTop.Range("A" & r & ":" & maxPrintLtr & r)
                .Font.Size = 9.5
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

    ' Totals Row across exact full width A..maxPrintLtr
    wsTop.Rows(totalRow).RowHeight = 24.0
    wsTop.Range("A" & totalRow & ":" & vehEndLtr & totalRow).Merge
    wsTop.Range("A" & totalRow).Value = "Total:"
    wsTop.Range("A" & totalRow).HorizontalAlignment = xlLeft
    wsTop.Range("A" & totalRow).IndentLevel = 1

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

    With wsTop.Range("A" & totalRow & ":" & maxPrintLtr & totalRow)
        .Interior.Color = RGB(243, 244, 246)
        .Font.Size = 10.5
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
    With wsTop.Range("A" & totalRow & ":" & vehEndLtr & totalRow)
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With

    ' Amount in Words Row (2 rows below Total, full width)
    Dim wordsRow As Long
    wordsRow = totalRow + 2
    wsTop.Rows(totalRow + 1).RowHeight = 10.0
    wsTop.Rows(wordsRow).RowHeight = 24.0
    wsTop.Range("A" & wordsRow & ":B" & wordsRow).Merge
    wsTop.Range("A" & wordsRow).Value = "Amount in Words:"
    With wsTop.Range("A" & wordsRow & ":B" & wordsRow)
        .Font.Size = 8.8
        .Font.Bold = True
        .Font.Color = RGB(75, 85, 99)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With

    wsTop.Range("C" & wordsRow & ":" & maxPrintLtr & wordsRow).Merge
    wsTop.Range("C" & wordsRow).Formula = "=IF(" & actualTotalLtr & totalRow & ">0, SpellTaka(" & actualTotalLtr & totalRow & "), """")"
    With wsTop.Range("C" & wordsRow & ":" & maxPrintLtr & wordsRow)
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
    If noteEndCol < 3 Then noteEndCol = 3
    wsTop.Range("A" & sigRow & ":" & ColNumToLetter(noteEndCol) & sigRow).Merge
    wsTop.Range("A" & sigRow).Value = "Note: Please verify and settle this monthly statement within 15 days of receipt."
    With wsTop.Range("A" & sigRow & ":" & ColNumToLetter(noteEndCol) & sigRow)
        .Font.Size = 8.2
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
        .Font.Size = 9.0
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
    wsTop.Range("A10:T150").Locked = True
    wsTop.Range("A10:T150").FormulaHidden = True

    With wsTop.PageSetup
        .PrintArea = "$A$3:$" & maxPrintLtr & "$" & sigRow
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
        .LeftMargin = Application.InchesToPoints(0.45)
        .RightMargin = Application.InchesToPoints(0.45)
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.45)
        .HeaderMargin = Application.InchesToPoints(0.2)
        .FooterMargin = Application.InchesToPoints(0.18)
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
        .CenterFooter = "&""Calibri,Italic""&8" & BrandPrintFooterText()
        .FooterMargin = Application.InchesToPoints(0.18)
        If .BottomMargin < Application.InchesToPoints(0.45) Then
            .BottomMargin = Application.InchesToPoints(0.45)
        End If
    End With
End Sub

Public Sub PrepareForCleanPrint(ByVal ws As Worksheet)
    On Error GoTo ErrHandler
    If ws Is Nothing Then Exit Sub
    ApplyBrandPrintFooter ws
    If ws.Name = "03_Credit_Memo" Then
        AdjustMemoWrapRowHeights ws
        ws.Range("J11:K15,B20:H34,C35:D35,I36:I37").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "04_Topsheet" Then
        ws.Range("B8,I8,K8").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "12_Customer_Ledger" Then
        ws.Range("B7,H7,I7").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "13_Due_Report" Then
        ws.Range("B10,D10").Interior.Color = RGB(255, 255, 255)
        ws.PageSetup.BlackAndWhite = True
    ElseIf ws.Name = "18_Daily_Summary_Report" Then
        ws.Range("C8").Interior.Color = RGB(255, 255, 255)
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
        ws.Range("J11:K14").Interior.Color = RGB(232, 238, 245) ' Locked non-input Pearl Slate
        ws.Range("J15:K15,B20:H34,M20:M34,C35:D35,I36:I37").Interior.Color = yellowCol
    ElseIf ws.Name = "04_Topsheet" Then
        ws.Range("B8,I8,K8").Interior.Color = yellowCol
    ElseIf ws.Name = "12_Customer_Ledger" Then
        ws.Range("B7,H7,I7").Interior.Color = yellowCol
    ElseIf ws.Name = "13_Due_Report" Then
        ws.Range("B10,D10").Interior.Color = yellowCol
    ElseIf ws.Name = "18_Daily_Summary_Report" Then
        ws.Range("C8").Interior.Color = yellowCol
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
        .PrintArea = "$A$3:$K$48"
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.45)
        .RightMargin = Application.InchesToPoints(0.45)
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.4)
        .HeaderMargin = Application.InchesToPoints(0.2)
        .FooterMargin = Application.InchesToPoints(0.2)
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
        modSecurity.LogAudit "CreditMemo", "BILL_PREVIEWED", Trim(CStr(wsMemo.Range("J12").Value & "")) & " | " & Trim(CStr(wsMemo.Range("C12").Value & ""))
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
        modSecurity.LogAudit "Topsheet", "TOPSHEET_PREVIEWED", Trim(CStr(wsTop.Range("B8").Value & "")) & " | " & Trim(CStr(wsTop.Range("K8").Value & "")) & " " & Trim(CStr(wsTop.Range("I8").Value & ""))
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
    memoNo = Trim(CStr(wsMemo.Range("J12").Value & ""))
    If memoNo = "" Then memoNo = "CreditMemo"

    custName = Trim(CStr(wsMemo.Range("C12").Value & ""))
    If custName = "" Or StrComp(custName, "Not Found", vbTextCompare) = 0 Then
        custName = "Customer"
    End If

    Dim pdfPath As String
    pdfPath = ThisWorkbook.Path & "\" & SanitizeFileName(memoNo) & "_" & SanitizeFileName(custName) & ".pdf"

    PrepareForCleanPrint wsMemo
    Application.Calculate
    With wsMemo.PageSetup
        .PrintArea = "$A$3:$K$48"
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
        .BlackAndWhite = True
        .LeftMargin = Application.InchesToPoints(0.45)
        .RightMargin = Application.InchesToPoints(0.45)
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.4)
        .HeaderMargin = Application.InchesToPoints(0.2)
        .FooterMargin = Application.InchesToPoints(0.2)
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
    wsMemo.Range("J11").MergeArea.ClearContents
    wsMemo.Range("J12").MergeArea.ClearContents
    wsMemo.Range("J13").MergeArea.ClearContents
    wsMemo.Range("J15").MergeArea.ClearContents
    wsMemo.Range("C35").MergeArea.ClearContents
    For r = 20 To 34
        wsMemo.Cells(r, "B").MergeArea.ClearContents
        wsMemo.Cells(r, "E").MergeArea.ClearContents
    Next r
    wsMemo.Range("H20:H34").ClearContents
    wsMemo.Range("M20:M34").ClearContents
    wsMemo.Range("I36:I37").Value = 0
    wsMemo.Range("O7").MergeArea.ClearContents
    If Trim(CStr(wsMemo.Range("O37").Value & "")) = "" Then
        wsMemo.Range("O37").Value = "ACC-01"
    End If
    RefreshMemoOwnerInspector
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

    If ws.Name = "03_Credit_Memo" And targetCell.Cells(1, 1).Address(False, False) = "J13" Then
        ws.Range("J14:K14").NumberFormat = "General"
        If Not ws.Range("J14").HasFormula Then
            ws.Range("J14").Formula = "=IF(J13="""","""",TEXT(J13,""mmmm yyyy""))"
        End If
        ws.Range("J14").Calculate
        ws.Range("O5").Calculate
    End If

    If wasProt Then
        modSecurity.ProtectSheetUIOnly ws
    End If
    Application.Calculate
    If ws.Name = "03_Credit_Memo" And targetCell.Cells(1, 1).Address(False, False) = "J13" Then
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
    PickDateForCell wsMemo.Range("J13")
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
    prevCust = Trim(CStr(wsMemo.Range("J11").Value & ""))
    If IsNumeric(custIdVal) Then
        wsMemo.Range("J11").Value = CLng(Val(custIdVal))
    Else
        wsMemo.Range("J11").Value = Trim(CStr(custIdVal & ""))
    End If
    Dim newCust As String
    newCust = Trim(CStr(wsMemo.Range("J11").Value & ""))
    If StrComp(prevCust, newCust, vbTextCompare) <> 0 Then
        wsMemo.Range("J15").MergeArea.ClearContents
        wsMemo.Range("O7").MergeArea.ClearContents
    End If

    If wasProt Then
        modSecurity.ProtectSheetUIOnly wsMemo
    End If

    SyncCustomerTaxRates
    SyncMemoVehicleDropdown
    Application.Calculate
    wsMemo.Activate
    wsMemo.Range("J15").Select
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
    lastReg = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    If lastReg >= 7 Then
        For r = 7 To lastReg
            Dim mNo As String, rCust As String, rYM As String
            mNo = Trim(CStr(wsReg.Cells(r, "A").Value & ""))
            rCust = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
            If mNo <> "" And StrComp(rCust, targetCust, vbTextCompare) = 0 Then
                If excludeMemo = "" Or StrComp(mNo, excludeMemo, vbTextCompare) <> 0 Then
                    rYM = ""
                    If IsDate(wsReg.Cells(r, "B").Value) Then
                        rYM = Format(CDate(wsReg.Cells(r, "B").Value), "yyyy-mm")
                    ElseIf StrComp(Trim(CStr(wsReg.Cells(r, "C").Value & "")), targetMonName, vbTextCompare) = 0 Then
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
                        If IsDate(wsReg.Cells(r, "B").Value) Then
                            dList(cnt) = Format(CDate(wsReg.Cells(r, "B").Value), "dd-mmm-yyyy")
                        Else
                            dList(cnt) = Trim(CStr(wsReg.Cells(r, "C").Value & ""))
                        End If
                        vList(cnt) = Trim(CStr(wsReg.Cells(r, "F").Value & ""))
                        wsReg.Cells(r, "K").Calculate
                        aList(cnt) = Format(Val(wsReg.Cells(r, "K").Value), "#,##0.00")
                        sList(cnt) = Trim(CStr(wsReg.Cells(r, "N").Value & ""))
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
    lastReg = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    regRow = 0
    For r = 7 To lastReg
        If StrComp(Trim(CStr(wsReg.Cells(r, "A").Value & "")), Trim(targetMemo), vbTextCompare) = 0 Then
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
    oldVat = Val(wsReg.Cells(regRow, "I").Value)
    oldIt = Val(wsReg.Cells(regRow, "L").Value)
    newVat = IIf(IsNumeric(wsMemo.Range("I36").Value) And Trim(CStr(wsMemo.Range("I36").Value & "")) <> "", Val(wsMemo.Range("I36").Value), 0#)
    newIt = IIf(IsNumeric(wsMemo.Range("I37").Value) And Trim(CStr(wsMemo.Range("I37").Value & "")) <> "", Val(wsMemo.Range("I37").Value), 0#)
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
    oldVeh = Trim(CStr(wsReg.Cells(regRow, "F").Value & ""))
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
    lastItemRow = wsItems.Cells(wsItems.Rows.Count, "B").End(xlUp).Row
    If lastItemRow >= 7 Then
        For r = 7 To lastItemRow
            If StrComp(Trim(CStr(wsItems.Cells(r, "B").Value & "")), Trim(targetMemo), vbTextCompare) = 0 Then
                mCount = mCount + 1
                ReDim Preserve mCodes(1 To mCount)
                ReDim Preserve mNames(1 To mCount)
                ReDim Preserve mDescs(1 To mCount)
                ReDim Preserve mQtys(1 To mCount)
                ReDim Preserve mRates(1 To mCount)
                mNames(mCount) = Trim(CStr(wsItems.Cells(r, "D").Value & ""))
                mCodes(mCount) = wsItems.Cells(r, "C").Value
                If Trim(CStr(mCodes(mCount) & "")) = "" And dictProdCode.Exists(mNames(mCount)) Then
                    mCodes(mCount) = dictProdCode(mNames(mCount))
                End If
                mDescs(mCount) = Trim(CStr(wsItems.Cells(r, "E").Value & ""))
                mQtys(mCount) = Val(wsItems.Cells(r, "F").Value)
                mRates(mCount) = Val(wsItems.Cells(r, "G").Value)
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

    wsReg.Cells(regRow, "G").Value = Val(wsReg.Cells(regRow, "G").Value) + addIndent
    If mergedVeh <> oldVeh And mergedVeh <> "" Then
        wsReg.Cells(regRow, "F").Value = mergedVeh
        If StrComp(mergedVeh, "Multiple Vehicles", vbTextCompare) <> 0 Then
            SyncVehicleToMaster wsReg.Cells(regRow, "D").Value, mergedVeh
        End If
    End If
    If Trim(newVeh) <> "" Then
        SyncVehicleToMaster wsReg.Cells(regRow, "D").Value, Trim(newVeh)
    End If
    If applyNewTax Then
        wsReg.Cells(regRow, "I").Value = newVat
        wsReg.Cells(regRow, "L").Value = newIt
    End If
    Dim prevBillStat As String
    prevBillStat = Trim(CStr(wsReg.Cells(regRow, "N").Value & ""))
    If prevBillStat = "" Or StrComp(prevBillStat, "Paid", vbTextCompare) = 0 Or StrComp(prevBillStat, "Settled", vbTextCompare) = 0 Then
        wsReg.Cells(regRow, "N").Value = "Saved"
    End If

    If lastItemRow >= 7 Then
        For r = lastItemRow To 7 Step -1
            If StrComp(Trim(CStr(wsItems.Cells(r, "B").Value & "")), Trim(targetMemo), vbTextCompare) = 0 Then
                wsItems.Rows(r).Delete xlShiftUp
            End If
        Next r
    End If

    Dim billMonthTxt As String
    If IsDate(wsReg.Cells(regRow, "B").Value) Then
        billMonthTxt = Format(CDate(wsReg.Cells(regRow, "B").Value), "mmmm yyyy")
    Else
        billMonthTxt = Trim(CStr(wsReg.Cells(regRow, "C").Value & ""))
    End If

    Dim nextItemRow As Long, itemSeq As Long
    nextItemRow = wsItems.Cells(wsItems.Rows.Count, "B").End(xlUp).Row + 1
    If nextItemRow < 7 Then nextItemRow = 7

    For itemSeq = 1 To mCount
        wsItems.Cells(nextItemRow, "A").Value = Trim(targetMemo) & "-" & Format(itemSeq, "00")
        wsItems.Cells(nextItemRow, "B").Value = Trim(targetMemo)
        wsItems.Cells(nextItemRow, "C").Value = mCodes(itemSeq)
        wsItems.Cells(nextItemRow, "D").Value = mNames(itemSeq)
        wsItems.Cells(nextItemRow, "E").Value = mDescs(itemSeq)
        wsItems.Cells(nextItemRow, "F").Value = mQtys(itemSeq)
        wsItems.Cells(nextItemRow, "G").Value = mRates(itemSeq)
        wsItems.Cells(nextItemRow, "H").Formula = "=ROUND(F" & nextItemRow & "*G" & nextItemRow & ",2)"
        wsItems.Cells(nextItemRow, "F").NumberFormat = "#,##0.00"
        wsItems.Cells(nextItemRow, "G").NumberFormat = "#,##0.00"
        wsItems.Cells(nextItemRow, "H").NumberFormat = "#,##0.00"
        wsItems.Cells(nextItemRow, "F").HorizontalAlignment = xlRight
        wsItems.Cells(nextItemRow, "G").HorizontalAlignment = xlRight
        wsItems.Cells(nextItemRow, "H").HorizontalAlignment = xlRight
        wsItems.Cells(nextItemRow, "I").NumberFormat = "@"
        wsItems.Cells(nextItemRow, "I").Value = billMonthTxt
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
    wsMemo.Range("O7").MergeArea.ClearContents
    Application.Calculate

    modSecurity.LogAudit "CreditMemo", "BILL_MERGED_EXISTING", targetMemo & " | AddedItems:" & CStr(newCount) & " | Total:" & Format(Val(wsMemo.Range("J38").Value), "#,##0.00")
    modBackupVersion.SafeAutoSaveWorkbook
    MsgBox "Added to existing bill '" & targetMemo & "' successfully!" & vbCrLf & _
           "Total Line Items: " & mCount & vbCrLf & _
           "Updated Grand Total: BDT " & Format(Val(wsMemo.Range("J38").Value), "#,##0.00"), _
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
            If Trim(CStr(wsMemo.Cells(k, "B").Value & "")) = "" Then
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
    prodNm = Trim(CStr(wsMemo.Cells(r, "B").Value & ""))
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
        If ThisWorkbook.Worksheets("03_Credit_Memo").Cells(r, "B").Value <> "" And r = 20 Then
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
        If Trim(CStr(wsMemo.Cells(34, "B").Value & "")) <> "" Then
            Application.Calculation = prevCalc
            Application.EnableEvents = prevEvents
            MsgBox "All 15 line item slots are full. Delete a line before inserting above.", vbExclamation, "Item Limit Reached"
            Exit Function
        End If
        Dim lastPop As Long
        lastPop = 0
        For r = 33 To 20 Step -1
            If Trim(CStr(wsMemo.Cells(r, "B").Value & "")) <> "" Then
                lastPop = r
                Exit For
            End If
        Next r
        If lastPop >= targetRow Then
            For r = lastPop To targetRow Step -1
                wsMemo.Cells(r + 1, "B").Value = wsMemo.Cells(r, "B").Value
                wsMemo.Cells(r + 1, "E").Value = wsMemo.Cells(r, "E").Value
                wsMemo.Cells(r + 1, "H").Value = wsMemo.Cells(r, "H").Value
                wsMemo.Cells(r + 1, "M").Value = wsMemo.Cells(r, "M").Value
            Next r
        Else
            ' Compact if targetRow was below blank gaps
            For r = 20 To targetRow
                If Trim(CStr(wsMemo.Cells(r, "B").Value & "")) = "" Then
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
            isBlankTarget = (Trim(CStr(wsMemo.Cells(targetRow, "B").Value & "")) = "")
        End If
        If modeU = "ADD" Or isBlankTarget Then
            ' Pick first empty slot 20..34 to prevent mid-table blank gaps
            For r = 20 To 34
                If Trim(CStr(wsMemo.Cells(r, "B").Value & "")) = "" Then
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

    wsMemo.Cells(writeRow, "B").Value = prodName
    wsMemo.Cells(writeRow, "E").Value = descTxt
    wsMemo.Cells(writeRow, "H").Value = qtyVal
    wsMemo.Range("N" & writeRow).Calculate
    Dim masterPrice As Double
    masterPrice = Val(wsMemo.Range("N" & writeRow).Value)
    If Abs(rateVal - masterPrice) > 0.0001 Then
        wsMemo.Cells(writeRow, "M").Value = rateVal
    Else
        wsMemo.Cells(writeRow, "M").ClearContents
    End If

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    wsMemo.Range("O7").MergeArea.ClearContents
    RefreshMemoItemBorders
    If Not ActiveSheet Is Nothing Then
        If StrComp(ActiveSheet.Name, wsMemo.Name, vbTextCompare) = 0 Then wsMemo.Cells(writeRow, "B").Select
    End If
    Application.EnableEvents = prevEvents

    modSecurity.LogAudit "CreditMemo", "ITEM_" & modeU, _
        "Row:" & CStr(writeRow) & " | " & prodName & " | Qty:" & Format(qtyVal, "#,##0.00") & _
        " | Rate:" & Format(rateVal, "#,##0.00") & " | GrandTotal:" & Format(Val(wsMemo.Range("J38").Value), "#,##0.00")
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
    delProd = Trim(CStr(wsMemo.Cells(targetRow, "B").Value & ""))
    If delProd = "" Then Exit Function
    delQty = Val(wsMemo.Cells(targetRow, "H").Value)

    Dim prevEvents As Boolean, prevCalc As XlCalculation
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim r As Long
    For r = targetRow To 33
        wsMemo.Cells(r, "B").Value = wsMemo.Cells(r + 1, "B").Value
        wsMemo.Cells(r, "E").Value = wsMemo.Cells(r + 1, "E").Value
        wsMemo.Cells(r, "H").Value = wsMemo.Cells(r + 1, "H").Value
        wsMemo.Cells(r, "M").Value = wsMemo.Cells(r + 1, "M").Value
    Next r
    wsMemo.Range("B34:D34").ClearContents
    wsMemo.Range("E34:G34").ClearContents
    wsMemo.Range("H34").ClearContents
    wsMemo.Range("M34").ClearContents

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    wsMemo.Range("O7").MergeArea.ClearContents
    RefreshMemoItemBorders

    Dim selRow As Long
    selRow = targetRow
    If Trim(CStr(wsMemo.Cells(selRow, "B").Value & "")) = "" And selRow > 20 Then
        selRow = selRow - 1
    End If
    If Not ActiveSheet Is Nothing Then
        If StrComp(ActiveSheet.Name, wsMemo.Name, vbTextCompare) = 0 Then wsMemo.Cells(selRow, "B").Select
    End If
    Application.EnableEvents = prevEvents

    modSecurity.LogAudit "CreditMemo", "ITEM_DELETED", _
        "Row:" & CStr(targetRow) & " | Removed:" & delProd & " (Qty:" & Format(delQty, "#,##0.00") & ") | GrandTotal:" & Format(Val(wsMemo.Range("J38").Value), "#,##0.00")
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
    p1 = Trim(CStr(wsMemo.Cells(targetRow, "B").Value & ""))
    p2 = Trim(CStr(wsMemo.Cells(destRow, "B").Value & ""))
    If p1 = "" Or p2 = "" Then Exit Function

    Dim prevEvents As Boolean, prevCalc As XlCalculation
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim tmpB As Variant, tmpE As Variant, tmpH As Variant, tmpM As Variant
    tmpB = wsMemo.Cells(targetRow, "B").Value
    tmpE = wsMemo.Cells(targetRow, "E").Value
    tmpH = wsMemo.Cells(targetRow, "H").Value
    tmpM = wsMemo.Cells(targetRow, "M").Value

    wsMemo.Cells(targetRow, "B").Value = wsMemo.Cells(destRow, "B").Value
    wsMemo.Cells(targetRow, "E").Value = wsMemo.Cells(destRow, "E").Value
    wsMemo.Cells(targetRow, "H").Value = wsMemo.Cells(destRow, "H").Value
    wsMemo.Cells(targetRow, "M").Value = wsMemo.Cells(destRow, "M").Value

    wsMemo.Cells(destRow, "B").Value = tmpB
    wsMemo.Cells(destRow, "E").Value = tmpE
    wsMemo.Cells(destRow, "H").Value = tmpH
    wsMemo.Cells(destRow, "M").Value = tmpM

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    wsMemo.Range("O7").MergeArea.ClearContents
    RefreshMemoItemBorders
    If Not ActiveSheet Is Nothing Then
        If StrComp(ActiveSheet.Name, wsMemo.Name, vbTextCompare) = 0 Then wsMemo.Cells(destRow, "B").Select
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

Private Sub GoToSheet(ByVal sheetName As String, Optional ByVal targetAddr As String = "A1")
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
    GoToSheet "02_Dashboard", "A1"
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
    GoToSheet "03_Credit_Memo", "J11"
End Sub

Public Sub Nav_BillExplorer()
    If Not modSecurity.HasPermission("Can_Edit_Bill") Then Exit Sub
    GoToSheet "05_Bill_Explorer", "C7"
End Sub

Public Sub Nav_Topsheet()
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    GoToSheet "04_Topsheet", "B8"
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

    custName = Trim(CStr(wsMemo.Range("C12").Value & ""))
    dtVal = wsMemo.Range("J13").Value
    billMo = Trim(CStr(wsMemo.Range("J14").Value & ""))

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
        wsExp.Range("B7").NumberFormat = "0"
        wsExp.Range("B7").Value = yrVal
        wsExp.Range("C7").NumberFormat = "@"
        wsExp.Range("C7").Value = fullMo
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
    Set targetSel = wsExp.Range("C7")
    If custName <> "" Then
        Dim r As Long
        For r = 11 To 45
            If StrComp(Trim(CStr(wsExp.Cells(r, "G").Value & "")), custName, vbTextCompare) = 0 Then
                Set targetSel = wsExp.Cells(r, "F")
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

    cidStr = Trim(CStr(wsMemo.Range("J11").Value & ""))
    dtVal = wsMemo.Range("J13").Value
    billMo = Trim(CStr(wsMemo.Range("J14").Value & ""))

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
        wsTop.Range("B8").NumberFormat = "0"
        wsTop.Range("B8").Value = IIf(IsNumeric(cidStr), CLng(Val(cidStr)), cidStr)
    End If
    If yrVal >= 2025 Then
        wsTop.Range("I8").NumberFormat = "0"
        wsTop.Range("I8").Value = yrVal
    End If
    If moName <> "" Then
        wsTop.Range("K8").NumberFormat = "@"
        wsTop.Range("K8").Value = moName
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
    wsTop.Range("B8").Select
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
    MsgBox "Navigation error (Topsheet): " & Err.Description, vbExclamation, "Navigation"
End Sub

Public Sub Nav_Customers()
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub
    GoToSheet "08_Customer_Master", "A3"
End Sub

Public Sub Nav_Vehicles()
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub
    GoToSheet "10_Vehicle_Master", "C8"
End Sub

Public Sub Nav_QuickAddCustomer()
    If Not modSecurity.HasPermission("Can_Customers_BF") Then Exit Sub
    GoToSheet "08_Customer_Master", "B8"
End Sub

Public Sub Nav_Products()
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub
    GoToSheet "09_Product_Master", "A3"
End Sub

Public Sub Nav_BillRegister()
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub
    GoToSheet "06_Bill_Register", "A3"
End Sub

Public Sub Nav_BillItems()
    If Not modSecurity.HasPermission("Can_Products") Then Exit Sub
    GoToSheet "07_Bill_Items_DB", "A3"
End Sub

Public Sub Nav_ReadMe()
    GoToSheet "01_ReadMe_Setup", "A3"
End Sub

Public Sub Nav_Settings()
    If Not modSecurity.HasPermission("Can_Settings") Then Exit Sub
    GoToSheet "Settings", "C6"
End Sub

Public Sub Nav_Payments()
    If Not modSecurity.HasPermission("Can_Payments") Then Exit Sub
    GoToSheet "11_Payment_Register", "A7"
End Sub

Public Sub Nav_Ledger()
    If Not (modSecurity.HasPermission("Can_Ledger_Due", False) Or modSecurity.HasPermission("Can_Daily_Sales", False)) Then
        modSecurity.HasPermission "Can_Ledger_Due", True
        Exit Sub
    End If
    GoToSheet "12_Customer_Ledger", "B7"
End Sub

Public Sub Nav_DueReport()
    If Not modSecurity.HasPermission("Can_Ledger_Due") Then Exit Sub
    GoToSheet "13_Due_Report", "A12"
End Sub

Public Sub Nav_UserAdmin()
    If Not modSecurity.HasPermission("Can_Admin_Audit") Then Exit Sub
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("14_User_Admin")
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    GoToSheet "14_User_Admin", "A7"
End Sub

Public Sub Nav_AuditLog()
    If Not modSecurity.HasPermission("Can_Admin_Audit") Then Exit Sub
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("15_Audit_Log")
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    GoToSheet "15_Audit_Log", "A7"
End Sub

Public Sub Nav_Developer()
    GoToSheet "16_Developer_Info", "A3"
End Sub

Public Sub Nav_DailySales()
    If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub
    GoToSheet "17_Daily_Sales_Log", "B7"
End Sub

Public Sub Nav_DailySummaryReport()
    If Not modSecurity.HasPermission("Can_Daily_Sales") Then Exit Sub
    modDailySales.RefreshDailyCustomerReport
    GoToSheet "18_Daily_Summary_Report", "C8"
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
        InsertAndFitLogo wsSet, imgPath, "H6:J12", "Logo_Left", False
        InsertAndFitLogo wsMemo, imgPath, "A3:B6", "Logo_Left", True
        InsertAndFitLogo wsTop, imgPath, "A3:B6", "Logo_Left", True
    Else
        InsertAndFitLogo wsSet, imgPath, "L6:N12", "Logo_Right", False
        InsertAndFitLogo wsMemo, imgPath, "J3:K6", "Logo_Right", True
        InsertAndFitLogo wsTop, imgPath, "J3:K6", "Logo_Right", True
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
    If ActiveSheet.Name = "03_Credit_Memo" Or ActiveSheet.Name = "04_Topsheet" Or ActiveSheet.Name = "12_Customer_Ledger" Or ActiveSheet.Name = "13_Due_Report" Or ActiveSheet.Name = "18_Daily_Summary_Report" Then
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
    EncodePass = "BX1$" & Right("00000000" & Hex(h), 8) & "$" & outHex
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
    nextRow = wsAudit.Cells(wsAudit.Rows.Count, "A").End(xlUp).Row + 1
    If nextRow < 7 Then nextRow = 7

    Dim seqNum As Long
    seqNum = nextRow - 6

    wsAudit.Cells(nextRow, "A").Value = "LOG-" & Format(seqNum, "00000")
    wsAudit.Cells(nextRow, "B").NumberFormat = "dd-mmm-yyyy hh:mm:ss"
    wsAudit.Cells(nextRow, "B").Value = Now
    wsAudit.Cells(nextRow, "C").Value = IIf(Trim(gCurrentUser) <> "", gCurrentUser, "SYSTEM")
    wsAudit.Cells(nextRow, "D").Value = IIf(Trim(gCurrentRole) <> "", gCurrentRole, "System")
    wsAudit.Cells(nextRow, "E").Value = modName
    wsAudit.Cells(nextRow, "F").Value = actName
    wsAudit.Cells(nextRow, "G").Value = detailText

    wsAudit.Range("A" & nextRow & ":G" & nextRow).Font.Name = "Calibri"
    wsAudit.Range("A" & nextRow & ":G" & nextRow).Font.Size = 9.5
    wsAudit.Range("A" & nextRow & ":G" & nextRow).Locked = True
    wsAudit.Range("A" & nextRow & ":G" & nextRow).FormulaHidden = True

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
        defaultUid = Trim(CStr(wsUsers.Cells(ActiveCell.Row, 1).Value & ""))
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

Public Const APP_VERSION As String = "v2.4.5"
Public Const RELEASE_DATE As String = "2026-12-20"
Public Const BUILD_CHANNEL As String = "Production / Neumorphic 3D"
Public Const SUPPORT_WHATSAPP As String = "01711-370852"
Private Const DEFAULT_MANIFEST_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/latest.json"
Private Const CUSTOMER_SAMPLE_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Customer_Import_Sample.csv"
Private Const VEHICLE_SAMPLE_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/main/Release/BuildX_Vehicle_Import_Sample.csv"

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
    gdRaw = Trim(CStr(ThisWorkbook.Worksheets("Settings").Range("C25").Value & ""))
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
        gdStatus = "Google Drive Sync: Not configured yet (optional — set Google Drive Backup Path in Settings!C25 anytime)."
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
    wsSet.Range("C25").Value = pickedPath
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Customer ID", 15)
    If hdrSrc = 0 Then Exit Function

    Dim colVat As Long, colIt As Long, colBf As Long, colBfDt As Long, colTin As Long, colBin As Long
    colVat = FindHeaderCol(wsSrc, hdrSrc, "VAT", 16)
    colIt = FindHeaderCol(wsSrc, hdrSrc, "IT", 16)
    colBf = FindHeaderCol(wsSrc, hdrSrc, "Opening B/F", 16)
    colBfDt = FindHeaderCol(wsSrc, hdrSrc, "B/F Date", 16)
    colTin = FindHeaderCol(wsSrc, hdrSrc, "TIN", 16)
    colBin = FindHeaderCol(wsSrc, hdrSrc, "BIN", 16)

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblCustomers")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim cidRaw As String, cname As String
        cidRaw = Trim(CStr(wsSrc.Cells(sr, 1).Value & ""))
        cname = Trim(CStr(wsSrc.Cells(sr, 3).Value & ""))
        If cidRaw <> "" And cname <> "" And Not wsSrc.Cells(sr, 1).HasFormula Then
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
                foundLr.Range.Cells(1, 1).Value = wsSrc.Cells(sr, 1).Value
                foundLr.Range.Cells(1, 3).Value = cname
                foundLr.Range.Cells(1, 7).Formula = "=SUMIFS('06_Bill_Register'!$K$7:$K$5002,'06_Bill_Register'!$D$7:$D$5002,A" & rNum & ")"
                foundLr.Range.Cells(1, 7).NumberFormat = "#,##0.00"
                LockHideFormula foundLr.Range.Cells(1, 7)
                foundLr.Range.Cells(1, 8).NumberFormat = "0.0%"
                foundLr.Range.Cells(1, 8).Value = 0
                foundLr.Range.Cells(1, 9).NumberFormat = "0.0%"
                foundLr.Range.Cells(1, 9).Value = 0
                foundLr.Range.Cells(1, 10).NumberFormat = "#,##0.00"
                foundLr.Range.Cells(1, 10).Value = 0
            End If

            foundLr.Range.Cells(1, 2).Value = Trim(CStr(wsSrc.Cells(sr, 2).Value & ""))
            foundLr.Range.Cells(1, 4).Value = Trim(CStr(wsSrc.Cells(sr, 4).Value & ""))
            foundLr.Range.Cells(1, 5).NumberFormat = "@"
            foundLr.Range.Cells(1, 5).Value = Trim(CStr(wsSrc.Cells(sr, 5).Value & ""))
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 6).Value & ""))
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Code", 12)
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblProducts")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim pCode As String, pName As String
        pCode = Trim(CStr(wsSrc.Cells(sr, 1).Value & ""))
        pName = Trim(CStr(wsSrc.Cells(sr, 2).Value & ""))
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
                foundLr.Range.Cells(1, 1).Value = wsSrc.Cells(sr, 1).Value
                foundLr.Range.Cells(1, 7).Formula = "=SUMIFS('07_Bill_Items_DB'!$F$7:$F$15002,'07_Bill_Items_DB'!$D$7:$D$15002,B" & rNum & ")"
                foundLr.Range.Cells(1, 7).NumberFormat = "#,##0.00"
                LockHideFormula foundLr.Range.Cells(1, 7)
            End If

            foundLr.Range.Cells(1, 2).Value = pName
            foundLr.Range.Cells(1, 3).Value = Trim(CStr(wsSrc.Cells(sr, 3).Value & ""))
            foundLr.Range.Cells(1, 4).Value = Trim(CStr(wsSrc.Cells(sr, 4).Value & ""))
            If IsNumeric(wsSrc.Cells(sr, 5).Value) And Trim(CStr(wsSrc.Cells(sr, 5).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 5).NumberFormat = "#,##0.00"
                foundLr.Range.Cells(1, 5).Value = CDbl(wsSrc.Cells(sr, 5).Value)
            End If
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 6).Value & ""))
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Vehicle Key", 15)
    If hdrSrc = 0 Then hdrSrc = FindHeaderRow(wsSrc, 2, "Customer ID", 15)
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblVehicles")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "D").End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim cidVal As String, vehNo As String
        cidVal = Trim(CStr(wsSrc.Cells(sr, 2).Value & ""))
        vehNo = Trim(CStr(wsSrc.Cells(sr, 4).Value & ""))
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
                foundLr.Range.Cells(1, 1).Formula = "=IF(OR(B" & rNum & "="""",D" & rNum & "=""""),"""",B" & rNum & "&""|""&UPPER(TRIM(D" & rNum & ")))"
                LockHideFormula foundLr.Range.Cells(1, 1)
                foundLr.Range.Cells(1, 2).NumberFormat = "0"
                foundLr.Range.Cells(1, 2).Value = wsSrc.Cells(sr, 2).Value
                foundLr.Range.Cells(1, 3).Formula = "=IF(B" & rNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(B" & rNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""""))"
                LockHideFormula foundLr.Range.Cells(1, 3)
                foundLr.Range.Cells(1, 4).Value = vehNo
            End If

            foundLr.Range.Cells(1, 5).Value = Trim(CStr(wsSrc.Cells(sr, 5).Value & ""))
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 6).Value & ""))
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Memo No", 12)
    If hdrSrc = 0 Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    Dim lastTgt As Long
    lastTgt = wsTgt.Cells(wsTgt.Rows.Count, "A").End(xlUp).Row
    If lastTgt < 6 Then lastTgt = 6

    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim memoNo As String
        memoNo = Trim(CStr(wsSrc.Cells(sr, "A").Value & ""))
        If memoNo <> "" Then
            Dim targetRow As Long
            targetRow = 0
            For tr = 7 To lastTgt
                If StrComp(Trim(CStr(wsTgt.Cells(tr, "A").Value & "")), memoNo, vbTextCompare) = 0 Then
                    targetRow = tr
                    Exit For
                End If
            Next tr

            If targetRow = 0 Then
                lastTgt = lastTgt + 1
                targetRow = lastTgt
                If targetRow > 5002 Then
                    Dim fCols As Variant, fc As Variant
                    fCols = Array("C", "E", "H", "J", "K", "M", "O", "P")
                    For Each fc In fCols
                        wsTgt.Cells(targetRow - 1, CStr(fc)).Copy Destination:=wsTgt.Cells(targetRow, CStr(fc))
                        LockHideFormula wsTgt.Cells(targetRow, CStr(fc))
                    Next fc
                End If
            End If

            wsTgt.Cells(targetRow, "A").Value = memoNo
            wsTgt.Cells(targetRow, "B").NumberFormat = "dd-mmm-yyyy"
            wsTgt.Cells(targetRow, "B").Value = wsSrc.Cells(sr, "B").Value
            wsTgt.Cells(targetRow, "D").NumberFormat = "0"
            wsTgt.Cells(targetRow, "D").Value = wsSrc.Cells(sr, "D").Value
            wsTgt.Cells(targetRow, "F").Value = Trim(CStr(wsSrc.Cells(sr, "F").Value & ""))
            wsTgt.Cells(targetRow, "G").NumberFormat = "#,##0"
            wsTgt.Cells(targetRow, "G").Value = Val(wsSrc.Cells(sr, "G").Value)
            wsTgt.Cells(targetRow, "I").NumberFormat = "0.0%"
            wsTgt.Cells(targetRow, "I").Value = Val(wsSrc.Cells(sr, "I").Value)
            wsTgt.Cells(targetRow, "L").NumberFormat = "0.0%"
            wsTgt.Cells(targetRow, "L").Value = Val(wsSrc.Cells(sr, "L").Value)
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, "N").Value & ""))
            If stVal = "" Then stVal = "Saved"
            wsTgt.Cells(targetRow, "N").Value = stVal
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Line Key", 12)
    If hdrSrc = 0 Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "B").End(xlUp).Row
    Dim lastTgt As Long
    lastTgt = wsTgt.Cells(wsTgt.Rows.Count, "B").End(xlUp).Row
    If lastTgt < 6 Then lastTgt = 6

    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim lineKey As String, memoNo As String
        lineKey = Trim(CStr(wsSrc.Cells(sr, "A").Value & ""))
        memoNo = Trim(CStr(wsSrc.Cells(sr, "B").Value & ""))
        If lineKey <> "" And memoNo <> "" Then
            Dim targetRow As Long
            targetRow = 0
            For tr = 7 To lastTgt
                If StrComp(Trim(CStr(wsTgt.Cells(tr, "A").Value & "")), lineKey, vbTextCompare) = 0 Then
                    targetRow = tr
                    Exit For
                End If
            Next tr

            If targetRow = 0 Then
                lastTgt = lastTgt + 1
                targetRow = lastTgt
            End If

            wsTgt.Cells(targetRow, "A").Value = lineKey
            wsTgt.Cells(targetRow, "B").Value = memoNo
            wsTgt.Cells(targetRow, "C").Value = wsSrc.Cells(sr, "C").Value
            wsTgt.Cells(targetRow, "D").Value = Trim(CStr(wsSrc.Cells(sr, "D").Value & ""))
            wsTgt.Cells(targetRow, "E").Value = Trim(CStr(wsSrc.Cells(sr, "E").Value & ""))
            wsTgt.Cells(targetRow, "F").NumberFormat = "#,##0.00"
            wsTgt.Cells(targetRow, "F").HorizontalAlignment = xlRight
            wsTgt.Cells(targetRow, "F").Value = Val(wsSrc.Cells(sr, "F").Value)
            wsTgt.Cells(targetRow, "G").NumberFormat = "#,##0.00"
            wsTgt.Cells(targetRow, "G").HorizontalAlignment = xlRight
            wsTgt.Cells(targetRow, "G").Value = Val(wsSrc.Cells(sr, "G").Value)
            wsTgt.Cells(targetRow, "H").Formula = "=ROUND(F" & targetRow & "*G" & targetRow & ",2)"
            wsTgt.Cells(targetRow, "H").NumberFormat = "#,##0.00"
            wsTgt.Cells(targetRow, "H").HorizontalAlignment = xlRight
            LockHideFormula wsTgt.Cells(targetRow, "H")
            wsTgt.Cells(targetRow, "I").NumberFormat = "@"
            wsTgt.Cells(targetRow, "I").Value = Trim(CStr(wsSrc.Cells(sr, "I").Value & ""))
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Receipt No", 12)
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblPayments")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim rcptNo As String
        rcptNo = Trim(CStr(wsSrc.Cells(sr, 1).Value & ""))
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
            foundLr.Range.Cells(1, 2).Value = wsSrc.Cells(sr, 2).Value
            foundLr.Range.Cells(1, 3).NumberFormat = "0"
            foundLr.Range.Cells(1, 3).Value = wsSrc.Cells(sr, 3).Value
            foundLr.Range.Cells(1, 4).Formula = "=IF(C" & rNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(C" & rNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""""))"
            LockHideFormula foundLr.Range.Cells(1, 4)
            foundLr.Range.Cells(1, 5).Value = Trim(CStr(wsSrc.Cells(sr, 5).Value & ""))
            foundLr.Range.Cells(1, 6).NumberFormat = "@"
            foundLr.Range.Cells(1, 6).Value = Trim(CStr(wsSrc.Cells(sr, 6).Value & ""))
            foundLr.Range.Cells(1, 7).Value = Trim(CStr(wsSrc.Cells(sr, 7).Value & ""))
            foundLr.Range.Cells(1, 8).Value = Trim(CStr(wsSrc.Cells(sr, 8).Value & ""))
            foundLr.Range.Cells(1, 9).NumberFormat = "#,##0.00"
            foundLr.Range.Cells(1, 9).Value = Val(wsSrc.Cells(sr, 9).Value)
            foundLr.Range.Cells(1, 10).Value = Trim(CStr(wsSrc.Cells(sr, 10).Value & ""))
            foundLr.Range.Cells(1, 11).NumberFormat = "#,##0.00"
            If StrComp(Trim(CStr(wsSrc.Cells(hdrSrc, 11).Value & "")), "IT Deduction", vbTextCompare) = 0 Then
                foundLr.Range.Cells(1, 11).Value = Val(wsSrc.Cells(sr, 11).Value)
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Entry ID", 15)
    If hdrSrc = 0 Then Exit Function

    Dim tblTgt As ListObject
    Set tblTgt = wsTgt.ListObjects("tblDailySales")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim entId As String
        entId = Trim(CStr(wsSrc.Cells(sr, 1).Value & ""))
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
            foundLr.Range.Cells(1, 2).Value = wsSrc.Cells(sr, 2).Value
            foundLr.Range.Cells(1, 3).NumberFormat = "General"
            foundLr.Range.Cells(1, 3).Formula = "=IF(AND(B" & rNum & "<>"""",ISNUMBER(B" & rNum & ")),TEXT(B" & rNum & ",""mmmm yyyy""),"""")"
            LockHideFormula foundLr.Range.Cells(1, 3)
            foundLr.Range.Cells(1, 4).NumberFormat = "0"
            foundLr.Range.Cells(1, 4).Value = wsSrc.Cells(sr, 4).Value
            foundLr.Range.Cells(1, 5).Formula = "=IF(D" & rNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(D" & rNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""""))"
            LockHideFormula foundLr.Range.Cells(1, 5)
            foundLr.Range.Cells(1, 6).Value = Trim(CStr(wsSrc.Cells(sr, 6).Value & ""))
            foundLr.Range.Cells(1, 7).Value = Trim(CStr(wsSrc.Cells(sr, 7).Value & ""))
            foundLr.Range.Cells(1, 8).NumberFormat = "@"
            foundLr.Range.Cells(1, 8).Value = Trim(CStr(wsSrc.Cells(sr, 8).Value & ""))
            foundLr.Range.Cells(1, 9).NumberFormat = "#,##0.00"
            foundLr.Range.Cells(1, 9).Value = Val(wsSrc.Cells(sr, 9).Value)
            foundLr.Range.Cells(1, 10).NumberFormat = "#,##0.00"
            foundLr.Range.Cells(1, 10).Value = Val(wsSrc.Cells(sr, 10).Value)
            foundLr.Range.Cells(1, 11).Formula = "=IF(OR(I" & rNum & "="""",J" & rNum & "=""""),0,ROUND(I" & rNum & "*J" & rNum & ",2))"
            foundLr.Range.Cells(1, 11).NumberFormat = "#,##0.00"
            LockHideFormula foundLr.Range.Cells(1, 11)
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 12).Value & ""))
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "User ID", 12)
    If hdrSrc = 0 Then Exit Function

    Dim tblUsersTgt As ListObject, tblAccTgt As ListObject
    Set tblUsersTgt = wsTgt.ListObjects("tblUsers")
    Set tblAccTgt = wsTgt.ListObjects("tblAccessMatrix")

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim uid As String
        uid = Trim(CStr(wsSrc.Cells(sr, 1).Value & ""))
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

            foundLr.Range.Cells(1, 2).Value = Trim(CStr(wsSrc.Cells(sr, 2).Value & ""))
            foundLr.Range.Cells(1, 3).Value = Trim(CStr(wsSrc.Cells(sr, 3).Value & ""))
            Dim pCode As String
            pCode = Trim(CStr(wsSrc.Cells(sr, 4).Value & ""))
            If pCode <> "" Then
                foundLr.Range.Cells(1, 4).Value = pCode
                foundLr.Range.Cells(1, 4).Locked = True
                foundLr.Range.Cells(1, 4).FormulaHidden = True
            End If
            Dim stVal As String
            stVal = Trim(CStr(wsSrc.Cells(sr, 5).Value & ""))
            If stVal = "" Then stVal = "Active"
            foundLr.Range.Cells(1, 5).Value = stVal
            If Trim(CStr(wsSrc.Cells(sr, 6).Value & "")) <> "" Then
                foundLr.Range.Cells(1, 6).NumberFormat = "dd-mmm-yyyy hh:mm"
                foundLr.Range.Cells(1, 6).Value = wsSrc.Cells(sr, 6).Value
            End If
            cnt = cnt + 1
        End If
    Next sr

    ' Sync tblAccessMatrix (Columns H:Q)
    Dim hdrAcc As Long
    hdrAcc = FindHeaderRow(wsSrc, 8, "User ID", 12)
    If hdrAcc > 0 Then
        Dim lastAccSrc As Long
        lastAccSrc = wsSrc.Cells(wsSrc.Rows.Count, "H").End(xlUp).Row
        For sr = hdrAcc + 1 To lastAccSrc
            Dim aUid As String
            aUid = Trim(CStr(wsSrc.Cells(sr, 8).Value & ""))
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
                    permVal = Trim(CStr(wsSrc.Cells(sr, 7 + colC).Value & ""))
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

    Dim hdrSrc As Long
    hdrSrc = FindHeaderRow(wsSrc, 1, "Log ID", 12)
    If hdrSrc = 0 Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsTgt.ProtectContents
    If wasProt Then wsTgt.Unprotect modSecurity.SHEET_PASS()

    Dim lastTgt As Long
    lastTgt = wsTgt.Cells(wsTgt.Rows.Count, "A").End(xlUp).Row
    If lastTgt < 6 Then lastTgt = 6

    Dim lastSrc As Long
    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    Dim sr As Long, tr As Long, cnt As Long
    cnt = 0

    For sr = hdrSrc + 1 To lastSrc
        Dim sAct As String, sMod As String, sDet As String, sUser As String
        sUser = Trim(CStr(wsSrc.Cells(sr, 3).Value & ""))
        sMod = Trim(CStr(wsSrc.Cells(sr, 5).Value & ""))
        sAct = Trim(CStr(wsSrc.Cells(sr, 6).Value & ""))
        sDet = Trim(CStr(wsSrc.Cells(sr, 7).Value & ""))
        If sAct <> "" Then
            Dim tsKey As String
            On Error Resume Next
            tsKey = Format(wsSrc.Cells(sr, 2).Value, "yyyymmddhhnnss")
            On Error GoTo 0
            Dim sig As String
            sig = tsKey & "|" & UCase(sUser) & "|" & UCase(sAct) & "|" & UCase(sDet)

            Dim dupFound As Boolean
            dupFound = False
            For tr = 7 To lastTgt
                Dim tTs As String
                On Error Resume Next
                tTs = Format(wsTgt.Cells(tr, 2).Value, "yyyymmddhhnnss")
                On Error GoTo 0
                Dim tSig As String
                tSig = tTs & "|" & UCase(Trim(CStr(wsTgt.Cells(tr, 3).Value & ""))) & "|" & _
                       UCase(Trim(CStr(wsTgt.Cells(tr, 6).Value & ""))) & "|" & _
                       UCase(Trim(CStr(wsTgt.Cells(tr, 7).Value & "")))
                If tSig = sig Then
                    dupFound = True
                    Exit For
                End If
            Next tr

            If Not dupFound Then
                lastTgt = lastTgt + 1
                Dim seqNum As Long
                seqNum = lastTgt - 6
                wsTgt.Cells(lastTgt, 1).Value = "LOG-" & Format(seqNum, "00000")
                wsTgt.Cells(lastTgt, 2).NumberFormat = "dd-mmm-yyyy hh:mm:ss"
                wsTgt.Cells(lastTgt, 2).Value = wsSrc.Cells(sr, 2).Value
                wsTgt.Cells(lastTgt, 3).Value = sUser
                wsTgt.Cells(lastTgt, 4).Value = Trim(CStr(wsSrc.Cells(sr, 4).Value & ""))
                wsTgt.Cells(lastTgt, 5).Value = sMod
                wsTgt.Cells(lastTgt, 6).Value = sAct
                wsTgt.Cells(lastTgt, 7).Value = sDet
                wsTgt.Range("A" & lastTgt & ":G" & lastTgt).Font.Name = "Calibri"
                wsTgt.Range("A" & lastTgt & ":G" & lastTgt).Font.Size = 9.5
                wsTgt.Range("A" & lastTgt & ":G" & lastTgt).Locked = True
                wsTgt.Range("A" & lastTgt & ":G" & lastTgt).FormulaHidden = True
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

    If StrComp(Trim(CStr(wsSet.Range("C27").Value & "")), DEFAULT_MANIFEST_URL, vbBinaryCompare) <> 0 Then
        wsSet.Range("C27").NumberFormat = "@"
        wsSet.Range("C27").Value = DEFAULT_MANIFEST_URL
    End If
    wsSet.Range("C27:E27").Locked = True
    wsSet.Range("C27:E27").FormulaHidden = False
    wsSet.Range("C27:E27").Interior.Color = RGB(238, 242, 246)
    wsSet.Range("C27:E27").Font.Color = RGB(51, 65, 85)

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
    rawCfg = DEFAULT_MANIFEST_URL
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

Private Function IsAllowedUpdateUrl(ByVal rawUrl As String) As Boolean
    Dim u As String
    u = LCase(Trim(rawUrl))
    IsAllowedUpdateUrl = (Left(u, 45) = "https://github.com/buildxit/buildx-pump-billing/") Or _
                         (Left(u, 56) = "https://raw.githubusercontent.com/buildxit/buildx-pump-billing/")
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

            lrCust.Range.Cells(1, 7).Formula = "=SUMIFS('06_Bill_Register'!$K$7:$K$5002,'06_Bill_Register'!$D$7:$D$5002,A" & cRowNum & ")"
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
                                lrVeh.Range.Cells(1, 1).Formula = "=IF(OR(B" & vRowNum & "="""",D" & vRowNum & "=""""),"""",B" & vRowNum & "&""|""&UPPER(TRIM(D" & vRowNum & ")))"
                                LockHideFormula lrVeh.Range.Cells(1, 1)
                                If resolvedIsNum Then
                                    lrVeh.Range.Cells(1, 2).NumberFormat = "0"
                                    lrVeh.Range.Cells(1, 2).Value = CLng(Val(resolvedCid))
                                Else
                                    lrVeh.Range.Cells(1, 2).NumberFormat = "@"
                                    lrVeh.Range.Cells(1, 2).Value = resolvedCid
                                End If
                                lrVeh.Range.Cells(1, 3).Formula = "=IF(B" & vRowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(B" & vRowNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""""))"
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

Private Function DownloadSampleCsvCore(ByVal remoteUrl As String, ByVal defaultFileName As String, _
                                       ByVal fallbackCsvBody As String, ByVal sampleTitle As String, _
                                       ByVal silentDestPath As String) As String
    On Error GoTo ErrHandler
    DownloadSampleCsvCore = ""
    Dim silentMode As Boolean
    silentMode = (Trim(silentDestPath) <> "")

    If Not silentMode Then
        If Not (modSecurity.HasPermission("Can_Customers_BF", False) Or modSecurity.HasPermission("Can_Dashboard", False)) Then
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
    If Not Intersect(Target, Me.Range("C27:E27")) Is Nothing Then
        Application.EnableEvents = False
        modBackupVersion.EnsureLockedManifestCell
        Application.EnableEvents = True
        modSecurity.LogAudit "Settings", "ACCESS_DENIED_EDIT", "Restored locked Update Manifest URL at C27"
        MsgBox "Locked by BuildX: Update Manifest URL cannot be modified or deleted.", vbExclamation, "Locked Setting"
        Exit Sub
    End If
    If Not Intersect(Target, Me.Range("C6:F19,C25:E25,B43:J50")) Is Nothing Then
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
    If Target.Column >= 2 And Target.Column <= 5 Then
        uidTxt = Trim(CStr(Me.Cells(Target.Row, 1).Value & ""))
        If uidTxt = "" Then Exit Sub
        If Target.Column = 3 Then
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
        ElseIf Target.Column = 5 Then
            modSecurity.LogAudit "UserAdmin", "STATUS_CHANGED", "User '" & uidTxt & "' status set to '" & Trim(CStr(Target.Value & "")) & "'"
        End If
    ElseIf Target.Column >= 9 And Target.Column <= 18 Then
        uidTxt = Trim(CStr(Me.Cells(Target.Row, 8).Value & ""))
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
        If Trim$(CStr(wsDaily.Cells(ActiveCell.Row, "A").Value & "")) <> "" Then
            targetRow = ActiveCell.Row
        End If
    End If
    If targetRow < 11 Then
        targetRow = CLng(Val(wsDaily.Range("L7").Value))
    End If
    If targetRow < 11 Or Trim$(CStr(wsDaily.Cells(targetRow, "A").Value & "")) = "" Then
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
        existingId = Trim$(CStr(wsDaily.Cells(editRow, "A").Value & ""))
        If existingId = "" Then
            outErr = "Target row " & editRow & " has no Entry ID."
            GoTo CleanUp
        End If
        Dim curStat As String
        curStat = Trim$(CStr(wsDaily.Cells(editRow, "L").Value & ""))
        If StrComp(curStat, "Billed", vbTextCompare) = 0 Then
            If MsgBox("Entry '" & existingId & "' is already marked 'Billed'. Update it anyway?", vbQuestion + vbYesNo, "Confirm Modify Billed Entry") <> vbYes Then
                outErr = "Update canceled by user."
                GoTo CleanUp
            End If
        End If

        wsDaily.Cells(editRow, "B").NumberFormat = "dd-mmm-yyyy"
        wsDaily.Cells(editRow, "B").Value = entryDt
        wsDaily.Cells(editRow, "D").NumberFormat = "0"
        wsDaily.Cells(editRow, "D").Value = CLng(Val(cidClean))
        wsDaily.Cells(editRow, "F").Value = Trim$(vehNo)
        wsDaily.Cells(editRow, "G").Value = prodClean
        wsDaily.Cells(editRow, "H").NumberFormat = "@"
        wsDaily.Cells(editRow, "H").Value = Trim$(slipNo)
        wsDaily.Cells(editRow, "I").NumberFormat = "#,##0.00"
        wsDaily.Cells(editRow, "I").Value = qtyVal
        wsDaily.Cells(editRow, "J").NumberFormat = "#,##0.00"
        wsDaily.Cells(editRow, "J").Value = rateVal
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
        lr.Range.Cells(1, 3).Formula = "=IF(AND(B" & rowNum & "<>"""",ISNUMBER(B" & rowNum & ")),TEXT(B" & rowNum & ",""mmmm yyyy""),"""")"
        lr.Range.Cells(1, 3).HorizontalAlignment = xlCenter
        lr.Range.Cells(1, 4).NumberFormat = "0"
        lr.Range.Cells(1, 4).Value = CLng(Val(cidClean))
        lr.Range.Cells(1, 4).HorizontalAlignment = xlCenter
        lr.Range.Cells(1, 5).Formula = "=IF(D" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(D" & rowNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""Unknown""))"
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
        lr.Range.Cells(1, 11).Formula = "=IF(OR(I" & rowNum & "="""",J" & rowNum & "=""""),0,ROUND(I" & rowNum & "*J" & rowNum & ",2))"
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
    wsDaily.Range("D8").Value = CLng(Val(cidClean))
    wsDaily.Range("F8").Value = Year(entryDt)
    wsDaily.Range("H8").Value = Format(entryDt, "mmmm")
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
    cidStr = Trim(CStr(wsDaily.Range("C7").Value & ""))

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

    With wsDaily.Range("E7").Validation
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
    prodName = Trim(CStr(wsDaily.Range("F7").Value & ""))
    If prodName = "" Then Exit Sub

    Dim tbl As ListObject
    Set tbl = wsProd.ListObjects("tblProducts")
    If Not tbl.DataBodyRange Is Nothing Then
        Dim r As Long
        For r = 1 To tbl.DataBodyRange.Rows.Count
            If StrComp(Trim(CStr(tbl.DataBodyRange.Cells(r, 2).Value & "")), prodName, vbTextCompare) = 0 Then
                gSuppressDailyEvents = True
                wsDaily.Range("I7").Value = Val(tbl.DataBodyRange.Cells(r, 5).Value)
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
    wsDaily.Range("A7").Value = "(Auto New)"
    wsDaily.Range("B7").Value = Date
    wsDaily.Range("C7").ClearContents
    wsDaily.Range("E7:I7").ClearContents
    wsDaily.Range("L7").ClearContents
    gSuppressDailyEvents = False
    SyncDailyVehicleDropdown
    Application.Calculate
    wsDaily.Range("B7").Select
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
    eid = Trim(CStr(wsDaily.Cells(sheetRow, "A").Value & ""))
    If eid = "" Then Exit Sub

    gSuppressDailyEvents = True
    wsDaily.Range("A7").Value = eid
    wsDaily.Range("B7").Value = wsDaily.Cells(sheetRow, "B").Value
    wsDaily.Range("C7").Value = wsDaily.Cells(sheetRow, "D").Value
    wsDaily.Range("E7").Value = wsDaily.Cells(sheetRow, "F").Value
    wsDaily.Range("F7").Value = wsDaily.Cells(sheetRow, "G").Value
    wsDaily.Range("G7").Value = wsDaily.Cells(sheetRow, "H").Value
    wsDaily.Range("H7").Value = wsDaily.Cells(sheetRow, "I").Value
    wsDaily.Range("I7").Value = wsDaily.Cells(sheetRow, "J").Value
    wsDaily.Range("L7").Value = sheetRow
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

    dtVal = wsDaily.Range("B7").Value
    cidVal = wsDaily.Range("C7").Value
    wsDaily.Range("D7").Calculate
    custCheck = Trim(CStr(wsDaily.Range("D7").Value & ""))
    vehNo = Trim(CStr(wsDaily.Range("E7").Value & ""))
    prodName = Trim(CStr(wsDaily.Range("F7").Value & ""))
    slipNo = Trim(CStr(wsDaily.Range("G7").Value & ""))
    qtyVal = wsDaily.Range("H7").Value
    rateVal = wsDaily.Range("I7").Value

    If Not IsDate(dtVal) Then
        MsgBox "Please enter a valid Entry Date in B7.", vbExclamation, "Validation"
        wsDaily.Range("B7").Select
        Exit Sub
    End If
    If Trim(CStr(cidVal & "")) = "" Or custCheck = "" Or StrComp(custCheck, "Not Found", vbTextCompare) = 0 Then
        MsgBox "Please enter a valid Customer ID in C7.", vbExclamation, "Validation"
        wsDaily.Range("C7").Select
        Exit Sub
    End If
    If prodName = "" Then
        MsgBox "Please select a Product Name in F7.", vbExclamation, "Validation"
        wsDaily.Range("F7").Select
        Exit Sub
    End If
    If Not IsNumeric(qtyVal) Or Trim(CStr(qtyVal & "")) = "" Or Val(qtyVal) <= 0 Then
        MsgBox "Please enter Qty > 0 in H7.", vbExclamation, "Validation"
        wsDaily.Range("H7").Select
        Exit Sub
    End If
    If Not IsNumeric(rateVal) Or Trim(CStr(rateVal & "")) = "" Or Val(rateVal) < 0 Then
        SyncDailyProductRate
        rateVal = wsDaily.Range("I7").Value
        If Not IsNumeric(rateVal) Or Trim(CStr(rateVal & "")) = "" Or Val(rateVal) < 0 Then
            MsgBox "Please enter a valid Rate (>= 0) in I7.", vbExclamation, "Validation"
            wsDaily.Range("I7").Select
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
    lr.Range.Cells(1, 3).Formula = "=IF(AND(B" & rowNum & "<>"""",ISNUMBER(B" & rowNum & ")),TEXT(B" & rowNum & ",""mmmm yyyy""),"""")"
    lr.Range.Cells(1, 3).HorizontalAlignment = xlCenter
    lr.Range.Cells(1, 4).NumberFormat = "0"
    lr.Range.Cells(1, 4).Value = CLng(Val(cidVal))
    lr.Range.Cells(1, 4).HorizontalAlignment = xlCenter
    lr.Range.Cells(1, 5).Formula = "=IF(D" & rowNum & "="""","""",IFERROR(INDEX('08_Customer_Master'!$C$11:$C$502,MATCH(D" & rowNum & ",'08_Customer_Master'!$A$11:$A$502,0)),""Unknown""))"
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
    lr.Range.Cells(1, 11).Formula = "=IF(OR(I" & rowNum & "="""",J" & rowNum & "=""""),0,ROUND(I" & rowNum & "*J" & rowNum & ",2))"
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
    wsDaily.Range("D8").Value = CLng(Val(cidVal))
    wsDaily.Range("F8").Value = Year(entryDt)
    wsDaily.Range("H8").Value = Format(entryDt, "mmmm")
    wsDaily.Range("A7").Value = "(Auto New)"
    wsDaily.Range("F7:I7").ClearContents
    wsDaily.Range("L7").ClearContents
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
    targetId = Trim(CStr(wsDaily.Range("A7").Value & ""))
    targetRow = CLng(Val(wsDaily.Range("L7").Value))

    If targetId = "" Or targetId = "(Auto New)" Or targetRow < 11 Then
        MsgBox "Please click an existing row in the table below first to load it for modification.", vbExclamation, "No Entry Selected"
        Exit Sub
    End If

    If StrComp(Trim(CStr(wsDaily.Cells(targetRow, "A").Value & "")), targetId, vbTextCompare) <> 0 Then
        MsgBox "Selected row no longer matches Entry ID '" & targetId & "'. Please re-select the row.", vbExclamation, "Row Mismatch"
        Exit Sub
    End If

    Dim curStatus As String
    curStatus = Trim(CStr(wsDaily.Cells(targetRow, "L").Value & ""))
    If StrComp(curStatus, "Billed", vbTextCompare) = 0 Then
        If MsgBox("Entry '" & targetId & "' is already marked 'Billed'. Update it anyway?", vbQuestion + vbYesNo, "Confirm Modify Billed Entry") <> vbYes Then
            Exit Sub
        End If
    End If

    Dim dtVal As Variant, cidVal As Variant, custCheck As String
    Dim vehNo As String, prodName As String, slipNo As String
    Dim qtyVal As Variant, rateVal As Variant

    dtVal = wsDaily.Range("B7").Value
    cidVal = wsDaily.Range("C7").Value
    wsDaily.Range("D7").Calculate
    custCheck = Trim(CStr(wsDaily.Range("D7").Value & ""))
    vehNo = Trim(CStr(wsDaily.Range("E7").Value & ""))
    prodName = Trim(CStr(wsDaily.Range("F7").Value & ""))
    slipNo = Trim(CStr(wsDaily.Range("G7").Value & ""))
    qtyVal = wsDaily.Range("H7").Value
    rateVal = wsDaily.Range("I7").Value

    If Not IsDate(dtVal) Or Trim(CStr(cidVal & "")) = "" Or custCheck = "" Or StrComp(custCheck, "Not Found", vbTextCompare) = 0 Or prodName = "" Then
        MsgBox "Please ensure Entry Date, valid Customer ID, and Product Name are filled.", vbExclamation, "Validation"
        Exit Sub
    End If
    If Not IsNumeric(qtyVal) Or Trim(CStr(qtyVal & "")) = "" Or Val(qtyVal) <= 0 Then
        MsgBox "Please enter Qty > 0 in H7.", vbExclamation, "Validation"
        Exit Sub
    End If
    If Not IsNumeric(rateVal) Or Trim(CStr(rateVal & "")) = "" Or Val(rateVal) < 0 Then
        MsgBox "Please enter Rate >= 0 in I7.", vbExclamation, "Validation"
        Exit Sub
    End If

    Dim wasProt As Boolean
    wasProt = wsDaily.ProtectContents
    If wasProt Then wsDaily.Unprotect modSecurity.SHEET_PASS()

    wsDaily.Cells(targetRow, "B").NumberFormat = "dd-mmm-yyyy"
    wsDaily.Cells(targetRow, "B").Value = CDate(dtVal)
    wsDaily.Cells(targetRow, "D").NumberFormat = "0"
    wsDaily.Cells(targetRow, "D").Value = CLng(Val(cidVal))
    wsDaily.Cells(targetRow, "F").Value = vehNo
    wsDaily.Cells(targetRow, "G").Value = prodName
    wsDaily.Cells(targetRow, "H").NumberFormat = "@"
    wsDaily.Cells(targetRow, "H").Value = slipNo
    wsDaily.Cells(targetRow, "I").NumberFormat = "#,##0.00"
    wsDaily.Cells(targetRow, "I").Value = CDbl(qtyVal)
    wsDaily.Cells(targetRow, "J").NumberFormat = "#,##0.00"
    wsDaily.Cells(targetRow, "J").Value = CDbl(rateVal)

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

    wsMemo.Range("J11").MergeArea.ClearContents
    wsMemo.Range("J12").MergeArea.ClearContents
    wsMemo.Range("J13").MergeArea.ClearContents
    wsMemo.Range("J15").MergeArea.ClearContents
    wsMemo.Range("C35").MergeArea.ClearContents
    wsMemo.Range("O7").MergeArea.ClearContents
    For r = 20 To 34
        wsMemo.Cells(r, "B").MergeArea.ClearContents
        wsMemo.Cells(r, "E").MergeArea.ClearContents
    Next r
    wsMemo.Range("H20:H34").ClearContents
    wsMemo.Range("M20:M34").ClearContents

    wsMemo.Range("J11").Value = cidNum
    wsMemo.Range("O6").Calculate
    wsMemo.Range("J12").Value = Trim(CStr(wsMemo.Range("O6").Value & ""))
    If latestDt > 0 Then
        wsMemo.Range("J13").Value = latestDt
    Else
        wsMemo.Range("J13").Value = Date
    End If
    wsMemo.Range("J15").Value = singleVeh
    wsMemo.Range("C35").Value = entryCount
    wsMemo.Range("O7").Value = idCsv

    modAutoBill.gIsLoadingBill = False
    modAutoBill.SyncCustomerTaxRates

    For k = 1 To prodCount
        Dim mr As Long
        mr = 19 + k
        wsMemo.Cells(mr, "B").Value = prodNames(k)
        If prodSlips(k) <> "" Then
            wsMemo.Cells(mr, "E").Value = "Daily slips: " & prodSlips(k) & " (" & prodDays(k) & " entries)"
        Else
            wsMemo.Cells(mr, "E").Value = "Monthly daily supply (" & prodDays(k) & " entries)"
        End If
        wsMemo.Cells(mr, "H").Value = prodQty(k)

        If prodQty(k) > 0 Then
            Dim effRate As Double, mastPrice As Double
            effRate = Round(prodAmt(k) / prodQty(k), 2)
            wsMemo.Range("N" & mr).Calculate
            mastPrice = Val(wsMemo.Range("N" & mr).Value)
            If Abs(effRate - mastPrice) > 0.005 Then
                wsMemo.Cells(mr, "M").Value = effRate
            End If
        End If
    Next k

    If Trim(CStr(wsMemo.Range("O37").Value & "")) = "" Then
        wsMemo.Range("O37").Value = "ACC-01"
    End If
    modAutoBill.RefreshMemoItemBorders
    modAutoBill.SyncMemoVehicleDropdown
    modAutoBill.RefreshMemoOwnerInspector
    Application.Calculate

    wsMemo.Activate
    wsMemo.Range("A1").Select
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
    modAutoBill.PickDateForCell wsRpt.Range("C8")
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

    ' Determine exact dynamic column count: SL(1), CustID(2), Name(3), SlipQty(4), Active Products(5..4+prodCount), Total(5+prodCount)
    Dim totCols As Long
    totCols = 5 + prodCount
    Dim lastColLet As String, lastProdLet As String
    lastColLet = ColLetterFromNum(totCols)
    If prodCount > 0 Then
        lastProdLet = ColLetterFromNum(4 + prodCount)
    Else
        lastProdLet = "E"
    End If

    ' Clean canvas A3:CZ600 for monochrome report rendering (supports up to 100 dynamic products)
    Dim ed As Variant
    With wsRpt.Range("A3:CZ6")
        .UnMerge
        .Borders(xlEdgeBottom).LineStyle = xlNone
    End With
    With wsRpt.Range("D8:CZ8")
        .UnMerge
        .ClearContents
    End With
    With wsRpt.Range("A10:CZ600")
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

    ' Strict 4-Tier Corporate Print Header across 1..totCols (Rows 3-6) synced to Active Owner Account
    If totCols <= 5 Then
        wsRpt.Rows(3).RowHeight = 32.0
    Else
        wsRpt.Rows(3).RowHeight = 25.0
    End If
    wsRpt.Range("A3:" & lastColLet & "3").Merge
    wsRpt.Range("A3").Formula = "=IFERROR(INDEX(Settings!$C$43:$C$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C6)"
    wsRpt.Range("A3:" & lastColLet & "3").Font.Size = 16
    wsRpt.Range("A3:" & lastColLet & "3").Font.Bold = True
    wsRpt.Range("A3:" & lastColLet & "3").Font.Color = RGB(0, 0, 0)
    wsRpt.Range("A3:" & lastColLet & "3").WrapText = True
    wsRpt.Range("A3:" & lastColLet & "3").HorizontalAlignment = xlCenter
    wsRpt.Range("A3:" & lastColLet & "3").VerticalAlignment = xlCenter

    If totCols <= 5 Then
        wsRpt.Rows(4).RowHeight = 32.0
    Else
        wsRpt.Rows(4).RowHeight = 28.0
    End If
    wsRpt.Range("A4:" & lastColLet & "4").Merge
    wsRpt.Range("A4").Formula = "=IF(TRIM(Settings!C18)<>"""",Settings!C18&CHAR(10),"""")&IFERROR(INDEX(Settings!$D$43:$D$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C7)"
    wsRpt.Range("A4:" & lastColLet & "4").Font.Size = 9.5
    wsRpt.Range("A4:" & lastColLet & "4").Font.Bold = False
    wsRpt.Range("A4:" & lastColLet & "4").Font.Color = RGB(51, 65, 85)
    wsRpt.Range("A4:" & lastColLet & "4").WrapText = True
    wsRpt.Range("A4:" & lastColLet & "4").HorizontalAlignment = xlCenter
    wsRpt.Range("A4:" & lastColLet & "4").VerticalAlignment = xlCenter

    If totCols <= 6 Then
        wsRpt.Rows(5).RowHeight = 32.0
    Else
        wsRpt.Rows(5).RowHeight = 28.0
    End If
    wsRpt.Range("A5:" & lastColLet & "5").Merge
    wsRpt.Range("A5").Formula = "=IFERROR(INDEX(Settings!$E$43:$E$50,MATCH('03_Credit_Memo'!$O$37,Settings!$B$43:$B$50,0)),Settings!C8&""  |  ""&Settings!C9&CHAR(10)&""TIN: ""&Settings!C10&""  •  BIN: ""&Settings!C11&IF(TRIM(Settings!C19)<>"""",""  •  Trade License: ""&Settings!C19,""""))"
    wsRpt.Range("A5:" & lastColLet & "5").Font.Size = IIf(totCols <= 7, 8.5, 9.0)
    wsRpt.Range("A5:" & lastColLet & "5").Font.Color = RGB(71, 85, 105)
    wsRpt.Range("A5:" & lastColLet & "5").WrapText = True
    wsRpt.Range("A5:" & lastColLet & "5").HorizontalAlignment = xlCenter
    wsRpt.Range("A5:" & lastColLet & "5").VerticalAlignment = xlCenter

    wsRpt.Rows(6).RowHeight = 22.0
    wsRpt.Range("A6:" & lastColLet & "6").Merge
    wsRpt.Range("A6").Value = "CUSTOMER-WISE DAILY ENTRY REPORT"
    wsRpt.Range("A6:" & lastColLet & "6").Font.Size = 12
    wsRpt.Range("A6:" & lastColLet & "6").Font.Bold = True
    wsRpt.Range("A6:" & lastColLet & "6").Font.Color = RGB(0, 0, 0)
    wsRpt.Range("A6:" & lastColLet & "6").WrapText = True
    wsRpt.Range("A6:" & lastColLet & "6").HorizontalAlignment = xlCenter
    wsRpt.Range("A6:" & lastColLet & "6").VerticalAlignment = xlCenter
    With wsRpt.Range("A6:" & lastColLet & "6").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(0, 0, 0)
    End With

    wsRpt.Rows(7).RowHeight = 5.0

    ' Row 8: Non-clipping Report Date (A8:B8 Label, C8 Date) & Wrapped Summary Line (D8:lastCol8)
    If totCols <= 6 Then
        wsRpt.Rows(8).RowHeight = 38.0
    Else
        wsRpt.Rows(8).RowHeight = 24.0
    End If
    wsRpt.Range("A8:B8").UnMerge
    wsRpt.Range("A8:B8").Merge
    wsRpt.Range("A8").Value = "Report Date:"
    wsRpt.Range("A8:B8").Font.Size = 9.0
    wsRpt.Range("A8:B8").Font.Bold = True
    wsRpt.Range("A8:B8").Font.Color = RGB(15, 23, 42)
    wsRpt.Range("A8:B8").HorizontalAlignment = xlRight
    wsRpt.Range("A8:B8").VerticalAlignment = xlCenter

    wsRpt.Range("C8").NumberFormat = "dd-mmm-yyyy"
    wsRpt.Range("C8").Font.Size = 10.0
    wsRpt.Range("C8").Font.Bold = True
    wsRpt.Range("C8").Font.Color = RGB(0, 0, 0)
    wsRpt.Range("C8").HorizontalAlignment = xlCenter
    wsRpt.Range("C8").VerticalAlignment = xlCenter

    wsRpt.Range("D8:" & lastColLet & "8").Merge
    wsRpt.Range("D8").Value = "Day: " & Format(rptDt, "ddd, dd-mmm-yyyy") & _
        "   |   Customers: " & CStr(custCount) & _
        "   |   Slips: " & CStr(grandSlips) & _
        "   |   Sales (BDT): " & Format(grandAmt, "#,##0.00")
    wsRpt.Range("D8").Font.Size = IIf(totCols <= 6, 8.2, 8.8)
    wsRpt.Range("D8").Font.Bold = True
    wsRpt.Range("D8").Font.Color = RGB(15, 23, 42)
    wsRpt.Range("D8").WrapText = True
    wsRpt.Range("D8").HorizontalAlignment = xlLeft
    wsRpt.Range("D8").VerticalAlignment = xlCenter
    wsRpt.Range("D8").IndentLevel = 1

    wsRpt.Rows(9).RowHeight = 26.0

    ' Set standardized compact Column Widths for A4 Portrait & reset unused trailing columns (..CZ)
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
    wsRpt.Columns("A").ColumnWidth = IIf(totCols <= 6, 5.0, 4.5)
    wsRpt.Columns("B").ColumnWidth = IIf(totCols <= 6, 9.5, 9.0)
    wsRpt.Columns("C").ColumnWidth = IIf(totCols <= 6, 25.5, 23.0)
    wsRpt.Columns("D").ColumnWidth = IIf(totCols <= 6, 11.0, 6.5)
    For k = 1 To prodCount
        wsRpt.Columns(4 + k).ColumnWidth = prodW
    Next k
    wsRpt.Columns(5 + prodCount).ColumnWidth = IIf(totCols <= 6, 13.5, 9.0)
    If totCols < 104 Then
        wsRpt.Range(wsRpt.Columns(totCols + 1), wsRpt.Columns(104)).ColumnWidth = 8.5
    End If

    ' Row 10: Dynamic Monochrome Table Headers (28pt, centered product headers w/ WrapText)
    wsRpt.Rows(10).RowHeight = 28.0
    wsRpt.Cells(10, 1).Value = "SL"
    wsRpt.Cells(10, 2).Value = "Customer ID"
    wsRpt.Cells(10, 3).Value = "Customer Name"
    wsRpt.Cells(10, 4).Value = "Slip Qty"
    For k = 1 To prodCount
        wsRpt.Cells(10, 4 + k).Value = prodNames(k)
    Next k
    wsRpt.Cells(10, 5 + prodCount).Value = "Total"

    With wsRpt.Range("A10:" & lastColLet & "10")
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
    wsRpt.Cells(10, 3).HorizontalAlignment = xlLeft

    ' Populate Data Rows (starting Row 11)
    Dim curRow As Long
    curRow = 11
    If custCount = 0 Then
        wsRpt.Rows(curRow).RowHeight = 22.0
        wsRpt.Range("A" & curRow & ":" & lastColLet & curRow).Merge
        wsRpt.Range("A" & curRow).Value = "No entries found for selected date (" & Format(rptDt, "dd-mmm-yyyy") & ")."
        wsRpt.Range("A" & curRow).Font.Italic = True
        wsRpt.Range("A" & curRow).Font.Color = RGB(75, 85, 99)
        wsRpt.Range("A" & curRow).HorizontalAlignment = xlCenter
        wsRpt.Range("A" & curRow).VerticalAlignment = xlCenter
        curRow = curRow + 1
    Else
        For i = 1 To custCount
            If Len(custNames(i)) > 26 Then
                wsRpt.Rows(curRow).RowHeight = 28.0
            Else
                wsRpt.Rows(curRow).RowHeight = 19.0
            End If
            wsRpt.Cells(curRow, 1).Value = i
            wsRpt.Cells(curRow, 1).NumberFormat = "0"
            wsRpt.Cells(curRow, 1).HorizontalAlignment = xlCenter

            wsRpt.Cells(curRow, 2).NumberFormat = "0"
            wsRpt.Cells(curRow, 2).Value = IIf(IsNumeric(custIds(i)), CLng(Val(custIds(i))), custIds(i))
            wsRpt.Cells(curRow, 2).HorizontalAlignment = xlCenter

            wsRpt.Cells(curRow, 3).Value = custNames(i)
            wsRpt.Cells(curRow, 3).WrapText = True
            wsRpt.Cells(curRow, 3).HorizontalAlignment = xlLeft

            wsRpt.Cells(curRow, 4).Value = custSlips(i)
            wsRpt.Cells(curRow, 4).NumberFormat = "#,##0"
            wsRpt.Cells(curRow, 4).HorizontalAlignment = xlCenter

            For k = 1 To prodCount
                wsRpt.Cells(curRow, 4 + k).Value = qtyMatrix(k, i)
                wsRpt.Cells(curRow, 4 + k).NumberFormat = "#,##0.00;(#,##0.00);""-"""
                wsRpt.Cells(curRow, 4 + k).HorizontalAlignment = xlRight
            Next k

            Dim totalColIdx As Long
            totalColIdx = 5 + prodCount
            If prodCount > 0 Then
                wsRpt.Cells(curRow, totalColIdx).Formula = "=SUM(E" & curRow & ":" & lastProdLet & curRow & ")"
            Else
                wsRpt.Cells(curRow, totalColIdx).Value = 0
            End If
            wsRpt.Cells(curRow, totalColIdx).NumberFormat = "#,##0.00"
            wsRpt.Cells(curRow, totalColIdx).HorizontalAlignment = xlRight
            wsRpt.Cells(curRow, totalColIdx).Font.Bold = True

            wsRpt.Range("A" & curRow & ":" & lastColLet & curRow).VerticalAlignment = xlCenter
            With wsRpt.Range("A" & curRow & ":" & lastColLet & curRow).Borders(xlEdgeBottom)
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
    wsRpt.Range("A" & totRow & ":C" & totRow).Merge
    wsRpt.Range("A" & totRow).Value = "Total"
    wsRpt.Range("A" & totRow).HorizontalAlignment = xlLeft
    If custCount > 0 Then
        wsRpt.Cells(totRow, 4).Formula = "=SUM(D11:D" & (totRow - 1) & ")"
        For k = 1 To prodCount + 1
            Dim cLet As String
            cLet = ColLetterFromNum(4 + k)
            wsRpt.Cells(totRow, 4 + k).Formula = "=SUM(" & cLet & "11:" & cLet & (totRow - 1) & ")"
        Next k
    Else
        wsRpt.Cells(totRow, 4).Value = 0
        For k = 1 To prodCount + 1
            wsRpt.Cells(totRow, 4 + k).Value = 0
        Next k
    End If
    wsRpt.Cells(totRow, 4).NumberFormat = "#,##0"
    wsRpt.Cells(totRow, 4).HorizontalAlignment = xlCenter
    wsRpt.Range("E" & totRow & ":" & lastColLet & totRow).NumberFormat = "#,##0.00"
    wsRpt.Range("E" & totRow & ":" & lastColLet & totRow).HorizontalAlignment = xlRight
    With wsRpt.Range("A" & totRow & ":" & lastColLet & totRow)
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
    curC = 1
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

    wsRpt.Range("A3:CZ600").Locked = True
    wsRpt.Range("A3:CZ600").FormulaHidden = True
    wsRpt.Range("C8").Locked = False
    wsRpt.Range("C8").FormulaHidden = False
    wsRpt.Range("C8").Interior.Color = RGB(254, 249, 195)

    With wsRpt.PageSetup
        .PrintArea = "$A$3:$" & lastColLet & "$" & (sigRow + 1)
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
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.45)
        .HeaderMargin = Application.InchesToPoints(0.18)
        .FooterMargin = Application.InchesToPoints(0.18)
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
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
        .HeaderMargin = Application.InchesToPoints(0.18)
        .FooterMargin = Application.InchesToPoints(0.18)
    End With
    wsRpt.Activate
    wsRpt.Range("A1").Select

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
    dtTag = Format(CDate(wsRpt.Range("C8").Value), "dd-mmm-yyyy")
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
    If Not Intersect(Target, Me.Range("C8")) Is Nothing Then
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
    If Not Intersect(Target, Me.Range("C8")) Is Nothing Then
        Cancel = True
        modAutoBill.PickDateForCell Me.Range("C8")
        modDailySales.RefreshDailyCustomerReport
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
    If Target.Row >= 11 And Target.Column <= 12 Then
        If Trim(CStr(Me.Cells(Target.Row, "A").Value & "")) <> "" Then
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
    If Not Intersect(Target, Me.Range("B7")) Is Nothing Then
        Cancel = True
        modAutoBill.PickDateForCell Me.Range("B7")
        Exit Sub
    End If
    If Target.Row >= 11 And Target.Column <= 12 Then
        If Trim$(CStr(Me.Cells(Target.Row, "A").Value & "")) <> "" Then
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
    If Not Intersect(Target, Me.Range("C7")) Is Nothing Then
        modDailySales.SyncDailyVehicleDropdown
    End If
    If Not Intersect(Target, Me.Range("F7")) Is Nothing Then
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
    defCid = Trim(CStr(wsDaily.Range("D8").Value & ""))
    If defCid = "" Then defCid = Trim(CStr(ThisWorkbook.Worksheets("03_Credit_Memo").Range("J11").Value & ""))
    defYr = Trim(CStr(wsDaily.Range("F8").Value & ""))
    If defYr = "" Then defYr = CStr(Year(Date))
    defMo = Trim(CStr(wsDaily.Range("H8").Value & ""))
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
    activeAcc = Trim(CStr(wsMemo.Range("O37").Value & ""))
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

    wsMemo.Range("O37").Value = selId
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
        eid = Trim$(CStr(wsDaily.Cells(mEditRow, "A").Value & ""))
        Me.lblDailyMode.Caption = "EDIT MODE: " & eid
        Me.lblDailyMode.ForeColor = RGB(5, 150, 105)
        Me.cmdSaveEntry.Caption = "Update Daily Entry"
        Me.cmdSaveEntry.BackColor = RGB(5, 150, 105)

        If IsDate(wsDaily.Cells(mEditRow, "B").Value) Then
            Me.txtEntryDate.Text = Format(CDate(wsDaily.Cells(mEditRow, "B").Value), "dd-mmm-yyyy")
        Else
            Me.txtEntryDate.Text = Format(Date, "dd-mmm-yyyy")
        End If
        Me.txtCustomerID.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "D").Value & ""))
        Me.txtSearchName.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "E").Value & ""))
        LoadCustomerVehicles Me.txtCustomerID.Text
        Me.cboVehicleNo.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "F").Value & ""))
        Me.cboProduct.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "G").Value & ""))
        Me.txtSlipNo.Text = Trim$(CStr(wsDaily.Cells(mEditRow, "H").Value & ""))
        Me.txtQty.Text = CStr(Val(wsDaily.Cells(mEditRow, "I").Value))
        Me.txtRate.Text = CStr(Val(wsDaily.Cells(mEditRow, "J").Value))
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
    If Not Intersect(Target, Me.Range("A11:A22")) Is Nothing Then
        Dim monthName As String
        Dim yrStr As String
        Dim fullMonth As String
        monthName = Trim(CStr(Target.Value & ""))
        yrStr = Trim(CStr(Me.Range("B7").Value & ""))
        If yrStr = "" Then yrStr = CStr(Year(Date))
        If monthName <> "" Then
            If InStr(monthName, " ") > 0 Then
                fullMonth = monthName
            Else
                fullMonth = monthName & " " & yrStr
            End If
            If CStr(Me.Range("C7").Value & "") <> fullMonth Then
                Application.EnableEvents = False
                Me.Range("C7").NumberFormat = "@"
                Me.Range("C7").Value = fullMonth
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
    If Not Intersect(Target, Me.Range("B7")) Is Nothing Then
        Dim yrStr As String
        Dim curVal As String
        Dim curMonth As String
        Dim spPos As Long
        yrStr = Trim(CStr(Me.Range("B7").Value & ""))
        If yrStr <> "" Then
            curVal = Trim(CStr(Me.Range("C7").Value & ""))
            spPos = InStr(curVal, " ")
            If spPos > 1 Then
                curMonth = Left(curVal, spPos - 1)
            ElseIf curVal <> "" Then
                curMonth = curVal
            Else
                curMonth = "July"
            End If
            Application.EnableEvents = False
            Me.Range("C7").NumberFormat = "@"
            Me.Range("C7").Value = curMonth & " " & yrStr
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
    If Not Intersect(Target, Me.Range("F11:F45")) Is Nothing Then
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
        If Not Intersect(Target, Me.Range("J11,B20:M34")) Is Nothing Then
            Application.EnableEvents = False
            Me.Range("O7").MergeArea.ClearContents
            Application.EnableEvents = True
        End If
    End If
    If Not Intersect(Target, Me.Range("B20:B34")) Is Nothing Then
        Application.EnableEvents = False
        modAutoBill.RefreshMemoItemBorders
        Application.EnableEvents = True
    End If
    If Not Intersect(Target, Me.Range("J11")) Is Nothing Then
        Application.EnableEvents = False
        modAutoBill.SyncMemoVehicleDropdown
        If Not modAutoBill.gIsLoadingBill Then
            modAutoBill.SyncCustomerTaxRates
        End If
        Application.Calculate
        modAutoBill.AdjustMemoWrapRowHeights Me
        Application.EnableEvents = True
    End If
    If Not Intersect(Target, Me.Range("J15")) Is Nothing Then
        Application.EnableEvents = False
        Application.Calculate
        modAutoBill.AdjustMemoWrapRowHeights Me
        Application.EnableEvents = True
    End If
    If Not Intersect(Target, Me.Range("O37")) Is Nothing Then
        Application.EnableEvents = False
        If Trim(CStr(Me.Range("O37").Value & "")) = "" Then
            Me.Range("O37").Value = "ACC-01"
        End If
        modAutoBill.RefreshMemoOwnerInspector
        Application.Calculate
        modSecurity.LogAudit "CreditMemo", "OWNER_ACCOUNT_SELECTED", "OwnerAccount=" & Trim(CStr(Me.Range("O37").Value & ""))
        Application.EnableEvents = True
    End If
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 And Target.MergeArea.Address <> Me.Range("J15").MergeArea.Address Then Exit Sub
    If Not Intersect(Target, Me.Range("J15").MergeArea) Is Nothing Then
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
    If Target.Row >= 20 And Target.Row <= 34 And Target.Column >= 1 And Target.Column <= 11 And Target.Rows.Count = 1 Then
        If Trim(CStr(Me.Cells(Target.Row, "B").Value & "")) <> "" Then
            Cancel = True
            modAutoBill.OpenMemoItemEditorAtRow Target.Row
            Exit Sub
        End If
    End If
    If Target.CountLarge > 1 And Target.MergeArea.Address <> Me.Range("J13").MergeArea.Address And Target.MergeArea.Address <> Me.Range("J11").MergeArea.Address Then Exit Sub
    If Not Intersect(Target, Me.Range("J13").MergeArea) Is Nothing Then
        Cancel = True
        modAutoBill.PickMemoBillDate
        Exit Sub
    End If
    If Not Intersect(Target, Me.Range("J11").MergeArea) Is Nothing Then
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
    If Not Intersect(Target, Me.Range("B8,I8,K8")) Is Nothing Then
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
    For r = 8 To 202
        prodName = Trim(CStr(wsProd.Cells(r, "B").Value & ""))
        statusTxt = LCase(Trim(CStr(wsProd.Cells(r, "F").Value & "")))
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

    Dim r As Long
    Dim rowCode As String
    Dim found As Boolean
    found = False

    For r = 8 To 202
        rowCode = Trim(CStr(wsProd.Cells(r, "A").Value & ""))
        If rowCode <> "" And StrComp(rowCode, codeTxt, vbTextCompare) = 0 Then
            mUpdating = True
            Me.cboProduct.Value = Trim(CStr(wsProd.Cells(r, "B").Value & ""))
            Me.txtPrice.Text = CStr(wsProd.Cells(r, "E").Value)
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

    Dim r As Long
    For r = 8 To 202
        If StrComp(Trim(CStr(wsProd.Cells(r, "B").Value & "")), pName, vbTextCompare) = 0 Then
            mUpdating = True
            Me.txtCode.Text = Trim(CStr(wsProd.Cells(r, "A").Value & ""))
            Me.txtPrice.Text = CStr(wsProd.Cells(r, "E").Value)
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
        rowProd = Trim(CStr(wsMemo.Cells(r, "B").Value & ""))
        rowCode = Trim(CStr(wsMemo.Cells(r, "A").Value & ""))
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
        newQty = Val(wsMemo.Cells(matchRow, "H").Value) + qtyVal
        wsMemo.Cells(matchRow, "H").Value = newQty
        If descTxt <> "" Then
            wsMemo.Cells(matchRow, "E").Value = descTxt
        End If
        wsMemo.Range("N" & matchRow).Calculate
        masterPrice = Val(wsMemo.Range("N" & matchRow).Value)
        If Abs(priceVal - masterPrice) > 0.0001 Then
            wsMemo.Cells(matchRow, "M").Value = priceVal
        Else
            wsMemo.Cells(matchRow, "M").ClearContents
        End If
        Me.lblStatus.ForeColor = RGB(234, 88, 12)
        Me.lblStatus.Caption = "Updated: " & prodName & " (Total Qty: " & Format(newQty, "#,##0.00") & ")"
    Else
        If emptyRow = 0 Then
            Application.EnableEvents = prevEvents
            MsgBox "Maximum 15 unique products per Credit Memo reached.", vbExclamation, "Item Limit"
            Exit Sub
        End If
        wsMemo.Cells(emptyRow, "B").Value = prodName
        wsMemo.Cells(emptyRow, "E").Value = descTxt
        wsMemo.Cells(emptyRow, "H").Value = qtyVal
        wsMemo.Range("N" & emptyRow).Calculate
        masterPrice = Val(wsMemo.Range("N" & emptyRow).Value)
        If Abs(priceVal - masterPrice) > 0.0001 Then
            wsMemo.Cells(emptyRow, "M").Value = priceVal
        Else
            wsMemo.Cells(emptyRow, "M").ClearContents
        End If
        Me.lblStatus.ForeColor = RGB(5, 150, 105)
        Me.lblStatus.Caption = "Added: " & prodName & " (Qty: " & Format(qtyVal, "#,##0.00") & ")"
    End If

    wsMemo.Range("O7").MergeArea.ClearContents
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
            If Trim(CStr(wsMemo.Cells(k, "B").Value & "")) = "" Then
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
    curProd = Trim(CStr(wsMemo.Cells(mTargetRow, "B").Value & ""))
    curCode = Trim(CStr(wsMemo.Cells(mTargetRow, "A").Value & ""))
    curDesc = Trim(CStr(wsMemo.Cells(mTargetRow, "E").Value & ""))
    curQty = Val(wsMemo.Cells(mTargetRow, "H").Value)
    If Trim(CStr(wsMemo.Cells(mTargetRow, "M").Value & "")) <> "" Then
        curRate = Val(wsMemo.Cells(mTargetRow, "M").Value)
    Else
        wsMemo.Range("N" & mTargetRow).Calculate
        curRate = Val(wsMemo.Range("N" & mTargetRow).Value)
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
    pNm = Trim(CStr(wsMemo.Cells(mTargetRow, "B").Value & ""))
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
    lastReg = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    If lastReg >= 7 Then
        Dim rr As Long
        For rr = 7 To lastReg
            If Trim(CStr(wsReg.Cells(rr, "A").Value & "")) <> "" Then
                If CLng(Val(wsReg.Cells(rr, "D").Value)) = cidNum Then
                    totBilled = totBilled + Val(wsReg.Cells(rr, "K").Value)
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
    wsLed.Range("B7").Select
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
            wsLed.Range("B7").Value = targetCID
        End If
    End If

    Dim custStr As String
    custStr = Trim(CStr(wsLed.Range("B7").Value & ""))

    Dim hasFrom As Boolean, hasTo As Boolean
    Dim fromDt As Date, toDt As Date
    hasFrom = IsDate(wsLed.Range("H7").Value) And Trim(CStr(wsLed.Range("H7").Value & "")) <> ""
    hasTo = IsDate(wsLed.Range("I7").Value) And Trim(CStr(wsLed.Range("I7").Value & "")) <> ""
    If hasFrom Then fromDt = CDate(wsLed.Range("H7").Value)
    If hasTo Then toDt = CDate(wsLed.Range("I7").Value)

    ' Reset Statement Grid (A12:I600)
    Dim ed As Variant
    With wsLed.Range("A12:I600")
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
    lastReg = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    If custStr <> "" And lastReg >= 7 Then
        For r = 7 To lastReg
            If Trim(CStr(wsReg.Cells(r, "A").Value & "")) <> "" And _
               Trim(CStr(wsReg.Cells(r, "D").Value & "")) = custStr Then
                wsReg.Cells(r, "C").Calculate
                wsReg.Cells(r, "K").Calculate
                If IsDate(wsReg.Cells(r, "B").Value) Then
                    Dim bDt As Date, bAmt As Double
                    bDt = CDate(wsReg.Cells(r, "B").Value)
                    bAmt = Val(wsReg.Cells(r, "K").Value)
                    If hasFrom And bDt < fromDt Then
                        effectiveBF = effectiveBF + bAmt
                    ElseIf (Not hasTo Or bDt <= toDt) Then
                        txCount = txCount + 1
                        ReDim Preserve txDate(1 To txCount): ReDim Preserve txRef(1 To txCount)
                        ReDim Preserve txType(1 To txCount): ReDim Preserve txRef2(1 To txCount)
                        ReDim Preserve txDesc(1 To txCount): ReDim Preserve txDebit(1 To txCount)
                        ReDim Preserve txCredit(1 To txCount): ReDim Preserve txKind(1 To txCount)
                        txDate(txCount) = CDbl(bDt)
                        txRef(txCount) = Trim(CStr(wsReg.Cells(r, "A").Value & ""))
                        txType(txCount) = "Bill"
                        txRef2(txCount) = Trim(CStr(wsReg.Cells(r, "F").Value & ""))
                        txDesc(txCount) = Trim(CStr(wsReg.Cells(r, "C").Value & "")) & " (" & Val(wsReg.Cells(r, "G").Value) & " Indent)"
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
    wsLed.Range("A10").Value = effectiveBF
    wsLed.Range("C10").Value = totalBilledPeriod
    wsLed.Range("E10").Value = totalPaidPeriod
    wsLed.Range("H10").Value = effectiveBF + totalBilledPeriod - totalPaidPeriod

    ' Render Statement Rows starting at Row 12
    Dim curRow As Long
    Dim runBal As Double
    curRow = 12
    runBal = 0

    If Abs(effectiveBF) > 0.0001 Then
        wsLed.Rows(curRow).RowHeight = 20.0
        wsLed.Range("E" & curRow & ":F" & curRow).Merge
        If hasFrom Then
            wsLed.Cells(curRow, 1).Value = fromDt
            wsLed.Cells(curRow, 1).NumberFormat = "dd-mmm-yyyy"
        ElseIf IsDate(bfDateVal) And Trim(CStr(bfDateVal & "")) <> "" Then
            wsLed.Cells(curRow, 1).Value = CDate(bfDateVal)
            wsLed.Cells(curRow, 1).NumberFormat = "dd-mmm-yyyy"
        Else
            wsLed.Cells(curRow, 1).Value = "Opening"
        End If
        wsLed.Cells(curRow, 1).HorizontalAlignment = xlCenter
        wsLed.Cells(curRow, 2).Value = "B/F"
        wsLed.Cells(curRow, 2).HorizontalAlignment = xlLeft
        wsLed.Cells(curRow, 3).Value = "B/F"
        wsLed.Cells(curRow, 3).HorizontalAlignment = xlCenter
        wsLed.Cells(curRow, 4).Value = "—"
        wsLed.Cells(curRow, 4).HorizontalAlignment = xlLeft
        wsLed.Cells(curRow, 5).Value = "Opening Balance (B/F)"
        wsLed.Cells(curRow, 5).HorizontalAlignment = xlLeft
        If effectiveBF >= 0 Then
            wsLed.Cells(curRow, 7).Value = effectiveBF
            wsLed.Cells(curRow, 8).Value = 0
        Else
            wsLed.Cells(curRow, 7).Value = 0
            wsLed.Cells(curRow, 8).Value = Abs(effectiveBF)
        End If
        runBal = effectiveBF
        wsLed.Cells(curRow, 9).Value = runBal
        wsLed.Range("G" & curRow & ":I" & curRow).NumberFormat = "#,##0.00"
        wsLed.Range("G" & curRow & ":I" & curRow).HorizontalAlignment = xlRight
        wsLed.Range("A" & curRow & ":I" & curRow).Font.Bold = True
        wsLed.Range("A" & curRow & ":I" & curRow).VerticalAlignment = xlCenter
        With wsLed.Range("A" & curRow & ":I" & curRow).Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(229, 231, 235)
        End With
        curRow = curRow + 1
    End If

    If txCount = 0 And Abs(effectiveBF) <= 0.0001 Then
        wsLed.Rows(curRow).RowHeight = 22.0
        wsLed.Range("A" & curRow & ":I" & curRow).Merge
        If custStr = "" Then
            wsLed.Cells(curRow, 1).Value = "Enter a Customer ID in B7 and click Load Ledger."
        Else
            wsLed.Cells(curRow, 1).Value = "No B/F balance, bills, or payments found for Customer ID '" & custStr & "'."
        End If
        wsLed.Cells(curRow, 1).Font.Italic = True
        wsLed.Cells(curRow, 1).Font.Color = RGB(75, 85, 99)
        wsLed.Cells(curRow, 1).HorizontalAlignment = xlCenter
        wsLed.Cells(curRow, 1).VerticalAlignment = xlCenter
        curRow = curRow + 1
    Else
        For i = 1 To txCount
            wsLed.Rows(curRow).RowHeight = 19.5
            wsLed.Range("E" & curRow & ":F" & curRow).Merge
            wsLed.Cells(curRow, 1).Value = CDate(txDate(i))
            wsLed.Cells(curRow, 1).NumberFormat = "dd-mmm-yyyy"
            wsLed.Cells(curRow, 1).HorizontalAlignment = xlCenter

            wsLed.Cells(curRow, 2).Value = txRef(i)
            wsLed.Cells(curRow, 2).HorizontalAlignment = xlLeft
            If txKind(i) = 1 Then
                wsLed.Cells(curRow, 2).Font.Color = RGB(3, 105, 161)
                wsLed.Cells(curRow, 2).Font.Underline = xlUnderlineStyleSingle
            End If

            wsLed.Cells(curRow, 3).Value = txType(i)
            wsLed.Cells(curRow, 3).HorizontalAlignment = xlCenter
            wsLed.Cells(curRow, 4).Value = IIf(txRef2(i) <> "", txRef2(i), "—")
            wsLed.Cells(curRow, 4).HorizontalAlignment = xlLeft
            wsLed.Cells(curRow, 5).Value = txDesc(i)
            wsLed.Cells(curRow, 5).HorizontalAlignment = xlLeft

            wsLed.Cells(curRow, 7).Value = txDebit(i)
            wsLed.Cells(curRow, 8).Value = txCredit(i)
            runBal = runBal + txDebit(i) - txCredit(i)
            wsLed.Cells(curRow, 9).Value = runBal

            wsLed.Range("G" & curRow & ":I" & curRow).NumberFormat = "#,##0.00"
            wsLed.Range("G" & curRow & ":I" & curRow).HorizontalAlignment = xlRight
            wsLed.Cells(curRow, 9).Font.Bold = True
            wsLed.Range("A" & curRow & ":I" & curRow).VerticalAlignment = xlCenter

            With wsLed.Range("A" & curRow & ":I" & curRow).Borders(xlEdgeBottom)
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
    wsLed.Range("A" & totRow & ":F" & totRow).Merge
    wsLed.Range("A" & totRow).Value = "TOTAL / PRESENT DUE:"
    wsLed.Range("A" & totRow).HorizontalAlignment = xlLeft

    If totRow > 12 Then
        wsLed.Cells(totRow, 7).Formula = "=SUM(G12:G" & (totRow - 1) & ")"
        wsLed.Cells(totRow, 8).Formula = "=SUM(H12:H" & (totRow - 1) & ")"
        wsLed.Cells(totRow, 9).Formula = "=G" & totRow & "-H" & totRow
    Else
        wsLed.Cells(totRow, 7).Value = 0
        wsLed.Cells(totRow, 8).Value = 0
        wsLed.Cells(totRow, 9).Value = 0
    End If
    wsLed.Range("G" & totRow & ":I" & totRow).NumberFormat = "#,##0.00"
    wsLed.Range("G" & totRow & ":I" & totRow).HorizontalAlignment = xlRight
    With wsLed.Range("A" & totRow & ":I" & totRow)
        .Font.Size = 10.5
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
    wsLed.Range("A" & sigRow & ":F" & sigRow).Merge
    wsLed.Range("A" & sigRow).Value = "Statement generated on " & Format(Date, "dd-mmm-yyyy") & " — Please verify and report any discrepancy within 15 days."
    wsLed.Range("A" & sigRow).Font.Size = 8
    wsLed.Range("A" & sigRow).Font.Italic = True
    wsLed.Range("A" & sigRow).Font.Color = RGB(75, 85, 99)
    wsLed.Range("G" & sigRow & ":I" & sigRow).Merge
    wsLed.Range("G" & sigRow).Value = "Authorized Signature"
    With wsLed.Range("G" & sigRow & ":I" & sigRow)
        .Font.Size = 9
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
    End With

    wsLed.Range("A11:I600").Locked = True
    wsLed.Range("A11:I600").FormulaHidden = True
    wsLed.Range("B7,H7,I7").Locked = False
    wsLed.Range("B7,H7,I7").FormulaHidden = False

    Dim printEndRow As Long
    printEndRow = IIf(sigRow < 45, 45, sigRow)
    With wsLed.PageSetup
        .PrintArea = "$A$3:$I$" & printEndRow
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
        .LeftMargin = Application.InchesToPoints(0.45)
        .RightMargin = Application.InchesToPoints(0.45)
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.45)
        .HeaderMargin = Application.InchesToPoints(0.2)
        .FooterMargin = Application.InchesToPoints(0.18)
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
    cid = Trim(CStr(wsLed.Range("B7").Value & ""))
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

    ' Read Running Year (B10) & Running Month (D10)
    Dim runYr As Long, runMo As Long
    runYr = CLng(Val(wsDue.Range("B10").Value))
    runMo = MonthNameToNum(CStr(wsDue.Range("D10").Value & ""))
    If runYr < 2000 Or runYr > 2100 Then
        runYr = Year(Date)
        wsDue.Range("B10").Value = runYr
    End If
    If runMo < 1 Or runMo > 12 Then
        runMo = Month(Date)
        wsDue.Range("D10").Value = Format(DateSerial(runYr, runMo, 1), "mmmm")
    End If
    Dim runStart As Date, runEnd As Date
    runStart = DateSerial(runYr, runMo, 1)
    runEnd = DateSerial(runYr, runMo + 1, 0)

    ' Reset table rows (12..600) across A:K
    Dim ed As Variant
    With wsDue.Range("A12:K600")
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
    lastReg = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    If lastReg >= 7 Then
        For r = 7 To lastReg
            If Trim(CStr(wsReg.Cells(r, "A").Value & "")) <> "" Then
                wsReg.Cells(r, "K").Calculate
                kId = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
                bAmt = Val(wsReg.Cells(r, "K").Value)
                If kId <> "" Then
                    If IsDate(wsReg.Cells(r, "B").Value) Then
                        bDt = CDate(wsReg.Cells(r, "B").Value)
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
    wsDue.Range("A8").Value = kpiDueCust
    wsDue.Range("C8").Value = kpiBF
    wsDue.Range("E8").Value = kpiRecIT
    wsDue.Range("G8").Value = kpiRunBill
    wsDue.Range("I8").Value = kpiDue

    ' Populate Rows starting at Row 12
    Dim curRow As Long
    curRow = 12
    If cnt = 0 Then
        wsDue.Rows(12).RowHeight = 22.0
        wsDue.Range("A12:K12").Merge
        wsDue.Range("A12").Value = "No matching customer records."
        wsDue.Range("A12").HorizontalAlignment = xlCenter
        curRow = 13
    Else
        For i = 1 To cnt
            wsDue.Rows(curRow).RowHeight = 19.5
            If i Mod 2 = 0 Then
                wsDue.Range("A" & curRow & ":K" & curRow).Interior.Color = RGB(248, 250, 252)
            Else
                wsDue.Range("A" & curRow & ":K" & curRow).Interior.Color = RGB(255, 255, 255)
            End If
            wsDue.Cells(curRow, 1).Value = i
            wsDue.Cells(curRow, 1).NumberFormat = "0"
            wsDue.Cells(curRow, 1).HorizontalAlignment = xlCenter

            wsDue.Cells(curRow, 2).NumberFormat = "0"
            wsDue.Cells(curRow, 2).Value = IIf(IsNumeric(cIDs(i)), CLng(Val(cIDs(i))), cIDs(i))
            wsDue.Cells(curRow, 2).HorizontalAlignment = xlCenter

            wsDue.Cells(curRow, 3).Value = cNames(i)
            wsDue.Cells(curRow, 3).Font.Color = RGB(3, 105, 161)
            wsDue.Cells(curRow, 3).Font.Underline = xlUnderlineStyleSingle
            wsDue.Cells(curRow, 3).Font.Bold = True
            wsDue.Cells(curRow, 3).HorizontalAlignment = xlLeft

            wsDue.Cells(curRow, 4).Value = cBF(i)
            wsDue.Cells(curRow, 5).Value = cRec(i)
            wsDue.Cells(curRow, 6).Value = cIT(i)
            wsDue.Cells(curRow, 7).Formula = "=D" & curRow & "-E" & curRow & "-F" & curRow
            wsDue.Cells(curRow, 8).Value = cRunBill(i)
            wsDue.Cells(curRow, 9).Formula = "=G" & curRow & "+H" & curRow
            wsDue.Range("D" & curRow & ":I" & curRow).NumberFormat = "#,##0.00"
            wsDue.Range("D" & curRow & ":I" & curRow).HorizontalAlignment = xlRight
            wsDue.Cells(curRow, 7).Font.Bold = True
            wsDue.Cells(curRow, 9).Font.Bold = True

            With wsDue.Cells(curRow, 10)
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

            With wsDue.Cells(curRow, 11)
                .Value = "Open Ledger >"
                .Font.Color = RGB(255, 85, 7)
                .Font.Bold = True
                .Font.Underline = xlUnderlineStyleSingle
                .HorizontalAlignment = xlCenter
            End With

            wsDue.Range("A" & curRow & ":K" & curRow).VerticalAlignment = xlCenter
            With wsDue.Range("A" & curRow & ":K" & curRow).Borders(xlEdgeBottom)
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
    wsDue.Range("A" & totRow & ":C" & totRow).Merge
    wsDue.Range("A" & totRow).Value = "TOTAL (" & cnt & " Customers):"
    wsDue.Range("A" & totRow).HorizontalAlignment = xlLeft
    If cnt > 0 Then
        wsDue.Cells(totRow, 4).Formula = "=SUM(D12:D" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 5).Formula = "=SUM(E12:E" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 6).Formula = "=SUM(F12:F" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 7).Formula = "=SUM(G12:G" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 8).Formula = "=SUM(H12:H" & (totRow - 1) & ")"
        wsDue.Cells(totRow, 9).Formula = "=SUM(I12:I" & (totRow - 1) & ")"
    Else
        wsDue.Range("D" & totRow & ":I" & totRow).Value = 0
    End If
    wsDue.Range("D" & totRow & ":I" & totRow).NumberFormat = "#,##0.00"
    wsDue.Range("D" & totRow & ":I" & totRow).HorizontalAlignment = xlRight
    With wsDue.Range("A" & totRow & ":K" & totRow)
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

    wsDue.Range("A12:K600").Locked = True
    wsDue.Range("A12:K600").FormulaHidden = True

    With wsDue.PageSetup
        .PrintArea = "$A$3:$J$" & totRow
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$3:$11"
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.35)
        .RightMargin = Application.InchesToPoints(0.35)
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.45)
        .FooterMargin = Application.InchesToPoints(0.18)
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
'''

LEDGER_EVENTS_VBA = r'''Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, Me.Range("B7,H7,I7")) Is Nothing Then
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
    If Not Intersect(Target, Me.Range("H7,I7")) Is Nothing Then
        Cancel = True
        modAutoBill.PickDateForCell Target
        Application.EnableEvents = False
        modAccounting.GenerateCustomerLedger
        Application.EnableEvents = True
        Exit Sub
    End If
    If Target.Row >= 12 And Not Intersect(Target, Me.Range("B12:B600")) Is Nothing Then
        Dim rowType As String, refNo As String
        rowType = Trim(CStr(Me.Cells(Target.Row, 3).Value & ""))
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
    If Not Intersect(Target, Me.Range("B10,D10")) Is Nothing Then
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
    If Target.Row >= 12 And (Target.Column = 3 Or Target.Column = 11) Then
        Dim cidVal As Variant
        cidVal = Me.Cells(Target.Row, 2).Value
        If Trim(CStr(cidVal & "")) <> "" Then
            If Target.Column = 3 Or StrComp(Trim(CStr(Target.Value & "")), "Open Ledger >", vbTextCompare) = 0 Then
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
    If Target.Row >= 10 And (Target.Column = 2 Or Target.Column = 3 Or Target.Column = 11) Then
        Dim cidVal As Variant
        cidVal = Me.Cells(Target.Row, 2).Value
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
    lastReg = wsReg.Cells(wsReg.Rows.Count, "A").End(xlUp).Row
    If lastReg >= 7 Then
        For r = 7 To lastReg
            If Trim(CStr(wsReg.Cells(r, "A").Value & "")) <> "" Then
                kId = Trim(CStr(wsReg.Cells(r, "D").Value & ""))
                If kId <> "" Then
                    dictBill(kId) = Val(dictBill(kId)) + Val(wsReg.Cells(r, "K").Value)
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
    If Target.Row >= 7 And Target.Column = 2 Then
        If Not modSecurity.HasPermission("Can_Payments") Then
            Cancel = True
            Exit Sub
        End If
        Cancel = True
        If Trim(CStr(Me.Cells(Target.Row, 1).Value & "")) <> "" Then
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
... [truncated for diff preview]