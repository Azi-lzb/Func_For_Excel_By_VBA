# Minimal Utility UDFs Implementation Plan

> **For Claude:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** Add six Excel 2010-compatible utility UDFs and expose them through the existing add-in, help menu, and guide workbook.

**Architecture:** Add one standard module named `modPyUtility`. Keep each UDF single-purpose and parameterized, then extend the existing UTF-8 to GBK bridge and Excel COM regression workflow.

**Tech Stack:** VBA, VBScript.RegExp late binding, Scripting.Dictionary late binding, PowerShell Excel COM automation, Python encoding bridge.

---

### Task 1: Add failing Excel COM regression cases

**Files:**
- Modify: `tests/Verify-Xlam.ps1`

Add formulas and assertions for the six new public functions and their error cases. Run the existing XLAM regression and confirm failure because the functions do not exist yet.

### Task 2: Implement the VBA module and bridge

**Files:**
- Create: `VBA_Export/Modules/modPyUtility_utf8.txt`
- Generate: `VBA_Export/Modules/modPyUtility.bas`
- Modify: `scripts/convert.py`
- Modify: `tests/Verify-EncodingBridge.ps1`
- Modify: `tests/Verify-VbaSourceRules.ps1`
- Modify: `scripts/Build-Xlam.ps1`

Implement minimal block-structured VBA. Generate GBK + CRLF output and run source-level checks.

### Task 3: Extend help and documentation

**Files:**
- Modify: `VBA_Export/Documents/ThisWorkbook_utf8.txt`
- Modify: `VBA_Export/Modules/modPyHelp_utf8.txt`
- Modify: `scripts/Build-GuideWorkbook.ps1`
- Modify: `tests/Verify-GuideWorkbook.ps1`
- Modify: `README.md`

Add the `Utility` menu category, help callbacks, guide formulas, and README signatures.

### Task 4: Rebuild and verify

Run encoding conversion, source checks, XLAM build, guide build, XLAM regression, and guide regression sequentially. Do not treat a later passing command as evidence if an earlier build command failed.
