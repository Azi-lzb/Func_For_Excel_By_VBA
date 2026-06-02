# Enterprise Size UDFs Implementation Plan

> **For Claude:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** Add six configuration-driven Excel 2010 UDFs for prefix mapping, threshold parsing, label normalization, and enterprise-size classification.

**Architecture:** Add one standard module named `modPyEnterprise`. Keep industry names and thresholds in worksheet ranges so every data row can use the same formula.

**Tech Stack:** VBA, VBScript.RegExp late binding, PowerShell Excel COM automation, Python UTF-8 to GBK encoding bridge.

---

### Task 1: Add failing Excel COM regression cases

Extend `tests/Verify-Xlam.ps1` with the six public functions and verify the current add-in returns `#NAME?`.

### Task 2: Implement the module and encoding bridge

Create `VBA_Export/Modules/modPyEnterprise_utf8.txt`, connect it to conversion, build, encoding verification, and source-rule checks.

### Task 3: Extend menu and guide workbook

Add an `Enterprise` menu group, callbacks, catalog rows, and an `企业规模示例` worksheet with editable configuration tables.

### Task 4: Rebuild and verify

Run conversion, source checks, XLAM build, guide build, XLAM COM regression, and guide COM regression sequentially.
