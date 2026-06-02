# Modern Compatibility UDFs Implementation Plan

> **For Claude:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** Add fourteen Excel 2010-compatible UDFs that cover common modern Excel text, lookup, conditional aggregation, unique, filter, sort, and nth-match workflows.

**Architecture:** Add a dedicated `modPyModernCompat` standard module. Keep dynamic-array replacements explicit through join, item, and count return shapes.

**Tech Stack:** VBA, VBScript.RegExp late binding, Scripting.Dictionary late binding, PowerShell Excel COM automation, Python UTF-8 to GBK encoding bridge.

---

### Task 1: Add failing Excel COM regression cases

Extend `tests/Verify-Xlam.ps1` with formulas and assertions for all fourteen APIs. Verify the current add-in fails because `modPyModernCompat` is absent.

### Task 2: Implement module and encoding bridge

Create `VBA_Export/Modules/modPyModernCompat_utf8.txt`. Connect conversion, encoding verification, source inventory, and XLAM build scripts.

### Task 3: Extend menu and guide workbook

Add a `Modern` help group, bridge callbacks, catalog rows, and a `现代函数示例` worksheet.

### Task 4: Rebuild and verify

Run conversion, static checks, XLAM build, guide build, XLAM COM regression, and guide COM regression sequentially.
