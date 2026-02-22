# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

**AuditorRecip_SF** is a Visual Basic 6 (VB6) desktop application for auditing and inspecting unfired pressure vessels ("Recipientes a Presión Sin Fuego") in Argentina. It produces inspection reports, calculation memories, test records, and calibration certificates, all stored in a Microsoft Access database and exported to Word documents.

## Building and Running

- Open **`AuditorRecip_SF.vbp`** (main project) or **`GrupRP.vbg`** (project group) in the Visual Basic 6 IDE.
- Compile via **File → Make AuditorRecip_SF.exe**.
- The compiled executable is `AuditorRecip_SF.exe`.
- The **`Bridas.vbp`** sub-project handles flange calculations and compiles independently.

There is no command-line build system; all compilation and debugging is done through the VB6 IDE.

## Project Structure

The repository contains two VB6 projects grouped in `GrupRP.vbg`:

- **`AuditorRecip_SF.vbp`** — Main auditing application (pressure vessels)
- **`Bridas.vbp`** — Standalone flange (brida) calculation module (source files in `Bridas/`)
- A third project `Empresas Contactos/Usuario.vbp` is referenced by the group but lives in a sibling directory

## Architecture

### Entry Point and Global State

`modMain.bas` is the entry point (`Sub Main`). It defines application-wide globals used throughout all forms and classes:

- `db As Database` — Global DAO database connection (opened once at startup)
- `strPath` / `strData` — File system path and filename of the main Access database (`AuditorRecip_SF.mdb`)
- `strPathEmp` / `strDataEmp` — Path and filename of the companies/contacts database (`GestionComercial.mdb`)

These globals must be set correctly in `modMain.bas` for the application to run. The paths currently point to a specific Windows user's directory and need to be updated per deployment.

### Data Layer

All persistence uses **Microsoft DAO 3.6** (`dao360.dll`) against two Access `.mdb` files. There is no ORM — SQL strings are constructed directly in class methods. Each business class opens a reference to the global `db` object.

Most entities are keyed by three fields: `Usuario` (logged-in user), `Modelo` (equipment model ID), and `ID` (record ID).

### Class Structure

Business logic is encapsulated in VB6 classes (`cls*`). Each class corresponds to a domain entity and exposes data as `Property Get/Let` pairs plus methods to load from and save to the database.

Key classes:

| Class | Domain entity |
|---|---|
| `clsAparato` | Pressure vessel (main equipment record) |
| `clsModelo` | Equipment model/template |
| `clsEnvol` | Cylindrical shell (envolvente) — thickness & weight calculations |
| `clsElipt` | Elliptic head calculations |
| `clsConic` | Conical head calculations |
| `clsEsfer` | Spherical head calculations |
| `clsToris` | Torispherical head calculations |
| `clsTapa` | Flat plate/cover calculations |
| `clsBrida` | Flange calculations (ASME) |
| `clsJunta` | Gasket data |
| `clsBulon` | Bolt data |
| `clsValSeg` | Safety valve (sizing & calibration data) |
| `clsInspec` | Inspection record |
| `clsMedEsp` | Thickness measurement (ultrasonic) |
| `clsMedDur` | Hardness measurement |
| `clsActVer` | Verification certificate |
| `clsMemCalc` | Calculation memory/report |
| `clsPruebaH` | Hydrostatic test record |
| `clsPruebaN` | Pneumatic test record |
| `clsAcero` | Steel material properties |
| `clsEmpresa` | Company/client data |
| `clsUsuario` | User account |
| `clsArancel` | Fee schedule |
| `clsHonor` | Professional fee record |
| `clsRadSol` / `clsUltSol` | Weld radiography / ultrasonic weld inspection |

### Forms

Forms (`frm*.frm`) contain all UI logic and directly instantiate classes to read/write data. Report generation forms (`frmImpMC`, `frmImpDesVS`, `frmImpActaVer`, `frmActaME`, `frmActaMD`, `frmActaPH`, `frmActaPN`) use Word Automation (`Microsoft Word 9.0 Object Library`) to populate and print Word document templates from the `Reportes/` directory.

`frmInicio` is the main window shown after startup; it provides navigation to all other modules via a toolbar.

### Reportes Directory

`Reportes/` contains subdirectories with Word document templates for each report type (inspection records, calculation memories, calibration certificates, hydrostatic/pneumatic test records, etc.). These are filled programmatically via Word Automation.

### Bridas Sub-project

The `Bridas/` directory mirrors the main project structure but is focused exclusively on ASME flange calculations. It uses its own `modMain1.bas` entry point and a separate Access database. Classes are suffixed with `1` (e.g., `clsBrida1`, `clsAcero1`) to avoid naming conflicts with the main project.

## External Dependencies (OCX/DLL)

Required on the target Windows machine:
- `dao360.dll` — Microsoft DAO 3.6 (Access database engine)
- `MSCOMCTL.OCX` — Microsoft Common Controls (ListView, TreeView, Toolbar, etc.)
- `mscomct2.ocx` — Microsoft Common Controls 2 (DatePicker, etc.)
- `MSWORD.OLB` — Microsoft Word type library (for report generation via Word Automation)
