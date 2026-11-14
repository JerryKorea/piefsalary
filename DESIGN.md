---
name: 급여 업무 도구
description: Local Korean payroll review desktop tool
colors:
  canvas: "#f3f6f8"
  text: "#172c35"
  muted: "#526873"
  accent: "#14685b"
  table: "#ffffff"
typography:
  title:
    fontFamily: "Noto Sans KR"
    fontSize: "20pt"
    fontWeight: 700
  heading:
    fontFamily: "Noto Sans KR"
    fontSize: "13pt"
    fontWeight: 700
  body:
    fontFamily: "Noto Sans KR"
    fontSize: "10pt"
    fontWeight: 400
  table-heading:
    fontFamily: "Noto Sans KR"
    fontSize: "9pt"
    fontWeight: 700
spacing:
  row: "5px"
  control-gap: "8px"
  tab-panel: "18px"
  dialog: "20px"
components:
  button:
    padding: "8px 12px"
  tab:
    padding: "11px 16px"
  table-row:
    backgroundColor: "{colors.table}"
    height: "34px"
---

# Design System: 급여 업무 도구

## Overview

A practical, Korean-language desktop workspace for registering payroll sources, reviewing records, calculating pay, and preparing payslips. The interface keeps the table-first workflow and uses a quiet, modern palette to make the current task, primary action, and review state easy to find. It describes the implemented Tk interface in `piefsalary/app.py`.

## Colors

The cool canvas surrounds white work surfaces. Dark blue-gray text carries the data, muted text supports instructions, and a deep green accent marks the selected tab, current period, and primary calculation action. Selected rows use a pale green fill; border and field colors are explicitly styled on the Tk `clam` theme.

## Typography

The app uses Noto Sans KR for interface text. The font is bundled and loaded privately on Windows without a system installation; non-Windows hosts must provide the family. Tk font sizes are points, not CSS pixels. A bold 20pt app title leads, followed by 13pt section headings, 10pt body and controls, and bold 9pt table headings. The PDF export has its own font handling.

## Layout

The initial window is 1180 × 760 with a 900 × 620 minimum. A 24px horizontal / 18px vertical outer inset contains the title, current payroll month, six horizontal tabs, expanding work area, and bottom status line. Each tab has an 18px inset. Section headings and explanatory text precede full-width tables or form rows; actions sit near the relevant content. The source-registration tab scrolls vertically. Tables have vertical scrollbars and stretch to available space. Tk controls use fixed minimum sizes rather than web breakpoints.

## Elevation & Depth

The application defines no shadows. Flat canvas and white work surfaces, thin borders, and native widget relief distinguish areas and controls.

## Shapes

Controls are rectangular with small or theme-defined edge treatments. Separators and table heading borders organize content. The application does not define a corner-radius scale.

## Components

- **Navigation:** A `ttk.Notebook` presents the six existing task tabs. The selected tab joins the white panel and uses the green accent; inactive tabs sit on a cool neutral background.
- **Buttons:** Text-only `ttk.Button` controls use 12px horizontal and 8px vertical padding, with defined active, pressed, disabled, and focus states. The calculation action uses the primary green variant.
- **Tables:** White `ttk.Treeview` bodies use 34px rows, pale headings, and a pale green selection. Columns show payroll or review values; selection and double-click support relevant editing. Empty tables remain blank.
- **Fields and choices:** Standard `ttk.Entry`, readonly combobox, radio button, and checkbutton controls support dates, settings, and review. Labels identify fields; masked entries protect passwords and birth dates. Validation is communicated with native message dialogs.
- **Dialogs and feedback:** Transient, grabbed `Toplevel` forms generally use 20px padding; file pickers and message boxes use platform dialogs. The persistent muted status line reports progress and warnings. Source rows show registered filenames and counts or 등록되지 않음; review and calculation tables express state in text. The app invalidates calculation results when data changes.

## Do's and Don'ts

- **Do** keep task labels, instructions, and review states explicit in Korean.
- **Do** preserve the compact hierarchy, table-first workflow, and text-based status cues. Use green for current selection and the primary task action.
- **Do** account for host font metrics, theme behavior, window resizing, and scroll access when extending a screen.
- **Don't** rely on color alone to communicate payroll or review state. Do not assume animations, shadows, or responsive breakpoints exist.
