---
name: 급여 업무 도구
description: Local Korean payroll review desktop tool
colors:
  canvas: "#f4f6f8"
  text: "#182b36"
  muted: "#536874"
  table: "#ffffff"
typography:
  title:
    fontFamily: "맑은 고딕"
    fontSize: "20pt"
    fontWeight: 700
  heading:
    fontFamily: "맑은 고딕"
    fontSize: "13pt"
    fontWeight: 700
  body:
    fontFamily: "맑은 고딕"
    fontSize: "10pt"
    fontWeight: 400
  table-heading:
    fontFamily: "맑은 고딕"
    fontSize: "9pt"
    fontWeight: 700
spacing:
  row: "4px"
  control-gap: "8px"
  tab-panel: "18px"
  dialog: "20px"
components:
  button:
    padding: "7px 12px"
  tab:
    padding: "10px 20px"
  table-row:
    backgroundColor: "{colors.table}"
    height: "29px"
---

# Design System: 급여 업무 도구

## Overview

A practical, Korean-language desktop workspace for registering payroll sources, reviewing records, calculating pay, and preparing payslips. The current interface is restrained and information-dense: text and tables carry the work, with no illustrative or decorative assets. This document describes the implementation in `piefsalary/app.py` and synthetic captures; it is not a proposed redesign.

## Colors

The cool, pale canvas supports dark blue-gray text and quieter blue-gray instructions and status. Table bodies are white. Borders, tab fills, selected states, and widget details come from the Tk `clam` theme rather than explicit application color tokens; their rendering can vary by platform and theme.

## Typography

The app requests 맑은 고딕 (Malgun Gothic) on Windows and `noto sans cjk jp` elsewhere. Tk font sizes are points, not CSS pixels. A bold 20pt app title leads, followed by 13pt section headings, 10pt body and controls, and bold 9pt table headings. Muted body text explains context and status. Font availability, scaling, and rendering depend on the host.

## Layout

The initial window is 1180 × 760 with a 900 × 620 minimum. A 24px horizontal / 20px vertical outer inset contains the title, subtitle, six horizontal tabs, expanding work area, and bottom status line. Each tab has an 18px inset. Section headings and explanatory text precede full-width tables or form rows; actions sit near the relevant content, often along the bottom. The source-registration tab uses a vertically scrolling canvas, with source labels and status at left and file buttons at right. Other tables have vertical scrollbars and stretch to available space. There are no responsive breakpoints; fixed-width columns and long Korean text may become cramped at smaller windows or larger text scaling.

## Elevation & Depth

The application defines no shadows. Flat canvas and white table surfaces, thin theme-provided borders, and native widget relief distinguish areas and controls.

## Shapes

Controls are rectangular with small or theme-defined edge treatments. Separators and table heading borders organize content. The application does not define a corner-radius scale.

## Components

- **Navigation:** A `ttk.Notebook` presents 자료 등록, 시간외 검토, 보험 대조, 직원 설정, 급여 계산, and 명세서 수신자. The selected tab visually joins its panel; state styling is provided by `clam`.
- **Buttons:** Text-only `ttk.Button` controls use 12px horizontal and 7px vertical padding. Actions share the same basic visual treatment; placement and Korean labels convey purpose. Hover, pressed, focus, and disabled appearance are theme-defined.
- **Tables:** White `ttk.Treeview` bodies use 29px rows and bold headings. Columns show payroll or review values; selection and double-click support relevant editing. Scrollbars are vertical. Empty tables remain blank rather than displaying a dedicated empty-state panel.
- **Fields and choices:** Standard `ttk.Entry`, readonly combobox, radio button, and checkbutton controls support dates, settings, and review. Labels identify fields; masked entries protect passwords and birth dates. Validation is communicated with native message dialogs.
- **Dialogs and feedback:** Transient, grabbed `Toplevel` forms generally use 20px padding; file pickers and message boxes use platform dialogs. The persistent muted status line reports progress and warnings. Source rows show registered filenames and counts or 등록되지 않음; review and calculation tables express state in text. The app invalidates calculation results when data changes.

## Do's and Don'ts

- **Do** keep task labels, instructions, and review states explicit in Korean.
- **Do** preserve the compact hierarchy, table-first workflow, and text-based status cues.
- **Do** account for host font metrics, theme behavior, window resizing, and scroll access when extending a screen.
- **Don't** assume custom accent colors, animations, shadows, or responsive breakpoints exist in the current implementation.
