<!-- toc:start -->

- [System Overview](#system-overview)
  - [Purpose](#purpose)
  - [Scope](#scope)
- [Equipment](#equipment)
  - [Parts and Tools](#parts-and-tools)
  - [Layout](#layout)
- [Procedures](#procedures)
  - [Preparation](#preparation)
  - [Operation](#operation)
  - [Schedule](#schedule)
- [Supplementary Information](#supplementary-information)
  - [Referenced Documents](#referenced-documents)
  - [Definitions](#definitions)
  - [Abbreviations](#abbreviations)
  - [Revision Record](#revision-record)
- [Test Data](#test-data-appendix-titlea)
- [Measured Results](#measured-results-appendixa)
  - [Raw Readings](#raw-readings)
- [Calibration Records](#calibration-records-appendixa)
- [Site Information](#site-information-appendix-titleb)
- [Site Layout](#site-layout-appendixb)
  - [Access Routes](#access-routes)
- [Site Contacts](#site-contacts-appendixb)

<!-- toc:end -->

# System Overview

This sample describes an invented water pump. It exercises the Markdown format
and contains no real data.

## Purpose

The pump moves water from a **storage tank** to a *test basin*. Run `pump-check`
before each use. More background is at [Example](https://example.com/).

## Scope

This chapter has no tables or figures, so the first caption in the next chapter
must still end in 1.

Table\: at the start of a sentence is ordinary text when the colon is escaped.

# Equipment

## Parts and Tools

The parts are listed in [Table](#tbl-parts). The tools are listed separately.

Table: Parts list {#tbl-parts}

| Part | Quantity | Notes |
| ---- | -------- | ----- |
| Pump | 1 | Primary unit |
| Hose | 2 | One spare |
| Clamp | 4 | Tighten by hand.<br>Check again after one hour. |
| Filter | 1 | - Rinse weekly<br>- Replace monthly |

Table: Tool list

| Tool | Size |
| ---- | ---- |
| Wrench | 10 mm |
| Screwdriver | Medium |

## Layout

[Figure](#fig-layout) shows how the parts fit together.

![Block diagram of the tank, pump, and basin](media/layout.png)

Figure: Equipment layout {#fig-layout}

Table: [caption needed]

| Connection | Type |
| ---------- | ---- |
| Inlet | Threaded |
| Outlet | Push-fit |

# Procedures

## Preparation

Collect these items:

- Water supply
  - Clean water only
  - At least 20 liters
- Power supply

Then complete these steps:

1. Connect the inlet hose.
2. Connect the outlet hose.
3. Check every clamp.

## Operation

This list must start again at 1:

1. Open the valve.
2. Start the pump.

<!-- review: 2 merged cells were split; check repeated values -->

Table: Operating limits {#tbl-limits}

| Mode | Measure | Limit |
| ---- | ------- | ----- |
| Normal | Pressure | 200 kPa |
| Normal | Flow | 5 L/min |
| Reduced | Pressure | 100 kPa |
| Reduced | Flow | 2 L/min |

<!-- marking-rows: SAMPLE MARKING -->

Table: Handling limits

| Item | Limit |
| ---- | ----- |
| Lift height | 1 m |
| Carry distance | 10 m |

![Arrow showing the direction of flow](media/flow.png)

Figure: [caption needed]

## Schedule

<!-- section:start orientation=landscape -->

Table: Weekly schedule

| Task | Mon | Tue | Wed | Thu | Fri | Sat | Sun |
| ---- | --- | --- | --- | --- | --- | --- | --- |
| Inspect | Yes | No | Yes | No | Yes | No | No |
| Clean | No | No | No | No | Yes | No | No |

<!-- section:end -->

Keep the pump within the limits in [Table](#tbl-limits). Follow the steps in
[Section](#operation) and compare the results with
[Section](#raw-readings).

# Supplementary Information

## Referenced Documents

<!-- no caption -->

| Referenced in | Document | Title |
| ------------- | -------- | ----- |
| [Section](#layout) | DOC-001 | Invented Pump Guide |
| [Section](#measured-results-appendixa) | DOC-002 | Invented Test Guide |

## Definitions

Not Applicable

## Abbreviations

<!-- no caption -->

| | |
| --- | --- |
| kPa | Kilopascal |
| L/min | Liters per minute |

## Revision Record

<!-- no caption -->

| Revision | Release date | Authorization | Changes made |
| -------- | ------------ | ------------- | ------------ |
| 000 | 2026-01-05 | Not applicable | First release |
| 001 | 2026-02-10 | Change 12 | Added the weekly schedule |

# Test Data {appendix-title=A}

# Measured Results {appendix=A}

The results are in [Table](#tbl-results), compared with the parts in
[Table](#tbl-parts).

Table: Test results {#tbl-results}

| Run | Flow |
| --- | ---- |
| 1 | 4.9 L/min |
| 2 | 5.0 L/min |

## Raw Readings

Table: Raw readings

| Time | Pressure |
| ---- | -------- |
| 0 min | 0 kPa |
| 5 min | 198 kPa |

![Line showing pressure rising](media/flow.png)

Figure: Pressure over time

<!-- page-break -->

# Calibration Records {appendix=A}

Table: Calibration dates {#tbl-calibration}

| Gauge | Date |
| ----- | ---- |
| Pressure | 2026-01-15 |
| Flow | 2026-01-16 |

![Calibration setup](media/layout.png)

Figure: Calibration setup

# Site Information {appendix-title=B}

# Site Layout {appendix=B}

![Plan of the test site](media/layout.png)

Figure: Site plan {#fig-site}

## Access Routes

Use the route shown in [Figure](#fig-site).

# Site Contacts {appendix=B}

Table: Contact roles

| Role | Location |
| ---- | -------- |
| Operator | Control room |
| Supervisor | Office |
