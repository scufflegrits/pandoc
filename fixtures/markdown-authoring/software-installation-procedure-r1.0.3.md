---
format_version: 1
mode: create
template: "installation-guide"
title: "Northstar Relay Installation Procedure"
document_number: "SIP-0001"
cage_code: "00123"
revision: "A"
revision_date: "2026-12-24"
status: "Draft"
language: "en-US"
marking: "SAMPLE"
header_marking: "SAMPLE"
footer_marking: "PUBLIC"
corporate_logo: "images/company-logo.png"
revision_history: "revision-history.md"
generate:
  table_of_contents: true
  list_of_tables: true
  list_of_figures: true
---

<!-- toc:start -->

**Contents**

- [Preparation](#preparation)
  - [Before you begin](#before-you-begin)
    - [Site selection](#site-selection)
- [Installation](#installation)
  - [Select the package](#select-the-package)
  - [Configure the relay](#configure-the-relay)
- [Verification](#verification)
  - [Extended sensor check](#extended-sensor-check)
- [Recovery](#recovery-appendix-titlea)
- [Recovery checklist](#recovery-checklist-appendixa)
- [Recovery results](#recovery-results-appendixa)

**List of Tables**

- [Preparation steps](#before-you-begin)
- [Hardware requirements](#site-selection)
- [Package installation steps](#select-the-package)
- [Relay configuration steps](#configure-the-relay)
- [Verification steps](#verification)
- [Service checks](#verification)
- [Extended sensor check steps](#extended-sensor-check)
- [Recovery steps](#recovery-checklist-appendixa)
- [Recovery records](#recovery-results-appendixa)

**List of Figures**

- [Installation options](#select-the-package)
- [Site A configuration](#configure-the-relay)
- [Sensor check in progress](#extended-sensor-check)
- [Restored configuration](#recovery-results-appendixa)

<!-- toc:end -->

# Preparation

Use this procedure to install Northstar Relay on a training workstation.
The relay collects simulated sensor readings and stores them locally.
The software, sites and screen images are fictional.

<!-- The training team owns the sample site codes. -->

## Before you begin

<mark>Confirm the maintenance window.</mark> Allow 30 minutes for installation
and verification. Keep the [training help page](https://example.com/relay)
available during the exercise.

Have these items ready.

- The training worksheet
- The installation package for your site
- A USB cable for the sensor

⚠️ **Warning** Save a copy of the current configuration before replacing it.

Table: Preparation steps

| Step | Procedure |
| --- | --- |
| 1 | Record the current release and the workstation name. |
| 2 | Collect the installation package.<br>- Use the **approved** package for your site.<br>- Retain the *previous* package until verification is complete. |
| 3 | Compare the workstation with the requirements in [Table](#tbl-hardware): Hardware requirements. |

### Site selection

Choose the profile that matches the installed hardware. A workstation with
a CO<sub>2</sub> sensor needs one additional USB port. Reserve 1 m<sup>2</sup>
of bench space for the training rig.

If more than one profile matches the workstation, use the first one
that applies.

1. The profile named on the training worksheet
2. The profile that matches the sensor interface
3. The profile with the lowest memory requirement

<!-- landscape:start -->

Table: Hardware requirements {#tbl-hardware}

| Site | Processor | Memory | Free storage | Network | Sensor interface |
| --- | --- | --- | --- | --- | --- |
| A | 4 cores | 8 GB | 20 GB | 1 Gb/s | USB |
| B | 8 cores | 16 GB | 40 GB | 1 Gb/s | Serial |
| C | 8 cores | 32 GB | 80 GB | 10 Gb/s | Ethernet |

<!-- landscape:end -->

# Installation

## Select the package

🟠 **Caution** Choose ***Local installation*** only on the training workstation.

Table: Package installation steps

| Step | Procedure |
| --- | --- |
| 1 | Open the training package. |
| 2 | Choose **Local installation** as shown in [Figure](#fig-install): Installation options. |
| 3 | Leave the destination set to `C:\Training\Relay`. |
| 4 | Use <u>Next</u> to continue. |

![Northstar setup with Local installation selected](images/installation-screen.png)

Figure: Installation options {#fig-install}

The old ~~Express~~ option has been retired.

## Configure the relay

📝 **Note** The sample site code is A. The assigned code appears on the training worksheet.

Table: Relay configuration steps

| Step | Procedure |
| --- | --- |
| 1 | Select Site A for this exercise. |
| 2 | Match the settings in [Figure](#fig-config): Site A configuration. |
| 3 | <span style="color:#FF0000">Replace the temporary site code.</span> |
| 4 | Choose **Save**. |
| 5 | After setup closes, run the command below to confirm the installed version before continuing to [Section](#verification): Verification. |

💻 **Command**

```powershell
Get-Content -LiteralPath 'C:\Training\Relay\version.txt'
```


![Site A selected with USB input and local storage](images/configuration-screen.png)

Figure: Site A configuration {#fig-config}

<!-- page-break -->

# Verification

Table: Verification steps

| Step | Procedure |
| --- | --- |
| 1 | Compare the status panel with [Table](#tbl-checks): Service checks. |
| 2 | Record the results on the training worksheet. |
| 3 | If a check still fails, follow Appendix A. Otherwise, record the completion time and return the workstation to the instructor. |

Table: Service checks {#tbl-checks}

| Check | Expected result | If the check fails |
| --- | --- | --- |
| Release | 2.4.0 | Confirm the package version. |
| Sensor | Connected | Check the site profile and cable. |
| Data store | Local | Restore the saved configuration. |

💡 **Tip** Refresh the status panel after reconnecting a sensor.

## Extended sensor check

Complete this check only when the instructor asks for it. Allow
20 minutes.[^duration]

[^duration]: This time excludes replacing a faulty sensor.

Table: Extended sensor check steps

| Step | Procedure |
| --- | --- |
| 1 | Open the relay application and choose **Sensors**. |
| 2 | Confirm that the sensor status reads **Connected**. |
| 3 | Record the sensor serial number on the training worksheet. |
| 4 | Place the sensor on the bench, away from vents and direct sunlight. |
| 5 | Wait two minutes for the reading to settle. |
| 6 | Choose **Start check**. |
| 7 | Compare the screen with [Figure](#fig-sensor): Sensor check in progress. |
| 8 | Record the first reading. |
| 9 | Cover the sensor with the training hood. |
| 10 | Wait one minute, then record the second reading. |
| 11 | Remove the training hood. |
| 12 | Wait one minute, then record the third reading. |
| 13 | Compare the three readings.<br>- The second reading should be lower than the first.<br>- The third reading should be within 2 units of the first. |
| 14 | Disconnect the sensor cable. |
| 15 | Confirm that the status changes to **Disconnected** within 10 seconds. |
| 16 | Reconnect the cable and wait for the status to return to **Connected**. |
| 17 | Choose **Stop check**. |
| 18 | Save the results as `sensor-check.csv`. |
| 19 | Record the file name and the completion time on the training worksheet. |
| 20 | Close the relay application. |

![Sensor check running with a connected sensor and a reading of 42 units](images/sensor-screen.png)

Figure: Sensor check in progress {#fig-sensor}

# Recovery {appendix-title=A}

# Recovery checklist {appendix=A}

Table: Recovery steps

| Step | Procedure |
| --- | --- |
| 1 | Close the relay application. |
| 2 | Restore the configuration saved before installation. |
| 3 | Reopen the application and verify the previous release. |
| 4 | Record the failed check and notify the instructor. |

# Recovery results {appendix=A}

After recovery, the relay shows the restored settings as in
[Figure](#fig-restore): Restored configuration. Keep the items in
[Table](#tbl-records): Recovery records with the training worksheet.

![Restored release 2.3.0 with the Site A profile and local storage](images/restore-screen.png)

Figure: Restored configuration {#fig-restore}

Table: Recovery records {#tbl-records}

| Record | Where to find it |
| --- | --- |
| Failed check | Training worksheet |
| Restored release | Restore configuration screen |
| Recovery time | Training worksheet |
