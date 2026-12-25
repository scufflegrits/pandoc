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
- [Recovery](#recovery-appendix-titlea)
- [Recovery checklist](#recovery-checklist-appendixa)

**List of Tables**

- [Preparation steps](#before-you-begin)
- [Hardware requirements](#site-selection)
- [Package installation steps](#select-the-package)
- [Relay configuration steps](#configure-the-relay)
- [Verification steps](#verification)
- [Service checks](#verification)
- [Recovery steps](#recovery-checklist-appendixa)

**List of Figures**

- [Installation options](#select-the-package)
- [Site A configuration](#configure-the-relay)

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

# Recovery {appendix-title=A}

# Recovery checklist {appendix=A}

Table: Recovery steps

| Step | Procedure |
| --- | --- |
| 1 | Close the relay application. |
| 2 | Restore the configuration saved before installation. |
| 3 | Reopen the application and verify the previous release. |
| 4 | Record the failed check and notify the instructor. |
