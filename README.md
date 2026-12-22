# BMS Automation Toolkit

**Excel-to-Ignition tag generation for a simulated data center**

Engineering point schedules often contain many repeated entries. Manually creating the corresponding SCADA tags can introduce inconsistent names, incorrect data types, and duplicate paths. This small Python tool demonstrates how to convert a structured Excel point schedule into a deterministic, reviewable tag configuration.

This is a standalone portfolio example, not a customer or employer project. All equipment, values and descriptions are synthetic.

## What it does

- Reads an XLSX workbook with a `Points` worksheet.
- Validates equipment and point names, data types, values, formulas and duplicate paths.
- Groups tags by equipment under an isolated demonstration folder.
- Produces Ignition 8.1-style **memory tag** JSON and a CSV point inventory for engineering review.
- Rejects invalid schedules before writing output and protects existing outputs unless explicitly overwritten.

```mermaid
flowchart LR
    A[Excel point schedule] --> B[Python validation]
    B -->|valid| C[Equipment folders and tags]
    C --> D[Ignition JSON]
    C --> E[CSV point inventory]
    B -->|invalid| F[Row-level errors]
```

## Quick start

Requirements: Python 3.10+ and openpyxl.

```bash
python -m venv .venv
# Windows PowerShell:
# .venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

python -m pip install -r requirements.txt
python generate_tags.py examples/point_schedule.xlsx --out output
```

Expected result for the bundled synthetic schedule:

```text
Generated 9 memory tags across 3 equipment folders.
Output: output/ignition_tags.json and output/point_inventory.csv
```

The bundled example includes UPS, PDU, and CRAC points. To customize it, copy the workbook, preserve the column headers, and enter new literal values.

## Input schema

The `Points` sheet must contain exactly these columns, in this order:

| Column | Example | Rule |
| --- | --- | --- |
| equipment | UPS_01 | Letters, underscores, and digits; starts with a letter |
| point | OutputVoltage | Same naming rule; unique within equipment |
| data_type | float | bool, int, float, or str |
| initial_value | 480.0 | Must match the selected data type |
| unit | V | Optional text |
| description | Simulated output voltage | Optional text |

Duplicate paths are detected case-insensitively; inconsistent equipment-name casing is also rejected. Floats must be finite, and integers must fit the signed 32-bit range. Formula cells are rejected rather than silently using stale cached values.

## Example output

```text
Demo_BMS/
  CRAC_01/
    FanRunning         Boolean   true
    OperatingMode      String    Cooling
    SupplyTemperature  Float8    22.5
  PDU_01/
    ActivePower        Float8    95.2
    BreakerClosed      Boolean   true
  UPS_01/
    BatteryRuntime     Int4      35
    LoadPercent        Float8    42.5
    OnBattery          Boolean   false
    OutputVoltage      Float8    480.0
```

See [generated JSON](examples/generated/ignition_tags.json) and [CSV inventory](examples/generated/point_inventory.csv) for the actual artifacts. Use a separate output directory or `--force` if regenerating existing files.

## Optional Ignition Designer demonstration

This tool generates files offline; it never authenticates to an Ignition Gateway or writes to a field device. The JSON uses the documented Ignition 8.1 tag property names and data type values.

For a live demonstration, open a **personal, non-production Ignition project** with a dedicated empty tag provider, inspect `ignition_tags.json`, and use Tag Browser → Import Tags. Choose a collision setting that does not overwrite existing tags. Verify the three equipment folders, nine memory tags, data types and initial values. The tag provider must be isolated from production and must not be used for control.

The file-generation pipeline and tests were executed locally. A live Ignition Designer import is a separate validation step and has **not** yet been performed.

## Testing

```bash
python -m unittest discover -s tests -v
```

The suite covers the end-to-end CLI, duplicate paths, invalid names and types, malformed values, formulas, invalid or empty sheets, output protection, and no output on validation failure. A GitHub Actions workflow is included for running tests on pushes and pull requests; the workflow has not yet run on GitHub.

## Repository layout

```text
generate_tags.py                 CLI, validation, tag generation
requirements.txt                 Python dependency
examples/point_schedule.xlsx     Synthetic source workbook
examples/make_sample.py          Recreate the workbook
examples/generated/              Sample generated JSON and CSV
tests/test_generate_tags.py      Automated tests
.github/workflows/tests.yml      CI workflow
```

## Documentation references

- [Ignition 8.1 Tag Properties](https://docs.inductiveautomation.com/docs/8.1/platform/tags/tag-properties)
- [Ignition 8.1 Tag Data Types](https://docs.inductiveautomation.com/docs/8.1/platform/tags/tag-data-types)
- [Ignition 8.1 Exporting and Importing Tags](https://docs.inductiveautomation.com/docs/8.1/platform/tags/exporting-and-importing-tags)

## Future work

- Parameterized UDT instance generation.
- Validation against an exported lab tag inventory.
- A separate simulated MQTT telemetry example.

These items are proposed extensions, not implemented features.

**Safety and confidentiality:** do not upload customer workbooks, IP addresses, BACnet instance maps, credentials, controller exports, proprietary graphics, or other production data. This example is intended for an isolated demonstration only.
