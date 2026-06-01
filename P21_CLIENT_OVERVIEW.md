# Pinnacle 21 Enterprise Python Client — Overview

## What this is

`p21_client.py` is a Python replacement for the `p21-client-2.7.1.jar` Enterprise Command Line Interface (ECLI) provided by Pinnacle 21 / Certara. It uploads clinical study data, triggers validation, and downloads the validation report — all without requiring a Java Runtime Environment (JRE).

This makes it suitable for deployment in environments where Java is unavailable or undesirable, such as SAS Viya on Linux/Kubernetes.

---

## Prerequisites

| Requirement | Version | Notes |
|---|---|---|
| Python | 3.9+ | Anaconda or standard CPython |
| `requests` | any | `pip install requests` |
| `grpcio` | any | `pip install grpcio` |
| `protobuf` | 3.20+ | `pip install "protobuf>=4.0"` |
| IBM Aspera Transfer SDK | 1.1.8 | Free download, no registration required |
| `pinnacle21.conf` | — | Your P21 connection credentials |

### Download the IBM Aspera Transfer SDK

| Platform | URL |
|---|---|
| **Windows x64** | `https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-windows-amd64-1.1.8.zip` |
| **Linux x86-64 (SAS Viya)** | `https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-linux-amd64-1.1.8.tar.gz` |
| **Linux ARM64** | `https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-linux-aarch64-1.1.8.tar.gz` |

Unzip/untar to any folder — no installation step needed. On Linux, make binaries executable:

```bash
tar -xzf ibm-aspera-transfer-sdk-linux-amd64-1.1.8.tar.gz
chmod +x ibm-aspera-transfer-sdk-linux-amd64-1.1.8/sbin/transferd
chmod +x ibm-aspera-transfer-sdk-linux-amd64-1.1.8/bin/ascp
```

---

## Configuration file

Create `pinnacle21.conf` in the same folder as the script (or pass `--config=<path>`):

```ini
api.key=your-p21-api-key
web.host=https://your-p21-server.example.com
```

Any parameter can be stored here instead of being passed on the command line every time.

---

## Basic usage

```bash
python p21_client.py \
  --project="My Project" \
  --study="Study 101" \
  --datapackage="SDTM_v1" \
  --source.sdtm="aspera:///path/to/xpt/files" \
  --standard=SDTMIG \
  --standard.version=3.3 \
  --report="/output/reports" \
  --aspera.sdk="/path/to/ibm-aspera-transfer-sdk-linux-amd64-1.1.8"
```

The `aspera:///` prefix tells the client to upload via Aspera FASP (the high-speed transfer protocol P21 Enterprise uses). The report is saved as `pinnacle21-report-<timestamp>.xlsx` in the directory you specify.

> **Note on OS path separators:** Enclose all source paths in quotes. On Windows use back-slashes; on Mac/Linux use forward-slashes.  
> Windows example: `--source.sdtm="aspera:///C:\Users\user\ECLI\sdtm"`  
> Mac example: `--source.sdtm="aspera:///Users/someuser/ECLI/sdtm"`

---

## What happens when you run it

1. **Connects** to the P21 Enterprise server using your API key
2. **Resolves** (or creates) the project, study, and data package by name
3. **Updates** the data package with the standard, terminologies, and metadata from your arguments
4. **Zips** your source data files into a temporary `data.zip`
5. **Requests** an Aspera upload session from the P21 server (receives a secure ATM3 transfer token)
6. **Starts** the IBM Aspera Transfer daemon (`transferd`) as a background process
7. **Transfers** `data.zip` to the P21 Aspera server via the FASP protocol
8. **Detects** server confirmation of the upload (`isRedeemed=True`) — triggered automatically by the transferd session management
9. **Polls** the validation job until it completes
10. **Downloads** the Excel (or PDF/XML) validation report to your specified output location
11. **Cleans up** the temporary daemon and zip file

The whole process typically takes 30–60 seconds for small datasets.

---

## Parameter coverage

The table below maps every parameter from the official [P21 ECLI parameter documentation](https://help.pinnacle21.certara.net/en/articles/8791639-parameters-in-ecli) to its status in this Python client.

### Connection & Identity

| Parameter | Default | Supported | Notes |
|---|---|---|---|
| `--api.key` | Required | ✅ | Also settable in `pinnacle21.conf` |
| `--web.host` | Required | ✅ | Also settable in `pinnacle21.conf` |
| `--project` | — | ✅ | |
| `--study` | — | ✅ | |
| `--group` | — | ✅ | Assign additional group to data package |
| `--datapackage` | — | ✅ | See notes below† |
| `--adapter` | False | ✅ | Custom format adapter flag |
| `--create.always` | True | ✅ | Creates project/study if not found |
| `--create.path` | False | ✅ | Creates output file path if it doesn't exist |
| `--output` | `/reports` | ✅ | Output path; for validation writes report URL if no `--report` given |
| `--output.format` | None | ✅ | `xlsx`, `xlsx-by-dataset`, `pdf`, `xml` |

> **†`--datapackage` notes:** If specified and matches an existing package it will be used. If specified but not found, it will be created. If omitted, defaults to a name based on the standard (e.g. `SDTMIG` for SDTM).

### Source Data

Source paths can be directories or individual files, separated by semicolons. Subfolders are included in validation. The `aspera://` prefix triggers Aspera FASP upload.

| Parameter | Default | Supported | Notes |
|---|---|---|---|
| `--source.sdtm` | None | ✅ | SDTM data files / directory |
| `--source.adam` | None | ✅ | ADaM data files / directory |
| `--source.send` | None | ✅ | SEND data files / directory |
| `--source.bimo` | None | ✅ | BIMO data files / directory |
| `--source.qrs` | None | ✅ | QRS data files / directory |
| `--source.define` | None | ✅ | Path to define.xml, or `define-designer` / `define-designer-published` |
| `--source.encoding` | None | ✅ | Source encoding (e.g. `UTF-8`, `GB2312`) |
| `--source.comment` | None | ✅ | Validation comment, up to 255 characters; appears in validation history |
| `--source` | Required | ✅ | Generic source path (used for Define.xml generation) |
| `--transfer.target.rate` | None | ✅ | Max Aspera transfer rate in kbps; `0` = no limit |

### Standard and Configuration

| Parameter | Default | Supported | Valid Values |
|---|---|---|---|
| `--standard` | Required | ✅ | `SDTM`, `SDTMIG`, `SDTMIG-MD`, `SDTMIG-AP`, `SDTMIG-PGx`, `SENDIG`, `ADaMIG` |
| `--standard.version` | Required | ✅ | e.g. `3.3`, `1.1` |
| `--engine.version` | P21 | ✅ | e.g. `P21 2204.0` |
| `--define.standard` | 2.0 | ✅ | `2.0` or `2.1` |
| `--list.config` | — | ✅ | Writes project/study/package config to `--output` path |

### Terminologies and Dictionaries

All terminology versions default to `<latest>` unless specified. Four dictionaries (`ndf-rt`, `snomed`, `unii`, `loinc`) also accept `"latest"` as an explicit value.

| Parameter | Supported |
|---|---|
| `--cdisc.ct.sdtm.version` | ✅ |
| `--cdisc.ct.adam.version` | ✅ |
| `--cdisc.ct.send.version` | ✅ |
| `--meddra.version` | ✅ |
| `--ndf-rt.version` | ✅ |
| `--snomed.version` | ✅ |
| `--unii.version` | ✅ |
| `--whodrug.version` | ✅ |
| `--loinc.version` | ✅ |

Custom CT names are also supported — the server resolves them by name against available custom terminologies.

### Report

| Parameter | Default | Supported | Notes |
|---|---|---|---|
| `--report` | None | ✅ | File or directory path for the report. If a directory, a timestamped `.xlsx` filename is generated automatically. If omitted, report URL is printed to stdout. |
| `--report.cutoff` | 1000 | ✅ | Max record details per issue; `0` = no limit |

### Define.xml Generation

These parameters are accepted and passed through to the P21 API. They apply to Define.xml generation and validation commands.

| Parameter | Default | Supported | Notes |
|---|---|---|---|
| `--import.validation.metadata` | None | ✅ | Use latest validation as source for define.xml generation |
| `--create.value.level.for` | None | ✅ | Create VLM for specified variables (e.g. `ORRES;STRESC`) |
| `--automerge` | None | ✅ | Merge latest validation into metadata in P21E |

### Other / Advanced

| Parameter | Default | Supported | Notes |
|---|---|---|---|
| `--aspera.sdk` | None | ✅ **Required** | Path to extracted IBM Aspera Transfer SDK root. Must be provided for Aspera uploads. |
| `--local.temp.folder` | System temp | ✅ | Use current working directory for temporary files |
| `--clean` | False | ✅ | Delete all output before the command executes |
| `--config` | Auto | ✅ | Path to `pinnacle21.conf` |
| `--help` | — | ✅ | Prints full parameter list |
| `--trace` | — | ✅ | Enables DEBUG-level logging |

### Python-only extensions

These parameters exist in `p21_client.py` but are not in the original Java JAR.

| Parameter | Description |
|---|---|
| `--aspera.sdk DIR` | **Required for Aspera uploads.** Path to the extracted IBM Aspera Transfer SDK root (contains `sbin/transferd` and `bin/ascp`). |
| `--datapackage.id ID` | Enterprise integer ID of an existing data package. Overrides the name-based `--project`/`--study`/`--datapackage` lookup entirely. |
| `--filter FILTER` | Rule filter to apply during validation (e.g. `ALL`). Passed through to the validation API. |
| `--source.format FORMAT` | Source file format hint, e.g. `xport`, `sas7bdat`, `csv`. Used when the format cannot be auto-detected from file extensions. |
| `--report.type TYPE` | Report type selector passed to the server. |
| `--trace` | Enables DEBUG-level logging for detailed diagnostics. |
| `--config FILE` | Path to the `pinnacle21.conf` configuration file. Defaults to auto-discovery in the current directory then home directory. |

---

## Supported standards

`--standard` accepts the following values (matching the official ECLI documentation):

| Value | Description |
|---|---|
| `SDTM` | SDTM (no IG) |
| `SDTMIG` | SDTM Implementation Guide |
| `SDTMIG-MD` | SDTMIG for Medical Devices |
| `SDTMIG-AP` | SDTMIG for Associated Persons |
| `SDTMIG-PGx` | SDTMIG for Pharmacogenomics |
| `SENDIG` | SEND Implementation Guide |
| `ADaMIG` | ADaM Implementation Guide |

---

## Troubleshooting

**`grpcio` or `protobuf` import error** — Run `pip install grpcio "protobuf>=4.0"`. Anaconda users may need `conda install -c conda-forge grpcio protobuf`.

**`transferd failed to start`** — Check that `--aspera.sdk` points to the SDK root (the directory containing `sbin/` and `bin/`). On Linux, ensure the binaries are executable (`chmod +x`).

**Transfer fails immediately** — Ensure UDP port 33001 is open outbound (FASP data channel) and TCP port 20022 is open (SSH control channel).

**`isRedeemed` stays False** — Ensure `--aspera.sdk` points to a valid IBM Aspera Transfer SDK root. The P21 server requires FaspManager-compatible session management (provided by `transferd`) to trigger the validation callback.

**Report saves to wrong location** — If `--report` points to a directory, the report is saved as `pinnacle21-report-<timestamp>.xlsx` inside that directory, matching the Java JAR behaviour.

**`datapackage` not found** — If `--datapackage` does not match an existing package and `--create.always=true` (the default), a new package will be created. If you want to fail instead, pass `--create.always=false`.
