# p21-client-python

A pure-Python replacement for the [Pinnacle 21 Enterprise](https://www.pinnacle21.com/enterprise) CLI (`p21-client-2.7.1.jar`) — **no Java Runtime required**.

Designed for deployment in Linux/Kubernetes environments such as **SAS Viya** where a JRE is unavailable or undesirable. Uses the IBM Aspera Transfer SDK to replicate the full FaspManager session management that the JAR uses internally, producing identical results.

---

## Requirements

- Python 3.9+
- [`requests`](https://pypi.org/project/requests/)
- [`grpcio`](https://pypi.org/project/grpcio/)
- [`protobuf`](https://pypi.org/project/protobuf/) ≥ 3.20
- IBM Aspera Transfer SDK 1.1.8 — free download, no registration (see below)
- A Pinnacle 21 Enterprise account with an API key

```bash
pip install requests grpcio "protobuf>=4.0"
```

## Download the IBM Aspera Transfer SDK

| Platform | Link |
|---|---|
| **Windows x64** | [ibm-aspera-transfer-sdk-windows-amd64-1.1.8.zip](https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-windows-amd64-1.1.8.zip) |
| **Linux x86-64** | [ibm-aspera-transfer-sdk-linux-amd64-1.1.8.tar.gz](https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-linux-amd64-1.1.8.tar.gz) |
| **Linux ARM64** | [ibm-aspera-transfer-sdk-linux-aarch64-1.1.8.tar.gz](https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-linux-aarch64-1.1.8.tar.gz) |

Extract the archive to any folder — no installer required. On Linux, mark the binaries executable:

```bash
tar -xzf ibm-aspera-transfer-sdk-linux-amd64-1.1.8.tar.gz
chmod +x ibm-aspera-transfer-sdk-linux-amd64-1.1.8/sbin/transferd
chmod +x ibm-aspera-transfer-sdk-linux-amd64-1.1.8/bin/ascp
```

## Quick start

Create `pinnacle21.conf` in your working directory:

```ini
api.key=your-p21-api-key-here
web.host=https://your-p21-server.example.com
```

Then run:

```bash
python p21_client.py \
    --project=MyProject \
    --study=Study-101 \
    --datapackage=package_1 \
    --source.sdtm="aspera:///path/to/xpt" \
    --standard=SDTM-IG \
    --standard.version=3.3 \
    --report=./reports \
    --aspera.sdk=/path/to/ibm-aspera-transfer-sdk-linux-amd64-1.1.8
```

This is equivalent to running the original JAR:

```bash
java -jar p21-client-2.7.1.jar \
    --project=MyProject \
    --study=Study-101 \
    ...
```

## Network requirements

The following outbound ports must be open from the machine running the client:

| Port | Protocol | Purpose |
|---|---|---|
| 443 | TCP | P21 Enterprise REST API |
| 20022 | TCP | Aspera SSH control channel |
| 33001 | UDP | Aspera FASP data channel |

## What the tool does

When run, the script performs the following steps in order:

1. Connects to the Pinnacle 21 Enterprise server and verifies connectivity.
2. Resolves (or creates) the project, study, and data package on the server.
3. Updates the data package with the standard, terminologies, dictionaries, and other metadata supplied via CLI flags.
4. Zips local source data and uploads it to the P21 Aspera server via the IBM Aspera Transfer SDK (FASP protocol, FaspManager-compatible session management).
5. Polls the upload status until the server confirms completion (`isRedeemed=True`).
6. Polls the validation job until it finishes.
7. Downloads the validation report and saves it to the path given in `--report`. If `--report` points to a directory, a timestamped filename is generated automatically. If `--report` is omitted, the report URL is printed to stdout.

## Deployment on Kubernetes / SAS Viya

### Dockerfile

```dockerfile
FROM python:3.11-slim

RUN pip install --no-cache-dir requests grpcio "protobuf>=4.0"

COPY ibm-aspera-transfer-sdk/ /opt/aspera-sdk/
RUN chmod +x /opt/aspera-sdk/sbin/transferd /opt/aspera-sdk/bin/ascp

COPY p21_client.py /app/
COPY pinnacle21.conf /app/

ENTRYPOINT ["python", "/app/p21_client.py", "--aspera.sdk=/opt/aspera-sdk"]
```

### Kubernetes Job

```yaml
apiVersion: batch/v1
kind: Job
metadata:
  name: p21-validation
spec:
  template:
    spec:
      containers:
        - name: p21-client
          image: your-registry/p21-client:latest
          args:
            - --project=My Project
            - --study=Study 101
            - --datapackage=SDTM_v1
            - --source.sdtm=aspera:///data/sdtm
            - --report=/output
          volumeMounts:
            - name: study-data
              mountPath: /data
            - name: reports
              mountPath: /output
      volumes:
        - name: study-data
          persistentVolumeClaim:
            claimName: study-data-pvc
        - name: reports
          persistentVolumeClaim:
            claimName: reports-pvc
      restartPolicy: Never
```

## Comparison with the Java JAR

| | Java JAR | Python client |
|---|---|---|
| Requires JRE | ✅ | ❌ |
| Linux / Kubernetes native | ❌ | ✅ |
| SAS Viya compatible | ❌ | ✅ |
| Aspera FASP upload | ✅ FaspManager SDK | ✅ IBM Transfer SDK |
| `isRedeemed` callback | ✅ | ✅ |
| Same REST API calls | ✅ | ✅ |
| Same report output | ✅ | ✅ |

For a detailed technical explanation of how the two implementations differ internally, see [`P21_CLIENT_ENGINEERING.md`](P21_CLIENT_ENGINEERING.md).

---

## Parameter reference

All parameters use the same `--dot.separated` naming convention as the original Java tool.

### Connection

| Parameter | Description |
|---|---|
| `--api.key KEY` | Enterprise API key. Required. |
| `--web.host URL` | Enterprise server URL, e.g. `https://p21.example.com`. Required. |

### Study organisation

| Parameter | Default | Description |
|---|---|---|
| `--project NAME` | | Project name. Required for validation. |
| `--study NAME` | | Study name. Required for validation. |
| `--datapackage NAME` | | Data package name. Required for validation. |
| `--datapackage.id ID` | | Enterprise integer ID for the data package. If provided, overrides the `--project`/`--study`/`--datapackage` name lookup. |
| `--group NAME` | | Group name to assign access to. Only relevant when creating or updating a data package. |
| `--create.always BOOL` | `true` | Create the project, study, and data package if they do not already exist on the server. Set to `false` to fail instead. |
| `--adapter` | | Flag indicating a custom-format adapter is in use. |

### Source data

Multiple paths can be provided for any source parameter, separated by semicolons. Paths may be prefixed with `aspera://` or `lsaf://` for remote transfers.

| Parameter | Description |
|---|---|
| `--source PATH` | Generic source data path. |
| `--source.sdtm PATH` | Path to SDTM source data (`.xpt` files or a directory). |
| `--source.adam PATH` | Path to ADaM source data. |
| `--source.bimo PATH` | Path to BIMO source data. |
| `--source.send PATH` | Path to SEND source data. |
| `--source.qrs PATH` | Path to QRS source data. |
| `--source.define PATH` | Define.xml source. Accepted values: `define-designer`, `define-designer-published`, a local file path (e.g. `./define.xml`), or an `aspera://` URL. |
| `--source.format FORMAT` | Source file format, e.g. `xport`, `sas7bdat`, `csv`. |
| `--source.encoding ENCODING` | Encoding for SAS Transport files. Default: `UTF-8`. Valid values: `UTF-8`, `EUC-CN`, `GB2312`, `GBK`, `MS936`, `CP936`, `GB18030`, `Big5`. |
| `--source.comment TEXT` | Free-text comment describing the source data (max 255 characters). |

### Standard and terminologies

| Parameter | Default | Description |
|---|---|---|
| `--standard STD` | | Standard to validate against, e.g. `SDTM-IG`, `ADaM-IG`, `SEND-IG`. |
| `--standard.version VER` | | Standard version, e.g. `3.3`, `1.1`. |
| `--filter FILTER` | `ALL` | Rule filter to apply. |
| `--engine.version VER` | | Engine version, e.g. `FDA 2010.1`. |
| `--cdisc.ct.sdtm.version VER` | latest | SDTM CDISC controlled terminology version. |
| `--cdisc.ct.adam.version VER` | latest | ADaM CDISC controlled terminology version. |
| `--cdisc.ct.send.version VER` | latest | SEND CDISC controlled terminology version. |
| `--meddra.version VER` | latest | MedDRA dictionary version. |
| `--ndf-rt.version VER` | latest | NDF-RT dictionary version. |
| `--snomed.version VER` | latest | SNOMED dictionary version. |
| `--unii.version VER` | latest | UNII dictionary version. |
| `--whodrug.version VER` | | WHODrug dictionary version (optional). |
| `--loinc.version VER` | | LOINC dictionary version (optional). |
| `--define.standard VER` | | Define-XML standard version. Accepted values: `2.0`, `2.1`. |

### Report and output

| Parameter | Default | Description |
|---|---|---|
| `--report PATH` | | File path where the validation report will be saved. If omitted, the report URL is printed to stdout. |
| `--report.cutoff N` | `1000` | Maximum number of times a record detail is printed per issue. Set to `0` for no limit. |
| `--report.type TYPE` | | Report type. |
| `--output PATH` | | Output directory or file. Required when exporting a Define.xml. |
| `--output.format FMT` | `xlsx` | Output format. Accepted values: `pdf`, `xml`, `xlsx`, `xlsx-by-dataset`. |
| `--create.path` | | If set, creates the output directory if it does not exist. |

### Advanced / misc

| Parameter | Description |
|---|---|
| `--clean` | Delete all output files before the run. |
| `--transfer.target.rate RATE` | Aspera transfer target rate in kbps. `0` = no limit. |
| `--local.temp.folder` | Use the current working directory for temporary files instead of the system temp directory. |
| `--import.validation.metadata` | Import validation metadata for the specified data package. |
| `--automerge` | Merge the latest validation into metadata in P21E. |
| `--create.value.level.for VARS` | Semicolon-separated list of variables to create value-level metadata for (e.g. `ORRES;STRESC`). |
| `--config FILE` | Path to a `pinnacle21.conf` configuration file. Auto-discovered in current directory then home directory if omitted. |
| `--list.config` | Print the server configuration as JSON and exit. Only requires `--api.key` and `--web.host`. |
| `--trace` | Enable DEBUG-level logging. |

### Python-only extensions

These parameters are not in the original Java JAR.

| Parameter | Description |
|---|---|
| `--aspera.sdk DIR` | **Required for Aspera uploads.** Path to the extracted IBM Aspera Transfer SDK root (contains `sbin/transferd` and `bin/ascp`). |
| `--datapackage.id ID` | Enterprise integer ID of an existing data package. Bypasses the name-based lookup entirely. |

## Examples

### Validate SDTM data — Excel report

```bash
python p21_client.py \
    --api.key=YOUR_API_KEY \
    --web.host=https://your-p21-server \
    --project=MyProject \
    --study=Study-101 \
    --datapackage=package_1 \
    --source.sdtm=./Study-101/xpt \
    --standard=SDTM-IG \
    --standard.version=3.3 \
    --report=./reports/report.xlsx
```

### Validate ADaM data — PDF report

```bash
python p21_client.py \
    --api.key=YOUR_API_KEY \
    --web.host=https://your-p21-server \
    --project=MyProject \
    --study=Study-101 \
    --datapackage=package_1 \
    --source.adam=./Study-101/adam \
    --standard=ADaM-IG \
    --standard.version=1.1 \
    --report=./reports/report.pdf \
    --output.format=pdf
```

### Use a remote Aspera source

```bash
python p21_client.py \
    --api.key=YOUR_API_KEY \
    --web.host=https://your-p21-server \
    --project=MyProject \
    --study=Study-101 \
    --datapackage=package_1 \
    --source.sdtm=aspera://./Study-101/xpt \
    --standard=SDTM-IG \
    --standard.version=3.3 \
    --report=./reports/report.xlsx
```

### Pin specific terminology and dictionary versions

```bash
python p21_client.py \
    --api.key=YOUR_API_KEY \
    --web.host=https://your-p21-server \
    --project=MyProject \
    --study=Study-101 \
    --datapackage=package_1 \
    --source.sdtm=./Study-101/xpt \
    --standard=SDTM-IG \
    --standard.version=3.3 \
    --cdisc.ct.sdtm.version=2020-06-26 \
    --meddra.version=23.0 \
    --report=./reports/report.xlsx
```

### List server configuration

```bash
python p21_client.py \
    --api.key=YOUR_API_KEY \
    --web.host=https://your-p21-server \
    --list.config
```

### Use an existing data package by ID (skip name lookup)

```bash
python p21_client.py \
    --api.key=YOUR_API_KEY \
    --web.host=https://your-p21-server \
    --datapackage.id=42 \
    --source.sdtm=./Study-101/xpt \
    --standard=SDTM-IG \
    --standard.version=3.3 \
    --report=./reports/report.xlsx
```

## Configuration file

Any parameter can be stored in a `.conf` file instead of being passed on the command line every time. This is the same `pinnacle21.conf` format the original Java tool used.

### File format

```properties
# Lines starting with # are comments and are ignored

# Connection
api.key=YOUR_API_KEY_HERE
web.host=https://your-p21-server.example.com

# Default study context
project=MyProject
study=Study-101
datapackage=package_1

# Validation defaults
standard=SDTM-IG
standard.version=3.3
filter=ALL

# Report defaults
report=./reports/report.xlsx
output.format=xlsx
report.cutoff=1000

# Boolean flags — just write the key with no value (or =true)
create.path
create.always=true
```

Keys match CLI parameter names exactly, without the leading `--`. Boolean flags (like `create.path` or `clean`) can be written as a bare key or as `key=true`.

### Using a config file

**Named config file** — pass the path explicitly:

```bash
python p21_client.py --config=pinnacle21.conf --source.sdtm=./Study-101/xpt
```

**Auto-discovery** — if no `--config` is given, the tool automatically looks for `pinnacle21.conf` in the current directory, then in your home directory. If found, it is loaded silently.

```bash
# pinnacle21.conf is present in the current directory — picked up automatically
python p21_client.py --source.sdtm=./Study-101/xpt
```

### CLI always wins

Any parameter supplied on the command line takes precedence over the same key in the config file. This lets you keep a shared base config and override individual values per run:

```bash
# Config file has standard=SDTM-IG, but this run uses ADaM-IG instead
python p21_client.py \
    --config=pinnacle21.conf \
    --source.adam=./Study-101/adam \
    --standard=ADaM-IG \
    --standard.version=1.1 \
    --report=./reports/adam_report.xlsx
```

### Recommended setup

A typical project layout keeps a shared config alongside the script:

```
project/
├── p21_client.py
├── pinnacle21.conf      ← connection details and defaults
├── Study-101/
│   └── xpt/
│       ├── ae.xpt
│       └── dm.xpt
└── reports/
```

The config file stores anything that rarely changes (API key, server URL, standard, terminology pinning), and the source path and report destination are supplied on the command line for each run.

## Troubleshooting

**`grpcio` or `protobuf` import error**
Upgrade with `pip install grpcio "protobuf>=4.0"`. Anaconda users may need `conda install -c conda-forge grpcio protobuf`.

**`transferd failed to start`**
Verify `--aspera.sdk` points to the SDK root — the directory that contains `sbin/` and `bin/`. On Linux, ensure the binaries are executable (`chmod +x sbin/transferd bin/ascp`).

**Transfer completes but `isRedeemed` stays False**
This means `--aspera.sdk` was not provided and the raw `ascp` fallback path was used. The P21 server requires FaspManager-compatible session management to trigger the validation callback. Always supply `--aspera.sdk`.

**UDP port 33001 blocked**
Set `--aspera.transport=http` to fall back to TCP. This is slower and may not be supported by all P21 server configurations.

**`PermissionError` when saving the report**
Ensure the `--report` path is a writable directory, or provide a full file path including the `.xlsx` extension.

## Notes

- SSL verification is enabled by default. For servers with self-signed certificates, set `verify_ssl=False` in the `P21Client` constructor.
- Upload polling retries every second with a 2-minute timeout. Job polling retries every second with a 1-hour timeout. These can be adjusted via `POLL_INTERVAL` and the `timeout` arguments to `poll_upload()` and `poll_job()`.
- The `--aspera.sdk` argument can be stored in `pinnacle21.conf` as `aspera.sdk=/path/to/sdk` to avoid repeating it on every invocation.
- For the full built-in help text, run `python p21_client.py --help`.

## Further reading

- [`P21_CLIENT_OVERVIEW.md`](P21_CLIENT_OVERVIEW.md) — end-user guide with prerequisites and troubleshooting
- [`P21_CLIENT_ENGINEERING.md`](P21_CLIENT_ENGINEERING.md) — technical deep-dive: architecture, `isRedeemed` root cause analysis, and transfer spec details
