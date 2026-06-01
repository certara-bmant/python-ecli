# Pinnacle 21 Enterprise Python Client — Overview

## What this is

`p21_client_fixed.py` is a Python replacement for the `p21-client-2.7.1.jar` command-line tool provided by Pinnacle 21 Enterprise. It uploads clinical study data, triggers validation, and downloads the validation report — all without requiring a Java Runtime Environment (JRE).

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

**Windows:**
```
https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-windows-amd64-1.1.8.zip
```

**Linux x86-64 (SAS Viya / Kubernetes):**
```
https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-linux-amd64-1.1.8.tar.gz
```

**Linux ARM64:**
```
https://production-transfer-sdk.s3.us-west-2.amazonaws.com/1.1.8/ibm-aspera-transfer-sdk-linux-aarch64-1.1.8.tar.gz
```

Unzip/untar the SDK to any folder — no installation step is needed. The folder structure should look like:

```
ibm-aspera-transfer-sdk-*/
  sbin/transferd          ← the daemon binary
  bin/ascp                ← Aspera FASP transfer binary
  etc/aspera-license      ← license file (included)
  api/python/
    transferd_pb2.py      ← pre-generated gRPC stubs
    transferd_pb2_grpc.py
```

---

## Configuration file

Create `pinnacle21.conf` in the same folder as the script (or pass `--config=<path>`):

```ini
api.key=your-p21-api-key
web.host=https://your-p21-server.example.com
```

---

## Basic usage

```bash
python p21_client_fixed.py \
  --project="My Project" \
  --study="Study 101" \
  --datapackage="SDTM_v1" \
  --source.sdtm="aspera:///path/to/xpt/files" \
  --report="/output/reports" \
  --aspera.sdk="/path/to/ibm-aspera-transfer-sdk-linux-amd64-1.1.8"
```

The `aspera:///` prefix on `--source.sdtm` tells the client to upload via the Aspera FASP protocol (the high-speed transfer protocol used by P21 Enterprise). The `--aspera.sdk` argument points to the extracted SDK folder.

The report is saved as `pinnacle21-report-<timestamp>.xlsx` in the directory you specify with `--report`.

---

## What happens when you run it

1. **Connects** to the P21 Enterprise server using your API key
2. **Resolves** project, study, and data package by name
3. **Zips** your source data files into a temporary `data.zip`
4. **Requests** an Aspera upload session from the P21 server (gets a secure transfer token)
5. **Starts** the IBM Aspera Transfer daemon (`transferd`) as a background process
6. **Transfers** `data.zip` to the P21 Aspera server via the FASP protocol
7. **Detects** that the server has accepted the upload (`isRedeemed=True`)
8. **Polls** the validation job until it completes
9. **Downloads** the Excel validation report to your specified output folder
10. **Cleans up** the temporary daemon and zip file

The whole process typically takes 30–60 seconds for small datasets.

---

## Key arguments

| Argument | Description |
|---|---|
| `--project` | P21 project name |
| `--study` | P21 study name |
| `--datapackage` | P21 data package name |
| `--source.sdtm` | Path to SDTM data (prefix with `aspera:///`) |
| `--source.adam` | Path to ADaM data |
| `--report` | Output folder or file path for the report |
| `--aspera.sdk` | Path to the extracted IBM Aspera Transfer SDK |
| `--standard` | Validation standard (e.g. `SDTM-IG`) |
| `--standard.version` | Standard version (e.g. `3.3`) |
| `--config` | Path to `pinnacle21.conf` if not in the same folder |

---

## Troubleshooting

**`grpcio` not found** — Run `pip install grpcio "protobuf>=4.0"`

**`transferd failed to start`** — Check that the `--aspera.sdk` path is correct and points to the root of the extracted SDK (the folder containing `sbin/` and `bin/`).

**Transfer fails immediately** — Ensure UDP port 33001 is open outbound. This is the FASP data channel. TCP port 20022 must also be open for the SSH control connection.

**`isRedeemed` stays False** — This means the transfer completed but the server did not receive confirmation. Always use `--aspera.sdk`; do not omit it. Raw `ascp` subprocess calls do not trigger the server-side callback that P21 requires.

**Report saves to wrong location** — If `--report` points to a directory, the report is saved as `pinnacle21-report-<timestamp>.xlsx` inside that directory, matching the Java JAR behaviour.
