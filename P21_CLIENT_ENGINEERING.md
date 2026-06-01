# Pinnacle 21 Enterprise Python Client — Engineering Reference

## Purpose

This document explains the internal architecture of `p21_client_fixed.py`, how it differs from the official `p21-client-2.7.1.jar`, the root cause of the `isRedeemed` blocker that was encountered during development, and the exact mechanism by which it was resolved.

---

## Architecture comparison: JAR vs Python client

### Java JAR (`p21-client-2.7.1.jar`)

```
Java process
  │
  ├─ PI_ClientFactory         HTTP client (OkHttp/RxJava)
  ├─ ProjectService           resolves project/study/package by name
  ├─ DataPackageService       manages data package metadata
  ├─ ValidationService        orchestrates upload + validation
  │     │
  │     └─ POST /data-packages/{id}/upload  → Aspera token + transfer spec
  │
  ├─ FaspManager 3.7.2 SDK    Aspera session management
  │     │
  │     ├─ spawns ascp 3.7.3  (bundled in JAR resources)
  │     ├─ opens management port (TCP, local)
  │     ├─ exchanges FASPMGR 2 protocol with ascp
  │     ├─ registers transfer with Aspera HSTS via management channel
  │     └─ on SESSION_STOP → server HSTS fires callback to P21 app
  │
  └─ poll GET /uploads/{uuid}  → waits for isRedeemed=True + jobId
       │
       └─ GET /jobs/{id}  → polls until COMPLETE
            │
            └─ GET /data-packages/{id}/reports/excel  → download xlsx
```

### Python client (`p21_client_fixed.py`)

```
Python process
  │
  ├─ P21Client                requests-based HTTP client
  ├─ resolve_study_hierarchy  same name-to-ID resolution logic
  ├─ upload_via_transferd     Aspera upload via IBM Transfer SDK
  │     │
  │     ├─ POST /data-packages/{id}/upload  → Aspera token + transfer spec
  │     │
  │     ├─ subprocess: transferd daemon     IBM Aspera Transfer SDK 1.1.8
  │     │     │
  │     │     ├─ gRPC StartTransfer         submits transfer spec
  │     │     ├─ spawns ascp 4.4.7          (bundled in SDK bin/)
  │     │     ├─ manages session protocol   FaspManager-compatible
  │     │     └─ on COMPLETED → server HSTS fires callback to P21 app
  │     │
  │     └─ gRPC MonitorTransfers            blocks until COMPLETED status
  │
  └─ poll GET /uploads/{uuid}  → isRedeemed=True + jobId (flips immediately)
       │
       └─ GET /jobs/{id}  → polls until COMPLETE
            │
            └─ GET /data-packages/{id}/reports/excel  → download xlsx
```

---

## The `isRedeemed` blocker — root cause analysis

### What `isRedeemed` is

When the P21 server processes `POST /data-packages/{id}/upload`, it creates an upload record in its database with `isRedeemed: false`. The server will not create a validation job until `isRedeemed` flips to `true`. This flip is the **only** gate between file transfer and validation.

```
POST /upload → upload record (isRedeemed=false)
                    ↓
          Aspera HSTS callback fires
                    ↓
         upload record (isRedeemed=true, jobId=N)
                    ↓
            validation job runs
```

### Why raw `ascp` subprocess does not work

Raw `ascp` (called directly as a subprocess) successfully transfers files to the Aspera HSTS. The files arrive intact. However, `isRedeemed` never flips.

**Confirmed via Fiddler HTTP capture of the Java JAR:**
- The JAR makes zero additional HTTP calls after the Aspera transfer completes
- The JAR does NOT call `POST /validate` or any "redeem" endpoint
- It simply polls `GET /uploads/{uuid}` and `isRedeemed` flips within ~2 seconds of SESSION_STOP

This means the flip is triggered **server-side**, by the Aspera HSTS firing a webhook/callback to the P21 application server when the transfer session completes.

**The Aspera HSTS only fires this callback for sessions registered through a FaspManager-compatible management channel.** Raw `ascp` authenticates via the ATM3 token and transfers the file correctly, but it does not open the management session that causes the HSTS to register the transfer as a tracked session with a callback. Without that registration, the HSTS never notifies P21 that the transfer is done.

### What was tried and ruled out

| Approach | Result |
|---|---|
| `POST /data-packages/{id}/validate` with various JSON bodies | 400 "No sources were found" — server checks `isRedeemed` first and rejects all validate calls while it is `False` |
| `GET /uploads/{uuid}` polling for up to 120 seconds | `isRedeemed` never flips for raw ascp sessions |
| `PATCH /uploads/{uuid}` with `{"isRedeemed": true}` | 404/405 — no such endpoint exposed |
| Raw ascp `-M <port>` management listener | Connection established, `FASPMGR 2` protocol partially exchanged, but this is a local client↔ascp channel only; it does not affect the server-side HSTS callback |
| Probing Aspera Node API on port 9091 | Port firewalled from external clients |
| HTTP multipart upload to `/data-packages/{id}/upload` | 500 internal server error — server does not accept direct file bytes on this endpoint |

### How `transferd` solves it

The IBM Aspera Transfer SDK (`transferd`) is the FaspManager equivalent for non-Java environments. When `transferd` runs a transfer:

1. It communicates with ascp via the FASPMGR management protocol internally
2. It registers the transfer session with the Aspera HSTS via the management channel in a way that is compatible with how FaspManager registers sessions
3. When the transfer completes, the HSTS fires the webhook to the P21 app
4. `isRedeemed` flips to `true` and `jobId` appears in the upload record within 1–2 seconds

This is confirmed: `isRedeemed=True` appears on the first poll immediately after `transferd status: COMPLETED`.

---

## P21 REST API flow (confirmed endpoints)

All requests use HTTP Basic Auth with the API key as the username and an empty password.

```
GET  /engines
GET  /projects?q={name}
GET  /projects/{id}/studies
GET  /studies/{id}/data-packages?q={name}

POST /data-packages/{id}/upload
     Content-Type: application/x-www-form-urlencoded
     Body: project.id=N&study.id=N&dataPackage.id=N&aspera-file={local_path}&define-source=2

     → 200 JSON: {token, remote_host, remote_user, ssh_port, fasp_port,
                  paths: [{source, destination}], cipher, target_rate_kbps, ...}

GET  /uploads/{uuid}
     → 200 JSON: {isRedeemed: bool, jobId: int|null, status: string}

GET  /jobs/{id}
     → 200 JSON: {status: "INPROGRESS"|"COMPLETE"|"FAILED", ...}

GET  /data-packages/{id}/reports/excel?filterId=0&cutoff=1000
     → 200 binary: Excel workbook
```

**Key observation:** `define-source=2` (NO_DEFINE) is correct for plain XPT data uploads without a define.xml. The Java JAR defaults to this when the file extension is not recognised as a define type.

---

## Transfer spec for `transferd` gRPC

The transfer spec passed to `transferd.StartTransfer()` is a JSON string. The critical fields:

```json
{
  "remote_host":      "demo.pinnacle21.net",
  "remote_user":      "asp8",
  "token":            "ATM3_AC...",
  "authentication":   "token",
  "ssh_port":         20022,
  "fasp_port":        33001,
  "direction":        "send",
  "paths": [
    {
      "source":      "C:/Users/.../data.zip",
      "destination": "/upload-uuid/data.zip"
    }
  ],
  "cipher":           "aes-256",
  "target_rate_kbps": 5000,
  "min_rate_kbps":    0,
  "http_fallback":    false,
  "create_dir":       true
}
```

**Important notes:**
- `authentication: "token"` must be present or ascp uses the wrong auth mode
- Source path must use **forward slashes** on Windows (`C:/Users/...` not `C:\Users\...`) — backslash paths cause `source argument scans: 0` in ascp 4.x invoked via gRPC
- Both `source` and `destination` must be absolute paths within the `paths` array — using `source_root` + relative paths does not work reliably with ascp 4.4.7 via gRPC
- `destination` is the full remote path as returned by the P21 upload response (`paths[0].destination`)

---

## `transferd` daemon configuration

```json
{
  "address": "127.0.0.1",
  "port": 55002,
  "log_directory": "/tmp/p21_transferd",
  "log_level": "info",
  "fasp_runtime": {
    "use_embedded": true,
    "log": {
      "dir": "/tmp/p21_transferd",
      "level": 1
    }
  }
}
```

`use_embedded: true` tells `transferd` to use its own bundled ascp binary (found at `../bin/ascp` relative to `sbin/transferd`). Setting `use_embedded: false` requires additional binaries (`async`, `ascp4`) that are not present in the P21-extracted ascp bundle, causing daemon startup failure.

The daemon is started as a subprocess before the transfer and killed immediately after. It listens on `127.0.0.1:55002` by default; override with the `P21_TRANSFERD_PORT` environment variable if port 55002 is in use.

---

## Network requirements

| Protocol | Port | Direction | Purpose |
|---|---|---|---|
| TCP | 20022 | Outbound to Aspera server | SSH control channel (authentication, transfer negotiation) |
| UDP | 33001 | Outbound to Aspera server | FASP data channel (actual file transfer) |
| TCP | 443 | Outbound to P21 server | P21 REST API (HTTPS) |
| TCP | 55002 | Loopback only | gRPC between Python and `transferd` daemon |

Port 9091 (Aspera Node REST API) is **not** required and is typically firewalled on P21 deployments.

---

## Deployment on SAS Viya / Kubernetes

The IBM Aspera Transfer SDK is a set of self-contained native binaries with no installer. Recommended deployment pattern:

```dockerfile
FROM python:3.11-slim

# Install Python dependencies
RUN pip install requests grpcio "protobuf>=4.0"

# Copy the SDK (extracted from the Linux tar.gz)
COPY ibm-aspera-transfer-sdk/ /opt/aspera-sdk/

# Make binaries executable
RUN chmod +x /opt/aspera-sdk/sbin/transferd /opt/aspera-sdk/bin/ascp

# Copy the P21 client script
COPY p21_client_fixed.py /app/

ENTRYPOINT ["python", "/app/p21_client_fixed.py", \
            "--aspera.sdk=/opt/aspera-sdk"]
```

The `--aspera.sdk` argument can alternatively be set via a config file or environment variable to avoid repeating it on every invocation.

---

## Source code structure

| Function / class | Role |
|---|---|
| `P21Client` | HTTP client wrapping all P21 REST calls |
| `P21Client.upload_via_transferd()` | IBM SDK upload path (recommended) |
| `P21Client.upload_via_aspera()` | Legacy raw ascp path (kept as fallback) |
| `poll_upload()` | Polls `GET /uploads/{uuid}` for `isRedeemed=True` |
| `poll_job()` | Polls `GET /jobs/{id}` until COMPLETE |
| `save_report()` | Writes Excel bytes to disk; auto-generates filename if path is a directory |
| `_find_ascp()` | Locates ascp binary (JAR extraction, system PATH, or explicit hint) |
| `build_parser()` | argparse configuration mirroring all Java CLI arguments |
| `main()` | Top-level orchestration |
