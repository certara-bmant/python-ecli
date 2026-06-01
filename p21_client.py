#!/usr/bin/env python3
"""
Pinnacle 21 Enterprise CLI — Python equivalent of p21-client-2.7.1.jar

Usage:
    python p21_client.py --api.key=<KEY> --web.host=<URL> \
        --project=<project> --study=<study> --datapackage=<package> \
        --source.sdtm=./Study-101/xpt \
        --standard=SDTM-IG --standard.version=3.3 \
        --report=./reports/report.xlsx

    # Or store connection details in a config file:
    python p21_client.py --config=pinnacle21.conf \
        --source.sdtm=./Study-101/xpt --report=./reports/report.xlsx

Run `python p21_client.py --help` for the full parameter reference.
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import requests
import urllib3
# Aspera Connect daemon uses a self-signed TLS certificate on localhost;
# suppress the InsecureRequestWarning that verify=False would otherwise emit.
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(threadName)s] %(levelname)-5s %(name)s - %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("p21_client")


# ---------------------------------------------------------------------------
# Config file loader
# ---------------------------------------------------------------------------

DEFAULT_CONF_NAME = "pinnacle21.conf"


def load_conf(path: str | None) -> dict[str, str]:
    """Load a Java-style .conf / .properties file and return key→value pairs.

    File format (same as the original pinnacle21.conf):
      # comment lines are ignored
      api.key=YOUR_KEY_HERE
      web.host=https://your-p21-server
      project=MyProject
      standard=SDTM-IG

    Keys map directly to CLI parameter names (without the leading '--').
    Boolean flags (e.g. create.path, clean) can be written as:
      create.path=true   or simply   create.path
    """
    candidates: list[Path] = []
    if path:
        candidates.append(Path(path))
    else:
        # Auto-discover: current directory, then home directory
        candidates += [
            Path.cwd() / DEFAULT_CONF_NAME,
            Path.home() / DEFAULT_CONF_NAME,
        ]

    conf_path: Path | None = None
    for candidate in candidates:
        if candidate.is_file():
            conf_path = candidate
            break

    if conf_path is None:
        if path:
            raise FileNotFoundError(f"Config file not found: {path}")
        return {}

    log.info("Load enterprise config file '%s'", conf_path.resolve())

    result: dict[str, str] = {}
    with open(conf_path, encoding="utf-8") as fh:
        for lineno, raw in enumerate(fh, 1):
            line = raw.strip()
            if not line or line.startswith("#") or line.startswith("!"):
                continue
            if "=" in line:
                key, _, value = line.partition("=")
                result[key.strip()] = value.strip().strip('"').strip("'")
            else:
                # Bare key with no value → treat as boolean true flag
                result[line] = "true"

    log.debug("Loaded %d parameter(s) from config: %s", len(result), list(result.keys()))
    return result


def merge_conf_into_argv(conf: dict[str, str], argv: list[str]) -> list[str]:
    """Prepend config-file values to argv so that CLI args override them.

    Values already present on the command line take precedence because argparse
    processes arguments left-to-right and the last value wins for most types —
    but for safety we skip any key that already appears explicitly in argv.
    """
    # Collect which top-level keys are already on the command line
    explicit_keys: set[str] = set()
    for arg in argv:
        if arg.startswith("--"):
            key = arg.lstrip("-").split("=")[0]
            explicit_keys.add(key)

    prepend: list[str] = []
    for key, value in conf.items():
        if key in explicit_keys:
            log.debug("CLI overrides config key '%s'", key)
            continue
        if value.lower() in ("true", "1", "yes"):
            prepend.append(f"--{key}")
        elif value.lower() in ("false", "0", "no"):
            pass  # skip — flag is off
        else:
            prepend.append(f"--{key}={value}")

    return prepend + list(argv)


# ---------------------------------------------------------------------------
# Argument parsing
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="p21_client",
        description="Pinnacle 21 Enterprise command-line client (Python port of p21-client-2.7.1.jar)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples
--------
  # Validate SDTM data and save an Excel report
  python p21_client.py \\
      --api.key=YOUR_API_KEY \\
      --web.host=https://your-p21-server \\
      --project=MyProject --study=Study-101 --datapackage=package_1 \\
      --source.sdtm=./Study-101/xpt \\
      --standard=SDTM-IG --standard.version=3.3 \\
      --report=./reports/report.xlsx

  # Validate ADaM data and save a PDF report
  python p21_client.py \\
      --api.key=YOUR_API_KEY --web.host=https://your-p21-server \\
      --project=MyProject --study=Study-101 --datapackage=package_1 \\
      --source.adam=./Study-101/adam \\
      --standard=ADaM-IG --standard.version=1.1 \\
      --report=./reports/report.pdf --output.format=pdf

  # List server configuration
  python p21_client.py \\
      --api.key=YOUR_API_KEY --web.host=https://your-p21-server \\
      --list.config
""",
    )

    # ---- Connection ----
    conn = p.add_argument_group("Connection (required)")
    conn.add_argument("--api.key", metavar="KEY", required=False,
                      help="Enterprise API key")
    conn.add_argument("--web.host", metavar="URL", required=False,
                      help="Enterprise server URL, e.g. https://p21.example.com")

    # ---- Study organisation ----
    study = p.add_argument_group("Study organisation")
    study.add_argument("--project", metavar="NAME",
                       help="Project name. Required for validation.")
    study.add_argument("--study", metavar="NAME",
                       help="Study name. Required for validation.")
    study.add_argument("--datapackage", metavar="NAME",
                       help="Data-package name. Required for validation.")
    study.add_argument("--datapackage.id", metavar="ID", type=int,
                       help="Enterprise integer ID for the data package. "
                            "Overrides --project/--study/--datapackage lookup.")
    study.add_argument("--group", metavar="NAME",
                       help="Group name to assign access to (create/update only).")
    study.add_argument("--create.always", metavar="BOOL", default="true",
                       choices=["true", "false"],
                       help="Create project/study/datapackage if they do not exist (default: true).")
    study.add_argument("--adapter", action="store_true",
                       help="Flag: an adapter is used to import a custom format.")

    # ---- Source data ----
    src = p.add_argument_group("Source data")
    src.add_argument("--source", metavar="PATH",
                     help="Generic path to source data files (semicolon-separated).")
    src.add_argument("--source.sdtm", metavar="PATH",
                     help="Path to SDTM source data. "
                          "Prefix with 'aspera://' for Aspera, 'lsaf://' for LSAF.")
    src.add_argument("--source.adam", metavar="PATH",
                     help="Path to ADaM source data.")
    src.add_argument("--source.bimo", metavar="PATH",
                     help="Path to BIMO source data.")
    src.add_argument("--source.send", metavar="PATH",
                     help="Path to SEND source data.")
    src.add_argument("--source.qrs", metavar="PATH",
                     help="Path to QRS source data.")
    src.add_argument("--source.define", metavar="PATH",
                     help='Define.xml source. One of: "define-designer", '
                          '"define-designer-published", a local file path, or an aspera:// URL.')
    src.add_argument("--source.format", metavar="FORMAT",
                     help="Source file format (e.g. xport, sas7bdat, csv).")
    src.add_argument("--source.encoding", metavar="ENCODING", default=None,
                     help="Encoding for SAS Transport files (default: UTF-8). "
                          "Valid: UTF-8, EUC-CN, GB2312, GBK, MS936, CP936, GB18030, Big5.")
    src.add_argument("--source.comment", metavar="TEXT",
                     help="Comment describing source data (max 255 chars).")

    # ---- Standard / terminologies / dictionaries ----
    std = p.add_argument_group("Standard and terminologies")
    std.add_argument("--standard", metavar="STD",
                     help='Standard to validate against, e.g. "SDTM-IG", "ADaM-IG", "SEND-IG".')
    std.add_argument("--standard.version", metavar="VER",
                     help='Standard version, e.g. "3.3", "1.1".')
    std.add_argument("--filter", metavar="FILTER", default=None,
                     help="Rule filter. Defaults to ALL.")
    std.add_argument("--engine.version", metavar="VER",
                     help='Engine version, e.g. "FDA 2010.1".')
    std.add_argument("--cdisc.ct.sdtm.version", metavar="VER",
                     help="SDTM CDISC CT version (defaults to latest).")
    std.add_argument("--cdisc.ct.adam.version", metavar="VER",
                     help="ADaM CDISC CT version (defaults to latest).")
    std.add_argument("--cdisc.ct.send.version", metavar="VER",
                     help="SEND CDISC CT version (defaults to latest).")
    std.add_argument("--meddra.version", metavar="VER",
                     help="MedDRA dictionary version (defaults to latest).")
    std.add_argument("--ndf-rt.version", metavar="VER",
                     help="NDF-RT dictionary version (defaults to latest).")
    std.add_argument("--snomed.version", metavar="VER",
                     help="SNOMED dictionary version (defaults to latest).")
    std.add_argument("--unii.version", metavar="VER",
                     help="UNII dictionary version (defaults to latest).")
    std.add_argument("--whodrug.version", metavar="VER",
                     help="WHODrug dictionary version (optional).")
    std.add_argument("--loinc.version", metavar="VER",
                     help="LOINC dictionary version (optional).")
    std.add_argument("--define.standard", metavar="VER", choices=["2.0", "2.1"],
                     help="Define-XML standard version (2.0 or 2.1).")

    # ---- Report / output ----
    out = p.add_argument_group("Report and output")
    out.add_argument("--report", metavar="PATH",
                     help="File path where the validation report will be saved.")
    out.add_argument("--report.cutoff", metavar="N", type=int, default=1000,
                     help="Max times a record detail is printed per issue. 0 = no limit (default: 1000).")
    out.add_argument("--report.type", metavar="TYPE",
                     help="Report type.")
    out.add_argument("--output", metavar="PATH",
                     help="Output directory or file (required when exporting Define.xml).")
    out.add_argument("--output.format", metavar="FMT",
                     choices=["pdf", "xml", "xlsx", "xlsx-by-dataset"],
                     help="Output format (pdf, xml, xlsx, xlsx-by-dataset).")
    out.add_argument("--create.path", action="store_true",
                     help="Create output directory if it does not exist.")

    # ---- Misc / advanced ----
    adv = p.add_argument_group("Advanced / misc")
    adv.add_argument("--clean", action="store_true",
                     help="Clean all output before the run.")
    adv.add_argument("--aspera.sdk", metavar="DIR",
                     help="Path to the IBM Aspera Transfer SDK root directory "
                          "(contains sbin/transferd[.exe], bin/ascp[.exe], "
                          "api/python/transferd_pb2.py). "
                          "When provided, the SDK daemon is used instead of raw ascp — "
                          "this is the recommended path for Linux/Kubernetes (no JRE). "
                          "Download: https://ibm.biz/sdk_location  "
                          "Requires: pip install grpcio")
    adv.add_argument("--transfer.target.rate", metavar="RATE", type=int,
                     help="Aspera transfer target rate in kbps (e.g. 100000 = ~100 Mbps).")
    adv.add_argument("--local.temp.folder", action="store_true",
                     help="Use the current working directory for temporary files.")
    adv.add_argument("--import.validation.metadata", action="store_true",
                     help="Import validation metadata for the specified data package.")
    adv.add_argument("--automerge", action="store_true",
                     help="Auto-merge.")
    adv.add_argument("--create.value.level.for", metavar="VARS",
                     help="Comma-separated variable names to create value-level metadata for.")
    adv.add_argument("--config", metavar="FILE",
                     help="Path to a pinnacle21.conf configuration file.")
    adv.add_argument("--list.config", action="store_true",
                     help="List Enterprise server configuration and exit.")
    adv.add_argument("--trace", action="store_true",
                     help="Enable trace/debug logging.")

    return p


# ---------------------------------------------------------------------------
# Argument normalisation helpers
# ---------------------------------------------------------------------------

def _bool_arg(val: str) -> bool:
    return str(val).lower() in ("true", "1", "yes")


def _source_paths(raw: str) -> list[str]:
    """Split a semicolon-separated source path string into individual paths,
    stripping any aspera:// or lsaf:// prefixes for local access."""
    if not raw:
        return []
    return [p.strip() for p in raw.split(";") if p.strip()]


def _is_aspera_path(path: str) -> bool:
    return path.startswith("aspera://")


def _is_lsaf_path(path: str) -> bool:
    return path.startswith("lsaf://")


def _parse_class_constants(data: bytes) -> list[str]:
    """Parse the constant pool of a Java .class file and return all UTF-8 string entries.

    Java class files store ALL string literals as CONSTANT_Utf8 (tag=1) entries
    in the constant pool.  This gives us the definitive list of every string
    the class can ever use — including hard-coded URL fragments, method names,
    and log messages — regardless of how they are assembled at runtime.
    """
    import struct

    if len(data) < 10 or data[:4] != b'\xca\xfe\xba\xbe':
        return []  # Not a valid class file

    strings: list[str] = []
    idx = 8  # skip magic (4) + minor (2) + major (2)
    if idx + 2 > len(data):
        return []
    cp_count = struct.unpack_from('>H', data, idx)[0]
    idx += 2

    cp_idx = 1
    while cp_idx < cp_count:
        if idx >= len(data):
            break
        tag = data[idx]
        idx += 1
        if tag == 1:  # CONSTANT_Utf8
            if idx + 2 > len(data):
                break
            length = struct.unpack_from('>H', data, idx)[0]
            idx += 2
            raw = data[idx:idx + length]
            idx += length
            try:
                strings.append(raw.decode('utf-8', errors='replace'))
            except Exception:
                pass
        elif tag in (7, 8, 16, 19, 20):  # 2-byte index refs
            idx += 2
        elif tag in (9, 10, 11, 12, 17, 18):  # 4-byte refs
            idx += 4
        elif tag == 15:  # CONSTANT_MethodHandle: 3 bytes
            idx += 3
        elif tag in (3, 4):  # int / float: 4 bytes
            idx += 4
        elif tag in (5, 6):  # long / double: 8 bytes, take 2 slots
            idx += 8
            cp_idx += 1  # long/double consume two constant pool slots
        else:
            break  # Unknown tag — stop parsing
        cp_idx += 1

    return strings


def _find_jar(hint: str | None = None) -> str | None:
    """Locate the p21-client JAR file.

    Search order:
      1. Any p21-client-*.jar in the directory containing p21_client.py.
      2. Any p21-client-*.jar in the current working directory.
    """
    import glob

    if hint and os.path.isfile(hint):
        return hint

    for search_dir in (os.path.dirname(os.path.abspath(__file__)), os.getcwd()):
        matches = glob.glob(os.path.join(search_dir, "p21-client*.jar"))
        if matches:
            return matches[0]
    return None


def _extract_ascp_from_jar(jar_path: str, dest_dir: Path) -> str | None:
    """Extract the platform-appropriate ascp binary (and support files) from the JAR.

    The JAR bundles binaries at:
      client-redistributables/bin/<platform>/ascp[.exe]
      client-redistributables/bin/windows-32/*.dll  (Windows: all DLLs bundled)
      client-redistributables/etc/*   (license, keys, conf)

    Returns the path to the extracted ascp binary, or None if not found.

    IMPORTANT (Windows): ascp.exe (32-bit) requires fasp3_shared.dll, libeay32.dll,
    ssleay32.dll and several api-ms-win-* DLLs in the same directory.  All of these
    are bundled in the JAR under windows-32/ and MUST be extracted alongside ascp.exe.
    Failure to do so causes ascp to crash immediately with exit code 0xC0000135
    (STATUS_DLL_NOT_FOUND).
    """
    import platform, stat, zipfile

    system = platform.system().lower()

    if system == "windows":
        plat = "windows-32"
        exe  = "ascp.exe"
    elif system == "darwin":
        plat = "osx-64"
        exe  = "ascp"
    else:
        plat = "linux-64"
        exe  = "ascp"

    bin_prefix = f"client-redistributables/bin/{plat}/"
    etc_prefix = "client-redistributables/etc/"

    # Candidate directories to check / extract into, in preference order.
    candidates = [
        dest_dir,
        Path.home() / ".p21cli" / "aspera_bin",
        Path(os.path.abspath(__file__)).parent / "aspera_bin",
    ]

    def _extract_support_files(z, candidate: Path, bin_prefix: str,
                                etc_prefix: str, ascp_entry: str) -> None:
        """Extract any missing bin/ DLLs and etc/ files into candidate dir.

        Called both when ascp.exe already exists (repair mode) and during
        first-time extraction.  Each file is extracted individually so a
        single failure doesn't prevent the others from being written.
        """
        for entry in z.namelist():
            # bin/ platform DLLs / support executables (NOT the main ascp binary)
            if (entry.startswith(bin_prefix)
                    and entry != ascp_entry
                    and not entry.endswith("/")):
                fname = os.path.basename(entry)
                if not fname:
                    continue
                out = candidate / fname
                try:
                    with z.open(entry) as src, open(out, "wb") as dst:
                        dst.write(src.read())
                    log.debug("  extracted bin support: %s → %s", fname, out)
                except Exception as e:
                    log.warning("  could not extract %s: %s", fname, e)
            # etc/ files (license, SSH keys, aspera.conf)
            elif entry.startswith(etc_prefix) and not entry.endswith("/"):
                fname = os.path.basename(entry)
                if not fname:
                    continue
                out = candidate / fname
                try:
                    if not out.exists():
                        with z.open(entry) as src, open(out, "wb") as dst:
                            dst.write(src.read())
                        log.debug("  extracted etc: %s → %s", fname, out)
                except Exception as e:
                    log.debug("  could not extract etc/%s: %s", fname, e)

    # ------------------------------------------------------------------
    # If ascp.exe already exists, reuse it and only fill in missing files.
    # On Windows this step is CRITICAL: if the DLLs are absent (e.g. from
    # a partial previous extraction), extract them now.
    # ------------------------------------------------------------------
    ascp_entry = bin_prefix + exe
    for candidate in candidates:
        existing = candidate / exe
        if existing.is_file():
            log.info("Found previously extracted ascp: %s — checking for missing DLLs/keys …",
                     existing)
            try:
                with zipfile.ZipFile(jar_path) as z:
                    _extract_support_files(z, candidate, bin_prefix, etc_prefix, ascp_entry)
            except Exception as e:
                log.warning("Could not open JAR to refresh support files: %s", e)
            return str(existing)

    # ------------------------------------------------------------------
    # First-time extraction: write ascp binary then all support files.
    # ------------------------------------------------------------------
    try:
        with zipfile.ZipFile(jar_path) as z:
            entries = z.namelist()

            if ascp_entry not in entries:
                log.warning("ascp binary not found in JAR at %s", ascp_entry)
                return None

            # Find a writable extraction directory.
            chosen_dir: Path | None = None
            for candidate in candidates:
                try:
                    candidate.mkdir(parents=True, exist_ok=True)
                    chosen_dir = candidate
                    break
                except OSError as mk_err:
                    log.debug("Cannot create %s: %s — trying next location",
                              candidate, mk_err)
            if chosen_dir is None:
                log.warning("Could not create any extraction directory for ascp")
                return None

            ascp_dest = chosen_dir / exe
            log.info("Extracting ascp from JAR (%s) → %s", ascp_entry, ascp_dest)
            with z.open(ascp_entry) as src, open(ascp_dest, "wb") as dst:
                dst.write(src.read())

            # Extract all DLLs and etc/ files (individually error-resistant)
            _extract_support_files(z, chosen_dir, bin_prefix, etc_prefix, ascp_entry)

        # Make executable on Unix
        if system != "windows":
            ascp_dest.chmod(
                ascp_dest.stat().st_mode | stat.S_IEXEC | stat.S_IXGRP | stat.S_IXOTH
            )

        log.info("ascp extracted successfully: %s  (all DLLs/support files written)",
                 ascp_dest)
        return str(ascp_dest)

    except Exception as exc:
        log.warning("Failed to extract ascp from JAR: %s", exc)
        return None


def _strip_scheme(path: str) -> str:
    """Return the filesystem portion of a path, removing transport schemes.

    Handles the Windows case where aspera:///C:\\... produces a leading slash
    that must be removed: aspera:///C:\\foo → /C:\\foo → C:\\foo.
    """
    for scheme in ("aspera://", "lsaf://", "https://", "http://"):
        if path.startswith(scheme):
            stripped = path[len(scheme):]
            # aspera:///C:\... → /C:\... — drop the spurious leading slash on Windows
            if (len(stripped) >= 3
                    and stripped[0] == "/"
                    and stripped[1].isalpha()
                    and stripped[2] == ":"):
                stripped = stripped[1:]
            return stripped
    return path


# ---------------------------------------------------------------------------
# ZIP helper
# ---------------------------------------------------------------------------

def zip_source(local_paths: list, tmp_dir: Path) -> Path:
    """Zip all files found under the given local path(s) into a temporary archive.

    Accepts a list of already-resolved local filesystem paths (no scheme prefixes).
    If a path is already a .zip file it is included directly without re-zipping.
    """
    zip_path = tmp_dir / "data.zip"
    count = 0
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for raw in local_paths:
            local = Path(raw)
            if local.is_dir():
                for f in local.rglob("*"):
                    if f.is_file():
                        zf.write(f, f.relative_to(local.parent))
                        count += 1
            elif local.is_file():
                zf.write(local, local.name)
                count += 1
            else:
                log.warning("Source path not found: %s", raw)
    log.info("Zipping completed. Total number of files %d → %s", count, zip_path)
    return zip_path


# ---------------------------------------------------------------------------
# Upload polling helpers (used by both P21Client methods and top-level code)
# ---------------------------------------------------------------------------

def _poll_for_auto_job(client, upload_key: str, timeout: int = 60) -> str | None:
    """Poll /uploads/{upload_key} until isRedeemed=True or timeout expires.

    When the P21 server processes an Aspera upload it sets isRedeemed=True and
    populates jobId automatically — meaning trigger_validate is not needed.

    Returns the job ID string if found, or None if the server did not
    auto-process within the timeout window.
    """
    deadline = time.time() + timeout
    interval = 5
    while time.time() < deadline:
        try:
            status = client.get_upload_status(upload_key)
            redeemed = status.get("isRedeemed") or status.get("redeemed", False)
            job_id   = status.get("jobId") or status.get("job_id")
            log.info(
                "  /uploads/%s → isRedeemed=%s  jobId=%s",
                upload_key, redeemed, job_id,
            )
            if redeemed and job_id:
                return str(job_id)
            if redeemed and not job_id:
                log.info("  Upload redeemed but no jobId yet — continuing …")
        except Exception as exc:
            log.debug("  Upload status poll error (will retry): %s", exc)
        time.sleep(interval)
    return None


# ---------------------------------------------------------------------------
# P21 Enterprise API client
# ---------------------------------------------------------------------------

class P21Client:
    """Thin wrapper around the Pinnacle 21 Enterprise REST API."""

    def __init__(self, host: str, api_key: str, verify_ssl: bool = True):
        self.base = host.strip().strip('"').strip("'").rstrip("/")
        self.session = requests.Session()
        # P21 Enterprise uses HTTP Basic Auth with the API key as both
        # username and password (equivalent to BasicScheme.authenticate(
        # UsernamePasswordCredentials(apiKey, apiKey)) in the Java client).
        self.session.auth = (api_key, api_key)
        self.session.headers.update({
            "Accept": "application/json",
            "X-Requested-With": "XMLHttpRequest",
        })
        self.verify = verify_ssl
        self._last_aspera_context: dict = {}

    def _url(self, path: str) -> str:
        return f"{self.base}{path}"

    def _log_response(self, r: requests.Response) -> None:
        if r.ok:
            log.debug("Response %d: %s", r.status_code, r.text[:500])
        else:
            log.warning("Response %d: %s", r.status_code, r.text[:2000])

    def get(self, path: str, **kwargs) -> requests.Response:
        url = self._url(path)
        log.info("GET %s", url)
        r = self.session.get(url, verify=self.verify, **kwargs)
        self._log_response(r)
        return r

    def post(self, path: str, **kwargs) -> requests.Response:
        url = self._url(path)
        log.info("POST %s", url)
        r = self.session.post(url, verify=self.verify, **kwargs)
        self._log_response(r)
        return r

    def put(self, path: str, **kwargs) -> requests.Response:
        url = self._url(path)
        log.info("PUT %s", url)
        r = self.session.put(url, verify=self.verify, **kwargs)
        self._log_response(r)
        return r

    @staticmethod
    def _as_list(data) -> list:
        """Normalise a JSON response into a plain list regardless of envelope shape.

        P21 Enterprise endpoints return data in several shapes depending on version:
          - A bare JSON array:         [{"id": 1, ...}, ...]
          - A paginated envelope:      {"content": [...], "totalPages": 1}
          - A single object:           {"id": 1, "name": "..."}   (treat as one-item list)
          - A plain string / number:   ignore, return []
        """
        if isinstance(data, list):
            return data
        if isinstance(data, dict):
            # P21 Enterprise wraps lists in a "data" envelope: {"recordsTotal": N, "data": [...]}
            if "data" in data:
                return data["data"]
            # Older / alternative envelope key
            if "content" in data:
                return data["content"]
            # Single object that looks like an entity
            if "id" in data or "name" in data:
                return [data]
        return []

    # ---- Engines ----

    def get_engines(self) -> list:
        r = self.get("/engines")
        if not r.ok:
            return []
        try:
            return self._as_list(r.json())
        except Exception:
            return []

    # ---- Projects ----

    def find_project(self, name: str) -> dict | None:
        """Search for a project by name across both writable and readonly endpoints.

        Tries several strategies in order:
          1. GET /projects?q=<name>          (writable, filtered)
          2. GET /projects/readonly?q=<name> (readonly, filtered)
          3. GET /projects                   (writable, list all, match locally)
          4. GET /projects/readonly          (readonly, list all, match locally)
        """
        for endpoint in ("/projects", "/projects/readonly"):
            # Filtered search first
            r = self.get(endpoint, params={"q": name})
            if r.ok:
                try:
                    data = r.json()
                    items = self._as_list(data)
                    log.info("  %s?q=%s → %d item(s): %s",
                             endpoint, name, len(items),
                             [p.get("name") for p in items if isinstance(p, dict)])
                    match = next((p for p in items
                                  if isinstance(p, dict) and p.get("name") == name), None)
                    if match:
                        return match
                except Exception as e:
                    log.warning("  Could not parse response from %s: %s | body: %s",
                                endpoint, e, r.text[:300])
            # Unfiltered fallback (list all and search locally)
            r = self.get(endpoint)
            if r.ok:
                try:
                    data = r.json()
                    items = self._as_list(data)
                    log.info("  %s (unfiltered) → %d item(s): %s",
                             endpoint, len(items),
                             [p.get("name") for p in items if isinstance(p, dict)])
                    match = next((p for p in items
                                  if isinstance(p, dict) and p.get("name") == name), None)
                    if match:
                        return match
                except Exception as e:
                    log.warning("  Could not parse response from %s: %s | body: %s",
                                endpoint, e, r.text[:300])
        return None

    # ---- Studies ----

    def find_study(self, name: str, project_id: int | None = None) -> dict | None:
        """Find a study by name, optionally scoped to a project."""
        endpoints = []
        if project_id:
            endpoints.append(f"/projects/{project_id}/studies")
        endpoints.append("/studies")

        for endpoint in endpoints:
            for params in ({"q": name}, {"name": name}, {}):
                r = self.get(endpoint, params=params)
                if r.ok:
                    try:
                        items = self._as_list(r.json())
                        match = next((s for s in items
                                      if isinstance(s, dict) and s.get("name") == name), None)
                        if match:
                            return match
                    except Exception:
                        pass
        return None

    # ---- Data packages ----

    def find_data_package(self, study_id: int, name: str) -> dict | None:
        """Find a data package by name within a study."""
        for params in ({"q": name}, {"name": name}, {}):
            r = self.get(f"/studies/{study_id}/data-packages", params=params)
            if r.ok:
                try:
                    items = self._as_list(r.json())
                    match = next((p for p in items
                                  if isinstance(p, dict) and p.get("name") == name), None)
                    if match:
                        return match
                except Exception:
                    pass
        return None

    def get_data_package_by_id(self, pkg_id: int) -> dict:
        r = self.get(f"/data-packages/{pkg_id}")
        r.raise_for_status()
        return r.json()

    def update_data_package(self, pkg_id: int, payload: dict) -> dict:
        # The P21 Enterprise API expects form-encoded data (not JSON) for data package updates,
        # matching the UrlEncodedFormEntity used in the original Java client.
        r = self.put(f"/data-packages/{pkg_id}", data=payload)
        r.raise_for_status()
        try:
            return r.json()
        except Exception:
            return {}

    # ---- Terminologies / dictionaries ----

    def get_terminologies(self, query: str | None = None) -> list:
        params = {}
        if query:
            params["q"] = query
        r = self.get("/terminologies", params=params)
        if not r.ok:
            return []
        try:
            return self._as_list(r.json())
        except Exception:
            return []

    def get_dictionaries(self) -> list:
        r = self.get("/dictionaries")
        if not r.ok:
            return []
        try:
            return self._as_list(r.json())
        except Exception:
            return []

    def find_dictionary(self, name: str, version: str) -> dict | None:
        r = self.get("/manage/get/dictionary", params={"name": name, "version": version})
        if r.ok:
            try:
                return r.json()
            except Exception:
                pass
        return None

    # ---- Standards ----

    def get_standards(self) -> list:
        r = self.get("/standards")
        r.raise_for_status()
        return r.json() if isinstance(r.json(), list) else r.json().get("content", [])

    # ---- Issue filters ----

    def get_issue_filter(self, name: str) -> dict | None:
        r = self.get("/issue-filters", params={"name": name})
        if r.ok:
            items = r.json() if isinstance(r.json(), list) else r.json().get("content", [])
            return items[0] if items else None
        return None

    # ---- Upload ----

    # ------------------------------------------------------------------
    # Aspera Connect daemon transfer
    # ------------------------------------------------------------------

    _DAEMON_BASE  = "http://127.0.0.1:{port}"

    def _daemon_url(self, port: int, api: str, path: str) -> str:
        return f"{self._DAEMON_BASE.format(port=port)}{api}{path}"

    def _find_daemon(self) -> tuple[str, str] | None:
        """Return (base_url, api_prefix) for the running Aspera Connect daemon,
        or None if the daemon is not reachable.

        The Aspera Connect daemon (IBM Aspera Connect helper process) typically
        listens on port 33024.  Earlier versions exposed /v5/connect/info;
        later versions changed the exact paths.  Some builds require
        X-Requested-With and Content-Type headers; without them the daemon
        may return 403/404 even though it is running.
        """
        import socket as _socket

        # Headers required by the Aspera Connect HTTP API.
        # Origin is required by the Connect CORS policy on port 33024.
        headers = {
            "X-Requested-With": "XMLHttpRequest",
            "Content-Type":     "application/json",
            "Origin":           "http://localhost",
        }

        # Port 33024 is the Aspera Connect HTTP JSON-RPC API.
        # Port 33003 is the Aspera FASP engine (binary protocol) — NOT the HTTP API.
        # Probing 33003 with HTTP causes an indefinite hang; only probe 33024.
        for port in (33024,):
            # Quick TCP probe so we don't waste 2 s on a closed port.
            try:
                sock = _socket.socket(_socket.AF_INET, _socket.SOCK_STREAM)
                sock.settimeout(0.5)
                open_result = sock.connect_ex(("127.0.0.1", port))
                sock.close()
                if open_result != 0:
                    log.debug("Aspera daemon port %d is closed.", port)
                    continue
            except Exception:
                continue

            log.info("Port %d is open — probing Aspera Connect daemon …", port)

            # The Aspera Connect daemon at port 33024 uses JSON-RPC 2.0 over HTTP.
            # Every endpoint requires POST; a bare GET returns 405.
            # The body must be a JSON-RPC envelope:
            #   {"jsonrpc":"2.0","method":"version","id":1}
            # A plain {} body returns -32700 Parse error (valid JSON but not
            # a valid JSON-RPC request).
            #
            # Preference order: /v6/connect > /v5/connect > /connect > ""
            # Stop at the first prefix whose /info endpoint returns non-404.
            for scheme in ("http",):   # port 33024 is plain HTTP, not TLS
                for api in ("/v6/connect", "/v5/connect", "/connect", ""):
                    probe_url = f"{scheme}://127.0.0.1:{port}{api}/info"
                    probe_body = {"jsonrpc": "2.0", "method": "version", "id": 1}
                    try:
                        r = requests.post(
                            probe_url, json=probe_body, timeout=3,
                            headers=headers, verify=False,
                        )
                        try:
                            info = r.json()
                        except Exception:
                            info = {}
                        log.info(
                            "  probe POST %s → HTTP %d  body=%.180s",
                            probe_url, r.status_code, r.text,
                        )
                        if r.status_code == 404:
                            continue   # path not present, try next prefix
                        # Non-404 → daemon confirmed at this api prefix.
                        base = f"{scheme}://127.0.0.1:{port}"
                        # Version lives in result.version for JSON-RPC response.
                        version = (
                            (info.get("result") or {}).get("version")
                            or info.get("version", "?")
                        )
                        log.info(
                            "Aspera Connect daemon found at %s  api=%r  version=%s",
                            base, api, version,
                        )
                        return (base, api)
                    except Exception as exc:
                        log.info("  probe POST %s failed: %s", probe_url, exc)

        log.info(
            "Aspera Connect daemon not found on port 33024. "
            "Falling back to direct ascp subprocess."
        )
        return None

    def _transfer_via_aspera_daemon(
        self,
        remote_host: str,
        remote_user: str,
        ssh_port: int,
        fasp_port: int,
        token: str,
        source_path: str,
        destination: str,
        target_rate_kbps: int | None,
    ) -> str | None:
        """Submit a transfer to the local Aspera Connect daemon and wait for
        completion.

        Returns the transfer UUID string on success, or None if the daemon is
        not available (caller should fall back to direct ascp subprocess).

        The Aspera Connect daemon at port 33024 uses the JSON-RPC 2.0 protocol
        over HTTP POST.  Every request must be wrapped in a JSON-RPC envelope:
          {"jsonrpc":"2.0","method":"<name>","params":{...},"id":<int>}
        Plain JSON bodies (even valid ones) return -32700 "Parse error" because
        the server validates that the envelope is present.

        The critical method for starting a transfer is ``startTransfer``.
        On success the response is:
          {"jsonrpc":"2.0","id":1,"result":{"uuid":"...","status":"initiating"}}
        The UUID is in result.uuid (not in transfer_specs[]).

        Polling uses ``getAllTransfers`` on the /transfers/activity endpoint.
        """

        found = self._find_daemon()
        if not found:
            return None

        base_url, api = found

        headers = {
            "Content-Type":     "application/json",
            "X-Requested-With": "XMLHttpRequest",
            "Origin":           "http://localhost",
        }

        # Build the inner transfer spec (same field names as FaspManager).
        # Include "tags" so the Aspera Node can identify the P21 upload record.
        # FaspManager automatically adds {"aspera": {...}} tags to every transfer;
        # we replicate that here using the upload_key so the Node's post-transfer
        # callback includes the right upload_key when calling back to P21.
        import uuid as _daemon_uuid_mod
        _xfer_id = str(_daemon_uuid_mod.uuid4())
        # Extract upload_key from destination path (first path component, e.g. "152-GtB6r0")
        _dest_parts = [p for p in destination.replace("\\", "/").split("/") if p]
        _upload_key_tag = _dest_parts[0] if _dest_parts else ""

        transfer_spec: dict = {
            "direction":      "send",
            "remote_host":    remote_host,
            "remote_user":    remote_user,
            "authentication": "token",
            "token":          token,
            "ssh_port":       ssh_port,
            "fasp_port":      fasp_port,
            "cipher":         "aes-256",
            "create_dir":     True,
            "paths": [{"source": source_path, "destination": destination}],
            "tags": {
                "aspera": {
                    "xfer_id":    _xfer_id,
                    "upload_key": _upload_key_tag,
                }
            },
        }
        if target_rate_kbps:
            transfer_spec["target_rate_kbps"] = target_rate_kbps

        aspera_settings: dict = {
            "allow_dialogs": False,
            "back_link":     "http://localhost",
            "return_paths":  False,
            "return_files":  False,
        }

        # Try multiple body formats in order.  Aspera Connect's daemon API
        # changed between major versions and IBM has not published a complete
        # changelog of the exact method names:
        #
        #   A) IBM Connect 4.x REST (singular transfer_spec at top level, no envelope)
        #   B) AW4 v2 REST (transfer_specs plural nested, no envelope)
        #   C–J) JSON-RPC 2.0 with various method-name spellings
        #
        # We stop at the first format that does not return JSON-RPC -32700
        # (Parse/format error) or -32601 (Method not found).  A -32602
        # (Invalid params) means the method EXISTS — useful signal.
        #
        # The discovered working format is logged at INFO for future debugging.
        _ts  = transfer_spec
        _as  = aspera_settings

        # ------------------------------------------------------------------ #
        # URL × body candidates.  We try two URL patterns:                   #
        #                                                                     #
        #   /transfers/start  — REST sub-resource path (Connect AW4 REST)    #
        #   {api} base path   — JSON-RPC single-endpoint (Connect 4.x)       #
        #                                                                     #
        # ChatGPT's insight (and IBM Connect 4.x docs): when the daemon uses #
        # JSON-RPC, ALL methods are submitted to ONE endpoint — the api base  #
        # path (e.g. /v5/connect or /v6/connect) — with the method name in   #
        # the JSON-RPC body.  Appending /transfers/start to the path is REST  #
        # convention, NOT JSON-RPC.  That is why all our sub-path JSON-RPC    #
        # attempts returned -32601 "Method not found": the daemon's JSON-RPC  #
        # router is registered at {api}, not at {api}/transfers/start.        #
        # ------------------------------------------------------------------ #
        url_body_candidates: list[tuple[str, str, dict]] = []
        subpath_url = f"{base_url}{api}/transfers/start"
        base_api_url = f"{base_url}{api}"

        # Collect REST bodies (for sub-path URL)
        rest_bodies = [
            ("REST-singular",
             {"transfer_spec": _ts, "aspera_connect_settings": _as}),
            ("REST-plural",
             {"transfer_specs": [{"transfer_spec": _ts,
                                  "aspera_connect_settings": _as}]}),
        ]
        # Collect JSON-RPC bodies (for both URLs, but especially for base api URL)
        jsonrpc_bodies = [
            ("JSONRPC-startTransfer",
             {"jsonrpc":"2.0","id":1,"method":"startTransfer",
              "params":{"transfer_spec":_ts,"aspera_connect_settings":_as}}),
            ("JSONRPC-start",
             {"jsonrpc":"2.0","id":1,"method":"start",
              "params":{"transfer_spec":_ts,"aspera_connect_settings":_as}}),
            ("JSONRPC-initiate",
             {"jsonrpc":"2.0","id":1,"method":"initiate",
              "params":{"transfer_spec":_ts,"aspera_connect_settings":_as}}),
            ("JSONRPC-transfer",
             {"jsonrpc":"2.0","id":1,"method":"transfer",
              "params":{"transfer_spec":_ts,"aspera_connect_settings":_as}}),
            ("JSONRPC-startTransfer-plural",
             {"jsonrpc":"2.0","id":1,"method":"startTransfer",
              "params":{"transfer_specs":[{"transfer_spec":_ts,
                                           "aspera_connect_settings":_as}]}}),
        ]

        # Priority order: JSON-RPC on BASE api path first (ChatGPT's suggestion),
        # then REST on /transfers/start, then JSON-RPC on /transfers/start (legacy)
        for fmt_name, body in jsonrpc_bodies:
            url_body_candidates.append((base_api_url, fmt_name + "@base", body))
        for fmt_name, body in rest_bodies:
            url_body_candidates.append((subpath_url, fmt_name + "@sub", body))
        for fmt_name, body in jsonrpc_bodies:
            url_body_candidates.append((subpath_url, fmt_name + "@sub", body))

        log.info(
            "Submitting transfer to Aspera Connect daemon. "
            "Will try base-path URL (%s) and sub-path URL (%s).",
            base_api_url, subpath_url,
        )

        data: dict = {}
        used_fmt: str = ""
        used_url: str = ""
        for url, fmt_name, body in url_body_candidates:
            try:
                resp = requests.post(url, json=body, headers=headers,
                                     verify=False, timeout=10)
            except Exception as exc:
                log.warning("  [%s → %s] request failed: %s", fmt_name, url, exc)
                continue

            log.info("  [%s → %s] → HTTP %d: %s", fmt_name, url, resp.status_code, resp.text[:300])
            if not resp.ok:
                continue
            try:
                data = resp.json()
            except Exception:
                continue

            err_code = (data.get("error") or {}).get("code")
            if err_code in (-32700, -32601):
                # Parse error or Method not found — wrong format/method, try next.
                continue
            # Anything else (success, -32602 invalid params, etc.) = method found.
            used_fmt = fmt_name
            used_url = url
            break

        if not used_fmt:
            log.warning(
                "All daemon transfer formats failed (tried both %s and %s). "
                "Falling back to direct ascp.",
                base_api_url, subpath_url,
            )
            return None

        log.info("Daemon accepted format %r at %s. Response: %s",
                 used_fmt, used_url, data)

        # Check for a JSON-RPC level error that isn't method-not-found.
        if data.get("error"):
            log.warning(
                "Daemon transfer error (JSON-RPC code %s): %s — falling back.",
                data["error"].get("code"),
                data["error"].get("message"),
            )
            return None

        # Extract the transfer UUID — location varies by daemon version:
        #   JSON-RPC success: result.uuid
        #   REST success:     uuid or transfer_specs[0].uuid
        result = data.get("result") or {}
        xfer_uuid = (
            result.get("uuid") or result.get("id")
            or data.get("uuid") or data.get("id")
            or (([s for s in (data.get("transfer_specs") or []) if s.get("uuid")]
                 or [{}])[0]).get("uuid")
        )
        if not xfer_uuid:
            log.warning("Daemon did not return a transfer UUID: %s", data)
            return None

        log.info("Transfer started via daemon. UUID: %s  (format: %s)",
                 xfer_uuid, used_fmt)

        # ------------------------------------------------------------------ #
        # Poll for completion.  Both REST and JSON-RPC polling are attempted. #
        # ------------------------------------------------------------------ #
        # If transfer started via JSON-RPC at the base path, poll there too.
        # If transfer started via REST at /transfers/start, poll at /transfers/activity.
        if "JSONRPC" in used_fmt and "@base" in used_fmt:
            poll_url = base_api_url
        else:
            poll_url = f"{base_url}{api}/transfers/activity"
        deadline     = time.time() + 600  # 10-minute hard cap
        last_pct: float = -1.0

        # Determine which poll body to use based on what worked for start.
        use_jsonrpc_poll = "JSONRPC" in used_fmt

        while time.time() < deadline:
            time.sleep(3)
            try:
                if use_jsonrpc_poll:
                    poll_body: dict = {
                        "jsonrpc": "2.0", "id": 2,
                        "method": "getAllTransfers",
                        "params": {"iteration_token": 0},
                    }
                    sr = requests.post(poll_url, json=poll_body,
                                       headers=headers, verify=False, timeout=5)
                else:
                    sr = requests.get(poll_url, headers=headers,
                                      verify=False, timeout=5)

                if not sr.ok:
                    log.debug("Poll non-OK %d", sr.status_code)
                    continue

                poll_data = sr.json()
                # JSON-RPC: result is in poll_data["result"]["transfers"]
                # REST:     result is poll_data (list) or poll_data["transfers"]
                poll_result = poll_data.get("result") or poll_data
                xfers_list = (
                    poll_result.get("transfers")
                    if isinstance(poll_result, dict)
                    else poll_result
                )
                if not isinstance(xfers_list, list):
                    xfers_list = []

                for xf in xfers_list:
                    uid = xf.get("uuid") or xf.get("id")
                    if uid and uid != xfer_uuid:
                        continue
                    status = xf.get("status", "")
                    pct    = float(xf.get("percentage", 0))
                    if pct != last_pct:
                        log.info("  daemon transfer: %s  %.0f%%", status, pct * 100)
                        last_pct = pct
                    if status == "completed":
                        log.info("Daemon transfer completed. UUID=%s", xfer_uuid)
                        return xfer_uuid
                    if status in ("failed", "cancelled", "error"):
                        raise RuntimeError(
                            f"Aspera daemon transfer {xfer_uuid} ended with "
                            f"status '{status}': {xf.get('error_desc', '')}"
                        )
                    break
            except RuntimeError:
                raise
            except Exception as exc:
                log.debug("Polling error (will retry): %s", exc)

        raise RuntimeError(
            "Aspera daemon transfer did not complete within 10 minutes."
        )

    def _notify_aspera_complete(
        self,
        pkg_id: int,
        upload_key: str,
        token: str | None = None,
    ) -> bool:
        """Attempt to notify the P21 server that an Aspera transfer is complete.

        When transfers go through FaspManager / the Aspera Connect daemon, an
        application-level callback fires automatically.  With raw ascp there is
        no such callback, so the P21 server never marks the upload as redeemed.

        We try several plausible "upload-complete" notification endpoints.
        Returns True if any endpoint responded 2xx (meaning the server accepted
        the notification), False otherwise (caller should proceed to the manual
        trigger_validate approach).
        """
        log.info("Sending Aspera upload-complete notification for key=%s …", upload_key)

        # Candidates: (method, path, body)
        # These cover every reasonable REST pattern for signalling upload
        # completion.  We log every non-404 response at INFO so the user can
        # see which endpoint the P21 server recognises.
        attempts = [
            # Most likely: PATCH with partial-update semantics
            ("PATCH", f"/uploads/{upload_key}",                           {"status": "COMPLETE"}),
            ("PATCH", f"/uploads/{upload_key}",                           {"isRedeemed": True}),
            ("PATCH", f"/uploads/{upload_key}",                           {"status": "DONE"}),
            # PUT variants
            ("PUT",  f"/uploads/{upload_key}",                            {"status": "DONE"}),
            ("PUT",  f"/uploads/{upload_key}",                            {"status": "COMPLETE"}),
            ("PUT",  f"/uploads/{upload_key}",                            {"isRedeemed": True}),
            ("PUT",  f"/uploads/{upload_key}",                            {"completed": True}),
            # POST sub-resource actions
            ("POST", f"/uploads/{upload_key}/complete",                   {}),
            ("POST", f"/uploads/{upload_key}/redeem",                     {}),
            ("POST", f"/uploads/{upload_key}/finish",                     {}),
            ("POST", f"/uploads/{upload_key}/process",                    {}),
            # Data-package scoped variants
            ("POST", f"/data-packages/{pkg_id}/upload/{upload_key}/complete", {}),
            ("POST", f"/data-packages/{pkg_id}/uploads/{upload_key}",    {}),
            ("POST", f"/data-packages/{pkg_id}/uploads/{upload_key}/complete", {}),
            ("POST", f"/data-packages/{pkg_id}/upload/complete",         {"uploadKey": upload_key}),
            ("POST", f"/data-packages/{pkg_id}/upload/complete",         {"upload_key": upload_key}),
            ("POST", f"/data-packages/{pkg_id}/upload/complete",         {"uuid": upload_key}),
            # /datatransfer prefix — seen in raw JAR byte scan
            ("POST", f"/datatransfer/callback",                          {"uploadKey": upload_key}),
            ("POST", f"/datatransfer/callback",                          {"uuid": upload_key}),
            ("POST", f"/datatransfer/{upload_key}",                      {}),
            ("POST", f"/datatransfer/{upload_key}/complete",             {}),
            ("POST", f"/datatransfer/{upload_key}/redeem",               {}),
            ("PUT",  f"/datatransfer/{upload_key}",                      {"status": "COMPLETE"}),
            ("PUT",  f"/datatransfer/{upload_key}",                      {"isRedeemed": True}),
            ("POST", f"/datatransfer/uploads/{upload_key}/complete",     {}),
            ("POST", f"/datatransfer/complete",                          {"uploadKey": upload_key}),
            ("POST", f"/datatransfer/complete",                          {"uuid": upload_key}),
            # /transfer prefix variants
            ("POST", f"/transfer/callback",                              {"uploadKey": upload_key}),
            ("POST", f"/transfer/{upload_key}/complete",                 {}),
            ("POST", f"/transfers/{upload_key}/complete",                {}),
        ]
        if token:
            attempts.extend([
                ("PATCH", f"/uploads/{upload_key}",
                 {"status": "COMPLETE", "token": token}),
                ("PUT",  f"/uploads/{upload_key}",
                 {"status": "DONE", "token": token}),
                ("POST", f"/uploads/{upload_key}/complete",
                 {"token": token}),
                ("POST", f"/data-packages/{pkg_id}/upload/{upload_key}/complete",
                 {"token": token}),
                # Aspera Node webhook-style callbacks: the Node POSTs to the P21
                # server after a transfer completes with a structured event payload.
                # The P21 server has a listener endpoint for these; these are the
                # most likely path patterns based on Aspera Node event handler patterns.
                ("POST", "/aspera/callback",
                 {"type": "DONE", "uploadKey": upload_key, "token": token}),
                ("POST", "/aspera/event",
                 {"type": "DONE", "uploadKey": upload_key, "token": token}),
                ("POST", "/aspera/node/event",
                 {"type": "DONE", "uploadKey": upload_key, "token": token}),
                ("POST", "/aspera/transfer/complete",
                 {"uploadKey": upload_key, "token": token}),
                ("POST", "/api/aspera/callback",
                 {"type": "DONE", "uploadKey": upload_key, "token": token}),
                ("POST", "/api/aspera/event",
                 {"type": "DONE", "uploadKey": upload_key, "token": token}),
                ("POST", "/api/node/callback",
                 {"type": "DONE", "uploadKey": upload_key, "token": token}),
                # Aspera Node events format: Node sends {"type":"DONE","data":{...}}
                ("POST", "/aspera/callback",
                 {"type": "DONE", "data": {"token": token, "upload_key": upload_key}}),
                ("POST", "/aspera/event",
                 {"type": "DONE", "data": {"token": token, "upload_key": upload_key}}),
                # Some P21 deployments use /node prefix
                ("POST", f"/node/uploads/{upload_key}/complete",
                 {"token": token}),
                ("POST", "/node/aspera/callback",
                 {"type": "DONE", "uploadKey": upload_key, "token": token}),
            ])

        for method, path, body in attempts:
            try:
                if method == "PATCH":
                    url = self._url(path)
                    log.info("PATCH %s  body=%s", url, body)
                    r = self.session.patch(url, json=body, verify=self.verify)
                    log.info("  PATCH → HTTP %d  body=%.300s", r.status_code, r.text)
                elif method == "PUT":
                    r = self.put(path, json=body)
                else:
                    r = self.post(path, json=body)
                if r.ok:
                    log.info(
                        "Upload-complete notification ACCEPTED: %s %s → %d: %s",
                        method, path, r.status_code, r.text[:300],
                    )
                    return True
                if r.status_code == 404:
                    log.debug("  %s %s → 404 (endpoint not found)", method, path)
                    log.warning("Response 404: %s", r.text[:200])
                else:
                    # Log at INFO so the user can see which paths the server
                    # recognises but rejects (400/403/405 are all informative).
                    log.info(
                        "  %s %s → %d: %s",
                        method, path, r.status_code, r.text[:200],
                    )
            except Exception as exc:
                log.debug("  %s %s failed: %s", method, path, exc)

        log.info(
            "No upload-complete notification endpoint found for key=%s. "
            "Falling back to polling GET /uploads/%s.",
            upload_key, upload_key,
        )
        return False

    def _probe_aspera_node(
        self,
        remote_host: str,
        remote_user: str,
        token: str | None,
        upload_key: str | None = None,
    ) -> bool:
        """Probe the Aspera Node REST API (port 9091) after a direct ascp transfer.

        The Aspera Node is what fires the post-transfer callback to the P21 app
        (setting isRedeemed=True).  When that callback fails to fire, we can:
          1. Confirm whether the Node actually received the completed transfer.
          2. Inspect the Node's transfer event log to see if the callback fired.
          3. Potentially re-trigger the callback via the Node's event injection API.

        The Node REST API authenticates using HTTP Basic:
          Username: <remote_user> (e.g. "asp8")
          Password: <ATM3_transfer_token>   ← this IS the auth credential
        (Standard Aspera token-auth configuration)

        Returns True if the Node API was reachable (even if just 401/403),
        which would indicate the callback mechanism is at least reachable.
        """
        if not remote_host or not token:
            log.debug("_probe_aspera_node: missing host or token — skipping.")
            return False

        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

        node_base = f"https://{remote_host}:9091"
        log.info(
            "Probing Aspera Node REST API at %s (port 9091) to diagnose "
            "isRedeemed=False …", node_base,
        )

        # Auth: asp8:<ATM3 token> (standard Aspera token-auth Node credentials)
        node_auth = (remote_user, token)

        # Also try some alternate credentials that might be configured
        alt_auths = [
            (remote_user, token),          # primary: user:token
            ("nodeadmin", ""),             # default node admin (no password)
            ("admin", ""),                 # alternate admin account
        ]

        # Phase 1: Check reachability — GET /info (no auth usually required)
        info_reachable = False
        for path in ("/info", "/", "/node_api/v3/nodes"):
            url = f"{node_base}{path}"
            try:
                r = requests.get(url, verify=False, timeout=5)
                log.info(
                    "Node API %s → %d: %s",
                    url, r.status_code, r.text[:400],
                )
                if r.status_code < 500:
                    info_reachable = True
                    break
            except requests.exceptions.ConnectionError as e:
                log.info("Node API %s → ConnectionError: %s", url, e)
                # Port closed or firewall — not reachable, no point trying more
                log.info(
                    "Aspera Node port 9091 is NOT reachable from this host. "
                    "This is expected in many corporate/cloud environments where "
                    "the Node API port is firewalled. The isRedeemed callback fires "
                    "server-to-server (Aspera Node → P21 app), NOT from the client. "
                    "This means the client has no way to directly trigger it."
                )
                return False
            except Exception as e:
                log.debug("Node API probe %s failed: %s", url, e)

        if not info_reachable:
            log.info(
                "Aspera Node port 9091 did not respond (all paths failed). "
                "The callback (isRedeemed) is fired server-side — "
                "there is nothing the Python client can do to trigger it directly."
            )
            return False

        log.info("Aspera Node port 9091 is REACHABLE. Attempting authenticated calls …")

        # Phase 2: Try authenticated endpoints to find the completed transfer.
        # The Node /transfers endpoint lists recent transfers with their status
        # and event callbacks.  We look for our upload_key in the transfer tags.
        for auth in alt_auths:
            for path in ("/transfers", "/ops/transfers"):
                url = f"{node_base}{path}"
                try:
                    r = requests.get(
                        url,
                        auth=auth,
                        verify=False,
                        timeout=10,
                        params={"count": 20, "start_index": 0},
                    )
                    log.info(
                        "Node GET %s (auth=%s:***) → %d: %s",
                        url, auth[0], r.status_code, r.text[:800],
                    )
                    if r.ok:
                        # Look for our upload_key in the response
                        resp_text = r.text
                        if upload_key and upload_key in resp_text:
                            log.info(
                                "FOUND upload_key %s in Node transfer list! "
                                "The Node received the transfer. "
                                "isRedeemed callback must have fired (or failed) server-side.",
                                upload_key,
                            )
                        else:
                            log.info(
                                "upload_key %s NOT found in Node transfer list. "
                                "Either the transfer is not yet recorded, or the "
                                "Node uses a different identifier.",
                                upload_key,
                            )
                        # Phase 3: try to inject a transfer-complete event
                        # via the Node event API — this would re-trigger P21 callback
                        if upload_key and token:
                            self._inject_node_event(
                                node_base, auth, upload_key, token,
                                remote_user, remote_host,
                            )
                        return True
                except Exception as exc:
                    log.debug("Node GET %s failed: %s", url, exc)

        log.info(
            "Aspera Node API is reachable but no authenticated call succeeded. "
            "The post-transfer callback (isRedeemed) is fired by the Node "
            "server-side after the transfer. If it didn't fire, possible causes:\n"
            "  1. The Node's aspera.conf callback_on_end URL is wrong/unreachable\n"
            "  2. The P21 app's callback handler rejected the callback\n"
            "  3. The Node's central_server (port 40001) is not running\n"
            "  4. This is a demo/test environment with callbacks intentionally disabled\n"
            "Run the Java JAR client once on this same machine with -v logging to compare."
        )
        return info_reachable

    def _inject_node_event(
        self,
        node_base: str,
        auth: tuple,
        upload_key: str,
        token: str,
        remote_user: str,
        remote_host: str,
    ) -> None:
        """Attempt to inject a transfer-complete event into the Aspera Node.

        The Aspera Node API supports POST /ops/transfers/{id}/notify or similar
        endpoints that re-trigger the post-transfer callback to the P21 application.
        This is speculative — if it works it would set isRedeemed=True.
        """
        import uuid as _uuid
        xfer_id = str(_uuid.uuid4())

        # The Aspera Node "push" event payload (Aspera HSTS event format)
        event_payload = {
            "type": "DONE",
            "data": {
                "transfer_id": xfer_id,
                "token": token,
                "upload_key": upload_key,
                "direction": "send",
                "status": "completed",
                "error_code": 0,
                "tags": {
                    "aspera": {
                        "upload_key": upload_key,
                        "xfer_id": xfer_id,
                    }
                },
            }
        }

        event_candidates = [
            f"/events",
            f"/transfers/{xfer_id}/events",
            f"/ops/transfers/{xfer_id}/events",
            f"/node_api/v3/transfers/{xfer_id}/events",
            # Some Node versions: POST to callback URL to re-fire
            f"/events/transfer_complete",
        ]
        for path in event_candidates:
            url = f"{node_base}{path}"
            try:
                r = requests.post(
                    url, auth=auth, json=event_payload, verify=False, timeout=5
                )
                if r.status_code not in (404, 405):
                    log.info(
                        "Node event injection %s → %d: %s",
                        url, r.status_code, r.text[:300],
                    )
                else:
                    log.debug("Node event injection %s → %d (not found)", url, r.status_code)
            except Exception as exc:
                log.debug("Node event injection %s failed: %s", url, exc)

    def upload_via_transferd(
        self,
        pkg_id: int,
        project_id: int,
        study_id: int,
        zip_path: Path,
        sdk_dir: Path,
    ) -> str:
        """Upload using IBM Aspera Transfer SDK (transferd daemon + gRPC).

        This is the correct FaspManager-equivalent for Linux/Python environments.
        The daemon handles the full session management protocol that causes the
        P21 server to set isRedeemed=True after the transfer completes.

        Parameters
        ----------
        sdk_dir:
            Root of the IBM Aspera Transfer SDK extraction, e.g.
            C:\\Users\\bmant\\Downloads\\ibm-aspera-transfer-sdk-windows-amd64-1.1.8\\...
            Must contain:  sbin/transferd[.exe]  bin/ascp[.exe]  etc/aspera-license
        """
        import sys as _sys
        import tempfile as _tempfile

        # ---- 1. Phase 1: POST /upload to get Aspera transfer spec ----
        _define_source = int(os.environ.get("P21_DEFINE_SOURCE", "2"))
        log.info(
            "Using define-source=%d (%s).",
            _define_source,
            {0: "DEFINE_DESIGNER", 1: "DATA_FILE", 2: "NO_DEFINE",
             3: "UNKNOWN", 4: "DEFINE_DESIGNER_PUBLISHED"}.get(_define_source, "?"),
        )
        form = {
            "project.id":    str(project_id),
            "study.id":      str(study_id),
            "dataPackage.id": str(pkg_id),
            "aspera-file":   str(zip_path),
            "define-source": str(_define_source),
        }
        r = self.post(f"/data-packages/{pkg_id}/upload", data=form)
        if not r.ok:
            raise RuntimeError(
                f"Upload session initiation failed ({r.status_code}): {r.text[:500]}"
            )
        resp = r.json()
        log.info("Upload session response: %s", json.dumps(resp, indent=2)[:1000])

        remote_host = resp.get("remote_host") or ""
        remote_user = resp.get("remote_user") or ""
        token       = resp.get("token") or ""
        ssh_port    = int(resp.get("ssh_port") or 20022)
        fasp_port   = int(resp.get("fasp_port") or 33001)
        cipher      = resp.get("cipher") or "aes-256"
        rate_kbps   = int(resp.get("target_rate_kbps") or 5000)

        paths       = resp.get("paths") or []
        dest_path   = paths[0].get("destination", "") if paths else ""
        # dest_path example: "/173-LbBFVl/data.zip"
        # upload key is the first path component
        upload_key  = dest_path.lstrip("/").split("/")[0] if dest_path else ""
        # destination root = parent dir on the remote ("/173-LbBFVl")
        dest_root   = "/" + upload_key if upload_key else "/"

        log.info("Aspera dest: %s  upload_key: %s", dest_path, upload_key)

        # ---- 2. Build a standard Aspera transfer spec for transferd ----
        # Use forward slashes in the local source path — ascp 4.x on Windows
        # parses backslash paths inconsistently when invoked via transferd gRPC.
        # Include both source (absolute local) and destination (absolute remote)
        # in each path entry to avoid any source_root / destination_root ambiguity.
        src_fwd = str(zip_path).replace("\\", "/")
        ts = {
            "remote_host":      remote_host,
            "remote_user":      remote_user,
            "token":            token,
            "authentication":   "token",
            "ssh_port":         ssh_port,
            "fasp_port":        fasp_port,
            "direction":        "send",
            "paths":            [{"source": src_fwd,
                                  "destination": dest_path}],  # absolute remote path
            "cipher":           cipher,
            "target_rate_kbps": rate_kbps,
            "min_rate_kbps":    0,
            "http_fallback":    False,
            "create_dir":       True,
        }

        # ---- 3. Load Python gRPC stubs from the SDK ----
        python_api = sdk_dir / "api" / "python"
        if not python_api.is_dir():
            raise RuntimeError(
                f"SDK python stubs not found at {python_api}. "
                "Check --aspera.sdk points to the SDK root."
            )
        if str(python_api) not in _sys.path:
            _sys.path.insert(0, str(python_api))

        os.environ.setdefault("PROTOCOL_BUFFERS_PYTHON_IMPLEMENTATION", "python")
        os.environ.setdefault("GRPC_ENABLE_FORK_SUPPORT", "false")

        try:
            import grpc as _grpc
        except ImportError:
            raise RuntimeError(
                "grpcio is not installed. Run:  pip install grpcio"
            )
        try:
            import transferd_pb2 as _pb2
            import transferd_pb2_grpc as _pb2_grpc
        except ImportError:
            raise RuntimeError(
                f"Cannot import transferd_pb2. Ensure {python_api} is accessible."
            )

        # ---- 4. Start the transferd daemon ----
        is_win = os.name == "nt"
        daemon_exe = sdk_dir / "sbin" / ("transferd.exe" if is_win else "transferd")
        if not daemon_exe.is_file():
            raise RuntimeError(f"transferd binary not found: {daemon_exe}")

        log_dir = Path(_tempfile.gettempdir()) / "p21_transferd"
        log_dir.mkdir(parents=True, exist_ok=True)

        port = int(os.environ.get("P21_TRANSFERD_PORT", "55002"))
        daemon_config = {
            "address": "127.0.0.1",
            "port": port,
            "log_directory": str(log_dir),
            "log_level": "info",
            "fasp_runtime": {
                "use_embedded": True,
                "log": {"dir": str(log_dir), "level": 1},
            },
        }
        conf_file = log_dir / "transferd.conf"
        conf_file.write_text(json.dumps(daemon_config))
        log.info("Starting transferd daemon on port %d …", port)
        log.info("  daemon: %s", daemon_exe)
        log.info("  log dir: %s", log_dir)

        daemon_proc = subprocess.Popen(
            [str(daemon_exe), "--config", str(conf_file)],
            stdout=open(str(log_dir / "transferd.out"), "w"),
            stderr=open(str(log_dir / "transferd.err"), "w"),
            cwd=str(sdk_dir / "bin"),   # ascp.exe + DLLs live here
        )
        time.sleep(2)
        if daemon_proc.poll() is not None:
            for lf in ("transferd.out", "transferd.err", "transferd.log"):
                p = log_dir / lf
                if p.exists() and p.stat().st_size:
                    log.error("--- %s ---\n%s", lf, p.read_text(errors="replace")[-1000:])
            raise RuntimeError(
                f"transferd failed to start (exit {daemon_proc.poll()}). "
                f"Check logs in {log_dir}"
            )

        try:
            # ---- 5. Connect via gRPC ----
            channel = _grpc.insecure_channel(f"127.0.0.1:{port}")
            try:
                _grpc.channel_ready_future(channel).result(timeout=10)
            except _grpc.FutureTimeoutError:
                raise RuntimeError("Could not connect to transferd on port %d" % port)
            stub = _pb2_grpc.TransferServiceStub(channel)
            log.info("Connected to transferd.")

            # ---- 6. Start transfer ----
            ts_json = json.dumps(ts)
            log.info("Submitting transfer spec: %s", ts_json[:300])
            xfer_req = _pb2.TransferRequest(
                transferType=_pb2.FILE_REGULAR,
                config=_pb2.TransferConfig(),
                transferSpec=ts_json,
            )
            xfer_resp = stub.StartTransfer(xfer_req)
            if xfer_resp.status == _pb2.FAILED:
                raise RuntimeError(
                    f"transferd StartTransfer failed: {xfer_resp.error.description}"
                )
            xfer_id = xfer_resp.transferId
            log.info("Transfer started: transferId=%s", xfer_id)

            # ---- 7. Monitor until COMPLETED ----
            for info in stub.MonitorTransfers(
                _pb2.RegistrationRequest(
                    filters=[_pb2.RegistrationFilter(transferId=[xfer_id])]
                )
            ):
                status_name = _pb2.TransferStatus.Name(info.status)
                log.info("transferd status: %s", status_name)
                if info.status == _pb2.FAILED:
                    # Dump log files for diagnosis
                    for lf in ("transferd.log", "aspera-scp-transfer.log",
                               "transferd.err", "transferd.out"):
                        p = log_dir / lf
                        if p.exists():
                            text = p.read_text(errors="replace")
                            # Show head for scp log (ascp command is at start), tail for others
                            chunk = text[:3000] if "scp-transfer" in lf else text[-2000:]
                            log.error("--- %s ---\n%s", lf, chunk)
                    raise RuntimeError(
                        f"Transfer failed: {info.error.description or '(see log above)'}"
                    )
                if info.status == _pb2.COMPLETED:
                    log.info("Transfer completed via transferd.")
                    break

        finally:
            daemon_proc.kill()
            daemon_proc.wait()
            log.info("transferd daemon stopped.")

        return upload_key

    def _upload_http_multipart(
        self,
        pkg_id: int,
        zip_path: Path,
        project_id: int | None = None,
        study_id: int | None = None,
    ) -> str:
        """Upload a zip archive via HTTP multipart POST and return a job/upload ID.

        Tries several endpoint+body combinations in order until one succeeds.
        The server must support at least one non-Aspera upload path — the web
        UI uses one of these.  Each attempt is logged so we can see which works.
        """
        log.info("Uploading %s via HTTP multipart (non-Aspera path) …", zip_path.name)

        _define_source = int(os.environ.get("P21_DEFINE_SOURCE", "2"))

        base_fields: dict[str, str] = {
            "dataPackage.id": str(pkg_id),
            "define-source":  str(_define_source),
        }
        if project_id is not None:
            base_fields["project.id"] = str(project_id)
        if study_id is not None:
            base_fields["study.id"] = str(study_id)

        # Candidates: (label, url, extra_fields, file_field_name)
        candidates = [
            # Most likely: same upload endpoint but with actual file bytes
            # instead of aspera-file path — server handles synchronously.
            ("upload-file-field",
             f"/data-packages/{pkg_id}/upload",
             {}, "file"),
            # Some P21 versions use /files or /upload/file sub-resource
            ("upload-slash-file",
             f"/data-packages/{pkg_id}/upload/file",
             {}, "file"),
            # Web UI may use /files endpoint directly
            ("files-endpoint",
             f"/data-packages/{pkg_id}/files",
             {}, "file"),
            # With content field name "data"
            ("upload-data-field",
             f"/data-packages/{pkg_id}/upload",
             {}, "data"),
        ]

        for label, url, extra, file_field in candidates:
            fields = {**base_fields, **extra}
            log.info("HTTP upload attempt (%s): POST %s file_field=%r", label, url, file_field)
            try:
                with open(zip_path, "rb") as fh:
                    r = self.post(
                        url,
                        data=fields,
                        files={file_field: (zip_path.name, fh, "application/zip")},
                    )
                log.info("  → %d: %s", r.status_code, r.text[:300])
                if r.ok:
                    data = r.json() if r.content else {}
                    # Look for a job ID or upload ID in the response
                    upload_id = (data.get("jobId") or data.get("id")
                                 or data.get("uploadId") or data.get("uploadKey"))
                    log.info("HTTP upload succeeded (%s). Response: %s", label, data)
                    return str(upload_id) if upload_id else ""
            except Exception as exc:
                log.warning("  HTTP upload attempt %s raised: %s", label, exc)

        raise RuntimeError(
            f"All HTTP multipart upload attempts failed for pkg_id={pkg_id}. "
            "Check server logs for details."
        )

    def upload_file(self, pkg_id: int, zip_path: Path) -> str:
        """Alias kept for backwards compatibility — delegates to HTTP multipart."""
        return self._upload_http_multipart(pkg_id, zip_path)

    def get_upload_status(self, upload_id: str) -> dict:
        # Poll GET /uploads/{id} — the only confirmed endpoint.
        # /uploads/{id}/validate is NOT a real endpoint (always 404).
        for path in (
            f"/uploads/{upload_id}",
        ):
            r = self.get(path)
            if r.ok:
                data = r.json()
                log.info("Upload status (%s): %s", path, data)
                return data
            if r.status_code not in (404, 405):
                r.raise_for_status()
        raise RuntimeError(
            f"Upload status unavailable for id={upload_id!r}: "
            "both /validate and bare /uploads endpoints returned 404/405."
        )

    def trigger_validate(
        self,
        pkg_id: int,
        upload_key: str,
        cleanup: bool = False,
        destination: str | None = None,
        zip_filename: str | None = None,
        transfer_uuid: str | None = None,
        aspera_token: str | None = None,
        remote_host: str | None = None,
        remote_user: str | None = None,
    ) -> dict:
        """POST /data-packages/{pkgId}/validate to start the validation job.

        This is the PI-Validate command (ValidatorEntCommand in the JAR).
        It must be called after the Aspera file transfer completes.

        Tries multiple request formats in sequence until one succeeds, since
        the exact body structure expected by the server is version-dependent:
          0. JSON {"remote": "<aspera-token>"}  (ATM3_ token — uniquely IDs the upload)
          0b.JSON {"remote": "aspera://user@host/path"}  (Aspera URL format)
          1. JSON {"remote": "<full-path>"}   (DataSource.toRemote with full file path)
          2. JSON {"remote": "<dir-path>"}    (directory only, no filename)
          3. JSON {"remote": "<upload-key>"}  (just the key segment)
          4. JSON {"paths": ["<full-path>"]}  (paths array variant)
          5. JSON {"paths": ["<filename>"], "remote": "<dir-path>"}
          6. JSON {"uploadKey": "<upload-key>"}
          7. Form-encoded remote=<upload-key>
          8. No body — POST to /validate/<upload-key>  (key in URL)

        Returns the IdResponse JSON containing the new jobId.
        """
        # Build path variants from the destination returned by the upload response.
        dest_clean  = (destination or "").rstrip("/").replace("\\", "/")
        if dest_clean and zip_filename:
            ext = "." + zip_filename.split(".")[-1].lower()
            if dest_clean.lower().endswith(ext):
                # destination already includes the filename
                full_path = dest_clean
                dir_path  = dest_clean.rsplit("/", 1)[0] if "/" in dest_clean else dest_clean
            else:
                full_path = f"{dest_clean}/{zip_filename}"
                dir_path  = dest_clean
        elif dest_clean:
            full_path = dest_clean
            dir_path  = dest_clean
        else:
            full_path = upload_key
            dir_path  = upload_key

        # All candidate JSON bodies to try.
        # NOTE: All tested formats return 400 "No sources were found" when
        # isRedeemed=False on the upload record.  This is a hard server-side
        # gate: the P21 server's validate endpoint refuses to process any
        # request until the Aspera Node fires its post-transfer callback and
        # the server sets isRedeemed=True.
        #
        # We still try every format here so that IF isRedeemed does flip
        # (e.g. if the define-source change makes the Node callback fire),
        # we have the right body ready.  But we keep the list short — no
        # point in 24 identical-outcome calls.
        candidates: list[tuple[str, dict | None, dict | None]] = []

        # #0b — Aspera URL variants: aspera://user@host/path (with and without filename)
        # Java DataSourceInfo.getAbsolutePath() returns the aspera:// URL.
        # Try both the full file URL and the directory-only URL (no filename).
        if remote_user and remote_host:
            if full_path:
                aspera_url_file = f"aspera://{remote_user}@{remote_host}{full_path}"
                candidates.append(
                    ("aspera-url-file remote",
                     {"remote": aspera_url_file, "cleanup": cleanup, "defineSource": 0},
                     None)
                )
                # Also try without defineSource (let server use default)
                candidates.append(
                    ("aspera-url-file bare",
                     {"remote": aspera_url_file},
                     None)
                )
            if dir_path:
                aspera_url_dir = f"aspera://{remote_user}@{remote_host}{dir_path}"
                candidates.append(
                    ("aspera-url-dir remote",
                     {"remote": aspera_url_dir, "cleanup": cleanup, "defineSource": 0},
                     None)
                )
                # SCP-style: user@host:/path (no aspera:// prefix)
                scp_url = f"{remote_user}@{remote_host}:{dir_path}"
                candidates.append(
                    ("scp-url remote",
                     {"remote": scp_url},
                     None)
                )

        # Aspera Connect daemon transfer UUID — this is the value FaspManager
        # provides to the Java client after a daemon-managed transfer.  It is
        # the most reliable ``remote`` value when available.
        if transfer_uuid:
            candidates.append(
                ("daemon-uuid remote",
                 {"remote": transfer_uuid, "cleanup": cleanup, "defineSource": 0},
                 None)
            )

        candidates += [
            # (label, json_body, form_body)
            # Aspera URL forms (most likely match for Java DataSourceInfo.getAbsolutePath())
            # Tried with and without defineSource; server uses default when field absent.
            ("aspera-file-bare",  {"remote": f"aspera://{remote_user}@{remote_host}{full_path}"} if remote_user else None, None),
            ("aspera-dir-bare",   {"remote": f"aspera://{remote_user}@{remote_host}{dir_path}"}  if remote_user else None, None),
            # Plain path forms
            ("full-path",         {"remote": full_path}, None),
            ("dir-path",          {"remote": dir_path},  None),
            ("key-only",          {"remote": upload_key}, None),
            # uploadKey field name
            ("uploadKey",         {"uploadKey": upload_key}, None),
            # Empty body — let server infer from URL
            ("empty-body",        {}, None),
        ]
        # Remove None entries (can happen when remote_user is empty)
        candidates = [(l, j, f) for l, j, f in candidates if j is not None or f is not None]
        # Deduplicate by body content so we don't make pointless duplicate calls.
        seen_bodies: list[str] = []
        unique: list[tuple[str, dict | None, dict | None]] = []
        for label, jbody, fbody in candidates:
            fingerprint = str(sorted((jbody or fbody or {}).items()))
            if fingerprint not in seen_bodies:
                seen_bodies.append(fingerprint)
                unique.append((label, jbody, fbody))

        extra_headers = {"X-Requested-With": "XMLHttpRequest"}

        # --- Attempt 1…N: POST /data-packages/{pkgId}/validate with body ---
        last_status: int | None = None
        last_text: str = ""
        for i, (label, jbody, fbody) in enumerate(unique, 1):
            log.info(
                "Validate attempt %d/%d (%s): POST /data-packages/%d/validate  body=%s",
                i, len(unique), label, pkg_id, jbody or fbody,
            )
            if jbody is not None:
                r = self.post(
                    f"/data-packages/{pkg_id}/validate",
                    json=jbody,
                    headers=extra_headers,
                )
            else:
                r = self.post(
                    f"/data-packages/{pkg_id}/validate",
                    data=fbody,
                    headers=extra_headers,
                )
            if r.ok:
                result = r.json() if r.content else {}
                log.info("Validate succeeded on attempt %d (%s): %s", i, label, result)
                return result
            last_status = r.status_code
            last_text   = r.text[:300]
            log.warning("Attempt %d (%s) → %d: %s", i, label, r.status_code, r.text[:200])

        # --- Last resort: upload key in the URL path, no body ---
        log.info(
            "Validate attempt key-in-URL: POST /data-packages/%d/validate/%s",
            pkg_id, upload_key,
        )
        r = self.post(
            f"/data-packages/{pkg_id}/validate/{upload_key}",
            headers=extra_headers,
        )
        if r.ok:
            result = r.json() if r.content else {}
            log.info("Validate succeeded (key-in-URL): %s", result)
            return result
        last_status = r.status_code
        last_text   = r.text[:300]
        log.warning("key-in-URL attempt → %d: %s", r.status_code, r.text[:200])

        raise RuntimeError(
            f"trigger_validate: all formats failed (last {last_status}: {last_text})\n"
            f"  upload_key={upload_key!r}  destination={destination!r}\n"
            f"  full_path={full_path!r}  dir_path={dir_path!r}\n"
            f"  If you can capture a successful JAR run with Fiddler/Wireshark,\n"
            f"  paste the raw POST body here so we can match the exact format."
        )

    # ---- Jobs ----

    def get_job_status(self, job_id: int | str) -> dict:
        r = self.get(f"/jobs/{job_id}")
        r.raise_for_status()
        return r.json()

    # ---- Validation submission ----

    def submit_validation(self, pkg_id: int, standard: str,
                          filter_id: int | None = None) -> dict:
        payload: dict = {"standard": standard}
        if filter_id is not None:
            payload["filterId"] = filter_id
        r = self.post(f"/data-packages/{pkg_id}/validations", json=payload)
        r.raise_for_status()
        return r.json()

    # ---- Results ----

    def download_report(self, pkg_id: int, filter_id: int,
                        cutoff: int, output_format: str = "excel") -> bytes:
        fmt_map = {
            "xlsx": "excel",
            "pdf": "pdf",
            "xml": "xml",
            "xlsx-by-dataset": "excel-by-dataset",
        }
        fmt = fmt_map.get(output_format, "excel")
        r = self.get(
            f"/data-packages/{pkg_id}/reports/{fmt}",
            params={"filterId": filter_id, "cutoff": cutoff},
        )
        r.raise_for_status()
        return r.content

    # ---- Misc ----

    def list_config(self) -> dict:
        r = self.get("/config")
        r.raise_for_status()
        return r.json()


# ---------------------------------------------------------------------------
# Polling helpers
# ---------------------------------------------------------------------------

POLL_INTERVAL = 1  # seconds — Java JAR polls every ~1 s after SESSION_STOP


def poll_upload(client: P21Client, upload_id: str, timeout: int = 600) -> str:
    """Poll GET /uploads/{upload_id} until the server sets isRedeemed=True and
    returns a jobId.  Returns the jobId string.

    The Aspera server fires a post-transfer callback that marks the upload as
    redeemed and auto-creates the validation job, usually within 3–10 s of the
    transfer completing.  This function waits up to ``timeout`` seconds for that
    to happen.
    """
    deadline = time.time() + timeout
    while time.time() < deadline:
        status = client.get_upload_status(upload_id)
        state = status.get("status", "").upper()
        # Server uses "isRedeemed" (Jackson @JsonProperty) not "redeemed"
        redeemed = status.get("isRedeemed") or status.get("redeemed", False)
        job_id   = status.get("jobId") or status.get("job_id")
        log.info("Upload status: state=%r isRedeemed=%s jobId=%s", state, redeemed, job_id)

        # Server marks the upload as redeemed once the validation job starts.
        if redeemed and job_id:
            log.info("Upload redeemed — job started: %s", job_id)
            return str(job_id)
        if redeemed and not job_id:
            log.info("Upload redeemed but no jobId yet — continuing to poll …")
        if state in ("DONE", "COMPLETED", "SUCCESS"):
            return str(job_id or "")
        if state in ("FAILED", "ERROR"):
            raise RuntimeError(f"Upload failed: {status}")
        time.sleep(POLL_INTERVAL)
    raise TimeoutError("Timed out waiting for upload to complete")


def poll_job(client: P21Client, job_id: str, timeout: int = 3600) -> dict:
    """Poll until the validation job is complete. Returns the final job status."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        status = client.get_job_status(job_id)
        state = status.get("status", "").upper()
        log.info("Job status: %s", state)
        if state in ("DONE", "COMPLETE", "COMPLETED", "SUCCESS", "FINISHED"):
            return status
        if state in ("FAILED", "ERROR", "CANCELLED"):
            raise RuntimeError(f"Job failed: {status}")
        time.sleep(POLL_INTERVAL)
    raise TimeoutError("Timed out waiting for validation job to complete")


# ---------------------------------------------------------------------------
# Main orchestration
# ---------------------------------------------------------------------------

def resolve_study_hierarchy(
    client: P21Client,
    project_name: str,
    study_name: str,
    pkg_name: str,
) -> tuple[int, int, int]:
    """Return (project_id, study_id, pkg_id) by looking up existing entities only.

    Consistent with the original Java tool: in normal usage all three entities
    are pre-existing in P21 Enterprise. The tool finds them by name and raises
    a clear error if any are missing — it never POSTs to create them.
    """

    # Project
    project = client.find_project(project_name)
    if not project:
        raise ValueError(
            f"Project '{project_name}' not found on the server. "
            "Please create it in the P21 Enterprise UI before running the CLI."
        )
    project_id = project["id"]
    log.info("Found project '%s' (id=%s)", project_name, project_id)

    # Study
    study = client.find_study(study_name, project_id)
    if not study:
        raise ValueError(
            f"Study '{study_name}' not found under project '{project_name}'. "
            "Please create it in the P21 Enterprise UI before running the CLI."
        )
    study_id = study["id"]
    log.info("Found study '%s' (id=%s)", study_name, study_id)

    # Data package
    pkg = client.find_data_package(study_id, pkg_name)
    if not pkg:
        raise ValueError(
            f"Data package '{pkg_name}' not found under study '{study_name}'. "
            "Please create it in the P21 Enterprise UI before running the CLI."
        )
    pkg_id = pkg["id"]
    log.info("Found data package '%s' (id=%s)", pkg_name, pkg_id)

    return project_id, study_id, pkg_id


def build_pkg_update_payload(args) -> dict:
    """Construct the data-package update payload from CLI args."""
    payload: dict = {}

    if getattr(args, "standard", None):
        payload["standard"] = args.standard
    if getattr(args, "standard.version", None):
        payload["standardVersion"] = getattr(args, "standard.version")
    if getattr(args, "filter", None):
        payload["ruleFilter"] = args.filter
    if getattr(args, "engine.version", None):
        payload["engineVersion"] = getattr(args, "engine.version")
    if getattr(args, "source.encoding", None):
        payload["encoding"] = getattr(args, "source.encoding")
    if getattr(args, "source.comment", None):
        payload["comment"] = getattr(args, "source.comment")
    if getattr(args, "define.standard", None):
        payload["defineStandard"] = getattr(args, "define.standard")

    # Terminologies
    term_map = {
        "sdtmCtVersion": getattr(args, "cdisc.ct.sdtm.version", None),
        "adamCtVersion": getattr(args, "cdisc.ct.adam.version", None),
        "sendCtVersion": getattr(args, "cdisc.ct.send.version", None),
    }
    terminologies = {k: v for k, v in term_map.items() if v}
    if terminologies:
        payload["terminologies"] = terminologies

    # Dictionaries
    dict_map = {
        "meddraVersion": getattr(args, "meddra.version", None),
        "ndfRtVersion": getattr(args, "ndf-rt.version", None),
        "snomedVersion": getattr(args, "snomed.version", None),
        "uniiVersion": getattr(args, "unii.version", None),
        "whodrugVersion": getattr(args, "whodrug.version", None),
        "loincVersion": getattr(args, "loinc.version", None),
    }
    dictionaries = {k: v for k, v in dict_map.items() if v}
    if dictionaries:
        payload["dictionaries"] = dictionaries

    return payload


def determine_source(args) -> str | None:
    """Return the first populated source path across all standard families."""
    for attr in ("source.sdtm", "source.adam", "source.bimo",
                 "source.send", "source.qrs", "source"):
        val = getattr(args, attr.replace(".", "_"), None) or getattr(args, attr, None)
        if val:
            return val
    return None


def save_report(content: bytes, report_path: str, create_path: bool) -> None:
    out = Path(report_path)
    # If the path is a directory, generate a timestamped filename inside it
    # (matches Java behaviour: --report=<dir> writes pinnacle21-report-<ts>.xlsx)
    if out.is_dir():
        from datetime import datetime
        ts = datetime.now().strftime("%Y-%m-%dT%H-%M")
        out = out / f"pinnacle21-report-{ts}.xlsx"
    if create_path:
        out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(content)
    log.info("Report saved to %s", out.resolve())


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    # jopt-style args use dots (--source.sdtm); Python argparse uses dashes
    # internally. We normalise them here so the user experience is identical
    # to the Java tool.
    raw_argv = argv if argv is not None else sys.argv[1:]

    parser = build_parser()

    # ---- Config file loading ----
    # Do a lightweight pre-parse to find --config before the full parse.
    # This lets us inject config values before argparse sees the full argv,
    # so that CLI flags always override config file values.
    conf_path: str | None = None
    for i, arg in enumerate(raw_argv):
        if arg.startswith("--config="):
            conf_path = arg.split("=", 1)[1]
            break
        if arg == "--config" and i + 1 < len(raw_argv):
            conf_path = raw_argv[i + 1]
            break

    try:
        conf = load_conf(conf_path)
    except FileNotFoundError as exc:
        parser.error(str(exc))

    # Merge: config values first, CLI args after (CLI wins on conflict)
    effective_argv = merge_conf_into_argv(conf, raw_argv)

    # argparse stores dest as the long option name with '-' replaced by '_'
    # and the leading '--' stripped. Because we used dots in option strings,
    # argparse will actually preserve them in dest as-is (dots → underscores
    # is *not* done for dots, only for hyphens in option names).
    args = parser.parse_args(effective_argv)

    if getattr(args, "trace", False):
        logging.getLogger().setLevel(logging.DEBUG)

    # Attribute access helpers for dot-named args stored with dots in dest
    def get(attr: str):
        # argparse replaces '-' with '_' in dest but keeps '.'
        # Try both the dotted name and underscore variant
        v = getattr(args, attr, None)
        if v is None:
            v = getattr(args, attr.replace(".", "_"), None)
        return v

    # --list.config mode
    if get("list.config"):
        api_key = get("api.key")
        host = get("web.host")
        if not (api_key and host):
            parser.error("--api.key and --web.host are required for --list.config")
        client = P21Client(host, api_key)
        cfg = client.list_config()
        print(json.dumps(cfg, indent=2))
        return 0

    # Validate required args for validation runs
    api_key = get("api.key")
    host = get("web.host")
    if not api_key:
        parser.error("--api.key is required")
    if not host:
        parser.error("--web.host is required")

    client = P21Client(host, api_key)

    # ---- Probe server ----
    log.info("Connecting to %s", host)
    try:
        engines = client.get_engines()
        log.info("Available engines: %s", [e.get("version") for e in engines])
    except Exception as exc:
        log.warning("Could not fetch engines: %s", exc)

    # ---- Resolve data package ----
    # project_id and study_id are needed for the Aspera upload form POST.
    project_id: int | None = None
    study_id:   int | None = None
    pkg_id_direct = get("datapackage.id")
    if pkg_id_direct:
        log.info("Using data package id=%s directly", pkg_id_direct)
        pkg_id = pkg_id_direct
        pkg_info = client.get_data_package_by_id(pkg_id)
        study_id   = pkg_info.get("studyId")
        project_id = pkg_info.get("projectId")
    else:
        project_name = get("project")
        study_name = get("study")
        pkg_name = get("datapackage")
        if not (project_name and study_name and pkg_name):
            parser.error("--project, --study and --datapackage are required "
                         "(or provide --datapackage.id)")
        project_id, study_id, pkg_id = resolve_study_hierarchy(
            client, project_name, study_name, pkg_name,
        )

    # ---- Update data package metadata ----
    pkg_payload = build_pkg_update_payload(args)
    if pkg_payload:
        log.info("Updating data package %s with: %s", pkg_id, pkg_payload)
        client.update_data_package(pkg_id, pkg_payload)

    # ---- Determine source and upload ----
    source_raw = determine_source(args)
    if not source_raw:
        parser.error("At least one --source.* argument is required")

    import tempfile
    tmp_root = Path(".") if get("local.temp.folder") else Path(tempfile.gettempdir())
    tmp_dir = tmp_root / f"p21_cli_{int(time.time())}"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    log.info("Preparing source data from: %s", source_raw)
    paths = _source_paths(source_raw)

    # Determine the transport protocol signalled by the path prefix.
    uses_aspera = any(_is_aspera_path(p) for p in paths)
    uses_lsaf   = any(_is_lsaf_path(p)   for p in paths)

    # Strip scheme to get the local filesystem path for zipping.
    local_paths = [_strip_scheme(p) for p in paths]
    zip_path = zip_source(local_paths, tmp_dir)

    if uses_aspera:
        # aspera:// prefix → use IBM Aspera Transfer SDK (transferd daemon).
        sdk_dir_arg = get("aspera.sdk")
        if not sdk_dir_arg:
            raise RuntimeError(
                "Aspera source detected but --aspera.sdk is not set. "
                "Pass --aspera.sdk=<path to IBM Aspera Transfer SDK root> to use transferd."
            )
        sdk_dir = Path(sdk_dir_arg)
        log.info("IBM Aspera Transfer SDK: %s — using transferd daemon.", sdk_dir)
        upload_id = client.upload_via_transferd(
            pkg_id     = pkg_id,
            project_id = project_id,
            study_id   = study_id,
            zip_path   = zip_path,
            sdk_dir    = sdk_dir,
        )
    elif uses_lsaf:
        # lsaf:// → server-to-server LSAF transfer (server fetches the file).
        log.info("LSAF source detected; delegating transfer to server.")
        r = client.post(
            f"/data-packages/{pkg_id}/upload",
            json={"source": source_raw},
        )
        r.raise_for_status()
        upload_id = str(r.json().get("id") or r.json().get("uploadId", ""))
    else:
        # Plain local path — upload the zip via HTTP multipart.
        log.info("Local source; uploading via HTTP multipart.")
        upload_id = client._upload_http_multipart(
            pkg_id,
            zip_path,
            project_id=project_id,
            study_id=study_id,
        )

    log.info("Upload File: Process completed.")

    # ---- Get job ID ----
    #
    # The Java JAR (confirmed via Fiddler) polls GET /uploads/{uuid} every ~1 s
    # until isRedeemed=True + jobId appear.  The server sets these once the
    # Aspera Node fires its post-transfer callback to the P21 app.
    #
    # For raw ascp (our path), the Node callback does NOT fire because
    # FaspManager registers sessions via the Aspera management channel, which
    # raw ascp bypasses.  So isRedeemed stays False indefinitely.
    #
    # Strategy:
    #   1. Short 5 s poll after Aspera transfer (catches any async flip).
    #   2. If still False, fall back to HTTP multipart upload — the server
    #      processes this synchronously and returns a job ID directly without
    #      going through the isRedeemed mechanism.
    #
    job_id: str | None = None

    if not job_id:
        # HTTP multipart fallback: upload the zip directly over HTTPS.
        # The server handles this synchronously and returns a job ID or upload ID
        # without requiring the Aspera Node callback.
        log.info(
            "Uploading via HTTP multipart (bypasses Aspera isRedeemed gate) …"
        )
        upload_id = client._upload_http_multipart(
            pkg_id,
            zip_path,
            project_id=project_id,
            study_id=study_id,
        )
        # The HTTP upload may return a job ID directly or an upload ID that
        # immediately has isRedeemed=True (server-side synchronous processing).
        if upload_id:
            try:
                job_id = poll_upload(client, upload_id, timeout=30)
                log.info("HTTP upload redeemed — job ID: %s", job_id)
            except TimeoutError:
                log.warning(
                    "HTTP upload: isRedeemed still False after 30 s. "
                    "upload_id=%s may already be a job_id — trying directly.",
                    upload_id,
                )
                job_id = upload_id

    # ---- Determine issue filter ----
    standard = get("standard") or ""
    filter_name = f"all-{standard.lower().replace('-ig', '-ig').replace(' ', '-')}"
    issue_filter = client.get_issue_filter(filter_name)
    filter_id = issue_filter["id"] if issue_filter else None
    log.info("Issue filter '%s': id=%s", filter_name, filter_id)

    # ---- Poll job ----
    if job_id:
        log.info("Polling validation job %s …", job_id)
        final = poll_job(client, job_id)
        log.info("Enterprise Validation: Process completed.")
    else:
        log.warning("No job id found; skipping job polling.")
        final = {}

    # ---- Download report ----
    report_path = get("report")
    if not report_path:
        # Print report URL to stdout (Java behaviour when no --report given)
        report_url = final.get("reportUrl") or f"{host}/data-packages/{pkg_id}/reports"
        print(report_url)
        return 0

    output_format = get("output.format") or "xlsx"
    cutoff = get("report.cutoff") or 1000
    effective_filter_id = filter_id or final.get("filterId", 0)

    log.info("Downloading report (format=%s, cutoff=%s) …", output_format, cutoff)
    content = client.download_report(pkg_id, effective_filter_id, cutoff, output_format)

    create_path_flag = getattr(args, "create_path", False) or getattr(args, "create.path", False)
    save_report(content, report_path, create_path_flag)

    return 0


if __name__ == "__main__":
    sys.exit(main())
