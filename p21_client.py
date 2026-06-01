#!/usr/bin/env python3
"""
Pinnacle 21 Enterprise CLI — Python equivalent of p21-client-2.7.1.jar

Works on Windows, Linux, and SAS Viya / Kubernetes containers — no Java
required, no Aspera daemon required when using HTTP upload mode.

Usage:
    # Standard run (HTTP upload — works everywhere including SAS Viya):
    python p21_client.py --api.key=<KEY> --web.host=<URL> \
        --project=<project> --study=<study> --datapackage=<package> \
        --source.sdtm=./Study-101/xpt \
        --standard=SDTM-IG --standard.version=3.3 \
        --report=./reports/report.xlsx

    # Or store connection details in a config file:
    python p21_client.py --config=pinnacle21.conf \
        --source.sdtm=./Study-101/xpt --report=./reports/report.xlsx

    # SAS Viya / container — explicit HTTP-only upload (no Aspera at all):
    python p21_client.py --api.key=<KEY> --web.host=<URL> \
        --upload.mode=http \
        --project=<project> --study=<study> --datapackage=<package> \
        --source.sdtm=./Study-101/xpt \
        --standard=SDTM-IG --standard.version=3.3 \
        --report=./reports/report.xlsx

    # Aspera with HTTP-only transport (UDP blocked by firewall):
    python p21_client.py --api.key=<KEY> --web.host=<URL> \
        --upload.mode=aspera --aspera.transport=http \
        --source.sdtm=aspera:///path/to/data \
        --report=./report.xlsx

Run `python p21_client.py --help` for the full parameter reference.
"""

from __future__ import annotations

import argparse
import json
import logging
import os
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
    adv.add_argument("--ascp.path", metavar="PATH",
                     help="Path to the ascp binary (Aspera). "
                          "If omitted, the binary is extracted from --p21.jar automatically.")
    adv.add_argument("--upload.mode", metavar="MODE", default="auto",
                     choices=["auto", "http", "aspera"],
                     help="Upload mechanism. 'http' sends the zip directly over HTTPS "
                          "(no Aspera, works in SAS Viya / containers). 'aspera' forces "
                          "the Aspera FASP path. 'auto' (default) uses HTTP unless the "
                          "source path has an aspera:// prefix.")
    adv.add_argument("--aspera.transport", metavar="MODE", default="fallback",
                     choices=["fasp", "fallback", "http"],
                     help="Aspera transport mode: 'fasp' (UDP only), 'fallback' (UDP with "
                          "HTTP fallback, default), or 'http' (HTTP/TCP only — use when "
                          "UDP port 33001 is blocked by a firewall). "
                          "For SAS Viya where UDP is blocked, use 'http'.")
    adv.add_argument("--p21.jar", metavar="PATH",
                     help="Path to p21-client-*.jar (used to extract the bundled ascp binary). "
                          "Auto-discovered in the current directory if omitted.")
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
    adv.add_argument("--scan-jar", action="store_true",
                     help="Scan the p21-client JAR for all API endpoint strings and exit. "
                          "Use with --p21.jar to specify the JAR path. "
                          "This diagnostic helps identify undocumented callback endpoints.")
    adv.add_argument("--dump-class", action="store_true",
                     help="Dump all string constants from Pinnacle 21 classes in the JAR. "
                          "This shows every URL fragment the JAR can use, even those "
                          "assembled at runtime by concatenation. Use with --p21.jar.")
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


def _dump_class_strings(jar_path: str, class_filter: str = "pinnacle21") -> None:
    """Extract and print all string constants from .class files whose path contains
    ``class_filter``.  This reveals every hard-coded URL fragment, log message,
    and field name used by the matching classes — even fragments that are
    assembled at runtime and would not appear in a simple regex scan.

    Usage:
        python p21_client.py --dump-class --p21.jar=p21-client-2.7.1.jar
    """
    import zipfile

    with zipfile.ZipFile(jar_path, "r") as zf:
        targets = [n for n in zf.namelist()
                   if n.endswith(".class") and class_filter.lower() in n.lower()]

    print(f"Found {len(targets)} class(es) matching '{class_filter}':\n")
    for entry in sorted(targets):
        with zipfile.ZipFile(jar_path, "r") as zf:
            try:
                data = zf.read(entry)
            except Exception:
                continue
        strings = _parse_class_constants(data)
        # Filter to non-trivial, printable strings (skip type descriptors / bytecode noise)
        interesting = [
            s for s in strings
            if (len(s) >= 4 and
                not s.startswith('(') and   # method signatures
                not s.startswith('[') and   # array descriptors
                not all(c in 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789/$_<>;()[]' for c in s))
        ]
        # Also keep any string with a '/' that could be a path
        paths = [s for s in strings if '/' in s and len(s) >= 3 and ' ' not in s[:20]]
        shown = sorted(set(interesting + paths))
        if shown:
            print(f"  {'─'*60}")
            print(f"  {entry}")
            print(f"  {'─'*60}")
            for s in shown:
                print(f"    {s!r}")
            print()


def _scan_jar_api_paths(jar_path: str) -> list[str]:
    """Scan a JAR file and extract all string constants that look like HTTP API paths.

    This is the key diagnostic for finding what REST endpoints the original
    p21-client JAR calls.  Java class files store string literals as UTF-8
    CONSTANT_Utf8 entries in the constant pool, so a raw byte scan for
    '/' patterns will find every hard-coded URL path in the JAR.

    Usage:
        python p21_client.py --scan-jar --p21.jar=p21-client-2.7.1.jar
    """
    import re
    import zipfile

    # Patterns we care about: anything that looks like an HTTP path segment.
    # We look for sequences starting with / and containing typical URL chars.
    path_re = re.compile(
        rb"/[a-zA-Z0-9_\-{}\[\]?=&.,;:$@%*+|!'()\\ ]{2,200}"
    )
    # Keywords that suggest a P21-specific path
    interesting = {
        "upload", "validate", "redeem", "aspera", "callback",
        "complete", "transfer", "package", "job", "report",
        "status", "process", "start", "stop", "finish", "notify",
        "trigger", "submit", "result", "cancel",
    }

    found: set[str] = set()
    with zipfile.ZipFile(jar_path, "r") as zf:
        for entry in zf.namelist():
            if not entry.endswith(".class"):
                continue
            try:
                data = zf.read(entry)
            except Exception:
                continue
            for m in path_re.finditer(data):
                raw = m.group()
                try:
                    s = raw.decode("utf-8").strip()
                except UnicodeDecodeError:
                    try:
                        s = raw.decode("ascii", errors="replace").strip()
                    except Exception:
                        continue
                # Must be printable and at least 4 chars
                if len(s) < 4 or not all(c.isprintable() for c in s):
                    continue
                found.add(s)

    # Filter to paths that contain at least one P21-relevant keyword
    results = sorted(
        p for p in found
        if any(kw in p.lower() for kw in interesting)
    )
    return results


def _find_jar(hint: str | None = None) -> str | None:
    """Locate the p21-client JAR file.

    Search order:
      1. The explicit --p21.jar hint.
      2. Any p21-client-*.jar in the directory containing p21_client.py.
      3. Any p21-client-*.jar in the current working directory.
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
      client-redistributables/etc/*   (license, keys, conf)

    Returns the path to the extracted ascp binary, or None if not found.
    """
    import platform, stat, zipfile

    system = platform.system().lower()
    machine = platform.machine().lower()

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
    ascp_dest  = dest_dir / exe

    # Candidate directories to check / extract into, in preference order.
    candidates = [
        dest_dir,
        Path.home() / ".p21cli" / "aspera_bin",
        Path(os.path.abspath(__file__)).parent / "aspera_bin",
    ]

    # If ascp was already extracted in a previous run, reuse it immediately
    # without touching the binary — avoids Windows security software blocking
    # an overwrite of a just-scanned executable.
    # Still open the JAR to (re-)extract any missing support files (SSH keys, etc.)
    for candidate in candidates:
        existing = candidate / exe
        if existing.is_file():
            log.info("Using previously extracted ascp: %s", existing)
            # Ensure the SSH keys and other support files are also present
            try:
                with zipfile.ZipFile(jar_path) as z:
                    for entry in z.namelist():
                        if entry.startswith(etc_prefix) and not entry.endswith("/"):
                            fname = os.path.basename(entry)
                            out   = candidate / fname
                            if not out.exists():
                                log.debug("  extracting missing support file: %s", fname)
                                with z.open(entry) as src, open(out, "wb") as dst:
                                    dst.write(src.read())
            except Exception as e:
                log.debug("Could not refresh support files from JAR: %s", e)
            return str(existing)

    try:
        with zipfile.ZipFile(jar_path) as z:
            entries = z.namelist()

            # Extract ascp binary
            ascp_entry = bin_prefix + exe
            if ascp_entry not in entries:
                log.warning("ascp binary not found in JAR at %s", ascp_entry)
                return None

            # Find a writable extraction directory.
            for candidate in candidates:
                try:
                    candidate.mkdir(parents=True, exist_ok=True)
                    dest_dir = candidate
                    ascp_dest = dest_dir / exe
                    break
                except OSError as mk_err:
                    log.debug("Cannot create %s: %s — trying next location", candidate, mk_err)
            else:
                log.warning("Could not create any extraction directory for ascp")
                return None

            log.info("Extracting ascp from JAR (%s) → %s", ascp_entry, ascp_dest)
            with z.open(ascp_entry) as src, open(ascp_dest, "wb") as dst:
                dst.write(src.read())

            # Also extract all DLLs / support files for this platform
            for entry in entries:
                if entry.startswith(bin_prefix) and entry != ascp_entry:
                    fname = os.path.basename(entry)
                    out   = dest_dir / fname
                    with z.open(entry) as src, open(out, "wb") as dst:
                        dst.write(src.read())
                    log.debug("  extracted support file: %s", fname)

            # Extract etc/ files (license, SSH keys, aspera.conf)
            for entry in entries:
                if entry.startswith(etc_prefix) and not entry.endswith("/"):
                    fname = os.path.basename(entry)
                    out   = dest_dir / fname
                    with z.open(entry) as src, open(out, "wb") as dst:
                        dst.write(src.read())
                    log.debug("  extracted etc file: %s", fname)

        # Make executable on Unix
        if system != "windows":
            ascp_dest.chmod(ascp_dest.stat().st_mode | stat.S_IEXEC | stat.S_IXGRP | stat.S_IXOTH)

        log.info("ascp extracted successfully: %s", ascp_dest)
        return str(ascp_dest)

    except Exception as exc:
        log.warning("Failed to extract ascp from JAR: %s", exc)
        return None


def _extract_aspera_keys(jar_hint: str | None, dest_dir: Path) -> None:
    """Extract just the Aspera etc/ key files from the JAR into dest_dir.

    This is called even when a system ascp is used, because newer Aspera Connect
    installations no longer ship asperaweb_id_dsa.openssh — we pull it from the
    JAR instead.  The key is tiny (207 bytes) and has no passphrase, making it
    safe for automated token-based auth with ascp -i.
    """
    jar_path = _find_jar(jar_hint)
    if not jar_path:
        log.debug("No JAR found; cannot extract Aspera SSH keys.")
        return
    etc_prefix = "client-redistributables/etc/"
    try:
        dest_dir.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(jar_path) as z:
            for entry in z.namelist():
                if entry.startswith(etc_prefix) and not entry.endswith("/"):
                    fname = os.path.basename(entry)
                    out = dest_dir / fname
                    if not out.exists():
                        with z.open(entry) as src, open(out, "wb") as dst:
                            dst.write(src.read())
                        log.debug("Extracted Aspera key/conf: %s → %s", fname, out)
    except Exception as exc:
        log.debug("Could not extract Aspera keys from JAR: %s", exc)


def _find_ascp(hint: str | None = None, jar_hint: str | None = None,
               extract_dir: Path | None = None) -> str | None:
    """Locate the ascp binary.

    Search order:
      1. The explicit --ascp.path hint (if given).
      2. Common Aspera Connect installation directories.
      3. PATH (via shutil.which).
      4. Extract from the p21-client JAR (found via --p21.jar or auto-discovery).
    """
    import shutil

    candidates: list[str] = []
    if hint:
        candidates.append(hint)

    # Windows – Aspera Connect (several possible install locations)
    appdata  = os.environ.get("LOCALAPPDATA", "")
    appdata2 = os.environ.get("APPDATA", "")
    prog_files = os.environ.get("ProgramFiles", r"C:\Program Files")
    prog_x86   = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    for base in filter(None, [appdata, appdata2, prog_files, prog_x86]):
        for sub in (
            r"Programs\Aspera\Aspera Connect\bin\ascp.exe",
            r"Aspera\Aspera Connect\bin\ascp.exe",
            r"IBM\Aspera Connect\bin\ascp.exe",
            r"IBM\Aspera\bin\ascp.exe",
        ):
            candidates.append(os.path.join(base, sub))
    # macOS
    for mac_path in (
        "/Applications/Aspera Connect.app/Contents/Resources/ascp",
        os.path.expanduser("~/Applications/Aspera Connect.app/Contents/Resources/ascp"),
    ):
        candidates.append(mac_path)
    # Linux
    candidates += ["/opt/aspera/bin/ascp", os.path.expanduser("~/.aspera/connect/bin/ascp")]

    for c in candidates:
        if os.path.isfile(c):
            log.debug("Found ascp at: %s", c)
            return c

    found = shutil.which("ascp")
    if found:
        log.debug("Found ascp on PATH: %s", found)
        return found

    # Last resort: extract from JAR
    jar = _find_jar(jar_hint)
    if jar and extract_dir:
        log.info("ascp not found locally; extracting from JAR: %s", jar)
        return _extract_ascp_from_jar(jar, extract_dir)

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
        # Set by upload_via_aspera so the orchestration fallback can access
        # Aspera-specific context (destination, token, etc.) without needing
        # them returned explicitly.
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

        IBM Aspera Connect daemon listens on:
          • port 33024  — HTTP (no TLS) — most reliable in our tests
          • port 33003  — HTTPS with a self-signed certificate

        Root cause of previous probe failure: Python's default SSL context could
        not negotiate a TLS session with the daemon's self-signed cert, causing
        every HTTPS probe to time out at 3 s.  We now use a maximally permissive
        SSLContext so the handshake succeeds regardless of cert or cipher.
        """
        import socket as _socket
        import ssl as _ssl

        # ------------------------------------------------------------------
        # Build a maximally permissive SSL session for the HTTPS probe.
        # The Aspera Connect daemon uses a localhost self-signed cert and may
        # use non-default cipher suites that fail Python's stricter defaults.
        # ------------------------------------------------------------------
        try:
            _tls_ctx = _ssl.SSLContext(_ssl.PROTOCOL_TLS_CLIENT)
            _tls_ctx.check_hostname = False
            _tls_ctx.verify_mode    = _ssl.CERT_NONE
            try:
                _tls_ctx.set_ciphers("ALL:@SECLEVEL=0")
            except _ssl.SSLError:
                _tls_ctx.set_ciphers("DEFAULT")
            try:
                _tls_ctx.minimum_version = _ssl.TLSVersion.TLSv1
            except AttributeError:
                pass  # Python 3.6 doesn't have TLSVersion
        except Exception:
            _tls_ctx = None

        # Build a requests Session with the permissive adapter for HTTPS
        from requests.adapters import HTTPAdapter
        try:
            from urllib3.util.ssl_ import create_urllib3_context as _mk_ctx
            class _PermissiveAdapter(HTTPAdapter):
                def init_poolmanager(self, *a, **kw):
                    ctx = _mk_ctx()
                    ctx.check_hostname = False
                    ctx.verify_mode    = _ssl.CERT_NONE
                    try:
                        ctx.set_ciphers("ALL:@SECLEVEL=0")
                    except Exception:
                        pass
                    try:
                        ctx.minimum_version = _ssl.TLSVersion.TLSv1
                    except Exception:
                        pass
                    kw["ssl_context"] = ctx
                    super().init_poolmanager(*a, **kw)
        except Exception:
            _PermissiveAdapter = HTTPAdapter  # fallback: use default

        daemon_session = requests.Session()
        daemon_session.mount("https://", _PermissiveAdapter())

        # Headers required by the Aspera Connect HTTP API.
        headers = {
            "X-Requested-With": "XMLHttpRequest",
            "Content-Type":     "application/json",
        }

        # Ordered candidate probes: (scheme, port, api_prefix, info_path)
        # Ordered from most-likely to least-likely to save time.
        PROBES = [
            # Connect 3.9+ HTTP (port 33024, no TLS — most reliable)
            ("http",  33024, "/v6/connect",  "/info"),
            ("http",  33024, "/v5/connect",  "/info"),
            ("http",  33024, "",             "/"),
            # Connect 3.9+ HTTPS (port 33003)
            ("https", 33003, "/v6/connect",  "/info"),
            ("https", 33003, "/v5/connect",  "/info"),
            ("https", 33003, "",             "/"),
            # Transfers endpoint fallback (daemon running but /info is absent)
            ("http",  33024, "/v6/connect",  "/transfers/activity"),
            ("https", 33003, "/v6/connect",  "/transfers/activity"),
        ]

        checked_ports: set[int] = set()
        for scheme, port, api, probe_path in PROBES:
            # TCP port check (once per port)
            if port not in checked_ports:
                try:
                    sock = _socket.socket(_socket.AF_INET, _socket.SOCK_STREAM)
                    sock.settimeout(0.5)
                    result = sock.connect_ex(("127.0.0.1", port))
                    sock.close()
                    if result != 0:
                        log.debug("Aspera daemon port %d closed — skipping.", port)
                        # Mark all entries for this port as checked/skip
                        checked_ports.add(port)
                        continue
                    log.info("Port %d is open — probing Aspera Connect daemon …", port)
                    checked_ports.add(port)
                except Exception:
                    checked_ports.add(port)
                    continue
            elif port not in {p for _, p, _, _ in PROBES if p in checked_ports}:
                continue

            url = f"{scheme}://127.0.0.1:{port}{api}{probe_path}"
            try:
                sess = daemon_session if scheme == "https" else requests.Session()
                r = sess.get(url, timeout=5, headers=headers, verify=False)
                log.debug("  %s → %d  %.80s", url, r.status_code, r.text)
                if r.ok or r.status_code in (204, 403, 405):
                    # 403/405 means the daemon IS there but requires auth or
                    # different method — we still found it.
                    try:
                        info = r.json() if r.ok else {}
                    except Exception:
                        info = {}
                    log.info(
                        "Aspera Connect daemon found: %s%s  (version=%s)",
                        f"{scheme}://127.0.0.1:{port}", api,
                        info.get("version", "?"),
                    )
                    return (f"{scheme}://127.0.0.1:{port}", api)
            except Exception as exc:
                log.debug("  %s failed: %s", url, exc)

        # ---------------------------------------------------------------
        # Last resort: try http.client directly (bypasses urllib3/requests
        # SSL restrictions that may block TLS 1.0/1.1 handshakes) and then
        # curl subprocess (uses Windows Schannel which is fully permissive).
        # ---------------------------------------------------------------
        found = self._probe_daemon_fallback()
        if found:
            return found

        log.info(
            "Aspera Connect daemon not found on ports 33024/33003. "
            "Root cause: the daemon uses FaspManager Node API callbacks that set "
            "isRedeemed=True server-side; raw ascp does not trigger these callbacks. "
            "Diagnosis: run  netstat -ano | findstr 33003  and confirm the "
            "Aspera Connect process owns that port. If Python TLS cannot negotiate "
            "with the daemon cert, try:  curl -sk https://127.0.0.1:33003/v6/connect/info"
        )
        return None

    def _probe_daemon_fallback(self) -> tuple[str, str] | None:
        """Try http.client (avoids urllib3 restrictions) then curl subprocess."""
        import http.client as _http
        import ssl as _ssl

        API_PATHS = ["/v6/connect", "/v5/connect", ""]
        INFO_PATHS = ["/info", "/transfers/activity", "/"]

        # --- Attempt 1: http.client with a hand-rolled SSL context ---
        for api in API_PATHS:
            for info in INFO_PATHS:
                path = api + info
                try:
                    ctx = _ssl.SSLContext(_ssl.PROTOCOL_TLS)  # type: ignore[attr-defined]
                    ctx.check_hostname = False
                    ctx.verify_mode = _ssl.CERT_NONE
                    # Remove any OP_NO_TLSv1 / OP_NO_TLSv1_1 flags
                    for flag_name in ("OP_NO_TLSv1", "OP_NO_TLSv1_1"):
                        try:
                            ctx.options &= ~getattr(_ssl, flag_name, 0)
                        except Exception:
                            pass
                    try:
                        ctx.set_ciphers("ALL:@SECLEVEL=0")
                    except _ssl.SSLError:
                        try:
                            ctx.set_ciphers("ALL")
                        except Exception:
                            pass
                    conn = _http.HTTPSConnection(
                        "127.0.0.1", 33003, context=ctx, timeout=6
                    )
                    conn.request(
                        "GET", path,
                        headers={"X-Requested-With": "XMLHttpRequest"},
                    )
                    resp = conn.getresponse()
                    body = resp.read().decode("utf-8", errors="replace")
                    conn.close()
                    log.info(
                        "http.client probe https://127.0.0.1:33003%s → %d",
                        path, resp.status,
                    )
                    if resp.status in (200, 204, 403, 405):
                        log.info(
                            "Aspera Connect daemon confirmed via http.client at "
                            "https://127.0.0.1:33003%s", api
                        )
                        return ("https://127.0.0.1:33003", api)
                except Exception as exc:
                    log.debug("http.client probe 33003%s%s: %s", api, info, exc)

        # --- Attempt 2: subprocess curl (Windows 10+ has curl built-in) ---
        import subprocess as _sp
        for api in ("/v6/connect", "/v5/connect", ""):
            url = f"https://127.0.0.1:33003{api}/info"
            try:
                result = _sp.run(
                    ["curl", "-sk", "--max-time", "5",
                     "-H", "X-Requested-With: XMLHttpRequest",
                     "-w", "\nHTTP_STATUS:%{http_code}", url],
                    capture_output=True, text=True, timeout=8,
                )
                stdout = result.stdout or ""
                if "HTTP_STATUS:200" in stdout or "HTTP_STATUS:204" in stdout:
                    log.info(
                        "Aspera Connect daemon confirmed via curl at %s", url
                    )
                    return ("https://127.0.0.1:33003", api)
                if "HTTP_STATUS:" in stdout:
                    code = stdout.split("HTTP_STATUS:")[-1].strip()
                    log.debug("curl %s → %s  %s", url, code, stdout[:200])
                    if code in ("403", "405"):
                        return ("https://127.0.0.1:33003", api)
            except FileNotFoundError:
                log.debug("curl not found on PATH — skipping curl probe")
                break
            except Exception as exc:
                log.debug("curl probe %s: %s", url, exc)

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
        The UUID is needed to pass to trigger_validate() as the ``remote``
        value — this is what FaspManager gives the JAR and what the P21 server
        uses to look up the completed transfer.
        """

        found = self._find_daemon()
        if not found:
            return None

        base_url, api = found

        # Build transfer spec — same fields used by FaspManager / AW4 SDK.
        transfer_request: dict = {
            "direction":    "send",
            "remote_host":  remote_host,
            "remote_user":  remote_user,
            "authentication": "token",
            "token":        token,
            "ssh_port":     ssh_port,
            "fasp_port":    fasp_port,
            "create_dir":   True,
            "paths": [{"source": source_path, "destination": destination}],
        }
        if target_rate_kbps:
            transfer_request["target_rate_kbps"] = target_rate_kbps

        body = {"transfer_requests": [{"transfer_request": transfer_request}]}
        headers = {
            "Content-Type":     "application/json",
            "X-Requested-With": "XMLHttpRequest",
        }

        start_url = f"{base_url}{api}/transfers/start"
        log.info("Submitting transfer to Aspera Connect daemon: %s", start_url)
        try:
            resp = requests.post(start_url, json=body, headers=headers, timeout=10)
        except Exception as exc:
            log.warning("Daemon transfer submission failed: %s", exc)
            return None

        if not resp.ok:
            log.warning("Daemon rejected transfer request (%d): %s",
                        resp.status_code, resp.text[:500])
            return None

        data = resp.json()
        specs = data.get("transfer_specs") or data.get("transfers") or []
        if not specs:
            log.warning("Daemon response contained no transfer_specs: %s", data)
            return None

        xfer_uuid = specs[0].get("uuid") or specs[0].get("id")
        log.info("Transfer started via daemon. UUID: %s", xfer_uuid)

        # Poll until the daemon reports completion or failure.
        status_url = f"{base_url}{api}/transfers/activity"
        deadline = time.time() + 600  # 10-minute hard cap
        last_pct: float = -1.0
        while time.time() < deadline:
            time.sleep(3)
            try:
                sr = requests.get(status_url, timeout=5, headers=headers)
                if not sr.ok:
                    continue
                activities = sr.json()
                # Find our transfer in the activity list.
                xfers = activities if isinstance(activities, list) \
                        else activities.get("transfers", [])
                for xf in xfers:
                    if xf.get("uuid") == xfer_uuid or xf.get("id") == xfer_uuid:
                        status  = xf.get("status", "")
                        pct     = float(xf.get("percentage", 0))
                        if pct != last_pct:
                            log.info("  daemon transfer: %s  %.0f%%", status, pct * 100)
                            last_pct = pct
                        if status in ("completed",):
                            return xfer_uuid   # ← return UUID, not True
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
            ])

        for method, path, body in attempts:
            try:
                if method == "PATCH":
                    url = self._url(path)
                    log.info("PATCH %s", url)
                    r = self.session.patch(url, json=body, verify=self.verify)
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
            "Falling back to polling GET /uploads/%s for up to 600 s. "
            "TIP: run --dump-class to find the exact callback URL the JAR uses.",
            upload_key, upload_key,
        )
        return False

    def upload_via_aspera(
        self,
        pkg_id: int,
        project_id: int,
        study_id: int,
        zip_path: Path,
        ascp_binary: str | None,
        transfer_rate_kbps: int | None,
        ascp_dir: Path | None = None,
        aspera_transport: str = "fallback",
    ) -> str:
        """Upload data to P21 Enterprise via the Aspera FASP protocol.

        The original Java client (PI-Upload command) uses a two-phase approach:
          1. POST /data-packages/{id}/upload with form fields:
               project.id, study.id, dataPackage.id, aspera-file
             The server responds with an UploadDataResponse that contains the
             Aspera receiver credentials (token, remote_host, remote_user, ssh_port,
             fasp_port, destination path, etc.).
          2. Invoke the ascp binary to push the zipped file to the Aspera receiver.

        Returns the upload key used for polling /uploads/{key}.
        """
        log.info("Initiating Aspera upload session for data package %s …", pkg_id)

        # Phase 1: register the upload with the server and obtain Aspera credentials.
        form = {
            "project.id":    str(project_id),
            "study.id":      str(study_id),
            "dataPackage.id": str(pkg_id),
            "aspera-file":   str(zip_path),
        }
        log.debug("Upload POST form: %s", form)
        r = self.post(f"/data-packages/{pkg_id}/upload", data=form)
        log.debug("Upload POST response %d: %s", r.status_code, r.text[:1000])

        if not r.ok:
            raise RuntimeError(
                f"Upload session initiation failed (HTTP {r.status_code}): {r.text[:500]}\n"
                "Required form fields: project.id, study.id, dataPackage.id, aspera-file"
            )

        resp = r.json()
        log.info("Upload session response: %s", json.dumps(resp, indent=2)[:2000])

        # Parse UploadDataResponse fields (snake_case JSON property names)
        remote_host  = resp.get("remote_host")
        remote_user  = resp.get("remote_user")
        token        = resp.get("token")
        ssh_port     = int(resp.get("ssh_port") or 33001)
        fasp_port    = int(resp.get("fasp_port") or 33001)
        cipher       = resp.get("cipher", "aes128")
        target_rate  = int(resp.get("target_rate_kbps") or 0)
        min_rate     = int(resp.get("min_rate_kbps") or 0)

        # Destination path on the Aspera server
        paths       = resp.get("paths") or []
        destination = (
            paths[0].get("destination") if paths
            else resp.get("destination_root") or "/"
        )

        # The upload key for polling (/uploads/{key}).
        # JAR logs show the upload POST response returns:
        #   {"id": <pkgId>, "uuid": "<uploadKey>", ...}
        # where uuid (e.g. "141-YoWHxz") IS the upload key.
        # May also be explicit in "uploadKey" / "upload_key", or encoded as the
        # first directory component of the destination path.
        upload_key = str(
            resp.get("uuid") or resp.get("uploadKey") or resp.get("upload_key") or ""
        )
        if not upload_key and destination:
            parts = [p for p in destination.replace("\\", "/").split("/") if p]
            if parts:
                upload_key = parts[0]   # e.g. "111-a6mkzZ"
                log.debug("Derived upload key from destination path: %s", upload_key)

        log.info(
            "Aspera session: host=%s user=%s sshPort=%d faspPort=%d dest=%s uploadKey=%s cipher=%s",
            remote_host, remote_user, ssh_port, fasp_port, destination, upload_key, cipher,
        )
        # Store context so orchestration-level fallbacks (trigger_validate) have
        # the full Aspera session info without needing it returned explicitly.
        self._last_aspera_context = {
            "destination": destination,
            "token": token,
            "remote_host": remote_host,
            "remote_user": remote_user,
            "upload_key": upload_key,
        }

        if not remote_host:
            raise RuntimeError(
                f"Aspera upload response missing remote_host. Full response:\n"
                f"{json.dumps(resp, indent=2)[:1000]}"
            )

        if not ascp_binary:
            raise RuntimeError(
                "ascp binary not found. Either:\n"
                "  • Install Aspera Connect (free) and re-run:\n"
                "    https://www.ibm.com/aspera/connect/\n"
                "    After installing, ascp.exe and its required DLLs will be\n"
                "    detected automatically from the Aspera Connect bin folder.\n"
                "  • Or pass --ascp.path=<full path to ascp.exe> if you have\n"
                "    Aspera Connect installed in a non-default location.\n"
                "\n"
                "Note: the ascp.exe extracted from the JAR alone is not self-contained\n"
                "on Windows — it needs SSLEAY32.dll and other OpenSSL DLLs that ship\n"
                "with Aspera Connect but are not bundled inside the JAR."
            )

        # Phase 2: push the zip file via ascp.
        import subprocess

        cmd: list[str] = [ascp_binary]

        # Transfer rate (user override takes precedence over server cap)
        effective_rate = transfer_rate_kbps or target_rate
        if effective_rate:
            cmd += ["-l", str(effective_rate)]
        if min_rate:
            cmd += ["-m", str(min_rate)]

        # -y controls the transport policy:
        #   0 = FASP (UDP) only
        #   1 = FASP with HTTP fallback  <-- "fallback" mode, good default
        #   2 = HTTP only (use when UDP is blocked by firewall)
        # ascp -y values: 0=FASP only, 1=FASP+HTTP fallback, F=HTTP fallback only
        # (older ascp builds use 0/1/F rather than 0/1/2)
        transport_flag = {"fasp": "0", "fallback": "1", "http": "F"}.get(
            (aspera_transport or "fallback").lower(), "1"
        )
        log.info(
            "Aspera transport mode: %s (-y %s)%s",
            aspera_transport,
            transport_flag,
            " — UDP FASP disabled, using HTTP tunnel" if transport_flag == "2" else
            " — will fall back to HTTP if UDP port is blocked" if transport_flag == "1" else "",
        )

        # Encryption: use the cipher from the upload response.
        # The server specifies the required cipher (e.g. "aes-256", "aes-128").
        # Passing -T (no encryption) when the server expects aes-256 can prevent
        # the Aspera HSTS post-transfer callback from firing, which keeps
        # isRedeemed=False and makes /validate return "No sources were found".
        # Map the server cipher name to the ascp -c flag value.
        cipher_lower = (cipher or "aes-128").lower().replace("-", "")
        cipher_map = {
            "aes256": "aes-256",
            "aes192": "aes-192",
            "aes128": "aes-128",
            "none":   "none",
        }
        ascp_cipher = cipher_map.get(cipher_lower, "aes-128")

        cmd += [
            "-v",               # verbose
            "-k", "1",          # resume at file level
            "-P", str(ssh_port),
            "-O", str(fasp_port),
            "-d",               # create destination directory if needed
            "-y", transport_flag,  # transport policy (see above)
            "--retry-timeout=0",   # don't retry on failure (fail fast)
        ]
        if ascp_cipher == "none":
            cmd += ["-T"]       # explicitly disable encryption
        else:
            cmd += ["-c", ascp_cipher]   # match the server-required cipher
        log.info("Aspera cipher: %s (server said %r)", ascp_cipher, cipher)
        if token:
            cmd += ["-W", token]   # token auth (-W is the flag in older ascp builds)

        # Locate asperaweb_id_dsa.openssh — the standard no-passphrase DSA key
        # that all Aspera servers accept for token-authenticated transfers.
        # We intentionally do NOT fall back to aspera_tokenauth_id_rsa because
        # that key is passphrase-protected in modern Aspera Connect installations,
        # which causes ascp to hang waiting for interactive input.
        # If neither key is found we omit -i entirely and let ascp use the SSH
        # agent or rely on the token alone (works with some server configs).
        ssh_key_names = ["asperaweb_id_dsa.openssh"]   # DSA only — no passphrase
        ssh_key_dirs: list[Path] = []
        if ascp_dir:
            ssh_key_dirs.append(ascp_dir)
        ascp_bin_dir = Path(ascp_binary).parent
        ssh_key_dirs.append(ascp_bin_dir)
        ssh_key_dirs.append(ascp_bin_dir.parent / "etc")
        for env_var in ("APPDATA", "LOCALAPPDATA"):
            base = os.environ.get(env_var, "")
            if base:
                ssh_key_dirs.append(Path(base) / "Aspera" / "Aspera Connect" / "etc")
                ssh_key_dirs.append(Path(base) / "IBM" / "Aspera Connect" / "etc")
        for pf_var in ("ProgramFiles", "ProgramFiles(x86)"):
            pf = os.environ.get(pf_var, "")
            if pf:
                ssh_key_dirs.append(Path(pf) / "Aspera" / "Aspera Connect" / "etc")
                ssh_key_dirs.append(Path(pf) / "IBM" / "Aspera Connect" / "etc")

        # Also try extracting the key directly from the JAR on the fly if it
        # hasn't been placed in ascp_dir yet.
        if ascp_dir:
            jar_for_key = _find_jar(None)
            if jar_for_key:
                _extract_aspera_keys(jar_for_key, ascp_dir)

        ssh_key: Path | None = None
        for key_name in ssh_key_names:
            for key_dir in ssh_key_dirs:
                candidate = key_dir / key_name
                if candidate.is_file():
                    ssh_key = candidate
                    break
            if ssh_key:
                break

        if ssh_key:
            log.info("Using Aspera SSH key: %s", ssh_key)
            cmd += ["-i", str(ssh_key)]
        else:
            log.info(
                "asperaweb_id_dsa.openssh not found locally — omitting -i and "
                "relying on token auth alone. If auth fails, pass --p21.jar so "
                "the key can be extracted from the bundled JAR."
            )

        cmd += [str(zip_path), f"{remote_user}@{remote_host}:{destination}"]

        # ------------------------------------------------------------------
        # Prefer the Aspera Connect daemon (localhost:33024 / 33003) over a
        # direct ascp subprocess.  The daemon is a trusted process that:
        #   1. bypasses corporate endpoint-security UDP blocks
        #   2. fires FaspManager application-level callbacks that the P21
        #      server uses to detect transfer completion (isRedeemed=True)
        #   3. returns a transfer UUID that the P21 /validate endpoint can
        #      use to look up the completed transfer
        # This matches how both the original p21-client JAR (FaspManager)
        # and the P21 browser UI (Aspera Connect browser extension) work.
        # ------------------------------------------------------------------
        daemon_uuid = self._transfer_via_aspera_daemon(
            remote_host=remote_host,
            remote_user=remote_user,
            ssh_port=ssh_port,
            fasp_port=fasp_port,
            token=token,
            source_path=str(zip_path),
            destination=destination,
            target_rate_kbps=effective_rate,
        )
        if daemon_uuid is not None:
            log.info(
                "Transfer complete via Aspera Connect daemon (UUID=%s). "
                "Sending completion notification and polling for auto-job (up to 60 s) …",
                daemon_uuid,
            )
            # Attempt to notify the P21 server even for daemon transfers —
            # the FaspManager callback fires inside the JAR JVM, not inside
            # the Connect daemon, so the daemon completing a transfer alone
            # does not guarantee the P21-side listener ran.
            self._notify_aspera_complete(pkg_id, upload_key, token)
            auto_job = _poll_for_auto_job(self, upload_key, timeout=60)
            if auto_job:
                log.info("Server auto-created job %s.", auto_job)
                return auto_job
            # Daemon transfer done but no job yet — the main orchestration's
            # poll_upload (600 s) will keep polling.  Return upload_key so
            # it can continue to watch /uploads/{key} for isRedeemed=True.
            log.info(
                "No job ID after 60 s daemon poll — returning upload key %s "
                "for continued polling by orchestration.",
                upload_key,
            )
            self._last_aspera_context = {
                "upload_key": upload_key,
                "destination": destination,
                "token": token,
                "remote_host": remote_host,
                "remote_user": remote_user,
                "pkg_id": pkg_id,
            }
            return upload_key

        # ---------------------------------------------------------
        # Daemon not available — fall back to direct ascp subprocess.
        # ---------------------------------------------------------
        ascp_cwd = str(Path(ascp_binary).parent)
        log.info("Aspera Connect daemon unavailable; invoking ascp directly.")
        # Log the full command (mask token for readability)
        cmd_display = []
        skip_next = False
        for tok in cmd:
            if skip_next:
                cmd_display.append("<TOKEN>")
                skip_next = False
            elif tok == "-W":
                cmd_display.append(tok)
                skip_next = True
            else:
                cmd_display.append(tok)
        log.info("ascp command: %s", " ".join(str(c) for c in cmd_display))
        log.info("Waiting for ascp to complete (timeout=120s) …")
        log.info(
            "NOTE: ascp uses UDP port %d for the FASP data channel. "
            "If it hangs here, UDP %d may be blocked.",
            fasp_port, fasp_port,
        )

        import sys as _sys
        proc = subprocess.Popen(
            cmd,
            stdout=_sys.stdout,
            stderr=_sys.stderr,
            cwd=ascp_cwd,
        )
        # Allow up to 30 minutes for large datasets (ascp timeout).
        # HTTP fallback mode (-y F) over a slow link can take longer than
        # the old 120 s default.
        ascp_timeout = 1800
        try:
            returncode = proc.wait(timeout=ascp_timeout)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()
            transport_hint = (
                "Add --aspera.transport=http to force TCP/HTTPS if UDP is blocked."
                if transport_flag != "F" else
                "HTTP fallback (-y F) timed out — check server connectivity on "
                f"TCP port {ssh_port}."
            )
            raise RuntimeError(
                f"ascp timed out after {ascp_timeout // 60} min.\n"
                f"  Transport mode: {aspera_transport} (-y {transport_flag})\n"
                f"  {transport_hint}\n"
                f"  The Aspera Connect daemon was also unavailable."
            )
        if returncode != 0:
            raise RuntimeError(f"ascp exited with code {returncode}.")
        log.info("ascp transfer complete.")

        # With FaspManager (the original JAR) a Java callback fires after the
        # transfer and the listener calls the P21 REST API to signal completion,
        # which sets isRedeemed=True within ~4 s.  Raw ascp has no such callback,
        # so we replicate it ourselves: try every plausible completion endpoint
        # and log ALL non-404 responses so we can identify the correct one.
        self._notify_aspera_complete(pkg_id, upload_key, token)

        # Regardless of whether our notification hit a real endpoint, return
        # the upload_key so the orchestration's poll_upload() can watch
        # GET /uploads/{key} for isRedeemed=True and jobId.
        log.info(
            "Returning upload key %s for polling (GET /uploads/%s). "
            "If isRedeemed stays False after 120 s, run --dump-class to find "
            "the exact callback URL the JAR uses, then open an issue.",
            upload_key, upload_key,
        )
        # Store context so the orchestration can pass it to trigger_validate
        # if the upload-status poll times out.
        self._last_aspera_context = {
            "upload_key": upload_key,
            "destination": destination,
            "token": token,
            "remote_host": remote_host,
            "remote_user": remote_user,
            "pkg_id": pkg_id,
        }
        return upload_key

    def _upload_http_multipart(
        self,
        pkg_id: int,
        zip_path: Path,
        project_id: int | None = None,
        study_id: int | None = None,
    ) -> str:
        """Upload a zip archive via plain HTTPS multipart POST.

        This is the preferred path for SAS Viya / container environments where
        neither the Aspera FASP daemon nor UDP port 33001 is available.  The
        server receives the file bytes directly over TLS — no ascp, no Java,
        no UDP.

        The P21 server's upload endpoint accepts three kinds of POST:
          A) Aspera initiation  — form with ``aspera-file`` (file path only,
             no actual bytes).  Returns Aspera credentials JSON.
          B) HTTP file upload   — multipart form with an actual ``file`` part.
             Returns an upload-status JSON with an ``id`` / ``uploadKey``.
          C) Minimal JSON body  — ``{"source": "..."}`` for server-side sources.

        We send form (B).  If the server returns Aspera credentials (missing the
        ``id`` / ``uploadKey`` fields), it only supports Aspera and the caller
        must fall back to upload_via_aspera().

        Returns the upload key string for polling.
        Raises RuntimeError if the server rejects the HTTP upload.
        """
        log.info("Uploading %s via HTTP multipart to /data-packages/%s/upload …",
                 zip_path.name, pkg_id)

        # Form fields mirrored from UploadEntCommand (project.id, study.id,
        # dataPackage.id are all required by the server).
        form_data: dict[str, str] = {"dataPackage.id": str(pkg_id)}
        if project_id is not None:
            form_data["project.id"] = str(project_id)
        if study_id is not None:
            form_data["study.id"] = str(study_id)

        log.info("HTTP multipart form fields: %s  file: %s (%d bytes)",
                 form_data, zip_path.name, zip_path.stat().st_size)

        with open(zip_path, "rb") as fh:
            r = self.post(
                f"/data-packages/{pkg_id}/upload",
                data=form_data,
                files={"file": (zip_path.name, fh, "application/zip")},
            )

        log.info("HTTP upload response %d: %s", r.status_code, r.text[:2000])

        if not r.ok:
            # Surface the exact server error — this is the most useful
            # diagnostic when the server requires Aspera and won't accept HTTP.
            raise RuntimeError(
                f"HTTP multipart upload failed (HTTP {r.status_code}): "
                f"{r.text[:800]}\n"
                "If the server requires Aspera, add --upload.mode=aspera and "
                "ensure --ascp.path or --p21.jar is set."
            )

        try:
            resp = r.json()
        except Exception:
            raise RuntimeError(
                f"HTTP upload returned non-JSON ({r.status_code}): {r.text[:400]}"
            )

        # Detect Aspera-credentials response (server wants Aspera, not HTTP).
        # The Aspera response always has ``token`` and ``remote_host``.
        if resp.get("token") and resp.get("remote_host"):
            raise RuntimeError(
                "Server responded with Aspera credentials instead of an upload "
                "confirmation.  This P21 instance requires Aspera FASP for "
                "uploads.  Re-run with --upload.mode=aspera "
                "(and --aspera.transport=http for HTTP-only mode on SAS Viya)."
            )

        # Parse upload key from whatever field the server uses.
        upload_key = str(
            resp.get("uploadKey")
            or resp.get("upload_key")
            or resp.get("uuid")
            or resp.get("id")
            or resp.get("uploadId")
            or ""
        )

        # Derive from paths[].destination if no explicit key.
        if not upload_key:
            paths = resp.get("paths") or []
            if paths:
                dest = (paths[0].get("destination") or "").replace("\\", "/")
                parts = [p for p in dest.split("/") if p]
                if parts:
                    upload_key = parts[0]
                    log.debug("Derived upload key from destination path: %s", upload_key)

        if not upload_key:
            raise RuntimeError(
                f"HTTP upload succeeded but response has no upload key. "
                f"Full response: {resp}"
            )

        log.info("HTTP upload accepted. Upload key: %s", upload_key)
        return upload_key

    def upload_file(self, pkg_id: int, zip_path: Path) -> str:
        """Alias kept for backwards compatibility — delegates to HTTP multipart."""
        return self._upload_http_multipart(pkg_id, zip_path)

    def get_upload_status(self, upload_id: str) -> dict:
        # The JAR's UploadStatusEntCommand (PI-UploadStatus) polls
        # GET /uploads/{uploadKey}/validate — the /validate suffix is part of
        # the correct URL path, not a separate action.  Try it first; fall
        # back to /uploads/{uploadKey} for older server versions.
        for path in (
            f"/uploads/{upload_id}/validate",
            f"/uploads/{upload_id}",
        ):
            r = self.get(path)
            if r.ok:
                data = r.json()
                log.info("Upload status [%s] raw: %s", path, data)
                return data
            if r.status_code not in (404, 405):
                # 4xx other than "not found/not allowed" → propagate
                r.raise_for_status()
        # Both endpoints returned 404/405 — server doesn't know this key
        raise RuntimeError(
            f"Upload status endpoint not found for key={upload_id!r}. "
            "Tried /uploads/{key}/validate and /uploads/{key}."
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

        # All candidate JSON bodies to try, in preference order.
        # Each entry is either (json=...) or (data=...) for form-encoded.
        candidates: list[tuple[str, dict | None, dict | None]] = []

        # #0 — Aspera upload token (ATM3_...).  The token uniquely identifies
        # this upload session server-side.  If the server uses token identity
        # for source lookup this is the most reliable ``remote`` value.
        if aspera_token:
            candidates.append(
                ("token remote",
                 {"remote": aspera_token, "cleanup": cleanup, "defineSource": 0},
                 None)
            )
            # Also try the token without extra fields in case the server is strict.
            candidates.append(
                ("token remote bare",
                 {"remote": aspera_token},
                 None)
            )

        # #0b — Aspera URL format: aspera://user@host/path
        # This is what some server versions expect in the ``remote`` field.
        if remote_user and remote_host and full_path:
            aspera_url = f"aspera://{remote_user}@{remote_host}{full_path}"
            candidates.append(
                ("aspera-url remote",
                 {"remote": aspera_url, "cleanup": cleanup, "defineSource": 0},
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
            # --- "remote" field variants ---
            ("full-path remote",   {"remote": full_path,   "cleanup": cleanup, "defineSource": 0}, None),
            ("dir-path remote",    {"remote": dir_path,    "cleanup": cleanup, "defineSource": 0}, None),
            ("key remote",         {"remote": upload_key,  "cleanup": cleanup, "defineSource": 0}, None),
            # --- "paths" array variants (P21 may expect this over "remote") ---
            ("paths full",         {"paths": [full_path],  "cleanup": cleanup, "defineSource": 0}, None),
            ("paths dir",          {"paths": [dir_path],   "cleanup": cleanup, "defineSource": 0}, None),
            ("paths+remote",       {"paths": [zip_filename or "data.zip"],
                                    "remote": dir_path, "cleanup": cleanup, "defineSource": 0}, None),
            # --- "sources" array variants (error says "No sources were found") ---
            ("sources full-path",  {"sources": [full_path]}, None),
            ("sources dir-path",   {"sources": [dir_path]},  None),
            ("sources key",        {"sources": [upload_key]}, None),
            ("sources obj path",   {"sources": [{"path": full_path}]}, None),
            ("sources obj uuid",   {"sources": [{"uuid": upload_key}]}, None),
            ("sources obj remote", {"sources": [{"remote": full_path}]}, None),
            ("uploadKey field",    {"uploadKey": upload_key, "cleanup": cleanup, "defineSource": 0}, None),
            # --- no-body, minimal body ---
            ("empty body",         {}, None),
            ("form-encoded key",   None, {"remote": upload_key, "cleanup": str(cleanup).lower(),
                                          "defineSource": "0"}),
        ]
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

POLL_INTERVAL = 5  # seconds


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
        if state in ("DONE", "COMPLETED", "SUCCESS", "FINISHED"):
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

    # --scan-jar: diagnostic — find all HTTP API paths baked into the JAR
    if getattr(args, "scan_jar", False):
        jar_path = get("p21.jar") or _find_jar()
        if not jar_path:
            print(
                "ERROR: JAR not found. Pass --p21.jar=path/to/p21-client-2.7.1.jar",
                file=sys.stderr,
            )
            return 1
        print(f"Scanning JAR: {jar_path}")
        paths = _scan_jar_api_paths(jar_path)
        print(f"\nFound {len(paths)} API path strings:\n")
        for p in paths:
            print(" ", p)
        return 0

    # --dump-class: dump all string constants from P21 classes — reveals
    # every URL fragment the JAR uses even if assembled at runtime
    if getattr(args, "dump_class", False):
        jar_path = get("p21.jar") or _find_jar()
        if not jar_path:
            print(
                "ERROR: JAR not found. Pass --p21.jar=path/to/p21-client-2.7.1.jar",
                file=sys.stderr,
            )
            return 1
        print(f"Dumping P21 class constants from: {jar_path}\n")
        _dump_class_strings(jar_path, class_filter="pinnacle21")
        return 0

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
    # Extract ascp to a stable user-space directory so Windows security
    # software does not block creation inside a freshly-created temp folder.
    ascp_extract_dir = Path.home() / ".p21cli" / "aspera_bin"

    # Always extract the Aspera etc/ keys from the JAR, even when a system
    # ascp is used. Newer Aspera Connect installations no longer ship
    # asperaweb_id_dsa.openssh, but the JAR bundles it — this ensures it is
    # available for token-based auth without a passphrase prompt.
    _extract_aspera_keys(get("p21.jar"), ascp_extract_dir)

    log.info("Preparing source data from: %s", source_raw)
    paths = _source_paths(source_raw)

    # Determine the transport protocol signalled by the path prefix.
    uses_aspera_prefix = any(_is_aspera_path(p) for p in paths)
    uses_lsaf          = any(_is_lsaf_path(p)   for p in paths)

    # --upload.mode controls which upload mechanism is used:
    #   auto    (default) → HTTP unless source has aspera:// prefix
    #   http              → always use HTTP multipart (SAS Viya / containers)
    #   aspera            → always use Aspera FASP (original JAR behaviour)
    upload_mode = (get("upload.mode") or "auto").lower()
    use_aspera = (
        upload_mode == "aspera"
        or (upload_mode == "auto" and uses_aspera_prefix)
    )
    use_http_upload = not use_aspera and not uses_lsaf

    log.info(
        "Upload mode: %s  (upload.mode=%r, aspera_prefix=%s, lsaf=%s) → %s",
        upload_mode, get("upload.mode"), uses_aspera_prefix, uses_lsaf,
        "aspera" if use_aspera else ("lsaf" if uses_lsaf else "http-multipart"),
    )

    # Strip scheme to get the local filesystem path for zipping.
    local_paths = [_strip_scheme(p) for p in paths]
    zip_path = zip_source(local_paths, tmp_dir)

    if uses_lsaf:
        # lsaf:// → server-to-server LSAF transfer (server fetches the file).
        log.info("LSAF source detected; delegating transfer to server.")
        r = client.post(
            f"/data-packages/{pkg_id}/upload",
            json={"source": source_raw},
        )
        r.raise_for_status()
        upload_id = str(r.json().get("id") or r.json().get("uploadId", ""))

    elif use_http_upload:
        # ----------------------------------------------------------------
        # Preferred path for SAS Viya / container environments.
        # Send the zip file directly over HTTPS — no Aspera, no UDP,
        # no Java daemon required.
        # ----------------------------------------------------------------
        log.info(
            "HTTP multipart upload selected%s.",
            " (SAS Viya / container mode — no Aspera required)"
            if upload_mode == "http" else "",
        )
        upload_id = client._upload_http_multipart(
            pkg_id,
            zip_path,
            project_id=project_id,
            study_id=study_id,
        )

    else:
        # ----------------------------------------------------------------
        # Aspera FASP path (original JAR behaviour).
        # Phase 1: POST form to server to get Aspera receiver credentials.
        # Phase 2: invoke the ascp binary to push the zip.
        # The ascp binary is auto-extracted from the bundled JAR if not found
        # locally.  For SAS Viya use --aspera.transport=http so ascp uses
        # HTTP tunnelling instead of UDP (port 33001).
        # ----------------------------------------------------------------
        ascp_bin = _find_ascp(
            hint=get("ascp.path"),
            jar_hint=get("p21.jar"),
            extract_dir=ascp_extract_dir,
        )
        rate_kbps = get("transfer.target.rate")
        aspera_transport = get("aspera.transport") or "fallback"
        log.info(
            "Aspera upload selected. ascp binary: %s  transport: %s",
            ascp_bin or "NOT FOUND", aspera_transport,
        )
        if aspera_transport == "http":
            log.info(
                "Aspera HTTP-only mode (-y F): all data travels over TCP/HTTPS. "
                "UDP port 33001 is NOT used — suitable for SAS Viya / firewalled "
                "environments. SSH port %s still required for the control channel.",
                "20022",
            )
        upload_id = client.upload_via_aspera(
            pkg_id      = pkg_id,
            project_id  = project_id,
            study_id    = study_id,
            zip_path    = zip_path,
            ascp_binary = ascp_bin,
            transfer_rate_kbps = rate_kbps,
            ascp_dir    = ascp_extract_dir if ascp_extract_dir.exists() else None,
            aspera_transport = aspera_transport,
        )

    log.info("Upload File: Process completed.")

    # ---- Poll upload / get job ID ----
    # The Aspera server fires a post-transfer callback that marks the upload
    # as redeemed (isRedeemed=True) and creates the validation job automatically.
    # poll_upload() watches GET /uploads/{key} for the jobId to appear.
    # This typically takes 3–10 s after the transfer completes.
    job_id: str | None = None
    try:
        job_id = poll_upload(client, upload_id, timeout=600)
    except TimeoutError:
        # Server-side callback didn't fire within 600 s.  isRedeemed stayed
        # False.  Two possible reasons:
        #   1. Aspera path: FaspManager callback never fired (no Node API
        #      registration, see _notify_aspera_complete).
        #   2. HTTP upload path: server accepted the file but hasn't auto-
        #      created the validation job yet.
        # Fall back to manually triggering POST /data-packages/{id}/validate.
        log.warning(
            "Upload not redeemed after 600 s (upload_id=%s). "
            "Attempting manual POST /data-packages/%s/validate …",
            upload_id, pkg_id,
        )
        ctx = getattr(client, "_last_aspera_context", {})
        try:
            result = client.trigger_validate(
                pkg_id,
                ctx.get("upload_key", upload_id),
                destination=ctx.get("destination"),
                zip_filename=zip_path.name,
                aspera_token=ctx.get("token"),
                remote_host=ctx.get("remote_host"),
                remote_user=ctx.get("remote_user"),
            )
            job_id = str(result.get("id") or result.get("jobId") or "")
            if job_id:
                log.info("trigger_validate returned job_id=%s", job_id)
        except Exception as ve:
            log.error("trigger_validate fallback also failed: %s", ve)
        if not job_id:
            raise
    except Exception:
        log.warning("Upload polling inconclusive (upload_id=%s); treating as job id.",
                    upload_id)
        job_id = upload_id  # last-ditch fallback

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
