#!/usr/bin/env python3
"""로컬 `인뎁스리포트/`의 네온 정리본(.md) 및 clean_charts(.png)를 Oracle 서버 `/state/indepth`로 증분 동기화함."""
from __future__ import annotations

import io
import os
import subprocess
import sys
import tarfile
from pathlib import Path

WORKDIR = Path(__file__).resolve().parents[2]
INDEPTH_DIR = WORKDIR / "리서치" / "인뎁스리포트"
ORACLE_HOST = os.environ.get("INVESTBOT_ORACLE_HOST", "opc@129.225.202.147")
SSH_KEY = os.path.expanduser(os.environ.get("INVESTBOT_ORACLE_KEY", "~/.ssh/oci_investbot.key"))
MUX_PATH = "/tmp/oci_mux_indepth_sync"
MAX_BATCH_BYTES = 400 * 1024


def ssh_opts() -> list[str]:
    return [
        "-o", "ConnectTimeout=10",
        "-o", "ServerAliveInterval=10",
        "-o", "ServerAliveCountMax=3",
        "-o", "ControlMaster=auto",
        "-o", f"ControlPath={MUX_PATH}",
        "-o", "ControlPersist=60",
        "-i", SSH_KEY,
        ORACLE_HOST,
    ]


def collect_local_files() -> dict[str, Path]:
    files: dict[str, Path] = {}
    if not INDEPTH_DIR.is_dir():
        return files
    for md in sorted(INDEPTH_DIR.glob("*.md")):
        if "네온 정리" in md.name:
            files[md.name] = md
    assets_dir = INDEPTH_DIR / "assets"
    if assets_dir.is_dir():
        for png in sorted(assets_dir.glob("*/clean_charts/*.png")):
            rel = png.relative_to(INDEPTH_DIR).as_posix()
            files[rel] = png
    return files


def fetch_remote_sizes(opts: list[str], remote_dir: str = "/state/indepth") -> dict[str, int]:
    cmd = (
        "docker exec investbot-research-api-1 sh -c "
        f"'mkdir -p {remote_dir} && cd {remote_dir} && "
        "find . -type f \\( -name \"*.md\" -o -name \"*.png\" -o -name \"*.jpg\" -o -name \"*.jpeg\" -o -name \"*.webp\" -o -name \"*.json\" \\) "
        "-exec stat -c \"%n|%s\" {} + 2>/dev/null || true'"
    )
    out = subprocess.check_output(["ssh", *opts, cmd], text=True, timeout=25)
    remote: dict[str, int] = {}
    for line in out.splitlines():
        if "|" not in line:
            continue
        rel, sz = line.rsplit("|", 1)
        rel = rel.lstrip("./")
        try:
            remote[rel] = int(sz)
        except ValueError:
            pass
    return remote


def collect_research_os_files() -> dict[str, Path]:
    files: dict[str, Path] = {}
    candidates: list[tuple[str, Path]] = [
        ("universe_registry.json", WORKDIR / "대시보드" / "universe_registry.json"),
        ("quant_snapshot_latest.json", WORKDIR / "scripts" / "logs" / "quant_snapshot_latest.json"),
        ("dart_filings_latest.json", WORKDIR / "scripts" / "logs" / "dart_filings_latest.json"),
        ("company_db_index.json", WORKDIR / "리서치" / "기업분석" / "company_db_index.json"),
    ]
    for sector in ("메모리", "전력기기", "지주사", "PCB", "보안"):
        p = WORKDIR / "리서치" / "섹터분석" / sector / f"00_{sector}_섹터_지식교과서.md"
        if p.is_file():
            candidates.append((f"bibles/{sector}.md", p))

    # 섹터 심층분석 정본 및 번호 접두어 차트 동적 탐색
    sector_root = WORKDIR / "리서치" / "섹터분석"
    if sector_root.is_dir():
        for report in sorted(sector_root.glob("*/* 심층 섹터분석 리포트.md")):
            sec_dir = report.parent
            sec_name = sec_dir.name
            candidates.append((f"deep_sectors/{sec_name}/{report.name}", report))
            charts_dir = sec_dir / "charts"
            if charts_dir.is_dir():
                for png in sorted(charts_dir.glob("[0-9][0-9]_*.png")):
                    if png.is_file():
                        candidates.append((f"deep_sectors/{sec_name}/charts/{png.name}", png))

    # 기업 심층분석 정본 및 차트 동적 탐색
    company_root = WORKDIR / "리서치" / "기업분석"
    if company_root.is_dir():
        for report in sorted(company_root.glob("*/* 심층 기업분석 리포트.md")):
            comp_dir = report.parent
            folder = comp_dir.name
            candidates.append((f"deep_companies/{folder}/{report.name}", report))
            charts_dir = comp_dir / "charts"
            if charts_dir.is_dir():
                for img in sorted(charts_dir.glob("*.png")):
                    if img.is_file():
                        candidates.append((f"deep_companies/{folder}/charts/{img.name}", img))

    for rel, path in candidates:
        if path.is_file():
            files[rel] = path
    return files


def sync_research_os(opts: list[str]) -> None:
    os_files = collect_research_os_files()
    if not os_files:
        return
    remote_sizes = fetch_remote_sizes(opts, "/state/research_os")
    to_upload: list[tuple[str, bytes, int]] = []
    for rel, path in os_files.items():
        try:
            st = path.stat()
            if remote_sizes.get(rel) != st.st_size:
                to_upload.append((rel, path.read_bytes(), int(st.st_mtime)))
        except OSError:
            continue

    if not to_upload:
        print(f"[SYNC_RESEARCH_OS] Up-to-date ({len(os_files)} files on Oracle /state/research_os).")
        return

    os_batch_bytes = 1500 * 1024
    os_batch_count = 40
    i = 0
    batch_num = 0
    while i < len(to_upload):
        batch: list[tuple[str, bytes, int]] = []
        cur = 0
        while i < len(to_upload) and len(batch) < os_batch_count:
            rel, data, mtime = to_upload[i]
            if batch and cur + len(data) > os_batch_bytes:
                break
            batch.append((rel, data, mtime))
            cur += len(data)
            i += 1

        buf = io.BytesIO()
        with tarfile.open(fileobj=buf, mode="w:gz") as tf:
            for rel, data, mtime in batch:
                ti = tarfile.TarInfo(rel)
                ti.size = len(data)
                ti.mtime = mtime
                tf.addfile(ti, io.BytesIO(data))

        subprocess.run(
            [
                "ssh", *opts,
                "docker exec -i investbot-research-api-1 sh -c "
                "'mkdir -p /state/research_os/bibles /state/research_os/deep_sectors /state/research_os/deep_companies "
                "&& tar -xzf - -C /state/research_os'",
            ],
            input=buf.getvalue(),
            timeout=60,
            check=True,
        )
        batch_num += 1

    subprocess.run(
        ["ssh", *opts, "docker exec investbot-research-api-1 chown -R investbot:investbot /state/research_os"],
        timeout=30,
        check=True,
    )
    print(f"[SYNC_RESEARCH_OS] Synced {len(to_upload)}/{len(os_files)} files in {batch_num} batches to Oracle /state/research_os.")


def main() -> int:
    local_files = collect_local_files()
    opts = ssh_opts()
    try:
        remote_sizes = fetch_remote_sizes(opts)
    except Exception as exc:
        print(f"[SYNC_INDEPTH] Oracle unreachable (will retry next run): {exc}")
        return 0

    if not local_files:
        print("[SYNC_INDEPTH] No local Neon indepth reports found.")
        try:
            sync_research_os(opts)
        except Exception as exc:
            print(f"[SYNC_RESEARCH_OS] Failed: {exc}")
        return 0

    to_upload: list[tuple[str, bytes]] = []
    for rel, path in local_files.items():
        try:
            sz = path.stat().st_size
            if remote_sizes.get(rel) != sz:
                to_upload.append((rel, path.read_bytes()))
        except OSError:
            continue

    if not to_upload:
        print(f"[SYNC_INDEPTH] Up-to-date ({len(local_files)} files on Oracle).")
    else:
        print(f"[SYNC_INDEPTH] Uploading {len(to_upload)} new/updated files to Oracle /state/indepth...")
        i = 0
        batch_num = 0
        while i < len(to_upload):
            batch: list[tuple[str, bytes]] = []
            cur = 0
            while i < len(to_upload) and len(batch) < 50:
                rel, data = to_upload[i]
                if batch and cur + len(data) > MAX_BATCH_BYTES:
                    break
                batch.append((rel, data))
                cur += len(data)
                i += 1

            buf = io.BytesIO()
            with tarfile.open(fileobj=buf, mode="w:gz") as tf:
                for rel, data in batch:
                    ti = tarfile.TarInfo(rel)
                    ti.size = len(data)
                    tf.addfile(ti, io.BytesIO(data))

            subprocess.run(
                ["ssh", *opts, "docker exec -i investbot-research-api-1 sh -c 'mkdir -p /state/indepth && tar -xzf - -C /state/indepth'"],
                input=buf.getvalue(),
                timeout=30,
                check=True,
            )
            batch_num += 1

        subprocess.run(
            ["ssh", *opts, "docker exec investbot-research-api-1 chown -R investbot:investbot /state/indepth"],
            timeout=20,
            check=True,
        )
        print(f"[SYNC_INDEPTH] Done ({len(to_upload)} files in {batch_num} batches).")

    try:
        sync_research_os(opts)
    except Exception as exc:
        print(f"[SYNC_RESEARCH_OS] Failed: {exc}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
