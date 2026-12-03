"""Select the newest verified skill release without overwriting the source install."""

from __future__ import annotations

import datetime
import fcntl
import hashlib
import io
import json
import re
import stat
import subprocess
import sys
import tempfile
import urllib.request
from pathlib import Path, PurePosixPath
from zipfile import BadZipFile, ZipFile

REPOSITORY = "WangDongQaQ/obd-delivery-note"
API_URL = f"https://api.github.com/repos/{REPOSITORY}/releases/latest"
ASSET_NAME = "obd-delivery-note.zip"
ARCHIVE_LIMIT = 8 * 1024 * 1024
REQUIRED_FILES = (
    "SKILL.md", "VERSION", "config.json", "scripts/run.sh", "scripts/update.py",
    "scripts/delivery_note.py", "scripts/deposit.py", "scripts/preview.py",
)


def version(tag: str) -> tuple[int, int, int]:
    match = re.fullmatch(r"v(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)", tag)
    if not match:
        raise ValueError("版本号需要使用 vX.Y.Z 格式")
    major, minor, patch = match.groups()
    return int(major), int(minor), int(patch)


def installed_version(folder: Path) -> tuple[int, int, int]:
    return version((folder / "VERSION").read_text(encoding="utf-8").strip())


def read_url(url: str, max_bytes: int) -> bytes:
    request = urllib.request.Request(url, headers={"User-Agent": "obd-delivery-note-updater"})
    with urllib.request.urlopen(request, timeout=5) as response:
        if not response.geturl().startswith("https://"):
            raise ValueError("更新地址需要使用 HTTPS")
        payload = response.read(max_bytes + 1)
    if len(payload) > max_bytes:
        raise ValueError("GitHub 返回的文件超出大小限制")
    return payload


def unpack_release(payload: bytes, target: Path, tag: str) -> None:
    with ZipFile(io.BytesIO(payload)) as archive:
        members = archive.infolist()
        if len(members) > 256 or sum(member.file_size for member in members) > ARCHIVE_LIMIT:
            raise ValueError("发布包解压后的大小或文件数量超出限制")
        seen = set()
        for member in members:
            relative = PurePosixPath(member.filename)
            if (member.filename.rstrip("/") != relative.as_posix()
                    or relative.is_absolute() or ".." in relative.parts or "\\" in member.filename
                    or relative in seen or stat.S_ISLNK(member.external_attr >> 16)):
                raise ValueError("发布包含无效或重复的文件路径")
            seen.add(relative)
            path = target.joinpath(*relative.parts)
            if member.is_dir():
                path.mkdir(parents=True, exist_ok=True)
            else:
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(archive.read(member))

    if not all((target / name).is_file() for name in REQUIRED_FILES):
        raise ValueError("发布包缺少运行文件")
    if (target / "VERSION").read_text(encoding="utf-8").strip() != tag:
        raise ValueError("发布包版本与 GitHub Release 标签不一致")
    config = json.loads((target / "config.json").read_text(encoding="utf-8"))
    templates = config["templates"]
    for mode in ("采购", "寄售"):
        filename = templates[mode]
        if (Path(filename).name != filename or not filename.endswith(".xlsx")
                or not (target / "assets/templates" / filename).is_file()):
            raise ValueError("发布包缺少 Excel 模板")
    (target / "scripts/run.sh").chmod(0o755)
    subprocess.run(
        [sys.executable, "-B", str(target / "scripts/delivery_note.py"), "--help"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=5, check=True,
    )


def install_latest(active: Path, data: Path) -> Path:
    release = json.loads(read_url(API_URL, 1024 * 1024))
    tag = release["tag_name"]
    if release.get("draft") or release.get("prerelease") or version(tag) <= installed_version(active):
        return active
    asset = next((asset for asset in release["assets"] if asset["name"] == ASSET_NAME), None)
    url = f"https://github.com/{REPOSITORY}/releases/download/{tag}/{ASSET_NAME}"
    if not asset or asset.get("browser_download_url") != url:
        raise ValueError("GitHub Release 缺少进货单发布包")
    digest = asset.get("digest") or ""
    if not re.fullmatch(r"sha256:[0-9a-f]{64}", digest):
        raise ValueError("GitHub Release 缺少有效的 SHA-256 校验值")
    payload = read_url(url, ARCHIVE_LIMIT)
    if "sha256:" + hashlib.sha256(payload).hexdigest() != digest:
        raise ValueError("发布包 SHA-256 校验失败")

    releases = data / "releases"
    releases.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".update-", dir=data) as temporary:
        staging = Path(temporary) / tag
        staging.mkdir()
        unpack_release(payload, staging, tag)
        target = releases / tag
        if not target.exists():
            staging.rename(target)
        else:
            # A prior activation may have stopped after moving the package.
            for file in staging.rglob("*"):
                if file.is_file() and file.read_bytes() != (target / file.relative_to(staging)).read_bytes():
                    raise ValueError("本地同版本发布包与 GitHub 内容不同")
        link = Path(temporary) / "current"
        link.symlink_to(target, target_is_directory=True)
        link.replace(data / "current")
    print(f"进货单 Skill 已更新至 {tag}。", file=sys.stderr)
    return target


def active_skill(source: Path, data: Path) -> Path:
    try:
        current = (data / "current").resolve(strict=True)
        if current.parent == data / "releases" and installed_version(current) > installed_version(source):
            return current
    except FileNotFoundError:
        pass
    return source


def select_skill(source: Path, data: Path) -> Path:
    source = source.resolve()
    data = data.resolve()
    active = source
    try:
        active = active_skill(source, data)
        data.mkdir(mode=0o700, parents=True, exist_ok=True)
        with (data / "check.lock").open("a") as lock:
            try:
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError:
                return active
            active = active_skill(source, data)
            stamp = data / "last-check"
            day = datetime.date.today().isoformat()
            if stamp.is_file() and stamp.read_text(encoding="utf-8") == day:
                return active
            stamp.write_text(day, encoding="utf-8")
            return install_latest(active, data)
    except (OSError, ValueError, KeyError, TypeError, AttributeError, BadZipFile, subprocess.SubprocessError) as exc:
        print(f"进货单 Skill 更新检查未完成，继续使用当前版本（{exc}）。", file=sys.stderr)
        return active


if __name__ == "__main__":
    print(select_skill(Path(sys.argv[1]), Path(sys.argv[2])))
