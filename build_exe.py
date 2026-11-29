#!/usr/bin/env python3
"""
Windows EXE 一键构建脚本 — 采购SKU价格合理性比价系统

支持直接通过 VS Code 运行按钮或命令行 `python build_exe.py` 执行：
1. 自动检测当前解释器是否已安装全部必需依赖；如缺失且未处于 `.venv` 中，
   自动创建/复用干净的 `.venv` 虚拟环境并安装 `requirements.txt`（默认源失败时自动切换清华镜像源），
   随后自动切换至 `.venv` 解释器继续构建，避免污染全局 Python 环境。
2. 自动生成高清晰度应用图标 assets/app_icon.ico（支持 Pillow 抗锯齿绘制，无 Pillow 时自动回退纯 Python 生成）。
3. 可选先运行 pytest 自动化测试套件。
4. 调用 PyInstaller 基于 build.spec 编译单文件或便携目录版 Windows EXE。
5. 输出产物路径与文件大小，便于交付验收。

用法：
    python build_exe.py                  # 自动初始化环境、运行离线测试并编译单文件 EXE
    python build_exe.py --skip-tests     # 跳过测试直接打包
    python build_exe.py --onedir         # 编译为便携目录版（冷启动更快）
    python build_exe.py --current-env    # 在当前 Python 环境中直接安装缺失依赖并打包（不切 .venv）
    python build_exe.py --icon-only      # 仅生成应用图标
"""

from __future__ import annotations

import argparse
import importlib
import importlib.util
import os
import shutil
import struct
import subprocess
import sys
import zlib
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent
VENV_DIR = ROOT_DIR / ".venv"
REQ_PATH = ROOT_DIR / "requirements.txt"
ASSETS_DIR = ROOT_DIR / "assets"
ICON_PATH = ASSETS_DIR / "app_icon.ico"
SPEC_PATH = ROOT_DIR / "build.spec"
DIST_DIR = ROOT_DIR / "dist"
BUILD_DIR = ROOT_DIR / "build"
APP_NAME = "采购价格合理性比价系统"

TSINGHUA_MIRROR = "https://pypi.tuna.tsinghua.edu.cn/simple"
TSINGHUA_HOST = "pypi.tuna.tsinghua.edu.cn"
BOOTSTRAP_ENV_FLAG = "SKU_BUILD_BOOTSTRAPPED"

# 核心运行与打包必需模块（import 名）
BASE_REQUIRED_MODULES: tuple[str, ...] = (
    "PySide6",
    "openpyxl",
    "docx",
    "httpx",
    "bs4",
    "lxml",
    "PyInstaller",
)


def _configure_console_utf8() -> None:
    """尽量将 Windows 控制台输出配置为 UTF-8，避免中文日志乱码或编码异常。"""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _get_venv_python(venv_dir: Path = VENV_DIR) -> Path:
    if os.name == "nt":
        return venv_dir / "Scripts" / "python.exe"
    return venv_dir / "bin" / "python"


def _is_inside_project_venv() -> bool:
    venv_py = _get_venv_python()
    try:
        cur_exe = Path(sys.executable).resolve()
        if venv_py.exists() and cur_exe == venv_py.resolve():
            return True
        if VENV_DIR.exists() and Path(sys.prefix).resolve() == VENV_DIR.resolve():
            return True
    except OSError:
        pass
    return False


def _find_missing_modules(include_pytest: bool = True) -> list[str]:
    required = list(BASE_REQUIRED_MODULES)
    if include_pytest:
        required.append("pytest")
    missing: list[str] = []
    for mod_name in required:
        if importlib.util.find_spec(mod_name) is None:
            missing.append(mod_name)
    return missing


def _install_requirements(python_exe: Path | str) -> None:
    """安装 requirements.txt，优先使用预编译 wheel，默认源失败时自动切换清华镜像源。"""
    if not REQ_PATH.exists():
        raise SystemExit(f"找不到依赖清单文件：{REQ_PATH}")

    py = str(python_exe)
    print(f"[环境] 正在升级 pip（解释器：{py}）...")
    subprocess.run(
        [py, "-m", "pip", "install", "--upgrade", "pip"],
        cwd=ROOT_DIR,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    print(f"[环境] 正在安装项目依赖（优先预编译 wheel，适配 Python {sys.version_info.major}.{sys.version_info.minor}）...")
    primary_cmd = [
        py,
        "-m",
        "pip",
        "install",
        "--prefer-binary",
        "-r",
        str(REQ_PATH),
    ]
    res = subprocess.run(primary_cmd, cwd=ROOT_DIR)
    if res.returncode == 0:
        return

    print("[环境] 默认 PyPI 源安装失败，正在自动切换清华大学镜像源重试...")
    mirror_cmd = [
        py,
        "-m",
        "pip",
        "install",
        "--prefer-binary",
        "-r",
        str(REQ_PATH),
        "-i",
        TSINGHUA_MIRROR,
        "--trusted-host",
        TSINGHUA_HOST,
    ]
    res_mirror = subprocess.run(mirror_cmd, cwd=ROOT_DIR)
    if res_mirror.returncode != 0:
        raise SystemExit(
            "依赖安装失败！请检查网络连接、代理设置或 Python 版本（需 Python 3.10+）。"
        )


def ensure_environment(skip_tests: bool, current_env: bool) -> None:
    """自动检测并补齐运行/测试/打包依赖；在全局 Python 下自动引导进入独立 .venv。"""
    if sys.version_info < (3, 10):
        raise SystemExit(
            f"当前 Python 版本为 {sys.version_info.major}.{sys.version_info.minor}，"
            "本项目需要 Python 3.10 及以上版本。"
        )

    missing = _find_missing_modules(include_pytest=not skip_tests)
    if not missing:
        return

    already_bootstrapped = os.environ.get(BOOTSTRAP_ENV_FLAG) == "1"
    in_project_venv = _is_inside_project_venv()

    print(f"[环境] 当前解释器（{sys.executable}）缺少依赖模块：{', '.join(missing)}")

    # 情况 1：用户未指定 --current-env 且未处于项目 .venv 中 -> 自动创建/复用 .venv 并重新执行
    if not current_env and not in_project_venv:
        if already_bootstrapped:
            raise SystemExit(
                f"环境引导后仍缺少必要模块：{', '.join(missing)}，请检查 .venv 环境。"
            )

        venv_py = _get_venv_python()
        if not venv_py.exists():
            print(f"[环境] 正在创建干净的项目虚拟环境：{VENV_DIR} ...")
            create_res = subprocess.run(
                [sys.executable, "-m", "venv", str(VENV_DIR)],
                cwd=ROOT_DIR,
            )
            if create_res.returncode != 0 or not venv_py.exists():
                raise SystemExit("虚拟环境 .venv 创建失败！可尝试使用 --current-env 参数重试。")
        else:
            print(f"[环境] 检测到项目虚拟环境：{venv_py}，准备检查并同步依赖...")

        # 检查 .venv 是否也缺模块（快速子进程检查，避免重复 pip install）
        check_mods = list(BASE_REQUIRED_MODULES) + ([] if skip_tests else ["pytest"])
        check_code = (
            "import importlib.util, sys; "
            f"mods = {check_mods!r}; "
            "missing = [m for m in mods if importlib.util.find_spec(m) is None]; "
            "sys.exit(0 if not missing else 1)"
        )
        probe = subprocess.run([str(venv_py), "-c", check_code], cwd=ROOT_DIR)
        if probe.returncode != 0:
            _install_requirements(venv_py)

        print(f"[环境] 正在切换至项目虚拟环境重新执行打包脚本：{venv_py}\n")
        child_env = os.environ.copy()
        child_env[BOOTSTRAP_ENV_FLAG] = "1"
        reexec_cmd = [str(venv_py), str(Path(__file__).resolve()), *sys.argv[1:]]
        result = subprocess.run(reexec_cmd, cwd=ROOT_DIR, env=child_env)
        raise SystemExit(result.returncode)

    # 情况 2：已在 .venv 中或用户显式要求 --current-env -> 直接向当前解释器安装缺失依赖
    if already_bootstrapped:
        raise SystemExit(
            f"已安装依赖但仍缺少模块：{', '.join(missing)}，请手动检查 pip 安装日志。"
        )

    _install_requirements(sys.executable)
    importlib.invalidate_caches()
    still_missing = _find_missing_modules(include_pytest=not skip_tests)
    if still_missing:
        raise SystemExit(
            f"依赖安装完成后仍无法导入模块：{', '.join(still_missing)}，请重启终端后重试。"
        )
    print("[环境] 依赖已补齐，继续执行构建流程。\n")


def _make_png_bytes(width: int, height: int, rgba_rows: list[bytes]) -> bytes:
    """不依赖第三方库生成标准 RGBA PNG 字节流（用于纯 Python 回退生成 ICO）。"""
    raw = b"".join(b"\x00" + row for row in rgba_rows)
    compressed = zlib.compress(raw, level=9)

    def _chunk(chunk_type: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(chunk_type + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + chunk_type + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", compressed)
        + _chunk(b"IEND", b"")
    )


def _generate_fallback_ico(icon_path: Path) -> None:
    """无 Pillow 时的纯 Python 图标回退方案：绘制深蓝底色与金色天平/柱状图标。"""
    size = 64
    rows: list[bytes] = []
    for y in range(size):
        row = bytearray()
        for x in range(size):
            margin = 4
            radius = 12
            inside = True
            if x < margin or x >= size - margin or y < margin or y >= size - margin:
                inside = False
            else:
                cx = min(max(x, margin + radius), size - margin - 1 - radius)
                cy = min(max(y, margin + radius), size - margin - 1 - radius)
                if (x - cx) ** 2 + (y - cy) ** 2 > radius**2:
                    inside = False

            if not inside:
                row.extend((0, 0, 0, 0))
                continue

            t = y / size
            r = int(30 * (1 - t) + 15 * t)
            g = int(58 * (1 - t) + 37 * t)
            b = int(95 * (1 - t) + 64 * t)

            if 15 <= x <= 23 and 32 <= y <= 49:
                row.extend((96, 165, 250, 255))
            elif 28 <= x <= 36 and 22 <= y <= 49:
                row.extend((52, 211, 153, 255))
            elif 41 <= x <= 49 and 15 <= y <= 49:
                row.extend((251, 191, 36, 255))
            elif 12 <= x <= 52 and 51 <= y <= 53:
                row.extend((226, 232, 240, 255))
            else:
                row.extend((r, g, b, 255))
        rows.append(bytes(row))

    png_data = _make_png_bytes(size, size, rows)
    header = struct.pack("<HHH", 0, 1, 1)
    entry = struct.pack(
        "<BBBBHHII",
        size if size < 256 else 0,
        size if size < 256 else 0,
        0,
        0,
        1,
        32,
        len(png_data),
        6 + 16,
    )
    icon_path.write_bytes(header + entry + png_data)


def ensure_app_icon(force: bool = False) -> Path:
    """生成高颜值企业级图标（深蓝圆角卡片 + 三柱比价图 + 基准横线）。"""
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    if ICON_PATH.exists() and not force:
        return ICON_PATH

    try:
        from PIL import Image, ImageDraw

        canvas_size = 256
        img = Image.new("RGBA", (canvas_size, canvas_size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)

        pad = 16
        radius = 48
        draw.rounded_rectangle(
            [pad, pad, canvas_size - pad, canvas_size - pad],
            radius=radius,
            fill=(22, 54, 96, 255),
            outline=(59, 130, 246, 255),
            width=6,
        )
        draw.rounded_rectangle(
            [pad + 18, pad + 18, canvas_size - pad - 18, pad + 44],
            radius=12,
            fill=(37, 83, 140, 180),
        )

        bars = [
            (54, 132, 92, 198, (96, 165, 250, 255)),
            (109, 96, 147, 198, (52, 211, 153, 255)),
            (164, 68, 202, 198, (251, 191, 36, 255)),
        ]
        for x0, y0, x1, y1, color in bars:
            draw.rounded_rectangle([x0, y0, x1, y1], radius=10, fill=color)

        draw.rounded_rectangle(
            [44, 204, 212, 214],
            radius=5,
            fill=(226, 232, 240, 255),
        )
        draw.line([(48, 114), (208, 114)], fill=(248, 250, 252, 210), width=5)

        img.save(
            ICON_PATH,
            format="ICO",
            sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)],
        )
        print(f"[图标] 已通过 Pillow 生成多分辨率应用图标：{ICON_PATH}")
    except Exception as exc:
        print(f"[图标] Pillow 不可用或绘制失败（{exc}），使用纯 Python 生成图标...")
        _generate_fallback_ico(ICON_PATH)
        print(f"[图标] 已生成应用图标：{ICON_PATH}")

    return ICON_PATH


def run_tests() -> None:
    """运行离线单元测试与端到端测试（跳过需要公网的 live 标记用例）。"""
    print("\n[1/3] 正在运行自动化测试套件 (pytest)...")
    env = os.environ.copy()
    existing_py_path = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = (
        f"{ROOT_DIR}{os.pathsep}{existing_py_path}" if existing_py_path else str(ROOT_DIR)
    )
    cmd = [sys.executable, "-m", "pytest", "-m", "not live", "-v"]
    result = subprocess.run(cmd, cwd=ROOT_DIR, env=env)
    if result.returncode != 0:
        raise SystemExit(f"测试未通过（退出码 {result.returncode}），已中止打包。")
    print("[1/3] 自动化测试全部通过！")


def run_pyinstaller(mode: str, clean: bool) -> Path:
    """调用 PyInstaller 编译 Windows EXE。"""
    print(f"\n[2/3] 正在使用 PyInstaller 编译 ({mode} 模式)...")
    if not SPEC_PATH.exists():
        raise SystemExit(f"找不到打包配置文件：{SPEC_PATH}")

    if clean:
        for folder in (BUILD_DIR, DIST_DIR):
            if folder.exists():
                shutil.rmtree(folder, ignore_errors=True)

    env = os.environ.copy()
    env["BUILD_MODE"] = mode

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        str(SPEC_PATH),
    ]
    result = subprocess.run(cmd, cwd=ROOT_DIR, env=env)
    if result.returncode != 0:
        raise SystemExit(f"PyInstaller 打包失败（退出码 {result.returncode}）。")

    if mode == "onedir":
        exe_path = DIST_DIR / APP_NAME / f"{APP_NAME}.exe"
    else:
        exe_path = DIST_DIR / f"{APP_NAME}.exe"

    if not exe_path.exists():
        raise SystemExit(f"未在预期路径找到生成产物：{exe_path}")

    size_mb = exe_path.stat().st_size / (1024 * 1024)
    print("\n[3/3] 打包成功！")
    print(f"      可执行文件：{exe_path}")
    print(f"      文件体积  ：{size_mb:.2f} MB")
    return exe_path


def main() -> int:
    _configure_console_utf8()

    parser = argparse.ArgumentParser(description="采购SKU价格合理性比价系统 — Windows EXE 打包工具")
    parser.add_argument("--onedir", action="store_true", help="构建便携目录版（默认单文件 EXE）")
    parser.add_argument("--skip-tests", action="store_true", help="跳过 pytest 测试直接打包")
    parser.add_argument("--no-clean", action="store_true", help="保留上次 build/dist 缓存目录")
    parser.add_argument("--icon-only", action="store_true", help="仅生成应用图标不执行打包")
    parser.add_argument("--force-icon", action="store_true", help="强制重新生成应用图标")
    parser.add_argument(
        "--current-env",
        action="store_true",
        help="直接在当前 Python 环境中补齐依赖并打包（不自动创建/切换 .venv）",
    )
    args = parser.parse_args()

    if args.icon_only:
        ensure_app_icon(force=args.force_icon)
        return 0

    ensure_environment(skip_tests=args.skip_tests, current_env=args.current_env)
    ensure_app_icon(force=args.force_icon)

    if not args.skip_tests:
        run_tests()

    mode = "onedir" if args.onedir else "onefile"
    run_pyinstaller(mode=mode, clean=not args.no_clean)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
