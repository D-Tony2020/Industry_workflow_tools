"""打包脚本（v1.3.0 起，替代 build.bat 中的全部逻辑；build.bat 只负责准备虚拟环境后调用本脚本）。

在 Windows + Python 3.10 虚拟环境中运行:
    python build.py                 # 测试 → PyInstaller → 组装完整包/升级包 → 安装包自检 → 打 zip
    python build.py --skip-tests    # 跳过单元测试（不推荐）

产物（dist/）:
    订单转换工具_v{VER}_完整包/        首次部署 / 新客户 / 应急重置（含 mapping_table.xlsx）
    订单转换工具_v{VER}_升级包/        老客户升级（不含 mapping_table.xlsx，带升级助手）
    订单转换工具_v{VER}_完整包.zip / 升级包.zip
    build_info.json                   版本、构建环境、依赖清单、自检结果

GitHub Actions（.github/workflows/build-windows.yml）调用的也是本脚本，本地与 CI 产物一致。
"""
import argparse
import json
import os
import platform
import shutil
import subprocess
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(HERE, "dist")
APP_EXE_NAME = "订单转换工具"
RELEASE = os.path.join(HERE, "release")

UPGRADE_HELPERS = ("升级.bat", "upgrade.ps1", "user_data_files.txt")
HIDDEN_IMPORTS = ("cli", "selftest", "diagnostics", "validator", "pipeline", "app_logging")


def _version():
    ns = {}
    with open(os.path.join(HERE, "version.py"), encoding="utf-8") as f:
        exec(f.read(), ns)  # noqa: S102 — 仓库自有文件
    return ns["VERSION"], ns["BUILD_DATE"]


def _run(cmd, **kw):
    print("$", " ".join(cmd), flush=True)
    subprocess.run(cmd, check=True, cwd=HERE, **kw)


def step_tests():
    _run([sys.executable, "-m", "pytest", "tests", "-q"])


def step_pyinstaller():
    for d in ("build", "dist"):
        shutil.rmtree(os.path.join(HERE, d), ignore_errors=True)
    spec = os.path.join(HERE, f"{APP_EXE_NAME}.spec")
    if os.path.exists(spec):
        os.remove(spec)
    sep = ";" if os.name == "nt" else ":"
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean",
           "--onedir", "--windowed", "--name", APP_EXE_NAME,
           "--add-data", f"selftest{sep}selftest"]
    for mod in HIDDEN_IMPORTS:
        cmd += ["--hidden-import", mod]
    cmd.append("main.py")
    _run(cmd)


def _release_notes_path(ver):
    p = os.path.join(RELEASE, "release_notes", f"v{ver}.txt")
    return p if os.path.isfile(p) else None


def step_assemble(ver, build_date):
    src = os.path.join(DIST, APP_EXE_NAME)
    full = os.path.join(DIST, f"{APP_EXE_NAME}_v{ver}_完整包")
    up = os.path.join(DIST, f"{APP_EXE_NAME}_v{ver}_升级包")
    os.rename(src, full)

    notes = _release_notes_path(ver)
    # ---- 完整包 ----
    mapping = os.path.join(HERE, "mapping_table.xlsx")
    if os.path.isfile(mapping):
        shutil.copy2(mapping, full)
    else:
        print("[!] 仓库无 mapping_table.xlsx，完整包不带映射表")
    shutil.copy2(os.path.join(HERE, "CHANGELOG.md"), full)
    if notes:
        shutil.copy2(notes, os.path.join(full, "更新说明.txt"))
    _render(os.path.join(RELEASE, "完整包部署说明_template.txt"),
            os.path.join(full, "部署说明.txt"), ver, build_date)

    # ---- 升级包 ----
    os.makedirs(up)
    shutil.copy2(os.path.join(full, f"{APP_EXE_NAME}.exe" if os.name == "nt" else APP_EXE_NAME), up)
    shutil.copytree(os.path.join(full, "_internal"), os.path.join(up, "_internal"))
    shutil.copy2(os.path.join(HERE, "CHANGELOG.md"), up)
    if notes:
        shutil.copy2(notes, os.path.join(up, "更新说明.txt"))
    for name in UPGRADE_HELPERS:
        shutil.copy2(os.path.join(RELEASE, name), up)
    _render(os.path.join(RELEASE, "部署说明_template.txt"),
            os.path.join(up, "部署说明.txt"), ver, build_date)
    return full, up


def _render(template, dest, ver, build_date):
    """渲染部署说明模板（UTF-8 with BOM，记事本可直接打开）"""
    with open(template, encoding="utf-8") as f:
        text = f.read().replace("{VERSION}", ver).replace("{BUILD_DATE}", build_date)
    with open(dest, "w", encoding="utf-8-sig") as f:
        f.write(text)


def step_selftest(pkg_dir):
    """在产物上无界面运行自检（仅 Windows）。返回自检 JSON。"""
    exe = os.path.join(pkg_dir, f"{APP_EXE_NAME}.exe")
    if os.name != "nt":
        print("[!] 非 Windows，跳过安装包自检")
        return {"skipped": True}
    out = os.path.join(DIST, f"selftest_{os.path.basename(pkg_dir)}.json")
    proc = subprocess.run([exe, "selftest", "--out", out], cwd=pkg_dir, timeout=300)
    with open(out, encoding="utf-8") as f:
        result = json.load(f)
    # 自检会在程序目录生成 logs/，不能随包发给客户
    shutil.rmtree(os.path.join(pkg_dir, "logs"), ignore_errors=True)
    print(json.dumps(result, ensure_ascii=False, indent=1))
    if proc.returncode != 0 or not result.get("ok"):
        raise SystemExit(f"[X] 安装包自检失败: {pkg_dir}")
    return result


def step_zip(folder):
    zip_path = folder + ".zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        base = os.path.dirname(folder)
        for root, _, files in os.walk(folder):
            for fn in files:
                full = os.path.join(root, fn)
                z.write(full, os.path.relpath(full, base))
    return zip_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-tests", action="store_true")
    a = ap.parse_args()

    ver, build_date = _version()
    print(f"==== {APP_EXE_NAME} v{ver} ({build_date}) ====")
    if not a.skip_tests:
        step_tests()
    step_pyinstaller()
    full, up = step_assemble(ver, build_date)
    st_full = step_selftest(full)
    st_up = step_selftest(up)
    zips = [step_zip(full), step_zip(up)]

    freeze = subprocess.run([sys.executable, "-m", "pip", "freeze"], capture_output=True,
                            text=True).stdout.splitlines()
    info = {"version": ver, "build_date": build_date, "python": sys.version,
            "platform": platform.platform(), "pip_freeze": freeze,
            "selftest": {"完整包": st_full, "升级包": st_up},
            "artifacts": [os.path.basename(z) for z in zips]}
    with open(os.path.join(DIST, "build_info.json"), "w", encoding="utf-8") as f:
        json.dump(info, f, ensure_ascii=False, indent=1)
    print("\n打包完成:")
    for z in zips:
        print("  ", z)


if __name__ == "__main__":
    main()
