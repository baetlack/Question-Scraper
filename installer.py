import importlib
import os
import subprocess
import sys
from pathlib import Path


class DependencyInstaller:
    """源码运行时的环境检查与依赖安装器。

    PyInstaller 打包后的 EXE 会自带依赖，因此冻结环境中直接跳过 pip 检查。
    """

    IMPORT_NAME_MAP = {
        "selenium": "selenium",
        "python-docx": "docx",
        "openpyxl": "openpyxl",
    }

    def __init__(self, requirements_file=None):
        base_dir = Path(__file__).resolve().parent
        self.requirements_file = Path(requirements_file) if requirements_file else base_dir / "requirements.txt"
        self.requirements = self._load_requirements()
        self.missing_packages = []

    @staticmethod
    def is_frozen():
        return bool(getattr(sys, "frozen", False))

    def _load_requirements(self):
        if not self.requirements_file.exists():
            # requirements.txt 不存在时仍保留一份最小兜底依赖。
            return ["selenium", "python-docx", "openpyxl"]

        requirements = []
        with self.requirements_file.open("r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                requirements.append(line)
        return requirements

    @staticmethod
    def _package_base_name(requirement):
        # 将 selenium>=4.15.0 还原成发行包名。
        for token in ("==", ">=", "<=", "~=", ">", "<", "!="):
            if token in requirement:
                return requirement.split(token, 1)[0].strip()
        return requirement.strip()

    def check_python_version(self):
        version = sys.version_info
        if version < (3, 9):
            print(f"⚠️ 当前 Python 版本: {sys.version.split()[0]}")
            print("❌ 建议使用 Python 3.9 或更高版本。")
            return False
        print(f"✅ Python 版本检查通过: {sys.version.split()[0]}")
        return True

    @staticmethod
    def check_package_installed(import_name):
        try:
            importlib.import_module(import_name)
            return True
        except ImportError:
            return False

    def check_all_packages(self):
        print("\n🔍 正在检查依赖包状态...")
        self.missing_packages = []

        for requirement in self.requirements:
            package_name = self._package_base_name(requirement)
            import_name = self.IMPORT_NAME_MAP.get(package_name, package_name.replace("-", "_"))
            if self.check_package_installed(import_name):
                print(f"  ✅ {package_name} 已安装")
            else:
                print(f"  ❌ {package_name} 未安装")
                self.missing_packages.append(requirement)

        return not self.missing_packages

    def install_packages(self):
        if not self.missing_packages:
            return True

        print("\n📦 将安装以下缺失依赖:")
        for requirement in self.missing_packages:
            print(f"  - {requirement}")

        # 优先官方 PyPI；如用户环境已配置 pip 镜像，也会自动沿用。
        cmd = [sys.executable, "-m", "pip", "install", *self.missing_packages]
        try:
            subprocess.check_call(cmd)
        except (subprocess.CalledProcessError, OSError) as exc:
            print(f"❌ 依赖安装失败: {exc}")
            print("请手动执行：")
            print(f'  "{sys.executable}" -m pip install ' + " ".join(self.missing_packages))
            return False

        print("\n🔍 正在验证安装结果...")
        return self.check_all_packages()

    def setup_environment(self):
        print("=" * 50)
        print("📋 题库抓取工具 - 环境检查")
        print("=" * 50)

        if self.is_frozen():
            print("✅ 当前为打包 EXE，依赖已包含在程序中。")
            return True

        if not self.check_python_version():
            return False

        if self.check_all_packages():
            print("\n✅ 环境检查通过。")
            return True

        print("\n⚠️ 发现缺失依赖。")
        choice = input("是否自动安装？(Y/n): ").strip().lower()
        if choice not in ("", "y", "yes"):
            print("❌ 已取消安装。")
            return False

        if not self.install_packages():
            return False

        print("\n✅ 所有依赖安装完成。")
        return True


def main():
    return DependencyInstaller().setup_environment()


if __name__ == "__main__":
    main()
