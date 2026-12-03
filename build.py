"""Сборка AJUR Analytics в один exe через PyInstaller."""

import os
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from app_info import APP_DESCRIPTION, APP_NAME, APP_VERSION, VERSION_PARTS

PROJECT_DIR = Path(__file__).resolve().parent
DIST_DIR = PROJECT_DIR / 'dist'
DATA_FILES = (
    'external_income.json',
    'verified_figures.json',
    'client_aliases.json',
    'icon.ico',
    'dashboard.html',
)
HIDDEN_IMPORTS = (
    'pandas', 'numpy', 'numpy.core._multiarray_umath',
    'openpyxl', 'openpyxl.styles', 'openpyxl.styles.fills',
    'openpyxl.chart', 'openpyxl.utils',
    'paths', 'analytics', 'crm_data', 'external_income', 'excel_style',
    'ui_theme', 'jsonio', 'client_aliases_editor', 'comparison', 'dashboard',
    'verified_figures_editor', 'external_income_editor', 'dohody_import',
    'dohody_import_dialog',
)


def write_version_resource(staging_dir: Path) -> Path:
    """Записывает сведения о выпуске для свойств файла в Windows."""
    resource = staging_dir / 'version.txt'
    windows_version = (*VERSION_PARTS, 0)
    resource.write_text(
        f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers={windows_version}, prodvers={windows_version},
                    mask=0x3f, flags=0, OS=0x40004, fileType=1, subtype=0, date=(0, 0)),
  kids=[StringFileInfo([StringTable('040904B0', [
    StringStruct('FileDescription', {APP_DESCRIPTION!r}),
    StringStruct('FileVersion', {APP_VERSION!r}),
    StringStruct('OriginalFilename', {APP_NAME + '.exe'!r}),
    StringStruct('ProductName', {APP_NAME!r}),
    StringStruct('ProductVersion', {APP_VERSION!r}),
  ])]), VarFileInfo([VarStruct('Translation', [0x0409, 1200])])],
)""",
        encoding='utf-8',
    )
    return resource


def build_command(staging_dir: Path) -> list[str]:
    """Направляет промежуточные файлы во временный каталог сборки."""
    command = [
        sys.executable, '-B', '-m', 'PyInstaller',
        '--onefile', '--windowed', '--name', APP_NAME,
        '--specpath', str(staging_dir),
        '--workpath', str(staging_dir / 'work'),
        '--distpath', str(DIST_DIR),
        '--version-file', str(write_version_resource(staging_dir)),
        *(f'--hidden-import={name}' for name in HIDDEN_IMPORTS),
    ]
    icon_path = PROJECT_DIR / 'icon.ico'
    if icon_path.is_file():
        command.extend(['--icon', str(icon_path)])
    for name in DATA_FILES:
        source = PROJECT_DIR / name
        if source.is_file():
            command.extend(['--add-data', f'{source}{os.pathsep}.'])
        else:
            print(f'Файл не найден, не включён в сборку: {name}')
    command.append(str(PROJECT_DIR / 'app.py'))
    return command


def main() -> int:
    """Собирает exe в dist и возвращает код завершения PyInstaller."""
    print('Запускаю PyInstaller...', flush=True)
    with TemporaryDirectory(prefix='ajur-build-') as directory:
        result = subprocess.run(build_command(Path(directory)), cwd=PROJECT_DIR)
    if result.returncode == 0:
        print(f'Сборка готова: {DIST_DIR / (APP_NAME + ".exe")}')
    return result.returncode


if __name__ == '__main__':
    sys.exit(main())
