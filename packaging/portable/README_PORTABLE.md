# Portable Release Notes

This folder contains templates and notes for building a portable local-web release.

The portable package is intended for users who cannot install Python or run `.exe`
applications. The package should be published from GitHub Releases, not committed
to the source repository.

Expected release layout:

```text
excel-tool-portable-<platform>/
├── runtime/
│   └── python/
├── app/
│   ├── app.py
│   ├── core.py
│   ├── routes/
│   ├── services/
│   ├── excel_utils/
│   ├── templates/
│   ├── static/
│   └── requirements.txt
├── data/
│   ├── uploads/
│   ├── output/
│   ├── configs/
│   └── license/            # 授权公钥与授权文件
├── start.sh
├── start.command
├── start.bat
└── README_PORTABLE.md
```

Build requirement:

- Prepare a standalone Python runtime for the target operating system and CPU
  architecture.
- Set `PYTHON_RUNTIME_DIR` to that runtime directory before running
  `scripts/build_portable.sh`.
- Build one package per platform and architecture, such as UOS x64, Kylin x64,
  Linux ARM64, or macOS ARM64.

Runtime data:

- The portable starter sets `APP_DATA_DIR` to the package `data/` directory.
- Uploaded files, output files, and user configuration files stay inside `data/`.
