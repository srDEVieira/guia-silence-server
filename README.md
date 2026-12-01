# guia-silence-server

An open-source Python backend server and administrative management suite designed for asset tracking (*Gestão Patrimonial*), inventory control, and local service licensing. It combines a core server runtime, a web interface, a desktop admin GUI, and cross-script automation launchers.

## Features

- **Core Server & Web Interface:** Python backend (`main.py`) paired with a `web/` frontend module for serving data and managing records.
- **Desktop Admin Panel:** Built-in graphical administration interface (`painel_admin_gui.py`) with quick-launch wrappers for Windows (`abrir_painel.bat`, `abrir_painel_gui.bat`, and `painel_admin.ps1`).
- **Configurable Licensing & Admin Rules:** JSON-driven configuration (`admin_panel_config.json` and `license_config.json`) for flexible deployment environments.
- **Standalone Packaging:** Ready-to-build PyInstaller specification (`GuiaPatrimonial.spec`) for distributing standalone executables.

## Project Structure

```text
guia-silence-server/
├── web/                      # Web interface assets and views
├── main.py                   # Core server entry point
├── painel_admin_gui.py       # Graphical administrative control panel
├── admin_panel_config.json   # Admin panel configuration schema
├── license_config.json       # Licensing rules configuration
├── GuiaPatrimonial.spec      # PyInstaller build specification
├── requirements.txt          # Python dependencies
├── abrir_painel.bat          # Windows launcher (CLI/service)
├── abrir_painel_gui.bat      # Windows launcher (Admin GUI)
└── painel_admin.ps1          # PowerShell automation script
