# CAD to Visio Validation application

## Requirements

- Windows
- Python 3.10 or newer
- AutoCAD installed on the computer running the application
- Access to the DWG and VSDX files to validate

AutoCAD is required because DWG title-block extraction uses the AutoCAD COM API. Microsoft Visio is not required for VSDX parsing.

## Run locally

Open PowerShell in this folder and run:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Or double-click `run_app.bat` after installing the requirements.

The browser opens a local web application. Select the CAD format, select one folder containing CAD files and one folder containing `.vsdx` files, then click **Run bulk validation**. Files are matched by filename stem, for example `drawing-001.dwg` is matched with `drawing-001.vsdx`. Download the combined Excel or JSON report after processing. DWG, DWF, and vector PDF title-block text extraction are supported.

## Share with colleagues

The app can be run on a shared Windows computer or internal VM that has AutoCAD installed. Start it with:

```powershell
python -m streamlit run app.py --server.address 0.0.0.0
```

Share the displayed URL with users on the same network. The host computer must remain running, and uploaded DWG files are processed on that host.

## Streamlit Community Cloud

Streamlit Community Cloud runs on Linux and cannot run the AutoCAD COM API.
The cloud deployment exposes DWF and PDF validation and hides the DWG option.

For Windows deployments that support DWG, install the additional dependency:

```powershell
python -m pip install -r requirements-windows.txt
```
