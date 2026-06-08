# Shift Scheduler

Windows desktop shift scheduling application with an optional FastAPI and SQL Server backend.

## Repository Layout

- `desktop/scheduler`: Tk desktop source extracted from the packaged application source tree.
- `desktop/assets/icons`: Public application icons only.
- `api_server`: FastAPI backend, SQL Server schema, and environment template.

Packaged archives, executables, frontend build output, runtime Tcl/Tk files, company logos, and real environment files are intentionally excluded.

## Desktop

Requirements: Windows, Python 3.11 or newer, and Tk support.

```powershell
cd apps/shift-scheduler/desktop
uv venv
uv pip install -r requirements.txt
.\.venv\Scripts\python.exe .\scheduler\main_window.pyw
```

The desktop application stores local data in memory unless `SCHEDULER_API_URL` points to the optional API:

```powershell
$env:SCHEDULER_API_URL = "http://127.0.0.1:8000"
```

The public source omits the generated web welcome screen, so the application starts directly in its Tk interface.

## API Server

```powershell
cd apps/shift-scheduler/api_server
Copy-Item .env.example .env
uv venv
uv pip install -r requirements.txt
.\.venv\Scripts\python.exe .\main.py
```

Initialize SQL Server with `schema.sql`, then update the local `.env`. The committed `.env.example` contains placeholders only. The server binds to `127.0.0.1` by default; review authentication, CORS, and network controls before exposing it to another machine.

The desktop code does not send an API key header. Keep the API local, or add compatible client authentication before setting `API_KEY` and exposing the server.

## Security Notes

- `.env` is ignored repository-wide.
- Default local PIN values in the desktop source are demonstration defaults and must be changed before real use.
- No production database address, account, password, token, or business data is included.
