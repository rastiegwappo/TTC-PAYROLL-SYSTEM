@echo off
setlocal

title TTC Payroll Launcher
color 0A

set "PROJECT_DIR=%~dp0"
set "APP_FILE=%PROJECT_DIR%app.py"
set "APP_PORT=5000"
set "APP_URL=http://127.0.0.1:%APP_PORT%"
set "XAMPP_DIR=C:\xampp"
set "FIREWALL_RULE_NAME=TTC Payroll Flask 5000"
set "LAN_IP="

echo ==================================================
echo          TTC Payroll One-Click Launcher
echo ==================================================
echo.

if not exist "%APP_FILE%" (
    echo [ERROR] app.py was not found in:
    echo         %PROJECT_DIR%
    echo.
    pause
    exit /b 1
)

where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Python is not available in PATH.
    echo         Install Python and try again.
    echo.
    pause
    exit /b 1
)

if exist "%XAMPP_DIR%\mysql_start.bat" (
    echo [1/4] Starting MySQL from XAMPP...
    call "%XAMPP_DIR%\mysql_start.bat" >nul 2>nul
) else (
    echo [1/4] XAMPP MySQL start script not found at:
    echo       %XAMPP_DIR%\mysql_start.bat
    echo       Continuing. Please ensure MySQL is running.
)

echo [2/4] Allowing inbound firewall access on port %APP_PORT%...
netsh advfirewall firewall show rule name="%FIREWALL_RULE_NAME%" >nul 2>nul
if errorlevel 1 (
    netsh advfirewall firewall add rule name="%FIREWALL_RULE_NAME%" dir=in action=allow protocol=TCP localport=%APP_PORT% >nul 2>nul
)

echo [3/4] Starting Flask app in a new window...
start "TTC Payroll - Flask Server" cmd /k "cd /d ""%PROJECT_DIR%"" && python -u ""%APP_FILE%"""

for /f "usebackq delims=" %%i in (`powershell -NoProfile -Command "(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | Where-Object { $_.IPAddress -ne '127.0.0.1' -and $_.IPAddress -notlike '169.254*' } | Select-Object -First 1 -ExpandProperty IPAddress)"`) do set "LAN_IP=%%i"

if defined LAN_IP (
    echo.
    echo ==================================================
    echo   Devices on same Wi-Fi can open:
    echo   http://%LAN_IP%:%APP_PORT%
    echo ==================================================
    echo.
) else (
    echo.
    echo [INFO] Could not auto-detect LAN IP.
    echo        Other devices can still connect using your PC IP and port %APP_PORT%.
    echo.
)

echo [4/4] Waiting for the app, then opening browser...
powershell -NoProfile -Command ^
  "$url='%APP_URL%';" ^
  "for($i=0;$i -lt 30;$i++){" ^
  "  try { $r=Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 2; if($r.StatusCode -ge 200){ Start-Process $url; exit 0 } } catch {};" ^
  "  Start-Sleep -Seconds 1" ^
  "};" ^
  "Start-Process $url; exit 0"

echo.
echo Launcher finished. You can now use the payroll system.
echo.
pause
