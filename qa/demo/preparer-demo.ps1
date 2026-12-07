# Prepare la demo devant le professeur : Docker, base MySQL, backend Spring Boot.
# Usage (PowerShell, dans le dossier enicar-platform) :  .\qa\demo\preparer-demo.ps1
$ErrorActionPreference = "Continue"  # les commandes docker ecrivent sur stderr quand Docker n'est pas encore pret
$racine = Resolve-Path "$PSScriptRoot\..\.."

Write-Host "1/4 Docker Desktop..." -ForegroundColor Cyan
docker info *> $null
if ($LASTEXITCODE -ne 0) {
  Start-Process "$env:LOCALAPPDATA\Programs\DockerDesktop\Docker Desktop.exe" -WindowStyle Minimized
  for ($i = 0; $i -lt 60; $i++) { Start-Sleep 5; docker info *> $null; if ($LASTEXITCODE -eq 0) { break } }
}
Write-Host "    Docker pret" -ForegroundColor Green

Write-Host "2/4 Base MySQL (conteneur enicar-mysql)..." -ForegroundColor Cyan
docker start enicar-mysql | Out-Null
for ($i = 0; $i -lt 30; $i++) { docker exec enicar-mysql mysqladmin ping -uroot --silent *> $null; if ($LASTEXITCODE -eq 0) { break }; Start-Sleep 2 }
Write-Host "    MySQL pret (port 3306)" -ForegroundColor Green

Write-Host "3/4 Backend Spring Boot (port 9090)..." -ForegroundColor Cyan
$ok = $false
try { $ok = (Invoke-WebRequest http://localhost:9090/api/clubs -UseBasicParsing -TimeoutSec 3).StatusCode -eq 200 } catch {}
if (-not $ok) {
  Start-Process powershell -ArgumentList "-NoExit", "-Command", "`$host.UI.RawUI.WindowTitle='Backend ENICarthage'; java -jar '$racine\backend\target\backend-0.0.1-SNAPSHOT.jar'" -WindowStyle Minimized
  for ($i = 0; $i -lt 60; $i++) { Start-Sleep 3; try { if ((Invoke-WebRequest http://localhost:9090/api/clubs -UseBasicParsing -TimeoutSec 3).StatusCode -eq 200) { $ok = $true; break } } catch {} }
}
if ($ok) { Write-Host "    Backend pret : http://localhost:9090/api" -ForegroundColor Green } else { Write-Host "    Backend non demarre : voir la fenetre 'Backend ENICarthage'" -ForegroundColor Red; exit 1 }

Write-Host "4/4 Verification rapide (TF-03 et TST-02)..." -ForegroundColor Cyan
Push-Location "$racine\frontend"
npx playwright test -c playwright.plan.config.js --project=edge --grep "TF-03|TST-02" --reporter=line
Pop-Location
Write-Host "Pret pour la demo. Le frontend (port 5173) est lance automatiquement par Playwright." -ForegroundColor Green
