# Despliega el bot de Casa China a la VM de Google Cloud.
# Copiar como desplegar.ps1, completar los datos reales y correr antes:
#   gcloud auth login
#
# Hace: backup del bot actual -> sube el nuevo -> prueba en la VM SIN mandar
# mail -> muestra el estado del timer diario. Si la prueba falla, vuelve atras.

$ErrorActionPreference = "Stop"

$VM      = "USUARIO@NOMBRE_DE_TU_VM"
$ZONA    = "us-central1-a"
$PROY    = "TU-PROYECTO-GCP"
$DIR     = "/home/USUARIO/casachina-bot"
$ARCHIVOS = @("bot_casachina.py", "articulos.txt")

function Remoto($cmd) {
    gcloud compute ssh $VM --zone $ZONA --project $PROY --command $cmd
    if ($LASTEXITCODE -ne 0) { throw "Fallo el comando remoto: $cmd" }
}

Write-Host "`n[1/4] Backup de la version actual en la VM..." -ForegroundColor Cyan
$sello = Get-Date -Format "yyyyMMdd-HHmmss"
Remoto "cd $DIR && mkdir -p backups/$sello && cp $($ARCHIVOS -join ' ') backups/$sello/ 2>/dev/null; ls backups | tail -3"

Write-Host "`n[2/4] Subiendo archivos..." -ForegroundColor Cyan
foreach ($a in $ARCHIVOS) {
    gcloud compute scp (Join-Path $PSScriptRoot $a) "${VM}:$DIR/$a" --zone $ZONA --project $PROY
    if ($LASTEXITCODE -ne 0) { throw "Fallo el scp de $a" }
}

Write-Host "`n[3/4] Probando en la VM (scrapea de verdad, NO manda mail)..." -ForegroundColor Cyan
try {
    Remoto "cd $DIR && ./venv/bin/python bot_casachina.py --sin-mail"
} catch {
    Write-Host "La prueba fallo. Restaurando la version anterior..." -ForegroundColor Red
    Remoto "cd $DIR && cp backups/$sello/* ."
    throw
}

Write-Host "`n[4/4] Estado del timer diario..." -ForegroundColor Cyan
Remoto "systemctl list-timers casachina-bot.timer --all --no-pager"

Write-Host "`nListo. El bot corre solo segun el timer de arriba." -ForegroundColor Green
