# Despliega el bot de Casa China a la VM de Google Cloud.
# Requiere haber corrido antes:  gcloud auth login   (con tu-cuenta@ejemplo.com)
#
# Hace: backup del bot viejo -> sube el nuevo -> prueba en la VM SIN mandar mail
# -> muestra el estado del timer diario.

$ErrorActionPreference = "Stop"
$env:PATH += ";C:\Users\TU_USUARIO\AppData\Local\Google\Cloud SDK\google-cloud-sdk\bin"

$VM      = "USUARIO@NOMBRE_DE_TU_VM"
$ZONA    = "us-central1-a"
$PROY    = "TU-PROYECTO-GCP"
$FUENTE  = Join-Path $PSScriptRoot "bot_casachina_servidor.py"
$LOCAL   = Join-Path $PSScriptRoot "bot_casachina.py"
$REMOTO  = "/home/USUARIO/casachina-bot/bot_casachina.py"

# El archivo que se edita es bot_casachina_servidor.py; el que viaja a la VM se
# llama bot_casachina.py. Se sincroniza aca para no subir una version vieja.
Copy-Item $FUENTE $LOCAL -Force
Write-Host "Sincronizado bot_casachina.py desde bot_casachina_servidor.py" -ForegroundColor DarkGray

function Remoto($cmd) {
    gcloud compute ssh $VM --zone $ZONA --project $PROY --command $cmd
    if ($LASTEXITCODE -ne 0) { throw "Fallo el comando remoto: $cmd" }
}

Write-Host "`n[1/4] Backup del bot actual en la VM..." -ForegroundColor Cyan
Remoto "cp $REMOTO $REMOTO.bak-`$(date +%Y%m%d-%H%M%S) && ls -la /home/USUARIO/casachina-bot/"

Write-Host "`n[2/4] Subiendo el bot nuevo..." -ForegroundColor Cyan
gcloud compute scp $LOCAL "${VM}:$REMOTO" --zone $ZONA --project $PROY
if ($LASTEXITCODE -ne 0) { throw "Fallo el scp" }

Write-Host "`n[3/4] Probando en la VM (scrapea de verdad, NO manda mail)..." -ForegroundColor Cyan
$prueba = @'
cd /home/USUARIO/casachina-bot && ./venv/bin/python -c "
import bot_casachina as b
df = b.scrape_casachina()
con = int(df['Precio'].str.startswith('\$').sum())
baja = int((df['Precio'] == b.TEXTO_NO_DISPONIBLE).sum())
nf = int((df['Precio'] == b.TEXTO_NO_ENCONTRADO).sum())
print('FILAS=%d CON_PRECIO=%d SIN_RESULTADO=%d DADOS_DE_BAJA=%d' % (len(df), con, nf, baja))
b.generar_excel(df, '/tmp/prueba_casachina.xlsx', '2026-08-10')
print('Excel de prueba OK')
"
'@
Remoto $prueba

Write-Host "`n[4/4] Estado del agendado diario..." -ForegroundColor Cyan
Remoto "systemctl list-timers casachina-bot.timer --all --no-pager; echo '--- unit ---'; cat /etc/systemd/system/casachina-bot.timer"

Write-Host "`nListo. El bot corre solo segun el timer de arriba." -ForegroundColor Green
