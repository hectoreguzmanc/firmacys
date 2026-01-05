# =============================================================================
# SCRIPT DE FIRMA CYS ADUANALES
# Este script descarga la firma actualizada desde GitHub y la instala en Outlook
# =============================================================================

# --- CONFIGURACIÓN (MODIFICAR ESTOS VALORES) ---
$urlTemplate = "https://raw.githubusercontent.com/TU_USUARIO/TU_REPO/main/firma-template.html"
$urlUsuarios = "https://raw.githubusercontent.com/TU_USUARIO/TU_REPO/main/usuarios.csv"
$urlLogo = "https://raw.githubusercontent.com/TU_USUARIO/TU_REPO/main/logo-cys.png"
$nombreFirma = "CYS_Aduanales"
# ------------------------------------------------

# Obtener el email del usuario actual de Outlook
function Get-OutlookEmail {
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNamespace("MAPI")
        $account = $namespace.Accounts | Select-Object -First 1
        return $account.SmtpAddress.ToLower()
    } catch {
        return $null
    }
}

# Ruta de firmas de Outlook
$signaturePath = "$env:APPDATA\Microsoft\Signatures"

# Crear carpeta si no existe
if (!(Test-Path $signaturePath)) {
    New-Item -ItemType Directory -Path $signaturePath -Force | Out-Null
}

Write-Host "=== Instalador de Firma CYS Aduanales ===" -ForegroundColor Cyan
Write-Host ""

# Descargar plantilla HTML
Write-Host "Descargando plantilla..." -ForegroundColor Yellow
try {
    $template = Invoke-WebRequest -Uri $urlTemplate -UseBasicParsing
    $htmlTemplate = $template.Content
} catch {
    Write-Host "ERROR: No se pudo descargar la plantilla. Verifica tu conexión." -ForegroundColor Red
    Read-Host "Presiona Enter para salir"
    exit
}

# Descargar CSV de usuarios
Write-Host "Descargando datos de usuarios..." -ForegroundColor Yellow
try {
    $csvContent = Invoke-WebRequest -Uri $urlUsuarios -UseBasicParsing
    $usuarios = $csvContent.Content | ConvertFrom-Csv
} catch {
    Write-Host "ERROR: No se pudo descargar el archivo de usuarios." -ForegroundColor Red
    Read-Host "Presiona Enter para salir"
    exit
}

# Detectar email del usuario actual
$emailActual = Get-OutlookEmail

if ($emailActual) {
    Write-Host "Email detectado: $emailActual" -ForegroundColor Green
} else {
    Write-Host "No se pudo detectar el email automaticamente." -ForegroundColor Yellow
    $emailActual = Read-Host "Ingresa tu email de CYS"
    $emailActual = $emailActual.ToLower()
}

# Buscar usuario en el CSV
$usuario = $usuarios | Where-Object { $_.EMAIL.ToLower() -eq $emailActual }

if (!$usuario) {
    Write-Host "ERROR: Tu email ($emailActual) no esta en la lista de usuarios." -ForegroundColor Red
    Write-Host "Contacta al administrador para que te agregue." -ForegroundColor Yellow
    Read-Host "Presiona Enter para salir"
    exit
}

Write-Host ""
Write-Host "Usuario encontrado:" -ForegroundColor Green
Write-Host "  Nombre: $($usuario.NOMBRE)"
Write-Host "  Puesto: $($usuario.PUESTO)"
Write-Host "  Email:  $($usuario.EMAIL)"
Write-Host "  Ext:    $($usuario.EXT)"
Write-Host ""

# Reemplazar variables en la plantilla
$firmaHTML = $htmlTemplate
$firmaHTML = $firmaHTML -replace "{{NOMBRE}}", $usuario.NOMBRE
$firmaHTML = $firmaHTML -replace "{{PUESTO}}", $usuario.PUESTO
$firmaHTML = $firmaHTML -replace "{{EMAIL}}", $usuario.EMAIL
$firmaHTML = $firmaHTML -replace "{{EXT}}", $usuario.EXT
$firmaHTML = $firmaHTML -replace "{{URL_LOGO}}", $urlLogo

# Guardar archivos de firma
Write-Host "Instalando firma..." -ForegroundColor Yellow

# Archivo HTM (para Outlook)
$firmaHTML | Out-File -FilePath "$signaturePath\$nombreFirma.htm" -Encoding UTF8

# Archivo TXT (versión texto plano)
$firmaTexto = @"
$($usuario.NOMBRE)
$($usuario.PUESTO)

Correo: $($usuario.EMAIL)
www.cysaduanales.mx
Ext: $($usuario.EXT)
Tel Oficina: 314 333 5992 | 314 333 5993 | 314 138 4436

Horario de atención
lunes a viernes: 9:00 a 14:00 y 15:30 a 18:00 y sábados: 9:00 a 13:00
Calle Jose Vargas #42 | Col. Tapeixtles | Manzanillo, Col | C.P. 28239
"@
$firmaTexto | Out-File -FilePath "$signaturePath\$nombreFirma.txt" -Encoding UTF8

# Crear carpeta para archivos de la firma
$firmaFilesPath = "$signaturePath\${nombreFirma}_archivos"
if (!(Test-Path $firmaFilesPath)) {
    New-Item -ItemType Directory -Path $firmaFilesPath -Force | Out-Null
}

# Configurar firma por defecto en el registro
Write-Host "Configurando firma por defecto..." -ForegroundColor Yellow
try {
    $regPath = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles"
    # Intentar configurar para nuevos mensajes y respuestas
    $profiles = Get-ChildItem $regPath -ErrorAction SilentlyContinue
    foreach ($profile in $profiles) {
        $accountsPath = "$($profile.PSPath)\9375CFF0413111d3B88A00104B2A6676"
        $accounts = Get-ChildItem $accountsPath -ErrorAction SilentlyContinue
        foreach ($account in $accounts) {
            Set-ItemProperty -Path $account.PSPath -Name "New Signature" -Value $nombreFirma -ErrorAction SilentlyContinue
            Set-ItemProperty -Path $account.PSPath -Name "Reply-Forward Signature" -Value $nombreFirma -ErrorAction SilentlyContinue
        }
    }
} catch {
    Write-Host "Nota: No se pudo configurar automaticamente. Selecciona la firma manualmente en Outlook." -ForegroundColor Yellow
}

Write-Host ""
Write-Host "=========================================" -ForegroundColor Green
Write-Host "  FIRMA INSTALADA CORRECTAMENTE!" -ForegroundColor Green
Write-Host "=========================================" -ForegroundColor Green
Write-Host ""
Write-Host "Pasos siguientes:" -ForegroundColor Cyan
Write-Host "1. Cierra Outlook si esta abierto"
Write-Host "2. Abre Outlook"
Write-Host "3. Ve a Archivo > Opciones > Correo > Firmas"
Write-Host "4. Selecciona '$nombreFirma' como firma predeterminada"
Write-Host ""
Read-Host "Presiona Enter para salir"
