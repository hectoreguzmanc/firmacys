# Sistema de Firmas CYS Aduanales

Sistema centralizado para gestionar las firmas de correo de Outlook.

## Archivos

| Archivo | Descripción |
|---------|-------------|
| `firma-template.html` | Plantilla HTML de la firma (editar para cambios de diseño) |
| `usuarios.csv` | Lista de usuarios con sus datos |
| `logo-cys.png` | Logo de CYS Aduanales |
| `Instalar-Firma.ps1` | Script de PowerShell |
| `Actualizar-Firma.bat` | Archivo para doble clic |

---

## Configuración Inicial (Solo una vez)

### 1. Crear repositorio en GitHub

1. Ve a [github.com](https://github.com) y crea un nuevo repositorio (ej: `firmas-cys`)
2. Hazlo **público** para que las máquinas puedan acceder sin autenticación
3. Sube todos los archivos de esta carpeta

### 2. Actualizar URLs en el script

Edita `Instalar-Firma.ps1` y cambia estas líneas con tu usuario y repo:

```powershell
$urlTemplate = "https://raw.githubusercontent.com/TU_USUARIO/firmas-cys/main/firma-template.html"
$urlUsuarios = "https://raw.githubusercontent.com/TU_USUARIO/firmas-cys/main/usuarios.csv"
$urlLogo = "https://raw.githubusercontent.com/TU_USUARIO/firmas-cys/main/logo-cys.png"
```

### 3. Agregar el logo

Sube tu logo como `logo-cys.png` al repositorio. Recomendado: imagen cuadrada de 200x200px.

### 4. Llenar el CSV de usuarios

Edita `usuarios.csv` con los datos de los 30 usuarios:

```csv
NOMBRE,PUESTO,EMAIL,EXT
Jesica Zepeda,Ejecutiva de Trafico,trafico23@cysaduanales.mx,108
Juan Pérez,Gerente de Operaciones,operaciones@cysaduanales.mx,101
```

### 5. Instalar en cada máquina

Copia estos 2 archivos a cada PC (ej: en el Escritorio):
- `Instalar-Firma.ps1`
- `Actualizar-Firma.bat`

---

## Uso Diario

### Cuando hagas cambios en la firma:

1. Edita los archivos en GitHub:
   - `firma-template.html` para cambios de diseño (Navidad, promociones, etc.)
   - `usuarios.csv` para agregar/modificar usuarios

2. Manda mensaje a los usuarios:
   > "Den doble clic en 'Actualizar-Firma' en su escritorio"

3. ¡Listo! La firma se actualiza automáticamente.

---

## Ejemplos de Cambios Comunes

### Cambiar firma de Navidad

Edita `firma-template.html` y cambia el fondo o agrega un mensaje:

```html
<!-- Agregar después de la dirección -->
<tr>
  <td style="color: #ff6b6b; font-size: 12px; padding-top: 10px;">
    🎄 ¡Felices Fiestas! Les deseamos una Navidad llena de paz y alegría 🎄
  </td>
</tr>
```

### Cambiar teléfono de oficina

Busca esta línea en `firma-template.html`:
```html
<span style="color: #cccccc;">Tel Oficina:</span> 314 333 5992 | 314 333 5993 | 314 138 4436
```

### Agregar nuevo usuario

Agrega una línea al final de `usuarios.csv`:
```csv
Nuevo Usuario,Su Puesto,su.email@cysaduanales.mx,110
```

---

## Solución de Problemas

### "No se pudo descargar la plantilla"
- Verifica que el repositorio sea público
- Verifica las URLs en el script

### "Tu email no está en la lista"
- Agrega el usuario al CSV en GitHub
- El email debe coincidir exactamente (mayúsculas/minúsculas no importan)

### La firma no aparece en Outlook
1. Cierra Outlook completamente
2. Abre Outlook
3. Ve a: Archivo → Opciones → Correo → Firmas
4. Selecciona "CYS_Aduanales" como predeterminada

---

## Estructura del Repositorio

```
firmas-cys/
├── firma-template.html    ← Diseño de la firma
├── usuarios.csv           ← Datos de los 30 usuarios
├── logo-cys.png          ← Logo de la empresa
├── Instalar-Firma.ps1    ← Script (copiar a cada PC)
├── Actualizar-Firma.bat  ← Ejecutable (copiar a cada PC)
└── README.md             ← Este archivo
```
