# PowerShell AD Tools

Conjunto de scripts PowerShell para administración masiva de usuarios en Active Directory, orientados a entornos Windows Server con cargas de trabajo empresariales o gubernamentales.

---

## Scripts incluidos

### `Crear-UsuariosAD.ps1`
Crea usuarios en Active Directory de forma masiva a partir de un archivo Excel.

**Características:**
- Lee columnas: Nombre, Apellido, Usuario, Departamento, Compania, Calle, Ciudad, Estado, CP, Pais, Email, Telefono
- Genera contraseñas seguras con `RandomNumberGenerator` (.NET Cryptography)
- Crea automáticamente la OU si no existe
- Valida duplicados de SAMAccountName y UPN antes de crear
- Modo simulación (`-Simular`) para dry-run sin cambios en AD
- Exporta resultados en Excel (hoja Usuarios Creados + hoja Errores)
- Log detallado con timestamp por ejecución

**Uso:**
```powershell
# Modo real
.\Crear-UsuariosAD.ps1 -ExcelEntrada ".\usuarios.xlsx" -ExcelSalida ".\resultados.xlsx" -DominioUPN "empresa.dominio.com"

# Modo simulación
.\Crear-UsuariosAD.ps1 -ExcelEntrada ".\usuarios.xlsx" -ExcelSalida ".\resultados.xlsx" -DominioUPN "empresa.dominio.com" -Simular
```

---

### `ADUpdate#Emp.ps1`
Asigna el número de empleado (`EmployeeNumber`) a los usuarios de AD a partir del Excel de RH y, de paso, sincroniza su cargo y su OU. Pensado para dejar a cada usuario identificado por un número único y eliminar las confusiones por homónimos.

**Características:**
- Lee columnas: # Empleado, Nombre Completo, Unidad Administrativa, Cargo
- Busca primero por `EmployeeNumber` (verificando que el nombre coincida) y después por DisplayName/Name, con y sin acentos
- Nunca adivina: si un nombre corresponde a varios usuarios (homónimos), la fila se marca como error
- Nunca sobrescribe un `EmployeeNumber` ya asignado ni asigna un número que ya tiene otra persona
- Detecta números de empleado repetidos dentro del propio Excel
- Mueve usuarios entre OUs y actualiza Title y EmployeeNumber
- Detecta y omite registros sin cambios reales
- Crea la OU destino automáticamente si no existe
- Modo simulación (`-Simular`) para dry-run sin cambios en AD
- Exporta resultados en Excel (3 hojas: Actualizados, Sin Cambios, Errores)
- Log detallado con timestamp por ejecución

**Homónimos:** asigna a mano el `EmployeeNumber` en AD a cada uno; en la siguiente ejecución el script los localiza por número.

**Uso:**
```powershell
# Modo real
& '.\ADUpdate#Emp.ps1' -ExcelEntrada ".\rh_empleados.xlsx" -ExcelSalida ".\resultados.xlsx"

# Modo simulación
& '.\ADUpdate#Emp.ps1' -ExcelEntrada ".\rh_empleados.xlsx" -ExcelSalida ".\resultados.xlsx" -Simular
```

---

## Reset-PasswordYLicencias.ps1

Restablece contraseñas y remueve licencias de usuarios en Microsoft 365 / Entra ID (Azure AD) vía Microsoft Graph PowerShell SDK, a partir de un archivo CSV.

Características:

Lee columna: UserPrincipalName
Genera password temporal única por usuario (fuerza cambio en próximo inicio de sesión)
Remueve una licencia específica por SkuId
Modo simulación (-Simular) para dry-run sin cambios reales
Exporta reporte en CSV con el resultado por usuario
Continúa procesando el resto de usuarios si alguno falla, registrando el error en el reporte

Requisitos adicionales:

Módulo Microsoft.Graph: Install-Module Microsoft.Graph -Scope CurrentUser
Rol de Global Admin o User Admin en el tenant
Scopes de Graph: User.ReadWrite.All, Directory.ReadWrite.All

Uso:

# Conectarte al tenant
Connect-MgGraph -Scopes "User.ReadWrite.All", "Directory.ReadWrite.All"

# Modo simulación
.\Reset-PasswordYLicencias.ps1 -CsvPath ".\usuarios.csv" -SkuId "xxxx-xxxx-xxxx" -Simular

# Modo real
.\Reset-PasswordYLicencias.ps1 -CsvPath ".\usuarios.csv" -SkuId "xxxx-xxxx-xxxx"

---

## Requisitos

- Windows Server con PowerShell 5.1 o superior
- Módulo `ActiveDirectory` (RSAT): `Install-WindowsFeature RSAT-AD-PowerShell`
- Módulo `ImportExcel`: instalado automáticamente si no está presente

---

## Notas de seguridad

- El Excel de resultados de creación contiene contraseñas en texto plano. Distribúyelo de forma segura y elimínalo una vez entregadas las credenciales.
- Ningún script contiene credenciales, IPs ni datos de dominio hardcodeados.
- Se recomienda ejecutar siempre con `-Simular` primero para validar antes de aplicar cambios reales.
- El reporte generado por Reset-PasswordYLicencias.ps1 contiene contraseñas temporales en texto plano. Distribúyelo de forma segura y elimínalo una vez comunicadas las credenciales.
---

## Autor

[omar-gopar](https://github.com/omar-gopar) — Ingeniero de Infraestructura y Sistemas
