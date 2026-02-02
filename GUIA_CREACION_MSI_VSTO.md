# Guía: Creación de un Instalador MSI para VSTO Add-in

![Visual Studio 2022](https://img.shields.io/badge/Visual_Studio_2022-5C2D91?style=flat&logo=visual-studio&logoColor=white)
![.NET](https://img.shields.io/badge/.NET-512BD4?style=flat&logo=dotnet&logoColor=white)
![C#](https://img.shields.io/badge/C%23-239120?style=flat&logo=c-sharp&logoColor=white)
![PowerShell](https://img.shields.io/badge/PowerShell-5391FE?style=flat&logo=powershell&logoColor=white)
![Microsoft Office](https://img.shields.io/badge/Microsoft_Office-D83B01?style=flat&logo=microsoft-office&logoColor=white)

Esta guía detalla los pasos necesarios para crear un instalador MSI para un complemento de Office (VSTO), incluyendo la gestión automática de la instalación de un certificado de confianza.

---

## 📂 Estructura de Carpetas Recomendada

Organiza tu solución de la siguiente manera para mantener los certificados y archivos de instalación ordenados:

```text
MiProyectoVSTO/
├── MyAddIn/                 # Proyecto de VSTO (C#)
│   ├── Ribbons/             # Componentes visuales
│   ├── ThisAddIn.cs         # Lógica principal
│   └── MyAddIn.csproj
├── MySetup/                 # Proyecto de Visual Studio Installer
│   └── MySetup.vdproj
└── Security/                # Carpeta para certificados
    ├── vsto-codesign.pfx    # Para firmar el código (Privado)
    └── vsto-codesign.cer    # Para el instalador MSI (Público)
```

---

## 🚀 Caso Práctico: Botón de Saludo

Antes de configurar el instalador, asegúrate de tener algo funcional. Sigue estos pasos para crear un botón simple:

1. **Crear el Ribbon:**
   - Clic derecho en el proyecto > **Add** > **New Item...**
   - Selecciona **Ribbon (Visual Designer)** y llámalo `MainRibbon.cs`.

2. **Diseñar el Botón:**
   - Abre el diseñador de `MainRibbon.cs`.
   - En el cuadro de herramientas (**Toolbox**), arrastra un **Button** al grupo predeterminado.
   - En **Propiedades**, cambia el `Label` a "Saludar" y el `ControlId` a `btnSaludar`.

3. **Escribir el Código:**
   - Haz doble clic en el botón para generar el evento `Click`.
   - Agrega el siguiente código:

```csharp
private void btnSaludar_Click(object sender, RibbonControlEventArgs e)
{
    System.Windows.Forms.MessageBox.Show(
        "¡Hola! Este es un saludo desde tu Add-in VSTO sencillo.",
        "Saludo VSTO",
        System.Windows.Forms.MessageBoxButtons.OK,
        System.Windows.Forms.MessageBoxIcon.Information
    );
}
```

---

## 1. Crear Certificado Personalizado

Para que el Add-in sea confiable, necesitamos un certificado de firma de código. Ejecuta el siguiente script de PowerShell para generar los archivos `.pfx` (con clave privada) y `.cer` (público).

### Script de Generación de Certificado
```powershell
# ======= Parámetros =======
$Subject = "CN=Jhony dev vsto Addin"
$Years   = 5
$SecurityDir = ".\Security"
$PfxPath = "$SecurityDir\vsto-codesign.pfx"
$CerPath = "$SecurityDir\vsto-codesign.cer"
$PfxPwd  = ConvertTo-SecureString "tghnugbtd254mnbrt4" -AsPlainText -Force

# ======= Crear carpeta si no existe =======
if (!(Test-Path $SecurityDir)) { New-Item -ItemType Directory -Path $SecurityDir }

# ======= Crear certificado en almacén del usuario actual =======
$NotAfter = (Get-Date).AddYears($Years)
$cert = New-SelfSignedCertificate `
    -Type CodeSigningCert `
    -Subject $Subject `
    -KeyAlgorithm RSA `
    -KeyLength 2048 `
    -HashAlgorithm SHA256 `
    -KeyUsage DigitalSignature `
    -KeyExportPolicy Exportable `
    -NotAfter $NotAfter `
    -CertStoreLocation "Cert:\CurrentUser\My"

# ======= Exportar PFX (para Visual Studio) =======
Export-PfxCertificate -Cert $cert -FilePath $PfxPath -Password $PfxPwd | Out-Null

# ======= Exportar CER (para distribución) =======
Export-Certificate -Cert $cert -FilePath $CerPath | Out-Null

Write-Host "PFX generado en: $PfxPath"
Write-Host "CER generado en: $CerPath"
Write-Host "Thumbprint: $($cert.Thumbprint)"
```

---

## 2. Configurar Firma en Visual Studio

1. En el proyecto VSTO, ve a **Propiedades**.
2. Selecciona la pestaña **Firma (Signing)**.
3. Haz clic en **Select from File...** y selecciona el archivo `.pfx` creado anteriormente.
4. Introduce la contraseña del certificado.
5. **Compila** el proyecto en modo **Release**.

---

## 3. Preparar el Proyecto de Instalación

1. Instala la extensión **Microsoft Visual Studio Installer Projects 2022** desde *Extensiones > Administrar extensiones*.
2. Reinicia Visual Studio si es necesario.
3. Agrega un nuevo proyecto de tipo **Setup Project** a tu solución.

---

## 4. Configurar el Sistema de Archivos del Instalador

1. Clic derecho en el proyecto de Setup > **View** > **Sistema de archivos (File System)**.
2. En **Application Folder**, haz clic derecho > **Add** > **Resultados del proyecto (Project Output)**.
   - Selecciona el resultado principal de tu proyecto VSTO.
3. (Opcional) En la parte derecha, haz clic derecho > **Add** > **Archivo (File)**:
   - Agrega manualmente los archivos de la carpeta `bin/Release` si faltan.
   - **IMPORTANTE:** Agrega el archivo `.cer` generado en el paso 1.

---

## 5. Propiedades del Proyecto Setup

Selecciona el proyecto de Setup y en la ventana de **Propiedades**, configura:
- **Author:** Tu nombre u organización.
- **Manufacturer:** Nombre de la carpeta de instalación (ej: `MiEmpresa`).
- **InstallAllUsers:** `True`.
- **Description:** Descripción del Add-in.

---

## 6. Configuración del Registro (Regedit)

Para que Excel/Office reconozca el Add-in, debemos registrarlo.
1. Clic derecho en el Setup > **View** > **Registro (Registry)**.
2. Crea la siguiente estructura de carpetas:
   `HKEY_CURRENT_USER\Software\Microsoft\Office\Excel\Addins\[NombreDeTuProyecto]`
3. Agrega los siguientes valores:
   - `Description` (string): Descripción del Add-in.
   - `FriendlyName` (string): Nombre visible en Excel.
   - `LoadBehavior` (DWORD): `3`.
   - `Manifest` (string): `[TARGETDIR][NombreDeTuProyecto].vsto|vstolocal`

> **Nota:** La ruta `[TARGETDIR]` se resolverá dinámicamente durante la instalación.

---

## 7. Automatización de la Confianza del Certificado

Para evitar que el usuario reciba alertas de seguridad, instalaremos el certificado automáticamente mediante una **Custom Action**.

### Clase de Instalación (C#)
Agrega una nueva clase a tu proyecto VSTO principal:

```csharp
using System;
using System.Collections;
using System.ComponentModel;
using System.Configuration.Install;
using System.Security.Cryptography.X509Certificates;
using System.IO;

namespace TuProyecto
{
    [RunInstaller(true)]
    public partial class InstaladorCertificado : System.Configuration.Install.Installer
    {
        public override void Install(IDictionary stateSaver)
        {
            base.Install(stateSaver);
            try
            {
                string certPath = this.Context.Parameters["CertPath"];
                if (File.Exists(certPath))
                {
                    X509Certificate2 cert = new X509Certificate2(certPath);
                    // Usamos CurrentUser\Root para evitar requerir permisos de administrador elevados
                    X509Store store = new X509Store(StoreName.Root, StoreLocation.CurrentUser);
                    store.Open(OpenFlags.ReadWrite);

                    var found = store.Certificates.Find(X509FindType.FindByThumbprint, cert.Thumbprint, false);

                    if (found.Count == 0)
                    {
                        store.Add(cert);
                    }

                    store.Close();
                }
            }
            catch { /* Evita fallos si el certificado ya existe o hay errores de permisos */ }
        }
    }
}
```

### Configurar Acción Personalizada
1. Clic derecho sobre el proyecto de Setup > **View** > **Custom Actions**.
2. Sobre la carpeta **Install**, clic derecho > **Add Custom Action**.
3. Selecciona **Application Folder** > **Primary Output from [TuProyecto]**.
4. En las propiedades del objeto recién agregado, configura:
   - **Condition:** `NOT Installed`
   - **CustomActionData:** `/CertPath="[TARGETDIR]vsto-codesign.cer"`
   - **InstallerClass:** `True`

---

## Notas Generales
- **TARGETDIR:** Es la carpeta especificada en la propiedad *Manufacturer*.
- Asegúrate de que el nombre del archivo `.cer` en `CustomActionData` coincida exactamente con el archivo que agregaste en el Paso 4.
