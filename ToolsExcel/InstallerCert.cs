using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration.Install;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using System.Threading.Tasks;
using System.IO;

namespace ToolsExcel
{
    [RunInstaller(true)]
    public partial class InstallerCert : System.Configuration.Install.Installer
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
