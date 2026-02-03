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
            ManejarCertificado(true);
        }

        public override void Uninstall(IDictionary savedState)
        {
            base.Uninstall(savedState);
            ManejarCertificado(false);
        }

        private void ManejarCertificado(bool instalar)
        {
            try
            {
                string certPath = this.Context.Parameters["CertPath"];
                if (File.Exists(certPath))
                {
                    X509Certificate2 cert = new X509Certificate2(certPath);

                    // Usamos LocalMachine para que sea para todos los usuarios, 
                    // los instaladores .msi ya corren con privilegios.
                    // Cambiamos Root por TrustedPublisher para evitar el popup de confirmación.
                    using (X509Store store = new X509Store(StoreName.TrustedPublisher, StoreLocation.LocalMachine))
                    {
                        store.Open(OpenFlags.ReadWrite);

                        var found = store.Certificates.Find(X509FindType.FindByThumbprint, cert.Thumbprint, false);

                        if (instalar)
                        {
                            if (found.Count == 0) store.Add(cert);
                        }
                        else
                        {
                            if (found.Count > 0) store.Remove(found[0]);
                        }

                        store.Close();
                    }
                }
            }
            catch { /* Log error if necessary */ }
        }
    }
}
