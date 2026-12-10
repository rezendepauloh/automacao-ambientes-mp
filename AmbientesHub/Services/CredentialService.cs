using System.Diagnostics;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace AmbientesHub.Services;

public static class CredentialService
{
    public const string DefaultCommonCredPath = @"C:\AmbientesVirtuais\Credenciais\cred_comum.xml";
    public const string DefaultAdminCredPath = @"C:\AmbientesVirtuais\Credenciais\cred_admin.xml";
    public const string DefaultAdminAdCredPath = @"C:\AmbientesVirtuais\Credenciais\cred_admin_ad.xml";
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/powershell/2004/04";

    public static (bool Success, string Message, string? Username, string? Password) ReadPlaintextCredential(string xmlPath = DefaultAdminCredPath)
    {
        var sw = Stopwatch.StartNew();
        if (!File.Exists(xmlPath))
        {
            AppLoggerService.Warning($"Cofre DPAPI não encontrado: '{xmlPath}'.", nameof(CredentialService));
            return (false, $"Arquivo de credencial não encontrado: {xmlPath}", null, null);
        }

        try
        {
            // Anti XXE/DoS: arquivo limitado a 64 KB, DTD proibido e resolver de entidades externas desabilitado.
            long fileLen = new FileInfo(xmlPath).Length;
            if (fileLen > 64 * 1024)
            {
                AppLoggerService.Warning($"Cofre '{xmlPath}' rejeitado por exceder 64 KB ({fileLen} bytes).", nameof(CredentialService));
                return (false, "Arquivo de credencial excede o tamanho máximo permitido (64 KB).", null, null);
            }

            var readerSettings = new System.Xml.XmlReaderSettings
            {
                DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 64 * 1024
            };
            XDocument doc;
            using (var xmlReader = System.Xml.XmlReader.Create(xmlPath, readerSettings))
            {
                doc = XDocument.Load(xmlReader);
            }
            var userEl = doc.Descendants(Ns + "S").FirstOrDefault(e => (string?)e.Attribute("N") == "UserName");
            var passEl = doc.Descendants(Ns + "SS").FirstOrDefault(e => (string?)e.Attribute("N") == "Password");

            if (userEl == null || passEl == null)
            {
                AppLoggerService.Warning($"Formato Clixml inválido em '{xmlPath}': elementos UserName/Password ausentes.", nameof(CredentialService));
                return (false, "Formato Clixml inválido: elementos de usuário ou senha ausentes.", null, null);
            }

            string username = userEl.Value.Trim();
            string hexPassword = passEl.Value.Trim();

            byte[] encryptedBytes = Convert.FromHexString(hexPassword);
            byte[] decryptedBytes = ProtectedData.Unprotect(encryptedBytes, null, DataProtectionScope.CurrentUser);
            string plainPassword = Encoding.Unicode.GetString(decryptedBytes);

            AppLoggerService.Info(
                $"Cofre DPAPI '{xmlPath}' lido com sucesso para '{username}' em {AppLoggerService.FormatElapsed(sw)}.",
                nameof(CredentialService));
            return (true, "Credencial DPAPI descriptografada com sucesso.", username, plainPassword);
        }
        catch (CryptographicException ex)
        {
            AppLoggerService.Danger(
                $"Falha DPAPI ao descriptografar '{xmlPath}' (provável troca de usuário/máquina): {ex.Message} [{AppLoggerService.FormatElapsed(sw)}].",
                nameof(CredentialService));
            return (false, "Falha na descriptografia DPAPI: a credencial pertence a outro usuário ou máquina.", null, null);
        }
        catch (Exception ex)
        {
            AppLoggerService.LogException(nameof(CredentialService), $"Leitura do cofre '{xmlPath}'", ex, sw.Elapsed);
            return (false, $"Erro ao verificar cofre: {ex.Message}", null, null);
        }
    }

    public static (bool Success, string Message, string? Username) VerifyCredential(string xmlPath)
    {
        var res = ReadPlaintextCredential(xmlPath);
        if (!res.Success)
        {
            return (false, res.Message, null);
        }

        return (true, "Credencial DPAPI ativa e pronta para uso nas automações!", res.Username);
    }

    public static (bool Success, string Message) SaveCredential(string xmlPath, string username, string plainPassword)
    {
        var sw = Stopwatch.StartNew();
        if (string.IsNullOrWhiteSpace(username))
        {
            AppLoggerService.Warning($"Tentativa de gravação de cofre '{xmlPath}' rejeitada: usuário em branco.", nameof(CredentialService));
            return (false, "O nome de usuário não pode estar em branco.");
        }

        if (string.IsNullOrEmpty(plainPassword))
        {
            AppLoggerService.Warning($"Tentativa de gravação de cofre '{xmlPath}' para '{username.Trim()}' rejeitada: senha em branco.", nameof(CredentialService));
            return (false, "A senha não pode estar em branco.");
        }

        try
        {
            string? dir = Path.GetDirectoryName(xmlPath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            byte[] plainBytes = Encoding.Unicode.GetBytes(plainPassword);
            byte[] encryptedBytes = ProtectedData.Protect(plainBytes, null, DataProtectionScope.CurrentUser);
            string hexEncrypted = Convert.ToHexString(encryptedBytes).ToLowerInvariant();

            string cleanUser = System.Security.SecurityElement.Escape(username.Trim());

            string clixml =
$@"<Objs Version=""1.1.0.1"" xmlns=""http://schemas.microsoft.com/powershell/2004/04"">
  <Obj RefId=""0"">
    <TN RefId=""0"">
      <T>System.Management.Automation.PSCredential</T>
      <T>System.Object</T>
    </TN>
    <ToString>System.Management.Automation.PSCredential</ToString>
    <Props>
      <S N=""UserName"">{cleanUser}</S>
      <SS N=""Password"">{hexEncrypted}</SS>
    </Props>
  </Obj>
</Objs>";

            File.WriteAllText(xmlPath, clixml, new UTF8Encoding(false));
            bool aclOk = ConfigService.HardenFilePermissions(xmlPath);

            // Teste imediato de validação
            var test = VerifyCredential(xmlPath);
            if (!test.Success)
            {
                AppLoggerService.Danger($"Cofre '{xmlPath}' gravado, mas validação DPAPI falhou: {test.Message}", nameof(CredentialService));
                return (false, $"O arquivo foi gravado, mas a validação falhou: {test.Message}");
            }

            AppLoggerService.Success(
                $"Cofre DPAPI salvo e validado em '{xmlPath}' para '{username.Trim()}' (ACL600={aclOk}) em {AppLoggerService.FormatElapsed(sw)}.",
                nameof(CredentialService));
            return (true, $"Cofre seguro gravado e validado em: {xmlPath}");
        }
        catch (Exception ex)
        {
            AppLoggerService.LogException(nameof(CredentialService), $"Gravação do cofre '{xmlPath}'", ex, sw.Elapsed);
            return (false, $"Erro ao gravar credencial no cofre: {ex.Message}");
        }
    }
}

