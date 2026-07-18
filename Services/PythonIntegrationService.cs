using System;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;

namespace DocumentMarker_B_.Services
{
    public static class PythonIntegrationService
    {
        // Python exe'sine komutları ve argümanları fırlatır, çökme olmadan sonucu alıp UI'a teslim eder.
        public static async Task<(bool IsSuccess, string Message)> FetchDocumentAsync(string docId, string docVer, string pythonScriptPath)
        {
            if (!File.Exists(pythonScriptPath))
                return (false, $"Sistem hatası: Python betiği bulunamadı:\n{pythonScriptPath}");

            try
            {
                string args = $"-X utf8 \"{pythonScriptPath}\" \"{docId}\"";
                if (!string.IsNullOrWhiteSpace(docVer)) args += $" \"{docVer}\"";

                var processStartInfo = new ProcessStartInfo
                {
                    FileName = "python",
                    Arguments = args,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    StandardOutputEncoding = System.Text.Encoding.UTF8,
                    StandardErrorEncoding = System.Text.Encoding.UTF8
                };

                // Kanka Python'ın Windows'ta dili kaybetmemesi için ortam değişkenini zorla UTF-8 yapıyoruz.
                processStartInfo.EnvironmentVariables["PYTHONIOENCODING"] = "utf-8";

                using (var process = new Process { StartInfo = processStartInfo })
                {
                    process.Start();
                    string output = await process.StandardOutput.ReadToEndAsync();
                    string error = await process.StandardError.ReadToEndAsync();
                    process.WaitForExit();

                    output = output.Trim();

                    if (output.StartsWith("ERROR:"))
                        return (false, output.Substring(6).Trim());

                    if (!string.IsNullOrWhiteSpace(output) && File.Exists(output))
                        return (true, output);

                    return (false, "Bilinmeyen bir hata oluştu veya dosya yolu geçersiz.\nDetay: " + error);
                }
            }
            catch (Exception ex)
            {
                return (false, "Python işlemi başlatılamadı. Bilgisayarınızda Python yüklü mü?\nDetay: " + ex.Message);
            }
        }
    }
}