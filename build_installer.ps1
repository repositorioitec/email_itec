# Build script for standalone Windows GUI installer: dist\Instalar_Outlook_Webmail.exe
# Compiles a native .NET Windows Forms .EXE with portable Node.js + app embedded inside!
$ErrorActionPreference = 'Stop'

$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$BuildDir = Join-Path $env:TEMP "outlook_webmail_build_$(Get-Random)"
$StageDir = Join-Path $BuildDir 'stage'
$DistDir = Join-Path $ProjectRoot 'dist'
$OutputExe = Join-Path $DistDir 'Instalar_Outlook_Webmail.exe'

Write-Host "==> Preparando build em $BuildDir..."
New-Item -ItemType Directory -Path $StageDir -Force | Out-Null
New-Item -ItemType Directory -Path $DistDir -Force | Out-Null

# 1. Copy portable node.exe (so target Windows PC does NOT need Node.js installed!)
$NodeExe = (Get-Command node).Source
Write-Host "==> Copiando runtime portatil Node.js ($NodeExe)..."
Copy-Item -Path $NodeExe -Destination (Join-Path $StageDir 'node.exe') -Force

# 2. Copy application files (excluding personal config.json / .env / dist / installer)
Write-Host "==> Copiando arquivos da aplicacao..."
$CoreFiles = @('server.js', 'imap-service.js', 'smtp-service.js', 'package.json', 'README.md', 'configurar_endereco_outlook_itec.bat')
foreach ($f in $CoreFiles) {
  $src = Join-Path $ProjectRoot $f
  if (Test-Path $src) {
    Copy-Item -Path $src -Destination (Join-Path $StageDir $f) -Force
  }
}

Copy-Item -Path (Join-Path $ProjectRoot 'public') -Destination (Join-Path $StageDir 'public') -Recurse -Force
Copy-Item -Path (Join-Path $ProjectRoot 'node_modules') -Destination (Join-Path $StageDir 'node_modules') -Recurse -Force

# 3. Create clean starter config.default.json (no personal password/email)
$DefaultConfig = @{
  imap = @{
    host = 'h58.servidorhh.com'
    port = '993'
    secure = $true
    user = ''
    password = ''
  }
  smtp = @{
    host = 'h58.servidorhh.com'
    port = '587'
    secure = $false
    user = ''
    password = ''
  }
  signature = @{
    enabled = $true
    autoNewMail = $true
    autoReplyForward = $true
    template = 'executive'
    themeColor = '#0078d4'
    fullName = ''
    jobTitle = ''
    company = 'ITEC Ensino'
    phone = ''
    email = ''
    website = 'www.itecensino.com.br'
    logoDataUrl = ''
    html = ''
  }
  savedEmails = @()
  signaturesByUser = @{}
  contactsByUser = @{}
  deletedContactsByUser = @{}
  calendarByUser = @{}
  todosByUser = @{}
  emailTemplates = @()
  messageLikes = @{}
  layout = @{ readingPane = 'right' }
  demoModeIfDisconnected = $false
}
$DefaultConfig | ConvertTo-Json -Depth 6 | Set-Content -Path (Join-Path $StageDir 'config.default.json') -Encoding UTF8

# 4. Compress stage folder into app.zip using fast .NET ZipFile
$AppZip = Join-Path $BuildDir 'app.zip'
Write-Host "==> Compactando app.zip..."
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($StageDir, $AppZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

# 5. Compile native Windows GUI Installer (.EXE) with app.zip embedded as a resource
Write-Host "==> Compilando executavel Windows nativo (.EXE)..."
$CSharpSource = @'
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OutlookWebmailInstaller
{
    public class InstallerForm : Form
    {
        private const string AppName = "Outlook Webmail ITEC";
        private const string AppVersion = "4.8.7";
        private readonly string InstallDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OutlookWebmailITEC"
        );

        private Label lblTitle;
        private Label lblStatus;
        private ProgressBar progressBar;
        private Button btnInstall;
        private Button btnCancel;

        public InstallerForm()
        {
            Text = "Instalador - " + AppName;
            Size = new Size(460, 230);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9.5f);

            lblTitle = new Label
            {
                Text = AppName + " (v" + AppVersion + ")",
                Font = new Font("Segoe UI", 13f, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 120, 212),
                Location = new Point(22, 18),
                Size = new Size(400, 28)
            };

            lblStatus = new Label
            {
                Text = "Este assistente instalara o sistema de e-mail em:\r\n" + InstallDir + "\r\nNao requer Node.js nem permissoes de administrador.",
                Location = new Point(22, 52),
                Size = new Size(405, 58),
                ForeColor = Color.FromArgb(50, 49, 48)
            };

            progressBar = new ProgressBar
            {
                Location = new Point(22, 118),
                Size = new Size(400, 20),
                Style = ProgressBarStyle.Continuous,
                Visible = false
            };

            btnCancel = new Button
            {
                Text = "Cancelar",
                Location = new Point(236, 152),
                Size = new Size(88, 30),
                FlatStyle = FlatStyle.System
            };
            btnCancel.Click += (s, e) => Close();

            btnInstall = new Button
            {
                Text = "Instalar",
                Location = new Point(332, 152),
                Size = new Size(90, 30),
                BackColor = Color.FromArgb(0, 120, 212),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnInstall.FlatAppearance.BorderSize = 0;
            btnInstall.Click += async (s, e) => await RunInstallAsync();

            Controls.Add(lblTitle);
            Controls.Add(lblStatus);
            Controls.Add(progressBar);
            Controls.Add(btnCancel);
            Controls.Add(btnInstall);
        }

        private void SetStatus(string text, int percent)
        {
            if (InvokeRequired)
            {
                Invoke(new Action(() => SetStatus(text, percent)));
                return;
            }
            lblStatus.Text = text;
            if (percent >= 0 && percent <= 100) progressBar.Value = percent;
        }

        private async Task RunInstallAsync()
        {
            btnInstall.Enabled = false;
            btnCancel.Enabled = false;
            progressBar.Visible = true;
            progressBar.Value = 5;

            try
            {
                await Task.Run(() => DoInstall());
                SetStatus("Instalacao concluida com sucesso!", 100);

                var res = MessageBox.Show(
                    AppName + " foi instalado com sucesso!\r\n\r\nAtalhos foram criados na Area de Trabalho e no Menu Iniciar.\r\nDeseja abrir o sistema agora?",
                    "Instalacao Concluida - " + AppName,
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Information
                );

                if (res == DialogResult.Yes)
                {
                    string vbs = Path.Combine(InstallDir, "OutlookWebmail.vbs");
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = Path.Combine(Environment.SystemDirectory, "wscript.exe"),
                        Arguments = "\"" + vbs + "\"",
                        WorkingDirectory = InstallDir,
                        UseShellExecute = false
                    });
                }
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Erro durante a instalacao:\r\n" + ex.Message,
                    "Erro - " + AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                btnInstall.Enabled = true;
                btnCancel.Enabled = true;
            }
        }

        private void DoInstall()
        {
            SetStatus("Encerrando instancias anteriores...", 10);
            foreach (var proc in Process.GetProcessesByName("node"))
            {
                try
                {
                    if (proc.MainModule != null &&
                        proc.MainModule.FileName.StartsWith(InstallDir, StringComparison.OrdinalIgnoreCase))
                    {
                        proc.Kill();
                        proc.WaitForExit(3000);
                    }
                }
                catch { }
            }

            string existingConfig = Path.Combine(InstallDir, "config.json");
            string tempConfigBackup = Path.Combine(Path.GetTempPath(), "outlook_webmail_cfg_" + Guid.NewGuid().ToString("N") + ".json");
            bool hadConfig = File.Exists(existingConfig);
            if (hadConfig)
            {
                File.Copy(existingConfig, tempConfigBackup, true);
            }

            Directory.CreateDirectory(InstallDir);

            SetStatus("Extraindo arquivos do sistema e runtime Node.js...", 30);
            string tempZip = Path.Combine(Path.GetTempPath(), "outlook_webmail_payload_" + Guid.NewGuid().ToString("N") + ".zip");
            try
            {
                var asm = Assembly.GetExecutingAssembly();
                string resName = null;
                foreach (var name in asm.GetManifestResourceNames())
                {
                    if (name.EndsWith("app.zip", StringComparison.OrdinalIgnoreCase))
                    {
                        resName = name;
                        break;
                    }
                }
                if (resName == null)
                    throw new Exception("Pacote interno app.zip nao encontrado no executavel.");

                using (var stream = asm.GetManifestResourceStream(resName))
                using (var fs = new FileStream(tempZip, FileMode.Create, FileAccess.Write))
                {
                    stream.CopyTo(fs);
                }

                SetStatus("Instalando arquivos em " + InstallDir + "...", 55);
                using (var archive = ZipFile.OpenRead(tempZip))
                {
                    int total = archive.Entries.Count;
                    int idx = 0;
                    foreach (var entry in archive.Entries)
                    {
                        string destPath = Path.Combine(InstallDir, entry.FullName);
                        if (string.IsNullOrEmpty(entry.Name))
                        {
                            Directory.CreateDirectory(destPath);
                        }
                        else
                        {
                            Directory.CreateDirectory(Path.GetDirectoryName(destPath));
                            entry.ExtractToFile(destPath, true);
                        }
                        idx++;
                        if (idx % 120 == 0 && total > 0)
                        {
                            int pct = 55 + (int)(30.0 * idx / total);
                            SetStatus("Instalando arquivos (" + idx + "/" + total + ")...", pct);
                        }
                    }
                }
            }
            finally
            {
                try { if (File.Exists(tempZip)) File.Delete(tempZip); } catch { }
            }

            if (hadConfig && File.Exists(tempConfigBackup))
            {
                File.Copy(tempConfigBackup, existingConfig, true);
                try { File.Delete(tempConfigBackup); } catch { }
            }
            else if (!File.Exists(existingConfig))
            {
                string defaultCfg = Path.Combine(InstallDir, "config.default.json");
                if (File.Exists(defaultCfg))
                    File.Copy(defaultCfg, existingConfig, true);
            }

            SetStatus("Criando atalhos e desinstalador...", 90);
            string launcherBat = Path.Combine(InstallDir, "iniciar_webmail.bat");
            string batContent =
                "@echo off\r\n" +
                "cd /d \"%~dp0\"\r\n" +
                "set PORT=4000\r\n" +
                "powershell -NoProfile -Command \"try { Invoke-WebRequest -Uri 'http://localhost:4000/api/server-boot-id' -UseBasicParsing -TimeoutSec 1 | Out-Null; exit 0 } catch { exit 1 }\"\r\n" +
                "if %ERRORLEVEL% NEQ 0 (\r\n" +
                "  start \"\" /B \"%~dp0node.exe\" \"%~dp0server.js\"\r\n" +
                "  timeout /t 2 /nobreak >nul\r\n" +
                ")\r\n" +
                "set TARGET_URL=http://localhost:4000\r\n" +
                "powershell -NoProfile -Command \"try { Invoke-WebRequest -Uri 'http://outlook.itec/api/server-boot-id' -UseBasicParsing -TimeoutSec 1 | Out-Null; exit 0 } catch { exit 1 }\"\r\n" +
                "if %ERRORLEVEL% EQU 0 (\r\n" +
                "  set TARGET_URL=http://outlook.itec\r\n" +
                ") else (\r\n" +
                "  powershell -NoProfile -Command \"try { Invoke-WebRequest -Uri 'http://outlook.itec:4000/api/server-boot-id' -UseBasicParsing -TimeoutSec 1 | Out-Null; exit 0 } catch { exit 1 }\"\r\n" +
                "  if %ERRORLEVEL% EQU 0 set TARGET_URL=http://outlook.itec:4000\r\n" +
                ")\r\n" +
                "start \"\" \"%TARGET_URL%\"\r\n";
            File.WriteAllText(launcherBat, batContent, Encoding.ASCII);

            string launcherVbs = Path.Combine(InstallDir, "OutlookWebmail.vbs");
            string vbsContent =
                "Set WshShell = CreateObject(\"WScript.Shell\")\r\n" +
                "WshShell.Run Chr(34) & \"" + launcherBat + "\" & Chr(34), 0, False\r\n";
            File.WriteAllText(launcherVbs, vbsContent, Encoding.ASCII);

            string uninstallBat = Path.Combine(InstallDir, "Desinstalar.bat");
            string uninstallContent =
                "@echo off\r\n" +
                "title Desinstalar " + AppName + "\r\n" +
                "echo Encerrando " + AppName + "...\r\n" +
                "powershell -NoProfile -Command \"Get-Process -Name node -ErrorAction SilentlyContinue | Where-Object { try { $_.Path -like '" + InstallDir + "*' } catch { $false } } | Stop-Process -Force -ErrorAction SilentlyContinue\"\r\n" +
                "del /f /q \"%USERPROFILE%\\Desktop\\" + AppName + ".lnk\" 2>nul\r\n" +
                "rmdir /s /q \"%APPDATA%\\Microsoft\\Windows\\Start Menu\\Programs\\" + AppName + "\" 2>nul\r\n" +
                "reg delete \"HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\OutlookWebmailITEC\" /f >nul 2>&1\r\n" +
                "cd /d \"%TEMP%\"\r\n" +
                "start \"\" cmd /c \"timeout /t 2 /nobreak >nul & rmdir /s /q \\\"" + InstallDir + "\\\"\"\r\n" +
                "echo " + AppName + " desinstalado com sucesso!\r\n" +
                "timeout /t 3 /nobreak >nul\r\n";
            File.WriteAllText(uninstallBat, uninstallContent, Encoding.ASCII);

            // Create Desktop & Start Menu shortcuts using WScript.Shell COM
            string desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            string startMenuDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), AppName);
            Directory.CreateDirectory(startMenuDir);

            string iconLoc = Path.Combine(Environment.SystemDirectory, "shell32.dll") + ",156";
            string wscriptExe = Path.Combine(Environment.SystemDirectory, "wscript.exe");

            CreateShortcut(Path.Combine(desktopDir, AppName + ".lnk"), wscriptExe, "\"" + launcherVbs + "\"", InstallDir, "Abrir " + AppName, iconLoc);
            CreateShortcut(Path.Combine(startMenuDir, AppName + ".lnk"), wscriptExe, "\"" + launcherVbs + "\"", InstallDir, "Abrir " + AppName, iconLoc);
            CreateShortcut(Path.Combine(startMenuDir, "Desinstalar " + AppName + ".lnk"), uninstallBat, "", InstallDir, "Remover " + AppName, Path.Combine(Environment.SystemDirectory, "shell32.dll") + ",131");

            // Register in Windows Installed Apps (HKCU - no admin required)
            using (var key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\OutlookWebmailITEC"))
            {
                if (key != null)
                {
                    key.SetValue("DisplayName", AppName);
                    key.SetValue("DisplayVersion", AppVersion);
                    key.SetValue("Publisher", "ITEC Ensino");
                    key.SetValue("InstallLocation", InstallDir);
                    key.SetValue("UninstallString", "\"" + uninstallBat + "\"");
                    key.SetValue("DisplayIcon", iconLoc);
                    key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                }
            }
        }

        private static void CreateShortcut(string shortcutPath, string targetPath, string args, string workDir, string desc, string iconLoc)
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            dynamic shell = Activator.CreateInstance(shellType);
            dynamic shortcut = shell.CreateShortcut(shortcutPath);
            shortcut.TargetPath = targetPath;
            shortcut.Arguments = args;
            shortcut.WorkingDirectory = workDir;
            shortcut.Description = desc;
            shortcut.IconLocation = iconLoc;
            shortcut.Save();
        }

        [STAThread]
        public static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new InstallerForm());
        }
    }
}
'@

$TempExe = Join-Path $BuildDir 'Instalar_Outlook_Webmail.exe'
$Provider = New-Object Microsoft.CSharp.CSharpCodeProvider
$Params = New-Object System.CodeDom.Compiler.CompilerParameters
$Params.GenerateExecutable = $true
$Params.OutputAssembly = $TempExe
$Params.CompilerOptions = '/target:winexe /optimize+'
$Params.ReferencedAssemblies.Add('System.dll') | Out-Null
$Params.ReferencedAssemblies.Add('System.Core.dll') | Out-Null
$Params.ReferencedAssemblies.Add('Microsoft.CSharp.dll') | Out-Null
$Params.ReferencedAssemblies.Add('System.Drawing.dll') | Out-Null
$Params.ReferencedAssemblies.Add('System.Windows.Forms.dll') | Out-Null
$Params.ReferencedAssemblies.Add('System.IO.Compression.dll') | Out-Null
$Params.ReferencedAssemblies.Add('System.IO.Compression.FileSystem.dll') | Out-Null
$Params.EmbeddedResources.Add($AppZip) | Out-Null

$Results = $Provider.CompileAssemblyFromSource($Params, $CSharpSource)
if ($Results.Errors.HasErrors) {
  $errText = ($Results.Errors | ForEach-Object { "Linha $($_.Line): $($_.ErrorText)" }) -join "`n"
  throw "Erro ao compilar instalador C#:`n$errText"
}

Copy-Item -Path $TempExe -Destination $OutputExe -Force
$SizeMB = [math]::Round((Get-Item $OutputExe).Length / 1MB, 2)
Write-Host "==> SUCESSO! Executavel gerado: $OutputExe ($SizeMB MB)"

# Cleanup temp build folder
Remove-Item -Path $BuildDir -Recurse -Force -ErrorAction SilentlyContinue
