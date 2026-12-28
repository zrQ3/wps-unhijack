using System;
using System.IO;
using System.Reflection;
using System.Text;

namespace WpsUnhijackLauncher
{
    internal static class Program
    {
        private static string _extractDir;

        private static int Main(string[] args)
        {
            try
            {
                Console.OutputEncoding = Encoding.UTF8;
            }
            catch { }

            try
            {
                _extractDir = ExtractEmbeddedFiles();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("解压内嵌脚本失败：" + ex.Message);
                Console.Error.WriteLine("如果杀毒软件拦截了临时目录写入，可以改用仓库 zip 里的 .bat 直接运行。");
                PauseIfInteractive();
                return 2;
            }

            if (args.Length > 0)
            {
                string mode = args[0].ToLowerInvariant();
                if (mode == "--check")
                    return RunScript("Check-WpsHijack.ps1", "");
                if (mode == "--dry-run")
                    return RunScript("Repair-WpsHijack.ps1", "-DryRun");
                Console.Error.WriteLine("未知参数：" + args[0]);
                Console.Error.WriteLine("支持参数：--check（只读体检） 或 --dry-run（预演清理）");
                return 2;
            }

            Console.Title = "解除wps关联 (wps-unhijack)";
            while (true)
            {
                try { Console.Clear(); } catch { }
                Console.WriteLine("====================================================");
                Console.WriteLine("  解除wps关联 (WPS Unhijack) - 单文件便携版");
                Console.WriteLine("====================================================");
                Console.WriteLine("  1. 只读体检（推荐先跑：不改任何东西，不用管理员）");
                Console.WriteLine("  2. 预览清理计划（DryRun，绝不写注册表/系统）");
                Console.WriteLine("  3. 执行清理（当前用户权限 + 修坏掉的 Office 关联）");
                Console.WriteLine("  4. 提权清理（弹 UAC，连 HKLM 挂钩/计划任务一起清）");
                Console.WriteLine("  0. 退出");
                Console.WriteLine("====================================================");
                Console.Write("请输入序号后按回车：");

                string input = Console.ReadLine();
                if (input == null) return 0;
                input = input.Trim();

                if (input == "0") return 0;

                Console.WriteLine();
                switch (input)
                {
                    case "1":
                        RunScript("Check-WpsHijack.ps1", "");
                        break;
                    case "2":
                        RunScript("Repair-WpsHijack.ps1", "-DryRun");
                        break;
                    case "3":
                        Console.WriteLine("提醒：如果脚本要修 Office 默认打开方式，弹出“设置”时请不要动鼠标键盘。");
                        RunScript("Repair-WpsHijack.ps1", "-RestartExplorer");
                        break;
                    case "4":
                        Console.WriteLine("请在 Windows 弹出的 UAC 窗口里点“是”。");
                        Console.WriteLine("授权后会新开一个管理员窗口干活，结果留在那个窗口里给你看。");
                        Console.WriteLine("提醒：若弹出“设置”修 Office 关联时，请不要动鼠标键盘。");
                        RunScript("Repair-WpsHijack.ps1", "-Elevate -RestartExplorer");
                        break;
                    default:
                        Console.WriteLine("没认出来这个选项，输 1~4 或 0 就行。");
                        break;
                }

                Console.WriteLine();
                Console.WriteLine("----------------------------------------------------");
                Console.Write("按回车键返回菜单……");
                Console.ReadLine();
            }
        }

        private static string ExtractEmbeddedFiles()
        {
            string dir = Path.Combine(Path.GetTempPath(), "wps-unhijack-1.0.1-portable");
            Directory.CreateDirectory(Path.Combine(dir, "src"));

            string[] names = new string[]
            {
                "Check-WpsHijack.ps1",
                "Repair-WpsHijack.ps1",
                "WpsUnhijack.Core.psm1",
                "WpsUnhijack.OfficeUIA.psm1"
            };

            Assembly asm = Assembly.GetExecutingAssembly();
            foreach (string name in names)
            {
                string subPath = name.EndsWith(".psm1", StringComparison.OrdinalIgnoreCase)
                    ? Path.Combine("src", name)
                    : name;
                string target = Path.Combine(dir, subPath);

                using (Stream s = asm.GetManifestResourceStream(name))
                {
                    if (s == null)
                        throw new FileNotFoundException("内嵌资源缺失：" + name);
                    using (FileStream fs = new FileStream(target, FileMode.Create, FileAccess.Write))
                    {
                        s.CopyTo(fs);
                    }
                }
            }
            return dir;
        }

        private static int RunScript(string scriptName, string extraArgs)
        {
            string ps1 = Path.Combine(_extractDir, scriptName);
            var psi = new System.Diagnostics.ProcessStartInfo
            {
                FileName = "powershell.exe",
                Arguments = "-NoProfile -ExecutionPolicy Bypass -File \"" + ps1 + "\" " + extraArgs,
                UseShellExecute = false
            };
            using (var p = System.Diagnostics.Process.Start(psi))
            {
                if (p == null) return 1;
                p.WaitForExit();
                return p.ExitCode;
            }
        }

        private static void PauseIfInteractive()
        {
            Console.Write("按回车键退出……");
            Console.ReadLine();
        }
    }
}
