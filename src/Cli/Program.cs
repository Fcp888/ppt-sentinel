using System;

namespace Sentinel {
    internal static class Program {
        public static int Main(string[] args) {
            if(!Lang.Resolve(ref args)) {
                Console.Error.WriteLine("--lang zh|en|auto");
                return 2;
            }
            return CliRunner.Run(args);
        }
    }
    internal static class Runner {
        public static bool Available {get{return false;}}
        public static string Limits(Deck d) {
            return Lang.T("静音彩排需在 Windows 上使用桌面版 PowerPoint 或 WPS。","Live muted rehearsal requires desktop PowerPoint or WPS on Windows.");
        }
    }
}
