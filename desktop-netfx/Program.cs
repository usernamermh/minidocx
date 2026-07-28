using System;
using System.Windows.Forms;

namespace MiniDocx.Desktop
{
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            var documentPath = args.Length >= 2 && string.Equals(args[0], "--open", StringComparison.OrdinalIgnoreCase) ? args[1] : null;
            Application.Run(new MainForm(documentPath));
        }
    }
}
