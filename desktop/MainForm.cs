using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace MiniDocx.Desktop;

internal sealed class MainForm : Form
{
    private const string AppHost = "app.localhost";
    private readonly WebView2 webView = new() { Dock = DockStyle.Fill };

    public MainForm()
    {
        Text = "Mini DOCX Next";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(760, 560);
        Size = new Size(1040, 760);
        Controls.Add(webView);
        Shown += async (_, _) => await LoadFrontendAsync();
    }

    private async Task LoadFrontendAsync()
    {
        var distPath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "dist"));
        var indexPath = Path.Combine(distPath, "index.html");
        if (!File.Exists(indexPath))
        {
            ShowError("未找到前端构建产物。请先在项目根目录运行 npm run build。");
            return;
        }

        try
        {
            await webView.EnsureCoreWebView2Async();
            webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                AppHost,
                distPath,
                CoreWebView2HostResourceAccessKind.DenyCors);
            webView.CoreWebView2.Navigate($"https://{AppHost}/index.html");
        }
        catch (Exception exception)
        {
            ShowError($"无法启动 WebView2：{exception.Message}");
        }
    }

    private void ShowError(string message)
    {
        webView.Visible = false;
        Controls.Add(new Label
        {
            Dock = DockStyle.Fill,
            Text = message,
            TextAlign = ContentAlignment.MiddleCenter,
            Font = new Font(Font.FontFamily, 12),
        });
    }
}
