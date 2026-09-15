$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$compiler = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$webViewLibrary = Join-Path $projectRoot "vendor\webview2\lib\net462"
$releaseDirectory = Join-Path $projectRoot "release"

if (-not (Test-Path -LiteralPath $compiler)) {
    throw "未找到 .NET Framework C# 编译器：$compiler"
}

Push-Location $projectRoot
try {
    npm run build
    New-Item -ItemType Directory -Force -Path $releaseDirectory | Out-Null
    $compilerArguments = @(
        "/nologo",
        "/target:winexe",
        ("/out:" + (Join-Path $releaseDirectory "MiniDocx-reorder.exe")),
        "/reference:System.Windows.Forms.dll",
        "/reference:System.Drawing.dll",
        ("/reference:" + (Join-Path $webViewLibrary "Microsoft.Web.WebView2.Core.dll")),
        ("/reference:" + (Join-Path $webViewLibrary "Microsoft.Web.WebView2.WinForms.dll")),
        (Join-Path $projectRoot "desktop-netfx\Program.cs"),
        (Join-Path $projectRoot "desktop-netfx\MainForm.cs")
    )
    & $compiler @compilerArguments
    if ($LASTEXITCODE -ne 0) { throw "C# compilation failed with exit code $LASTEXITCODE" }
    Copy-Item -LiteralPath (Join-Path $webViewLibrary "Microsoft.Web.WebView2.Core.dll"), (Join-Path $webViewLibrary "Microsoft.Web.WebView2.WinForms.dll") -Destination $releaseDirectory -Force
}
finally {
    Pop-Location
}
