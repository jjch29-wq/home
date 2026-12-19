$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '../../../..')).Path
Push-Location $repo
try {
    $site = 'home/src/site_apps/central'
    $output = '.operational-build'
    New-Item -ItemType Directory -Force -Path "$output/work", "$output/spec" | Out-Null
    $buildArgs = @('--noconfirm', '--onedir', '--windowed', '--name', 'CentralOperational',
        '--paths', 'home/src', '--distpath', "$output/dist",
        '--workpath', "$output/work", '--specpath', "$output/spec")
    foreach ($module in @('torch', 'torchvision', 'functorch', 'scipy', 'pyarrow', 'matplotlib', 'sympy')) {
        $buildArgs += @('--exclude-module', $module)
    }
    $assets = git -c core.quotepath=false ls-files -- "$site/resources" "$site/src/templates" "$site/src/codebook_db.json" "$site/src/sync_config.json"
    if ($LASTEXITCODE -ne 0 -or -not $assets) { throw 'Unable to list Central build assets.' }
    foreach ($asset in $assets) {
        $relative = $asset.Substring($site.Length + 1)
        $destination = Split-Path -Parent "site_apps/central/$relative"
        $buildArgs += @('--add-data', ((Join-Path $repo $asset) + ':' + $destination))
    }
    & .venv/Scripts/python.exe -m PyInstaller @buildArgs (Join-Path $PSScriptRoot 'operational_launcher.py')
    if ($LASTEXITCODE -ne 0) { throw "Central operational build failed: $LASTEXITCODE" }
} finally {
    Pop-Location
}
