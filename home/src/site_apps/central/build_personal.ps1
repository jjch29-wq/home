$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '../../../..')).Path
Push-Location $repo
try {
    $site = 'home/src/site_apps/central'
    $output = '.personal-build'
    New-Item -ItemType Directory -Force -Path "$output/work", "$output/spec" | Out-Null
    $buildArgs = @('--noconfirm', '--onedir', '--windowed', '--name', 'CentralPersonal',
        '--paths', 'home/src', '--distpath', "$output/dist",
        '--workpath', "$output/work", '--specpath', "$output/spec")
    # These large scientific/AI stacks are optional imports of pandas/scipy
    # hooks.  The Central application does not import or use them.  Excluding
    # them keeps the deployable bundle small and avoids irrelevant CUDA/DLL
    # warnings without changing any business feature.
    foreach ($module in @('torch', 'torchvision', 'functorch', 'scipy', 'pyarrow', 'matplotlib', 'sympy')) {
        $buildArgs += @('--exclude-module', $module)
    }
    $assets = git -c core.quotepath=false ls-files -- "$site/resources" "$site/src/templates" "$site/src/codebook_db.json"
    if ($LASTEXITCODE -ne 0 -or -not $assets) { throw 'Unable to list Central build assets.' }
    foreach ($asset in $assets) {
        $relative = $asset.Substring($site.Length + 1)
        $destination = Split-Path -Parent "site_apps/central/$relative"
        $buildArgs += @('--add-data', ((Join-Path $repo $asset) + ':' + $destination))
    }
    & .venv/Scripts/python.exe -m PyInstaller @buildArgs (Join-Path $PSScriptRoot 'personal_launcher.py')
    if ($LASTEXITCODE -ne 0) { throw "Central build failed: $LASTEXITCODE" }
} finally {
    Pop-Location
}
