param(
 [Parameter(Mandatory)][string]$DocumentSDK,
 [Parameter(Mandatory)][string]$TemplateFolder,
 [Parameter(Mandatory)][int]$InitialRN
)
$ErrorActionPreference = "Stop"
python engine/bundle.py $DocumentSDK $TemplateFolder $InitialRN
if ($LASTEXITCODE) { throw "Document assets failed" }
go run github.com/akavel/rsrc@v0.10.2 -arch amd64 -ico engine/flow.ico -o flow_windows_amd64.syso
if ($LASTEXITCODE) { throw "Icon build failed" }
# Windows production build, run from the repository root
$ErrorActionPreference = 'Stop'
Push-Location frontend
try {
    npm.cmd ci --no-audit --no-fund
    if ($LASTEXITCODE) { throw 'npm ci failed' }
    npm.cmd run build
    if ($LASTEXITCODE) { throw 'frontend build failed' }
} finally {
    Pop-Location
}
go test ./...
if ($LASTEXITCODE) { throw 'unit tests failed' }
go build -tags 'desktop,production' -trimpath -ldflags '-s -w -H windowsgui' -o build/bin/FlowShip.exe .
if ($LASTEXITCODE) { throw 'desktop build failed' }
