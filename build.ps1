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
