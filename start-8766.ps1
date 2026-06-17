$ErrorActionPreference = "Stop"
$env:PORT = "8766"
Set-Location $PSScriptRoot
node server.js
