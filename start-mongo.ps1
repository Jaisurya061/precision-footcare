# start-mongo.ps1 - finds mongod.exe and starts MongoDB with dbpath C:\data\db
# Run in PowerShell as Administrator if you need elevated permissions.

$defaultPaths = @("C:\Program Files\MongoDB\Server\6.0\bin\mongod.exe", "C:\Program Files\MongoDB\Server\5.0\bin\mongod.exe", "C:\Users\Surya\Downloads\mongod.exe", "C:\Users\Surya\Desktop\mongod.exe")
$exe = $null
foreach ($p in $defaultPaths) { if (Test-Path $p) { $exe = $p; break } }
if (-not $exe) {
    $found = Get-ChildItem 'C:\Program Files' -Recurse -Filter mongod.exe -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { $exe = $found.FullName }
}
if (-not $exe) {
    Write-Host "mongod.exe not found. Please install MongoDB Community Server or provide the path to mongod.exe." -ForegroundColor Yellow
    exit 1
}

# ensure db directory exists
$dbpath = 'C:\data\db'
if (-not (Test-Path $dbpath)) { New-Item -ItemType Directory -Path $dbpath -Force | Out-Null }

Write-Host "Starting mongod from: $exe" -ForegroundColor Green
# Start mongod in a new window so logs are visible
Start-Process -FilePath $exe -ArgumentList "--dbpath","$dbpath" -WindowStyle Normal

Write-Host "mongod started (or launched). Use mongosh to connect." -ForegroundColor Green