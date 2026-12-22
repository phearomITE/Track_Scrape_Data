function Confirm-NativeSuccess([string]$Step) {
    if ($LASTEXITCODE -ne 0) {
        throw "$Step failed with exit code $LASTEXITCODE. Review the output above."
    }
}

function Start-WarehousePostgres {
    $containerName = "data-warehouse-postgres"
    $existingName = docker ps -a --filter "name=^/$containerName$" --format "{{.Names}}"
    Confirm-NativeSuccess "Checking the PostgreSQL container"

    if ($existingName -eq $containerName) {
        $isRunning = docker inspect --format "{{.State.Running}}" $containerName
        Confirm-NativeSuccess "Inspecting the PostgreSQL container"

        if ($isRunning -ne "true") {
            Write-Host "Starting existing PostgreSQL container '$containerName'..." -ForegroundColor Cyan
            docker start $containerName | Out-Null
            Confirm-NativeSuccess "Starting the existing PostgreSQL container"
        } else {
            Write-Host "Reusing existing PostgreSQL container '$containerName'." -ForegroundColor Cyan
        }
    } else {
        Write-Host "Creating the PostgreSQL and Adminer containers..." -ForegroundColor Cyan
        docker compose up -d postgres adminer
        Confirm-NativeSuccess "Starting Docker services"
    }

    Write-Host "Waiting for PostgreSQL to become healthy..." -ForegroundColor Cyan
    for ($attempt = 1; $attempt -le 60; $attempt++) {
        $state = docker inspect --format "{{.State.Status}}" $containerName
        Confirm-NativeSuccess "Reading the PostgreSQL container state"
        $health = docker inspect --format "{{if .State.Health}}{{.State.Health.Status}}{{else}}{{.State.Status}}{{end}}" $containerName
        Confirm-NativeSuccess "Reading the PostgreSQL health status"

        if ($state -eq "running" -and ($health -eq "healthy" -or $health -eq "running")) {
            Write-Host "PostgreSQL container is ready." -ForegroundColor Green
            return
        }
        if ($state -eq "exited" -or $state -eq "dead") {
            throw "PostgreSQL container '$containerName' stopped unexpectedly. Run: docker logs $containerName"
        }
        Start-Sleep -Seconds 2
    }

    throw "PostgreSQL did not become healthy within 120 seconds. Run: docker logs $containerName"
}
