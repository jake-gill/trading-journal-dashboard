param(
  [string]$BaseUrl = "http://127.0.0.1:8765"
)

$ErrorActionPreference = "Stop"
$createdTradeId = $null

function Invoke-JournalJson {
  param(
    [ValidateSet("GET", "POST", "PUT", "DELETE")]
    [string]$Method,
    [string]$Path,
    [object]$Body = $null
  )

  $uri = "$BaseUrl$Path"
  if ($null -eq $Body) {
    return Invoke-RestMethod -Method $Method -Uri $uri -TimeoutSec 10
  }
  $json = $Body | ConvertTo-Json -Depth 20
  return Invoke-RestMethod -Method $Method -Uri $uri -ContentType "application/json" -Body $json -TimeoutSec 10
}

try {
  $health = Invoke-JournalJson GET "/api/health"
  if (-not $health.ok) { throw "Health check failed." }

  $state = Invoke-JournalJson GET "/api/state?ts=$(Get-Random)"
  if (-not $state.today) { throw "State did not include today." }
  if (-not $state.sprintSettings) { throw "State did not include sprint settings." }
  if (-not $state.tagSettings) { throw "State did not include tag settings." }

  $sprintWrite = Invoke-JournalJson PUT "/api/sprint-settings" $state.sprintSettings
  if (-not $sprintWrite.ok) { throw "Sprint settings write failed." }

  $tagWrite = Invoke-JournalJson PUT "/api/tag-settings" $state.tagSettings
  if (-not $tagWrite.ok) { throw "Tag settings write failed." }

  $daily = Invoke-JournalJson GET "/api/daily-log?date=$($state.today)&ts=$(Get-Random)"
  if (-not $daily.ok) { throw "Daily log read failed." }

  $periodReview = Invoke-JournalJson POST "/api/reviews/period" @{ period = "twoWeek" }
  if (-not $periodReview.ok -or -not $periodReview.localReview) { throw "Period review failed." }

  $mentorPacket = Invoke-WebRequest -Uri "$BaseUrl/api/export/mentor-packet.md?period=twoWeek" -UseBasicParsing -TimeoutSec 10
  if ($mentorPacket.StatusCode -ne 200 -or $mentorPacket.Content -notmatch "Mentor Packet") { throw "Mentor packet export failed." }

  $tradePayload = @{
    date = $state.today
    instrument = "MNQ"
    contracts = 1
    accountsTaken = 1
    direction = "Long"
    entry = 100
    stop = 95
    target = 110
    exit = 110
    rules = "Yes"
    emotion = "Neutral"
    setup = "API smoke test"
    mistakeTags = @("API Smoke")
    notes = "Temporary API smoke test trade. Safe to delete."
    structureTemplate = "Smoke test"
    confluences = @{
      "HTF Bias" = $true
      "AMD" = $true
      "DOL" = $true
      "LQ Swept" = $false
      "FVG Manip" = $false
      "Ext SMT" = $false
      "Int SMT" = $false
      "Valid FVG" = $true
      "LTF FVG" = $false
      "iFVG" = $false
    }
  }

  $created = Invoke-JournalJson POST "/api/trades" $tradePayload
  if (-not $created.ok -or -not $created.trade.id) { throw "Trade create failed." }
  $createdTradeId = $created.trade.id

  $tradePayload.notes = "Temporary API smoke test trade updated. Safe to delete."
  $updated = Invoke-JournalJson PUT "/api/trades/$createdTradeId" $tradePayload
  if (-not $updated.ok -or $updated.trade.id -ne $createdTradeId) { throw "Trade update failed." }

  $deleted = Invoke-JournalJson DELETE "/api/trades/$createdTradeId"
  if (-not $deleted.ok) { throw "Trade delete failed." }
  $createdTradeId = $null

  Write-Output "OK dashboard smoke test passed: health, state, sprint settings, tag settings, daily log read, period review, mentor packet export, trade create/update/delete."
}
finally {
  if ($createdTradeId) {
    try {
      Invoke-JournalJson DELETE "/api/trades/$createdTradeId" | Out-Null
      Write-Output "Cleaned up temporary trade $createdTradeId."
    } catch {
      Write-Warning "Temporary trade cleanup failed: $createdTradeId"
    }
  }
}
