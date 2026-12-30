[cmdletbinding()]
Param([bool]$verbose)
$VerbosePreference = if ($verbose) { 'Continue' } else { 'SilentlyContinue' }

function ConvertTo-SystemEventMessage ($eventDetail, $clientId, $tenantId) {
    # https://learn.microsoft.com/en-us/graph/system-messages#supported-system-message-events
    switch ($eventDetail."@odata.type") {
        "#microsoft.graph.callEndedEventMessageDetail" {
            # Graph returns an ISO 8601 duration, e.g. PT23M19S.
            try {
                $duration = [System.Xml.XmlConvert]::ToTimeSpan([string]$eventDetail.callDuration)
            }
            catch {
                $duration = $null
            }

            if ($null -eq $duration -or $duration.Ticks -lt 0) {
                "Call ended (duration unavailable)."
            }
            elseif ($duration.Ticks -gt 0 -and $duration.TotalSeconds -lt 1) {
                "Call ended after less than 1 s."
            }
            else {
                $hours = 24 * $duration.Days + $duration.Hours
                $parts = @(
                    if ($hours -gt 0) { "$hours h" }
                    if ($duration.Minutes -gt 0) { "$($duration.Minutes) min" }
                    if ($duration.Seconds -gt 0 -or $duration.Ticks -eq 0) { "$($duration.Seconds) s" }
                )
                "Call ended after $($parts -join ' ')."
            }
            Break
        }
        "#microsoft.graph.callStartedEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) started a call."
            Break
        }
        "#microsoft.graph.chatRenamedEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) changed the chat name to $($eventDetail.chatDisplayName)."
            Break
        }
        "#microsoft.graph.membersAddedEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) added $(($eventDetail.members | ForEach-Object { Get-DisplayName $_.id $clientId $tenantId }) -join ", ")."

            Break
        }
        "#microsoft.graph.membersDeletedEventMessageDetail" {
            if (
                ($eventDetail.members.count -eq 1) -and
                ($null -ne $eventDetail.initiator.user) -and
                ($eventDetail.initiator.user.id -eq $eventDetail.members[0].id)
            ) {
                "$(Get-DisplayName $eventDetail.members[0].id $clientId $tenantId) left."
            }
            else {
                "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) removed $(($eventDetail.members | ForEach-Object { Get-DisplayName $_.id $clientId $tenantId }) -join ", ")."
            }
            
            Break
        }
        "#microsoft.graph.messagePinnedEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) pinned a message."
            Break
        }
        "#microsoft.graph.messageUnpinnedEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) unpinned a message."
        }
        "#microsoft.graph.teamsAppInstalledEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) added $($eventDetail.teamsAppDisplayName) here."
        }
        "#microsoft.graph.teamsAppRemovedEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) removed $($eventDetail.teamsAppDisplayName)."
        }
		"#microsoft.graph.membersJoinedEventMessageDetail" {
            "$(($eventDetail.members | ForEach-Object { if ($_.displayName) { $_.displayName } else { Get-DisplayName $_.id $clientId $tenantId } }) -join ", ") joined the chat."
            Break
        }
        "#microsoft.graph.membersLeftEventMessageDetail" {
            "$(($eventDetail.members | ForEach-Object { if ($_.displayName) { $_.displayName } else { Get-DisplayName $_.id $clientId $tenantId } }) -join ", ") left the chat."
            Break
        }
        Default {
            Write-Warning "Unhandled system event type: $($eventDetail."@odata.type")"
            "Unhandled system event type $($eventDetail."@odata.type"): $($eventDetail | ConvertTo-Json -Depth 5)"
        }
    }
}
