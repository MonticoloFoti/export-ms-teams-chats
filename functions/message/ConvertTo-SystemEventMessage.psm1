[cmdletbinding()]
Param([bool]$verbose)
$VerbosePreference = if ($verbose) { 'Continue' } else { 'SilentlyContinue' }

# Calls and recordings have separate ISO 8601 durations. Display whole seconds.
function ConvertTo-CleanDuration ($iso) {
    if ([string]::IsNullOrWhiteSpace($iso)) { return }
    try {
        $duration = [System.Xml.XmlConvert]::ToTimeSpan([string]$iso)
    }
    catch {
        return
    }

    if ($duration.Ticks -lt 0) { return }
    if ($duration.Ticks -eq 0) { return '0 s' }
    if ($duration.TotalSeconds -lt 1) { return 'less than 1 s' }

    $hours = 24 * $duration.Days + $duration.Hours
    $parts = @(
        if ($hours -gt 0) { "$hours h" }
        if ($duration.Minutes -gt 0) { "$($duration.Minutes) min" }
        if ($duration.Seconds -gt 0) { "$($duration.Seconds) s" }
    )
    $parts -join ' '
}

# Keep anonymous events readable if Graph omits a name or the lookup fails.
function Get-EventDisplayName ($identity, $clientId, $tenantId) {
    if ($null -eq $identity) { return }
    $name = $identity.user.displayName
    if ([string]::IsNullOrWhiteSpace($name)) {
        if ($identity.user.id -and $clientId -and $tenantId) {
            $name = Get-DisplayName $identity.user.id $clientId $tenantId
        }
        else {
            $name = $identity.application.displayName
        }
    }
    if ([string]::IsNullOrWhiteSpace($name) -or $name -match '^Unknown( \(.*\))?$') { return }
    [System.Net.WebUtility]::HtmlEncode($name.Trim())
}

function ConvertTo-SystemEventMessage ($eventDetail, $clientId, $tenantId) {
    # https://learn.microsoft.com/en-us/graph/system-messages#supported-system-message-events
    switch ($eventDetail."@odata.type") {
        "#microsoft.graph.callEndedEventMessageDetail" {
            $duration = ConvertTo-CleanDuration $eventDetail.callDuration
            if ($duration) { "Call ended after $duration." }
            else { "Call ended (duration unavailable)." }
            Break
        }
        "#microsoft.graph.callStartedEventMessageDetail" {
            "$(Get-Initiator $eventDetail.initiator $clientId $tenantId) started a call."
            Break
        }
        "#microsoft.graph.callRecordingEventMessageDetail" {
            switch ([string]$eventDetail.callRecordingStatus) {
                "initial" {
                    $actor = Get-EventDisplayName $eventDetail.initiator $clientId $tenantId
                    if ($actor) { "$actor started recording the call." }
                    else { "Call recording started." }
                }
                "success" {
                    $duration = ConvertTo-CleanDuration $eventDetail.callRecordingDuration
                    if ($duration) { "Call recording completed ($duration)." }
                    else { "Call recording completed." }
                }
                "failure" { "Call recording failed." }
                "chunkFinished" { "A segment of the call recording was completed." }
                Default { "Call recording status unavailable." }
            }
            Break
        }
        "#microsoft.graph.callTranscriptEventMessageDetail" {
            # Graph identifies the organizer, not the person who started transcription.
            $organizer = Get-EventDisplayName $eventDetail.meetingOrganizer $clientId $tenantId
            if ($organizer) { "The transcript for the meeting organized by $organizer is available." }
            else { "The call transcript is available." }
            Break
        }
        "#microsoft.graph.meetingPolicyUpdatedEventMessageDetail" {
            $actor = Get-EventDisplayName $eventDetail.initiator $clientId $tenantId
            $enabled = $false
            if ([bool]::TryParse([string]$eventDetail.meetingChatEnabled, [ref]$enabled)) {
                $action = if ($enabled) { 'enabled' } else { 'disabled' }
                if ($actor) { "$actor $action the meeting chat." }
                else { "The meeting chat was $action." }
            }
            else {
                if ($actor) { "$actor updated the meeting chat settings." }
                else { "The meeting chat settings were updated." }
            }
            Break
        }
        "#microsoft.graph.teamJoiningEnabledEventMessageDetail" {
            $actor = Get-EventDisplayName $eventDetail.initiator $clientId $tenantId
            if ($actor) { "$actor enabled the option to join the team." }
            else { "The option to join the team was enabled." }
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

Export-ModuleMember -Function ConvertTo-SystemEventMessage
