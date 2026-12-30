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

# Event text goes directly into an HTML template. Guard against both markup and
# placeholders that the exporter replaces after inserting the message.
function ConvertTo-EventText ([string]$text) {
    if ([string]::IsNullOrWhiteSpace($text)) { return }
    [System.Net.WebUtility]::HtmlEncode($text.Trim()).Replace('###', '&#35;&#35;&#35;')
}

# Accept an identitySet (initiator/organizer) or a single teamworkUserIdentity.
function Get-EventDisplayName ($identity, $clientId, $tenantId) {
    if ($null -eq $identity) { return }
    if ($identity.user) {
        $identity = $identity.user
    }
    elseif ($identity.application) {
        return ConvertTo-EventText $identity.application.displayName
    }

    $name = [string]$identity.displayName
    if ([string]::IsNullOrWhiteSpace($name) -and $identity.id -and $clientId -and $tenantId) {
        # Use the exporter's cached lookup only if a name is missing.
        try { $name = Get-DisplayName $identity.id $clientId $tenantId }
        catch { Write-Verbose 'Could not resolve a Teams event participant.' }
    }
    if ($name -match '^Unknown( \(.*\))?$') { return }
    ConvertTo-EventText $name
}

function Get-EventMemberList ($members, $clientId, $tenantId) {
    $missing = 0
    $names = @(
        foreach ($member in $members) {
            $name = Get-EventDisplayName $member $clientId $tenantId
            if ($name) { $name } else { $missing++ }
        }
    )
    if ($names.Count -eq 0) {
        if ($missing -gt 1) { return "$missing members" }
        return
    }
    if ($missing -eq 1) { $names += 'one other member' }
    if ($missing -gt 1) { $names += "$missing other members" }
    if ($names.Count -eq 1) { return $names[0] }
    $first = $names[0..($names.Count - 2)] -join ', '
    "$first and $($names[-1])"
}

# Keep the raw payload out of HTML. Report each unknown type once per module load.
$script:warnedEventTypes = @{}

function ConvertTo-SystemEventMessage ($eventDetail, $clientId, $tenantId) {
    # https://learn.microsoft.com/en-us/graph/system-messages#supported-system-message-events
    $type = ([string]$eventDetail.'@odata.type').Trim()
    if ($type -like 'microsoft.graph.*') { $type = "#$type" }

    # Events with an initiator use active or passive wording depending on whether
    # their name can be resolved. Other events return their text directly.
    $suffix = ''
    switch ($type) {
        '#microsoft.graph.callEndedEventMessageDetail' {
            $duration = ConvertTo-CleanDuration $eventDetail.callDuration
            if ($duration) { return "Call ended after $duration." }
            return 'Call ended (duration unavailable).'
        }
        '#microsoft.graph.callStartedEventMessageDetail' {
            $active = 'started a call'
            $passive = 'A call started'
        }
        '#microsoft.graph.callRecordingEventMessageDetail' {
            switch ([string]$eventDetail.callRecordingStatus) {
                'initial' {
                    $active = 'started recording the call'
                    $passive = 'Call recording started'
                }
                'success' {
                    $duration = ConvertTo-CleanDuration $eventDetail.callRecordingDuration
                    if ($duration) { return "Call recording completed ($duration)." }
                    return 'Call recording completed.'
                }
                'failure' { return 'Call recording failed.' }
                'chunkFinished' { return 'A segment of the call recording was completed.' }
                Default { return 'Call recording status unavailable.' }
            }
        }
        '#microsoft.graph.callTranscriptEventMessageDetail' {
            $organizer = Get-EventDisplayName $eventDetail.meetingOrganizer $clientId $tenantId
            if ($organizer) { return "The transcript for the meeting organized by $organizer is available." }
            return 'The call transcript is available.'
        }
        '#microsoft.graph.meetingPolicyUpdatedEventMessageDetail' {
            $enabled = $false
            if ([bool]::TryParse([string]$eventDetail.meetingChatEnabled, [ref]$enabled)) {
                $action = if ($enabled) { 'enabled' } else { 'disabled' }
                $active = "$action the meeting chat"
                $passive = "The meeting chat was $action"
            }
            else {
                $active = 'updated the meeting chat settings'
                $passive = 'The meeting chat settings were updated'
            }
        }
        '#microsoft.graph.chatRenamedEventMessageDetail' {
            $active = 'changed the chat name'
            $passive = 'The chat name was changed'
            $name = ConvertTo-EventText $eventDetail.chatDisplayName
            if ($name) { $suffix = " to $name" }
        }
        '#microsoft.graph.chatToChannelMigrationEventMessageDetail' {
            $active = 'migrated the chat to a channel'
            $passive = 'The chat was migrated to a channel'
        }
        '#microsoft.graph.conversationMemberRoleUpdatedEventMessageDetail' {
            $member = Get-EventDisplayName $eventDetail.conversationMemberUser $clientId $tenantId
            $target = if ($member) { "the role of $member" } else { "a member's role" }
            $active = "changed $target"
            $passive = if ($member) { "The role of $member was changed" } else { "A member's role was changed" }
            $roles = @(foreach ($role in $eventDetail.conversationMemberRoles) { ConvertTo-EventText $role })
            if ($roles.Count) { $suffix = ' to ' + ($roles -join ', ') }
        }
        '#microsoft.graph.membersAddedEventMessageDetail' {
            $names = Get-EventMemberList $eventDetail.members $clientId $tenantId
            if (-not $names) { $names = 'a member' }
            $active = "added $names"
            $passive = if ($eventDetail.members.Count -gt 1) { "$names were added" }
                       elseif ($names -eq 'a member') { 'A member was added' }
                       else { "$names was added" }
        }
        '#microsoft.graph.membersDeletedEventMessageDetail' {
            $members = @($eventDetail.members)
            $names = Get-EventMemberList $members $clientId $tenantId
            $actorId = $eventDetail.initiator.user.id
            if ($members.Count -eq 1 -and $actorId -and $members[0].id -eq $actorId) {
                if (-not $names) { $names = Get-EventDisplayName $eventDetail.initiator $clientId $tenantId }
                if ($names) { return "$names left." }
                return 'A member left.'
            }
            if (-not $names) { $names = 'a member' }
            $active = "removed $names"
            $passive = if ($members.Count -gt 1) { "$names were removed" }
                       elseif ($names -eq 'a member') { 'A member was removed' }
                       else { "$names was removed" }
        }
        '#microsoft.graph.membersJoinedEventMessageDetail' {
            $names = Get-EventMemberList $eventDetail.members $clientId $tenantId
            if (-not $names) { $names = 'Someone' }
            return "$names joined the chat."
        }
        '#microsoft.graph.membersLeftEventMessageDetail' {
            $names = Get-EventMemberList $eventDetail.members $clientId $tenantId
            if (-not $names) { $names = 'Someone' }
            return "$names left the chat."
        }
        '#microsoft.graph.messagePinnedEventMessageDetail' {
            $active = 'pinned a message'
            $passive = 'A message was pinned'
        }
        '#microsoft.graph.messageUnpinnedEventMessageDetail' {
            $active = 'unpinned a message'
            $passive = 'A message was unpinned'
        }
        '#microsoft.graph.tabUpdatedEventMessageDetail' {
            $active = 'updated a tab'
            $passive = 'A tab was updated'
        }
        '#microsoft.graph.channelAddedEventMessageDetail' {
            $name = ConvertTo-EventText $eventDetail.channelDisplayName
            $active = if ($name) { "added the channel ""$name""" } else { 'added a channel' }
            $passive = if ($name) { "The channel ""$name"" was added" } else { 'A channel was added' }
        }
        '#microsoft.graph.channelDeletedEventMessageDetail' {
            $name = ConvertTo-EventText $eventDetail.channelDisplayName
            $active = if ($name) { "deleted the channel ""$name""" } else { 'deleted a channel' }
            $passive = if ($name) { "The channel ""$name"" was deleted" } else { 'A channel was deleted' }
        }
        '#microsoft.graph.channelDescriptionUpdatedEventMessageDetail' {
            $active = 'updated the channel description'
            $passive = 'The channel description was updated'
            $description = ConvertTo-EventText $eventDetail.channelDescription
            if ($description) { $suffix = " to ""$description""" }
        }
        '#microsoft.graph.channelRenamedEventMessageDetail' {
            $active = 'renamed the channel'
            $passive = 'The channel was renamed'
            $name = ConvertTo-EventText $eventDetail.channelDisplayName
            if ($name) { $suffix = " to ""$name""" }
        }
        '#microsoft.graph.channelSetAsFavoriteByDefaultEventMessageDetail' {
            $active = 'made this channel a default favorite'
            $passive = 'This channel became a default favorite'
        }
        '#microsoft.graph.channelUnsetAsFavoriteByDefaultEventMessageDetail' {
            $active = 'removed this channel from the default favorites'
            $passive = 'This channel was removed from the default favorites'
        }
        '#microsoft.graph.channelSharingUpdatedEventMessageDetail' {
            $active = 'shared the channel'
            $passive = 'The channel was shared'
        }
        '#microsoft.graph.teamArchivedEventMessageDetail' {
            $active = 'archived the team'
            $passive = 'The team was archived'
        }
        '#microsoft.graph.teamUnarchivedEventMessageDetail' {
            $active = 'unarchived the team'
            $passive = 'The team was unarchived'
        }
        '#microsoft.graph.teamCreatedEventMessageDetail' {
            $name = ConvertTo-EventText $eventDetail.teamDisplayName
            $active = if ($name) { "created the team ""$name""" } else { 'created a team' }
            $passive = if ($name) { "The team ""$name"" was created" } else { 'A team was created' }
        }
        '#microsoft.graph.teamRenamedEventMessageDetail' {
            $active = 'renamed the team'
            $passive = 'The team was renamed'
            $name = ConvertTo-EventText $eventDetail.teamDisplayName
            if ($name) { $suffix = " to ""$name""" }
        }
        '#microsoft.graph.teamDescriptionUpdatedEventMessageDetail' {
            $active = 'updated the team description'
            $passive = 'The team description was updated'
            $description = ConvertTo-EventText $eventDetail.teamDescription
            if ($description) { $suffix = " to ""$description""" }
        }
        '#microsoft.graph.teamJoiningEnabledEventMessageDetail' {
            $active = 'enabled the option to join the team'
            $passive = 'The option to join the team was enabled'
        }
        '#microsoft.graph.teamJoiningDisabledEventMessageDetail' {
            $active = 'disabled the option to join the team'
            $passive = 'The option to join the team was disabled'
        }
        '#microsoft.graph.teamsAppInstalledEventMessageDetail' {
            $app = ConvertTo-EventText $eventDetail.teamsAppDisplayName
            $active = if ($app) { "added $app here" } else { 'installed a Teams app' }
            $passive = if ($app) { "$app was installed" } else { 'A Teams app was installed' }
        }
        '#microsoft.graph.teamsAppRemovedEventMessageDetail' {
            $app = ConvertTo-EventText $eventDetail.teamsAppDisplayName
            $active = if ($app) { "removed $app" } else { 'removed a Teams app' }
            $passive = if ($app) { "$app was removed" } else { 'A Teams app was removed' }
        }
        '#microsoft.graph.teamsAppUpgradedEventMessageDetail' {
            $app = ConvertTo-EventText $eventDetail.teamsAppDisplayName
            $active = if ($app) { "upgraded $app" } else { 'upgraded a Teams app' }
            $passive = if ($app) { "$app was upgraded" } else { 'A Teams app was upgraded' }
        }
        Default {
            if ($type -notmatch '^#microsoft\.graph\.[A-Za-z0-9_]{1,160}$') { $type = '(missing or invalid type)' }
            if (-not $script:warnedEventTypes.ContainsKey($type)) {
                $script:warnedEventTypes[$type] = $true
                Write-Warning "Unhandled system event type: $type"
            }
            return 'Teams reported a system event.'
        }
    }

    $actor = Get-EventDisplayName $eventDetail.initiator $clientId $tenantId
    if ($actor) { return "$actor $active$suffix." }
    "$passive$suffix."
}

Export-ModuleMember -Function ConvertTo-SystemEventMessage
