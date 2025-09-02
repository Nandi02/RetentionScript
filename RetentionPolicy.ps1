# Define policy names
$policy1mo = "Custom 1 Month move to Archive"
$policy2mo = "Custom MRM 2 Months Archive"
$policy3mo = "Custom MRM Policy - 3 months Archive"
$policy6mo = "Custom MRM Policy - 6 months move to archive"
$policy1yr = "Custom MRM Policy - 1 year archive"
$policy1yr1day = "Custom MRM Policy - 1 year archive_RDI_1_Day"
$defaultPolicy = "Default MRM Policy"
$EmailFrom = "Nandish.S@Example.com" #change your email here

do {
    $admin = Get-Mailbox -Identity $EmailFrom -ErrorAction Stop
        Write-Host "`n     Welcome Mr.$($admin.DisplayName) `n" -ForegroundColor Cyan
    $user = Read-Host "Please Enter the user's email address (or type 'exit' to quit)"
    if ($user -eq 'exit') { break }

    try {
        $mailbox = Get-Mailbox -Identity $user -ErrorAction Stop
        $stats = Get-MailboxStatistics -Identity $user -ErrorAction Stop
    } catch {
        Write-Output "`nCould not retrieve mailbox info for $user"
        Write-Output "Error: $($_.Exception.Message)`n"
        $continue = Read-Host "Do you want to process another user? (yes/no)"
        if ($continue.ToLower() -notin @('yes', 'y')) { break }
        continue
    }

    $currentPolicy = $mailbox.RetentionPolicy
    $displayPolicy = if ([string]::IsNullOrEmpty($currentPolicy)) { "None" } else { $currentPolicy }

    $quota = $mailbox.ProhibitSendQuota
    $usedSizeString = $stats.TotalItemSize.ToString().Split("(")[0].Trim()

    $usedGB = 0
    if ($usedSizeString -like "*GB*") {
        $usedGB = ($usedSizeString -replace " GB", "") -as [decimal]
    } elseif ($usedSizeString -like "*MB*") {
        $usedMB = ($usedSizeString -replace " MB", "") -as [decimal]
        $usedGB = [math]::Round($usedMB / 1024, 2)
    }

    $quotaGB = 0
    if ($quota) {
        $quotaString = $quota.ToString().Split("(")[0].Trim()
        if ($quotaString -like "*GB*") {
            $quotaGB = ($quotaString -replace " GB", "") -as [decimal]
        } elseif ($quotaString -like "*MB*") {
            $quotaMB = ($quotaString -replace " MB", "") -as [decimal]
            $quotaGB = [math]::Round($quotaMB / 1024, 2)
        }
    }

    $percentUsed = if ($quotaGB -gt 0) { [math]::Round(($usedGB / $quotaGB) * 100, 2) } else { "N/A" }

    Write-Host "`n  User: $user" -ForegroundColor Green
    Write-Host "  Current Retention Policy: $displayPolicy" -ForegroundColor Green
    Write-Host "  Assigned Quota: $quotaGB GB" -ForegroundColor Green
    Write-Host "  Used: $usedGB GB" -ForegroundColor Green
    Write-Host "  Usage: $percentUsed % `n" -ForegroundColor Green

    do {
        Write-Output "Choose a policy to assign to user $user : `n"
        Write-Output "1. $defaultPolicy"
        Write-Output "2. $policy6mo"
        Write-Output "3. $policy1yr"
        Write-Output "4. $policy3mo"
        Write-Output "5. $policy2mo"
        Write-Output "6. $policy1mo"
        Write-Output "7. Skip user"
        Write-Output "8. View policy details "
        Write-Output "9. $policy1yr1day`n"

        $choice = Read-Host "Enter your choice (1-9)"
        $repeatMenu = $false

        switch ($choice) {
            '1' {
                Write-Host "→ Assigning $defaultPolicy to $user" -ForegroundColor Green
                Set-Mailbox -Identity $user -RetentionPolicy $defaultPolicy
                Start-ManagedFolderAssistant -Identity $user
		$exitPolicyMenu = $false
			  do {
        Write-Host "`n What would you like to do next? `n" -ForegroundColor Red
        Write-Output "1. Return to main menu"
        Write-Output "2. Do you want to Rerun Managed FolderAssistant"
        Write-Output "3. Send confirmation email to $user`n"

        $nextAction = Read-Host "Enter your choice (1-3)"
        switch ($nextAction) {
            '1' { $exitPolicyMenu = $true }
            '2' {Start-ManagedFolderAssistant -Identity $user}
            '3' {
                $from = "$($EmailFrom)"
                $subject = "Mailbox Archiving Policy Updated"
                $smtpServer = "smtp.office365.com"
                $smtpPort = 587
                $cred = Get-Credential

                $body = @"
Hi $($mailbox.DisplayName),

You are receiving this email since you are on the list of Outlook mailboxes wherein mailbox usage has already exceeded its quota limit.

$($quotaGB) GB of mailbox size is allocated to your email account. However, upon checking, $($usedGB) GB or almost $($percentUsed) % of your mailbox allocation is already used up.

Apart from cleaning up your mailbox on your end by deleting older unnecessary emails, what we at Messaging can do at the backend is to move your older emails to your Online Archive folder where there is an additional 100 GB of mailbox space allocated.

This is to let you know that to remedy this current issue on your end, we will be changing your Archiving policy wherein yours is currently set to $($displayPolicy), 

We have just set it to $($defaultPolicy) now — this means that your older emails which are 2 years and older will be automatically transferred or moved into your Online Archive folder, which can be found at the lower left-hand corner when you scroll down on your Outlook.

Hope this info helps. Let us know if you would require further assistance or guidance on this.

Regards,  

$($admin.DisplayName)
Messaging Team
"@

                Send-MailMessage -From $from -To $user -Subject $subject -Body $body `
                    -SmtpServer $smtpServer -Port $smtpPort -UseSsl -Credential $cred
                Write-Output "Confirmation email sent to $user."
            }
            default { Write-Output "Invalid choice. Please select between 1-3 . `n" }
        }
    } while (-not $exitPolicyMenu)
}
			
	    '2' {
    Write-Host "→ Assigning $policy6mo to $user" -ForegroundColor Green
    Set-Mailbox -Identity $user -RetentionPolicy $policy6mo
    Start-ManagedFolderAssistant -Identity $user
    $exitPolicyMenu = $false
    do {
         Write-Host "`n What would you like to do next? `n" -ForegroundColor Red
        Write-Output "1. Return to main menu"
        Write-Output "2. Do you want to Rerun Managed FolderAssistant"
        Write-Output "3. Send confirmation email to $user`n"

        $nextAction = Read-Host "Enter your choice (1-3)"
        switch ($nextAction) {
            '1' { $exitPolicyMenu = $true }
            '2' {Start-ManagedFolderAssistant -Identity $user}
            '3' {
                $from = "$($EmailFrom)"
                $subject = "Mailbox Archiving Policy Updated"
                $smtpServer = "smtp.office365.com"
                $smtpPort = 587
                $cred = Get-Credential

                $body = @"
Hi $($mailbox.DisplayName),

You are receiving this email since you are on the list of Outlook mailboxes wherein mailbox usage has already exceeded its quota limit.

$($quotaGB) GB of mailbox size is allocated to your email account. However, upon checking, $($usedGB) GB or almost $($percentUsed) % of your mailbox allocation is already used up.

Apart from cleaning up your mailbox on your end by deleting older unnecessary emails, what we at Messaging can do at the backend is to move your older emails to your Online Archive folder where there is an additional 100 GB of mailbox space allocated.

This is to let you know that to remedy this current issue on your end, we will be changing your Archiving policy wherein yours is currently set to $($displayPolicy),

We have just set it to $($policy6mo) now — this means that your older emails which are 6 months and older will be automatically transferred or moved into your Online Archive folder, which can be found at the lower left-hand corner when you scroll down on your Outlook.

Hope this info helps. Let us know if you would require further assistance or guidance on this.

Regards,   

$($admin.DisplayName)
Messaging Team
"@

                Send-MailMessage -From $from -To $user -Subject $subject -Body $body `
                    -SmtpServer $smtpServer -Port $smtpPort -UseSsl -Credential $cred
                Write-Output "Confirmation email sent to $user."
            }
            default { Write-Output "Invalid choice. Please select between 1-3 ." }
        }
    } while (-not $exitPolicyMenu)
}

            '3' {
                Write-Host "→ Assigning $policy1yr to $user" -ForegroundColor Green
                Set-Mailbox -Identity $user -RetentionPolicy $policy1yr
                Start-ManagedFolderAssistant -Identity $user
		$exitPolicyMenu = $false
			  do {
         Write-Host "`n What would you like to do next? `n" -ForegroundColor Red
        Write-Output "1. Return to main menu"
        Write-Output "2. Do you want to Rerun Managed FolderAssistant"
        Write-Output "3. Send confirmation email to $user`n"

        $nextAction = Read-Host "Enter your choice (1-3)"
        switch ($nextAction) {
            '1' {$exitPolicyMenu = $true }
            '2' {Start-ManagedFolderAssistant -Identity $user}
            '3' {
                $from = "$($EmailFrom)"
                $subject = "Mailbox Archiving Policy Updated"
                $smtpServer = "smtp.office365.com"
                $smtpPort = 587
                $cred = Get-Credential

                $body = @"
Hi $($mailbox.DisplayName),

You are receiving this email since you are on the list of Outlook mailboxes wherein mailbox usage has already exceeded its quota limit.

$($quotaGB) GB of mailbox size is allocated to your email account. However, upon checking, $($usedGB) GB or almost $($percentUsed) % of your mailbox allocation is already used up.

Apart from cleaning up your mailbox on your end by deleting older unnecessary emails, what we at Messaging can do at the backend is to move your older emails to your Online Archive folder where there is an additional 100 GB of mailbox space allocated.

This is to let you know that to remedy this current issue on your end, we will be changing your Archiving policy wherein yours is currently set to $($displayPolicy), 

We have just set it to $($policy1yr) now — this means that your older emails which are 1 year and older will be automatically transferred or moved into your Online Archive folder which can be found at the lower left-hand corner when you scroll down on your Outlook.

Hope this info helps. Let us know if you would require further assistance or guidance on this.

Regards,  

$($admin.DisplayName)
Messaging Team
"@

                Send-MailMessage -From $from -To $user -Subject $subject -Body $body `
                    -SmtpServer $smtpServer -Port $smtpPort -UseSsl -Credential $cred
                Write-Output "Confirmation email sent to $user."
            }
            default { Write-Output "Invalid choice. Please select between 1-3. `n" }
        }
    } while (-not $exitPolicyMenu)
}

            '4' {
                Write-Host "→ Assigning $policy3mo to $user" -ForegroundColor Green
                Set-Mailbox -Identity $user -RetentionPolicy $policy3mo
                Start-ManagedFolderAssistant -Identity $user
            		
			$exitPolicyMenu = $false
			  do {
         Write-Host "`n What would you like to do next? `n" -ForegroundColor Red
        Write-Output "1. Return to main menu"
        Write-Output "2. Do you want to Rerun Managed FolderAssistant"
        Write-Output "3. Send confirmation email to $user `n"

        $nextAction = Read-Host "Enter your choice (1-3)"
        switch ($nextAction) {
            '1' {$exitPolicyMenu = $true }
            '2' {Start-ManagedFolderAssistant -Identity $user}
            '3' {
                $from = "$($EmailFrom)"
                $subject = "Mailbox Archiving Policy Updated"
                $smtpServer = "smtp.office365.com"
                $smtpPort = 587
                $cred = Get-Credential

                $body = @"
Hi $($mailbox.DisplayName),

You are receiving this email since you are on the list of Outlook mailboxes wherein mailbox usage has already exceeded its quota limit.

$($quotaGB) GB of mailbox size is allocated to your email account. However, upon checking, $($usedGB) GB or almost $($percentUsed) % of your mailbox allocation is already used up.

Apart from cleaning up your mailbox on your end by deleting older unnecessary emails, what we at Messaging can do at the backend is to move your older emails to your Online Archive folder where there is an additional 100 GB of mailbox space allocated.

This is to let you know that to remedy this current issue on your end, we will be changing your Archiving policy wherein yours is currently set to $($displayPolicy), 

We have just set it to $($policy3mo) now — this means that your older emails which are 3 months and older will be automatically transferred or moved into your Online Archive folder which can be found at the lower left-hand corner when you scroll down on your Outlook.

Hope this info helps. Let us know if you would require further assistance or guidance on this.

Regards, 

$($admin.DisplayName) 
Messaging Team
"@

                Send-MailMessage -From $from -To $user -Subject $subject -Body $body `
                    -SmtpServer $smtpServer -Port $smtpPort -UseSsl -Credential $cred
                Write-Output "Confirmation email sent to $user."
            }
            default { Write-Output "Invalid choice. Please select between 1-3.`n" }
        }
    } while (-not $exitPolicyMenu)
}
				

            '5' {
                Write-Host "→ Assigning $policy2mo to $user " -ForegroundColor Green
                Set-Mailbox -Identity $user -RetentionPolicy $policy2mo
                Start-ManagedFolderAssistant -Identity $user
            		
			$exitPolicyMenu = $false
			  do {
         Write-Host "`n What would you like to do next? `n" -ForegroundColor Red
        Write-Output "1. Return to main menu"
        Write-Output "2. Do you want to Rerun Managed FolderAssistant"
        Write-Output "3. Send confirmation email to $user `n"

        $nextAction = Read-Host "Enter your choice (1-3)"
        switch ($nextAction) {
            '1' {$exitPolicyMenu = $true }
            '2' {Start-ManagedFolderAssistant -Identity $user}
            '3' {
                $from = "$($EmailFrom)"
                $subject = "Mailbox Archiving Policy Updated"
                $smtpServer = "smtp.office365.com"
                $smtpPort = 587
                $cred = Get-Credential

                $body = @"
Hi $($mailbox.DisplayName),

You are receiving this email since you are on the list of Outlook mailboxes wherein mailbox usage has already exceeded its quota limit.

$($quotaGB) GB of mailbox size is allocated to your email account. However, upon checking, $($usedGB) GB or almost $($percentUsed) % of your mailbox allocation is already used up.

Apart from cleaning up your mailbox on your end by deleting older unnecessary emails, what we at Messaging can do at the backend is to move your older emails to your Online Archive folder where there is an additional 100 GB of mailbox space allocated.

This is to let you know that to remedy this current issue on your end, we will be changing your Archiving policy wherein yours is currently set to $($displayPolicy), 

We have just set it to $($policy2mo) now — this means that your older emails which are 3 months and older will be automatically transferred or moved into your Online Archive folder which can be found at the lower left-hand corner when you scroll down on your Outlook.

Hope this info helps. Let us know if you would require further assistance or guidance on this.

Regards,  

$($admin.DisplayName)
Messaging Team
"@

                Send-MailMessage -From $from -To $user -Subject $subject -Body $body `
                    -SmtpServer $smtpServer -Port $smtpPort -UseSsl -Credential $cred
                Write-Output "Confirmation email sent to $user."
            }
            default { Write-Output "Invalid choice. Please select between 1-3. `n" }
        }
    } while (-not $exitPolicyMenu)
}
	
		
            '6' {
                Write-Host "→ Assigning $policy1mo to $user" -ForegroundColor Green
                Set-Mailbox -Identity $user -RetentionPolicy $policy1mo
                Start-ManagedFolderAssistant -Identity $user
            
			$exitPolicyMenu = $false
			  do {
         Write-Host "`n What would you like to do next? `n" -ForegroundColor Red
        Write-Output "1. Return to main menu"
        Write-Output "2. Do you want to Rerun Managed FolderAssistant"
        Write-Output "3. Send confirmation email to $user`n"

        $nextAction = Read-Host "Enter your choice (1-3)"
        switch ($nextAction) {
            '1' {$exitPolicyMenu = $true }
            '2' {Start-ManagedFolderAssistant -Identity $user}
            '3' {
                $from = "$($EmailFrom)"
                $subject = "Mailbox Archiving Policy Updated"
                $smtpServer = "smtp.office365.com"
                $smtpPort = 587
                $cred = Get-Credential

                $body = @"
Hi $($mailbox.DisplayName),

You are receiving this email since you are on the list of Outlook mailboxes wherein mailbox usage has already exceeded its quota limit.

$($quotaGB) GB of mailbox size is allocated to your email account. However, upon checking, $($usedGB) GB or almost $($percentUsed) % of your mailbox allocation is already used up.

Apart from cleaning up your mailbox on your end by deleting older unnecessary emails, what we at Messaging can do at the backend is to move your older emails to your Online Archive folder where there is an additional 100 GB of mailbox space allocated.

This is to let you know that to remedy this current issue on your end, we will be changing your Archiving policy wherein yours is currently set to $($displayPolicy), 

We have just set it to $($policy1mo) now — this means that your older emails which are 3 months and older will be automatically transferred or moved into your Online Archive folder which can be found at the lower left-hand corner when you scroll down on your Outlook.

Hope this info helps. Let us know if you would require further assistance or guidance on this.

Regards,  

$($admin.DisplayName)
Messaging Team
"@

                Send-MailMessage -From $from -To $user -Subject $subject -Body $body `
                    -SmtpServer $smtpServer -Port $smtpPort -UseSsl -Credential $cred
                Write-Output "Confirmation email sent to $user."
            }
            default { Write-Output "Invalid choice. Please select between 1-3. `n" }
        }
    } while (-not $exitPolicyMenu)
}			

 '9' {
                Write-Host "→ Assigning $policy1yr1day to $user" -ForegroundColor Green
                Set-Mailbox -Identity $user -RetentionPolicy $policy1yr1day
                Start-ManagedFolderAssistant -Identity $user
		$exitPolicyMenu = $false
			  do {
         Write-Host "`n What would you like to do next? `n" -ForegroundColor Red
        Write-Output "1. Return to main menu"
        Write-Output "2. Do you want to Rerun Managed FolderAssistant"
        Write-Output "3. Send confirmation email to $user `n"

        $nextAction = Read-Host "Enter your choice (1-3)"
        switch ($nextAction) {
            '1' {$exitPolicyMenu = $true }
            '2' {Start-ManagedFolderAssistant -Identity $user}
            '3' {
                $from = "$($EmailFrom)"
                $subject = "Mailbox Archiving Policy Updated"
                $smtpServer = "smtp.office365.com"
                $smtpPort = 587
                $cred = Get-Credential

                $body = @"
Hi $($mailbox.DisplayName),

You are receiving this email since you are on the list of Outlook mailboxes wherein mailbox usage has already exceeded its quota limit.

$($quotaGB) GB of mailbox size is allocated to your email account. However, upon checking, $($usedGB) GB or almost $($percentUsed) % of your mailbox allocation is already used up.

Apart from cleaning up your mailbox on your end by deleting older unnecessary emails, what we at Messaging can do at the backend is to move your older emails to your Online Archive folder where there is an additional 100 GB of mailbox space allocated.

This is to let you know that to remedy this current issue on your end, we will be changing your Archiving policy wherein yours is currently set to $($displayPolicy), 

We have just set it to $($policy1yr1day) now — this means that your older emails which are 1 year and older will be automatically transferred or moved into your Online Archive folder which can be found at the lower left-hand corner when you scroll down on your Outlook.

Hope this info helps. Let us know if you would require further assistance or guidance on this.

Regards,  

$($admin.DisplayName)
Messaging Team
"@

                Send-MailMessage -From $from -To $user -Subject $subject -Body $body `
                    -SmtpServer $smtpServer -Port $smtpPort -UseSsl -Credential $cred
                Write-Output "Confirmation email sent to $user."
            }
            default { Write-Output "Invalid choice. Please select between 1-3. `n" }
        }
    } while (-not $exitPolicyMenu)
}
            '7' {
                Write-Host "→ Skipping $user" -ForegroundColor DarkYellow
            }
            '8' {
                    Write-Output "`nAvailable Policies : `n"
                    Write-Output "1. $defaultPolicy"
                    Write-Output "2. $policy6mo"
                    Write-Output "3. $policy1yr"
                    Write-Output "4. $policy3mo"
                    Write-Output "5. $policy2mo"
                    Write-Output "6. $policy1mo "
                    Write-Output "7. $policy1yr1day `n"

                    $policyChoice = Read-Host "Enter the number of the policy to view details (1-7) " 
                    $selectedPolicy = switch ($policyChoice) {
                        '1' { $defaultPolicy }
                        '2' { $policy6mo }
                        '3' { $policy1yr }
                        '4' { $policy3mo }
                        '5' { $policy2mo }
                        '6' { $policy1mo }
                        '7' { $policy1yr1day }
                        default { "" }
                    }

                    if ($selectedPolicy) {
                        Write-Output "`n Fetching details for: $selectedPolicy"
                        try {
                            Get-RetentionPolicy -Identity $selectedPolicy 
                        } catch {
                            Write-Output "Error retrieving policy: $($_.Exception.Message)"
                        }
                    } else {
                        Write-Output "Invalid selection."
                    }

                    # Stay in the policy selection menu
                    $repeatMenu = $true
                }
             }
    } while ($repeatMenu)

    $continue = Read-Host "Do you want to process another user? (yes/no)"
} while ($continue.ToLower() -in @('yes', 'y'))

Write-Host "`nScript execution completed." -ForegroundColor Green
