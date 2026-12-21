## Script that starts and runs Windows Update automatically

[CmdletBinding()]
param (
	[Parameter()]
	[string[]]$Recipient = "", # List of recipients to send the email to. 
	[Parameter()]
	$SendFrom = "", # The sender email address
	[Parameter()]
	$SMTPServer = "", # The SMTP server to send the email through
	[Parameter()]
	[ValidateRange(1,65535)][int]$SMTPPort = 25, # The SMTP port to send the email through
	[Parameter()]
	[switch]$automaticReboot # Specify if the vaults should do an automatic reboot after the updates are installed (true) or not (false)
)


# Moves current working directory to where the scriptfiles are
Set-Location $PSScriptRoot


# Opens the necessary services for Windows update to run
.\OpeningServices.ps1

# Starts the download from the WSUS server with the defined recipients, sender and SMTP server
.\DownloadUpdatesFromWSUS.ps1 -Recipient $Recipient -SendFrom $SendFrom -SMTPServer $SMTPServer -SMTPPort $SMTPPort

# Starts the installation of the updates and retrieves the RebootRequired status
$NeedsReboot = .\InstallUpdates.ps1 -Recipient $Recipient -SendFrom $SendFrom -SMTPServer $SMTPServer -SMTPPort $SMTPPort

# Closes the services necessary to run Windows Update
.\ClosingServices.ps1

# Restarts the server if the $NeedsReboot variable is $true 
if ($NeedsReboot -eq $true -and $automaticReboot) {

    Restart-Computer -Force

}

elseif ($NeedsReboot -eq $true -and $automaticReboot -eq $false) {

	Write-Warning -Message "A reboot is required for the updates to finish"

}

else {

	Write-Output "Updates finished installing, no reboot is required"

}