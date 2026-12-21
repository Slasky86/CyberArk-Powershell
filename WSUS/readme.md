# WSUS updates on CyberArk on-prem vaults

These scripts are the ones supplied by CyberArk, with slight modifications. Due to these modifications the signature will be invalid and it will fail a signature check. 
The scripts that are not of CyberArk origin are simple scripts for starting the scripts in order and to check if the services are running properly after a reboot.
The scripts sends email notifications as well as write to the Windows Event Viewer.

## Prerequisites

For the Windows Event Viewer logging to work, you need to create a new log source. This is done by typing this in an administrative powershell window on each vault the scripts run on:

    New-EventLog -LogName Application -Source "VaultWUUpdate"


## What does the scripts do?

The first script that should be run is the "ConfigureWSUS.ps1" script. This defines in registry which WSUS server the vault is to connect to. A couple of things to consider here:

1. If the WSUS requires https, the vault needs the Root CA certificate of the WSUS server to be able to trust it. 
2. If the Vault uses a FQDN to connect to the WSUS, add that entry to the hosts file (as per CyberArk recommendations). 
3. If you type the WSUS servername wrong, simply run the script again, with the correct name.

The syntax is:

    .\ConfigureWSUS.ps1 "http://CompanyWSUS:8530"

The scripts in general does the following when run in the correct order:

1. Starts the services needed to be able to run Windows Updates
2. Download the updates from the defined WSUS server
3. Installs the downloaded updates and logs how many are successful and how many failed
4. Sends an email of the statistics and writes to the Event Viewer
5. Checks if the server has a pending reboot
6. Stops the services and removes any temporary firewall rules put in to allow access to SMTP server or WSUS server
7. Reboots the server if automatic reboot is selected. Otherwise it will just print to console and event viewer that the server needs a reboot
8. Checks the CyberArk services for "Running" status after reboot, and sends a mail if something is wrong.

The StartWUUpdate.ps1 script navigates to the $PSSriptRoot path. This means running these scripts as a scheduled task or directly in Powershell will run from that directory. If you run the script from Powershell ISE or another IDE the parameter $PSScriptRoot might not be parsed correctly.

## How to set up these scripts

You can do this in one of two ways:

1. Running the scripts manually at will and when needed
2. Set up a scheduled task for running the scripts at given intervals.

If you run the scripts with scheduled tasks, I recommend setting up two tasks. One that runs the StartWUUpdate.ps1 script and one that runs the ServiceCheckOnReboot.ps1 script.

The task running the update scripts should be set to match the organizations update strategy. My recommendation in DR or Cluster Vault setups is to do a asynchrounus update of the vaults. This is to prevent updating two nodes at the same time, in case the Windows updates break anything. If they do, you will have a node to fail over to. If you got a Cluster Vault environment with a DR site, I recommend updating one node in each site, and do the other node the following week.

The ServiceCheckOnReboot.ps1 script should be set up to run at each startup of the machine, and whether or not a user has logged on.


## Setting up the scheduled task for StartWUUpdate.ps1

The task has to run as **SYSTEM** with highest privileges. The scripts change service start types, registry hardening keys and Windows Firewall rules, and they use the Windows Update COM API. A standard user context will not work.

### Before you start

1. Copy the WSUS folder to a local path on the Vault, for example `C:\Scripts\WSUS`, and create a `Logs` subfolder.
2. Lock down the NTFS permissions on that folder so only `SYSTEM` and `Administrators` can write to it. The task runs whatever is in the folder as SYSTEM, so write access to it is effectively SYSTEM access on the Vault.
3. Complete the prerequisites above: create the `VaultWUUpdate` event source and run `ConfigureWSUS.ps1`.
4. Run `StartWUUpdate.ps1` once by hand from an elevated PowerShell window with the same parameters the task will use. Leave out `-automaticReboot` unless you are in a maintenance window.

The scripts are modified versions of CyberArk's signed scripts, so their signatures are no longer valid. The task therefore starts PowerShell with `-ExecutionPolicy Bypass`, which only affects that one process. If your policy requires signed scripts, re-sign them with your own code-signing certificate and drop the bypass.

### Task arguments

Use `-Command` rather than `-File`. That way PowerShell parses the recipient list and the `-automaticReboot` switch exactly as it would in a console. Output is redirected to a log file, because a scheduled task has no console to write to.

Program/script:

    C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe

Add arguments (one line):

    -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command "& 'C:\Scripts\WSUS\StartWUUpdate.ps1' -Recipient 'vault-admins@company.com','secops@company.com' -SendFrom 'VaultUpdateNotifications@company.com' -SMTPServer '10.0.0.25' -SMTPPort 25 -automaticReboot *> 'C:\Scripts\WSUS\Logs\StartWUUpdate.log'"

Start in:

    C:\Scripts\WSUS

Give the SMTP server as an IP address. The temporary firewall rule (`netsh ... remoteip=`) only accepts IP addresses, not DNS names. Leave out `-automaticReboot` if someone will reboot the Vault manually.

### Option A: Task Scheduler GUI

Open Task Scheduler and choose **Create Task** (not *Create Basic Task*).

- **General**
  - Name: `CyberArk Vault - Windows Update`
  - *Change User or Group…* → `SYSTEM`
  - Tick *Run with highest privileges*
  - *Configure for*: the Vault's Windows Server version
- **Triggers**: *New…* → *Monthly* → *On:* choose a weekday occurrence that fits your patch window, for example the third Saturday at 02:00. Give each Vault node a different day (see the recommendation above on staggering cluster and DR nodes).
- **Actions**: *New…* → *Start a program*, filled in with the program, arguments and *Start in* values above.
- **Conditions**: untick *Start the task only if the computer is on AC power*.
- **Settings**
  - Tick *Allow task to be run on demand*
  - Leave *Run task as soon as possible after a scheduled start is missed* **unticked**. Otherwise a missed window could patch, and possibly reboot, the Vault at an unplanned time.
  - *Stop the task if it runs longer than*: raise it to something like 8 hours. If the task is killed part-way, `ClosingServices.ps1` never runs, which leaves the Windows Update services enabled and the temporary firewall rules in place.
  - *If the task is already running*: *Do not start a new instance*

### Option B: PowerShell

Run this from an elevated PowerShell window on the Vault. `New-ScheduledTaskTrigger` has no monthly option, so the example uses a weekly trigger. To use a monthly schedule such as "third Saturday", change the trigger in the GUI afterwards.

```powershell
$scriptDir = 'C:\Scripts\WSUS'
New-Item -ItemType Directory -Path "$scriptDir\Logs" -Force | Out-Null

$arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -Command ""& '$scriptDir\StartWUUpdate.ps1' " +
             "-Recipient 'vault-admins@company.com','secops@company.com' " +
             "-SendFrom 'VaultUpdateNotifications@company.com' " +
             "-SMTPServer '10.0.0.25' -SMTPPort 25 -automaticReboot " +
             "*> '$scriptDir\Logs\StartWUUpdate.log'"""

$action    = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $arguments -WorkingDirectory $scriptDir
$trigger   = New-ScheduledTaskTrigger -Weekly -WeeksInterval 4 -DaysOfWeek Saturday -At 02:00
$principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
$settings  = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Hours 8) -MultipleInstances IgnoreNew `
                                          -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries

Register-ScheduledTask -TaskPath '\CyberArk\' -TaskName 'CyberArk Vault - Windows Update' `
                       -Action $action -Trigger $trigger -Principal $principal -Settings $settings
```

### Companion task: ServiceCheckOnReboot.ps1

Set this one up the same way, with an *At startup* trigger and without `-automaticReboot`:

```powershell
$arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -Command ""& '$scriptDir\ServiceCheckOnReboot.ps1' " +
             "-Recipient 'vault-admins@company.com','secops@company.com' " +
             "-SendFrom 'VaultUpdateNotifications@company.com' -SMTPServer '10.0.0.25' -SMTPPort 25 " +
             "*> '$scriptDir\Logs\ServiceCheckOnReboot.log'"""

$action  = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $arguments -WorkingDirectory $scriptDir
$trigger = New-ScheduledTaskTrigger -AtStartup

Register-ScheduledTask -TaskPath '\CyberArk\' -TaskName 'CyberArk Vault - Service check on reboot' `
                       -Action $action -Trigger $trigger -Principal $principal -Settings $settings
```

### Verifying the task

1. Start it manually with `Start-ScheduledTask -TaskPath '\CyberArk\' -TaskName 'CyberArk Vault - Windows Update'`. Do this in a maintenance window if `-automaticReboot` is set.
2. Check that *Last Run Result* is `0x0` in Task Scheduler.
3. Read `C:\Scripts\WSUS\Logs\StartWUUpdate.log`.
4. In Event Viewer → *Windows Logs* → *Application*, filter on the source `VaultWUUpdate`. Event IDs 4000–4099 cover the download phase. 4099 means the download script completed.
5. Afterwards, confirm that the Windows Update services are disabled again and that the `WSUS Outbound port` and `SMTP-Out` firewall rules are gone.


## Optional parameters

The scripts have a few required parameters, and if they are supplied with the StartWUUpdate.ps1 script it will propagate to the InstallUpdates.ps1 script. The parameters are as follows:

1. Recipient - A list of recipient emails, separated by comma. Ex: "recipient1@company.com","recipient2@company.com"
2. SendFrom - The address that the scripts present themselves as. Ex: "VaultUpdateNotifications@company.com"
3. SMTPServer - The FQDN or IP address of the SMTP server the vault will be using to send the email notifications. Keep in mind that if FQDN is used, the Vault will need to be able to resolve the name
4. AutomaticReboot - A boolean value (default false) whether or not the server should do an automatic reboot after updates have been installed and a reboot is expected

These parameters are also set on the ServiceCheckOnReboot.ps1 script, except the AutomaticReboot one. These parameters can be inserted as a part of the command-line in scheduled tasks.
