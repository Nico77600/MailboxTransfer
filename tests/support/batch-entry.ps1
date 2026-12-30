#Requires -Version 7.6
<#
    A stand-in for the command line of a list of mailboxes in the tests of the console: it takes the arguments the console gives to Invoke-MailboxTransfer.ps1, reads the CSV file and runs the real
    batch of the module, whose jobs are the stand-in of batch-child.ps1 (what each one does is said by its address). No sign-in, nothing reaches a network.
    A list whose name starts with "refused" ends before the first mailbox, the way a sign-in that fails does.
#>
$ErrorActionPreference = 'Stop'
$named = @{}
for ($i = 0; $i -lt $args.Count; $i++) {
    $t = [string]$args[$i]
    if ($t -notmatch '^-[A-Za-z]+$') { continue }
    if (($i + 1) -lt $args.Count -and [string]$args[$i + 1] -notmatch '^-[A-Za-z]+$') { $named[$t.Substring(1)] = [string]$args[$i + 1]; $i++ } else { $named[$t.Substring(1)] = $true }
}
if ([string]$named['MailboxCsv'] -and [IO.Path]::GetFileName([string]$named.MailboxCsv) -like 'refused*') { [Console]::Error.WriteLine('AADSTS700027: the certificate is not registered on the application.'); exit 1 }
Import-Module (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'package\MailboxTransfer.psd1')
$option = @{ AppOnly = $true; SignInUser = ''; Pass = @{} }
if ($named['ResumeBatch']) { $batch = Read-MbtBatch -Folder (Find-MbtBatchFolder -WorkFolder $named.WorkFolder -Name $named.ResumeBatch) }
else {
    $read = if ($named.Mode -eq 'Export') { Read-MbtBatchCsv -Path $named.MailboxCsv -DefaultLocation $named.Mailbox -OutputPst ([string]$named['OutputPst']) -StoreBase (Join-Path $named.WorkFolder 'stores') -AppOnly }
    else { Read-MbtImportBatchCsv -Path $named.MailboxCsv -Mode $named.Mode -DefaultLocation $named.Mailbox -DefaultTargetRoot ([string]$named['TargetRoot']) -MergeWellKnown:([bool]$named['MergeWellKnown']) -AppOnly -WorkFolder $named.WorkFolder }
    if ($read.Problems) { throw ($read.Problems -join "`n") }
    $batch = New-MbtBatch -Id $named.BatchName -Csv $named.MailboxCsv -Row $read.Rows -Option $option -Parallel ([int]$named.ParallelMailboxes) -Mode $named.Mode
}
$end = Invoke-MbtBatch -WorkFolder $named.WorkFolder -Batch $batch -EntryScript (Join-Path $PSScriptRoot 'batch-child.ps1') -Option $option -Parallel ([int]$named.ParallelMailboxes) -StopFile $named.StopFile -PollMilliseconds 100 -StartGapMilliseconds 50 -StopGraceSeconds 20 6>$null |
    Where-Object { $_ -isnot [string] }
exit $end.ExitCode
