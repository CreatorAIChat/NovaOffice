$ErrorActionPreference = 'Stop'
$asm = [Reflection.Assembly]::LoadFrom('E:\NovaOffice\dist\NOVA_OFFICE_Setup.exe')
$t = $asm.GetType('NovaOfficeSetup.Installer')
$m = $t.GetMethod('VerifyPayload', [Reflection.BindingFlags]'Public,Static')
$r = $m.Invoke($null, @('E:\NovaOffice\docs\setup-verify.txt'))
Write-Output $r
