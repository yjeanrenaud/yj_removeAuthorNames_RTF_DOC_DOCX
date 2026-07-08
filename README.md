# yj_removeAuthorNames_RTF_DOC_DOCX
A Powershell script that removes author names from properties, comments and edits in Word files

This short script removes document author(s) and anonymises author(s) in comments and tracked changes.
Comments and tracked changes are preserved, however, without names.

## Requirements
This is just a PowerShell Script. It runs on PS5 and PS7. You might want to self-sign it so you can load it as a module:
- if you do not want to sign the ps1-file, you may also lower `ExecutionPolicy` in Powershell as admin:
```
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy Unrestricted -Force;
```
To undo, set `-ExecutionPolicy Allsigned` again.

- **otherwise**, create a self-signed code-signing certificate
 ```
$ModuleName = YJ-Remove-WordAuthors
# Create a self-signed code-signing certificate in CurrentUser\My
$cert = New-SelfSignedCertificate `
  -Subject "CN=$ModuleName Code Signing" `
  -Type CodeSigningCert `
  -KeyAlgorithm RSA -KeyLength 3072 `
  -CertStoreLocation Cert:\CurrentUser\My

# Export the public cert to a .cer file (for importing into trust stores)
$cerPath = Join-Path $env:USERPROFILE "Desktop\$ModuleName-CodeSigning.cer"
Export-Certificate -Cert $cert -FilePath $cerPath | Out-Null

# Trust the cert for this user (Trusted Publishers + Trusted Root)
Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\TrustedPublisher | Out-Null
Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\Root              | Out-Null

# Check where it landed
Get-ChildItem Cert:\CurrentUser\My\ | Where-Object { $_.Thumbprint -eq $cert.Thumbprint } | Format-List Subject,Issuer,NotAfter,Thumbprint
##$cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Select-Object -First 1

```
- check for the powershell policies:
  ```Get-ExecutionPolicy -List```
  you'd want something like this:
  ```
          Scope ExecutionPolicy
          ----- ---------------
  MachinePolicy       Undefined
     UserPolicy       Undefined
        Process       Undefined
    CurrentUser       AllSigned
   LocalMachine       Undefined
  ```
  if `CurrentUser` is not on `AllSigned` or `RemoteSigned`, then use `Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy AllSigned -Force`
- Sign the module files (psm1 + psd1)
  ```
    # Use a timestamp server so signatures stay valid after cert expiry
  $TimeStampServer = "http://timestamp.digicert.com"
  $ModulePath = '.'
  # Sign the implementation file
  Set-AuthenticodeSignature `
    -FilePath (Join-Path $ModulePath "$ModuleName.psm1") `
    -Certificate $cert `
    -TimestampServer $TimeStampServer `
    | Format-List Status,StatusMessage,SignerCertificate,Path
  
  # Sign the manifest
  Set-AuthenticodeSignature `
    -FilePath (Join-Path $ModulePath "$ModuleName.psd1") `
    -Certificate $cert `
    -TimestampServer $TimeStampServer `
    | Format-List Status,StatusMessage,SignerCertificate,Path
  ```
- Verify signatures:
  ```
    Get-AuthenticodeSignature `
      (Join-Path $ModulePath "$ModuleName.psm1"),
      (Join-Path $ModulePath "$ModuleName.psd1") `
    | Format-Table -Auto Path, Status, StatusMessage
  ```
- copy the module into the folder for PowerShell 5 and PowerShell 7 (if you use both, like I do)
  ```
  # Per-user module paths for both shells
  $WinPS5UserPath = Join-Path $env:USERPROFILE "Documents\WindowsPowerShell\Modules\$ModuleName"
  $PS7UserPath    = Join-Path $env:USERPROFILE "Documents\PowerShell\Modules\$ModuleName"

  # Create folders (ok if they already exist)
  New-Item -ItemType Directory -Path $WinPS5UserPath,$PS7UserPath -Force | Out-Null

  # Copy the signed files into both locations
  Copy-Item -Path (Join-Path $ModulePath "*") -Destination $WinPS5UserPath -Recurse -Force
  Copy-Item -Path (Join-Path $ModulePath "*") -Destination $PS7UserPath    -Recurse -Force
  ```
- Now, you may import the module in each PowerShell seprately:
  ```
  Import-Module $ModuleName -Force
  Get-Module $ModuleName | Format-List Name,Version,Path
  ```
- Done. Now you should see `Get-Module` putting out:
  ```
  ModuleType Version    Name                                ExportedCommands
  ---------- -------    ----                                ----------------
  Script     1.0        YJ-Remove-WordAuthors               {Remove-WordAuthors}
  ```

## Usage
- You may now use `yj-Remove-WordAuthors` to change remove author(s) of a file or multiple files in a folder and it's subfolders using Powershell.
### Parameters
- Paramters are as follows:
   - *Folder*: Path to the folder containing the DOC(X) and RTF files. It might be a relative or absolute path. Use '' or "" when having whitespace or none-ANSIChars in your path.
   - *Recurse*: Also processes files in subfolders.
   - *Backup*: Creates a .bak copy before changing each file.
   - *Confirm*: Asks for confirmation before processing each file.
   - 'Verbose': Shows details on the changes per file.
   - *WhatIf*: Shows changes without commiting them.
### Examples
```
.\Remove-WordAuthors.ps1 -Folder ".\relative\path\to\folder"
```
Just does it's job.
```
.\Remove-WordAuthors.ps1 -Folder "C:\full\path\to\folder" -Recurse -Backup
```
Processes all .doc, .docx, and .rtf files in the folder and it's subfilders, but creates .bak-files for each document processed.
```
.\Remove-WordAuthors.ps1 -Folder ".\relative\path\to\folder" -Recurse -WhatIf -Verbose
```
Shows what would be processed recursively without changing files in details.

## License
[AGPL-3.0](LICENSE)
