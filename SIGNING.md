# Signing IMPort so Windows doesn't warn about an unknown publisher

IMPort's build already knows how to sign. It does nothing until the certificate below is added, so releases keep working as they are.

## 1. Get a code-signing certificate (this costs money; it can't be done for free)

A certificate is a file issued to your company by a certificate authority after they check who you are.

| Option | About | Notes |
|---|---|---|
| **Organisation (OV) code-signing certificate** | roughly 100 to 400 USD a year, from DigiCert, Sectigo, SSL.com and others | A `.pfx` file you can put in the build. Windows may still show a SmartScreen warning at first; it fades as more people install the signed program. |
| **Extended validation (EV)** | more expensive | Removes the SmartScreen warning at once, but the key lives on a USB token, so it can't be used by the GitHub build unless the seller offers a cloud-signing service. |
| **Azure Trusted Signing** | about 10 USD a month | Microsoft's own service, needs a verified identity, and is limited to some countries and organisation types. Needs a different build step than the one here. |

Ask the seller for a certificate in `.pfx` (PKCS#12) form with a password.

## 2. Add it to the repository (one time)

1. Turn the file into text: in PowerShell, `[Convert]::ToBase64String([IO.File]::ReadAllBytes("company.pfx")) | Set-Clipboard`
2. In the GitHub repository: Settings > Secrets and variables > Actions > New repository secret.
   - `CODESIGN_PFX_BASE64`: paste the text.
   - `CODESIGN_PASSWORD`: the certificate's password.

The next release signs `IMPort.exe`, the installed copy's `IMPort.exe` and `IMPort-Setup.exe`, then checks each signature with `signtool verify`. If Windows would not accept a signature, the release stops instead of publishing a bad file.

## 3. Check it

Right-click `IMPort-Setup.exe` > Properties > Digital Signatures. The company name should be listed.

Keep the `.pfx` and its password private. Anyone who has them can sign programs in your company's name.
