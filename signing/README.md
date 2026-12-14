# Signing a ClearStart 11 release

This directory contains an **inactive template**. Only releases whose script passes Authenticode verification should be described as signed. The ZIP and batch launcher do not have Authenticode signatures. Windows may still ask about the publisher or enforce a local policy.

## Set up after project approval

1. Follow [SignPath Foundation's conditions](https://signpath.org/terms). Confirm the signing roles, MFA, privacy disclosures, provider credit and policy links on the project and release pages.
2. Configure [GitHub as a trusted build system](https://docs.signpath.io/trusted-build-systems/github) for this repository. Require manual approval for each release, restrict origin to this repository and its reviewed main workflow, and configure timestamped SHA-256 Authenticode signing. Import [artifact-configuration.xml](artifact-configuration.xml) for the ZIP containing only the reviewed script.
3. Protect `main` and the GitHub environment `release-signing`. Restrict deployments to `main` and require maintainer review. Store a submitter-only token as the **environment secret** `SIGNPATH_API_TOKEN`. Never commit credentials. Add the environment variables below in GitHub Settings.

   | Variable | Value |
   | --- | --- |
   | `SIGNPATH_ORGANIZATION_ID` | SignPath organization ID |
   | `SIGNPATH_PROJECT_SLUG` | Assigned project slug |
   | `SIGNPATH_POLICY_SLUG` | Release signing policy slug |
   | `SIGNPATH_CONFIGURATION_SLUG` | Artifact configuration slug |
   | `SIGNPATH_CERT_SHA256` | SHA-256 of the approved DER-encoded leaf signer certificate, 64 hex digits. Obtain this from SignPath independently of any downloaded build. Review certificate rotations before changing the pin. |

4. Review the pinned actions and copy [sign-release.yml.example](sign-release.yml.example) to `.github/workflows/sign-release.yml` in a reviewed commit. Preserve the byte-level Git attributes for the script, launcher and guide.

## Prepare a release

Run **Prepare ClearStart 11 release** manually on `main`. Enter a new numeric version such as `1.1.0`. Verify the exact commit, passing tests and requested file in SignPath before approving the request. The workflow waits up to 35 minutes for approval.

[New-Release.ps1](New-Release.ps1) checks the embedded signature, timestamp, certificate fingerprint and script bytes. It updates both SHA-256 references in a fresh staging directory, then builds a ZIP and checksum. The workflow cannot publish releases.

Download the **release-candidate** artifact and extract the outer GitHub archive. Verify the inner ZIP's SHA-256 against the job log. Extract that ZIP and run the following in its folder on Windows.

```powershell
$signature = Get-AuthenticodeSignature -LiteralPath .\Win11-Optimizer.ps1
$signature | Format-List Status,SignatureType,SignerCertificate,TimeStamperCertificate
$signature.SignerCertificate.GetCertHashString([Security.Cryptography.HashAlgorithmName]::SHA256)
```

In PowerShell 7, confirm a valid Authenticode signature, timestamp and approved fingerprint. Test the launcher in a clean Windows 11 account. Publish the inner ZIP and its checksum under a new tag pointing to the reviewed commit. Link the code signing policy and identify which file is signed.
