# Azure AD B2C — Deploy & Delete Toolkit

PowerShell tooling to stand up and tear down Azure AD B2C tenants end-to-end:

- **`Deploy-B2C-GUI.ps1`** — a dark-themed Windows Forms GUI that signs you in,
  lets you pick or create a B2C tenant, and deploys a working custom-policy
  foundation (IEF apps, policy keys, the SUSI starter pack, an optional
  breakglass admin, and an optional jwt.ms test app).
- **`Delete-B2C.ps1`** — a console tool that lists the B2C tenants you can
  delete, purges every blocking resource, and deletes the tenant itself.

> ⚠️ **Disclaimer:** This is a community tool. It is **not** affiliated with or
> endorsed by Microsoft. It automates privileged identity operations and tenant
> deletion — **use at your own risk and test in a non-production tenant first.**
> No warranty is provided (see [LICENSE](LICENSE)).

---

## Requirements

- **Windows** with **PowerShell 7 (`pwsh`)** recommended (the GUI is Windows-only;
  both scripts also parse under Windows PowerShell 5.1).
- PowerShell modules (the scripts offer to install them for you):
  - `Az.Accounts`
  - `Az.Resources`
  - `Microsoft.Graph.Authentication`
- **Permissions:**
  - A **Global Administrator** role in each B2C tenant you deploy to or delete.
  - Access to the Azure **subscription** that hosts the tenant's
    `Microsoft.AzureActiveDirectory/b2cDirectories` resource (needed to create
    or delete the tenant).

Sign-in uses **device code**, so launch from a console where the code can be
displayed.

---

## Deploy

```powershell
pwsh -File .\Deploy-B2C-GUI.ps1
```

1. **Sign in to Azure** (device code appears in the console behind the window).
2. Pick an existing B2C tenant, or tick **Create a NEW tenant** and fill in the
   details.
3. Choose a starter pack and options, then **Deploy foundation**.

The deployment is **idempotent** — re-running after a partial failure is safe.

### Starter packs

The script downloads the chosen starter pack from
[Azure-Samples/active-directory-b2c-custom-policy-starterpack](https://github.com/Azure-Samples/active-directory-b2c-custom-policy-starterpack)
at runtime. A copy of `SocialAndLocalAccounts` is bundled under `StarterPack/`
as an **offline fallback** (see [licensing](#licensing)).

---

## Delete

```powershell
# 1) See what WOULD be deleted — deletes nothing:
pwsh -File .\Delete-B2C.ps1 -DryRun

# 2) Delete interactively (lists tenants, asks you to type DELETE):
pwsh -File .\Delete-B2C.ps1

# Target specific tenants, or skip the typed confirmation:
pwsh -File .\Delete-B2C.ps1 -TenantDomain contoso.onmicrosoft.com
pwsh -File .\Delete-B2C.ps1 -Force
```

A B2C tenant cannot be deleted while it still contains users, app registrations,
identity providers, user flows, policy keys, or custom policies. The script
removes all of those via Microsoft Graph first — including **soft-deleted app
registrations**, which keep blocking deletion until they are permanently purged
— then deletes the tenant by removing its Azure `b2cDirectories` resource, and
polls the async operation until it completes.

You sign in twice: once to **Azure** (for tenant discovery and the resource
delete) and once to **Microsoft Graph per tenant** (device code), consenting to
the delegated scopes needed to delete IEF policy keys and custom policies. The
Azure token alone does not carry those scopes — the usual reason naive deletion
scripts silently leave a tenant blocked.

> 🛑 **Deletion is permanent and irreversible.** Always run `-DryRun` first.

---

## Security footprint — please read

These tools intentionally create privileged objects. Know what they leave behind:

- **Deployer app + client secret.** Deployment creates an app registration
  (`B2C-Policy-Deployer` by default) granted
  `Policy.ReadWrite.TrustFramework` and `TrustFrameworkKeySet.ReadWrite.All`,
  with a generated client secret used to upload keys and policies. **Delete this
  app (or rotate/remove its secret) once your foundation is in place** if you
  don't need ongoing automated policy deployment.
- **Breakglass Global Admin (optional).** If enabled, a Global Administrator
  user is created with a randomly generated 24-character password and
  `forceChangePasswordNextSignIn = false`. The password is shown **once** and
  copied to your clipboard. **Store it in a secure vault immediately** and
  exclude the account from Conditional Access per breakglass best practice.
- **Test app (optional).** If enabled, a public test app pointing at
  `https://jwt.ms` is created for quickly exercising the sign-up/sign-in policy.
- **Facebook key placeholder.** Social starter packs upload a *placeholder*
  Facebook secret. Replace it with a real value before using Facebook sign-in.

No credentials are hardcoded in these scripts — all secrets and passwords are
generated at runtime, and the tools communicate only with Microsoft endpoints
(Microsoft Graph, `login.microsoftonline.com`, Azure Resource Manager) plus
GitHub for downloading the starter pack.

A debug log for the GUI is written to `%TEMP%\b2c-gui-debug.log`.

---

## Troubleshooting / reporting bugs

Both scripts accept a **`-DebugMode`** switch that surfaces verbose, step-by-step
diagnostics (HTTP status codes, retry attempts, resolved IDs) so you can see
exactly where something went wrong:

```powershell
pwsh -File .\Deploy-B2C-GUI.ps1 -DebugMode
pwsh -File .\Delete-B2C.ps1 -DebugMode
```

For convenience, the **[`debug`](https://github.com/txfonseca/B2C-Toolkit/tree/debug)**
branch ships with this defaulted **on** — clone or download that branch, reproduce
the issue, and paste the `(debug)` lines into a
[GitHub issue](https://github.com/txfonseca/B2C-Toolkit/issues). A file log is
always written under `%TEMP%` (`b2c-gui-debug.log` / `b2c-delete-debug.log`)
regardless of the switch.

> Most first-run failures on a brand-new tenant are transient backend
> **cold-start** errors (HTTP 500/400 on the first policy-key or policy writes).
> Both tools retry these automatically; if a step still fails, just **re-run** —
> the operations are idempotent.

---

## Licensing

- This project's own code is licensed under the [MIT License](LICENSE).
- The bundled `StarterPack/` content is Microsoft's Azure-Samples starter pack,
  redistributed under its own MIT license. See
  [`StarterPack/NOTICE.md`](StarterPack/NOTICE.md) for the required attribution.

---

built by [txfonseca](https://github.com/txfonseca/B2C-Toolkit)
