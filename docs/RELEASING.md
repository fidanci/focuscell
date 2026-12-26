# Releasing FocusCell

Installed copies update themselves, but only to a release whose files are signed with the FocusCell
signing key. The key is kept on the maintainer's computer and never goes to GitHub.

## One-time setup

1. Create the key:

   ```powershell
   tools\New-SigningKey.ps1
   ```

   The private key is saved, encrypted for your Windows account, in
   `%USERPROFILE%\.focuscell-signing\private-key.bin`. The script prints the public key; it belongs in
   `PublicKeys` in `src/FocusCell/Updater.cs`.

2. Back it up:

   ```powershell
   tools\SigningKeyBackup.ps1 -Export -Path D:\focuscell-key.bin
   ```

   You choose a password. Keep the file and the password in separate safe places. Without the key,
   installed copies can no longer be updated, and their users have to install a new version by hand.
   To use the key on another computer, run the same script with `-Import`.

## Each release

1. Set `<Version>` in `src/FocusCell/FocusCell.csproj`, commit and push.
2. Tag the commit and push the tag:

   ```powershell
   git tag v1.2.3
   git push origin v1.2.3
   ```

   GitHub Actions builds and tests the add-ins and creates a **draft** release. Installed copies do not
   see drafts.
3. When the workflow has finished, with the tagged commit checked out:

   ```powershell
   tools\Publish-Release.ps1 -Tag v1.2.3
   ```

   The script checks that the tag is the commit you have, downloads the add-ins, checks them against
   `SHA256SUMS.txt`, shows them, and after you confirm, signs them, uploads the `.sig` files and
   publishes the release. Installed copies pick it up within a day.

## Changing the key

Ship a release whose `PublicKeys` lists both the old and the new public key, signed with the old key.
Sign the following releases with the new key. Once most users have updated, remove the old key.
