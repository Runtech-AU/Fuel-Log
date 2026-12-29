# Fuel Log project instructions

Use [Runtech-AU/Fuel-Log on main](https://github.com/Runtech-AU/Fuel-Log/tree/main) as the master source for all app and documentation work. Start from the latest GitHub commit. Treat downloaded files, chat attachments and deployed Apps Script copies as snapshots. Reconcile any differences before editing.

## Every app revision

Include all of the following in the same versioned commit, including for bug fixes.

1. Update `Code.gs`, its installer header and `FUEL_VERSION`. Add a version-specific entry to `releaseNotes_()` and revise the affected topics in `helpMarkup_()`.
2. Update `INSTALL.md` for the new version. Cover fresh installation, the upgrade path from the last release, any migration and how to verify success. If the steps are unchanged, explicitly record that for the new version.
3. Refresh the standalone HTML and PDF operator guides under `docs/` from the same Help content. Check the version, examples and links in both formats. Update the README version and guide links.
4. Run `checkFuelHelp()`, check server and embedded browser syntax, verify documentation links and test the changed behaviour. Report any tests that could not run. Before deploying, verify a fresh installation and an upgrade in separate test spreadsheets, and check Help on a phone.
5. Review the diff for unrelated changes and sensitive data. Keep live records, access codes, deployment URLs and credentials out of Git.
6. Commit the code and documents together with the version and a short summary. Publish to GitHub and verify the remote commit and files. If main has advanced, integrate the new work and repeat the checks. Never force-push over other changes. Report the commit link or clearly flag any upload failure.

Documentation-only maintenance can use a separate commit without increasing the app version. A GitHub commit does not deploy Apps Script or back up spreadsheet data. Keep live deployment separate unless requested.
