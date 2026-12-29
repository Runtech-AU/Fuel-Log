# Fuel Log

Fuel Log 1.6.3 records machine fills, bulk diesel deliveries and tank dips from a phone. Google Sheets stores the records and calculates usage, tank balance and machine consumption. The web app can export quarterly PDF reports with a machine breakdown.

**[How to install or upgrade](INSTALL.md)** · [Apps Script source](Code.gs) · [Operator guide (PDF)](docs/Fuel-Log-Help-v1.6.3.pdf) · [Operator guide (HTML)](docs/Fuel-Log-Help-v1.6.3.html)

Operators who already have a log only need its web app link, access code and internet access. Download the HTML guide to view it in a browser.

## Maintaining a release

The complete app, including its phone interface, lives in Code.gs. The two guides are separate reference files. No build step or external libraries are required.

GitHub tracks source and documentation. Publishing a commit does not update Google Apps Script or back up the spreadsheet. Deploy each installation separately using the [upgrade instructions](INSTALL.md#upgrade-an-existing-log).

For each release, update the version in Code.gs, revise both guides and their links, and review the installation and migration steps. Test a fresh spreadsheet and a separate test upgrade before updating live deployments. Keep live data, access codes, deployment URLs and credentials out of Git.
