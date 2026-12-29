# How to install Fuel Log 1.6.4

Use this guide once per independent log. Everyone working on the same log uses the same web app link. For a second business or independent log, start with another blank spreadsheet and repeat the installation.

**Already recording fuel?** Go straight to [Upgrade an existing log](#upgrade-an-existing-log).

## 1. Prepare the spreadsheet

1. On a computer, sign in to the Google account that will own and maintain the log. It needs permission to use Google Sheets and deploy Apps Script web apps.
2. Create a [blank spreadsheet](https://sheets.new), name it and keep sharing **Restricted**. Leave just one empty tab. Setup sets Australian formatting and the Australia/Adelaide time zone.
3. Select **Extensions → Apps Script**. In the default **Code.gs** file, select everything, including the sample function, and delete it.
4. Open [Code.gs](Code.gs) in this repository and copy the entire raw file. Paste it into the editor and save. The HTML and PDF guides do not need to be uploaded.

## 2. Initialise the new log

1. Select **initialiseFuelLog** in the function list and click **Run**. Review the permissions for the owner account. Continue only if you trust the project and your organisation permits the requested access.
2. Wait for **Execution completed**. Reload the spreadsheet and check for all eight tabs.

| Purpose | Tabs |
| --- | --- |
| Records | Fuel Log, Machines, Bulk Deliveries, Tank Reconciliation |
| Reporting | Summary, Dashboard, Machine Consumption, Fuel Reports |

3. In the spreadsheet, select **Fuel app → Show access code**. Store the generated code privately. Limit spreadsheet editing to trusted administrators.

## 3. Publish the phone app

1. Return to Apps Script. Select **Deploy → New deployment**. Beside **Select type**, click the gear and choose **Web app**.
2. Enter a description such as Fuel Log 1.6.4. Set **Execute as** to **Me**.
3. Under **Who has access**, choose the narrowest option that includes your operators. For phones without Google sign-in, choose **Anyone** only if available and permitted. Anyone with that URL can reach the sign-in screen. With the shared code they can also submit entries and export information including delivery prices and references.
4. Click **Deploy** and copy the web app URL ending in **/exec**. Keep the link and code private. Send operators the link and provide the code separately.

## 4. Check the installation

1. Open the link in Safari or Chrome on a phone. Add it to the home screen, launch the shortcut and enter the code. Internet access is required.
2. Add a machine if needed. Check the default meter unit for its fuel type. Off Road uses hours and Road or Truck uses kilometres.
3. Record one genuine fill. Check the date, machine and litres in **Fuel Log** and confirm the same entry appears on a second phone using the same link. Avoid fictional test entries in a live log.
4. Tap **Help**, select a topic and tap **Close**. Check that an unfinished entry is preserved. The built-in guide covers 1.6.4. Operators can also use the [1.6.3 PDF guide](docs/Fuel-Log-Help-v1.6.3.pdf) for deliveries, closing dips, corrections and quarterly reporting.

## Upgrade an existing log

Back up the workbook and save the previous script first. Open Apps Script from the existing spreadsheet. **Do not run initialiseFuelLog.** Check that Fuel Log columns F and G are empty or already reserved for Reading and Unit. Move unrelated data out of those columns before proceeding.

| Installed version | Steps before redeploying |
| --- | --- |
| 1.3, 1.4, 1.5.x or 1.6.0–1.6.3 | Replace all of Code.gs and save. No setup function is needed. The next fill labels empty meter columns. |
| 1.2 only | Confirm Machines B and Fuel Log E are empty and there is no Fuel Reports tab. Replace Code.gs, save and run **upgradeFuelLog** once. Assign machine types in Machines B. Review historical fills individually before classifying them in Fuel Log E. |
| Earlier or unknown | Identify the installed version and sheet structure before changing the live project. These upgrade steps cover only the versions listed above. |

Run **checkFuelHelp** and confirm the execution log reports “Help checked for 1.6.4”. Select **Deploy → Manage deployments**, select the existing web app and click **Edit**. Under **Version**, choose **New version** and click **Deploy**. This preserves the existing /exec link. Refresh the app on each phone and verify the next entry. To revert the code, edit that deployment and select the previous version. This does not undo spreadsheet changes.

## Troubleshooting

- **Already set up** — Reload the existing workbook and use the Fuel app menu. For a separate installation, create a fresh spreadsheet.
- **Missing menu** — Check the execution log for errors and reload the correct spreadsheet as the owner. If setup stopped partway through, inspect the existing tabs before retrying.
- **Phone asks for Google sign-in** — Check the deployment access setting and account policy. Use an authorised account if anonymous access is unavailable.
- **Save unconfirmed** — Retry unchanged in the same window. If you reopened the app, check recent entries and the sheet first. Check for a previous dip before resubmitting a failed dip.
- **Code exposed** — Choose **Fuel app → Replace access code** in the spreadsheet. Devices must sign in again on their next data request.

Google references: [Web apps](https://developers.google.com/apps-script/guides/web) and [Manage deployments](https://developers.google.com/apps-script/concepts/deployments).
