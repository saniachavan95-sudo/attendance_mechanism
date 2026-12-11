DAYMARK ATTENDANCE - WINDOWS SHARED HOST

1. Extract the complete ZIP on the Windows PC that will host Daymark.
2. Double-click Setup-Daymark-Accounts.bat once to create an HR account and an
   admin account. Use passwords of at least 12 characters.
3. Double-click Start-Daymark.bat. It starts Daymark and opens the host browser.
4. Keep the Daymark Attendance Server window open and the host PC awake.
   Other devices on your trusted network can open the address shown in that
   window in a browser. They do not need to extract the ZIP.

This is a clean installer-free package. Each installation creates its own data
folder next to Start-Daymark.bat. Save private backups of that folder separately.
Attendance reports and employee mappings are created on the new installation.

GOOGLE MEET ATTENDANCE
On the host PC, open Daymark at http://localhost:3001 and sign in as HR.
Open Work-from-home attendance, then expand Google Meet setup. Enter your
recurring Meet link and select your own Google Desktop OAuth client JSON.
Save the setup once. Use Connect Google Meet when you need to import attendance.
Preview and approve rows before saving them. Camera monitoring is off.
No browser extension is needed.

Use the header theme button to switch between light and dark mode. The choice is
remembered in the browser on that device.

Detailed attendance reports stay HR-only. In the report's Edit view, HR enters
each employee's Paid Leaves Remaining value, creates a separate simplified
report, and publishes only that simplified report for admin access.

NETWORK SECURITY
This package uses unencrypted HTTP for a trusted private network. Allow access
only on a private network you trust. Do not use public Wi-Fi and do not expose
or port-forward port 3001 to the internet. If Windows Firewall asks, allow
access only on private networks. The host's app must remain running for others
to access reports.

To stop the server, close the "Daymark Attendance Server" window.
