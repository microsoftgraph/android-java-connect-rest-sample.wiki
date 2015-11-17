1. In the [Azure management portal](https://manage.windowsazure.com/),
select the **Active Directory** tab and an Office 365 tenant.
2. Select the **Applications** tab and click the application that you want to configure.
3. In the **permissions to other applications** section, add the following permission:
   * Add the **Office 365 unified API (preview)** application (1), and select the **Send mail as signed-in user** permission (2).
   ![Office 365 Microsoft Graph API application permissions](https://github.com/OfficeDev/O365-Android-Microsoft-Graph-Connect/blob/master/readme-images/o365-android-microsoft-graph-permissions.png)
4. Save the changes.