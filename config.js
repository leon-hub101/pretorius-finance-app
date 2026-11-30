// Pretorius Finance – app settings. Safe to commit: there are no secrets in a single-page app.
window.PF_CONFIG = {
  // Entra app registration → Application (client) ID. Replace after registering the app.
  clientId: "00000000-0000-0000-0000-000000000000",
  // Personal Microsoft accounts only.
  authority: "https://login.microsoftonline.com/consumers",
  scopes: ["User.Read", "Files.ReadWrite.All"],
  // Where the folder sits in Leon's OneDrive (relative to the OneDrive root).
  ownerPath: "Personal/Business_Accounting/Pretorius_Finance",
  // Name of the folder when it is shared with someone (Marzelle).
  sharedName: "Pretorius_Finance",
  dataFile: "_App/app_data.json",
  inbox: "_App/inbox"
};
