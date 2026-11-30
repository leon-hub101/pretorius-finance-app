// Pretorius Finance – app settings. Safe to commit: there are no secrets in a single-page app.
window.PF_CONFIG = {
  // Entra app registration → Application (client) ID. Replace after registering the app.
  clientId: "27c27425-d100-4a9a-9d5b-9d74551acc42",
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
