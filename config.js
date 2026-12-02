// Fill these in after registering the app in Microsoft Entra (see SETUP.md, step 2).
window.PIPELINE_CONFIG = {
  // Application (client) ID of the Entra app registration
  clientId: "00000000-0000-0000-0000-000000000000",
  // Directory (tenant) ID of Hornbill's Microsoft 365 tenant
  tenantId: "00000000-0000-0000-0000-000000000000",
  // SharePoint site that holds the data. Leave empty to use the site of the Team
  // the tab is added to (recommended). Example: "https://hornbill.sharepoint.com/sites/Operations"
  siteUrl: "",
  // List names created automatically on first run
  jobsList: "PipelineJobs",
  configList: "PipelineConfig",
  // How often (seconds) to pull changes made by others
  refreshSeconds: 20
};
