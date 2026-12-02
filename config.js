// Fill these in after registering the app in Microsoft Entra (see SETUP.md, step 2).
window.PIPELINE_CONFIG = {
  // Application (client) ID of the Entra app registration
  clientId: "d3ec7ce6-1c6d-4eb5-8084-3a11fd410591",
  // Directory (tenant) ID of Hornbill's Microsoft 365 tenant
  tenantId: "36a443db-9505-42ca-b5d7-7900c50fb915",
  // SharePoint site that holds the data. Leave empty to use the site of the Team
  // the tab is added to (recommended). Example: "https://hornbill.sharepoint.com/sites/Operations"
  siteUrl: "https://hornbilldrones.sharepoint.com/sites/ExecutionTeam",
  // List names created automatically on first run
  jobsList: "PipelineJobs",
  configList: "PipelineConfig",
  // How often (seconds) to pull changes made by others
  refreshSeconds: 20
};
