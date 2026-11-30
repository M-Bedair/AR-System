function doGet(e) { return HtmlService.createTemplateFromFile('Index').evaluate().setTitle('RETAC Finance Workspace').addMetaTag('viewport','width=device-width, initial-scale=1'); }


function includeEndpoint_(filename) {

  return HtmlService
    .createHtmlOutputFromFile(filename)
    .getContent();
}


function getAppBootstrapEndpoint_() {

  return {
    appName: APP_CONFIG.APP_NAME,
    user: getCurrentUserProfile_(),
    masterCustomers: AR_CLIENT_CATALOG,
    dashboard: getDashboardDataEndpoint_(),
    customers: getCustomersEndpoint_(),
    payments: getPaymentsEndpoint_(),
    deposits: getDepositsEndpoint_(),
    followUps: getFollowUpsEndpoint_(),
    agingRows: getARAgingRowsEndpoint_(),
    invoices: getInvoicesEndpoint_()
  };
}
