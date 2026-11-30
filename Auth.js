/** Compatibility filename. Access is controlled by Apps Script deployment settings. */
var AR_AUTH_CONTEXT = null;
function arRpc(method,args,token){
  var actor=suiteRequire_(token,"ar");
  suiteCheckOperation_(actor,'ar',method,args);
  AR_AUTH_CONTEXT={email:actor.username,name:actor.name,role:actor.admin?'Admin':'User',actor:actor};
  var financeLease=null;
  try{
    financeLease=finBegin_('ar',method,args);
    var registry=arRpcMethods_();
    if(!Object.prototype.hasOwnProperty.call(registry,method)||!Array.isArray(args)||args.length>5)throw new Error('Operation not allowed.');
    var trackDeposits=['savePaymentAllocation','savePaymentBatchV61','applyDepositToPaid','savePaymentCustomerV44'].indexOf(method)>=0;
    if(trackDeposits)pvDepositSync_();
    var result=registry[method].apply(null,args);
    if(trackDeposits)pvDepositSync_();
    if(method==='getAppBootstrap')result.user={Display_Name:actor.name,Email:actor.username,Role:actor.admin?'Admin':'User'};
    return JSON.parse(JSON.stringify(result)||'null');
  }finally{finRelease_(financeLease);AR_AUTH_CONTEXT=null;}
}

function arRpcMethods_(){return {
  'getAppBootstrap':getAppBootstrapEndpoint_,
  'getDashboardData':getDashboardDataEndpoint_,
  'savePaymentAllocation':savePaymentAllocationEndpoint_,
  'savePaymentBatchV61':savePaymentBatchV61Endpoint_,
  'getDeposits':getDepositsEndpoint_,
  'applyDepositToPaid':applyDepositToPaidEndpoint_,
  'savePaymentCustomerV44':savePaymentCustomerV44Endpoint_,
  'getInvoices':getInvoicesEndpoint_,
  'saveInvoice':saveInvoiceEndpoint_,
  'updateInvoiceStatus':updateInvoiceStatusEndpoint_,
  'getCustomers':getCustomersEndpoint_,
  'saveCustomer':saveCustomerEndpoint_,
  'createCustomerFromApp':createCustomerFromAppEndpoint_,
  'removeCustomer':removeCustomerEndpoint_,
  'getFollowUps':getFollowUpsEndpoint_,
  'saveFollowUp':saveFollowUpEndpoint_,
  'deleteFollowUp':deleteFollowUpEndpoint_,
  'getFollowUpCustomers':getFollowUpCustomersEndpoint_,
  'importARAgingRows':importARAgingRowsEndpoint_,
  'importBankStatementRows':importBankStatementRowsEndpoint_,
  'getPayments':getPaymentsEndpoint_,
  'getARAgingRows':getARAgingRowsEndpoint_,
  'deskGetData':deskGetDataEndpoint_,
  'deskSaveRecord':deskSaveRecordEndpoint_,
  'deskStatement':deskStatementEndpoint_
};}
