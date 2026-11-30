/* RITO 4.2 navigation authorization. Metadata only; never dispatches business operations. */
function ritoNavigationRoutes_() {
  return {
    home: {module: '', page: 'hub'},
    ar: {module: 'ar', page: 'dashboard'},
    contracts: {module: 'contracts', page: 'contracts'},
    stock: {module: 'stock', page: 'review'},
    custody: {module: 'custody', page: 'search'},
    invoices: {module: 'ar', page: 'invoices'},
    customers: {module: 'ar', page: 'customers'},
    customerStatement: {module: 'ar', page: 'desk'},
    arAging: {module: 'ar', page: 'aging'},
    arImport: {module: 'ar', page: 'import', anyPermissions: [{section: 'aging', action: 'import'}, {section: 'payments', action: 'import'}]},
    arFollowups: {module: 'ar', page: 'followups'},
    arCollections: {module: 'ar', page: 'collections'},
    arDeposits: {module: 'ar', page: 'deposits'},
    arDesk: {module: 'ar', page: 'desk'},
    contractsDashboard: {module: 'contracts', page: 'dashboard'},
    contractsHistory: {module: 'contracts', page: 'history'},
    custodyNew: {module: 'custody', page: 'custody', permission: {section: 'custody', action: 'add'}},
    loanNew: {module: 'custody', page: 'loan', permission: {section: 'loans', action: 'add'}},
    custodyArchive: {module: 'custody', page: 'archive'},
    custodyAudit: {module: 'custody', page: 'audit'},
    stockHome: {module: 'stock', page: 'home'},
    stockAdd: {module: 'stock', page: 'add', permission: {section: 'stock', action: 'add'}},
    stockImport: {module: 'stock', page: 'import', permission: {section: 'stock', action: 'import'}},
    stockArchive: {module: 'stock', page: 'archive'},
    stockReports: {module: 'stock', page: 'reports'},
    stockSettings: {module: 'stock', page: 'settings'}
  };
}

function ritoNavigationAuthorize(token, request) {
  var routes = ritoNavigationRoutes_(), routeKey, descriptor;
  if (!request || typeof request !== 'object' || Array.isArray(request)) return {ok: false, code: 'INVALID_REQUEST'};
  var prototype = Object.getPrototypeOf(request), keys = Object.getOwnPropertyNames(request);
  if ((prototype !== Object.prototype && prototype !== null) || keys.length !== 1 || keys[0] !== 'routeKey' ||
      (Object.getOwnPropertySymbols && Object.getOwnPropertySymbols(request).length)) return {ok: false, code: 'INVALID_REQUEST'};
  descriptor = Object.getOwnPropertyDescriptor(request, 'routeKey');
  if (!descriptor || !Object.prototype.hasOwnProperty.call(descriptor, 'value')) return {ok: false, code: 'INVALID_REQUEST'};
  routeKey = descriptor.value;
  if (typeof routeKey !== 'string' || !Object.prototype.hasOwnProperty.call(routes, routeKey)) return {ok: false, code: 'INVALID_REQUEST'};
  var route = routes[routeKey];
  try {
    // The existing model grants reading through module access. There is no invented page-read permission.
    var user = suiteRequire_(token, route.module || undefined);
    // Opening an entry/import form is still navigation, but requires the same real action
    // permission as its native control. This never invokes the corresponding mutation.
    if (route.permission && !suiteCan_(user, route.module, route.permission.section, route.permission.action)) return {ok: false, code: 'AUTH_OR_PERMISSION_REQUIRED'};
    if (route.anyPermissions && !route.anyPermissions.some(function (permission) {
      return suiteCan_(user, route.module, permission.section, permission.action);
    })) return {ok: false, code: 'AUTH_OR_PERMISSION_REQUIRED'};
  } catch (ignore) {
    return {ok: false, code: 'AUTH_OR_PERMISSION_REQUIRED'};
  }
  return {ok: true, routeKey: routeKey, module: route.module, page: route.page};
}
