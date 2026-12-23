/* Drive export for Firebase ERP. Asks for Google sign-in like Htet POS.
 * Saves ERP_ files in the signed-in account Drive. Never uses POS folder QB_Reports. */
(function () {
  var SCOPES = 'https://www.googleapis.com/auth/drive.file';
  var tokenClient = null;
  var accessToken = null;
  var gapiReady = false;

  function cfg() {
    return {
      clientId: String(window.QB_GOOGLE_CLIENT_ID || ''),
      apiKey: String(window.QB_GOOGLE_API_KEY || '')
    };
  }

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = src;
      s.onload = resolve;
      s.onerror = function () { reject(new Error('Could not load ' + src)); };
      document.head.appendChild(s);
    });
  }

  function init() {
    var c = cfg();
    if (!c.clientId) {
      return Promise.reject(new Error('Google sign-in is not configured yet. Add the Firebase / Google client ID for this app, then the Drive button can ask for queenbakerypos or another Google account.'));
    }
    var p = Promise.resolve();
    if (!window.gapi) p = p.then(function () { return loadScript('https://apis.google.com/js/api.js'); });
    if (!window.google || !window.google.accounts) p = p.then(function () { return loadScript('https://accounts.google.com/gsi/client'); });
    return p.then(function () {
      return new Promise(function (resolve) {
        if (gapiReady) { resolve(); return; }
        window.gapi.load('client', function () {
          window.gapi.client.init({ apiKey: c.apiKey || undefined, discoveryDocs: ['https://www.googleapis.com/discovery/v1/apis/drive/v3/rest'] }).then(function () {
            gapiReady = true;
            resolve();
          });
        });
      });
    }).then(function () {
      if (!tokenClient) {
        tokenClient = window.google.accounts.oauth2.initTokenClient({
          client_id: c.clientId,
          scope: SCOPES,
          callback: function () {}
        });
      }
    });
  }

  function getToken() {
    return init().then(function () {
      return new Promise(function (resolve, reject) {
        tokenClient.callback = function (resp) {
          if (resp.error) { reject(new Error(resp.error)); return; }
          accessToken = resp.access_token;
          resolve(accessToken);
        };
        tokenClient.requestAccessToken({ prompt: 'select_account' });
      });
    });
  }

  function xlsxBlobFromSheets(list) {
    return new Promise(function (resolve, reject) {
      try {
        var captured = null;
        var orig = URL.createObjectURL;
        URL.createObjectURL = function (blob) { captured = blob; return 'blob:qb-drive'; };
        QbXlsx.writeSheets(list, 'drive.xlsx');
        URL.createObjectURL = orig;
        if (!captured) { reject(new Error('Could not build the Excel file')); return; }
        resolve(captured);
      } catch (e) { reject(e); }
    });
  }

  function xlsxBlobFromAoa(aoa, sheetName) {
    return xlsxBlobFromSheets([{ name: sheetName || 'Detailed', aoa: aoa }]);
  }

  function upload(token, blob, filename) {
    if (/QB_Reports/i.test(filename)) throw new Error('ERP exports must not use the POS folder name.');
    if (filename.indexOf('ERP_') !== 0) filename = 'ERP_' + filename;
    var metadata = { name: filename, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
    var form = new FormData();
    form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
    form.append('file', blob);
    return fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
      method: 'POST',
      headers: { Authorization: 'Bearer ' + token },
      body: form
    }).then(function (r) { return r.json().then(function (j) { if (!r.ok) throw new Error((j.error && j.error.message) || 'Upload failed'); return j; }); })
      .then(function (file) { return { name: filename, id: file.id, url: 'https://drive.google.com/file/d/' + file.id + '/view', label: filename }; });
  }

  function reportSheets(view) {
    var F = view.filtered();
    var detailed = view.detailedRows(F.sales);
    var prod = [['date', 'car', 'salesperson', 'barcode', 'product', 'shopsCount', 'pricePerPiece', 'totalAssignedQty', 'totalSaleQty', 'totalReturnQty',
      'remain_expectedQty', 'remain_scannedQty', 'remain_difference_Qty', 'return_expectedQty', 'return_scannedQty', 'return_difference_Qty',
      'remain_status', 'return_status', 'subTotal', 'returnTotal', 'net_before_discount', 'shops']];
    F.products.forEach(function (p) {
      prod.push([p.date, p.carId, view.staffText(p.staffName, p.staffId), p.barcode, p.productName, p.shopsCount, p.price, p.assignedQty, p.saleQty, p.returnQty,
        p.remainExpected, p.remainScanned == null ? '' : p.remainScanned, p.remainDiff == null ? '' : p.remainDiff,
        p.returnExpected, p.returnScanned == null ? '' : p.returnScanned, p.returnDiff == null ? '' : p.returnDiff,
        p.remainStatus, p.returnStatus, p.saleAmt, p.returnAmt, p.netBeforeDiscount,
        p.shops.map(function (x) { return x.shopName + '(' + x.saleQty + 'pcs' + (x.returnQty > 0 ? ',ret:' + x.returnQty : '') + ')'; }).join(' | ')]);
    });
    var shop = [['date', 'time', 'invoiceNo', 'car', 'salesperson', 'shop', 'discountPct', 'subTotal', 'returnTotal', 'discountAmt', 'netTotal']];
    F.shops.forEach(function (s) {
      shop.push([s.date, s.time, s.saleId, s.carId, view.staffText(s.staffName, s.staffId), s.shopName, s.discountPct, s.subTotal, s.returnTotal, s.discountAmt, s.total]);
    });
    return [
      { name: 'Detailed', aoa: detailed },
      { name: 'Product Summary', aoa: prod },
      { name: 'Shop Summary', aoa: shop }
    ];
  }

  function saveSalesReport(view, mode) {
    return getToken().then(function (token) {
      if (mode === 'perCar') {
        var sales = (view.data && view.data.sales) || [];
        var ids = [];
        sales.forEach(function (s) { if (ids.indexOf(s.carId) < 0) ids.push(s.carId); });
        ids.sort();
        var jobs = ids.map(function (cid) {
          var rows = view.detailedRows(sales.filter(function (s) { return s.carId === cid; }));
          if (rows.length < 2) return Promise.resolve(null);
          var name = 'ERP_Sales_Car_' + view.safeName(cid) + '_' + view.tag() + '.xlsx';
          return xlsxBlobFromAoa(rows, 'Detailed').then(function (blob) { return upload(token, blob, name); }).then(function (f) {
            f.carId = cid; f.label = cid; return f;
          });
        });
        return Promise.all(jobs).then(function (files) {
          files = files.filter(Boolean);
          return { ok: true, files: files };
        });
      }
      var name = 'ERP_Sales_Report_' + (view.car || 'All_Cars') + '_' + view.tag() + '.xlsx';
      return xlsxBlobFromSheets(reportSheets(view)).then(function (blob) { return upload(token, blob, name); }).then(function (f) {
        f.label = view.car || 'All cars';
        return { ok: true, files: [f] };
      });
    }).catch(function (e) {
      return { ok: false, errors: [e.message || 'Could not save to Drive.'] };
    });
  }

  window.QbDrive = { saveSalesReport: saveSalesReport, init: init };
})();
