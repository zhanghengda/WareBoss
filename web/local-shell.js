import { createLocalApi } from './local-store.js?v=20261202.52';

let excelTemplatePromise;
function loadExcelTemplate() {
  if (!excelTemplatePromise) excelTemplatePromise = import('./excel-template.js?v=20261202.52').catch(error => {
    excelTemplatePromise = null;
    throw error;
  });
  return excelTemplatePromise;
}

const ACCOUNTS = Object.fromEntries(['001', '002', '003', '004', '005'].map(id => [id, { password: '123456', name: `仓库管理员 ${id}` }]));
const SESSION_KEY = 'wareboss-local-account';
const reportMonthOf = report => report.reportMonth || String(report.periodEnd || report.createdAt || '').slice(0, 7);
async function saveCustomerReport(api, customer, reportData, note, reportMonth) {
  const sameMonth = (await api.listReportSnapshots()).find(report => (report.customerId || report.data?.customers?.[0]?.id) === customer.id && reportMonthOf(report) === reportMonth);
  if (sameMonth && !window.confirm(`客户“${customer.name}”已有 ${reportMonth} 月报。是否覆盖原有快照？\n覆盖只替换该月报，不会删除商品、库存或出入库流水。`)) return null;
  return api.createReportSnapshot(`客户：${customer.name}${note ? `；${note}` : ''}`, reportData, { reportMonth, replaceReportId:sameMonth?.id || '' });
}

function injectStyle() {
  if (document.getElementById('wb-local-shell-style')) return;
  const style = document.createElement('style');
  style.id = 'wb-local-shell-style';
  style.textContent = `
    .wb-gate{position:fixed;inset:0;z-index:9999;display:grid;place-items:center;padding:24px;background:radial-gradient(circle at 20% 15%,#196e79 0,transparent 32%),linear-gradient(145deg,#092d37,#061a24);color:#ecfbff}
    .wb-login-card{width:min(100%,380px);padding:34px 30px;border:1px solid rgba(255,255,255,.2);border-radius:22px;background:rgba(7,32,42,.86);box-shadow:0 28px 90px rgba(0,0,0,.42);backdrop-filter:blur(12px)}
    .wb-login-brand{display:flex;align-items:center;gap:11px;margin-bottom:24px;font-size:23px;font-weight:800}.wb-login-brand b{color:#61d6cd}.wb-login-brand span{display:grid;place-items:center;width:38px;height:38px;border-radius:12px;background:#1ba79d;color:white}
    .wb-login-card h1{font-size:22px;margin:0 0 8px}.wb-login-card p{margin:0 0 22px;color:#a8c7ce;line-height:1.65;font-size:14px}.wb-login-card label{display:grid;gap:7px;margin-top:14px;font-size:13px;font-weight:700}.wb-login-card input{box-sizing:border-box;width:100%;border:1px solid #2d6170;border-radius:10px;padding:12px;color:#ecfbff;background:#0a2530;font:inherit;outline:none}.wb-login-card input:focus{border-color:#63d7cf;box-shadow:0 0 0 3px rgba(99,215,207,.15)}.wb-login-card button{width:100%;margin-top:22px;border:0;border-radius:10px;padding:12px;background:#20a69b;color:white;font:700 15px inherit;cursor:pointer}.wb-login-error{min-height:19px;margin:10px 0 -11px;color:#ffaaa2;font-size:13px}.wb-account-chip{display:inline-flex;align-items:center;gap:8px;border:1px solid #d8e7ea;border-radius:9px;padding:7px 9px;background:white;color:#31505a;font-size:12px}.wb-account-chip button{border:0;border-left:1px solid #d8e7ea;background:transparent;color:#49717b;padding-left:8px;cursor:pointer;font:inherit}.wb-logout-menu{color:#bb5a57!important}.wb-clear-overlay{position:fixed;inset:0;z-index:10001;display:grid;place-items:center;padding:24px;background:rgba(2,16,22,.66)}.wb-clear-dialog{width:min(100%,400px);border-radius:18px;background:white;padding:26px;color:#1d3942;box-shadow:0 25px 70px rgba(0,0,0,.3)}.wb-clear-dialog h2{margin:0 0 10px;font-size:20px}.wb-clear-dialog p{line-height:1.65;color:#5d7178}.wb-clear-actions{display:flex;justify-content:flex-end;gap:10px;margin-top:22px}.wb-clear-actions button{border:0;border-radius:9px;padding:10px 14px;font:700 14px inherit;cursor:pointer}.wb-clear-actions .cancel{background:#eaf0f1;color:#42606a}.wb-clear-actions .confirm{background:#d95252;color:white}@media(max-width:640px){.wb-login-card{padding:28px 22px}.wb-account-chip{display:none}}
    .wb-excel-card{border-color:#c7e2dd!important}.wb-excel-card h3:before{content:'XLSX';display:inline-block;margin-right:7px;border-radius:4px;padding:2px 4px;background:#1d856f;color:#fff;font-size:9px;vertical-align:2px}
    .wb-flow-summary{margin:18px 0;background:#fff;border:1px solid #dbe9eb;border-radius:14px;box-shadow:0 8px 20px rgba(16,58,67,.05);overflow:hidden}.wb-flow-summary h3{margin:0;padding:13px 17px;font-size:14px;color:#294b53;border-bottom:1px solid #e7eff0}.wb-flow-summary table{width:100%;border-collapse:collapse;table-layout:fixed}.wb-flow-summary th{padding:10px;background:#f3f9f8;color:#658087;font-size:12px;font-weight:600;text-align:center}.wb-flow-summary td{padding:14px;color:#193e47;font-size:22px;font-weight:800;text-align:center;border-left:1px solid #e5eeee}.wb-flow-summary td:first-child{border-left:0}.wb-flow-summary td.in{color:#168678}.wb-flow-summary td.out{color:#bf674b}.wb-flow-summary td.stock{color:#24708f}@media(max-width:640px){.wb-flow-summary{margin:12px 0}.wb-flow-summary h3{padding:11px 13px}.wb-flow-summary th{padding:8px;font-size:11px}.wb-flow-summary td{padding:11px 6px;font-size:18px}}
    .wb-quick-actions{display:grid;grid-template-columns:repeat(2,1fr);gap:12px;margin:18px 0}.wb-quick-action{display:flex;align-items:center;gap:12px;padding:16px;border:1px solid #dceaea;border-radius:13px;background:#fff;color:#254951;cursor:pointer;text-align:left;box-shadow:0 7px 18px rgba(16,58,67,.04)}.wb-quick-action i{display:grid;place-items:center;width:38px;height:38px;border-radius:11px;background:#e5f5f0;color:#117d70;font-size:21px;font-style:normal}.wb-quick-action.out i{background:#f1edff;color:#735cc0}.wb-quick-action b{display:block;font-size:15px}.wb-quick-action span{display:block;margin-top:3px;color:#71848a;font-size:12px}.wb-batch-dialog{width:min(100%,650px);max-height:90vh;overflow:auto}.wb-batch-dialog label{display:grid;gap:6px;margin-top:13px;color:#38545d;font-size:13px;font-weight:700}.wb-batch-dialog input,.wb-batch-dialog select{width:100%;border:1px solid #cbdadd;border-radius:8px;padding:9px;background:white;color:#203d46;font:inherit}.wb-batch-items{margin-top:17px}.wb-batch-items h3{margin:0 0 8px;font-size:14px}.wb-batch-row{display:grid;grid-template-columns:minmax(0,1.5fr) 78px minmax(0,1fr) 36px;gap:8px;margin-top:8px;align-items:center}.wb-batch-row .remove{border:0;background:#fff0ef;color:#b95a56;border-radius:7px;height:36px;font-size:18px;cursor:pointer}.wb-add-line{margin-top:10px;border:1px dashed #82b9b1;background:#f3fbf9;color:#167869;border-radius:8px;padding:9px 11px;font-weight:700;cursor:pointer}.wb-batch-note{font-size:12px!important;font-weight:500!important;color:#6f8388!important}@media(max-width:640px){.wb-quick-actions{margin:12px 0;gap:9px}.wb-quick-action{padding:13px 11px;gap:9px}.wb-quick-action i{width:33px;height:33px;font-size:18px}.wb-quick-action b{font-size:13px}.wb-quick-action span{font-size:11px}.wb-batch-row{grid-template-columns:minmax(0,1fr) 66px 34px}.wb-batch-row input.note{display:none}}
    .wb-customer-filter{max-width:190px;border:1px solid #cbdadd;border-radius:7px;padding:6px 9px;background:#fff;color:#38545d;font:600 12px inherit}@media(max-width:640px){.wb-customer-filter{max-width:138px;font-size:11px}}
    .wb-dashboard-scope{display:grid;gap:3px;color:#d9f4ef;font-size:11px;font-weight:700}.wb-dashboard-scope .wb-customer-filter{min-width:145px;max-width:190px}.wb-customer-stats{grid-column:1/-1}.wb-customer-stat-row{display:grid;grid-template-columns:minmax(0,1fr) 62px 62px 62px auto;align-items:center;gap:8px;padding:12px 0;border-top:1px solid #edf2f2}.wb-customer-stat-row:first-of-type{border-top:0}.wb-customer-stat-row b{font-size:14px}.wb-customer-stat-row span{font-size:12px;color:#667b81;text-align:center}.wb-customer-stat-row button{border:1px solid #b9ddd6;border-radius:7px;background:#eff9f6;color:#13796b;padding:6px 8px;font:700 12px inherit;cursor:pointer}.wb-movement-customer{display:block!important;color:#16786b!important;font-weight:700}@media(max-width:640px){.wb-dashboard-scope .wb-customer-filter{min-width:125px}.wb-customer-stat-row{grid-template-columns:minmax(0,1fr) 47px 47px 47px auto;gap:4px}.wb-customer-stat-row span{font-size:10px}.wb-customer-stat-row button{padding:5px;font-size:11px}}
    .wb-home-customers{margin:18px 0;padding:16px}.wb-home-customers h3{margin:0 0 8px;font-size:15px}.wb-home-customer{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:8px;align-items:center;padding:12px 0;border-top:1px solid #edf2f2}.wb-home-customer:first-of-type{border-top:0}.wb-home-customer b{display:block;font-size:14px}.wb-home-customer span{display:block;margin-top:4px;font-size:12px;color:#6c8187}.wb-home-customer button{margin-left:6px;border:0;border-radius:7px;padding:7px 8px;background:#eaf7f4;color:#137a6c;font:700 12px inherit;cursor:pointer}.wb-home-customer button.flow{background:#f1eeff;color:#6e5ac0}@media(max-width:640px){.wb-home-customers{margin:12px 0;padding:13px}.wb-home-customer{padding:10px 0}.wb-home-customer button{padding:6px}}
    .wb-report-card{border-color:#d9d6f0!important}.wb-report-list{margin-top:15px;border-top:1px solid #e8e8f2}.wb-report-row{padding:12px 0;border-bottom:1px solid #eef0f3}.wb-report-row:last-child{border-bottom:0}.wb-report-row b{display:block;font-size:13px;color:#324c58}.wb-report-row span{display:block;margin-top:4px;font-size:12px;color:#75868d;line-height:1.45}.wb-report-row button{margin:8px 8px 0 0!important;padding:7px 10px!important;font-size:12px!important}.wb-report-row .remove{border:0;background:transparent;color:#bb5a57;cursor:pointer}.wb-note-cell{max-width:190px;color:#62747a;font-size:12px;line-height:1.45;white-space:normal!important}
    .wb-report-preview{width:min(1080px,100%);max-height:min(86vh,820px);overflow:auto;border-radius:18px;background:#f6f9f9;color:#243d45;box-shadow:0 25px 70px rgba(0,0,0,.35)}.wb-preview-head{position:sticky;top:0;z-index:2;display:flex;justify-content:space-between;align-items:center;padding:18px 22px;background:#155a65;color:white}.wb-preview-head h2{margin:0;font-size:19px}.wb-preview-head p{margin:5px 0 0;color:#cae5e6;font-size:12px}.wb-preview-close{border:0;border-radius:8px;background:#ffffff20;color:white;padding:8px 11px;font-size:18px;cursor:pointer}.wb-preview-body{padding:20px}.wb-preview-note{margin:0 0 15px;padding:10px 12px;border-radius:8px;background:#e8f3f1;color:#48636a;font-size:13px;line-height:1.5}.wb-preview-metrics{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:18px}.wb-preview-metrics div{padding:13px;border:1px solid #dbe8e8;border-radius:10px;background:white}.wb-preview-metrics span{display:block;color:#71858b;font-size:12px}.wb-preview-metrics b{display:block;margin-top:5px;font-size:21px;color:#1c5961}.wb-preview-section{margin-top:18px;background:white;border:1px solid #dce9e9;border-radius:11px;overflow:hidden}.wb-preview-section h3{margin:0;padding:13px 15px;font-size:14px;background:#eef7f6}.wb-preview-table{width:100%;border-collapse:collapse;font-size:12px;white-space:nowrap}.wb-preview-table th{padding:10px;background:#1b6b73;color:white;text-align:center}.wb-preview-table td{padding:9px 10px;border-bottom:1px solid #e8eeee;vertical-align:top}.wb-preview-table tr:last-child td{border-bottom:0}.wb-preview-table td.num{text-align:right;font-weight:700}.wb-preview-table td.note{min-width:160px;white-space:normal;color:#5a6f75}.wb-preview-actions{display:flex;justify-content:flex-end;gap:9px;margin-top:17px}.wb-preview-actions button{border:0;border-radius:8px;padding:10px 14px;cursor:pointer;font:600 14px inherit}@media(max-width:640px){.wb-preview-body{padding:13px}.wb-preview-head{padding:15px}.wb-preview-metrics{grid-template-columns:repeat(2,1fr)}.wb-preview-table{font-size:11px}.wb-preview-table th,.wb-preview-table td{padding:8px}.wb-report-preview{max-height:90vh}}
    .dashboard>.grid{display:none!important}.wb-more-functions{grid-column:1/-1;padding:8px!important}.wb-more-functions h3{margin:8px 8px 12px;font-size:16px;color:#254b54}.wb-more-function{display:flex;align-items:center;width:100%;gap:12px;padding:14px 11px;border:0;border-top:1px solid #edf2f2;background:transparent;color:#23464e;font:inherit;text-align:left;cursor:pointer}.wb-more-function:first-of-type{border-top:0}.wb-more-function i{display:grid;place-items:center;width:34px;height:34px;border-radius:10px;background:#e5f5f0;color:#147d70;font-size:18px;font-style:normal}.wb-more-function span{flex:1}.wb-more-function b{display:block;font-size:14px}.wb-more-function small{display:block;margin-top:3px;color:#71848a;font-size:12px}.wb-more-function em{color:#8da1a6;font-size:20px;font-style:normal}.wb-alert-card{grid-column:1/-1}.wb-alert-head{display:flex;align-items:center;justify-content:space-between;gap:10px;padding-bottom:12px;border-bottom:1px solid #eaf0f0}.wb-alert-head h3{margin:0;font-size:16px;color:#244851}.wb-alert-list{margin-top:2px}.wb-alert-item{display:grid;grid-template-columns:36px minmax(0,1fr) auto;align-items:center;gap:10px;padding:13px 0;border-bottom:1px solid #edf2f2}.wb-alert-item:last-child{border-bottom:0}.wb-alert-item i{display:grid;place-items:center;width:34px;height:34px;border-radius:10px;background:#fff1ed;color:#d26b4f;font-style:normal}.wb-alert-item b{display:block;font-size:14px;color:#294b53}.wb-alert-item span{display:block;margin-top:3px;color:#71848a;font-size:12px}.wb-alert-item strong{color:#bf674b;font-size:13px;text-align:right}.wb-alert-item strong small{display:block;margin-top:3px;color:#89999d;font-size:11px;font-weight:500}@media(max-width:640px){.wb-more-functions{padding:5px!important}.wb-more-function{padding:13px 8px}.wb-alert-head{align-items:flex-start}.wb-alert-head .wb-customer-filter{max-width:150px}.wb-alert-item{grid-template-columns:32px minmax(0,1fr) auto;gap:8px}.wb-alert-item i{width:30px;height:30px}.wb-alert-item b{font-size:13px}.wb-alert-item span{font-size:11px}}
  `;
  style.textContent += '.wb-batch-row{grid-template-columns:minmax(0,.8fr) minmax(0,1.5fr) 78px minmax(0,1fr) 36px!important}@media(max-width:640px){.wb-batch-row{grid-template-columns:minmax(0,1fr) minmax(0,1fr) 66px 34px!important}.wb-batch-row .series{grid-column:1 / span 2}.wb-batch-row .product{grid-column:1 / span 2}.wb-batch-row .quantity{grid-column:3;grid-row:2}.wb-batch-row .remove{grid-column:4;grid-row:2}}';
  style.textContent += '.wb-alert-item{grid-template-columns:36px minmax(0,1fr) auto auto}@media(max-width:640px){.wb-alert-item{grid-template-columns:32px minmax(0,1fr) auto}.wb-alert-restock{grid-column:2 / -1;justify-self:end;margin-top:-2px;padding:6px 8px;font-size:11px}}';
  style.textContent += '.wb-product-actions{display:flex;gap:6px;margin-top:7px}.wb-product-actions button{border:0;border-radius:6px;padding:5px 8px;background:#e7f6f2;color:#10796b;font:700 11px inherit;cursor:pointer}.wb-product-actions .out{background:#f1eeff;color:#705ac1}.wb-product-quick-dialog label{display:grid;gap:6px;margin-top:13px;color:#38545d;font-size:13px;font-weight:700}.wb-product-quick-dialog input{width:100%;box-sizing:border-box;border:1px solid #cbdadd;border-radius:8px;padding:9px;background:white;color:#203d46;font:inherit}.wb-product-quick-dialog .wb-product-context{margin:0;padding:10px 12px;border-radius:9px;background:#eff8f6;color:#365b61;font-size:13px;line-height:1.55}';
  style.textContent += '.wb-batch-measurement-summary{margin:7px 0 0;color:#678087;font-size:11px;line-height:1.5}.wb-product-actions .edit{background:#eef2f3;color:#425e64}.wb-product-edit-dialog{max-height:min(88vh,760px);overflow:auto}.wb-product-edit-dialog label{display:grid;gap:6px;margin-top:12px;color:#38545d;font-size:13px;font-weight:700}.wb-product-edit-dialog input{box-sizing:border-box;width:100%;border:1px solid #cbdadd;border-radius:8px;padding:10px;background:#fff;color:#203d46;font:inherit}.wb-product-edit-dialog .wb-clear-actions{position:sticky;bottom:-20px;padding:12px 0 0;background:#fff}';
  style.textContent += '.wb-batch-row .product-picker{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:6px}.wb-batch-row .new-model{border:1px solid #9acfc6;border-radius:7px;background:#effaf7;color:#117d70;padding:0 8px;font:700 12px inherit;white-space:nowrap;cursor:pointer}.wb-new-model-dialog label{display:grid;gap:6px;margin-top:13px;color:#38545d;font-size:13px;font-weight:700}.wb-new-model-dialog input,.wb-new-model-dialog select{width:100%;box-sizing:border-box;border:1px solid #cbdadd;border-radius:8px;padding:9px;background:white;color:#203d46;font:inherit}.wb-new-model-dialog .new-series{display:none}@media(max-width:640px){.wb-batch-row .product-picker{grid-column:1 / span 2}.wb-batch-row .new-model{padding:0 7px;font-size:11px}}';
  style.textContent += '.wb-product-compact-table{width:100%!important;min-width:0!important;table-layout:fixed}.wb-product-compact-table th,.wb-product-compact-table td{overflow:hidden;text-overflow:ellipsis}@media(max-width:640px){.wb-product-compact-table{font-size:11px}.wb-product-compact-table th,.wb-product-compact-table td{padding:9px 4px!important;white-space:nowrap}.wb-product-compact-table th:nth-child(1){width:16%}.wb-product-compact-table th:nth-child(2){width:42%}.wb-product-compact-table th:nth-child(3){width:23%}.wb-product-compact-table th:nth-child(4){width:19%}.wb-product-compact-table td:nth-child(2) small{display:none}.wb-product-compact-table td b{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.wb-product-compact-table .wb-product-actions{justify-content:flex-start;gap:6px;margin:7px 0 0;white-space:nowrap}.wb-product-compact-table .wb-product-actions button{padding:5px 8px;font-size:11px}}';
  style.textContent += '@media(max-width:640px){.wb-batch-out .wb-batch-row{grid-template-columns:minmax(0,1fr) 66px 34px!important;gap:8px}.wb-batch-out .wb-batch-row .series{grid-column:1 / -1!important;grid-row:1}.wb-batch-out .wb-batch-row .product-picker{grid-column:1!important;grid-row:2}.wb-batch-out .wb-batch-row .quantity{grid-column:2!important;grid-row:2}.wb-batch-out .wb-batch-row .remove{grid-column:3!important;grid-row:2}.wb-batch-out .wb-batch-row .note{display:none}}';
  style.textContent += '.wb-batch-row{grid-template-columns:minmax(0,1fr) 72px minmax(0,1fr) 36px!important}.wb-batch-row .product-picker{display:block!important;grid-column:auto!important}.wb-batch-row-actions{display:flex;gap:9px;margin-top:11px}.wb-batch-row-actions button{border:1px dashed #82b9b1;border-radius:8px;background:#f3fbf9;color:#167869;padding:9px 11px;font:700 13px inherit;cursor:pointer}.wb-batch-row-actions .wb-add-model{border-color:#b9aee8;background:#f5f2ff;color:#6b55bb}.wb-batch-dialog .wb-batch-items>h3{margin-bottom:11px}@media(max-width:640px){.wb-batch-dialog{width:calc(100vw - 24px);max-height:calc(100dvh - 24px);padding:20px 18px}.wb-batch-row{grid-template-columns:minmax(0,1fr) 66px 34px!important;gap:8px}.wb-batch-row .product-picker{grid-column:1!important;grid-row:1}.wb-batch-row .quantity{grid-column:2!important;grid-row:1}.wb-batch-row .remove{grid-column:3!important;grid-row:1}.wb-batch-row .note{display:none}.wb-batch-row-actions{margin:12px 0 2px}.wb-batch-row-actions button{flex:1;padding:10px 7px;font-size:12px}}';
  style.textContent += '.wb-batch-dialog.wb-batch-in .wb-batch-row,.wb-batch-dialog.wb-batch-out .wb-batch-row{grid-template-columns:minmax(0,1fr) 68px 84px 84px 34px!important}.wb-batch-row .weight,.wb-batch-row .volume{font-size:12px;padding:8px!important}.wb-product-measurements{display:block!important;color:#667d83;font-size:10px;line-height:1.35;white-space:normal}.wb-product-measurements:empty{display:none!important}@media(max-width:640px){.wb-batch-dialog.wb-batch-in .wb-batch-row,.wb-batch-dialog.wb-batch-out .wb-batch-row{grid-template-columns:minmax(0,1fr) minmax(0,1fr) 62px 30px!important;gap:7px}.wb-batch-dialog.wb-batch-in .wb-batch-row .product-picker,.wb-batch-dialog.wb-batch-out .wb-batch-row .product-picker{grid-column:1/-1!important;grid-row:1!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .weight,.wb-batch-dialog.wb-batch-out .wb-batch-row .weight{grid-column:1!important;grid-row:2!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .volume,.wb-batch-dialog.wb-batch-out .wb-batch-row .volume{grid-column:2!important;grid-row:2!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .quantity,.wb-batch-dialog.wb-batch-out .wb-batch-row .quantity{grid-column:3!important;grid-row:2!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .remove,.wb-batch-dialog.wb-batch-out .wb-batch-row .remove{grid-column:4!important;grid-row:2!important}.wb-batch-dialog .wb-batch-row .note{display:none!important}}';
  style.textContent += '.wb-movement-measurements{grid-column:1/-1;display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}.wb-movement-measurements label{display:grid;gap:6px;color:#38545d;font-size:13px;font-weight:700}.wb-movement-measurements input{box-sizing:border-box;width:100%;border:1px solid #cbdadd;border-radius:8px;padding:9px;background:#fff;color:#203d46;font:inherit}@media(max-width:640px){.wb-movement-measurements{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}.wb-movement-measurements label{font-size:12px}}';
  style.textContent += '.wb-batch-row{display:grid;grid-template-columns:minmax(0,1fr) 38px;grid-template-areas:"product remove" "values values" "note note";gap:10px;padding:11px;margin-top:10px;border:1px solid #e0ebeb;border-radius:11px;background:#fbfdfd;align-items:center}.wb-batch-row .product-picker{grid-area:product;display:block;min-width:0}.wb-batch-row .product-picker select{box-sizing:border-box;width:100%;min-width:0;min-height:42px}.wb-batch-row .remove{grid-area:remove;width:36px;height:36px;justify-self:end}.wb-batch-values{grid-area:values;display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:9px}.wb-batch-row .wb-batch-field{display:grid;min-width:0;gap:5px;margin:0!important;color:#38545d;font-size:12px!important;font-weight:700}.wb-batch-field>span{display:flex;align-items:center;justify-content:space-between;gap:3px;white-space:nowrap}.wb-batch-field small{color:#7d9095;font-size:10px;font-weight:500}.wb-batch-row .wb-batch-field input{box-sizing:border-box;width:100%;min-width:0;height:40px;padding:8px;border:1px solid #cbdadd;border-radius:8px;background:#fff;color:#203d46;font:inherit}.wb-batch-row .wb-batch-field.quantity-field input{text-align:center;font-size:16px;font-weight:700}.wb-batch-row>.note{grid-area:note;box-sizing:border-box;width:100%;min-width:0}.wb-batch-dialog .wb-batch-row .note{display:block}@media(max-width:640px){.wb-batch-dialog .wb-batch-row{grid-template-columns:minmax(0,1fr) 34px;gap:9px;padding:10px}.wb-batch-values{gap:7px}.wb-batch-row .wb-batch-field{font-size:11px!important}.wb-batch-row .wb-batch-field input{height:42px;padding:7px 5px;font-size:14px}.wb-batch-dialog .wb-batch-row .note{display:none}}';
  style.textContent += '@media(max-width:360px){.wb-batch-values{grid-template-columns:repeat(2,minmax(0,1fr))}.wb-batch-row .wb-batch-field{font-size:11px!important}}';
  style.textContent += '.wb-batch-dialog.wb-batch-in .wb-batch-row,.wb-batch-dialog.wb-batch-out .wb-batch-row{grid-template-columns:minmax(0,1fr) 38px!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .product-picker,.wb-batch-dialog.wb-batch-out .wb-batch-row .product-picker{grid-area:product!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .remove,.wb-batch-dialog.wb-batch-out .wb-batch-row .remove{grid-area:remove!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .wb-batch-values,.wb-batch-dialog.wb-batch-out .wb-batch-row .wb-batch-values{grid-area:values!important}.wb-batch-dialog.wb-batch-in .wb-batch-row>.note,.wb-batch-dialog.wb-batch-out .wb-batch-row>.note{grid-area:note!important}.wb-batch-dialog.wb-batch-in .wb-batch-row .wb-batch-field .quantity,.wb-batch-dialog.wb-batch-out .wb-batch-row .wb-batch-field .quantity,.wb-batch-dialog.wb-batch-in .wb-batch-row .wb-batch-field .weight,.wb-batch-dialog.wb-batch-out .wb-batch-row .wb-batch-field .weight,.wb-batch-dialog.wb-batch-in .wb-batch-row .wb-batch-field .volume,.wb-batch-dialog.wb-batch-out .wb-batch-row .wb-batch-field .volume{grid-column:auto!important;grid-row:auto!important}@media(max-width:640px){.wb-batch-dialog.wb-batch-in .wb-batch-row,.wb-batch-dialog.wb-batch-out .wb-batch-row{grid-template-columns:minmax(0,1fr) 34px!important}}';
  style.textContent += '.wb-batch-row .quantity{box-sizing:border-box;text-align:center!important;font-size:16px;font-weight:700;padding-left:4px!important;padding-right:4px!important}';
  style.textContent += '.wb-preview-total td,.wb-flow-report-total td{background:#edf6f5;color:#244851;font-weight:800}.wb-flow-report-total td{border-top:1px solid #bfd8d5}';
  document.head.append(style);
}

function showLogin() {
  document.getElementById('wb-login-gate')?.remove();
  const gate = document.createElement('div');
  gate.id = 'wb-login-gate';
  gate.className = 'wb-gate';
  gate.innerHTML = `<form class="wb-login-card"><div class="wb-login-brand"><span>▣</span>Ware<b>Boss</b></div><h1>登录仓库系统</h1><p>本机离线使用。001–005 均可登录，权限相同。</p><label>账号<input name="account" inputmode="numeric" autocomplete="username" placeholder="请输入账号，例如 001" required /></label><label>密码<input name="password" type="password" autocomplete="current-password" placeholder="请输入密码" required /></label><div class="wb-login-error" role="alert"></div><button type="submit">登录系统</button></form>`;
  gate.querySelector('form').addEventListener('submit', event => {
    event.preventDefault();
    const form = new FormData(event.currentTarget);
    const account = String(form.get('account') || '').trim();
    const password = String(form.get('password') || '');
    const error = gate.querySelector('.wb-login-error');
    if (!ACCOUNTS[account] || ACCOUNTS[account].password !== password) {
      error.textContent = '账号或密码不正确，请重试。';
      return;
    }
    localStorage.setItem(SESSION_KEY, account);
    gate.remove();
    installAccountChip();
  });
  document.body.append(gate);
  gate.querySelector('input')?.focus();
}

function installAccountChip() {
  const account = localStorage.getItem(SESSION_KEY);
  const header = document.querySelector('.header-right');
  if (!account || !ACCOUNTS[account] || !header || document.getElementById('wb-account-chip')) return;
  const chip = document.createElement('div');
  chip.id = 'wb-account-chip';
  chip.className = 'wb-account-chip';
  chip.innerHTML = `<span>${account} · ${ACCOUNTS[account].name}</span><button type="button">退出</button>`;
  chip.querySelector('button').addEventListener('click', logout);
  header.prepend(chip);
}

function logout() {
  localStorage.removeItem(SESSION_KEY);
  document.getElementById('wb-account-chip')?.remove();
  showLogin();
}

async function showClearDialog() {
  if (document.getElementById('wb-clear-overlay')) return;
  const partners = await createLocalApi()('/partners');
  const overlay = document.createElement('div');
  overlay.id = 'wb-clear-overlay';
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<section class="wb-clear-dialog" role="dialog" aria-modal="true" aria-labelledby="wb-clear-title"><h2 id="wb-clear-title">确认清理本机数据？</h2><p>可选择只清理某个客户，或清理全部数据。已下载的备份和 Excel 文件不会受影响。</p><label style="display:grid;gap:7px;margin-top:15px;font-weight:600;color:#38545d">清理范围<select class="customer" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"><option value="">全部本机数据</option>${partners.customers.map(item => `<option value="${textForHtml(item.id)}">仅清理：${textForHtml(item.name)}</option>`).join('')}</select></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="button">确认清理</button></div></section>`;
  const close = () => overlay.remove();
  overlay.addEventListener('click', event => { if (event.target === overlay) close(); });
  overlay.querySelector('.cancel').addEventListener('click', close);
  overlay.querySelector('.confirm').addEventListener('click', async event => {
    event.currentTarget.disabled = true;
    event.currentTarget.textContent = '清理中…';
    try { const customerId = overlay.querySelector('.customer').value; if (customerId) await createLocalApi().clearCustomerData(customerId); else await createLocalApi().clearState(); location.reload(); } catch (error) { window.alert(error.message || '清理失败，请重试。'); event.currentTarget.disabled = false; event.currentTarget.textContent = '确认清理'; }
  });
  document.body.append(overlay);
}

function downloadExcel(customerId = '') {
  createLocalApi().exportState().then(async backup => {
    const customer = backup.data.customers.find(item => item.id === customerId);
    const data = customer ? { ...backup.data, customers:[customer], products:backup.data.products.filter(item => item.customerId === customer.id), movements:backup.data.movements.filter(item => item.customerId === customer.id) } : backup.data;
    if (customer && !data.products.length) throw new Error('该客户暂无库存数据可导出');
    const { createMonthlyReport } = await loadExcelTemplate();
    const bytes = createMonthlyReport(data, { customerName:customer?.name, snapshotNote:customer ? `客户：${customer.name}` : '' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(new Blob([bytes], { type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    link.download = `wareboss-${customer ? `${customer.name}-` : ''}${new Date().toISOString().slice(0, 10)}-月度库存报表.xlsx`;
    link.click();
    URL.revokeObjectURL(link.href);
  }).catch(() => window.alert('Excel 导出失败，请稍后重试。'));
}

async function showCustomerExportDialog() {
  const partners = await createLocalApi()('/partners');
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>导出客户月报</h2><p>请选择需要导出的客户。Excel 仅包含该客户的库存和出入库明细。</p><select class="customer" style="width:100%;margin-top:12px;border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"><option value="">请选择客户</option>${partners.customers.map(item => `<option value="${textForHtml(item.id)}">${textForHtml(item.name)}</option>`).join('')}</select><label style="display:grid;gap:7px;margin-top:12px;font-weight:600;color:#38545d">没有客户？直接填写客户名称<input class="customer-name" placeholder="旧数据会归属到此客户" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"/></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="button">导出 Excel</button></div></section>`;
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  overlay.querySelector('.confirm').addEventListener('click', async () => { let customerId = overlay.querySelector('.customer').value; const name = overlay.querySelector('.customer-name').value.trim(); try { if (name) { const customer = await createLocalApi()('/partners', { method:'POST', body:JSON.stringify({ type:'customer', name }) }); await createLocalApi().assignUnassignedCustomer(customer.id); customerId = customer.id; } if (!customerId) throw new Error('请选择或填写客户。'); downloadExcel(customerId); overlay.remove(); } catch (error) { window.alert(error.message || '无法导出月报。'); } });
  document.body.append(overlay);
}

async function downloadReportSnapshot(snapshot) {
  try {
    const { createMonthlyReport } = await loadExcelTemplate();
    const bytes = createMonthlyReport(snapshot.data, { customerName:snapshot.customerName || snapshot.data?.customers?.[0]?.name, reportDate:snapshot.reportMonth ? `${snapshot.reportMonth}-01` : snapshot.createdAt, snapshotNote:snapshot.note });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(new Blob([bytes], { type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    link.download = `wareboss-${snapshot.createdAt.slice(0, 10)}-月报快照.xlsx`;
    link.click();
    URL.revokeObjectURL(link.href);
  } catch (error) { window.alert(error.message || 'Excel 导出失败，请稍后重试。'); }
}

const textForHtml = value => String(value || '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
const measurementText = value => value == null || value === '' ? '' : textForHtml(String(value));
const sumMeasurements = (items, key) => {
  const values = items.map(item => item[key]).filter(value => value != null && String(value).trim() !== '' && Number.isFinite(Number(value))).map(Number);
  return values.length ? values.reduce((sum, value) => sum + value, 0) : null;
};
const measurementTotalText = (items, key) => {
  const total = sumMeasurements(items, key);
  return total == null ? '' : textForHtml(new Intl.NumberFormat('zh-CN', { maximumFractionDigits:6 }).format(total));
};
const stockMeasurementTotalText = (rows, key) => {
  const values = rows.map(row => {
    const unitValue = row.product?.[key];
    return unitValue == null || String(unitValue).trim() === '' || !Number.isFinite(Number(unitValue)) ? null : Number(unitValue) * Number(row.closing || 0);
  }).filter(value => value != null);
  return values.length ? textForHtml(new Intl.NumberFormat('zh-CN', { maximumFractionDigits:6 }).format(values.reduce((sum, value) => sum + value, 0))) : '';
};
function syncUnitMeasurements(product, quantity, weightInput, volumeInput, clearMissing = false) {
  const amount = Number(quantity);
  for (const [key, input] of [['weight', weightInput], ['volume', volumeInput]]) {
    const unitValue = product?.[key];
    const available = unitValue != null && String(unitValue).trim() !== '' && Number.isFinite(Number(unitValue));
    input.readOnly = false;
    input.placeholder = available ? '单件值 × 数量' : '可留空';
    const hint = input.closest('label')?.querySelector('small');
    if (hint) hint.textContent = available ? '' : '选填';
    if (available && Number.isFinite(amount)) input.value = String(Number((Number(unitValue) * amount).toFixed(6)));
    else if (clearMissing) input.value = '';
  }
}
function reportRows(snapshot) {
  const products = [...(snapshot.data?.products || [])];
  const movements = snapshot.data?.movements || [];
  return products.map(product => {
    const items = movements.filter(item => item.productId === product.id);
    const inbound = items.filter(item => item.type === 'in').reduce((sum, item) => sum + Number(item.quantity || 0), 0);
    const outbound = items.filter(item => item.type === 'out').reduce((sum, item) => sum + Number(item.quantity || 0), 0);
    const closing = Number(product.stock || 0);
    const opening = Number.isFinite(Number(product.openingStock)) && Math.abs(Number(product.openingStock) + inbound - outbound - closing) < 0.000001 ? Number(product.openingStock) : closing - inbound + outbound;
    return { product, inbound, outbound, opening, closing };
  });
}

function showReportPreview(snapshot) {
  const rows = reportRows(snapshot);
  const movements = snapshot.data?.movements || [];
  const inbound = rows.reduce((sum, row) => sum + row.inbound, 0);
  const outbound = rows.reduce((sum, row) => sum + row.outbound, 0);
  const stock = rows.reduce((sum, row) => sum + row.closing, 0);
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<section class="wb-report-preview" role="dialog" aria-modal="true"><header class="wb-preview-head"><div><h2>月报在线查看</h2><p>${new Date(snapshot.createdAt).toLocaleString('zh-CN', { hour12:false })} · 快照编号 ${textForHtml(snapshot.id)}</p></div><button class="wb-preview-close" type="button" aria-label="关闭">×</button></header><div class="wb-preview-body"><p class="wb-preview-note">备注：${textForHtml(snapshot.note || '未填写备注')}</p><div class="wb-preview-metrics"><div><span>商品种类</span><b>${rows.length}</b></div><div><span>入库数量</span><b>${inbound}</b></div><div><span>出库数量</span><b>${outbound}</b></div><div><span>当前结存</span><b>${stock}</b></div></div><div class="wb-preview-section"><h3>月报主表</h3><div class="table-wrap"><table class="wb-preview-table"><thead><tr><th>系列</th><th>型号</th><th>规格</th><th>期初</th><th>入库</th><th>出库</th><th>结存</th><th>备注</th></tr></thead><tbody>${rows.map(({product, opening, inbound:inQty, outbound:outQty, closing}) => `<tr><td>${textForHtml(product.category)}</td><td>${textForHtml(product.sku || product.name)}</td><td>${textForHtml(product.spec)}</td><td class="num">${opening}</td><td class="num">${inQty}</td><td class="num">${outQty}</td><td class="num">${closing}</td><td class="note">${textForHtml(product.remark || '—')}</td></tr>`).join('')}</tbody></table></div></div><div class="wb-preview-section"><h3>出入库明细</h3><div class="table-wrap"><table class="wb-preview-table"><thead><tr><th>时间</th><th>类型</th><th>商品</th><th>数量</th><th>往来单位</th><th>经办人</th><th>备注</th></tr></thead><tbody>${movements.map(item => `<tr><td>${textForHtml(item.createdAt)}</td><td>${item.type === 'in' ? '入库' : '出库'}</td><td>${textForHtml(item.productName)}</td><td class="num">${Number(item.quantity || 0)}</td><td>${textForHtml(item.partner)}</td><td>${textForHtml(item.operator)}</td><td class="note">${textForHtml(item.note || '—')}</td></tr>`).join('') || '<tr><td colspan="7">暂无出入库明细</td></tr>'}</tbody></table></div></div><div class="wb-preview-actions"><button class="secondary close" type="button">关闭</button><button class="primary export" type="button">导出 Excel</button></div></div></section>`;
  const reportTables = overlay.querySelectorAll('.wb-preview-table');
  const stockTable = reportTables[0];
  if (stockTable) {
    const headerCells = stockTable.querySelectorAll('thead th');
    const remarkHeader = headerCells[headerCells.length - 1];
    ['重量 kg', '体积 m³'].forEach(title => { const th = document.createElement('th'); th.textContent = title; remarkHeader.before(th); });
    stockTable.querySelectorAll('tbody tr').forEach((row, index) => {
      const product = rows[index]?.product;
      if (!product) return;
      const weight = document.createElement('td'); weight.textContent = product.weight ?? '';
      const volume = document.createElement('td'); volume.textContent = product.volume ?? '';
      row.cells[row.cells.length - 1]?.before(weight, volume);
    });
      const totalRow = document.createElement('tr');
    totalRow.className = 'wb-preview-total';
    totalRow.innerHTML = `<td colspan="3">合计</td><td class="num">${rows.reduce((sum, row) => sum + row.opening, 0)}</td><td class="num">${inbound}</td><td class="num">${outbound}</td><td class="num">${stock}</td><td class="num">${stockMeasurementTotalText(rows, 'weight')}</td><td class="num">${stockMeasurementTotalText(rows, 'volume')}</td><td></td>`;
    stockTable.tBodies[0]?.append(totalRow);
  }
  const detailTable = reportTables[1];
  if (detailTable) {
    const quantityHeader = detailTable.querySelectorAll('thead th')[3];
    const weightHeader = document.createElement('th'); weightHeader.textContent = '重量 kg';
    const volumeHeader = document.createElement('th'); volumeHeader.textContent = '体积 m³';
    quantityHeader?.after(weightHeader, volumeHeader);
    detailTable.querySelectorAll('tbody tr').forEach((row, index) => {
      const movement = movements[index];
      if (!movement) return;
      const weight = document.createElement('td'); weight.textContent = movement.weight ?? '';
      const volume = document.createElement('td'); volume.textContent = movement.volume ?? '';
      row.cells[3]?.after(weight, volume);
    });
    detailTable.querySelector('tbody td[colspan]')?.setAttribute('colspan', '9');
    for (const [type, title] of [['in','入库合计'], ['out','出库合计']]) {
      const items = movements.filter(item => item.type === type);
      const totalRow = document.createElement('tr');
      totalRow.className = 'wb-preview-total';
      totalRow.innerHTML = `<td colspan="3">${title}</td><td class="num">${items.reduce((sum, item) => sum + Number(item.quantity || 0), 0)}</td><td class="num">${measurementTotalText(items, 'weight')}</td><td class="num">${measurementTotalText(items, 'volume')}</td><td colspan="3"></td>`;
      detailTable.tBodies[0]?.append(totalRow);
    }
  }
  const close = () => overlay.remove();
  overlay.querySelector('.wb-preview-close').addEventListener('click', close);
  overlay.querySelector('.close').addEventListener('click', close);
  overlay.querySelector('.export').addEventListener('click', () => downloadReportSnapshot(snapshot));
  document.body.append(overlay);
}

async function showCustomerReportsDialog(initialCustomerId = '') {
  const [partners, reports] = await Promise.all([createLocalApi()('/partners'), createLocalApi().listReportSnapshots()]);
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<section class="wb-clear-dialog" role="dialog" aria-modal="true" style="max-height:82vh;overflow:auto"><h2>客户月报</h2><p>月报生成后会保存在本机。选择客户即可在线查看历史快照，无需重新导出。</p><label style="display:grid;gap:7px;margin-top:15px;font-weight:600;color:#38545d">查看客户<select class="customer" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"><option value="">全部客户</option>${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}</select></label><div class="wb-report-list" style="margin-top:14px"></div><div class="wb-clear-actions"><button class="cancel" type="button">关闭</button></div></section>`;
  const customerSelect = overlay.querySelector('.customer');
  if ([...customerSelect.options].some(option => option.value === initialCustomerId)) customerSelect.value = initialCustomerId;
  const monthLabel = document.createElement('label');
  monthLabel.style.cssText = 'display:grid;gap:7px;margin-top:12px;font-weight:600;color:#38545d';
  monthLabel.innerHTML = '查看月份<select class="month" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"><option value="">最近月份</option><option value="all">全部月份</option></select>';
  customerSelect.closest('label').after(monthLabel);
  const monthSelect = monthLabel.querySelector('.month');
  const list = overlay.querySelector('.wb-report-list');
  const reportCustomer = report => report.data?.customers?.[0] || partners.customers.find(customer => String(report.note || '').includes(customer.name)) || {};
  const render = () => {
    const selectedCustomerId = customerSelect.value;
    const matched = reports.filter(report => !selectedCustomerId || reportCustomer(report).id === selectedCustomerId);
    list.innerHTML = matched.map(report => {
      const customer = reportCustomer(report);
      return `<div class="wb-report-row" data-report-id="${textForHtml(report.id)}"><b>${textForHtml(customer.name || '未指定客户')} · ${new Date(report.createdAt).toLocaleString('zh-CN', { hour12:false })}</b><span>${report.data?.products?.length || 0} 个商品 · ${textForHtml(report.note || '未填写备注')}</span><button type="button" class="secondary view">在线查看</button><button type="button" class="secondary export">导出 Excel</button></div>`;
    }).join('') || '<p class="empty">该客户尚未生成月报。</p>';
    list.querySelectorAll('.wb-report-row').forEach(row => {
      const report = reports.find(item => item.id === row.dataset.reportId);
      row.querySelector('.view').addEventListener('click', () => showReportPreview(report));
      row.querySelector('.export').addEventListener('click', () => downloadReportSnapshot(report));
    });
  };
  const renderGrouped = () => {
    const selectedCustomerId = customerSelect.value;
    const byCustomer = reports.filter(report => !selectedCustomerId || reportCustomer(report).id === selectedCustomerId);
    const months = [...new Set(byCustomer.map(reportMonthOf).filter(Boolean))].sort().reverse();
    const previousMonth = monthSelect.value;
    monthSelect.innerHTML = `<option value="">最近月份${months[0] ? `（${months[0]}）` : ''}</option><option value="all">全部月份</option>${months.map(month => `<option value="${month}">${month}</option>`).join('')}`;
    if (previousMonth && [...monthSelect.options].some(option => option.value === previousMonth)) monthSelect.value = previousMonth;
    const targetMonth = monthSelect.value === 'all' ? '' : (monthSelect.value || months[0] || '');
    const matched = byCustomer.filter(report => !targetMonth || reportMonthOf(report) === targetMonth);
    const groups = new Map();
    matched.forEach(report => { const month = reportMonthOf(report) || '未标记月份'; groups.set(month, [...(groups.get(month) || []), report]); });
    list.innerHTML = [...groups.entries()].map(([month, rows], index) => `<details style="margin-top:10px;border:1px solid #e2ecec;border-radius:10px;background:#fbfdfd;overflow:hidden" ${index === 0 ? 'open' : ''}><summary style="display:flex;justify-content:space-between;align-items:center;padding:11px 12px;color:#28515a;cursor:pointer;font-weight:700"><span>${textForHtml(month)} 月报</span><small style="color:#72878c;font-weight:600">${rows.length} 份</small></summary><div style="padding:0 12px">${rows.map(report => { const customer = reportCustomer(report); return `<div class="wb-report-row" data-report-id="${textForHtml(report.id)}"><b>${textForHtml(customer.name || '未指定客户')} · ${new Date(report.createdAt).toLocaleString('zh-CN', { hour12:false })}</b><span>${report.data?.products?.length || 0} 个商品 · ${textForHtml(report.note || '未填写备注')}</span><button type="button" class="secondary view">在线查看</button><button type="button" class="secondary export">导出 Excel</button></div>`; }).join('')}</div></details>`).join('') || '<p class="empty">该客户尚未生成月报。</p>';
    list.querySelectorAll('.wb-report-row').forEach(row => {
      const report = reports.find(item => item.id === row.dataset.reportId);
      row.querySelector('.view').addEventListener('click', () => showReportPreview(report));
      row.querySelector('.export').addEventListener('click', () => downloadReportSnapshot(report));
    });
  };
  customerSelect.addEventListener('change', () => { monthSelect.value = ''; renderGrouped(); });
  monthSelect.addEventListener('change', renderGrouped);
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  renderGrouped();
  document.body.append(overlay);
}

function renderReportSnapshots(card) {
  createLocalApi().listReportSnapshots().then(reports => {
    const list = card.querySelector('.wb-report-list');
    if (!reports.length) { list.innerHTML = '<span>尚未生成月报快照。</span>'; return; }
    list.innerHTML = reports.map(report => `<div class="wb-report-row" data-report-id="${textForHtml(report.id)}"><b>${textForHtml(reportMonthOf(report) || '未标记')} 月报 · ${new Date(report.createdAt).toLocaleString('zh-CN', { hour12:false })}</b><span>${textForHtml(report.note || '未填写备注')} · ${report.data?.products?.length || 0} 个商品</span><button type="button" class="secondary view">在线查看</button><button type="button" class="secondary export">导出 Excel</button><button type="button" class="remove">删除</button></div>`).join('');
    list.querySelectorAll('.wb-report-row').forEach(row => {
      const report = reports.find(item => item.id === row.dataset.reportId);
      row.querySelector('.view').addEventListener('click', () => showReportPreview(report));
      row.querySelector('.export').addEventListener('click', () => downloadReportSnapshot(report));
      row.querySelector('.remove').addEventListener('click', () => showDeleteReportDialog(report, card));
    });
  });
}

function showDeleteReportDialog(report, card) {
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = '<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>删除月报快照？</h2><p>删除后将无法从本机导出这份历史快照，已下载的 Excel 文件不会受影响。</p><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="button">确认删除</button></div></section>';
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  overlay.querySelector('.confirm').addEventListener('click', async event => {
    event.currentTarget.disabled = true;
    try { await createLocalApi().deleteReportSnapshot(report.id); overlay.remove(); renderReportSnapshots(card); } catch (_) { event.currentTarget.disabled = false; }
  });
  document.body.append(overlay);
}

async function showCreateReportDialog(card) {
  const [partners, backup] = await Promise.all([createLocalApi()('/partners'), createLocalApi().exportState()]);
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>生成客户月报快照</h2><p>选择客户后，将冻结该客户当前的商品、出入库和结存数据。</p><label style="display:grid;gap:7px;margin-top:15px;font-weight:600;color:#38545d">客户<select class="customer" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"><option value="">请选择客户</option>${partners.customers.map(item => `<option value="${textForHtml(item.id)}">${textForHtml(item.name)}</option>`).join('')}</select></label><label style="display:grid;gap:7px;margin-top:15px;font-weight:600;color:#38545d">备注（可选）<textarea rows="3" maxlength="120" placeholder="例如：10 月盘点后月报" style="resize:vertical;border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"></textarea></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="button">确认生成</button></div></section>`;
  const reportMonthField = document.createElement('label');
  reportMonthField.style.cssText = 'display:grid;gap:7px;margin-top:12px;font-weight:600;color:#38545d';
  reportMonthField.innerHTML = `账期月份<input class="report-month" type="month" value="${new Date().toISOString().slice(0, 7)}" required style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"/>`;
  overlay.querySelector('.customer').closest('label').after(reportMonthField);
  const customerNameField = document.createElement('label');
  customerNameField.style.cssText = 'display:grid;gap:7px;margin-top:12px;font-weight:600;color:#38545d';
  customerNameField.innerHTML = '没有客户？直接填写客户名称<input class="customer-name" placeholder="旧数据会归属到此客户" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"/>';
  reportMonthField.after(customerNameField);
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  overlay.querySelector('.confirm').addEventListener('click', async event => {
    const customerName = overlay.querySelector('.customer-name').value.trim();
    if (!customerName) return;
    event.stopImmediatePropagation();
    event.currentTarget.disabled = true;
    event.currentTarget.textContent = '生成中…';
    try {
      const api = createLocalApi();
      const customer = await api('/partners', { method:'POST', body:JSON.stringify({ type:'customer', name:customerName }) });
      await api.assignUnassignedCustomer(customer.id);
      const current = await api.exportState();
      const data = current.data, reportData = { ...data, customers:[customer], products:data.products.filter(item => item.customerId === customer.id), movements:data.movements.filter(item => item.customerId === customer.id) };
      if (!reportData.products.length) throw new Error('该客户暂无库存数据，无法生成月报');
      const note = overlay.querySelector('textarea').value.trim(), reportMonth = overlay.querySelector('.report-month').value;
      if (!reportMonth) throw new Error('请选择账期月份');
      const snapshot = await saveCustomerReport(api, customer, reportData, note, reportMonth);
      if (!snapshot) { event.currentTarget.disabled = false; event.currentTarget.textContent = '确认生成'; return; }
      overlay.remove(); if (card) renderReportSnapshots(card); showReportReadyDialog(snapshot);
    } catch (error) { window.alert(error.message || '生成失败，请重试。'); event.currentTarget.disabled = false; event.currentTarget.textContent = '确认生成'; }
  }, true);
  overlay.querySelector('.confirm').addEventListener('click', async event => {
    event.currentTarget.disabled = true;
    event.currentTarget.textContent = '生成中…';
    try { const customer = partners.customers.find(item => item.id === overlay.querySelector('.customer').value); if (!customer) throw new Error('请选择客户'); const data = backup.data; const reportData = { ...data, customers:[customer], products:data.products.filter(item => item.customerId === customer.id), movements:data.movements.filter(item => item.customerId === customer.id) }; if (!reportData.products.length) throw new Error('该客户暂无库存数据，无法生成月报'); const note = overlay.querySelector('textarea').value.trim(), reportMonth = overlay.querySelector('.report-month').value; if (!reportMonth) throw new Error('请选择账期月份'); const snapshot = await saveCustomerReport(createLocalApi(), customer, reportData, note, reportMonth); if (!snapshot) { event.currentTarget.disabled = false; event.currentTarget.textContent = '确认生成'; return; } overlay.remove(); if (card) renderReportSnapshots(card); showReportReadyDialog(snapshot); } catch (error) { window.alert(error.message || '生成失败，请重试。'); event.currentTarget.disabled = false; event.currentTarget.textContent = '确认生成'; }
  });
  document.body.append(overlay);
}

function showReportReadyDialog(snapshot) {
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = '<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>月报快照已生成</h2><p>当前数据已冻结为一份本机快照。现在可以直接导出 Excel，之后也可在“数据备份”中再次导出。</p><div class="wb-clear-actions"><button class="cancel" type="button">稍后导出</button><button class="confirm" type="button">导出 Excel</button></div></section>';
  overlay.querySelector('p').textContent = '当前数据已冻结为本机月报快照。即使现在不导出，也可在“更多 → 客户月报”中随时在线查看或导出。';
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  overlay.querySelector('.confirm').addEventListener('click', () => { downloadReportSnapshot(snapshot); overlay.remove(); });
  document.body.append(overlay);
}

function installReportSnapshotActions() {
  const grid = document.querySelector('.backup-page .backup-grid');
  if (!grid || document.getElementById('wb-report-card')) return;
  const card = document.createElement('article');
  card.id = 'wb-report-card';
  card.className = 'panel backup-card wb-report-card';
  card.innerHTML = '<h3>月报快照</h3><p>生成后冻结当前库存数据，之后可随时导出 Excel 月报。</p><button class="primary" type="button">生成月报快照</button><div class="wb-report-list"></div>';
  card.querySelector('.primary').addEventListener('click', () => showCreateReportDialog(card));
  grid.prepend(card);
  renderReportSnapshots(card);
}

function assignCustomerOwnership(state, customer) {
  const data = JSON.parse(JSON.stringify(state));
  data.customers = [customer];
  data.products = data.products.map(product => ({ ...product, customerId:customer.id, customerName:customer.name }));
  data.movements = data.movements.map(item => ({ ...item, customerId:customer.id, customerName:customer.name }));
  return data;
}

async function showExcelImportDialog(candidate, fixedCustomer = null) {
  const partnerState = await createLocalApi()('/partners');
  const options = partnerState.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('');
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>确认导入 Excel 月报？</h2><p>已识别工作表“${candidate.summary.sheetName}”：${candidate.summary.series?.length || 0} 个商品系列、${candidate.summary.productCount} 个型号、${candidate.summary.inboundCount} 条入库汇总、${candidate.summary.outboundCount} 条出库汇总。导入后会保留每个型号所属系列，并全部归属到所选客户。</p><label style="display:grid;gap:7px;margin-top:15px;font-weight:600;color:#38545d">库存归属客户<select class="wb-import-customer" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"><option value="">${options ? '请选择已有客户' : '暂无客户，请填写新客户'}</option>${options}</select></label><label style="display:grid;gap:7px;margin-top:12px;font-weight:600;color:#38545d">或新建客户<input class="wb-import-customer-name" placeholder="填写客户名称后将自动创建" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"/></label><div class="wb-clear-actions"><button class="cancel" type="button">返回</button><button class="confirm" type="button">确认导入</button></div></section>`;
  const close = () => overlay.remove();
  if (fixedCustomer) {
    const customerSelect = overlay.querySelector('.wb-import-customer');
    const customerName = overlay.querySelector('.wb-import-customer-name');
    customerSelect.value = fixedCustomer.id;
    customerSelect.disabled = true;
    customerName.disabled = true;
    customerName.placeholder = `已指定：${fixedCustomer.name}`;
    overlay.querySelector('p')?.insertAdjacentText('beforeend', ` 本次将覆盖“${fixedCustomer.name}”现有数据，其他客户不受影响。`);
  }
  overlay.querySelector('.cancel').addEventListener('click', close);
  overlay.querySelector('.confirm').addEventListener('click', async event => {
    event.currentTarget.disabled = true;
    event.currentTarget.textContent = '导入中…';
    const customerId = overlay.querySelector('.wb-import-customer').value;
    const customerName = overlay.querySelector('.wb-import-customer-name').value.trim();
    try {
      let customer = fixedCustomer || partnerState.customers.find(item => item.id === customerId);
      if (customerName) customer = await createLocalApi()('/partners', { method:'POST', body:JSON.stringify({ type:'customer', name:customerName }) });
      if (!customer) throw new Error('请先选择或填写库存归属客户');
      await createLocalApi().importCustomerState(assignCustomerOwnership(candidate.state, customer), customer.id);
      location.reload();
    } catch (error) { window.alert(error.message || '导入失败，请重试。'); event.currentTarget.disabled = false; event.currentTarget.textContent = '确认导入'; }
  });
  document.body.append(overlay);
}

function chooseInitializationFile(fixedCustomer = null) {
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = '.xls,.xlsx,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  input.addEventListener('change', async () => {
    const file = input.files?.[0];
    input.remove();
    if (!file) return;
    try { const { parseMonthlyReport } = await loadExcelTemplate(); await showExcelImportDialog(parseMonthlyReport(await file.arrayBuffer()), fixedCustomer); } catch (error) { window.alert(error.message || 'Excel 模板解析失败。'); }
  }, { once:true });
  input.click();
}

function showInitializationFileDialog() {
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = '<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>初始化本机数据</h2><p>选择系统兼容的 Excel 月报后，将建立商品、期初、入库、出库和结存数据。文件会先校验，确认导入前不会修改当前数据。</p><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="button">选择 Excel 月报</button></div></section>';
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  overlay.querySelector('.confirm').addEventListener('click', () => { overlay.remove(); chooseInitializationFile(); });
  document.body.append(overlay);
}

async function showInitializeDialog(options = {}) {
  try {
    const title = options.title || '初始化客户数据';
    const description = options.description || '请先选择库存归属客户。稍后导入的 Excel 只会替换该客户的商品和出入库流水，其他客户的数据不会改变。';
    const partners = await createLocalApi()('/partners');
    const overlay = document.createElement('div');
    overlay.className = 'wb-clear-overlay';
    overlay.innerHTML = `<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>初始化客户数据</h2><p>请先选择库存归属客户。稍后导入的 Excel 只会替换该客户的商品和出入库流水，其他客户的数据不会改变。</p><label style="display:grid;gap:7px;margin-top:15px;font-weight:600;color:#38545d">归属客户<select class="wb-init-customer" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"><option value="">请选择客户</option>${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}</select></label><label style="display:grid;gap:7px;margin-top:12px;font-weight:600;color:#38545d">或新建客户<input class="wb-init-customer-name" placeholder="填写客户名称后自动创建" style="border:1px solid #cbdadd;border-radius:8px;padding:9px;font:inherit"/></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="button">下一步：选择 Excel</button></div></section>`;
    overlay.querySelector('h2').textContent = title;
    overlay.querySelector('p').textContent = description;
    overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
    overlay.querySelector('.confirm').addEventListener('click', async event => {
      const customerId = overlay.querySelector('.wb-init-customer').value;
      const customerName = overlay.querySelector('.wb-init-customer-name').value.trim();
      event.currentTarget.disabled = true;
      try {
        let customer = partners.customers.find(item => item.id === customerId);
        if (customerName) customer = await createLocalApi()('/partners', { method:'POST', body:JSON.stringify({ type:'customer', name:customerName }) });
        if (!customer) throw new Error('请先选择或填写归属客户');
        overlay.remove();
        chooseInitializationFile(customer);
      } catch (error) {
        window.alert(error.message || '无法选择客户，请重试。');
        event.currentTarget.disabled = false;
      }
    });
    document.body.append(overlay);
  } catch (error) { window.alert(error.message || '无法读取客户列表，请重试。'); }
}

function showExcelImportCustomerDialog() {
  return showInitializeDialog({
    title:'导入客户月报',
    description:'请先选择本次 Excel 月报归属的客户。导入只会替换该客户的商品与出入库流水，其他客户数据不会改变。'
  });
}

function installMoreInitialization() {
  const sheet = document.querySelector('.more-sheet');
  if (!sheet || document.getElementById('wb-init-menu')) return;
  const button = document.createElement('button');
  button.id = 'wb-init-menu';
  button.type = 'button';
  button.innerHTML = '<i>⇅</i><span>初始化数据</span><b>›</b>';
  button.addEventListener('click', showInitializeDialog);
  sheet.prepend(button);
}

function installMoreReportGenerator() {
  const sheet = document.querySelector('.more-sheet');
  if (!sheet || document.getElementById('wb-report-menu')) return;
  const button = document.createElement('button');
  button.id = 'wb-report-menu';
  button.type = 'button';
  button.innerHTML = '<i>▤</i><span>生成月报</span><b>›</b>';
  button.addEventListener('click', () => showCreateReportDialog(null));
  sheet.prepend(button);
}

function installMoreLogout() {
  const sheet = document.querySelector('.more-sheet');
  if (!sheet || document.getElementById('wb-logout-menu')) return;
  const button = document.createElement('button');
  button.id = 'wb-logout-menu';
  button.className = 'wb-logout-menu';
  button.type = 'button';
  button.innerHTML = '<i>↪</i><span>退出登录</span><b>›</b>';
  button.addEventListener('click', logout);
  sheet.append(button);
}

function installExcelActions() {
  const grid = document.querySelector('.backup-page .backup-grid');
  if (!grid || document.getElementById('wb-excel-card')) return;
  const card = document.createElement('article');
  card.id = 'wb-excel-card';
  card.className = 'panel backup-card wb-excel-card';
  card.innerHTML = `<h3>Excel 月报模板</h3><p>支持 .xls、.xlsx；使用“系列、型号、规格、期初、入库、出库、结存、备注”模板导入或导出。</p><input type="file" accept=".xls,.xlsx,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden/><button class="primary" type="button">导出 Excel 月报</button><button class="secondary import-button" type="button">导入 Excel 月报</button>`;
  const [fileInput, exportButton, importButton] = card.querySelectorAll('input,button');
  exportButton.addEventListener('click', () => showCustomerExportDialog().catch(error => window.alert(error.message || '无法打开客户列表。')));
  importButton.addEventListener('click', showExcelImportCustomerDialog);
  fileInput.addEventListener('change', async () => {
    const file = fileInput.files?.[0];
    fileInput.value = '';
    if (!file) return;
    try { const { parseMonthlyReport } = await loadExcelTemplate(); await showExcelImportDialog(parseMonthlyReport(await file.arrayBuffer())); } catch (error) { window.alert(error.message || 'Excel 模板解析失败。'); }
  });
  grid.prepend(card);
}

let latestFlowKey = '';
let loadingFlowStats = false;
let dashboardCustomerId = '';
let loadingDashboardCustomerScope = false;
function installDashboardCustomerScope() {
  const dashboard = document.querySelector('.dashboard');
  const welcome = dashboard?.querySelector('.welcome');
  if (!dashboard || !welcome || document.getElementById('wb-dashboard-customer') || loadingDashboardCustomerScope) return;
  loadingDashboardCustomerScope = true;
  createLocalApi()('/partners').then(partners => {
    if (!partners.customers.length) return;
    const scope = document.createElement('label');
    scope.className = 'wb-dashboard-scope';
    scope.textContent = '统计范围';
    const select = document.createElement('select');
    select.id = 'wb-dashboard-customer';
    select.className = 'wb-customer-filter';
    select.innerHTML = `<option value="">全部客户汇总</option>${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}`;
    select.value = dashboardCustomerId;
    select.addEventListener('change', () => { dashboardCustomerId = select.value; latestFlowKey = ''; installHomeFlowStats(); refreshDashboardCustomerStats(dashboard); });
    scope.append(select);
    welcome.querySelector('.welcome-action')?.prepend(scope);
    refreshDashboardCustomerStats(dashboard);
  }).finally(() => { loadingDashboardCustomerScope = false; });
}
const reportCustomerId = report => report.customerId || report.data?.customers?.[0]?.id || '';
const reportTime = value => Date.parse(String(value || '').replace(' ', 'T').replaceAll('/', '-'));
function latestReportForCustomer(data, customerId) {
  return data.reports.filter(report => reportCustomerId(report) === customerId).sort((left, right) => reportTime(right.periodEnd || right.createdAt) - reportTime(left.periodEnd || left.createdAt))[0] || null;
}
function periodStartForCustomer(data, customerId) {
  const report = latestReportForCustomer(data, customerId);
  return report?.periodEnd || report?.createdAt || '';
}
function currentPeriodMovements(data, customerId = '') {
  return data.movements.filter(item => {
    if (customerId && item.customerId !== customerId) return false;
    const report = latestReportForCustomer(data, item.customerId);
    if (!report) return true;
    const closedMovementIds = new Set(report.closedMovementIds || []);
    if (closedMovementIds.size) return !closedMovementIds.has(item.id);
    const periodStart = report.periodEnd || report.createdAt;
    return reportTime(item.createdAt) > reportTime(periodStart);
  });
}
function refreshDashboardCustomerStats(dashboard) {
  createLocalApi().exportState().then(backup => {
    const data = backup.data, products = data.products.filter(item => !dashboardCustomerId || item.customerId === dashboardCustomerId), movements = currentPeriodMovements(data, dashboardCustomerId);
    const stats = dashboard.querySelectorAll('.stats article strong');
    if (stats.length >= 4) {
      stats[0].textContent = products.length; stats[1].textContent = products.reduce((sum, item) => sum + Number(item.stock || 0), 0); stats[2].textContent = `¥${movements.filter(item => item.type === 'in').reduce((sum, item) => sum + Number(item.amount || 0), 0)}`; stats[3].textContent = `¥${movements.filter(item => item.type === 'out').reduce((sum, item) => sum + Number(item.amount || 0), 0)}`;
      const cards = dashboard.querySelectorAll('.stats article');
      cards[1]?.querySelector('span') && (cards[1].querySelector('span').textContent = '当期结余'); cards[1]?.querySelector('small') && (cards[1].querySelector('small').textContent = '承接上期结余');
      cards[2]?.querySelector('span') && (cards[2].querySelector('span').textContent = '当期入库金额'); cards[3]?.querySelector('span') && (cards[3].querySelector('span').textContent = '当期出库金额');
      cards[2]?.querySelector('small') && (cards[2].querySelector('small').textContent = '月结后累计'); cards[3]?.querySelector('small') && (cards[3].querySelector('small').textContent = '月结后累计');
    }
  });
}
function installHomeFlowStats() {
  const dashboard = document.querySelector('.dashboard');
  const welcome = dashboard?.querySelector('.welcome');
  if (!dashboard || !welcome) return;
  let card = document.getElementById('wb-flow-summary');
  if (!card) {
    card = document.createElement('section');
    card.id = 'wb-flow-summary';
    card.className = 'wb-flow-summary';
    card.innerHTML = '<h3>库存汇总</h3><table><thead><tr><th>入库</th><th>出库</th><th>结存</th></tr></thead><tbody><tr><td class="in">0</td><td class="out">0</td><td class="stock">0</td></tr></tbody></table>';
    welcome.insertAdjacentElement('afterend', card);
  }
  if (loadingFlowStats) return;
  loadingFlowStats = true;
  createLocalApi().exportState().then(backup => {
    const data = backup.data;
    const movements = currentPeriodMovements(data, dashboardCustomerId);
    const products = data.products.filter(item => !dashboardCustomerId || item.customerId === dashboardCustomerId);
    const inbound = movements.filter(item => item.type === 'in').reduce((sum, item) => sum + Number(item.quantity || 0), 0);
    const outbound = movements.filter(item => item.type === 'out').reduce((sum, item) => sum + Number(item.quantity || 0), 0);
    const stock = products.reduce((sum, item) => sum + Number(item.stock || 0), 0);
    const key = `${inbound}/${outbound}/${stock}`;
    const periodStart = dashboardCustomerId ? periodStartForCustomer(data, dashboardCustomerId) : '';
    card.querySelector('h3').textContent = dashboardCustomerId ? `当前客户 · ${periodStart ? `${String(periodStart).slice(0, 10)} 月结后，期初承接上期结余` : '尚未月结'}库存汇总` : '全部客户 · 分客户当前账期库存汇总';
    latestFlowKey = key;
    const cells = card.querySelectorAll('tbody td');
    cells[0].textContent = inbound;
    cells[1].textContent = outbound;
    cells[2].textContent = stock;
  }).finally(() => { loadingFlowStats = false; });
}

function showBatchConfirm(summary, onConfirm) {
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  const measurementSummary = summary.items.map(item => [item.weight !== '' && item.weight != null ? `重量 ${measurementText(item.weight)} kg` : '', item.volume !== '' && item.volume != null ? `体积 ${measurementText(item.volume)} m³` : ''].filter(Boolean).join('，')).filter(Boolean).join('；');
  overlay.innerHTML = `<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>确认提交${summary.type === 'in' ? '入库' : '出库'}单？</h2><p>${textForHtml(summary.customerName)}：共 ${summary.items.length} 行商品，数量合计 ${summary.items.reduce((sum, item) => sum + item.quantity, 0)} 件。${measurementSummary ? `<br/>${textForHtml(measurementSummary)}。` : ''}确认后将立即更新库存并生成流水。</p><div class="wb-clear-actions"><button class="cancel" type="button">返回修改</button><button class="confirm" type="button">确认提交</button></div></section>`;
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  overlay.querySelector('.confirm').addEventListener('click', async event => {
    event.currentTarget.disabled = true;
    event.currentTarget.textContent = '提交中…';
    try { await onConfirm(); overlay.remove(); location.reload(); } catch (error) { window.alert(error.message || '保存失败，请重试。'); event.currentTarget.disabled = false; event.currentTarget.textContent = '确认提交'; }
  });
  document.body.append(overlay);
}

function showProductQuickMovement(product, type) {
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  const title = type === 'in' ? '商品快捷入库' : '商品快捷出库';
  const partnerLabel = type === 'in' ? '供应商（可选）' : '往来说明（可选）';
  const partnerPlaceholder = type === 'in' ? '例如：华东包装材料' : '例如：客户自提';
  overlay.innerHTML = `<form class="wb-clear-dialog wb-product-quick-dialog" role="dialog" aria-modal="true"><h2>${title}</h2><p class="wb-product-context"><b>${textForHtml(product.category || '其他')} · ${textForHtml(product.sku || product.name)}</b><br/>客户：${textForHtml(product.customerName || '未指定客户')}；当前库存：${Number(product.stock || 0)} ${textForHtml(product.unit || '件')}</p><label>本次数量<input class="quantity" type="number" min="1" value="1" required/></label><label>本次总重量（kg）<small>单件值 × 数量</small><input class="weight" type="number" min="0" step="any" placeholder="可留空或手动填写"/></label><label>本次总体积（m³）<small>单件值 × 数量</small><input class="volume" type="number" min="0" step="any" placeholder="可留空或手动填写"/></label><label>${partnerLabel}<input class="partner" placeholder="${partnerPlaceholder}"/></label><label>备注（可选）<input class="note" placeholder="本次${type === 'in' ? '入库' : '出库'}说明"/></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="submit">下一步：核对确认</button></div></form>`;
  const form = overlay.querySelector('form');
  const quantityInput = form.querySelector('.quantity'), weightInput = form.querySelector('.weight'), volumeInput = form.querySelector('.volume');
  const sync = () => syncUnitMeasurements(product, quantityInput.value, weightInput, volumeInput);
  quantityInput.addEventListener('input', sync);
  sync();
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  form.addEventListener('submit', event => {
    event.preventDefault();
    const quantity = Number(form.querySelector('.quantity').value);
    if (!Number.isFinite(quantity) || quantity <= 0) { window.alert('请输入大于 0 的数量。'); return; }
    if (type === 'out' && quantity > Number(product.stock || 0)) { window.alert('出库数量不能大于当前库存。'); return; }
    const weight = form.querySelector('.weight').value, volume = form.querySelector('.volume').value;
    showBatchConfirm({ type, customerName:product.customerName || '未指定客户', items:[{ productId:product.id, quantity, weight, volume }] }, () => createLocalApi()('/movements', { method:'POST', body:JSON.stringify({ type, customerId:product.customerId, productId:product.id, quantity, weight, volume, partner:form.querySelector('.partner').value.trim(), operator:'管理员', note:form.querySelector('.note').value.trim() }) }));
    overlay.remove();
  });
  document.body.append(overlay);
}

function showNewModelDialog({ customer, products, initialSeries, onCreated }) {
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  const seriesList = [...new Set(products.filter(item => item.customerId === customer.id).map(item => item.category || '其他'))];
  overlay.innerHTML = `<form class="wb-clear-dialog wb-new-model-dialog" role="dialog" aria-modal="true"><h2>新增型号</h2><p>客户：<b>${textForHtml(customer.name)}</b>。新增后会归入所选系列，可立即用于本次入库或出库。</p><label>商品系列<select class="series"><option value="">请选择商品系列</option>${seriesList.map(item => `<option value="${textForHtml(item)}" ${item === initialSeries ? 'selected' : ''}>${textForHtml(item)}</option>`).join('')}<option value="__new__">＋ 新增系列</option></select></label><label class="new-series">新系列名称<input placeholder="例如：挂机、柜机、配件"/></label><label>型号名称<input class="name" required placeholder="例如：ASQG12KTCB"/></label><label>型号编码（可留空）<input class="sku" placeholder="默认与型号名称一致"/></label><label>规格（可选）<input class="spec" placeholder="例如：1*1"/></label><label>单件重量（kg，可选）<input class="weight" type="number" min="0" step="any" placeholder="留空即可"/></label><label>单件体积（m³，可选）<input class="volume" type="number" min="0" step="any" placeholder="留空即可"/></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="submit">下一步：确认新增</button></div></form>`;
  const form = overlay.querySelector('form');
  const series = form.querySelector('.series');
  const newSeries = form.querySelector('.new-series');
  series.addEventListener('change', () => { newSeries.style.display = series.value === '__new__' ? 'grid' : 'none'; });
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  form.addEventListener('submit', async event => {
    event.preventDefault();
    const category = (series.value === '__new__' ? newSeries.querySelector('input').value : series.value).trim();
    const name = form.querySelector('.name').value.trim();
    const sku = form.querySelector('.sku').value.trim() || name;
    const spec = form.querySelector('.spec').value.trim();
    const weight = form.querySelector('.weight').value, volume = form.querySelector('.volume').value;
    if (!category || !name) { window.alert('请选择或填写商品系列，并填写型号名称。'); return; }
    if (!window.confirm(`确认新增“${category} · ${name}”？`)) return;
    const button = form.querySelector('.confirm');
    button.disabled = true; button.textContent = '新增中…';
    try {
      const created = await createLocalApi()('/products', { method:'POST', body:JSON.stringify({ customerId:customer.id, name, sku, category, spec, weight, volume, unit:'件', stock:0, safeStock:0, cost:0, price:0, location:'待分配' }) });
      overlay.remove(); onCreated(created);
    } catch (error) { window.alert(error.message || '新增型号失败，请重试。'); button.disabled = false; button.textContent = '下一步：确认新增'; }
  });
  document.body.append(overlay);
}

async function showBatchMovementDialog(type) {
  const api = createLocalApi();
  const [partnerData, products] = await Promise.all([api('/partners'), api('/products')]);
  if (!partnerData.customers.length) { window.alert('请先在“往来单位”中新建客户，再进行出入库。'); return; }
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<form class="wb-clear-dialog wb-batch-dialog wb-batch-${type}" role="dialog" aria-modal="true"><h2>${type === 'in' ? '采购入库（支持多商品）' : '销售出库（支持多商品）'}</h2><p>每行填写数量。重量、体积按单件值和数量折算；多商品合计显示在明细下方。无单件值时可手动填写。</p><label>库存归属客户<select class="customer"><option value="">请选择客户</option>${partnerData.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}</select></label>${type === 'in' ? '<label>供应商（可选）<input class="partner" placeholder="例如：华东包装材料"/></label>' : '<label>往来说明（可选）<input class="partner" placeholder="例如：客户自提"/></label>'}<section class="wb-batch-items"><h3>商品明细</h3><div class="rows"></div><p class="wb-batch-measurement-summary" aria-live="polite" hidden></p><div class="wb-batch-row-actions"><button class="wb-add-line" type="button">＋ 添加商品</button>${type === 'in' ? '<button class="wb-add-model" type="button">＋ 新增型号</button>' : ''}</div></section><label>经办人<input class="operator" value="管理员"/></label><label>单据备注（可选）<input class="note" placeholder="整单备注"/></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="submit">下一步：核对并确认</button></div></form>`;
  const form = overlay.querySelector('form');
  if (type === 'out') form.querySelector('h2').textContent = '销售出库（支持多商品）';
  const customer = form.querySelector('.customer');
  const rows = form.querySelector('.rows');
  const measurementSummary = form.querySelector('.wb-batch-measurement-summary');
  const updateMeasurementSummary = () => {
    const selectedRows = [...rows.querySelectorAll('.wb-batch-row')].filter(row => row.querySelector('.product')?.value);
    if (selectedRows.length < 2) { measurementSummary.hidden = true; measurementSummary.textContent = ''; return; }
    const totalFor = (selector, unit) => {
      const values = selectedRows.map(row => row.querySelector(selector)?.value ?? '').map(value => value.trim());
      const numeric = values.filter(value => value !== '' && Number.isFinite(Number(value))).map(Number);
      if (!numeric.length) return '\u672a\u586b\u5199';
      const total = new Intl.NumberFormat('zh-CN', { maximumFractionDigits:6 }).format(numeric.reduce((sum, value) => sum + value, 0));
      return total + (numeric.length === values.length ? '' : '\uff08\u90e8\u5206\u672a\u586b\uff09') + unit;
    };
    measurementSummary.textContent = '\u591a\u5546\u54c1\u5408\u8ba1\uff1a\u91cd\u91cf ' + totalFor('.weight', ' kg') + ' \u00b7 \u4f53\u79ef ' + totalFor('.volume', ' m\u00b3');
    measurementSummary.hidden = false;
  };
  const productOptions = () => products.filter(product => product.customerId === customer.value).map(product => `<option value="${textForHtml(product.id)}">${textForHtml(product.category || '其他')} · ${textForHtml(product.sku || product.name)}｜库存 ${Number(product.stock || 0)}${textForHtml(product.unit || '件')}</option>`).join('');
  const addRow = () => {
    const row = document.createElement('div');
    row.className = 'wb-batch-row';
    row.innerHTML = `<div class="product-picker"><select class="product" required ${customer.value ? '' : 'disabled'}><option value="">${customer.value ? '请选择型号' : '请先选择客户'}</option>${customer.value ? productOptions() : ''}</select></div><button class="remove" type="button" aria-label="删除本行">×</button><div class="wb-batch-values"><label class="wb-batch-field quantity-field"><span>本次数量（件）</span><input class="quantity" type="number" min="1" value="1" required aria-label="本次数量，单位件"/></label><label class="wb-batch-field"><span>总重量（kg）<small class="measurement-hint">选填</small></span><input class="weight" type="number" min="0" step="any" placeholder="可留空" aria-label="本次总重量，千克，可选"/></label><label class="wb-batch-field"><span>总体积（m³）<small class="measurement-hint">选填</small></span><input class="volume" type="number" min="0" step="any" placeholder="可留空" aria-label="本次总体积，立方米，可选"/></label></div><input class="note" placeholder="本行备注（可选）"/>`;
    const product = row.querySelector('.product');
    const quantity = row.querySelector('.quantity'), weight = row.querySelector('.weight'), volume = row.querySelector('.volume');
    const sync = clearMissing => syncUnitMeasurements(products.find(item => item.id === product.value), quantity.value, weight, volume, clearMissing);
    product.addEventListener('change', () => { sync(true); updateMeasurementSummary(); });
    quantity.addEventListener('input', () => { sync(false); updateMeasurementSummary(); });
    weight.addEventListener('input', updateMeasurementSummary);
    volume.addEventListener('input', updateMeasurementSummary);
    row.querySelector('.remove').addEventListener('click', () => { if (rows.children.length > 1) { row.remove(); updateMeasurementSummary(); } });
    rows.append(row);
    row.syncUnitMeasurements = sync;
    sync(true);
    updateMeasurementSummary();
    return row;
  };
  customer.addEventListener('change', () => { rows.innerHTML = ''; addRow(); });
  form.querySelector('.wb-add-line')?.addEventListener('click', addRow);
  form.querySelector('.wb-add-model')?.addEventListener('click', () => {
    const selectedCustomer = partnerData.customers.find(item => item.id === customer.value);
    if (!selectedCustomer) { window.alert('请先选择库存归属客户。'); return; }
    showNewModelDialog({ customer:selectedCustomer, products, initialSeries:'', onCreated:created => {
      products.push(created);
      const target = [...rows.querySelectorAll('.wb-batch-row')].find(item => !item.querySelector('.product').value) || addRow();
      const select = target.querySelector('.product');
      select.disabled = false;
      select.innerHTML = `<option value="">请选择型号</option>${productOptions()}`;
      select.value = created.id;
      target.syncUnitMeasurements?.(true);
      updateMeasurementSummary();
    }});
  });
  form.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  form.addEventListener('submit', event => {
    event.preventDefault();
    const selectedCustomer = partnerData.customers.find(item => item.id === customer.value);
    const items = [...rows.querySelectorAll('.wb-batch-row')].map(row => ({ productId:row.querySelector('.product').value, quantity:Number(row.querySelector('.quantity').value), weight:row.querySelector('.weight').value, volume:row.querySelector('.volume').value, note:row.querySelector('.note').value.trim() }));
    if (!selectedCustomer) { window.alert('请选择库存归属客户。'); return; }
    if (items.some(item => !item.productId || !Number.isFinite(item.quantity) || item.quantity <= 0)) { window.alert('请完整填写每一行的商品和数量。'); return; }
    showBatchConfirm({ type, customerName:selectedCustomer.name, items }, () => api('/movements/batch', { method:'POST', body:JSON.stringify({ type, customerId:selectedCustomer.id, partner:form.querySelector('.partner').value.trim(), operator:form.querySelector('.operator').value.trim(), note:form.querySelector('label > .note').value.trim(), items }) }));
  });
  document.body.append(overlay);
  addRow();
}

function installDashboardQuickActions() {
  const dashboard = document.querySelector('.dashboard');
  const welcome = dashboard?.querySelector('.welcome');
  if (!dashboard || !welcome) return;
  let card = document.getElementById('wb-quick-actions');
  if (!card) {
    card = document.createElement('section');
    card.id = 'wb-quick-actions';
    card.className = 'wb-quick-actions';
    card.innerHTML = '<button type="button" class="wb-quick-action in"><i>↓</i><span><b>采购入库</b>选择客户后批量入库</span></button><button type="button" class="wb-quick-action out"><i>↑</i><span><b>销售出库</b>选择客户后批量出库</span></button>';
    card.querySelector('.in').addEventListener('click', () => showBatchMovementDialog('in').catch(error => window.alert(error.message || '无法打开入库单。')));
    card.querySelector('.out').addEventListener('click', () => showBatchMovementDialog('out').catch(error => window.alert(error.message || '无法打开出库单。')));
  }
  const customerStats = document.getElementById('wb-home-customers');
  const flowSummary = document.getElementById('wb-flow-summary');
  if (customerStats) customerStats.before(card);
  else if (flowSummary) flowSummary.insertAdjacentElement('afterend', card);
  else welcome.insertAdjacentElement('afterend', card);
}

function goToPage(name) {
  [...document.querySelectorAll('.side nav button')].find(button => button.textContent.includes(name))?.click();
}

function installMoreFunctionList() {
  const grid = document.querySelector('.partner-grid');
  if (!grid || document.querySelector('header h1')?.textContent.trim() !== '更多功能' || document.getElementById('wb-more-functions')) return;
  const card = document.createElement('article');
  card.id = 'wb-more-functions';
  card.className = 'panel wb-more-functions';
  card.innerHTML = `<h3>功能列表</h3>
    <button class="wb-more-function" data-action="backup"><i>⇩</i><span><b>数据备份</b><small>备份、恢复与清理本机数据</small></span><em>›</em></button>
    <button class="wb-more-function" data-action="report"><i>▤</i><span><b>生成月报</b><small>按客户生成并保存月报快照</small></span><em>›</em></button>
    <button class="wb-more-function" data-action="customers"><i>♧</i><span><b>客户与供应商</b><small>查看客户统计、管理往来单位</small></span><em>›</em></button>
    <button class="wb-more-function" data-action="initialize"><i>↕</i><span><b>初始化数据</b><small>导入模板前可先清理测试数据</small></span><em>›</em></button>
    <button class="wb-more-function" data-action="logout"><i>↪</i><span><b>退出登录</b><small>退出当前账号，不会删除库存数据</small></span><em>›</em></button>`;
  card.querySelector('[data-action="backup"]').addEventListener('click', () => goToPage('数据备份'));
  card.querySelector('[data-action="report"]').addEventListener('click', () => showCreateReportDialog(null));
  card.querySelector('[data-action="customers"]').addEventListener('click', () => grid.querySelector('.panel:not(#wb-more-functions)')?.scrollIntoView({ behavior:'smooth', block:'start' }));
  card.querySelector('[data-action="initialize"]').addEventListener('click', showInitializeDialog);
  card.querySelector('[data-action="logout"]').addEventListener('click', logout);
  grid.prepend(card);
}

let loadingAlerts = false;
function showAlertRestockDialog(product) {
  const suggested = Math.max(1, Number(product.safeStock || 0) - Number(product.stock || 0));
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<form class="wb-clear-dialog wb-product-quick-dialog" role="dialog" aria-modal="true"><h2>预警商品快速入库</h2><p><b>${textForHtml(product.category || '其他')} · ${textForHtml(product.sku || product.name)}</b><br/>当前库存 ${Number(product.stock || 0)} ${textForHtml(product.unit || '件')}，安全库存 ${Number(product.safeStock || 0)} ${textForHtml(product.unit || '件')}。</p><label>本次入库数量<input class="quantity" type="number" min="1" value="${suggested}" required/></label><label>本次重量（kg，可选）<input class="weight" type="number" min="0" step="any" placeholder="留空即可"/></label><label>本次体积（m³，可选）<input class="volume" type="number" min="0" step="any" placeholder="留空即可"/></label><div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="submit">下一步：核对确认</button></div></form>`;
  const form = overlay.querySelector('form');
  const quantityInput = form.querySelector('.quantity'), weightInput = form.querySelector('.weight'), volumeInput = form.querySelector('.volume');
  weightInput.closest('label').childNodes[0].textContent = '本次总重量（kg）';
  volumeInput.closest('label').childNodes[0].textContent = '本次总体积（m³）';
  const sync = () => syncUnitMeasurements(product, quantityInput.value, weightInput, volumeInput);
  quantityInput.addEventListener('input', sync);
  sync();
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  form.addEventListener('submit', event => {
    event.preventDefault();
    const quantity = Number(form.querySelector('.quantity').value);
    if (!Number.isFinite(quantity) || quantity <= 0) { window.alert('请输入大于 0 的入库数量。'); return; }
    const weight = form.querySelector('.weight').value, volume = form.querySelector('.volume').value;
    showBatchConfirm({ type:'in', customerName:product.customerName || '未指定客户', items:[{ productId:product.id, quantity, weight, volume }] }, () => createLocalApi()('/movements', { method:'POST', body:JSON.stringify({ type:'in', customerId:product.customerId, productId:product.id, quantity, weight, volume, partner:'库存预警补货', operator:'管理员', note:'库存预警快速入库' }) }));
    overlay.remove();
  });
  document.body.append(overlay);
  setTimeout(() => overlay.querySelector('.quantity')?.focus(), 0);
}
function installCustomerAlerts() {
  const grid = document.querySelector('.partner-grid');
  if (!grid || document.querySelector('header h1')?.textContent.trim() !== '库存预警' || document.getElementById('wb-alert-card') || loadingAlerts) return;
  loadingAlerts = true;
  Promise.all([createLocalApi()('/partners'), createLocalApi()('/products')]).then(([partners, products]) => {
    if (!document.contains(grid) || document.querySelector('header h1')?.textContent.trim() !== '库存预警') return;
    [...grid.children].forEach(child => { child.hidden = true; });
    const card = document.createElement('article');
    card.id = 'wb-alert-card';
    card.className = 'panel wb-alert-card';
    card.innerHTML = `<div class="wb-alert-head"><div><h3>库存预警</h3><small>库存小于或等于安全库存的商品</small></div><select class="wb-customer-filter" aria-label="选择客户"><option value="">全部客户</option>${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}</select></div><div class="wb-alert-list"></div>`;
    const select = card.querySelector('select');
    const list = card.querySelector('.wb-alert-list');
    const render = () => {
      const rows = products.filter(product => (!select.value || product.customerId === select.value) && Number(product.stock || 0) <= Number(product.safeStock || 0));
      list.innerHTML = rows.map(product => `<div class="wb-alert-item"><i>!</i><div><b>${textForHtml(product.category || '其他')} · ${textForHtml(product.sku || product.name)}</b><span>${textForHtml(product.customerName || '未指定客户')} · ${textForHtml(product.location || '未设置库位')}</span></div><strong>${Number(product.stock || 0)} ${textForHtml(product.unit || '')}<small>安全库存 ${Number(product.safeStock || 0)}</small></strong><button type="button" class="wb-alert-restock" data-product-id="${textForHtml(product.id)}">快速入库</button></div>`).join('') || '<p class="empty">该客户暂无库存预警。</p>';
      list.querySelectorAll('.wb-alert-restock').forEach(button => button.addEventListener('click', () => { const product = products.find(item => item.id === button.dataset.productId); if (product) showAlertRestockDialog(product); }));
    };
    select.addEventListener('change', render);
    render();
    grid.prepend(card);
  }).finally(() => { loadingAlerts = false; });
}

function openCustomerMovements(customerId) {
  movementCustomerFilter = customerId;
  const movementButton = document.querySelector('.mobile-nav button:nth-child(3)') || [...document.querySelectorAll('.side nav button')].find(button => button.textContent.includes('出入库流水'));
  movementButton?.click();
}

let loadingHomeCustomerList = false;
function installHomeCustomerList() {
  const dashboard = document.querySelector('.dashboard');
  const flow = document.getElementById('wb-flow-summary');
  if (!dashboard || !flow || document.getElementById('wb-home-customers') || loadingHomeCustomerList) return;
  loadingHomeCustomerList = true;
  Promise.all([createLocalApi()('/partners'), createLocalApi().exportState()]).then(([partners, backup]) => {
    if (!document.contains(flow)) return;
    const card = document.createElement('section');
    card.id = 'wb-home-customers'; card.className = 'panel wb-home-customers';
    const data = backup.data, date = new Date(), currentMonth = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
    card.innerHTML = `<h3>客户当期统计</h3>${partners.customers.map(customer => { const products = data.products.filter(item => item.customerId === customer.id); const movements = currentPeriodMovements(data, customer.id); const stock = products.reduce((sum, item) => sum + Number(item.stock || 0), 0); const inbound = movements.filter(item => item.type === 'in').reduce((sum, item) => sum + Number(item.quantity || 0), 0); const outbound = movements.filter(item => item.type === 'out').reduce((sum, item) => sum + Number(item.quantity || 0), 0); return `<div class="wb-home-customer"><div><b><strong class="wb-customer-name">${textForHtml(customer.name)}</strong><em class="wb-current-month">${currentMonth} 当期</em></b><span>当期：商品 ${products.length} · 库存 ${stock} · 入库 ${inbound} · 出库 ${outbound}</span></div><div><button data-stat="${textForHtml(customer.id)}">看统计</button><button class="flow" data-flow="${textForHtml(customer.id)}">看流水</button></div></div>`; }).join('') || '<p class="empty">请先建立客户并关联库存。</p>'}`;
    card.querySelectorAll('button[data-stat]').forEach(button => button.addEventListener('click', () => openCustomerDashboard(button.dataset.stat)));
    card.querySelectorAll('button[data-flow]').forEach(button => button.addEventListener('click', () => openCustomerMovements(button.dataset.flow)));
    flow.insertAdjacentElement('afterend', card);
  }).finally(() => { loadingHomeCustomerList = false; });
}

let productCustomerFilter = '';
let loadingCustomerFilter = false;
function installCustomerProductFilter() {
  const table = document.querySelector('.table-panel table');
  const head = document.querySelector('.table-panel .table-head');
  if (!table || !head || !['商品信息', '系列'].includes(table.querySelector('thead th')?.textContent.trim()) || loadingCustomerFilter) return;
  let select = document.getElementById('wb-customer-filter');
  if (select) return;
  loadingCustomerFilter = true;
  Promise.all([createLocalApi()('/partners'), createLocalApi()('/products')]).then(([partners, products]) => {
    if (!document.contains(head)) return;
    select = document.createElement('select');
    select.id = 'wb-customer-filter';
    select.className = 'wb-customer-filter';
    select.innerHTML = partners.customers.length ? `<option value="">全部客户</option>${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}` : '<option value="">暂无客户</option>';
    select.value = productCustomerFilter;
    const apply = () => {
      productCustomerFilter = select.value;
      table.querySelectorAll('tbody tr').forEach(row => {
        const product = products.find(item => item.id === row.dataset.productId);
        row.style.display = !productCustomerFilter || product?.customerId === productCustomerFilter ? '' : 'none';
      });
    };
    select.addEventListener('change', apply);
    head.append(select);
    const filterButton = head.querySelector('.filter');
    if (filterButton && !filterButton.dataset.customerBound) {
      filterButton.dataset.customerBound = 'true';
      filterButton.addEventListener('click', event => { event.preventDefault(); select.focus(); select.click(); }, true);
    }
    apply();
  }).finally(() => { loadingCustomerFilter = false; });
}

function showProductEditDialog(product) {
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML =
    '<form class="wb-clear-dialog wb-product-edit-dialog" role="dialog" aria-modal="true">' +
    '<h2>编辑商品和库存</h2>' +
    '<p class="wb-product-context">客户：' + textForHtml(product.customerName || '未指定客户') + '。重量、体积按单件填写；改动库存会自动生成调整流水。</p>' +
    '<label>商品系列<input name="category" required value="' + textForHtml(product.category || '') + '"/></label>' +
    '<label>型号名称<input name="name" required value="' + textForHtml(product.name || '') + '"/></label>' +
    '<label>型号编码<input name="sku" required value="' + textForHtml(product.sku || '') + '"/></label>' +
    '<label>单件重量（kg，可留空）<input name="weight" type="number" min="0" step="any" value="' + textForHtml(product.weight ?? '') + '"/></label>' +
    '<label>单件体积（m³，可留空）<input name="volume" type="number" min="0" step="any" value="' + textForHtml(product.volume ?? '') + '"/></label>' +
    '<label>当前库存<input name="stock" type="number" min="0" step="any" required value="' + Number(product.stock || 0) + '"/></label>' +
    '<div class="wb-clear-actions"><button class="cancel" type="button">取消</button><button class="confirm" type="submit">下一步：核对修改</button></div></form>';
  const form = overlay.querySelector('form');
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  form.addEventListener('submit', event => {
    event.preventDefault();
    const values = Object.fromEntries(new FormData(form));
    const stock = Number(values.stock);
    if (!Number.isFinite(stock) || stock < 0) { window.alert('库存必须是大于或等于 0 的数字。'); return; }
    const payload = { ...product, category:values.category.trim(), name:values.name.trim(), sku:values.sku.trim(), weight:values.weight, volume:values.volume, stock, customerId:product.customerId };
    if (!payload.category || !payload.name || !payload.sku) { window.alert('请填写商品系列、型号名称和型号编码。'); return; }
    const confirmation = document.createElement('div');
    confirmation.className = 'wb-clear-overlay';
    const oldStock = Number(product.stock || 0);
    const delta = stock - oldStock;
    const movementText = delta === 0 ? '库存数量不变' : '库存将' + (delta > 0 ? '增加 ' : '减少 ') + Math.abs(delta) + ' 件，并记录一条调整流水';
    confirmation.innerHTML =
      '<section class="wb-clear-dialog" role="dialog" aria-modal="true"><h2>确认保存商品修改？</h2>' +
      '<p>' + textForHtml(product.category || '其他') + ' · ' + textForHtml(product.sku || product.name) + ' 将修改为 ' + textForHtml(payload.category) + ' · ' + textForHtml(payload.sku) + '。</p>' +
      '<p>库存：' + oldStock + ' → ' + stock + ' 件；' + movementText + '。重量/体积将保存为单件值。</p>' +
      '<div class="wb-clear-actions"><button class="cancel" type="button">返回修改</button><button class="confirm" type="button">确认保存</button></div></section>';
    confirmation.querySelector('.cancel').addEventListener('click', () => confirmation.remove());
    confirmation.querySelector('.confirm').addEventListener('click', async event => {
      const button = event.currentTarget;
      button.disabled = true; button.textContent = '保存中…';
      try {
        await createLocalApi()('/products/' + encodeURIComponent(product.id), { method:'PUT', body:JSON.stringify(payload) });
        confirmation.remove(); overlay.remove(); location.reload();
      } catch (error) {
        window.alert(error.message || '商品修改失败，请重试。');
        button.disabled = false; button.textContent = '确认保存';
      }
    });
    document.body.append(confirmation);
  });
  document.body.append(overlay);
}

function installProductQuickActions() {
  const table = document.querySelector('.table-panel table');
  const head = document.querySelector('.table-panel .table-head');
  if (!table || !head || !['商品信息', '系列'].includes(table.querySelector('thead th')?.textContent.trim())) return;
  createLocalApi()('/products').then(products => {
    table.classList.add('wb-product-compact-table');
    if (table.parentElement) table.parentElement.style.overflowX = 'hidden';
    const header = table.querySelector('thead tr');
    if (header) header.innerHTML = '<th>系列</th><th>型号</th><th>客户</th><th>库存</th>';
    table.querySelectorAll('tbody tr[data-product-id]').forEach(row => {
      const product = products.find(item => item.id === row.dataset.productId);
      if (!product) return;
      if (!row.dataset.compactProduct) {
        row.dataset.compactProduct = 'true';
        const metrics = [product.weight !== '' && product.weight != null ? `单件重量 ${measurementText(product.weight)} kg` : '', product.volume !== '' && product.volume != null ? `单件体积 ${measurementText(product.volume)} m³` : ''].filter(Boolean).join(' · ');
        row.innerHTML = `<td>${textForHtml(product.category || '其他')}</td><td><b>${textForHtml(product.sku || product.name)}</b><small>${textForHtml(product.spec || '无规格')}</small><small class="wb-product-measurements">${metrics}</small></td><td>${textForHtml(product.customerName || '待指定')}</td><td><b>${Number(product.stock || 0)}</b> ${textForHtml(product.unit || '件')}</td>`;
      }
      if (row.querySelector('.wb-product-actions')) return;
      const actions = document.createElement('div');
      actions.className = 'wb-product-actions';
      actions.innerHTML = '<button class="in" type="button">入库</button><button class="out" type="button">出库</button><button class="edit" type="button">编辑</button>';
      actions.querySelector('.in').addEventListener('click', () => showProductQuickMovement(product, 'in'));
      actions.querySelector('.out').addEventListener('click', () => showProductQuickMovement(product, 'out'));
      actions.querySelector('.edit').addEventListener('click', () => showProductEditDialog(product));
      row.cells[1]?.append(actions);
    });
  });
}

function openCustomerDashboard(customerId) {
  dashboardCustomerId = customerId;
  const dashboardButton = document.querySelector('.mobile-nav button:first-child, .side nav button:first-child');
  dashboardButton?.click();
  setTimeout(() => { document.getElementById('wb-dashboard-customer')?.dispatchEvent(new Event('change')); }, 30);
}

function installCustomerStatistics() {
  const grid = document.querySelector('.partner-grid');
  if (!grid || document.querySelector('header h1')?.textContent.trim() !== '更多功能' || document.getElementById('wb-customer-stats')) return;
  Promise.all([createLocalApi()('/partners'), createLocalApi().exportState()]).then(([partners, backup]) => {
    if (!document.contains(grid)) return;
    const card = document.createElement('article');
    card.id = 'wb-customer-stats';
    card.className = 'panel wb-customer-stats';
    const data = backup.data;
    card.innerHTML = `<div class="panel-title"><h3>客户统计列表</h3><span class="badge purple">${partners.customers.length} 家</span></div>${partners.customers.map(customer => { const products = data.products.filter(item => item.customerId === customer.id); const movements = data.movements.filter(item => item.customerId === customer.id); const inbound = movements.filter(item => item.type === 'in').reduce((sum, item) => sum + Number(item.quantity || 0), 0); const outbound = movements.filter(item => item.type === 'out').reduce((sum, item) => sum + Number(item.quantity || 0), 0); return `<div class="wb-customer-stat-row"><b>${textForHtml(customer.name)}</b><span>商品<br/>${products.length}</span><span>入库<br/>${inbound}</span><span>出库<br/>${outbound}</span><button data-customer-id="${textForHtml(customer.id)}">看统计</button></div>`; }).join('') || '<p class="empty">尚未建立客户。</p>'}`;
    card.querySelectorAll('button[data-customer-id]').forEach(button => button.addEventListener('click', () => openCustomerDashboard(button.dataset.customerId)));
    grid.prepend(card);
  });
}

let movementCustomerFilter = '';
function installMovementMonthlyReportAction() {
  const table = document.querySelector('.table-panel table');
  const head = document.querySelector('.table-panel .table-head');
  if (!table || !head || table.querySelector('thead th')?.textContent.trim() !== '单据编号' || !document.getElementById('wb-movement-customer-filter') || document.getElementById('wb-movement-report-button')) return;
  const button = document.createElement('button');
  button.id = 'wb-movement-report-button';
  button.type = 'button';
  button.className = 'secondary';
  button.textContent = '查看月报';
  button.addEventListener('click', () => showCustomerReportsDialog(movementCustomerFilter).catch(error => window.alert(error.message || '无法读取月报记录。')));
  (document.getElementById('wb-movement-filters') || head).append(button);
}

function movementReportWindow(scope) {
  const now = new Date();
  const end = new Date(now); end.setHours(23, 59, 59, 999);
  const start = new Date(now);
  if (scope === '7d') start.setDate(start.getDate() - 6);
  if (scope === '30d') start.setDate(start.getDate() - 29);
  start.setHours(0, 0, 0, 0);
  return { start:start.getTime(), end:end.getTime(), label:`${start.toLocaleDateString('zh-CN')} 至 ${end.toLocaleDateString('zh-CN')}` };
}
function movementReportTimestamp(value) {
  return Date.parse(String(value || '').replace(' ', 'T').replaceAll('/', '-'));
}
function movementReportExportData(data, customerId, rows) {
  const productIds = new Set(rows.map(item => item.productId));
  const products = data.products.filter(item => (!customerId || item.customerId === customerId) && productIds.has(item.id)).map(product => {
    const movements = rows.filter(item => item.productId === product.id);
    const inbound = movements.filter(item => item.type === 'in').reduce((sum, item) => sum + Number(item.quantity || 0), 0);
    const outbound = movements.filter(item => item.type === 'out').reduce((sum, item) => sum + Number(item.quantity || 0), 0);
    return { ...product, openingStock:Number(product.stock || 0) - inbound + outbound };
  });
  return { ...data, customers:(data.customers || []).filter(item => !customerId || item.id === customerId), products, movements:rows };
}
function buildMovementReport(customerName, label, rows, products, exportData, reportDate, periodStart, periodEnd, creatorName) {
  const inbound = rows.filter(item => item.type === 'in'), outbound = rows.filter(item => item.type === 'out');
  const inQty = inbound.reduce((sum, item) => sum + Number(item.quantity || 0), 0), outQty = outbound.reduce((sum, item) => sum + Number(item.quantity || 0), 0);
  const inAmount = inbound.reduce((sum, item) => sum + Number(item.amount || 0), 0), outAmount = outbound.reduce((sum, item) => sum + Number(item.amount || 0), 0);
  const flowProductIds = new Set(rows.map(item => item.productId));
  const flowProducts = products.filter(item => flowProductIds.has(item.id));
  const stock = flowProducts.reduce((sum, item) => sum + Number(item.stock || 0), 0);
  const summary = `<section class="wb-flow-report-summary"><div><span>流水笔数</span><b>${rows.length}</b></div><div><span>入库数量</span><b class="in">${inQty}</b><small>¥${inAmount.toFixed(2)}</small></div><div><span>出库数量</span><b class="out">${outQty}</b><small>¥${outAmount.toFixed(2)}</small></div><div><span>流水商品结存</span><b class="stock">${stock}</b><small>仅下表 ${flowProducts.length} 个商品</small></div></section>`;
  const stockRows = flowProducts.map(item => `<tr><td>${textForHtml(item.category || '—')}</td><td>${textForHtml(item.sku || item.name || '—')}</td><td>${textForHtml(item.spec || '—')}</td><td class="stock">${Number(item.stock || 0)}</td><td>${measurementText(item.weight)}</td><td>${measurementText(item.volume)}</td><td>${textForHtml(item.unit || '件')}</td><td>${textForHtml(item.remark || '—')}</td></tr>`).join('') || '<tr><td colspan="8" class="empty">该时间范围内暂无发生过流水的商品。</td></tr>';
  const stockTotalRow = `<tr class="wb-flow-report-total"><td colspan="3">合计</td><td class="stock">${stock}</td><td>${measurementTotalText(flowProducts, 'weight')}</td><td>${measurementTotalText(flowProducts, 'volume')}</td><td colspan="2"></td></tr>`;
  const stockTable = `<section class="wb-flow-report-table wb-flow-stock-table"><h4>本次流水商品的当前库存</h4><table><thead><tr><th>系列</th><th>型号</th><th>规格</th><th>当前库存</th><th>重量 kg</th><th>体积 m³</th><th>单位</th><th>备注</th></tr></thead><tbody>${stockRows}${stockTotalRow}</tbody></table></section>`;
  const movementRows = rows.map(item => `<tr><td>${textForHtml(item.createdAt || '')}</td><td class="${item.type}">${item.type === 'in' ? '入库' : '出库'}</td><td>${textForHtml(item.productName || '')}</td><td>${item.type === 'in' ? '+' : '-'}${Number(item.quantity || 0)}</td><td>${measurementText(item.weight)}</td><td>${measurementText(item.volume)}</td><td>¥${Number(item.amount || 0).toFixed(2)}</td><td>${textForHtml(item.customerName || customerName || '')}<small>${textForHtml(item.partner || '')}</small></td><td>${textForHtml(item.note || '—')}</td></tr>`).join('') || '<tr><td colspan="9" class="empty">该时间范围内暂无出入库流水。</td></tr>';
  const movementTotalRow = (title, items) => `<tr class="wb-flow-report-total"><td colspan="3">${title}</td><td>${items.reduce((sum, item) => sum + Number(item.quantity || 0), 0)}</td><td>${measurementTotalText(items, 'weight')}</td><td>${measurementTotalText(items, 'volume')}</td><td>¥${items.reduce((sum, item) => sum + Number(item.amount || 0), 0).toFixed(2)}</td><td colspan="2"></td></tr>`;
  const table = `<section class="wb-flow-report-table"><table><thead><tr><th>时间</th><th>类型</th><th>商品</th><th>数量</th><th>重量 kg</th><th>体积 m³</th><th>金额</th><th>客户 / 往来</th><th>备注</th></tr></thead><tbody>${movementRows}${movementTotalRow('入库合计', inbound)}${movementTotalRow('出库合计', outbound)}</tbody></table></section>`;
  return { summary, stockTable, table, title:`出入库流水报表 · ${textForHtml(customerName || '全部客户')}`, customerName:customerName || '全部客户', label, exportData, reportDate, periodStart, periodEnd, creatorName:creatorName || '张丹阳' };
}
async function downloadMovementReport(report) {
  try {
    const { createMonthlyReport } = await loadExcelTemplate();
    const bytes = createMonthlyReport(report.exportData, { customerName:report.customerName, creatorName:report.creatorName, periodStart:report.periodStart, periodEnd:report.periodEnd, reportDate:report.reportDate, snapshotNote:`流水报表：${report.customerName}；统计期间：${report.label}；当前库存：${report.exportData.products.reduce((sum, item) => sum + Number(item.stock || 0), 0)}` });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(new Blob([bytes], { type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    link.download = `wareboss-${report.customerName.replace(/[\\/:*?"<>|]/g, '-')}-${String(report.reportDate).slice(0, 10)}-流水报表.xlsx`;
    link.click();
    URL.revokeObjectURL(link.href);
  } catch (error) { window.alert(error.message || '流水报表导出失败，请稍后重试。'); }
}
function printMovementReport(report) {
  const popup = window.open('', '_blank');
  if (!popup) { window.alert('浏览器阻止了打印窗口，请允许弹出窗口后重试。'); return; }
  popup.document.write(`<!doctype html><html lang="zh-CN"><head><meta charset="UTF-8"><title>${report.title}</title><style>body{font-family:"Microsoft YaHei",Arial,sans-serif;color:#1e3940;padding:28px}h1{margin:0;font-size:22px}p{color:#61767c;font-size:13px}.wb-flow-report-summary{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:20px 0}.wb-flow-report-summary div{border:1px solid #d9e7e6;border-radius:8px;padding:12px}.wb-flow-report-summary span,.wb-flow-report-summary small{display:block;color:#71858a;font-size:12px}.wb-flow-report-summary b{display:block;margin:5px 0;font-size:21px}.in{color:#117d70}.out{color:#7a60c5}.stock{color:#22738a;font-weight:700}h4{margin:18px 0 0;padding:10px;background:#eef7f5;font-size:14px}table{border-collapse:collapse;width:100%;font-size:12px}th{background:#176d67;color:#fff;text-align:left;padding:9px}td{border-bottom:1px solid #e2eceb;padding:8px;vertical-align:top}td small{display:block;color:#7b8d92;margin-top:3px}.empty{text-align:center;color:#76888d;padding:26px}.wb-flow-report-total td{background:#eef7f6;color:#244851;font-weight:700;border-top:1px solid #bfd8d5}@media print{body{padding:0}}</style></head><body><h1>${report.title}</h1><p>统计期间：${textForHtml(report.label)}　制作人：${textForHtml(report.creatorName)}　打印时间：${new Date().toLocaleString('zh-CN', { hour12:false })}</p>${report.summary}${report.stockTable}${report.table}</body></html>`);
  popup.document.close();
  popup.focus();
  setTimeout(() => popup.print(), 250);
}
async function showMovementReportDialog() {
  const [partners, backup] = await Promise.all([createLocalApi()('/partners'), createLocalApi().exportState()]);
  const data = backup.data, movements = data.movements || [];
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  overlay.innerHTML = `<section class="wb-clear-dialog wb-flow-report-dialog" role="dialog" aria-modal="true"><h2>出入库流水报表</h2><p>选择统计期间和客户，可预览流水、当前库存，并导出兼容月报格式的 Excel。</p><div class="wb-flow-report-controls"><label>统计期间<select class="scope"><option value="today">当天</option><option value="7d">最近 7 天</option><option value="30d">最近 1 个月</option></select></label><label>客户范围<select class="customer"><option value="">全部客户</option>${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}</select></label><label>制作人<input class="creator" type="text" maxlength="30" value="张丹阳" placeholder="请输入制作人"/></label></div><div class="wb-flow-report-preview"></div><div class="wb-clear-actions"><button class="cancel" type="button">关闭</button><button class="secondary refresh" type="button">刷新预览</button><button class="secondary export" type="button">导出 Excel</button><button class="primary print" type="button">打印报表</button></div></section>`;
  const scope = overlay.querySelector('.scope'), customer = overlay.querySelector('.customer'), creator = overlay.querySelector('.creator'), preview = overlay.querySelector('.wb-flow-report-preview');
  customer.value = movementCustomerFilter;
  let report;
  const render = () => {
    const period = movementReportWindow(scope.value);
    const selected = partners.customers.find(item => item.id === customer.value);
    const rows = movements.filter(item => {
      const timestamp = movementReportTimestamp(item.createdAt);
      return (!customer.value || item.customerId === customer.value) && Number.isFinite(timestamp) && timestamp >= period.start && timestamp <= period.end;
    }).sort((left, right) => movementReportTimestamp(right.createdAt) - movementReportTimestamp(left.createdAt));
    const productIds = new Set(rows.map(item => item.productId));
    const products = data.products.filter(item => (!customer.value || item.customerId === customer.value) && productIds.has(item.id));
    report = buildMovementReport(selected?.name || '', period.label, rows, products, movementReportExportData(data, customer.value, rows), new Date(period.end).toISOString(), period.start, period.end, creator.value.trim() || '张丹阳');
    preview.innerHTML = `<h3>${report.title}</h3><p class="wb-flow-report-range">统计期间：${textForHtml(report.label)}</p>${report.summary}${report.stockTable}${report.table}`;
  };
  overlay.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  overlay.querySelector('.refresh').addEventListener('click', render);
  overlay.querySelector('.export').addEventListener('click', () => downloadMovementReport(report));
  overlay.querySelector('.print').addEventListener('click', () => printMovementReport(report));
  creator.addEventListener('input', () => { if (report) report.creatorName = creator.value.trim() || '张丹阳'; });
  scope.addEventListener('change', render); customer.addEventListener('change', render);
  render();
  document.body.append(overlay);
}
function installMovementPrintAction() {
  const table = document.querySelector('.table-panel table');
  const head = document.querySelector('.table-panel .table-head');
  if (!table || !head || table.querySelector('thead th')?.textContent.trim() !== '单据编号' || !document.getElementById('wb-movement-customer-filter') || document.getElementById('wb-movement-print-button')) return;
  const button = document.createElement('button');
  button.id = 'wb-movement-print-button'; button.type = 'button'; button.className = 'secondary'; button.textContent = '流水报表';
  button.addEventListener('click', () => showMovementReportDialog().catch(error => window.alert(error.message || '无法生成流水报表。')));
  (document.getElementById('wb-movement-filters') || head).append(button);
}

function installMovementCustomerFilter() {
  const table = document.querySelector('.table-panel table');
  const head = document.querySelector('.table-panel .table-head');
  if (!table || !head || table.querySelector('thead th')?.textContent.trim() !== '单据编号' || document.getElementById('wb-movement-customer-filter')) return;
  table.classList.add('wb-movement-table');
  head.classList.add('wb-movement-head');
  Promise.all([createLocalApi()('/partners'), createLocalApi()('/movements')]).then(([partners, movements]) => {
    if (!document.contains(head)) return;
    const select = document.createElement('select');
    select.id = 'wb-movement-customer-filter'; select.className = 'wb-customer-filter';
    select.setAttribute('aria-label', '按客户筛选');
    select.innerHTML = `<option value="">全部客户</option>${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}">${textForHtml(customer.name)}</option>`).join('')}`;
    select.value = movementCustomerFilter;
    const range = document.createElement('select');
    range.id = 'wb-movement-range-filter'; range.className = 'wb-customer-filter'; range.setAttribute('aria-label', '选择时间范围');
    range.innerHTML = '<option value="7d">最近7天</option><option value="30d">最近一个月</option><option value="custom">自定义日期</option>';
    const start = document.createElement('input');
    start.type = 'date'; start.id = 'wb-movement-start-filter'; start.className = 'wb-customer-filter'; start.title = '开始日期'; start.setAttribute('aria-label', '开始日期');
    const end = document.createElement('input');
    end.type = 'date'; end.id = 'wb-movement-end-filter'; end.className = 'wb-customer-filter'; end.title = '结束日期'; end.setAttribute('aria-label', '结束日期');
    const query = document.createElement('button');
    query.type = 'button'; query.className = 'primary wb-movement-query'; query.textContent = '查询';
    const reset = document.createElement('button');
    reset.type = 'button'; reset.className = 'secondary wb-movement-reset'; reset.textContent = '重置';
    const apply = () => {
      movementCustomerFilter = select.value;
      table.querySelectorAll('tbody tr').forEach(row => {
        const id = row.cells[0]?.textContent.trim();
        const movement = movements.find(item => item.id === id);
        const movementTime = Date.parse(String(movement?.createdAt || '').replace(' ', 'T').replaceAll('/', '-'));
        const now = new Date(); let startTime = -Infinity, endTime = Infinity;
        if (range.value === '7d') { const from = new Date(now); from.setDate(now.getDate() - 6); from.setHours(0, 0, 0, 0); startTime = from.getTime(); endTime = now.getTime(); }
        if (range.value === '30d') { const from = new Date(now); from.setDate(now.getDate() - 29); from.setHours(0, 0, 0, 0); startTime = from.getTime(); endTime = now.getTime(); }
        if (range.value === 'custom') { if (start.value) startTime = new Date(`${start.value}T00:00:00`).getTime(); if (end.value) endTime = new Date(`${end.value}T23:59:59.999`).getTime(); }
        const matchesCustomer = !movementCustomerFilter || movement?.customerId === movementCustomerFilter;
        const matchesTime = Number.isFinite(movementTime) && movementTime >= startTime && movementTime <= endTime;
        row.style.display = matchesCustomer && matchesTime ? '' : 'none';
        const productCell = row.cells[2];
        if (movement && productCell && !productCell.querySelector('.wb-movement-customer')) { const mark = document.createElement('small'); mark.className = 'wb-movement-customer'; mark.textContent = `客户：${movement.customerName || '待指定'}`; productCell.append(mark); }
      });
    };
    const toggleCustomDates = () => { const custom = range.value === 'custom'; start.hidden = !custom; end.hidden = !custom; };
    reset.addEventListener('click', () => { select.value = ''; range.value = '7d'; start.value = ''; end.value = ''; toggleCustomDates(); apply(); });
    const controls = document.createElement('div');
    controls.id = 'wb-movement-filters'; controls.className = 'wb-movement-filters';
    controls.innerHTML = '<span>筛选</span>';
    controls.append(select, range, start, end, query, reset);
    query.addEventListener('click', apply);
    select.addEventListener('change', apply); range.addEventListener('change', () => { toggleCustomDates(); apply(); }); start.addEventListener('change', apply); end.addEventListener('change', apply); head.append(controls); toggleCustomDates(); apply();
    installMovementMonthlyReportAction();
    installMovementPrintAction();
  });
}

async function showMovementEditDialog(movement) {
  const [partners, products] = await Promise.all([createLocalApi()('/partners'), createLocalApi()('/products')]);
  const overlay = document.createElement('div');
  overlay.className = 'wb-clear-overlay';
  const currentPrice = Number(movement.quantity) ? +(Number(movement.amount || 0) / Number(movement.quantity)).toFixed(2) : '';
  overlay.innerHTML = `<form class="wb-clear-dialog wb-movement-edit" role="dialog" aria-modal="true"><h2>修正出入库流水</h2><p>修正后会自动回算库存。已生成的历史月报快照不会被改写，如需更正历史月报请重新生成该客户月报。</p><label>客户<select name="customerId">${partners.customers.map(customer => `<option value="${textForHtml(customer.id)}" ${customer.id === movement.customerId ? 'selected' : ''}>${textForHtml(customer.name)}</option>`).join('')}</select></label><label>业务类型<select name="type"><option value="in" ${movement.type === 'in' ? 'selected' : ''}>采购入库</option><option value="out" ${movement.type === 'out' ? 'selected' : ''}>销售出库</option></select></label><label>商品<select name="productId"></select></label><label>数量<input name="quantity" type="number" min="1" value="${Number(movement.quantity)}" required/></label><label>单价<input name="price" type="number" min="0" step="0.01" value="${currentPrice}"/></label><label>发生时间<input name="createdAt" type="datetime-local" value="${textForHtml(String(movement.createdAt || '').replace(' ', 'T').slice(0, 16))}"/></label><label>往来单位<input name="partner" value="${textForHtml(movement.partner || '')}"/></label><label>经办人<input name="operator" value="${textForHtml(movement.operator || '')}"/></label><label style="grid-column:1/-1">备注<input name="note" value="${textForHtml(movement.note || '')}"/></label><div class="wb-clear-actions" style="grid-column:1/-1"><button class="cancel" type="button">取消</button><button class="confirm" type="submit">下一步：核对修正</button></div></form>`;
  const form = overlay.querySelector('form');
  const measurements = document.createElement('div');
  measurements.className = 'wb-movement-measurements wb-edit-measurements';
  measurements.innerHTML = `<label>本次总重量（kg）<small class="measurement-hint">按数量折算</small><input name="weight" type="number" min="0" step="any" value="${textForHtml(movement.weight ?? '')}"/></label><label>本次总体积（m³）<small class="measurement-hint">按数量折算</small><input name="volume" type="number" min="0" step="any" value="${textForHtml(movement.volume ?? '')}"/></label>`;
  form.elements.quantity.closest('label').after(measurements);
  const productSelect = form.elements.productId;
  const renderProducts = selectedId => {
    const customerId = form.elements.customerId.value;
    productSelect.innerHTML = products.filter(product => product.customerId === customerId).map(product => `<option value="${textForHtml(product.id)}" ${product.id === selectedId ? 'selected' : ''}>${textForHtml(product.name)}（库存 ${Number(product.stock)}${textForHtml(product.unit)}）</option>`).join('');
  };
  renderProducts(movement.productId);
  const weightInput = form.elements.weight, volumeInput = form.elements.volume, quantityInput = form.elements.quantity;
  const syncMeasurements = clearMissing => syncUnitMeasurements(products.find(item => item.id === productSelect.value), quantityInput.value, weightInput, volumeInput, clearMissing);
  productSelect.addEventListener('change', () => syncMeasurements(true));
  quantityInput.addEventListener('input', () => syncMeasurements(false));
  form.elements.customerId.addEventListener('change', () => { renderProducts(''); syncMeasurements(true); });
  form.querySelector('.cancel').addEventListener('click', () => overlay.remove());
  form.addEventListener('submit', event => {
    event.preventDefault();
    const values = Object.fromEntries(new FormData(form));
    const customer = partners.customers.find(item => item.id === values.customerId);
    if (!customer || !values.productId) { window.alert('请选择客户和商品。'); return; }
    const payload = { ...values, quantity:Number(values.quantity), price:values.price === '' ? undefined : Number(values.price), createdAt:values.createdAt ? values.createdAt.replace('T', ' ') : movement.createdAt };
    overlay.remove();
    showBatchConfirm({ type:payload.type, customerName:customer.name, items:[{ productId:payload.productId, quantity:payload.quantity, weight:payload.weight, volume:payload.volume }] }, () => createLocalApi().updateMovement(movement.id, payload));
  });
  document.body.append(overlay);
}

let loadingMovementEditor = false;
function installMovementEditor() {
  const table = document.querySelector('.table-panel table');
  if (!table || table.querySelector('thead th')?.textContent.trim() !== '单据编号' || table.querySelector('.wb-movement-edit-heading') || loadingMovementEditor) return;
  loadingMovementEditor = true;
  createLocalApi()('/movements').then(movements => {
    const header = document.createElement('th');
    header.className = 'wb-movement-edit-heading';
    header.textContent = '操作';
    table.querySelector('thead tr').append(header);
    table.querySelectorAll('tbody tr').forEach(row => {
      const movement = movements.find(item => item.id === row.cells[0]?.textContent.trim());
      const cell = document.createElement('td');
      const button = document.createElement('button');
      button.type = 'button'; button.className = 'secondary'; button.textContent = '修正';
      button.addEventListener('click', () => showMovementEditDialog(movement).catch(error => window.alert(error.message || '无法打开修正窗口。')));
      cell.append(button); row.append(cell);
    });
  }).finally(() => { loadingMovementEditor = false; });
}

let loadingProductRemarks = false;
function installProductRemarks() {
  const table = document.querySelector('.table-panel table');
  if (!table || table.querySelector('thead th')?.textContent.trim() !== '商品信息' || loadingProductRemarks) return;
  const headerRow = table.querySelector('thead tr');
  if (!headerRow.querySelector('.wb-remark-heading')) {
    const header = document.createElement('th');
    header.className = 'wb-remark-heading';
    header.textContent = '备注';
    headerRow.append(header);
  }
  loadingProductRemarks = true;
  createLocalApi()('/products').then(products => {
    table.querySelectorAll('tbody tr').forEach(row => {
      if (row.querySelector('.wb-note-cell')) return;
      const cells = row.querySelectorAll('td');
      const name = cells[0]?.querySelector('b')?.textContent.trim();
      const sku = cells[0]?.querySelector('small')?.textContent.trim();
      const category = cells[1]?.textContent.trim();
      const product = products.find(item => item.name === name && item.sku === sku && item.category === category);
      const note = document.createElement('td');
      note.className = 'wb-note-cell';
      note.textContent = product?.remark || '—';
      row.append(note);
    });
  }).finally(() => { loadingProductRemarks = false; });
}

function enableAutomaticUpdates() {
  if (!('serviceWorker' in navigator)) return;
  // The application data lives in IndexedDB, not in the Service Worker cache.
  // Retire previously registered workers to prevent stale cached scripts from
  // blocking a newly deployed version. unregister() does not delete IndexedDB.
  navigator.serviceWorker.getRegistrations()
    .then(registrations => Promise.all(registrations.map(registration => registration.unregister())))
    .catch(() => {});
}

function enablePageTopReset() {
  if (document.documentElement.dataset.wbTopReset) return;
  document.documentElement.dataset.wbTopReset = 'true';
  document.addEventListener('click', event => {
    if (!event.target.closest('.mobile-nav button, .side nav button')) return;
    setTimeout(() => window.scrollTo({ top:0, left:0, behavior:'auto' }), 0);
  });
}

function enableDashboardDataRefresh() {
  if (document.documentElement.dataset.wbDashboardRefresh) return;
  document.documentElement.dataset.wbDashboardRefresh = 'true';
  window.addEventListener('wareboss:data-loaded', () => {
    setTimeout(() => {
      const dashboard = document.querySelector('.dashboard');
      if (!dashboard) return;
      latestFlowKey = '';
      refreshDashboardCustomerStats(dashboard);
      installHomeFlowStats();
    }, 0);
  });
}

function installPageActions() {
  const importButton = document.querySelector('.backup-page .backup-card:not(#wb-excel-card) .import-button');
  const backupInput = document.querySelector('.backup-page input[accept="application/json,.json"]');
  if (importButton && backupInput && !importButton.dataset.localBound) {
    importButton.dataset.localBound = 'true';
    importButton.addEventListener('click', event => { event.preventDefault(); event.stopImmediatePropagation(); backupInput.click(); }, true);
  }
  const clearButton = document.querySelector('.backup-page .danger-card .danger-button');
  if (clearButton && !clearButton.dataset.localBound) {
    clearButton.dataset.localBound = 'true';
    clearButton.addEventListener('click', event => { event.preventDefault(); event.stopImmediatePropagation(); showClearDialog(); }, true);
  }
  installExcelActions();
  installReportSnapshotActions();
  installDashboardCustomerScope();
  installDashboardQuickActions();
  installHomeFlowStats();
  installHomeCustomerList();
  installCustomerProductFilter();
  installProductQuickActions();
  installMoreFunctionList();
  installCustomerAlerts();
  installCustomerStatistics();
  installMovementCustomerFilter();
  installMovementMonthlyReportAction();
  installMovementPrintAction();
  installMovementEditor();
  installMovementTableMeasurements();
  installProductRemarks();
  installMovementMeasurementInputs();
  installProductSeriesSuggestions();
}

function installMovementTableMeasurements() {
  const table = document.querySelector('.table-panel table');
  if (!table || table.querySelector('thead th')?.textContent.trim() !== '单据编号' || table.querySelector('.wb-measurement-heading')) return;
  createLocalApi()('/movements').then(movements => {
    const header = document.createElement('th');
    header.className = 'wb-measurement-heading';
    header.textContent = '重量 kg';
    const volumeHeader = document.createElement('th');
    volumeHeader.className = 'wb-measurement-heading';
    volumeHeader.textContent = '体积 m³';
    const quantityHeader = [...table.querySelectorAll('thead th')].find(item => item.textContent.trim() === '数量');
    if (!quantityHeader) return;
    quantityHeader.after(header, volumeHeader);
    table.querySelectorAll('tbody tr').forEach(row => {
      if (row.querySelector('.wb-measurement-cell')) return;
      const movement = movements.find(item => item.id === row.cells[0]?.textContent.trim());
      const weightCell = document.createElement('td');
      weightCell.className = 'wb-measurement-cell';
      weightCell.textContent = movement?.weight ?? '';
      const volumeCell = document.createElement('td');
      volumeCell.className = 'wb-measurement-cell';
      volumeCell.textContent = movement?.volume ?? '';
      row.cells[3]?.after(weightCell, volumeCell);
    });
  });
}

function installMovementMeasurementInputs() {
  const modal = document.querySelector('.modal');
  const title = modal?.querySelector('.modal-title h2')?.textContent.trim() || '';
  if (!modal || !/新建(采购入库单|销售出库单)/.test(title) || modal.querySelector('.wb-movement-measurements')) return;
  const quantityLabel = [...modal.querySelectorAll('label')].find(item => item.textContent.trim().startsWith('数量'));
  if (!quantityLabel) return;
  const fields = document.createElement('div');
  fields.className = 'wb-movement-measurements';
  fields.innerHTML = '<label>本次总重量（kg）<small class="measurement-hint">选填</small><input type="number" min="0" step="any" placeholder="可留空或手动填写"/></label><label>本次总体积（m³）<small class="measurement-hint">选填</small><input type="number" min="0" step="any" placeholder="可留空或手动填写"/></label>';
  quantityLabel.after(fields);
  const [weight, volume] = fields.querySelectorAll('input');
  const productLabel = [...modal.querySelectorAll('label')].find(item => item.textContent.trim().startsWith('型号'));
  const productSelect = productLabel?.querySelector('select');
  const quantityInput = quantityLabel.querySelector('input');
  const emit = () => window.dispatchEvent(new CustomEvent('wareboss:movement-form', { detail:{ weight:weight.value, volume:volume.value } }));
  const productsPromise = createLocalApi()('/products').catch(error => { window.console?.warn('Failed to load product measurements', error); return []; });
  const sync = clearMissing => { productsPromise.then(products => { syncUnitMeasurements(products.find(item => item.id === productSelect?.value), quantityInput.value, weight, volume, clearMissing); emit(); }); };
  productSelect?.addEventListener('change', () => sync(true));
  quantityInput.addEventListener('input', () => sync(false));
  weight.addEventListener('input', emit);
  volume.addEventListener('input', emit);
  sync(true);
}

function installProductSeriesSuggestions() {
  const modal = document.querySelector('.modal');
  if (!modal || !['新建商品', '编辑商品'].includes(modal.querySelector('.modal-title h2')?.textContent.trim())) return;
  const originalLabel = [...modal.querySelectorAll('label')].find(item => item.textContent.trim().startsWith('商品系列'));
  const input = originalLabel?.querySelector('input');
  if (!input || input.dataset.seriesBound) return;
  input.dataset.seriesBound = 'true';
  originalLabel.hidden = true;
  const modelLabel = [...modal.querySelectorAll('label')].find(item => item.textContent.trim().startsWith('型号名称'));
  const specLabel = [...modal.querySelectorAll('label')].find(item => item.textContent.trim().startsWith('规格'));
  const openingStock = [...modal.querySelectorAll('label')].find(item => item.textContent.trim().startsWith('初始库存'))?.querySelector('input');
  const title = modal.querySelector('.modal-title h2');
  const seriesLabel = document.createElement('label');
  seriesLabel.className = 'wb-product-series-select';
  seriesLabel.innerHTML = '商品系列<select required><option value="">请选择商品系列</option><option value="__new__">＋ 新增系列</option></select><small class="wb-series-hint">先选择系列，再选择已有型号或新增型号。</small>';
  const modelSelectLabel = document.createElement('label');
  modelSelectLabel.className = 'wb-product-model-select';
  modelSelectLabel.innerHTML = '型号（选择或新增）<select disabled><option value="">请先选择商品系列</option></select><small class="wb-series-hint">选择已有型号可进入编辑；选择“新增型号”后填写下方资料。</small>';
  modelLabel?.before(seriesLabel, modelSelectLabel);
  const weightLabel = document.createElement('label');
  weightLabel.innerHTML = '单件重量（kg，可选）<input type="number" min="0" step="any" placeholder="留空即可"/>';
  const volumeLabel = document.createElement('label');
  volumeLabel.innerHTML = '单件体积（m³，可选）<input type="number" min="0" step="any" placeholder="留空即可"/>';
  specLabel?.after(weightLabel, volumeLabel);
  const select = seriesLabel.querySelector('select');
  const modelSelect = modelSelectLabel.querySelector('select');
  const weightInput = weightLabel.querySelector('input');
  const volumeInput = volumeLabel.querySelector('input');
  const customer = modal.querySelector('select');
  const currentProductForm = () => ({ id:'', name:'', sku:'', category:input.value || '', spec:'', weight:weightInput.value, volume:volumeInput.value, unit:'个', stock:0, safeStock:0, cost:0, price:0, location:'', customerId:customer?.value || '' });
  const setForm = value => window.dispatchEvent(new CustomEvent('wareboss:product-form', { detail:value }));
  const emitMeasurements = () => setForm({ weight:weightInput.value, volume:volumeInput.value });
  weightInput.addEventListener('input', emitMeasurements);
  volumeInput.addEventListener('input', emitMeasurements);
  const setEditing = editing => { if (openingStock) { openingStock.disabled = editing; openingStock.title = editing ? '已有型号的库存请通过入库、出库或修正流水调整' : ''; } };
  const setSeries = value => { input.value = value; input.dispatchEvent(new Event('input', { bubbles:true })); input.dispatchEvent(new Event('change', { bubbles:true })); };
  const render = products => {
    const series = [...new Set(products.filter(item => !customer?.value || item.customerId === customer.value).map(item => item.category || '其他'))];
    if (input.value && !series.includes(input.value)) series.push(input.value);
    select.innerHTML = `<option value="">请选择商品系列</option>${series.map(item => `<option value="${textForHtml(item)}">${textForHtml(item)}</option>`).join('')}<option value="__new__">＋ 新增系列</option>`;
    select.value = input.value || '';
  };
  createLocalApi()('/products').then(products => {
    render(products);
    const renderModels = series => {
      const models = products.filter(item => item.customerId === customer?.value && item.category === series);
      modelSelect.disabled = !series;
      modelSelect.innerHTML = series ? `<option value="">请选择已有型号或新增</option>${models.map(item => `<option value="${textForHtml(item.id)}">${textForHtml(item.sku || item.name)} · ${textForHtml(item.spec || '无规格')}</option>`).join('')}<option value="__new__">＋ 新增型号</option>` : '<option value="">请先选择商品系列</option>';
      modelSelect.value = '';
    };
    customer?.addEventListener('change', () => { setSeries(''); render(products); renderModels(''); setForm(currentProductForm()); setEditing(false); title.textContent = '新建商品'; });
    select.addEventListener('change', () => {
      let series = select.value;
      if (series === '__new__') series = window.prompt('请输入新商品系列名称，例如：新风、配件')?.trim() || '';
      if (!series) { select.value = input.value || ''; return; }
      setSeries(series); render(products); renderModels(series); setForm(currentProductForm()); setEditing(false); title.textContent = '新建商品';
    });
    modelSelect.addEventListener('change', () => {
      if (modelSelect.value === '__new__') { setForm(currentProductForm()); setEditing(false); title.textContent = '新建商品'; return; }
      const selected = products.find(item => item.id === modelSelect.value);
      if (!selected) return;
      setForm({ ...selected });
      weightInput.value = selected.weight ?? '';
      volumeInput.value = selected.volume ?? '';
      setSeries(selected.category || '其他');
      setEditing(true);
      title.textContent = '编辑商品';
    });
    if (input.value) renderModels(input.value);
  });
}

export function installLocalShell() {
  injectStyle();
  enableAutomaticUpdates();
  enablePageTopReset();
  enableDashboardDataRefresh();
  const refresh = () => { installAccountChip(); installPageActions(); };
  let refreshQueued = false;
  let observedShell = null;
  let observedMain = null;
  let shellObserver = null;
  let mainObserver = null;
  const scheduleRefresh = () => {
    if (refreshQueued) return;
    refreshQueued = true;
    setTimeout(() => {
      refreshQueued = false;
      refresh();
      const shell = document.querySelector('.shell');
      const main = shell?.querySelector('main');
      if (shell && shell !== observedShell) {
        shellObserver?.disconnect();
        observedShell = shell;
        shellObserver = new MutationObserver(scheduleRefresh);
        shellObserver.observe(shell, { childList:true });
      }
      if (main && main !== observedMain) {
        mainObserver?.disconnect();
        observedMain = main;
        mainObserver = new MutationObserver(scheduleRefresh);
        mainObserver.observe(main, { childList:true });
      }
    }, 0);
  };
  const appRoot = document.getElementById('app');
  if (appRoot) new MutationObserver(scheduleRefresh).observe(appRoot, { childList:true });
  window.addEventListener('wareboss:data-loaded', scheduleRefresh);
  scheduleRefresh();
  if (!ACCOUNTS[localStorage.getItem(SESSION_KEY)]) showLogin();
}
