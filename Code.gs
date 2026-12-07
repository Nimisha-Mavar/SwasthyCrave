/**
 * SWASTHY CRAVE - Stall Manager backend
 * Spreadsheet: 1QiXX3l-bwTY_bnnn3j6dx-t2N94WLL8Hh0ViPAJv1SQ
 * Deploy as Web app. Execute as: Me. Access: Anyone (or your chosen access policy).
 *
 * CHANGES IN THIS VERSION
 *  - new action updateExpense  (edit an expense)
 *  - new action deleteExpense  (delete an expense)
 *  - new action deleteBurning  (delete a wasted-food record)
 *  - saveBurning accepts deductStock=Yes to remove the dish's recipe ingredients from stock
 */
const SPREADSHEET_ID = '1QiXX3l-bwTY_bnnn3j6dx-t2N94WLL8Hh0ViPAJv1SQ';

const HEADERS = {
  Menu: ['id','name','size','price','emoji','active'],
  Sales: ['id','time','saleDate','items','payment','total','status','cost'],
  SaleItems: ['saleId','saleDate','product','qty','unitPrice','revenue','recipeCost','grossProfit','costKnown'],
  Ingredients: ['id','name','unit','minStock','stock','avgCost','referenceRate','active'],
  Recipes: ['product','ingredient','qty'],
  IngredientPurchases: ['id','date','ingredient','qty','unit','referenceRate','actualRate','amount','savings','note'],
  Expenses: ['id','date','amount','category','note','emoji'],
  Burning: ['id','date','product','qty','amount','reason','note'],
  StockAdjustments: ['id','date','ingredient','delta','reason','note']
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  let result;
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    ensureSheets_(ss);
    result = route_(ss, p);
  } catch (err) {
    result = {success:false, error:String(err && err.message ? err.message : err)};
  }
  const json = JSON.stringify(result);
  const callback = String(p.callback || '');
  if (callback && /^[a-zA-Z_$][0-9a-zA-Z_$.[\]]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  // Supports form-encoded clients as well as the JSONP GET client.
  const p = Object.assign({}, (e && e.parameter) || {});
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    ensureSheets_(ss);
    const result = route_(ss, p);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({success:false,error:String(err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function route_(ss, p) {
  const action = String(p.action || '');
  const readActions = {
    getAll: () => getAll_(ss),
    getMenu: () => rows_(ss,'Menu'),
    getSales: () => rows_(ss,'Sales'),
    getIngredients: () => rows_(ss,'Ingredients'),
    getRecipes: () => rows_(ss,'Recipes'),
    getPurchases: () => rows_(ss,'IngredientPurchases'),
    getExpenses: () => rows_(ss,'Expenses'),
    getBurning: () => rows_(ss,'Burning'),
    health: () => ({spreadsheetName:ss.getName(), spreadsheetId:SPREADSHEET_ID})
  };
  if (readActions[action]) return {success:true,data:readActions[action]()};

  return withLock_(() => {
    switch (action) {
      case 'saveMenu': return saveMenu_(ss, parse_(p.menu, []));
      case 'deleteMenu': return deleteById_(ss,'Menu',p.id);
      case 'saveIngredient': return saveIngredient_(ss,p);
      case 'deleteIngredient': return deleteIngredient_(ss,p.id);
      case 'saveRecipe': return saveRecipe_(ss,p);
      case 'deleteRecipe': return deleteRecipe_(ss,p.product);
      case 'savePurchase': return savePurchase_(ss,p);
      case 'saveExpense': return saveExpense_(ss,p);
      case 'updateExpense': return updateExpense_(ss,p);
      case 'deleteExpense': return deleteById_(ss,'Expenses',p.id);
      case 'saveBurning': return saveBurning_(ss,p);
      case 'deleteBurning': return deleteById_(ss,'Burning',p.id);
      case 'adjustStock': return adjustStock_(ss,p);
      case 'saveSale': return saveSale_(ss,p);
      case 'importSales': return importSales_(ss,parse_(p.sales,[]));
      default: return {success:false,error:'Unknown action: '+action};
    }
  });
}

function ensureSheets_(ss) {
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const expected = HEADERS[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1,1,1,expected.length).setValues([expected]);
      sh.setFrozenRows(1);
      return;
    }
    const lastCol = Math.max(1,sh.getLastColumn());
    const existing = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(x=>String(x).trim());
    const missing = expected.filter(h=>existing.indexOf(h) < 0);
    if (missing.length) sh.getRange(1,lastCol+1,1,missing.length).setValues([missing]);
    // Give legacy menu/ingredient rows stable IDs without clearing or rewriting their data.
    const hsNow = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
    const idCol = hsNow.indexOf('id') + 1;
    if (idCol > 0 && sh.getLastRow() > 1) {
      const ids = sh.getRange(2,idCol,sh.getLastRow()-1,1).getValues();
      let changed = false;
      for (let i=0;i<ids.length;i++) {
        if (!ids[i][0]) { ids[i][0] = Utilities.getUuid(); changed = true; }
      }
      if (changed) sh.getRange(2,idCol,ids.length,1).setValues(ids);
    }
    const activeCol = hsNow.indexOf('active') + 1;
    if (activeCol > 0 && sh.getLastRow() > 1) {
      const active = sh.getRange(2,activeCol,sh.getLastRow()-1,1).getValues();
      let changedActive = false;
      for (let i=0;i<active.length;i++) if (!active[i][0]) { active[i][0]='Yes'; changedActive=true; }
      if (changedActive) sh.getRange(2,activeCol,active.length,1).setValues(active);
    }
    sh.setFrozenRows(1);
  });
}

function rows_(ss,name) {
  const sh=ss.getSheetByName(name);
  if (!sh || sh.getLastRow()<2) return [];
  const values=sh.getDataRange().getValues(), headers=values[0].map(String);
  const tz=ss.getSpreadsheetTimeZone();
  return values.slice(1).filter(r=>r.some(v=>v!=='' && v!==null)).map(r=>{
    const o={};
    headers.forEach((h,i)=>{
      let v=r[i];
      if (v instanceof Date) v=Utilities.formatDate(v,tz,h==='date'||h==='saleDate'?'yyyy-MM-dd':'yyyy-MM-dd HH:mm:ss');
      o[h]=v;
    });
    return o;
  });
}
function getAll_(ss) {
  const out={};
  Object.keys(HEADERS).forEach(n=>out[n]=rows_(ss,n));
  return out;
}
function sheet_(ss,name){return ss.getSheetByName(name);}
function headers_(sh){return sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];}
function append_(ss,name,obj){
  const sh=sheet_(ss,name), hs=headers_(sh);
  sh.appendRow(hs.map(h=>obj[h]===undefined?'':obj[h]));
}
function parse_(s,fallback){try{return s?JSON.parse(s):fallback;}catch(e){throw new Error('Invalid JSON input');}}
function n_(v){const x=Number(v);return Number.isFinite(x)?x:0;}
function key_(v){return String(v||'').trim().toLowerCase();}
function id_(){return Utilities.getUuid();}
function today_(){return Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');}
function withLock_(fn){const l=LockService.getScriptLock();l.waitLock(20000);try{return fn();}finally{l.releaseLock();}}
function findRow_(ss,name,id){
  const sh=sheet_(ss,name), hs=headers_(sh), ix=hs.indexOf('id');
  if(ix<0)return 0;
  if (sh.getLastRow() < 2) return 0;
  const vals=sh.getRange(2,ix+1,sh.getLastRow()-1,1).getDisplayValues();
  for(let i=0;i<vals.length;i++)if(String(vals[i][0])===String(id))return i+2;
  return 0;
}
function updateById_(ss,name,id,obj){
  const sh=sheet_(ss,name), row=findRow_(ss,name,id);
  if(!row)return false;
  const hs=headers_(sh); hs.forEach((h,i)=>{if(obj[h]!==undefined)sh.getRange(row,i+1).setValue(obj[h]);});
  return true;
}
function deleteById_(ss,name,id){
  const row=findRow_(ss,name,id); if(!row)return {success:false,error:'Record not found'};
  sheet_(ss,name).deleteRow(row); return {success:true};
}
function saveMenu_(ss,items){
  if(!Array.isArray(items))return {success:false,error:'Menu must be an array'};
  items.forEach(m=>{
    const name=String(m.name||'').trim(); if(!name)throw new Error('Dish name is required');
    const id=String(m.id||id_());
    const obj={id,name,size:String(m.size||'Regular'),price:n_(m.price),emoji:String(m.emoji||'🍽️'),active:m.active===false?'No':'Yes'};
    if(!updateById_(ss,'Menu',id,obj))append_(ss,'Menu',obj);
  });
  return {success:true,data:rows_(ss,'Menu')};
}
function saveIngredient_(ss,p){
  const name=String(p.name||'').trim(); if(!name)throw new Error('Ingredient name is required');
  const all=rows_(ss,'Ingredients'), old=all.find(x=>String(x.id)===String(p.id))||all.find(x=>key_(x.name)===key_(name));
  const obj={id:old?old.id:(p.id||id_()),name,unit:String(p.unit||'g'),minStock:n_(p.minStock),stock:old?n_(old.stock):0,avgCost:old?n_(old.avgCost):0,referenceRate:n_(p.referenceRate),active:'Yes'};
  if(old)updateById_(ss,'Ingredients',old.id,obj);else append_(ss,'Ingredients',obj);
  return {success:true};
}
function deleteIngredient_(ss,id){
  const used=rows_(ss,'Recipes').some(r=>key_(r.ingredient)===key_(rows_(ss,'Ingredients').find(x=>String(x.id)===String(id))?.name));
  if(used)return {success:false,error:'Remove this ingredient from recipes before deleting it.'};
  return deleteById_(ss,'Ingredients',id);
}
function saveRecipe_(ss,p){
  const product=String(p.product||'').trim(), list=parse_(p.ingredients,[]);
  if(!product||!list.length)throw new Error('Choose a dish and add at least one ingredient');
  const names=rows_(ss,'Ingredients').map(x=>key_(x.name));
  list.forEach(x=>{if(!names.includes(key_(x.ingredient)))throw new Error('Unknown ingredient: '+x.ingredient);if(n_(x.qty)<=0)throw new Error('Recipe quantity must be above zero');});
  const sh=sheet_(ss,'Recipes'), vals=sh.getDataRange().getDisplayValues();
  for(let i=vals.length-1;i>=1;i--)if(key_(vals[i][0])===key_(product))sh.deleteRow(i+1);
  list.forEach(x=>append_(ss,'Recipes',{product,ingredient:String(x.ingredient),qty:n_(x.qty)}));
  return {success:true};
}
function deleteRecipe_(ss,product){
  const sh=sheet_(ss,'Recipes'), vals=sh.getDataRange().getDisplayValues();
  for(let i=vals.length-1;i>=1;i--)if(key_(vals[i][0])===key_(product))sh.deleteRow(i+1);
  return {success:true};
}
function savePurchase_(ss,p){
  const ing=rows_(ss,'Ingredients'), item=ing.find(x=>String(x.id)===String(p.ingredientId))||ing.find(x=>key_(x.name)===key_(p.ingredient));
  if(!item)throw new Error('Select a valid ingredient');
  const qty=n_(p.qty), ref=n_(p.referenceRate), actual=n_(p.actualRate);
  if(qty<=0||actual<0||ref<0)throw new Error('Enter valid quantity and rates');
  const amount=round2_(qty*actual), savings=round2_(qty*(ref-actual));
  const stock=n_(item.stock), oldValue=stock*n_(item.avgCost), newStock=stock+qty;
  const avg=newStock>0?(oldValue+amount)/newStock:0;
  updateById_(ss,'Ingredients',item.id,{stock:newStock,avgCost:round4_(avg),referenceRate:ref});
  append_(ss,'IngredientPurchases',{id:id_(),date:p.date||today_(),ingredient:item.name,qty,unit:item.unit,referenceRate:ref,actualRate:actual,amount,savings,note:p.note||''});
  return {success:true,amount,savings,newStock};
}
function saveExpense_(ss,p){
  const amount=n_(p.amount); if(amount<=0)throw new Error('Expense amount must be above zero');
  append_(ss,'Expenses',{id:id_(),date:p.date||today_(),amount,category:p.category||'Other',note:p.note||'',emoji:p.emoji||'🧾'});
  return {success:true};
}
// NEW: edit an existing expense
function updateExpense_(ss,p){
  const amount=n_(p.amount); if(amount<=0)throw new Error('Expense amount must be above zero');
  const ok=updateById_(ss,'Expenses',p.id,{
    date:p.date||today_(),
    amount,
    category:p.category||'Other',
    note:p.note||''
  });
  if(!ok)return {success:false,error:'Expense not found'};
  return {success:true};
}
// CHANGED: optional deductStock=Yes removes the dish's recipe ingredients from stock.
// "product" must match the Recipes sheet key, e.g. "Chocolate Oats Bowl (Regular)".
function saveBurning_(ss,p){
  const amount=n_(p.amount); if(amount<0)throw new Error('Wasted amount cannot be negative');
  const product=String(p.product||'').trim();
  if(!product)throw new Error('Enter the product or item name');
  const qty=Math.max(0,n_(p.qty));
  if(String(p.deductStock)==='Yes' && qty>0){
    const ingredients=rows_(ss,'Ingredients');
    const recipe=rows_(ss,'Recipes').filter(r=>key_(r.product)===key_(product));
    const need={};
    recipe.forEach(r=>{
      const ing=ingredients.find(x=>key_(x.name)===key_(r.ingredient));
      if(ing)need[ing.id]=(need[ing.id]||0)+n_(r.qty)*qty;
    });
    Object.keys(need).forEach(id=>{
      const ing=ingredients.find(x=>String(x.id)===String(id));
      updateById_(ss,'Ingredients',id,{stock:Math.max(0,round4_(n_(ing.stock)-need[id]))});
    });
  }
  append_(ss,'Burning',{id:id_(),date:p.date||today_(),product,qty,amount,reason:p.reason||'Unsold',note:p.note||''});
  return {success:true};
}
function adjustStock_(ss,p){
  const item=rows_(ss,'Ingredients').find(x=>String(x.id)===String(p.ingredientId));
  if(!item)throw new Error('Ingredient not found');
  const delta=n_(p.delta), next=round4_(n_(item.stock)+delta);
  if(next<0)throw new Error('Stock cannot go below zero');
  updateById_(ss,'Ingredients',item.id,{stock:next});
  append_(ss,'StockAdjustments',{id:id_(),date:p.date||today_(),ingredient:item.name,delta,reason:p.reason||'Correction',note:p.note||''});
  return {success:true,stock:next};
}
function saveSale_(ss,p){
  const lines=parse_(p.lines,[]);
  if(!lines.length)throw new Error('Add at least one item to the sale');
  const ingredients=rows_(ss,'Ingredients'), recipes=rows_(ss,'Recipes'), menu=rows_(ss,'Menu');
  const need={}, saleLines=[]; let total=0,cost=0,allCostsKnown=true;
  lines.forEach(line=>{
    const product=String(line.product||'').trim(), qty=Math.max(1,Math.floor(n_(line.qty)));
    const dish=menu.find(m=>String(m.id)===String(line.menuId))||menu.find(m=>key_(m.name+' ('+m.size+')')===key_(product))||menu.find(m=>key_(m.name)===key_(product));
    if(!dish)throw new Error('Dish not found: '+product);
    const unitPrice=n_(line.unitPrice!==undefined?line.unitPrice:dish.price), revenue=qty*unitPrice;
    const recipe=recipes.filter(r=>key_(r.product)===key_(dish.name+' ('+dish.size+')')||key_(r.product)===key_(dish.name));
    let lineCost=0, known=recipe.length>0;
    if(!known)allCostsKnown=false;
    recipe.forEach(r=>{
      const ing=ingredients.find(x=>key_(x.name)===key_(r.ingredient));
      if(!ing){known=false;allCostsKnown=false;return;}
      const used=n_(r.qty)*qty; need[ing.id]=(need[ing.id]||0)+used;
      lineCost+=used*n_(ing.avgCost);
    });
    total+=revenue; cost+=lineCost;
    saleLines.push({product:dish.name+' ('+dish.size+')',qty,unitPrice,revenue,recipeCost:round2_(lineCost),grossProfit:round2_(revenue-lineCost),costKnown:known?'Yes':'No'});
  });
  // Enforce stock only for ingredients with recipes; no-recipe dishes can still be sold but cost is marked unknown.
  const shortages=[];
  Object.keys(need).forEach(id=>{const x=ingredients.find(i=>String(i.id)===String(id));if(x&&n_(x.stock)<need[id])shortages.push(x.name+' (need '+need[id]+' '+x.unit+', have '+x.stock+')');});
  if(shortages.length)throw new Error('Insufficient stock: '+shortages.join(', '));
  Object.keys(need).forEach(id=>{const x=ingredients.find(i=>String(i.id)===String(id));updateById_(ss,'Ingredients',id,{stock:round4_(n_(x.stock)-need[id])});});
  const saleId=String(p.id||('#SC-'+Utilities.getUuid().slice(0,8)));
  const date=p.saleDate||today_();
  append_(ss,'Sales',{id:saleId,time:p.time||new Date(),saleDate:date,items:saleLines.map(x=>x.qty+' × '+x.product).join(', '),payment:p.payment||'UPI',total:round2_(total),status:'Paid',cost:round2_(cost)});
  saleLines.forEach(x=>append_(ss,'SaleItems',{saleId,saleDate:date,product:x.product,qty:x.qty,unitPrice:x.unitPrice,revenue:x.revenue,recipeCost:x.recipeCost,grossProfit:x.grossProfit,costKnown:x.costKnown}));
  return {success:true,id:saleId,total:round2_(total),cost:round2_(cost),costsKnown:allCostsKnown};
}
function importSales_(ss,list){
  if(!Array.isArray(list)||!list.length)throw new Error('No sales rows provided');
  let added=0,skipped=0;
  const existing=new Set(rows_(ss,'Sales').map(x=>String(x.id)));
  list.forEach((s,i)=>{
    const id=String(s.id||s.orderId||s.order||('IMPORTED-'+Date.now()+'-'+i));
    if(existing.has(id)){skipped++;return;}
    const date=String(s.saleDate||s['sale date']||s.date||'').slice(0,10);
    append_(ss,'Sales',{id,time:s.time||s['date/time']||'',saleDate:date,items:s.items||s.item||'',payment:s.payment||s.paymentMethod||'',total:n_(s.total||s.amount),status:s.status||'Imported',cost:''});
    added++;
  });
  return {success:true,added,skipped,note:'Imported historic sales have no recipe cost until their original item quantities and recipes are known.'};
}
function round2_(x){return Math.round((x+Number.EPSILON)*100)/100;}
function round4_(x){return Math.round((x+Number.EPSILON)*10000)/10000;}