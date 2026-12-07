/**
 * MININ backend — Google Apps Script
 * Configure Script Properties:
 * BOT_TOKEN, ADMIN_CHAT_ID
 * Deploy as Web app: Execute as Me, access Anyone.
 * IMPORTANT: frontend must send Telegram WebApp initData; never accept userId from client.
 */
const MININ_REWARD_NANO = 50000; // 0.00005 MININ with 9 decimals
const MININ_DECIMALS = 9;
const MININ_JETTON_MASTER = "EQBqXVBLj0L5jpV0NJmiqUDURQcGU7uCMwFf3uSQTv-gO_nH";

function doGet() {
  return json_({ ok: true, app: "MININ", version: 1 });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e && e.postData && e.postData.contents || "{}");
    const user = verifyInitData_(String(body.initData || ""));
    if (!user) return json_({ ok: false, error: "Не удалось подтвердить Telegram-аккаунт. Откройте приложение через Telegram." });

    const users = sheet_("Users", ["UserID","Username","BalanceNano","Clicks","CreatedAt","LastSeen"]);
    const withdrawals = sheet_("Withdrawals", ["RequestID","CreatedAt","UserID","Username","Wallet","AmountNano","Status","AdminNote","PaidAt","TxHash"]);
    lock.waitLock(10000);
    try {
      const row = findUserRow_(users, user.id);
      if (body.action === "bootstrap") {
        const userRow = row || createUser_(users, user);
        users.getRange(userRow, 3, 1, 4).setValues([[
          Number(users.getRange(userRow,3).getValue()) || 0,
          Number(users.getRange(userRow,4).getValue()) || 0,
          users.getRange(userRow,5).getValue() || new Date(),
          new Date()
        ]]);
        return json_({ok:true,user:{id:String(user.id),username:username_(user)},balanceNano:Number(users.getRange(userRow,3).getValue())||0,clicks:Number(users.getRange(userRow,4).getValue())||0});
      }
      if (body.action === "mine") {
        const userRow = row || createUser_(users,user);
        const current = Number(users.getRange(userRow,3).getValue()) || 0;
        const clicks = Number(users.getRange(userRow,4).getValue()) || 0;
        const next = current + MININ_REWARD_NANO;
        users.getRange(userRow,2).setValue(username_(user));
        users.getRange(userRow,3,1,3).setValues([[next,clicks+1,users.getRange(userRow,5).getValue()||new Date()]]);
        users.getRange(userRow,6).setValue(new Date());
        return json_({ok:true,balanceNano:next,clicks:clicks+1,rewardNano:MININ_REWARD_NANO});
      }
      if (body.action === "withdraw") {
        if (!row) return json_({ok:false,error:"Аккаунт не найден"});
        const wallet = String(body.wallet||"").trim();
        const amountNano = parseNano_(body.amount);
        if (!/^(UQ|EQ)[A-Za-z0-9_-]{46}$/.test(wallet)) return json_({ok:false,error:"Проверьте TON-адрес кошелька"});
        if (!amountNano || amountNano <= 0) return json_({ok:false,error:"Укажите корректную сумму"});
        const balance = Number(users.getRange(row,3).getValue())||0;
        if (amountNano > balance) return json_({ok:false,error:"Недостаточно MININ на балансе"});
        const requestId = Utilities.getUuid();
        users.getRange(row,3).setValue(balance-amountNano);
        withdrawals.appendRow([requestId,new Date(),String(user.id),username_(user),wallet,amountNano,"pending","","",""]);
        const amountText = formatNano_(amountNano);
        let adminNotified = true;
        let notificationError = "";
        try {
          sendAdmin_("🪙 Новая заявка на вывод MININ\nИгрок: "+username_(user)+" (ID "+user.id+")\nСумма: "+amountText+" MININ\nTON-кошелёк: "+wallet+"\nЗаявка: "+requestId+"\nСтатус: ожидает ручной выплаты");
        } catch (notifyErr) {
          adminNotified = false;
          notificationError = String(notifyErr && notifyErr.message || notifyErr);
          console.error("MININ withdrawal notification failed: " + notificationError);
        }
        return json_({ok:true,requestId,status:"pending",adminNotified:adminNotified,notificationError:notificationError,balanceNano:balance-amountNano});
      }
      if (body.action === "withdraw_history") {
        const all = withdrawals.getDataRange().getValues(), items=[];
        for(let i=all.length-1;i>=1;i--) if(String(all[i][2])===String(user.id)) items.push({requestId:String(all[i][0]),date:all[i][1],amountNano:Number(all[i][5])||0,status:String(all[i][6])});
        return json_({ok:true,withdrawals:items.slice(0,30)});
      }
      return json_({ok:false,error:"Неизвестное действие"});
    } finally { lock.releaseLock(); }
  } catch(err) {
    return json_({ok:false,error:String(err && err.message || err)});
  }
}

function verifyInitData_(initData) {
  try {
    const token = PropertiesService.getScriptProperties().getProperty("BOT_TOKEN");
    if (!token || !initData) return null;
    const params = {};
    initData.split("&").forEach(part=>{const p=part.indexOf("=");if(p<0)return;params[decodeURIComponent(part.slice(0,p))]=decodeURIComponent(part.slice(p+1).replace(/\+/g," "));});
    const hash=params.hash||"", authDate=Number(params.auth_date||0);
    if(!/^[a-f0-9]{64}$/i.test(hash) || !authDate || Math.abs(Date.now()/1000-authDate)>86400) return null;
    const check=Object.keys(params).filter(k=>k!=="hash").sort().map(k=>k+"="+params[k]).join("\n");
    const secret=Utilities.computeHmacSha256Signature("WebAppData",token);
    const calculated=Utilities.computeHmacSha256Signature(check,secret).map(b=>(b&255).toString(16).padStart(2,"0")).join("");
    if(calculated.length!==hash.length) return null;
    let diff=0;for(let i=0;i<hash.length;i++)diff|=calculated.charCodeAt(i)^hash.toLowerCase().charCodeAt(i);
    if(diff!==0)return null;
    const user=JSON.parse(params.user||"null");
    return user && /^\d+$/.test(String(user.id)) ? user : null;
  } catch(e){return null;}
}
function sheet_(name,headers){const ss=SpreadsheetApp.getActiveSpreadsheet();let s=ss.getSheetByName(name);if(!s){s=ss.insertSheet(name);s.appendRow(headers);}return s;}
function findUserRow_(s,id){const v=s.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id))return i+1;return 0;}
function createUser_(s,u){s.appendRow([String(u.id),username_(u),0,0,new Date(),new Date()]);return s.getLastRow();}
function username_(u){return [u.first_name||"",u.last_name||""].filter(Boolean).join(" ")|| (u.username?"@"+u.username:"Игрок");}
function parseNano_(v){const n=String(v??"").trim();if(!/^\d+(\.\d{1,9})?$/.test(n))return 0;const p=n.split(".");return Number(p[0])*1e9+Number((p[1]||"").padEnd(9,"0"));}
function formatNano_(n){return (Number(n)/1e9).toFixed(9).replace(/0+$/,"").replace(/\.$/,"");}
function sendAdmin_(message){const p=PropertiesService.getScriptProperties(),token=p.getProperty("BOT_TOKEN"),chat=p.getProperty("ADMIN_CHAT_ID");if(!token||!chat)throw new Error("Не настроены BOT_TOKEN и ADMIN_CHAT_ID");const r=UrlFetchApp.fetch("https://api.telegram.org/bot"+token+"/sendMessage",{method:"post",contentType:"application/json",payload:JSON.stringify({chat_id:chat,text:message}),muteHttpExceptions:true});const data=JSON.parse(r.getContentText()||"{}");if(!data.ok)throw new Error("Telegram не принял уведомление: "+(data.description||r.getResponseCode()));}
function json_(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
