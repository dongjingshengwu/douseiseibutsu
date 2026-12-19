// 動靜生物合同会社 — enquiry form setup. Run setupContactForm once
// from the company Google account. Do not run handleContactSubmit manually.
const COMPANY_EMAIL = 'dongjingshengwu@gmail.com';
const COMPANY_NAME = '動靜生物合同会社';
const SITE = 'https://douseiseibutsu.com/';
const F = {
  language: '返信言語 / 回覆語言 / Reply language / 회신 언어',
  name: 'お名前 / 姓名 / Name / 이름',
  farm: '会社・農園名 / 公司或農園 / Company or farm / 회사·농장',
  email: 'メールアドレス / 電子郵件 / Email / 이메일',
  phone: '電話番号 / 電話 / Phone / 전화',
  type: 'お問い合わせの種類 / 諮詢類別 / Enquiry type / 문의 유형',
  crop: '地域・作物・面積・花期・希望群数 / 地區・作物・面積・花期・群數 / Region, crop, area, bloom and colony count / 지역·작물·면적·개화기·봉군 수',
  message: 'お問い合わせ内容 / 諮詢內容 / Message / 문의 내용',
  consent: '個人情報の取扱い / 個人資料 / Privacy / 개인정보'
};
function setupContactForm() {
  if (Session.getEffectiveUser().getEmail().toLowerCase() !== COMPANY_EMAIL) {
    throw new Error('Please sign in as ' + COMPANY_EMAIL + ' before running setup.');
  }
  const props = PropertiesService.getScriptProperties();
  let form;
  if (props.getProperty('FORM_ID')) {
    form = FormApp.openById(props.getProperty('FORM_ID'));
  } else {
  form = FormApp.create(COMPANY_NAME + '｜お問い合わせ / Contact', false);
  form.setDescription('蜂群販売・貸出、受粉支援など、お気軽にご相談ください。\n歡迎諮詢蜂群銷售、租賃及授粉支援。\nEnquiries about bee colonies, rental and pollination are welcome.\n봉군 판매·대여 및 수분 지원을 문의해 주세요.');
  form.setConfirmationMessage('お問い合わせを受け付けました。確認後ご連絡いたします。\n已收到您的諮詢。確認後將與您聯絡。\nYour enquiry has been recorded. We will contact you after review.\n문의가 접수되었습니다. 확인 후 연락드리겠습니다。');
  form.setCollectEmail(false);
  form.setLimitOneResponsePerUser(false);
  form.setPublishingSummary(false);
  form.setAllowResponseEdits(false);
  form.setShowLinkToRespondAgain(false);
  form.addListItem().setTitle(F.language).setChoiceValues(['日本語','繁體中文','English','한국어']).setRequired(true);
  const maxText = (n) => FormApp.createTextValidation().requireTextLengthLessThanOrEqualTo(n).build();
  form.addTextItem().setTitle(F.name).setValidation(maxText(120)).setRequired(true);
  form.addTextItem().setTitle(F.farm).setValidation(maxText(160));
  form.addTextItem().setTitle(F.email).setValidation(FormApp.createTextValidation().requireTextIsEmail().build()).setRequired(true);
  form.addTextItem().setTitle(F.phone).setValidation(maxText(50));
  form.addListItem().setTitle(F.type).setChoiceValues([
    '蜂群購入 / 蜂群購買 / Colony purchase / 봉군 구매',
    '蜂群貸出 / 蜂群租賃 / Colony rental / 봉군 대여',
    '受粉支援 / 授粉支援 / Pollination support / 수분 지원',
    'マメコバチ / 壁蜂 / Mason bees / 가위벌',
    'クロマルハナバチ / 熊蜂 / Bumblebees / 뒤영벌',
    '蜂蜜・蜂産品 / 蜂蜜及蜂產品 / Honey and bee products / 벌꿀·양봉산물',
    '養蜂資材 / 養蜂資材 / Beekeeping equipment / 양봉 자재',
    '養蜂体験 / 養蜂體驗 / Beekeeping experience / 양봉 체험',
    'その他 / 其他 / Other / 기타'
  ]).setRequired(true);
  form.addTextItem().setTitle(F.crop).setValidation(maxText(300));
  form.addParagraphTextItem().setTitle(F.message).setHelpText('作物名、栽培面積、花期、群数など（必要に応じて） / 作物、面積、花期、群數等 / Crop, area, bloom, colony count if relevant / 작물, 면적, 개화기, 봉군 수 등').setValidation(FormApp.createParagraphTextValidation().requireTextLengthLessThanOrEqualTo(3000).build()).setRequired(true);
  form.addCheckboxItem().setTitle(F.consent).setHelpText(
    '入力情報はお問い合わせへの回答・連絡・対応記録の管理に使用し、Googleのサービスで保管します。法令に基づく場合等を除き、目的外利用や第三者提供は行いません。お問い合わせ先：' + COMPANY_EMAIL +
    '\n資料僅用於回覆、聯絡及諮詢記錄管理，並儲存於Google服務。除依法等情形外，不作其他用途或提供第三方。' +
    '\nInformation is used to respond, contact you and manage enquiry records, and is stored using Google services. No unrelated use or third-party disclosure except as required by law or similar circumstances.' +
    '\n입력 정보는 문의 응답·연락·기록 관리에 사용하며 Google 서비스에 보관합니다. 법령 등에 따른 경우를 제외하고 목적 외 이용 및 제3자 제공을 하지 않습니다.'
  ).setChoiceValues(['同意する / 同意 / I agree / 동의합니다']).setRequired(true);
  props.setProperty('FORM_ID', form.getId());
  }
  let sheet;
  if (props.getProperty('SHEET_ID')) {
    sheet = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  } else {
    sheet = SpreadsheetApp.create(COMPANY_NAME + '｜お問い合わせ管理');
    props.setProperty('SHEET_ID', sheet.getId());
  }
  sheet.setSpreadsheetTimeZone('Asia/Tokyo');
  let log = sheet.getSheetByName('送信状況');
  if (!log) {
    const first = sheet.getSheets()[0];
    log = first.getLastRow() === 0 && sheet.getSheets().length === 1 ? first.setName('送信状況') : sheet.insertSheet('送信状況');
  }
  if (log.getLastRow() === 0) {
    log.appendRow(['日時','受付ID','会社通知','自動返信','相談分類','お名前','対応状況','次回連絡日','備考']);
    log.setFrozenRows(1);
    log.getRange('G2:G').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['未対応','対応中','回答済','完了'],true).setAllowInvalid(false).build());
  }
  let summary = sheet.getSheetByName('集計');
  if (!summary) {
    summary = sheet.insertSheet('集計');
    summary.getRange('A1').setValue('お問い合わせ分類別集計');
    summary.getRange('A2').setFormula("=QUERY('送信状況'!A1:G,\"select E,count(E) where E is not null group by E label E '相談分類',count(E) '件数'\",1)");
    summary.getRange('D1:E5').setValues([['対応状況','件数'],['未対応',''],['対応中',''],['回答済',''],['完了','']]);
    summary.getRange('E2:E5').setFormulas(['未対応','対応中','回答済','完了'].map(v => ["=COUNTIF('送信状況'!G2:G,\"" + v + "\")"]));
    summary.setFrozenRows(1);
    summary.setColumnWidth(1,380);
  }
  if (!form.getDestinationId()) form.setDestination(FormApp.DestinationType.SPREADSHEET, sheet.getId());
  if (form.getDestinationId() !== sheet.getId()) throw new Error('Existing response destination does not match the private sheet. Check before continuing.');
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'handleContactSubmit' && t.getTriggerSourceId() === form.getId())) {
    ScriptApp.newTrigger('handleContactSubmit').forForm(form).onFormSubmit().create();
  }
  if (form.supportsAdvancedResponderPermissions()) form.setPublished(true);
  else form.setAcceptingResponses(true);
  console.log('PUBLIC FORM URL (send this to ChatGPT): ' + form.getPublishedUrl());
  console.log('FORM EDIT URL (private): ' + form.getEditUrl());
  console.log('RESPONSE SHEET (private): ' + sheet.getUrl());
  console.log('Check Publish / Manage responder access: anyone with the link. Test signed out before linking.');
}
// Treat customer-entered text as literal spreadsheet text, not a formula.
function safeCell(value) {
  const s = String(value || '');
  return /^[\s]*[=+\-@]/.test(s) ? "'" + s : s;
}
function handleContactSubmit(e) {
  if (!e || !e.response) throw new Error('This function runs only on actual form submission.');
  const props = PropertiesService.getScriptProperties();
  if (e.source.getId() !== props.getProperty('FORM_ID')) return;
  const answers = {};
  e.response.getItemResponses().forEach(r => {answers[r.getItem().getTitle()] = String(r.getResponse());});
  const email = (answers[F.email] || '').trim();
  const id = e.response.getId();
  const ref = id.slice(-12);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let companyStatus = 'not sent', replyStatus = 'not sent';
  try {
    const day = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    let usage = JSON.parse(props.getProperty('DAILY_USAGE') || '{}');
    if (usage.day !== day) usage = {day:day, company:0, reply:0, recipients:{}};
    const valid = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email) && email.length <= 254;
    const key = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,email.toLowerCase()));
    if (usage.company < 40 && MailApp.getRemainingDailyQuota() >= 1) {
      usage.company++;
      props.setProperty('DAILY_USAGE',JSON.stringify(usage));
      try {
        const msg = '受付ID: ' + ref + '\n\n' + Object.keys(F).map(k => F[k] + ':\n' + (answers[F[k]] || '—')).join('\n\n');
        const options = {to:COMPANY_EMAIL,subject:'【Webお問い合わせ】受付 ' + ref,body:msg,name:COMPANY_NAME};
        if (valid) options.replyTo = email;
        MailApp.sendEmail(options);
        companyStatus = 'sent';
      } catch (err) { companyStatus = 'error'; console.error(String(err)); }
    } else { companyStatus = 'daily limit; check saved responses'; }
    // Public form email addresses are self-entered, not verified. Do not
    // relay arbitrary user-entered text to them; use a fixed receipt only.
    if (valid && usage.reply < 40 && (usage.recipients[key] || 0) < 2 && MailApp.getRemainingDailyQuota() >= 1) {
      usage.reply++;
      usage.recipients[key] = (usage.recipients[key] || 0) + 1;
      props.setProperty('DAILY_USAGE',JSON.stringify(usage));
      const messages = {
        '日本語':['お問い合わせ受付のお知らせ','お問い合わせありがとうございます。フォームでのご相談を受け付けました。内容を確認のうえ、改めてご連絡いたします。\n受付番号：'],
        '繁體中文':['諮詢受理通知','感謝您的諮詢。您的表單已收到，確認內容後將另行聯絡您。\n受理編號：'],
        'English':['Enquiry received','Thank you for contacting us. Your enquiry has been recorded. We will contact you after reviewing it.\nReference: '],
        '한국어':['문의 접수 안내','문의해 주셔서 감사합니다. 문의가 접수되었습니다. 내용을 확인한 후 다시 연락드리겠습니다.\n접수 번호: ']
      };
      const lang = answers[F.language];
      const m = messages[lang] || messages['日本語'];
      const disclaimer = {'日本語':'本メールは自動送信による受付確認であり、ご注文・お見積りの確定ではありません。','繁體中文':'本郵件為自動受理確認，並非訂單或報價確認。','English':'This automatic receipt is not an order or quotation confirmation.','한국어':'본 메일은 자동 접수 확인이며 주문이나 견적 확정이 아닙니다.'}[lang] || '本メールは自動送信による受付確認です。';
      try {
        MailApp.sendEmail({to:email,subject:'【'+COMPANY_NAME+'】'+m[0],body:m[1]+ref+'\n\n'+disclaimer+'\n\n'+COMPANY_NAME+'\n'+SITE+'\n'+COMPANY_EMAIL,name:COMPANY_NAME,replyTo:COMPANY_EMAIL});
        replyStatus = 'sent';
      } catch (err) { replyStatus = 'error'; console.error(String(err)); }
    } else { replyStatus = 'invalid email or rate/quota limit'; }
  } finally {
    try { SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getSheetByName('送信状況').appendRow([new Date(),ref,companyStatus,replyStatus,safeCell(answers[F.type]),safeCell(answers[F.name]),'未対応','','']); }
    finally { lock.releaseLock(); }
  }
}
