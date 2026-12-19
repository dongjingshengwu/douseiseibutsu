// Run once in a NEW standalone Google Apps Script project owned by the
// company Google account. This file contains no customer records or secrets.
function createInquiryForm() {
  const props = PropertiesService.getScriptProperties();
  const existing = props.getProperty('INQUIRY_FORM_ID');
  if (existing) {
    const form = FormApp.openById(existing);
    console.log('Edit form: ' + form.getEditUrl());
    console.log('Response spreadsheet: ' + SpreadsheetApp.openById(form.getDestinationId()).getUrl());
    return;
  }
  const form = FormApp.create('動靜生物合同会社｜お問い合わせ / Inquiry', false);
  form.setDescription('蜂群の購入・貸出、受粉技術、蜂蜜・蜂産品など、お気軽にご相談ください。入力情報はお問い合わせへの回答・対応管理に使用します。Google Formsを利用しています。機密情報は入力しないでください。\nPlease contact us about bee colonies, pollination, honey or other services. We use your information to respond to and manage your inquiry. This form uses Google Forms. Do not include confidential information.');
  form.setCollectEmail(true);
  form.setPublishingSummary(false);
  form.setAllowResponseEdits(false);
  form.setShowLinkToRespondAgain(false);
  form.setConfirmationMessage('お問い合わせを受け付けました。内容を確認のうえ、担当者よりご連絡いたします。確認メールが届かない場合は迷惑メールフォルダをご確認ください。 / Thank you. Your inquiry has been received. We will review it and contact you.');
  form.addTextItem().setTitle('お名前 / Name').setRequired(true);
  form.addTextItem().setTitle('会社・農園名 / Company or farm').setRequired(false);
  form.addTextItem().setTitle('電話番号 / Phone').setRequired(false);
  form.addListItem().setTitle('お問い合わせの種類 / Inquiry type').setChoiceValues(['蜂群購入 / Colony purchase','蜂群貸出 / Colony rental','受粉技術 / Pollination support','マメコバチ・マルハナバチ / Mason bees or bumblebees','蜂蜜・蜂産品 / Honey and bee products','養蜂資材・体験 / Equipment or experiences','その他 / Other']).setRequired(true);
  form.addTextItem().setTitle('地域・作物名 / Location and crop').setRequired(false);
  form.addTextItem().setTitle('栽培面積・花期・希望群数 / Area, flowering dates, colony quantity').setRequired(false);
  form.addParagraphTextItem().setTitle('お問い合わせ内容 / Message').setRequired(true);
  form.addListItem().setTitle('ご希望の返信言語 / Preferred reply language').setChoiceValues(['日本語','繁體中文','English','한국어']).setRequired(false);
  form.addCheckboxItem().setTitle('個人情報の取扱い / Use of information').setChoiceValues(['上記の利用目的に同意します / I agree to the stated use of my information']).setRequired(true);
  const sheet = SpreadsheetApp.create('動靜生物合同会社｜お問い合わせ管理台帳');
  sheet.setSpreadsheetTimeZone('Asia/Tokyo');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, sheet.getId());
  props.setProperty('INQUIRY_FORM_ID', form.getId());
  console.log('Edit form: ' + form.getEditUrl());
  console.log('Response spreadsheet: ' + sheet.getUrl());
  console.log('Before publishing, follow README: email collection, receipts, owner notification, permissions and testing.');
}
