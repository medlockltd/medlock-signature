/*
 * Medlock Ltd email signature add-in.
 * Puts the company signature into every new email, reply and forward
 * in Outlook (web, Windows, Mac, iPhone and Android), directly under
 * what the person types.
 *
 * To add or change someone: edit the PEOPLE list below.
 * Key = the part of their email address before @medlockltd.com.
 * Values = [name, title line, phone for link (+44...), phone as shown]
 * Use null for the phone if there's no mobile (it then shows just T).
 */

// Lets Office (especially Outlook on iPhone/Android) know the add-in has loaded.
Office.onReady();

var LOGO = "https://static1.squarespace.com/static/6a982e8173052513fde19e9c/t/6b1027c9781fa47dc9cb6e3a/1796220873264/medlock-email-logo.png";

var PEOPLE = {
  "billy.medlock":  ["Billy W. Medlock", "Director &middot; Medlock Limited",          "+447779297276", "+44 7779 297276"],
  "clare.osborne":  ["Clare Osborne",    "Director &middot; Medlock Limited",          "+447759897759", "07759 897759"],
  "warren.medlock": ["Warren Medlock",   "Medlock Limited",                            "+447939569912", "07939 569912"],
  "rob.williams":   ["Rob Williams",     "Medlock Limited",                            "+447939569911", "07939 569911"],
  "tim.tucker":     ["Tim Tucker",       "Project Manager &middot; Medlock Limited",   "+447884186941", "07884 186941"],
  "ben.freeman":    ["Ben Freeman",      "Project Manager &middot; Medlock Limited",   "+447808502918", "07808 502918"],
  "geoff.furner":   ["Geoff Furner",     "Contracts Manager &middot; Medlock Limited", "+447766661226", "07766 661226"],
  "colin.harding":  ["Colin Harding",    "Estimator &middot; Medlock Limited",         "+447952922307", "07952 922307"],
  "invoices":       ["Accounts Team",    "Medlock Limited",                            null,            null]
};

var F = "font-family:Arial,sans-serif;";
var R = "#7A0000";

function buildSignature(key, mobile) {
  var p = PEOPLE[key];
  if (!p) { return null; }
  var email = key + "@medlockltd.com";
  var a = 'style="color:#1F1F1F;text-decoration:none"';
  var phones = "";
  if (p[2]) {
    phones += '<b style="color:' + R + '">M</b> <a href="tel:' + p[2] + '" ' + a + '>' + p[3] + '</a> | ';
  }
  phones += '<b style="color:' + R + '">T</b> <a href="tel:+441323693093" ' + a + '>01323 693093</a>';

  // Hidden tag on phone-added signatures so the Exchange backup rule knows not to add a second copy.
  // On phones, a hidden tag goes in the zero-size spacer cell (the iPhone app keeps that cell)
  // so the Exchange backup rule knows not to add a second copy.
  var spacer = mobile ? '<span style="font-size:0;line-height:0;color:#FFFFFF">MDLSIGM7Q</span>' : '&nbsp;';
  return '' +
    '<p style="' + F + 'font-size:14px;line-height:20px;color:#1F1F1F;margin:0 0 16px 0">Kind regards,</p>' +
    '<table cellpadding="0" cellspacing="0" border="0" width="600" style="border-collapse:collapse;width:600px">' +
    '<tr>' +
      '<td valign="middle" width="160" style="width:160px;padding:0">' +
        '<a href="https://www.medlockltd.com"><img src="' + LOGO + '" width="160" height="77" alt="MEDLOCK LIMITED" style="display:block;border:0;width:160px;height:77px"></a>' +
      '</td>' +
      '<td width="18" style="width:18px;font-size:0;line-height:0">' + spacer + '</td>' +
      '<td valign="middle" width="404" style="width:404px;border-left:3px solid ' + R + ';padding:0 0 0 18px">' +
        '<table cellpadding="0" cellspacing="0" border="0">' +
          '<tr><td style="' + F + 'font-size:15px;line-height:20px;color:#1F1F1F;font-weight:bold">' + p[0] + '</td></tr>' +
          '<tr><td style="' + F + 'font-size:11px;line-height:16px;color:#6E6E6E;text-transform:uppercase;letter-spacing:.5px;padding-bottom:8px">' + p[1] + '</td></tr>' +
          '<tr><td style="' + F + 'font-size:12px;line-height:18px;color:#1F1F1F">' + phones + '</td></tr>' +
          '<tr><td style="' + F + 'font-size:12px;line-height:18px;color:#1F1F1F"><b style="color:' + R + '">E</b> <a href="mailto:' + email + '" ' + a + '>' + email + '</a> | <b style="color:' + R + '">W</b> <a href="https://www.medlockltd.com" ' + a + '>medlockltd.com</a></td></tr>' +
          '<tr><td style="' + F + 'font-size:12px;line-height:18px;color:#6E6E6E;padding-top:2px">167&ndash;169 Great Portland Street, 5th Floor, London W1W 5PF</td></tr>' +
        '</table>' +
      '</td>' +
    '</tr>' +
    '<tr><td colspan="3" style="padding-top:16px">' +
      '<table cellpadding="0" cellspacing="0" border="0" width="600" style="width:600px"><tr>' +
        '<td style="border-top:1px solid #E6E6E6;padding-top:8px;' + F + 'font-size:10px;line-height:14px;color:#9A9A9A">' +
          '<b style="color:#7A7A7A">Confidential:</b> if you have received this email in error, please notify the sender and delete it.<br><br>' +
          'Medlock Ltd &middot; Registered in England &amp; Wales No. 17405798<br>' +
          '<b style="color:#7A7A7A">Registered office:</b> 167&ndash;169 Great Portland Street, 5th Floor, London W1W 5PF<br>' +
          '<b style="color:#7A7A7A">Sussex office:</b> Medlock House, Northfields Business Park, Lower Dicker, East Sussex BN27 4BZ' +
        '</td>' +
      '</tr></table>' +
    '</td></tr>' +
    '</table>';
}

function keyFor(address) {
  var parts = String(address || "").toLowerCase().split("@");
  if (parts.length !== 2 || parts[1] !== "medlockltd.com") { return null; }
  return PEOPLE[parts[0]] ? parts[0] : null;
}

function getSender(item, callback) {
  var fallback = "";
  try { fallback = Office.context.mailbox.userProfile.emailAddress; } catch (e) { /* ignore */ }
  var answered = false;
  function answer(addr) { if (!answered) { answered = true; callback(addr || fallback); } }
  // If Outlook doesn't say who it's from within 3 seconds, use the signed-in user.
  setTimeout(function () { answer(fallback); }, 3000);
  try {
    if (item.from && item.from.getAsync) {
      item.from.getAsync(function (r) {
        answer((r && r.status === Office.AsyncResultStatus.Succeeded && r.value && r.value.emailAddress) ? r.value.emailAddress : fallback);
      });
      return;
    }
  } catch (e) { /* fall through */ }
  answer(fallback);
}

function isMobile() {
  try {
    var p = Office.context.platform;
    return p === Office.PlatformType.iOS || p === Office.PlatformType.Android;
  } catch (e) { return false; }
}

function addSignature(event) {
  var item = Office.context.mailbox.item;
  var finished = false;
  function done() { if (!finished) { finished = true; try { event.completed(); } catch (e) { /* ignore */ } } }
  // Never leave Outlook waiting: finish after 20 seconds whatever happens.
  setTimeout(done, 20000);

  getSender(item, function (address) {
    var key = keyFor(address);
    if (!key) { done(); return; }
    var mobile = isMobile();
    var html = buildSignature(key, mobile);

    function markHeader() {
      // Mark the email so the Exchange fallback rule knows not to add a second copy.
      // (Not available in Outlook on iPhone/Android, so skipped there.)
      if (mobile) { done(); return; }
      try {
        if (item.internetHeaders && item.internetHeaders.setAsync) {
          item.internetHeaders.setAsync({ "x-medlock-signature": "addin" }, function () { done(); });
          return;
        }
      } catch (e) { /* ignore */ }
      done();
    }

    function setSig() {
      try {
        item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function () { markHeader(); });
      } catch (e) { done(); }
    }

    // Switch off any old personal Outlook signature on this email so there's only one.
    try {
      if (item.disableClientSignatureAsync) {
        item.disableClientSignatureAsync(function () { setSig(); });
        return;
      }
    } catch (e) { /* ignore */ }
    setSig();
  });
}

function onNewMessageComposeHandler(event) { addSignature(event); }
function onMessageFromChangedHandler(event) { addSignature(event); }

// Required so Outlook can find the handlers (classic Outlook on Windows uses this file directly).
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onMessageFromChangedHandler", onMessageFromChangedHandler);
