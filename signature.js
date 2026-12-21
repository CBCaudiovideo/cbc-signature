/*
 * Community Baptist Church - Outlook signature add-in
 * Adds the church signature while composing in Outlook for Mac, Outlook on the web,
 * new Outlook for Windows, and the Outlook iPhone/Android app.
 *
 * Based on Microsoft's event-based activation samples (MIT License).
 *
 * ---------------------------------------------------------------------------
 * EDIT THIS SECTION ONLY
 * ---------------------------------------------------------------------------
 */
var CBC_CONFIG = {
  // Job titles, keyed by email address (lowercase). People not listed get no title line.
  // Shared mailboxes can be listed too; "name" overrides the display name shown.
  staff: {
    "will@cbcspringhill.org": { title: "Media Director" },
    "av@cbcspringhill.org": { name: "Tyler Hacker", title: "AV Director" },

    // "mike@cbcspringhill.org": { title: "Senior Pastor" },
    // "info@cbcspringhill.org": { name: "Jasmin Smith", title: "Office Administrator" },
  },

  
  // Use "full" or "compact" for replies and forwards. Compact leaves out the logo and icons.
  replyStyle: "full",

  church: "Community Baptist Church",
  // Short text shown in the signature; clicking it opens directions to the full address.
  addressDisplay: "5001 Port Royal Rd.",
  addressLink: "https://www.google.com/maps/dir/?api=1&destination=5001+Port+Royal+Road%2C+Spring+Hill%2C+TN+37174",
  phoneDisplay: "(931) 451-1001", // keep "451-1001" in here: the mail flow rule looks for it
  phoneTel: "+19314511001",
  website: "https://www.cbcspringhill.org",
  logo: "https://www.cbcspringhill.org/wp-content/uploads/2025/08/Signature_Logo.png",
  icons: [
    { alt: "Website", href: "https://www.cbcspringhill.org", src: "https://www.cbcspringhill.org/wp-content/uploads/2025/08/Signature_Web.png" },
    { alt: "Facebook", href: "https://www.facebook.com/CBCSpringHill", src: "https://www.cbcspringhill.org/wp-content/uploads/2025/08/Signature_Facebook.png" },
    { alt: "YouTube", href: "https://www.youtube.com/@CBCSpringHill", src: "https://www.cbcspringhill.org/wp-content/uploads/2025/08/Signature_Youtube.png" },
    { alt: "Instagram", href: "https://www.instagram.com/cbcspringhill/", src: "https://www.cbcspringhill.org/wp-content/uploads/2025/08/Signature_Instagram.png" }
  ]
};
/* ------------------------------------------------------------------------- */

function cbcEscape(text) {
  return String(text || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function cbcBuildSignature(name, email, title, compact) {
  var c = CBC_CONFIG;
  var font = "font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#333333;";
  var lines = [];
  lines.push('<span style="font-size:15px;font-weight:bold;color:#222222;">' + cbcEscape(name) + "</span>");
  if (title) lines.push('<span style="color:#666666;">' + cbcEscape(title) + "</span>");
  lines.push('<span style="font-weight:bold;">' + cbcEscape(c.church) + "</span>");
  if (!compact) lines.push('<a href="' + c.addressLink + '" target="_blank" style="color:#333333;text-decoration:none;">' + cbcEscape(c.addressDisplay) + "</a>");
  lines.push('Office: <a href="tel:' + c.phoneTel + '" style="color:#333333;text-decoration:none;">' + cbcEscape(c.phoneDisplay) + "</a>");
  if (email) lines.push('<a href="mailto:' + cbcEscape(email) + '" style="color:#333333;text-decoration:none;">' + cbcEscape(email) + "</a>");

  if (compact) {
    return '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;' + font + '">' +
      '<tr><td style="border-top:1px solid #cccccc;padding-top:10px;line-height:18px;">' + lines.join("<br>") + "</td></tr></table>";
  }

  // Icons sit on one line as plain linked images (no inner table), which Outlook keeps.
  var icons = "";
  for (var i = 0; i < c.icons.length; i++) {
    var ic = c.icons[i];
    icons += '<a href="' + ic.href + '" target="_blank" style="text-decoration:none;"><img src="' + ic.src +
      '" width="24" height="24" alt="' + ic.alt + '" style="width:24px;height:24px;border:0;vertical-align:middle;"></a>';
    if (i < c.icons.length - 1) icons += "&nbsp;&nbsp;";
  }

  return '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;' + font + '">' +
    '<tr><td colspan="2" style="border-top:1px solid #cccccc;padding-top:12px;"></td></tr>' +
    "<tr>" +
    '<td valign="top" style="padding-right:16px;border-right:2px solid #cccccc;">' +
    '<a href="' + c.website + '" target="_blank"><img src="' + c.logo + '" width="140" alt="' + cbcEscape(c.church) +
    '" style="display:block;border:0;width:140px;height:auto;"></a></td>' +
    '<td valign="top" style="padding-left:16px;line-height:18px;">' + lines.join("<br>") +
    '<br><div style="padding-top:6px;line-height:24px;">' + icons + "</div>" +
    "</td></tr></table>";
}

// Shared by all events: reads the From account, builds the signature, inserts it.
function cbcApplySignature(event) {
  var item = Office.context.mailbox.item;
  var finished = false;
  function done() {
    if (!finished) {
      finished = true;
      event.completed();
    }
  }

  function withSender(name, email) {
    var key = String(email || "").toLowerCase();
    var entry = CBC_CONFIG.staff[key] || {};
    var displayName = entry.name || name || "";
    var title = entry.title || "";

    function insert(compact) {
      var html = cbcBuildSignature(displayName, key, title, compact);
      var setSig = function () {
        item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function () { done(); });
      };
      // Turn off Outlook's own signature for this message so there's only one.
      if (item.disableClientSignatureAsync) {
        item.disableClientSignatureAsync(function () { setSig(); });
      } else {
        setSig();
      }
    }

    if (CBC_CONFIG.replyStyle === "compact" && item.getComposeTypeAsync) {
      item.getComposeTypeAsync(function (r) {
        var type = r.status === Office.AsyncResultStatus.Succeeded && r.value ? r.value.composeType : "newMail";
        insert(type === "reply" || type === "forward");
      });
    } else {
      insert(false);
    }
  }

  try {
    item.from.getAsync(function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded && r.value && r.value.emailAddress) {
        withSender(r.value.displayName, r.value.emailAddress);
      } else {
        var p = Office.context.mailbox.userProfile;
        withSender(p.displayName, p.emailAddress);
      }
    });
  } catch (e) {
    done();
  }
}

function onNewMessageComposeHandler(event) { cbcApplySignature(event); }
function onMessageFromChangedHandler(event) { cbcApplySignature(event); }
function insertSignatureButton(event) { cbcApplySignature(event); }

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onMessageFromChangedHandler", onMessageFromChangedHandler);
Office.actions.associate("insertSignatureButton", insertSignatureButton);
