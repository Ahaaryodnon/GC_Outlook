// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Contains code for event-based activation on Outlook on web, on Windows, and on Mac (new UI preview).

/**
 * Checks if signature exists.
 * If not, displays the information bar for user.
 * If exists, insert signature into new item (appointment or message).
 * @param {*} eventObj Office event object
 * @returns
 */
function checkSignature(eventObj) {
  let user_info_str = Office.context.roamingSettings.get("user_info");
  if (!user_info_str) {
    display_insight_infobar();
  } else {
    let user_info = JSON.parse(user_info_str);

    if (Office.context.mailbox.item.getComposeTypeAsync) {
      //Find out if the compose type is "newEmail", "reply", or "forward" so that we can apply the correct template.
      Office.context.mailbox.item.getComposeTypeAsync(
        {
          asyncContext: {
            user_info: user_info,
            eventObj: eventObj,
          },
        },
        function (asyncResult) {
          if (asyncResult.status === "succeeded") {
            insert_auto_signature(
              asyncResult.value.composeType,
              asyncResult.asyncContext.user_info,
              asyncResult.asyncContext.eventObj
            );
          }
        }
      );
    } else {
      // Appointment item. Just use newMail pattern
      let user_info = JSON.parse(user_info_str);
      insert_auto_signature("newMail", user_info, eventObj);
    }
  }
}

/**
 * For Outlook on Windows and on Mac only. Insert signature into appointment or message.
 * Outlook on Windows and on Mac can use setSignatureAsync method on appointments and messages.
 * @param {*} compose_type The compose type (reply, forward, newMail)
 * @param {*} user_info Information details about the user
 * @param {*} eventObj Office event object
 */
function insert_auto_signature(compose_type, user_info, eventObj) {
  let template_name = get_template_name(compose_type);
  let signature_info = get_signature_info(template_name, user_info);
  addTemplateSignature(signature_info, eventObj);
}

/**
 * 
 * @param {*} signatureDetails object containing:
 *  "signature": The signature HTML of the template,
    "logoBase64": The base64 encoded logo image,
    "logoFileName": The filename of the logo image
 * @param {*} eventObj 
 * @param {*} signatureImageBase64 
 */
function addTemplateSignature(signatureDetails, eventObj, signatureImageBase64) {
  if (is_valid_data(signatureDetails.logoBase64) === true) {
    //If a base64 image was passed we need to attach it.
    Office.context.mailbox.item.addFileAttachmentFromBase64Async(
      signatureDetails.logoBase64,
      signatureDetails.logoFileName,
      {
        isInline: true,
      },
      function (result) {
        //After image is attached, insert the signature
        Office.context.mailbox.item.body.setSignatureAsync(
          signatureDetails.signature,
          {
            coercionType: "html",
            asyncContext: eventObj,
          },
          function (asyncResult) {
            asyncResult.asyncContext.completed();
          }
        );
      }
    );
  } else {
    //Image is not embedded, or is referenced from template HTML
    Office.context.mailbox.item.body.setSignatureAsync(
      signatureDetails.signature,
      {
        coercionType: "html",
        asyncContext: eventObj,
      },
      function (asyncResult) {
        asyncResult.asyncContext.completed();
      }
    );
  }
}

/**
 * Creates information bar to display when new message or appointment is created
 */
function display_insight_infobar() {
  Office.context.mailbox.item.notificationMessages.addAsync("fd90eb33431b46f58a68720c36154b4a", {
    type: "insightMessage",
    message: "Please set your signature with the Office Add-ins sample.",
    icon: "Icon.16x16",
    actions: [
      {
        actionType: "showTaskPane",
        actionText: "Set signatures",
        commandId: get_command_id(),
        contextData: "{''}",
      },
    ],
  });
}

/**
 * Gets template name (A,B,C) mapped based on the compose type
 * @param {*} compose_type The compose type (reply, forward, newMail)
 * @returns Name of the template to use for the compose type
 */
function get_template_name(compose_type) {
  if (compose_type === "reply") return Office.context.roamingSettings.get("reply");
  if (compose_type === "forward") return Office.context.roamingSettings.get("forward");
  return Office.context.roamingSettings.get("newMail");
}

/**
 * Gets HTML signature in requested template format for given user
 * @param {\} template_name Which template format to use (A,B,C)
 * @param {*} user_info Information details about the user
 * @returns HTML signature in requested template format
 */
function get_signature_info(template_name, user_info) {
  if (template_name === "templateB") return get_template_B_info(user_info);
  if (template_name === "templateC") return get_template_C_info(user_info);
  return get_template_A_info(user_info);
}

/**
 * Gets correct command id to match to item type (appointment or message)
 * @returns The command id
 */
function get_command_id() {
  if (Office.context.mailbox.item.itemType == "appointment") {
    return "MRCS_TpBtn1";
  }
  return "MRCS_TpBtn0";
}

/**
 * Gets HTML string for template A
 * Embeds the signature logo image into the HTML string
 * @param {*} user_info Information details about the user
 * @returns Object containing:
 *  "signature": The signature HTML of template A,
    "logoBase64": The base64 encoded logo image,
    "logoFileName": The filename of the logo image
 */
const HERO_LOGO_BASE64 =
  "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";

const LINKEDIN_ICON_BASE64 =
  "R0lGODlhHgAeAHcAMSH/C01TT0ZGSUNFOS4wDQAAAAFzUkdCAK7OHOkAIf8LR0FNTUFOT1cxLjAEXlsDAAAh/wtNU09GRklDRTkuMBgAAAAMbXNPUE1TT0ZGSUNFOS4wY8ss5VgAIf8LTVNPRkZJQ0U5LjAVAAAACXBIWXMAABcRAAAXEQHKJvM/ACH5BAEAAGIALAAAAAAeAB4AhvX29nyKhSU7MxYuJX2Lhhw0KyQ6Mh41LTlNRS9EPDFHP5ahnc/U07rBvmBwaiA3Lpeinv///+Xn5k1fWDhMRdDV03eFgC1COr7Fwml5cxkwKF9waeTm5amyry5DOxgwJ05gWXOCfGp5dDVKQjJHQDRJQRszKhoxKCI5MFhpY0lcVXKBe9vf3rnAvTxQSb3Ewdba2X6LhsnPzejr6u/w8OPm5LzDwU9hWoeUj97h4EZZUdfb2ezu7eDj4lZnYYOQi0RXUDNIQP7+/vn5+fz9/MDGxP39/Wx7dYuXkl5vaSY8NBcvJm59d/r6+pSfm9nd24SQjPv8/I+alkJVTtTY15Cbl0NWT9XZ2IiUkEZZUuXo59/i4YWRjHB+eStBOYGOiSpAOG9+eAAAAAECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwECAwf/gBEBDwOFhoeIiYYPAYKKj5CHg5GUioSICBeVmwMkEFdFDpyRJxARpzxAo48kV6enAauKSjKvEaKyiSk1px1KuYpAIRm/wMajDyTKmoUXyiSEDykZqpRdMyw1L1MDFy81LCwBSTI85kU3kTivLNwkPOzwtjPpj42nLKoXLLb9pzIkHq3Dh6ATv1ctHOCQdyqFPXb6DkaQccmBrViKvry64k6iFENTJGJMpBEft32vPhZCUOHVl0clI3A0+AqHISASX2Zkd9KjIQSuTukkubFjyps5YfLs5nNl0AhDEcWceYHXKZuFcLoU+KqGvhmvnICUiDURkC9fAhAb8CBEgLfVF9h2Sfsl7rFIl+4eehBV74BGk/TyjRAIADs=";

function build_ground_control_signature_html(user_info) {
  const closing = is_valid_data(user_info.greeting) ? user_info.greeting : "Kind regards,";
  const mobileNumber = user_info.mobile || user_info.phone || "";
  const telephoneNumber = user_info.telephone || "";

  const contactParts = [];
  if (is_valid_data(mobileNumber)) {
    contactParts.push("M: " + mobileNumber);
  }
  if (is_valid_data(telephoneNumber)) {
    contactParts.push("T: " + telephoneNumber);
  }
  if (is_valid_data(user_info.email)) {
    contactParts.push("E: " + user_info.email);
  }

  const contactLine =
    contactParts.length > 0
      ? `<p style="margin:4px 0 0;font-size:12px;line-height:1.4;">${contactParts.join(" | ")}</p>`
      : "";

  const jobLine = is_valid_data(user_info.job)
    ? `<p style="margin:4px 0 0;font-size:12px;line-height:1.4;color:#294238;"><i>${user_info.job}</i></p>`
    : "";

  const pronoun = is_valid_data(user_info.pronoun)
    ? `<span style="font-size:12px;font-weight:400;color:#294238;">&nbsp;${user_info.pronoun}</span>`
    : "";

  const nameLine = `<p style="margin:0;font-size:16px;line-height:1.4;font-weight:700;color:#ED7D31;">${user_info.name || ""}${pronoun}</p>`;

  return `
<div style="font-family:'Cera Pro', Arial, sans-serif;color:#294238;">
  <p style="margin:0 0 8px;font-size:12px;">${closing}</p>
  <table style="width:100%;max-width:520px;border-collapse:collapse;">
    <tbody>
      <tr>
        <td style="width:76%;padding:0 16px 8px 0;border-bottom:1px solid #294238;vertical-align:top;">
          ${nameLine}
        </td>
        <td rowspan="2" style="width:24%;border-bottom:1px solid #294238;text-align:right;vertical-align:top;padding-left:10px;">
          <img src="data:image/png;base64,${HERO_LOGO_BASE64}" alt="Ground Control" style="width:104px;max-width:100%;height:auto;display:block;margin-left:auto;" />
          <a href="https://www.linkedin.com/company/ground-control_2" style="display:inline-block;margin-top:12px;text-decoration:none;">
            <img src="data:image/gif;base64,${LINKEDIN_ICON_BASE64}" alt="LinkedIn" style="width:19px;height:19px;border:none;" />
          </a>
        </td>
      </tr>
      <tr>
        <td style="width:76%;padding:8px 16px 8px 0;border-bottom:1px solid #294238;">
          ${jobLine}
        </td>
      </tr>
      <tr>
        <td colspan="2" style="padding:10px 0 0;">
          <p style="margin:0;font-size:12px;line-height:1.4;">
            <a href="https://www.ground-control.co.uk/insights/news/net-zero-targets-approved/" style="color:#294238;text-decoration:none;font-weight:700;">
              Carbon Neutral and on target for Net Zero 2038
            </a>
          </p>
        </td>
      </tr>
      <tr>
        <td colspan="2" style="padding:6px 0 0;">
          ${contactLine}
        </td>
      </tr>
      <tr>
        <td colspan="2" style="padding:6px 0 0;">
          <p style="margin:0;font-size:10px;line-height:1.4;">
            <a href="http://www.ground-control.co.uk/" style="color:#294238;text-decoration:none;">Ground Control Ltd</a>, Kingfisher House, Radford Way, Billericay, CM12 0EQ
          </p>
        </td>
      </tr>
      <tr>
        <td colspan="2" style="padding:10px 0 0;">
          <p style="margin:0;font-size:8px;line-height:1.4;">
            Registered in England and Wales. Registered number: 1795094. Registered &amp; Head Office: Kingfisher House, Radford Way, Billericay, CM12 0EQ, UK. This message (and any associated files) is intended only for the use of the addressee and may contain information that is confidential, subject to copyright or constitutes a trade secret. If you are not the addressee, you are hereby notified that any dissemination, copying or distribution of this message, or files associated with this message, is strictly prohibited. If you have received this message in error, please notify us immediately by replying to the message and deleting it from your computer. Any views or opinions presented are solely those of the author and do not necessarily represent those of the company. Please note that the company may monitor email traffic data and also the content of email for the purposes of security and staff training.
          </p>
        </td>
      </tr>
    </tbody>
  </table>
</div>`.trim();
}

function get_template_A_info(user_info) {
  return {
    signature: build_ground_control_signature_html(user_info),
    logoBase64: null,
    logoFileName: null,
  };
}

/**
 * Gets HTML string for template B
 * References the signature logo image from the HTML
 * @param {*} user_info Information details about the user
 * @returns Object containing:
 *  "signature": The signature HTML of template B,
    "logoBase64": null since this template references the image and does not embed it ,
    "logoFileName": null since this template references the image and does not embed it
 */
function get_template_B_info(user_info) {
  return {
    signature: build_ground_control_signature_html(user_info),
    logoBase64: null,
    logoFileName: null,
  };
}

/**
 * Gets HTML string for template C
 * @param {*} user_info Information details about the user
 * @returns Object containing:
 *  "signature": The signature HTML of template C,
    "logoBase64": null since there is no image,
    "logoFileName": null since there is no image
 */
function get_template_C_info(user_info) {
  return {
    signature: build_ground_control_signature_html(user_info),
    logoBase64: null,
    logoFileName: null,
  };
}

/**
 * Validates if str parameter contains text.
 * @param {*} str String to validate
 * @returns true if string is valid; otherwise, false.
 */
function is_valid_data(str) {
  return str !== null && str !== undefined && str !== "";
}

Office.actions.associate("checkSignature", checkSignature);
