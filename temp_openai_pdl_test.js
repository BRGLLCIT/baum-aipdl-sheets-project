//callOpenAIWithPDL(data, 'Give me the most-recently occuring link for the following social media sites.  Complete the following table, leave blank values if none found: \nFacebook:\nInstagram:\n')

function callOpenAIWithPDL(pdlJsonString) {
  //const OPENAI_API_KEY = 'sk-...'; // your key
  const OPENAI_API_KEY = PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
  const endpoint = 'https://api.openai.com/v1/chat/completions';

  const payload = {
    model: 'gpt-4',
    messages: [
      {
        role: 'system',
        content: 'You are an assistant analyzing person data from People Data Labs. The following JSON contains the person\'s data:'
      },
      {
        role: 'system',
        content: pdlJsonString
      },
      {
        role: 'user',
        content: `Please attempt to find the following social media urls for this person.  Use the JSON data to extract social media URLs, failing that try to find it else where by name or email. Respond ONLY with a valid JSON object and NOTHING ELSE. Do NOT explain the result. Return JSON in this exact format extract all known or likely social media URLs for this person and return them in a JSON format:
{
  "LinkedIn": "",
  "Website": "",
  "Instagram": "",
  "Facebook": "",
  "X": "",
  "TikTok": "",
  "OtherSocial": "",
  "Pinterest": "",
  "Threads": "",
  "Linktree": ""
}`
      }
    ]
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: `Bearer ${OPENAI_API_KEY}`
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(endpoint, options);
    const resultContent = JSON.parse(response.getContentText());

    const responseText = resultContent.choices[0].message.content.trim();
    const result = isValidJson(responseText);

    if (result.valid) {
      console.log("Valid JSON:", result.data);
    } else {
      console.error("Invalid JSON:", result.error);
      return result;
    }
    const socialLinks = result.data;
    showSocialLinksModal(socialLinks);
    return socialLinks;
  } catch (e) {
    Logger.log(e);
    return 'Error calling OpenAI API';
  }
}
function showSocialLinksModal(result) {
  const html = HtmlService.createHtmlOutput(
    `<div style="font-family: Arial; padding: 10px;">
       <h3>Social Media Links</h3>
       <ul>
         ${Object.entries(result).map(([key, val]) => `<li><b>${key}:</b> <a href="${val}" target="_blank">${val}</a></li>`).join('')}
       </ul>
     </div>`
  )
  .setWidth(400)
  .setHeight(300);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Social Media Profiles');
}
function isValidJson(jsonString) {
  try {
    const parsed = JSON.parse(jsonString);
    return { valid: true, data: parsed };
  } catch (error) {
    return { valid: false, error: error.message };
  }
}
