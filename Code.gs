const GEMINI_API_KEY = "GEMINI_API_KEY"; // Replace with your actual Gemini API key
const SAMPLE_DOC_ID = "1pNbq75hStBS26KZ6RynPt31EDvxoCcy6zvD1WpXjmRI";

/**
 * Compose Trigger: Builds the UI when opened from inside the email compose/reply box.
 */
function onGmailComposeOpen(e) {
  var section = CardService.newCardSection().setHeader("AI Generation Instructions");

  // Input field for the user to type drafting instructions
  var textInput = CardService.newTextInput()
      .setFieldName("ai_instructions")
      .setTitle("What should this email say?")
      .setHint("e.g., Politely decline the invitation but ask to reschedule next month.")
      .setMultiline(true);

  var generateAction = CardService.newAction()
      .setFunctionName("handleAiDraftGeneration");

  var generateButton = CardService.newTextButton()
      .setText("✨ Generate & Insert Draft")
      .setOnClickAction(generateAction);

  section.addWidget(textInput);
  section.addWidget(generateButton);

  return CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle("MAG Assistant"))
      .addSection(section)
      .build();
}

/**
 * Handles the click, aggregates data sources, calls LLM, inserts text into response draft.
 */
function handleAiDraftGeneration(e) {
  try {
    // 1. Get user instructions from form inputs
    var userInstructions = e.formInput.ai_instructions;
    if (!userInstructions) {
      throw new Error("Please provide instructions before generating an email response.");
    }

    // 2. Extract thread data (using your validated logic)
    var toEmail = e.gmail.toRecipients[0];
    var subject = e.gmail.subject || "";
    var cleanSubject = subject.replace(/^Re:\s*/i, "");
    
    var query = `(to:${toEmail} OR from:${toEmail}) subject:"${cleanSubject}" -in:drafts`;
    var threads = GmailApp.search(query, 0, 1);
    
    var threadContext = "No prior thread text history found.";
    if (threads.length > 0) {
      var messages = threads[0].getMessages();
      // Gather up to the last 4 messages for context to optimize prompt size
      var slicedMessages = messages.slice(-4); 
      threadContext = slicedMessages.map(m => `From: ${m.getFrom()}\nBody: ${m.getPlainBody()}`).join("\n\n---\n\n");
    }

    // 3. Read style samples from Google Doc
    var styleSamples = "";
    try {
      var doc = DocumentApp.openById(SAMPLE_DOC_ID);
      styleSamples = doc.getBody().getText();
    } catch(docErr) {
      Logger.log("Error reading template doc: " + docErr.message);
      styleSamples = "Could not load samples. Default to a professional corporate tone.";
    }

    // 4. Call the AI Model
    var aiGeneratedResponse = callGeminiAI(userInstructions, threadContext, styleSamples);

    // Convert new lines to HTML breaks for insertion
    var formattedHtml = aiGeneratedResponse.replace(/\n/g, '<br>');

    // 5. Inject back into active compose/reply window 
    return CardService.newUpdateDraftActionResponseBuilder()
        .setUpdateDraftBodyAction(
            CardService.newUpdateDraftBodyAction()
                .addUpdateContent(formattedHtml, CardService.ContentType.MUTABLE_HTML)
                .setUpdateType(CardService.UpdateDraftBodyType.IN_PLACE_INSERT)
        )
        .build();
        
  } catch(err) {
    var errorHtml = `<div style="color:red; font-family:sans-serif; padding:10px; border:1px solid red;">❌ Error: ${err.message}</div>`;
    return CardService.newUpdateDraftActionResponseBuilder()
        .setUpdateDraftBodyAction(
            CardService.newUpdateDraftBodyAction()
                .addUpdateContent(errorHtml, CardService.ContentType.MUTABLE_HTML)
                .setUpdateType(CardService.UpdateDraftBodyType.IN_PLACE_INSERT)
        )
        .build();
  }
}

/**
 * Sends data context to Google Gemini API using native UrlFetchApp.
 */
function callGeminiAI(instructions, threadContext, styleSamples) {
  if (GEMINI_API_KEY === "YOUR_GEMINI_API_KEY") {
    throw new Error("AI API Key is missing. Please configure GEMINI_API_KEY inside code.gs.");
  }

  // Constructing a detailed prompt structure
  var systemPrompt = `You are James Castrission's executive email assistant. Your goal is to write a response draft.
You must strictly match the tone, layout, signature styles, vocabulary choices, and overarching formatting of James Castrission found in these reference style samples:
[SAMPLES START]
${styleSamples}
[SAMPLES END]

Here is the context of the email thread you are replying to:
[THREAD HISTORY START]
${threadContext}
[THREAD HISTORY END]

Follow these exact execution instructions from the user to craft the reply:
"${instructions}"

Do not include any conversational meta-text like 'Here is your draft:'. Provide ONLY the final draft email body ready to send.
You must end the email exactly with this snippet: <br><br>Cheers<br>James
`;

  var url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash:generateContent?key=${GEMINI_API_KEY}`;
  
  var payload = {
    "contents": [{
      "parts": [{
        "text": systemPrompt
      }]
    }]
  };

  var options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  var response = UrlFetchApp.fetch(url, options);
  var json = JSON.parse(response.getContentText());

  if (response.getResponseCode() !== 200) {
    throw new Error("Gemini API Error: " + (json.error ? json.error.message : response.getContentText()));
  }

  try {
    return json.candidates[0].content.parts[0].text;
  } catch(e) {
    throw new Error("Failed to parse response text generation from Gemini payload structure.");
  }
}

// Keeping your message view function pristine as a fallback helper
function onGmailMessageOpen(e) {
  var action = CardService.newAction().setFunctionName("getThreadText");
  var button = CardService.newTextButton().setText("Get Thread Text").setOnClickAction(action);
  var section = CardService.newCardSection().addWidget(button);

  return CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle("Thread Tester"))
      .addSection(section)
      .build();
}

function getThreadText(e) {
  GmailApp.setCurrentMessageAccessToken(e.gmail.accessToken);
  var messageId = e.gmail.messageId;
  var message = GmailApp.getMessageById(messageId);
  var thread = message.getThread();
  var messages = thread.getMessages();

  var text = messages.map(m => m.getPlainBody()).join("\n\n-----------------\n\n");

  var card = CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle("Thread Text"))
      .addSection(CardService.newCardSection().addWidget(CardService.newTextParagraph().setText(text.substring(0, 5000))))
      .build();

  return CardService.newActionResponseBuilder()
      .setNavigation(CardService.newNavigation().pushCard(card))
      .build();
}
