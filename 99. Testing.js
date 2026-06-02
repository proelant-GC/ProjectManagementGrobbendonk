// File: 99. Testing

/**
 * TEST FUNCTION: Run this from the Apps Script IDE to test the email template.
 */
function testmail() {
  // 1. Declare a valid string variable for the error message
  const testErrorMessage = "Dit is een testfout - mag genegeerd worden.";
  
  // 2. Automatically get your own email address to send the test mail to
  const notificationEmail = Session.getActiveUser().getEmail(); 
  
  // 3. Initialize the HTML template from the Canvas file
  const emailTemplate = HtmlService.createTemplateFromFile('5. EmailTemplate');
  
  // 4. Assign the variables expected by the template
  emailTemplate.errorMessage = testErrorMessage;
  emailTemplate.timestamp = new Date().toLocaleString('nl-BE');
  
  // 5. Evaluate the template to generate the final HTML string
  const htmlBody = emailTemplate.evaluate().getContent();
  
  // 6. Send the email
  MailApp.sendEmail({
    to: notificationEmail,
    subject: '⚠️ TEST: Fout bij automatische Project Update (Grobbendonk)',
    htmlBody: htmlBody
  });
  
  console.log(`[INFO] Test foutmelding succesvol gemaild naar: ${notificationEmail}`);
}