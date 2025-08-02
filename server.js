require('dotenv').config();
console.log("Sending from USER:", process.env.USER);
const express = require('express');
const path = require('path');
const fs = require('fs');
const bodyParser = require('express').urlencoded({ extended: true });

const { ClientSecretCredential } = require('@azure/identity');
const { Client } = require('@microsoft/microsoft-graph-client');
require('isomorphic-fetch');

const app = express();

app.use(express.static(path.join(__dirname, 'public')));

// AUTH for Microsoft Graph
const credential = new ClientSecretCredential(
  process.env.TENANT_ID,
  process.env.CLIENT_ID,
  process.env.CLIENT_SECRET
);

// Microsoft Graph client
const graphClient = Client.initWithMiddleware({
  authProvider: {
    getAccessToken: async () => {
      const tokenResponse = await credential.getToken('https://graph.microsoft.com/.default');
      return tokenResponse.token;
    }
  }
});

// Handle form submissions
app.post('/submit', bodyParser, async (req, res) => {
  const { firstName, lastName, email, phone, zip } = req.body;
  const row = `${Date.now()},${firstName},${lastName},${email},${phone},${zip}\n`;
  fs.appendFileSync('leads.csv', row);

  // Email details
  const mail = {
    message: {
      subject: "New Lead Submitted!",
      body: {
        contentType: "Text",
        content:
          `A new lead was submitted:\n` +
          `First Name: ${firstName}\nLast Name: ${lastName}\nEmail: ${email}\nPhone: ${phone}\nZIP: ${zip}`
      },
      toRecipients: [
        { emailAddress: { address: process.env.MAIL_USER } }
      ]
    }
  };

  try {
    console.log("Sending from MAIL_USER:", process.env.MAIL_USER);
    await graphClient.api('/users/' + process.env.MAIL_USER + '/sendMail')
      .post(mail);
    res.sendFile(path.join(__dirname, 'public', 'thankyou.html'));
  } catch (err) {
    console.error("Email sending error:", err);
    res.send('<h1>Failed to send email. Please try again.</h1>');
  }
});

// Start the server
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running at http://localhost:${PORT}`));
