// Load environment variables from .env file
require('dotenv').config();

// Confirm the OpenAI API key is loaded (sanity check)
console.log("OPENAI_API_KEY is:", process.env.OPENAI_API_KEY ? "SET" : "NOT SET");

const express = require('express');
const cors = require('cors');
const bodyParser = require('body-parser'); // Parses incoming request bodies
const axios = require('axios'); // HTTP client to call OpenAI

const app = express();
const port = 5000;

// Middleware
app.use(cors()); // Allow cross-origin requests
app.use(bodyParser.json()); // Parse JSON request bodies

// Route: POST /summarize
app.post('/summarize', async (req, res) => {
  const emailBody = req.body.body; // Extract email body from POST request

  console.log('Calling OpenAI API at:', 'https://api.openai.com/v1/chat/completions');

  try {
    const response = await axios.post(
      'https://api.openai.com/v1/chat/completions',
      {
        model: "gpt-3.5-turbo",
        messages: [{ role: "user", content: `Summarize this email: ${emailBody}` }],
        temperature: 0.7,
      },
      {
        headers: {
          'Authorization': `Bearer ${process.env.OPENAI_API_KEY}`,
          'Content-Type': 'application/json',
        },
      }
    );

    const summary = response.data.choices[0].message.content;
    res.json({ summary }); // Return summary to client
  } catch (error) {
    console.error('Error contacting OpenAI:', error.message);
    console.error('OpenAI error details:', error.response?.data || error.message);
    res.status(500).json({ error: 'Failed to contact OpenAI' });
  }
});

// Start server
app.listen(port, () => {
  console.log(`🚀 Server listening at http://localhost:${port}`);
});

// Optional health/test route to verify OpenAI access
app.get('/test-openai', async (req, res) => {
  try {
    const response = await axios.post(
      'https://api.openai.com/v1/chat/completions',
      {
        model: "gpt-3.5-turbo",
        messages: [{ role: "user", content: "Say hello!" }],
        temperature: 0.7,
      },
      {
        headers: {
          'Authorization': `Bearer ${process.env.OPENAI_API_KEY}`,
          'Content-Type': 'application/json',
        },
      }
    );

    const reply = response.data.choices[0].message.content;
    res.json({ reply });
  } catch (error) {
    console.error('Error contacting OpenAI:', error.message);
    res.status(500).json({ error: 'Failed to contact OpenAI' });
  }
});