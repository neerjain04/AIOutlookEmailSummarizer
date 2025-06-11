// server.js
require('dotenv').config();

console.log("OPENAI_API_KEY is:", process.env.OPENAI_API_KEY ? "SET" : "NOT SET"); // Ensure the OpenAI API key is set in the environment variables

const express = require('express');
const cors = require('cors');
const bodyParser = require('body-parser');
const axios = require('axios');



const app = express();
const port = 5000;

app.use(cors());
app.use(bodyParser.json());

app.post('/summarize', async (req, res) => {
  const emailBody = req.body.body;
    console.log('Calling OpenAI API at:', 'https://api.openai.com/v1/chat/completions'); // Log the API endpoint being called

  try {
    const response = await axios.post(
      'https://api.openai.com/v1/chat/completions',
      {
        model: "gpt-3.5-turbo", // or gpt-3.5-turbo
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
    res.json({ summary });
  } catch (error) {
    console.error('Error contacting OpenAI:', error.message);
    console.error('OpenAI error details:', error.response?.data || error.message); // Log detailed error information from OpenAI
    res.status(500).json({ error: 'Failed to contact OpenAI' });
  }
});

app.listen(port, () => {
  console.log(`🚀 Server listening at http://localhost:${port}`);
});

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

