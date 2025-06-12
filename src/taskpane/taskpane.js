/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office */

// This function runs when the Office.js runtime is ready
Office.onReady(() => {
  try {
    // Check if an email is currently open in Outlook
    if (Office.context.mailbox && Office.context.mailbox.item) {
      const item = Office.context.mailbox.item;

      // Asynchronously get the plain text body of the email
      item.body.getAsync("text", async (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          const bodyText = result.value; // The plain text of the email body

          try {
            // Show loading indicator and message
            document.getElementById("summary").innerText = "Loading summary...";
            document.getElementById("spinner").style.display = "block";

            // Send email body to your local backend server for summarization
            const response = await fetch("http://localhost:5000/summarize", {
              method: "POST",
              headers: {
                "Content-Type": "application/json"
              },
              body: JSON.stringify({ body: bodyText }) // Send the email body as JSON
            });

            const data = await response.json();

            // Hide the spinner once response is received
            document.getElementById("spinner").style.display = "none";

            // Display the summary if available
            if (data.summary) {
              document.getElementById("summary").innerText = data.summary;
            } else {
              document.getElementById("summary").innerText = "No summary returned.";
            }

          } catch (err) {
            // Catch network or fetch-related errors
            console.error("Fetch error:", err);
            document.getElementById("summary").innerText = "Failed to contact server.";
          }

        } else {
          // If we couldn't retrieve the email body
          document.getElementById("summary").innerText = "Failed to get email body.";
        }
      });
    } else {
      // If Office context or mailbox item isn't ready
      document.getElementById("summary").innerText = "Office context not ready.";
    }
  } catch (e) {
    // Catch unexpected/unhandled errors
    console.error("Unhandled error:", e);
  }
});

// This function copies the summary text to the clipboard
function copySummary() {
  const summaryText = document.getElementById("summary").innerText;
  navigator.clipboard.writeText(summaryText)
    .then(() => alert("Summary copied!"))
    .catch(err => alert("Failed to copy summary."));
}
