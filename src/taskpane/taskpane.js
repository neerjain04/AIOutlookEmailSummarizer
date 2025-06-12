/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office */

Office.onReady(() => {
  try {
    if (Office.context.mailbox && Office.context.mailbox.item) {
      const item = Office.context.mailbox.item;

      item.body.getAsync("text", async (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          const bodyText = result.value;

          try {
            document.getElementById("summary").innerText = "Loading summary...";
            document.getElementById("spinner").style.display = "block";
            const response = await fetch("http://localhost:5000/summarize", {
              method: "POST",
              headers: {
                "Content-Type": "application/json"
              },
              body: JSON.stringify({ body: bodyText })
            });

            const data = await response.json();
            document.getElementById("spinner").style.display = "none";

            if (data.summary) {
              document.getElementById("summary").innerText = data.summary;
            } else {
              document.getElementById("summary").innerText = "No summary returned.";
            }

          } catch (err) {
            console.error("Fetch error:", err);
            document.getElementById("summary").innerText = "Failed to contact server.";
          }

        } else {
          document.getElementById("summary").innerText = "Failed to get email body.";
        }
      });
    } else {
      document.getElementById("summary").innerText = "Office context not ready.";
    }
  } catch (e) {
    console.error("Unhandled error:", e);
  }
});


// Copy summary to clipboard
function copySummary() {
  const summaryText = document.getElementById("summary").innerText;
  navigator.clipboard.writeText(summaryText)
    .then(() => alert("Summary copied!"))
    .catch(err => alert("Failed to copy summary."));
}