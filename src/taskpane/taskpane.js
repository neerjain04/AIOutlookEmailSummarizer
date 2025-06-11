/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office */

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = run;
  }
});

export async function run() {
  /**
   * Insert your Outlook code here
   */

  const item = Office.context.mailbox.item;
  let insertAt = document.getElementById("item-subject");
  let label = document.createElement("b").appendChild(document.createTextNode("Subject: "));
  insertAt.appendChild(label);
  insertAt.appendChild(document.createElement("br"));
  insertAt.appendChild(document.createTextNode(item.subject));
  insertAt.appendChild(document.createElement("br"));
}

Office.onReady(() => {
  document.getElementById('myButton').onclick = () => {
    const item = Office.context.mailbox.item;
    // Get the subject of the current item
    const subject = item.subject || "No subject";
    document.getElementById('message').innerText = `Email subject: ${subject}`;
    
    // Get the body of the current item
    const body = item.body;
    body.getAsync("text", async (result) => {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
        const bodyText = result.value;
        document.getElementById('body').innerText = `Email body: ${bodyText}`;
        fetch("http://localhost:5000/summarize", {
          method: "POST",
          headers: {
            "Content-Type": "application/json"
          },
          body: JSON.stringify({ body: bodyText })
        })
        .then(response => response.json())
        .then(data => {
          if (data.summary) {
            document.getElementById('summary').innerText = `Summary: ${data.summary}`;
          } else {
            document.getElementById('summary').innerText = "No summary returned.";
          }
        })
        .catch(error => {
          console.error("Fetch error:", error);
          document.getElementById('summary').innerText = "Failed to contact server.";
        });
      } else {
        document.getElementById('body').innerText = "Failed to get email body.";
      }
    });
  };
});