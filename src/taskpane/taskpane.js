/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, Word */

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = run;
    document.getElementById("select-tables").onclick = selectAllTables;
  }
});

export async function run() {
  return Word.run(async (context) => {
    // Insert a paragraph at the end of the document.
    const paragraph = context.document.body.insertParagraph("Hello World", Word.InsertLocation.end);

    // Change the paragraph color to blue.
    paragraph.font.color = "blue";

    await context.sync();
  });
}

function setStatusMessage(message) {
  const statusLabel = document.getElementById("item-subject");
  if (statusLabel) {
    statusLabel.textContent = message;
  }
}

export async function selectAllTables() {
  return Word.run(async (context) => {
    const tables = context.document.body.tables;
    tables.load("items");

    await context.sync();

    if (!tables.items || tables.items.length === 0) {
      setStatusMessage("文档中没有表格。");
      return;
    }

    let combinedRange = tables.items[0].getRange();

    for (let i = 1; i < tables.items.length; i += 1) {
      const tableRange = tables.items[i].getRange();
      combinedRange = combinedRange.expandTo(tableRange);
    }

    combinedRange.select();

    await context.sync();

    setStatusMessage(`已选择文档中的 ${tables.items.length} 个表格。`);
  });
}
