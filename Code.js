function submitToForm() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();

  const formUrl = "https://docs.google.com/forms/d/e/1FAIpQLScyyd7d9LIrcbanH2Bu---yvjgupLtmtjypfE2WVYADPcRyLg/formResponse";

  for (let i = 1; i < data.length; i++) {
     const id = data[i][0];
    const panjang = data[i][1];
    const lebar = data[i][2];
    const tinggi = data[i][3];
    const checkbox = data[i][4];

     // ⛔ Skip if done (biar gak double submit)
    if (checkbox === true) continue;

     // ⛔ Skip if the data is empty
    if (!id || !panjang || !lebar || !tinggi) {
      Logger.log("Skip line " + (i + 1) + " because the data is empty");
      continue;
    }

    const payload = {
      "entry.2146889963": id, //NOTE: chage entry ids according to form
      "entry.904491160": panjang,
      "entry.1012236482": lebar,
      "entry.629634012": tinggi
    };

    const options = {
      "method": "post",
      "payload": payload
    };

    try {
      UrlFetchApp.fetch(formUrl, options);

      // ✅ if success → checkboxed + set status DONE
      sheet.getRange(i + 1, 5).setValue(true);     // kolom E (Checkbox)  // kolom F (Status)

    } catch (error) {
      Logger.log("Error in line " + (i + 1));
    }

    Utilities.sleep(500); // set interval (hindari limit)
  }
}