import init, { xlsx_conso_writer_stream } from "./pkg/wasm_excel_conso.js";

async function generateExcel() {
  console.log("Initializing WASM...");
  const metadataDiv = document.getElementById("metadataList");
  try {
    await init();
  } catch (e) {
    console.error("WASM init failed:", e);
    return;
  }

  const fileInput = document.getElementById("txtFile");
  const fileList = fileInput.files;
  if (fileList.length === 0) {
    alert("Please select at least one file.");
    return;
  }
  const file = fileList[0];
  console.log(`Reading file: ${file.name}`);
  metadataDiv.textContent = `Reading file: ${file.name}`;
  const fileContent = await file.text();

  try {
    // Ask user where to save the XLSX file
    const handle = await window.showSaveFilePicker({
      suggestedName: "consolidated.xlsx",
      types: [{
        description: "Excel File",
        accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] }
      }]
    });
    const writable = await handle.createWritable();

    console.log("Generating Excel...");
    const begin = Date.now();
    // Call the streaming WASM export
    await xlsx_conso_writer_stream(fileContent, writable);
    await writable.close();
    const end = Date.now();
    const durationMs = end - begin;
    const minutes = Math.floor(durationMs / (1000 * 60));
    const seconds = Math.floor((durationMs % (1000 * 60)) / 1000);
    console.log(`TimeSpentFor convert== ${minutes} mins ${seconds} secs`);
    metadataDiv.textContent = "Excel saved successfully!";
  } catch (e) {
    console.error("WASM Excel error:", e);
    metadataDiv.textContent = "Error generating Excel!";
  }
}

document
  .getElementById("generateBtn")
  .addEventListener("click", generateExcel);