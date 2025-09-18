const aw = require('@aspose/words');
const fs = require('fs');
const path = require('path');

async function countAndExtractFormFieldsAndCellsToCSV(docxPath, outputCSVPath) {
  const doc = new aw.Document(docxPath);
  const NodeType = aw.NodeType;
  const FORM_FIELD_TYPE = 25;
  const CELL_TYPE = 7;
  const allNodes = doc.getChildNodes(NodeType.Any, true);
  const extractedData = [];

  for (const node of allNodes) {
    const typeId = node.nodeType;
    if (typeId === FORM_FIELD_TYPE) {
      const formField = node.asFormField();
      let fieldValue;
      if (typeof formField.checked === "boolean") {
        fieldValue = formField.checked ? "checked" : node.getText();
      } else {
        fieldValue = formField.result;
        if (!fieldValue || fieldValue.trim() === "") {
          fieldValue = node.getText();
        }
      }
      extractedData.push({
        Type: "FormField",
        Name: formField.name || "",
        FieldType: formField.type.toString(),
        Value: fieldValue.replace(/\r?\n|\r/g, " "),
      });
    } else if (typeId === CELL_TYPE) {
      const cellText = node.getText();
      extractedData.push({
        Type: "Cell",
        Name: "",
        FieldType: "",
        Value: cellText.replace(/\r?\n|\r/g, " "),
      });
    }
  }

  const csvHeaders = ["Type", "Name", "FieldType", "Value"];
  const csvLines = [csvHeaders.join(";")];
  extractedData.forEach((item) => {
    const line = [
      item.Type,
      item.Name.replace(/;/g, ","),
      item.FieldType,
      item.Value.replace(/;/g, ","),
    ].join(";");
    csvLines.push(line);
  });

  const csvContent = csvLines.join("\n");
  fs.writeFileSync(outputCSVPath, csvContent, "utf-8");
  console.log(`File CSV salvato su: ${outputCSVPath}`);
  return extractedData;
}

function readCSVtoArray(csvPath) {
  const content = fs.readFileSync(csvPath, "utf-8");
  const lines = content.trim().split("\n");
  const headers = lines[0].split(";");
  return lines.slice(1).map(line => {
    const cols = line.split(";");
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = cols[i];
    });
    return obj;
  });
}

function extractDifferences(emptyData, fullData, outputCSVPath) {
  const makeKey = (obj) => `${obj.Type}|${obj.Name}|${obj.FieldType}|${obj.Value}`;
  const emptySet = new Set(emptyData.map(makeKey));

  const diffData = fullData.filter(row => !emptySet.has(makeKey(row)));

  if (diffData.length === 0) {
    console.log(`Nessuna differenza trovata per: ${outputCSVPath}`);
    return;
  }

  const headers = ["Type", "Name", "FieldType", "Value"];
  const csvLines = [headers.join(";")];
  diffData.forEach(item => {
    const line = [
      item.Type,
      item.Name.replace(/;/g, ","),
      item.FieldType,
      item.Value.replace(/;/g, ","),
    ].join(";");
    csvLines.push(line);
  });

  fs.writeFileSync(outputCSVPath, csvLines.join("\n"), "utf-8");
  console.log(`CSV differenze salvato su: ${outputCSVPath}`);
}

async function processFolders(templatesFolder, compiledFolder, outputFolder) {
  if (!fs.existsSync(outputFolder)) {
    fs.mkdirSync(outputFolder, { recursive: true });
  }
  const templateFiles = fs.readdirSync(templatesFolder).filter(f => f.toLowerCase().endsWith('.docx'));

  for (const filename of templateFiles) {
    try {
      const templatePath = path.join(templatesFolder, filename);
      const compiledPath = path.join(compiledFolder, filename);

      // Percorsi output CSV
      const templateCSV = path.join(outputFolder, filename.replace(/\.docx$/i, '_empty.csv'));
      const compiledCSV = path.join(outputFolder, filename.replace(/\.docx$/i, '_full.csv'));
      const diffCSV = path.join(outputFolder, filename.replace(/\.docx$/i, '_diff.csv'));

      // Estrazione da template (empty)
      await countAndExtractFormFieldsAndCellsToCSV(templatePath, templateCSV);

      if (fs.existsSync(compiledPath)) {
        // Estrazione da compiled (full)
        await countAndExtractFormFieldsAndCellsToCSV(compiledPath, compiledCSV);

        // Lettura CSV
        const emptyData = readCSVtoArray(templateCSV);
        const fullData = readCSVtoArray(compiledCSV);

        // Creazione CSV differenze
        extractDifferences(emptyData, fullData, diffCSV);
      } else {
        console.log(`File corrispondente non trovato in compiled per: ${filename}`);
      }
    } catch (err) {
      console.error(`Errore elaborando ${filename}:`, err);
    }
  }
}

async function main() {
  const templatesFolder = './templates';
  const compiledFolder = './compiled';
  const outputFolder = './output_csv';

  await processFolders(templatesFolder, compiledFolder, outputFolder);
}

main();
