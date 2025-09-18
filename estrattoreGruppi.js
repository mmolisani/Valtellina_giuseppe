const aw = require('@aspose/words');
const fs = require('fs');
const path = require('path');

function findAncestorParagraph(node) {
  let current = node;
  while (current && current.nodeType !== aw.NodeType.Paragraph) {
    current = current.parentNode;
  }
  return current;
}

async function extractAndGroupNodesDetailed(docxPath, outputCSVPath) {
  const doc = new aw.Document(docxPath);
  const NodeType = aw.NodeType;
  const FORM_FIELD_TYPE = 25;
  const CELL_TYPE = 7;

  const layoutCollector = new aw.Layout.LayoutCollector(doc);
  doc.updatePageLayout();
  const layoutEnumerator = new aw.Layout.LayoutEnumerator(doc);

  const allNodes = doc.getChildNodes(NodeType.Any, true);
  const filteredNodes = [];

  for (const node of allNodes) {
    if (node.nodeType === FORM_FIELD_TYPE || node.nodeType === CELL_TYPE) {
      const paraNode = findAncestorParagraph(node);
      if (!paraNode) continue;

      const startPageIndex = layoutCollector.getStartPageIndex(node);
      const paraEntity = layoutCollector.getEntity(paraNode);
      if (!paraEntity) continue;

      layoutEnumerator.current = paraEntity;

      const nodeText = node.getText().trim();
      let foundSpan = null;

      function exploreLayout() {
        do {
          if (layoutEnumerator.type === aw.Layout.LayoutEntityType.Span) {
            const spanText = layoutEnumerator.text.trim();
            if (spanText.length > 0) {
              if (spanText.startsWith(nodeText) || nodeText.startsWith(spanText)) {
                foundSpan = layoutEnumerator.rect;
                return true;
              }
            }
          }
          if (layoutEnumerator.moveFirstChild()) {
            if (exploreLayout()) {
              layoutEnumerator.moveParent();
              return true;
            }
            layoutEnumerator.moveParent();
          }
        } while (layoutEnumerator.moveNext());
        return false;
      }

      exploreLayout();

      const rect = foundSpan || layoutEnumerator.rect;

      let value;
      if (node.nodeType === FORM_FIELD_TYPE) {
        const formField = node.asFormField();
        if (typeof formField.checked === "boolean") {
          value = formField.checked ? "checked" : node.getText();
        } else {
          value = formField.result || node.getText();
        }
      } else {
        value = node.getText();
      }

      filteredNodes.push({
        Type: node.nodeType === FORM_FIELD_TYPE ? "FormField" : "Cell",
        Name: node.nodeType === FORM_FIELD_TYPE ? (node.asFormField().name || "") : "",
        FieldType: node.nodeType === FORM_FIELD_TYPE ? node.asFormField().type.toString() : "",
        Value: value.replace(/\r?\n|\r/g, " ").replace(/;/g, ","),
        Page: startPageIndex,
        X: rect.x,
        Y: rect.y,
        Width: rect.width,
        Height: rect.height,
      });
    }
  }

  filteredNodes.sort((a, b) => {
    if (a.Page !== b.Page) return a.Page - b.Page;
    if (Math.abs(a.Y - b.Y) > 1e-3) return a.Y - b.Y;
    return a.X - b.X;
  });

  const verticalThreshold = 10;
  const horizontalThreshold = 50;
  let groupId = 0;
  const groups = [];

  filteredNodes.forEach(node => {
    let foundGroup = null;
    for (let grp of groups) {
      if (grp.page === node.Page) {
        if (Math.abs(grp.lastY - node.Y) < verticalThreshold) {
          if (Math.abs(node.X - grp.lastX) < horizontalThreshold) {
            foundGroup = grp;
            break;
          }
        }
        if ((node.Y < grp.lastY) && (grp.lastY - node.Y < verticalThreshold)) {
          if (Math.abs(node.X - grp.lastX) < horizontalThreshold) {
            foundGroup = grp;
            break;
          }
        }
      }
    }
    if (!foundGroup) {
      groupId++;
      foundGroup = { id: groupId, page: node.Page, lastX: node.X, lastY: node.Y };
      groups.push(foundGroup);
    }
    node.Group = foundGroup.id;
    foundGroup.lastX = node.X;
    foundGroup.lastY = node.Y;
  });

  const headers = ["Type", "Name", "FieldType", "Value", "Page", "X", "Y", "Width", "Height", "Group"];
  const csvLines = [headers.join(";")];
  filteredNodes.forEach(n => {
    const line = [
      n.Type, n.Name, n.FieldType, n.Value, n.Page,
      n.X.toFixed(2), n.Y.toFixed(2), n.Width.toFixed(2), n.Height.toFixed(2),
      n.Group
    ].join(";");
    csvLines.push(line);
  });
  fs.writeFileSync(outputCSVPath, csvLines.join("\n"), "utf-8");
  console.log(`File CSV (dettagliato con gruppi) salvato: ${outputCSVPath}`);

  return filteredNodes;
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

      const templateCSV = path.join(outputFolder, filename.replace(/\.docx$/i, '_empty.csv'));
      const compiledCSV = path.join(outputFolder, filename.replace(/\.docx$/i, '_full.csv'));
      const diffCSV = path.join(outputFolder, filename.replace(/\.docx$/i, '_diff.csv'));

      const emptyData = await extractAndGroupNodesDetailed(templatePath, templateCSV);

      if (fs.existsSync(compiledPath)) {
        const fullData = await extractAndGroupNodesDetailed(compiledPath, compiledCSV);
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
