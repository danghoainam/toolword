const fs = require('fs');
const PizZip = require('pizzip');

const content = fs.readFileSync('./public/Trial temp.docx', 'binary');
const zip = new PizZip(content);
const docText = zip.file("word/document.xml")?.asText() || "";

const cleanText = docText.replace(/<[^>]+>/g, "");
console.log("Found variables in cleanText with { ... } regex:");
const regex = /\{([^{}]+)\}/g;
let match;
while ((match = regex.exec(cleanText)) !== null) {
  console.log("-> ", match[1]);
}

console.log("\nVariables with old regex [a-zA-Z0-9_]+ on raw docText:");
const oldRegex = /\{([a-zA-Z0-9_]+)\}/g;
while ((match = oldRegex.exec(docText)) !== null) {
  console.log("-> ", match[1]);
}
