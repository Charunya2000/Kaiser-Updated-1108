import test from "node:test";
import assert from "node:assert/strict";
import XLSX from "xlsx";
import { parseUploadedFile } from "../src/intake/fileParser.js";

function makeFile(name, buffer) {
  return {
    name,
    arrayBuffer: async () => buffer,
  };
}

test("parseUploadedFile extracts structured QA rows from Excel worksheets", async () => {
  const workbook = XLSX.utils.book_new();
  const rows = [
    ["Question", "MA Response", "GA Response", "Comments"],
    ["What is your customer service strategy?", "We provide 24/7 support.", "We use digital self-service triage.", "Reviewed by team."],
    ["How do you ensure member privacy?", "Encrypted communication.", "Strict access controls.", "Needs legal sign-off."],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(workbook, sheet, "QA Sheet");

  const buffer = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  const file = makeFile("questionnaire.xlsx", buffer.buffer ?? buffer);
  const result = await parseUploadedFile(file);

  assert.equal(result.name, "questionnaire.xlsx");
  assert.deepEqual(result.sheetNames, ["QA Sheet"]);
  assert.ok(result.text.includes("Q1: What is your customer service strategy?"));
  assert.ok(result.text.includes("MA Response: We provide 24/7 support."));
  assert.ok(result.text.includes("GA Response: We use digital self-service triage."));
  assert.ok(result.text.includes("Comments: Reviewed by team."));
  assert.ok(result.text.includes("Q2: How do you ensure member privacy?"));
  assert.ok(result.text.includes("Comments: Needs legal sign-off."));
});


test("parseUploadedFile preserves Excel cell comments in structured QA output", async () => {
  const workbook = XLSX.utils.book_new();
  const rows = [
    ["Question", "Response", "Comments"],
    ["What compliance controls do you use?", "We test quarterly.", "Review note."],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet["A2"].c = [{ a: "QA", t: "Question-level comment." }];
  sheet["B2"].c = [{ a: "QA", t: "Response-level comment." }];
  XLSX.utils.book_append_sheet(workbook, sheet, "QA Sheet");

  const buffer = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  const file = makeFile("questionnaire.xlsx", buffer.buffer ?? buffer);
  const result = await parseUploadedFile(file);

  assert.ok(result.text.includes("Q1: What compliance controls do you use?"));
  assert.ok(result.text.includes("Response: We test quarterly."));
  assert.ok(result.text.includes("Comments: Question-level comment.; Response-level comment.; Review note."));
});


test("parseUploadedFile falls back to pipe-delimited sheet rendering when no QA header is present", async () => {
  const workbook = XLSX.utils.book_new();
  const rows = [
    ["Name", "Value"],
    ["Alpha", "10"],
    ["Beta", "20"],
  ];
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(workbook, sheet, "Data");

  const buffer = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  const file = makeFile("data.xlsx", buffer.buffer ?? buffer);
  const result = await parseUploadedFile(file);

  assert.ok(result.text.includes("Name | Value"));
  assert.ok(result.text.includes("Alpha | 10"));
  assert.ok(result.text.includes("Beta | 20"));
});
