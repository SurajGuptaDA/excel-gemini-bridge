/* global Excel */
import { useState } from "react";

export default function Taskpane() {
  const [prompt, setPrompt] = useState("Add a SUM formula below the column.");
  const [plan, setPlan] = useState(null);
  const [status, setStatus] = useState("");

  async function requestPlan() {
    setStatus("Reading selection...");
    let payload;
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = context.workbook.getSelectedRange();
      sheet.load("name");
      range.load(["address", "values", "formulas"]);
      await context.sync();
      payload = {
        prompt,
        sheet_name: sheet.name,
        address: range.address,
        values: range.values,
        formulas: range.formulas,
      };
    });

    const res = await fetch("http://127.0.0.1:8000/agent/analyze", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    setPlan(JSON.parse(data.plan));
    setStatus("Ready to review.");
  }

  async function applyPlan() {
    if (!plan?.updates?.length) return;
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      for (const u of plan.updates) {
        const target = sheet.getRange(u.address);
        if (u.kind === "formulas") target.formulas = u.data;
        else target.values = u.data;
      }
      await context.sync();
    });
    setStatus("Applied updates.");
    setPlan(null);
  }

  return (
    <div>
      <textarea value={prompt} onChange={(e) => setPrompt(e.target.value)} rows={3} />
      <button onClick={requestPlan}>Preview with Gemini</button>
      {plan && (
        <div>
          <p>{plan.summary}</p>
          <button onClick={applyPlan}>Apply to Sheet</button>
        </div>
      )}
      <p>{status}</p>
    </div>
  );
}
