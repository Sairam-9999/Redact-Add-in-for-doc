import React, { useEffect, useState } from "react";

async function checkandload(context: any) {
  const platform = Office.context.platform;
  if (platform === Office.PlatformType.Mac || platform === Office.PlatformType.PC) {
    try {
        const doc = context.document;
        doc.load("trackRevisions");
        await context.sync();
        doc.trackRevisions = true;
        console.log("Track Changes enabled");
    } catch (e) {
      console.warn("Track Changes not available on this desktop host:", e);
    }
  } else {
    console.log("Skipping Track Changes on Web");
  }
}

export default function App() {
  const [ready, setReady] = useState(false);
  const [status, setStatus] = useState("");
  const [headerInserted, setHeaderInserted] = useState(false); 

  useEffect(() => {
    Office.onReady(() => setReady(true));
  }, []);

  const redactDocument = async () => {
    setStatus("Processing document...");

    await Word.run(async (context) => {
      await checkandload(context);
      const body = context.document.body;
      body.load("paragraphs, tables");
      await context.sync();
      

      
      if (!headerInserted) {
        const sections = context.document.sections;
        sections.load("items");
        await context.sync();

        if (sections.items.length > 0) {
          const section = sections.items[0];
          const header = section.getHeader("Primary");
          header.insertParagraph("CONFIDENTIAL DOCUMENT", Word.InsertLocation.start);
          setHeaderInserted(true); 
        }
      }

      // Redaction regexes
      const email = /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi;
      const phone = /\(?\b\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}\b/g;
      const ssn = /\b\d{3}-\d{2}-\d{4}\b/g;
      const cc = /\b\d{4}-\d{4}-\d{4}-\d{4}\b/g;

      
      body.paragraphs.items.forEach((p) => {
        const r = p.text
          .replace(email, "[REDACTED EMAIL]")
          .replace(phone, "[REDACTED PHONE]")
          .replace(ssn, "[REDACTED SSN]")
          .replace(cc, "[REDACTED CREDIT CARD]");
        if (r !== p.text) {
          p.insertText(r, Word.InsertLocation.replace);
        }
      });

      await context.sync();
    });

    setStatus("Redaction complete");
  };

  return (
    <div style={{ padding: 12, fontFamily: "Segoe UI" }}>
      <h1>Doco Challenge</h1>

      <button disabled={!ready} onClick={redactDocument}>
        Redact & Add Confidential Header
      </button>

      <p style={{ color: "green" }}>{status}</p>
    </div>
  );
}
