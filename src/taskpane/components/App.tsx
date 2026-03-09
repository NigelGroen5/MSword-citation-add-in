import * as React from "react";
import Header from "./Header";
import { makeStyles } from "@fluentui/react-components";
import { useState } from "react";

interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
    padding: "16px",
  },
});


  /**
   * Sends selected text to /analyze
   * Has a 5 second timeout to handle slow/broken requests
   * @param text - the select text   
   * @returns Citation object with source_id, citation_text, confidence score and  a url
   */
const analyzeText = async (text: string) => {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 5000);
  try {
    // Call Api using PRD expected request
    const response = await fetch("/api/analyze", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text, document_id: "trustops-handbook-v1", user_id: "candidate_1" }),
      signal: controller.signal
    });
    const data = await response.json();
    return data;
  } finally {
    clearTimeout(timeout);
  }
};



const App: React.FC<AppProps> = (props: AppProps) => {
  const styles = useStyles();
  const [citations, setCitations] = useState([]);

  // For bonus, track loading and error states
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");

  // health check on load w/ basic troubleshooting
  React.useEffect(() => {
    fetch("/api/health")
      .then(r => r.json())
      .then(data => console.log("Backend healthy:", data))
      .catch(() => setError("Cannot reach backend. Please try again later."));
  }, []);

  const handleAnalyze = async () => {
    /** 
     * Handles analyze button click.
     * Reads selected word text, highlights it, and calls the API.
     * Inserts a comment and adds the citation the panel
     */
    setError("");
    let savedRange = null; // stores word range object to associate with citation for later selection/removal
    let text = "";
    
    setLoading(true);
    const citation_data = await (async () => {
      let result = null;
      // Read selection, highlight it, and track the range for later re-selection
      await Word.run(async (context) => {
        const range = context.document.getSelection();
        range.load("text");
        await context.sync();
        text = range.text;
        if (!text.trim()) {
          setError("Please select text before analyzing.");
          return;
        }
        range.font.highlightColor = "Yellow";
        range.track();
        await context.sync();
        savedRange = range;
        // Call API and catches errors
        try {
          result = await analyzeText(text);
        } catch (e) {
          setError("API failed. Please try again.");
          setLoading(false);
          return;
        }
        if (!result || result.confidence < 0.5) {
          setError("Unable to generate citation. Try refining selection.");
          setLoading(false);
          return;
        }
        // Bonus: Insert comment with citation text
        range.insertComment(`Citation: ${result.citation_text}`);
        await context.sync();
      });
      return result;
    })();

      setLoading(false);
      // Add citation to array 
      if (citation_data) {
        const newCitation = { ...citation_data, range: savedRange };
        setCitations(prev => [...prev, newCitation]);
      }
  };

  return (
    <div className={styles.root}>
      <Header logo="assets/logo.jpg" title={props.title} message="Citation Assist" />
      {/*Analyze button and handle errors */}
      <button onClick={handleAnalyze} style={{ display: "block", margin: "0 auto", backgroundColor: "#0078d4", color: "white", padding: "8px 24px", border: "none", borderRadius: "4px", cursor: "pointer", fontSize: "14px" }}>Analyze</button>
      {error && (
        <div>
          <p style={{ color: "red" }}>{error}</p>
          <button onClick={handleAnalyze} style={{ backgroundColor: "#0078d4", color: "white", border: "none", borderRadius: "4px", padding: "4px 12px", cursor: "pointer" }}>Retry</button>
        </div>
      )}
      {/*Loading indicator */}
      {loading && <p>Analyzing...</p>}
      {/* Citation cards with click to re-select text in document */}
      {citations.map((c, i) => (
        <div key={i} onClick={async () => {
          await Word.run(citations[i].range, async (context) => {
            citations[i].range.select();
            await context.sync();
          });
        }} style={{ border: "1px solid #e0e0e0", padding: "12px", margin: "8px 0", cursor: "pointer", borderRadius: "4px", boxShadow: "0 1px 4px rgba(0,0,0,0.1)" }}>
          <p>{c.citation_text}</p>
          <p style={{ fontSize: "12px", color: "gray" }}>{c.source_id}</p>
          <button onClick={async (e) => {
            e.stopPropagation();
            await Word.run(citations[i].range, async (context) => {
              citations[i].range.untrack();
              await context.sync();
            });
            setCitations(prev => prev.filter((_, j) => j !== i));
          }} style={{ fontSize: "11px", marginTop: "4px" }}>Remove</button>
        </div>
      ))}

    </div>
  );
};

export default App;
