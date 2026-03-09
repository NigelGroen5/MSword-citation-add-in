/**
 * Proxy server to forward API requests to the citation backend.
 * Needed because the backend doesn't include CORS headers,
 * which browsers require for cross-origin requests.
 * Runs on port 3001 and forwards /api/* to the backend.
 */

const express = require("express");
const { createProxyMiddleware } = require("http-proxy-middleware");
const cors = require("cors");

const app = express();

// Allow requests from the add-in (localhost:3000)
app.use(cors());

// Send API requests to the citation backend
app.use("/api", createProxyMiddleware({
  target: "https://citation-service-759083008215.us-east1.run.app",
  changeOrigin: true,
  pathRewrite: { "^/api": "" }, // remove /api prefix when forwarding
}));

app.listen(3001, () => console.log("Proxy running on http://localhost:3001"));