import * as React from "react";
import { Analytics } from "@vercel/analytics/react";
import { ThemeProvider } from "next-themes";
import { createRoot } from "react-dom/client";
import { TooltipProvider } from "@/components/ui/tooltip";
import { clearLegacyAgentKeys } from "./agent/settings";
import { App } from "./App";
import "./index.css";

clearLegacyAgentKeys();

// StrictMode double-invokes render work in dev, which skews editor perf
// profiling; opt back in with ?strict=1 or VITE_STRICT_MODE=1.
const useStrictMode =
  new URLSearchParams(window.location.search).get("strict") === "1" ||
  import.meta.env.VITE_STRICT_MODE === "1";

const app = (
  <ThemeProvider attribute="class" defaultTheme="light" disableTransitionOnChange enableSystem={false}>
    <TooltipProvider delay={400}>
      <App />
    </TooltipProvider>
    <Analytics />
  </ThemeProvider>
);

createRoot(document.getElementById("root")!).render(
  useStrictMode ? <React.StrictMode>{app}</React.StrictMode> : app
);
