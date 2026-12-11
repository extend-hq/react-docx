import * as React from "react";
import { Analytics } from "@vercel/analytics/react";
import { ThemeProvider } from "next-themes";
import { createRoot } from "react-dom/client";
import { TooltipProvider } from "@/components/ui/tooltip";
import { clearLegacyAgentKeys } from "./agent/settings";
import { App } from "./App";
import "./index.css";
import { Skin, initialSkin, type SkinName } from "./skins/skin";

clearLegacyAgentKeys();

// StrictMode double-invokes render work in dev, which skews editor perf
// profiling; opt back in with ?strict=1 or VITE_STRICT_MODE=1.
const useStrictMode =
  new URLSearchParams(window.location.search).get("strict") === "1" ||
  import.meta.env.VITE_STRICT_MODE === "1";

function Playground() {
  const [name, setName] = React.useState(initialSkin);
  function changeSkin(next: SkinName) {
    const url = new URL(window.location.href);
    if (next === "default") url.searchParams.delete("skin");
    else url.searchParams.set("skin", next);
    window.history.replaceState(window.history.state, "", url);
    setName(next);
  }

  return (
    <ThemeProvider
      attribute="class"
      defaultTheme="light"
      forcedTheme={name === "default" ? undefined : "light"}
      disableTransitionOnChange
      enableSystem={false}
    >
      <TooltipProvider delay={400}>
        <Skin name={name} onNameChange={changeSkin}>
          <App />
        </Skin>
      </TooltipProvider>
      <Analytics />
    </ThemeProvider>
  );
}

const app = <Playground />;

createRoot(document.getElementById("root")!).render(
  useStrictMode ? <React.StrictMode>{app}</React.StrictMode> : app
);
