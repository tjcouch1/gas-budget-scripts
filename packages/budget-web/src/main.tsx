import { StrictMode, useEffect, useState } from "react";
import { createRoot } from "react-dom/client";
import { registerSW } from "virtual:pwa-register";
import { App } from "./App.tsx";
import { takeAppLink, takeRedirectParams } from "./auth/google-sign-in.ts";
import { createServices } from "./services.ts";
import "./index.css";

const services = createServices();
// Read (and remove from the address bar) Google's answer and an app link before anything renders
const redirect = takeRedirectParams(window);
const appLinkUrl = takeAppLink(window);

function Root() {
  const [updateAvailable, setUpdateAvailable] = useState(false);
  const [updateSW, setUpdateSW] = useState<
    ((reload?: boolean) => Promise<void>) | null
  >(null);

  useEffect(() => {
    // Service workers exist only in secure contexts (HTTPS/localhost); skip them elsewhere.
    if (!("serviceWorker" in navigator)) return;
    const update = registerSW({
      onNeedRefresh: () => setUpdateAvailable(true),
    });
    setUpdateSW(() => update);
  }, []);

  return (
    <App
      services={services}
      updateAvailable={updateAvailable}
      onUpdate={() => void updateSW?.(true)}
      redirect={redirect}
      appLinkUrl={appLinkUrl}
    />
  );
}

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <Root />
  </StrictMode>,
);
