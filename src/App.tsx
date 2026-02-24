import React, { useEffect, useState } from "react";
import { Landing } from "./pages/Landing";
import { Callback } from "./pages/Callback";
import { Dashboard } from "./pages/Dashboard";
import { loadConfig } from "./config";
import { isAccessTokenValid } from "./auth/tokenStore";
import { refreshTokensIfNeeded } from "./auth/oauth";

type Route = "landing" | "callback" | "dashboard";

function getRoute(): Route {
  const p = window.location.pathname;
  if (p.startsWith("/callback")) return "callback";
  if (p.startsWith("/dashboard")) return "dashboard";
  return "landing";
}

export function App() {
  const [route, setRoute] = useState<Route>(getRoute());
  const [ready, setReady] = useState(false);
  const [bootError, setBootError] = useState<string | null>(null);

  useEffect(() => {
    const onPop = () => setRoute(getRoute());
    window.addEventListener("popstate", onPop);
    return () => window.removeEventListener("popstate", onPop);
  }, []);

  useEffect(() => {
    (async () => {
      try {
        await loadConfig();
        if (!isAccessTokenValid()) {
          await refreshTokensIfNeeded();
        }
        setReady(true);
      } catch (e: any) {
        setBootError(e?.message ?? "Errore inizializzazione");
      }
    })();
  }, []);

  function goto(path: string) {
    window.history.pushState({}, "", path);
    setRoute(getRoute());
  }

  if (bootError) {
    return (
      <div className="min-h-screen flex items-center justify-center p-6">
        <div className="bg-white rounded-2xl shadow p-5 max-w-lg w-full">
          <div className="text-lg font-semibold mb-2">Errore</div>
          <div className="text-slate-700 text-sm whitespace-pre-wrap">{bootError}</div>
          <div className="mt-3 text-xs text-slate-500">
            Suggerimento: esegui lo script di deploy che genera <code>/config.json</code>.
          </div>
        </div>
      </div>
    );
  }

  if (!ready) {
    return (
      <div className="min-h-screen flex items-center justify-center p-6">
        <div className="text-slate-700">Avvio...</div>
      </div>
    );
  }

  if (route === "dashboard" && !isAccessTokenValid()) {
    goto("/");
    return null;
  }

  if (route === "callback") {
    return <Callback onDone={() => goto("/dashboard")} />;
  }

  if (route === "dashboard") {
    return <Dashboard />;
  }

  return <Landing />;
}
