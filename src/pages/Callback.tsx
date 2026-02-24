import React, { useEffect, useState } from "react";
import { exchangeCodeForTokens } from "../auth/oauth";
import { Card } from "../components/Card";

export function Callback(props: { onDone: () => void }) {
  const [msg, setMsg] = useState("Completamento login...");

  useEffect(() => {
    (async () => {
      try {
        const url = new URL(window.location.href);
        const code = url.searchParams.get("code");
        const state = url.searchParams.get("state");
        if (!code || !state) throw new Error("Missing code/state");

        await exchangeCodeForTokens(code, state);

        window.history.replaceState({}, document.title, "/dashboard");
        props.onDone();
      } catch (e: any) {
        setMsg(e?.message ?? "Errore callback");
      }
    })();
  }, []);

  return (
    <div className="min-h-screen flex items-center justify-center p-6">
      <Card title="Login" className="w-full max-w-md">
        <div className="text-slate-700">{msg}</div>
      </Card>
    </div>
  );
}
