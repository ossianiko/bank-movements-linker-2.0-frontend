import React from "react";
import { Button } from "../components/Button";
import { Card } from "../components/Card";
import { startLogin } from "../auth/oauth";

export function Landing() {
  return (
    <div className="min-h-screen flex items-center justify-center p-6">
      <Card title="Ordinanti Dashboard" className="w-full max-w-md">
        <p className="text-slate-600 mb-5">
          Accedi tramite Cognito Hosted UI (Authorization Code + PKCE).
        </p>
        <Button onClick={() => startLogin()}>Login</Button>
        <div className="mt-4 text-xs text-slate-500">
          Primo accesso? Usa “Forgot password” nella schermata Hosted UI per impostare la password definitiva.
        </div>
      </Card>
    </div>
  );
}
