import type { IntegrationInformation } from "reusable-components";

export type AuthState =
  | { kind: "loading" }
  | { kind: "logged_out"; signIn: () => void }
  | { kind: "missing_scope"; scopes: string }
  | { kind: "ready"; accessToken: string }
  | { kind: "unavailable" }
  | { kind: "error"; message: string };

const REQUIRED_SCOPE = "Sites.Read.All";

export function decodeJwtPayload(token: string): Record<string, unknown> {
  const parts = token.split(".");
  if (parts.length !== 3) return {};
  const base64Url = parts[1];
  const base64 = base64Url.replace(/-/g, "+").replace(/_/g, "/");
  const pad = base64.length % 4;
  const padded = pad ? base64 + "=".repeat(4 - pad) : base64;
  try {
    const json = atob(padded);
    return JSON.parse(json);
  } catch {
    return {};
  }
}

export function hasRequiredScope(token: string): boolean {
  const payload = decodeJwtPayload(token);
  const scp = typeof payload.scp === "string" ? payload.scp : "";
  return scp.split(" ").includes(REQUIRED_SCOPE);
}

export function getScpClaim(token: string): string {
  const payload = decodeJwtPayload(token);
  return typeof payload.scp === "string" ? payload.scp : "";
}

export function isTokenExpired(token: string, bufferSeconds = 60): boolean {
  const payload = decodeJwtPayload(token);
  const exp = payload.exp;
  if (typeof exp !== "number") return true;
  return Date.now() / 1000 >= exp - bufferSeconds;
}

export function resolveAuthState(info: IntegrationInformation | null): AuthState {
  if (!info) return { kind: "error", message: "Failed to load MS365 integration info." };

  if (info.status === "unavailable") return { kind: "unavailable" };

  if (info.status === "loggedOut") {
    return {
      kind: "logged_out",
      signIn: info.signIn ?? (() => {}),
    };
  }

  const accessToken = info.token?.accessToken;
  if (!accessToken) {
    return {
      kind: "logged_out",
      signIn: info.signIn ?? (() => {}),
    };
  }

  if (!hasRequiredScope(accessToken)) {
    return { kind: "missing_scope", scopes: getScpClaim(accessToken) };
  }

  return { kind: "ready", accessToken };
}
