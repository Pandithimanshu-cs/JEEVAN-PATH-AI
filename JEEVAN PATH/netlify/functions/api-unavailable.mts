import type { Config, Context } from "@netlify/functions";

export default async (req: Request, _context: Context): Promise<Response> => {
  const url = new URL(req.url);

  if (url.pathname === "/api/auth/me") {
    return new Response(
      JSON.stringify({
        user: null,
        firebaseAuthConfigured: false,
        databaseConnected: false,
      }),
      {
        status: 200,
        headers: {
          "content-type": "application/json; charset=utf-8",
          "x-content-type-options": "nosniff",
          "cache-control": "no-store",
        },
      }
    );
  }

  return new Response(
    JSON.stringify({
      error:
        "This endpoint requires a hosted database backend (the local SQLite file cannot persist on serverless Netlify Functions). Live frontend navigation, Hospital Discovery demo mode, and the Gemini Care Guide AI assistant are active.",
    }),
    {
      status: 503,
      headers: {
        "content-type": "application/json; charset=utf-8",
        "x-content-type-options": "nosniff",
        "cache-control": "no-store",
      },
    }
  );
};

export const config: Config = {
  path: ["/api/*"],
  excludedPath: ["/api/assistant/health", "/api/assistant/chat"],
};
