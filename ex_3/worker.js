/**
 * Cloudflare Worker: sichere Brücke zwischen dem Spanisch-Lerntrainer und GitHub.
 * Lege die Werte GITHUB_TOKEN und APP_PASSWORD als Worker-Secrets an.
 * Lege OWNER, REPO, FILE_PATH, BRANCH und ALLOWED_ORIGIN als Variablen an.
 */
const corsHeaders = origin => ({
  'Access-Control-Allow-Origin': origin,
  'Access-Control-Allow-Methods': 'GET, PUT, OPTIONS',
  'Access-Control-Allow-Headers': 'Authorization, Content-Type',
  'Access-Control-Max-Age': '86400',
  'Vary': 'Origin'
});

export default {
  async fetch(request, env) {
    const origin = request.headers.get('Origin') || '';
    const allowed = env.ALLOWED_ORIGIN || '*';
    const corsOrigin = allowed === '*' || origin === allowed ? (allowed === '*' ? '*' : allowed) : 'null';
    const headers = corsHeaders(corsOrigin);
    const url = new URL(request.url);
    if (request.method === 'OPTIONS') return new Response(null, { status: 204, headers });
    if (url.pathname !== '/workbook') return new Response('Not found', { status: 404, headers });

    const auth = request.headers.get('Authorization') || '';
    const supplied = auth.startsWith('Bearer ') ? auth.slice(7) : '';
    if (!env.APP_PASSWORD || supplied !== env.APP_PASSWORD) {
      return Response.json({ error: 'Nicht autorisiert. Bitte Synchronisations-Passwort prüfen.' }, { status: 401, headers });
    }
    if (!env.GITHUB_TOKEN || !env.OWNER || !env.REPO || !env.FILE_PATH || !env.BRANCH) {
      return Response.json({ error: 'Die Worker-Konfiguration ist noch unvollständig.' }, { status: 500, headers });
    }

    const apiUrl = `https://api.github.com/repos/${encodeURIComponent(env.OWNER)}/${encodeURIComponent(env.REPO)}/contents/${env.FILE_PATH.split('/').map(encodeURIComponent).join('/')}?ref=${encodeURIComponent(env.BRANCH)}`;
    const githubHeaders = {
      'Authorization': `Bearer ${env.GITHUB_TOKEN}`,
      'Accept': 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28',
      'User-Agent': 'Spanisch-Lerntrainer'
    };

    if (request.method === 'GET') {
      const response = await fetch(apiUrl, { headers: githubHeaders });
      const data = await response.json();
      if (!response.ok) return Response.json({ error: data.message || 'GitHub-Datei konnte nicht geladen werden.' }, { status: response.status, headers });
      return Response.json({ name: env.FILE_PATH.split('/').pop(), content: (data.content || '').replace(/\n/g, ''), sha: data.sha }, { headers });
    }

    if (request.method === 'PUT') {
      let body;
      try { body = await request.json(); } catch { return Response.json({ error: 'Ungültige Speicherdaten.' }, { status: 400, headers }); }
      if (!body.content || !body.sha) return Response.json({ error: 'Dateiinhalt oder Versionskennung fehlt.' }, { status: 400, headers });
      const response = await fetch(apiUrl.split('?')[0], {
        method: 'PUT',
        headers: { ...githubHeaders, 'Content-Type': 'application/json' },
        body: JSON.stringify({ message: 'Lernstand über Spanisch-Lerntrainer aktualisiert', content: body.content, sha: body.sha, branch: env.BRANCH })
      });
      const data = await response.json();
      if (!response.ok) {
        const status = response.status === 409 || response.status === 422 ? 409 : response.status;
        return Response.json({ error: status === 409 ? 'Die Datei wurde zwischenzeitlich geändert. Bitte lade die aktuelle Version erneut.' : (data.message || 'Speichern bei GitHub fehlgeschlagen.') }, { status, headers });
      }
      return Response.json({ ok: true, sha: data.content.sha, commit: data.commit?.sha }, { headers });
    }
    return new Response('Method not allowed', { status: 405, headers });
  }
};
