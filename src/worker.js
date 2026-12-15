const SESSION_DURATION = 30 * 24 * 60 * 60 * 1000; // 30 jours

async function sha256(text) {
  const data = new TextEncoder().encode(text);
  const hash = await crypto.subtle.digest('SHA-256', data);
  return Array.from(new Uint8Array(hash)).map(b => b.toString(16).padStart(2, '0')).join('');
}

async function createToken(env) {
  const expires = Date.now() + SESSION_DURATION;
  const payload = expires.toString();
  const signature = await sha256(payload + ':' + env.AUTH_SECRET);
  return payload + '.' + signature;
}

async function verifyToken(token, env) {
  if (!token) return false;
  const parts = token.split('.');
  if (parts.length !== 2) return false;
  const [payload, signature] = parts;
  const expected = await sha256(payload + ':' + env.AUTH_SECRET);
  if (!timingSafeEqual(signature, expected)) return false;
  const expires = parseInt(payload);
  return Date.now() < expires;
}

function timingSafeEqual(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function getAuthCookie(request) {
  const cookie = request.headers.get('Cookie') || '';
  const match = cookie.match(/gromec_auth=([^;]+)/);
  return match ? match[1] : null;
}

const SECURITY_HEADERS = {
  'X-Content-Type-Options': 'nosniff',
  'X-Frame-Options': 'DENY',
  'Referrer-Policy': 'strict-origin-when-cross-origin'
};

function withSecurityHeaders(response) {
  const r = new Response(response.body, response);
  for (const [k, v] of Object.entries(SECURITY_HEADERS)) r.headers.set(k, v);
  return r;
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);

    // Endpoint de login - toujours accessible
    const response = await this.handleRequest(request, url, env);
    return withSecurityHeaders(response);
  },

  async handleRequest(request, url, env) {
    if (url.pathname === '/api/auth' && request.method === 'POST') {
      return handleAuth(request, env);
    }

    if (url.pathname === '/api/logout' && request.method === 'POST') {
      return new Response('OK', {
        headers: { 'Set-Cookie': 'gromec_auth=; Path=/; HttpOnly; Secure; SameSite=Strict; Max-Age=0' }
      });
    }

    if (env.DASHBOARD_PASSWORD_HASH && env.AUTH_SECRET) {
      const token = getAuthCookie(request);
      const valid = await verifyToken(token, env);

      if (!valid) {
        if (url.pathname === '/api/auth-check') {
          return new Response(JSON.stringify({ authenticated: false }), {
            headers: { 'Content-Type': 'application/json' }
          });
        }
        if (url.pathname === '/' || url.pathname === '/index.html' || url.pathname.match(/\.(css|js|ico|png|svg|woff2?)$/)) {
          return env.ASSETS.fetch(request);
        }
        return new Response(JSON.stringify({ error: 'Non authentifie' }), {
          status: 401, headers: { 'Content-Type': 'application/json' }
        });
      }

      if (url.pathname === '/api/auth-check') {
        return new Response(JSON.stringify({ authenticated: true }), {
          headers: { 'Content-Type': 'application/json' }
        });
      }
    }

    if (url.pathname === '/api/fetch-pricelist' && request.method === 'POST') {
      return handleFetchPricelist(request);
    }

    if (url.pathname === '/api/detect-columns' && request.method === 'POST') {
      return handleDetectColumns(request, env);
    }

    if (url.pathname.startsWith('/api/firebase/')) {
      return handleFirebaseProxy(request, url, env);
    }

    return env.ASSETS.fetch(request);
  }
};

async function handleAuth(request, env) {
  const headers = { 'Content-Type': 'application/json' };
  try {
    if (!env.DASHBOARD_PASSWORD_HASH || !env.AUTH_SECRET) {
      return new Response(JSON.stringify({ error: 'Authentification non configuree' }), { status: 500, headers });
    }
    const body = await request.json();
    const { password } = body;
    if (!password) {
      return new Response(JSON.stringify({ error: 'Mot de passe requis' }), { status: 400, headers });
    }
    const hash = await sha256(password);
    if (!timingSafeEqual(hash, env.DASHBOARD_PASSWORD_HASH.toLowerCase())) {
      return new Response(JSON.stringify({ error: 'Mot de passe incorrect' }), { status: 401, headers });
    }
    const token = await createToken(env);
    return new Response(JSON.stringify({ ok: true }), {
      headers: {
        'Content-Type': 'application/json',
        'Set-Cookie': `gromec_auth=${token}; Path=/; HttpOnly; Secure; SameSite=Strict; Max-Age=${30 * 24 * 60 * 60}`
      }
    });
  } catch (e) {
    return new Response(JSON.stringify({ error: e.message }), { status: 500, headers });
  }
}

async function handleDetectColumns(request, env) {
  const headers = {
    'Content-Type': 'application/json'
  };

  try {
    if (!env.CLAUDE_API_KEY) {
      return new Response(JSON.stringify({ error: 'CLAUDE_API_KEY non configuree' }), { status: 500, headers });
    }

    const body = await request.json();
    const { lignes } = body;

    if (!Array.isArray(lignes) || !lignes.length) {
      return new Response(JSON.stringify({ error: 'Aucune ligne fournie' }), { status: 400, headers });
    }

    const echantillon = lignes.slice(0, 20).join('\n');

    const resp = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': env.CLAUDE_API_KEY,
        'anthropic-version': '2023-06-01'
      },
      body: JSON.stringify({
        model: 'claude-haiku-4-5-20251001',
        max_tokens: 300,
        messages: [{
          role: 'user',
          content: `Voici les premieres lignes d'une liste de prix fournisseur (separees par tabulation ou virgule). Identifie les index de colonnes (base 0) pour:
- code: le code article, numero de piece, part number, SKU, catalogue number
- prix: le prix unitaire, prix coutant, list price
- desc: la description du produit

Reponds UNIQUEMENT en JSON strict, rien d'autre:
{"code": INDEX, "prix": INDEX, "desc": INDEX, "entete": INDEX_LIGNE}

ou INDEX est le numero de colonne (base 0), et entete est le numero de la ligne d'en-tete (base 0, -1 si pas d'en-tete).
Si une colonne est introuvable, mets -1.

Donnees:
${echantillon}`
        }]
      })
    });

    if (!resp.ok) {
      const errText = await resp.text();
      return new Response(JSON.stringify({ error: 'Erreur Claude API: ' + resp.status, details: errText }), { status: 502, headers });
    }

    const data = await resp.json();
    const texte = (data.content && data.content[0] && data.content[0].text || '').trim();

    const jsonMatch = texte.match(/\{[^}]+\}/);
    if (!jsonMatch) {
      return new Response(JSON.stringify({ error: 'Reponse Claude invalide', raw: texte }), { status: 500, headers });
    }

    const colonnes = JSON.parse(jsonMatch[0]);
    return new Response(JSON.stringify(colonnes), { headers });
  } catch (e) {
    return new Response(JSON.stringify({ error: e.message }), { status: 500, headers });
  }
}

const FOURNISSEURS_CONNUS = {
  'cb supplies': {
    base: 'https://cbsupplies.ca/sheets/en/',
    format: 'html-links'
  }
};

async function handleFetchPricelist(request) {
  const headers = {
    'Content-Type': 'application/json'
  };

  try {
    const body = await request.json();
    const { fournisseur, categorie } = body;

    if (!fournisseur) {
      return new Response(JSON.stringify({ error: 'Fournisseur requis' }), { status: 400, headers });
    }

    const fournLower = fournisseur.toLowerCase().trim();
    let config = null;
    for (const [key, val] of Object.entries(FOURNISSEURS_CONNUS)) {
      if (fournLower.includes(key)) { config = val; break; }
    }

    if (!config) {
      return new Response(JSON.stringify({
        error: 'Fournisseur non configure pour la recuperation en ligne',
        fournisseur,
        connus: Object.keys(FOURNISSEURS_CONNUS)
      }), { status: 404, headers });
    }

    if (config.format === 'html-links') {
      const indexResp = await fetch(config.base, {
        headers: { 'User-Agent': 'GromecPriceBot/1.0' }
      });
      if (!indexResp.ok) {
        return new Response(JSON.stringify({ error: 'Impossible de joindre ' + config.base, status: indexResp.status }), { status: 502, headers });
      }

      const html = await indexResp.text();
      const linkRegex = /href=["']([^"']+\.(?:csv|txt|xlsx?|pdf))["']/gi;
      const fichiers = [];
      let m;
      while ((m = linkRegex.exec(html)) !== null) {
        const href = m[1];
        const fullUrl = href.startsWith('http') ? href : new URL(href, config.base).href;
        const nom = decodeURIComponent(href.split('/').pop());
        fichiers.push({ nom, url: fullUrl });
      }

      if (categorie) {
        const catNorm = categorie.toUpperCase().replace(/[\s\-]/g, '');
        const filtres = fichiers.filter(f => {
          const nomNorm = f.nom.toUpperCase().replace(/[\s\-]/g, '');
          return nomNorm.includes(catNorm);
        });
        if (filtres.length > 0) {
          const fichier = filtres[0];
          const dataResp = await fetch(fichier.url, {
            headers: { 'User-Agent': 'GromecPriceBot/1.0' }
          });
          if (dataResp.ok) {
            const contentType = dataResp.headers.get('content-type') || '';
            if (contentType.includes('text') || fichier.nom.endsWith('.csv') || fichier.nom.endsWith('.txt')) {
              const texte = await dataResp.text();
              return new Response(JSON.stringify({ fichier: fichier.nom, contenu: texte, type: 'text' }), { headers });
            } else {
              return new Response(JSON.stringify({ fichier: fichier.nom, url: fichier.url, type: 'binary', message: 'Fichier binaire — telechargement direct requis' }), { headers });
            }
          }
        }
      }

      return new Response(JSON.stringify({ fichiers, base: config.base }), { headers });
    }

    return new Response(JSON.stringify({ error: 'Format non supporte' }), { status: 500, headers });
  } catch (e) {
    return new Response(JSON.stringify({ error: e.message }), { status: 500, headers });
  }
}

async function handleFirebaseProxy(request, url, env) {
  const headers = { 'Content-Type': 'application/json' };
  const firebaseUrl = env.FIREBASE_URL || 'https://gromec-outlook-vba-default-rtdb.firebaseio.com';
  if (!env.FIREBASE_SECRET) {
    return new Response(JSON.stringify({ error: 'Firebase non configure' }), { status: 500, headers });
  }
  const fbPath = url.pathname.replace('/api/firebase/', '').replace(/^\//, '');
  if (!fbPath.startsWith('gromec_vba/')) {
    return new Response(JSON.stringify({ error: 'Chemin interdit' }), { status: 403, headers });
  }
  const target = new URL(fbPath, firebaseUrl.replace(/\/?$/, '/'));
  url.searchParams.forEach((v, k) => target.searchParams.set(k, v));
  target.searchParams.set('auth', env.FIREBASE_SECRET);
  const opts = { method: request.method, headers: {} };
  if (['POST', 'PUT', 'PATCH'].includes(request.method)) {
    opts.body = await request.text();
    opts.headers['Content-Type'] = 'application/json';
  }
  const resp = await fetch(target.toString(), opts);
  return new Response(resp.body, { status: resp.status, headers: { 'Content-Type': resp.headers.get('Content-Type') || 'application/json' } });
}
