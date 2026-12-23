// Cria um link de pagamento da InfinitePay com o valor do presente escolhido.
// O preço vem de api/_gifts.json (gerado a partir da lista do index.html),
// nunca do navegador, para que ninguém altere o valor.
const gifts = require('./_gifts.json');

// InfiniteTag dos noivos ($joao-vitor-stopa), sem o "$". Pode ser trocada pela variável de
// ambiente INFINITEPAY_HANDLE na Vercel.
const HANDLE = process.env.INFINITEPAY_HANDLE || 'joao-vitor-stopa';

// Chave da API do checkout (começa com inchk_). Fica só na Vercel, na variável
// INFINITEPAY_API_KEY, nunca no código. Com ela, o link já sai com os juros
// de até 3x por conta dos noivos; acima de 3x o convidado paga os juros.
// Sem ela, a regra vale pelo que estiver configurado no app da InfinitePay.
const API_KEY = process.env.INFINITEPAY_API_KEY || '';
const PARCELAS_SEM_JUROS = 3;
const PRECO_MINIMO = 119.9;

function findUrl(o) {
  if (!o || typeof o !== 'object') return null;
  for (const k of ['url', 'link', 'checkout_url', 'payment_url']) {
    if (typeof o[k] === 'string' && o[k].startsWith('https://')) return o[k];
  }
  for (const v of Object.values(o)) {
    if (typeof v === 'string' && /^https:\/\/[^\s]*infinitepay/.test(v)) return v;
    const f = typeof v === 'object' ? findUrl(v) : null;
    if (f) return f;
  }
  return null;
}

module.exports = async (req, res) => {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ error: 'Use POST' });
  }
  if (!HANDLE) return res.status(503).json({ error: 'Pagamentos ainda não configurados' });

  let body = req.body;
  if (typeof body === 'string') { try { body = JSON.parse(body); } catch { body = {}; } }
  const gift = gifts[body && body.gift];
  if (!gift || gift.price < PRECO_MINIMO) return res.status(400).json({ error: 'Presente não encontrado' });

  const host = req.headers['x-forwarded-host'] || req.headers.host;
  const site = process.env.SITE_URL || `https://${host}`;
  const payload = {
    handle: HANDLE.replace(/^\$/, ''),
    items: [{ description: `Presente de casamento: ${gift.name}`, price: Math.round(gift.price * 100), quantity: 1 }],
    order_nsu: `presente-${body.gift}-${Date.now()}`,
    redirect_url: `${site}/?presente=obrigado#presentes`,
  };
  const headers = { 'Content-Type': 'application/json' };
  if (API_KEY) {
    headers['X-Api-Key'] = API_KEY;
    payload.options = { assured_installments: PARCELAS_SEM_JUROS };
  }

  try {
    const r = await fetch('https://api.checkout.infinitepay.io/links', {
      method: 'POST',
      headers,
      body: JSON.stringify(payload),
    });
    const data = await r.json().catch(() => ({}));
    const url = findUrl(data);
    if (!r.ok || !url) {
      console.error('InfinitePay', r.status, JSON.stringify(data));
      return res.status(502).json({ error: 'Não foi possível criar o pagamento' });
    }
    return res.status(200).json({ url });
  } catch (e) {
    console.error('InfinitePay', e);
    return res.status(502).json({ error: 'Não foi possível criar o pagamento' });
  }
};
