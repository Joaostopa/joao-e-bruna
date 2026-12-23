// Recebe a confirmação de presença do site e grava na planilha dos noivos.
// PLANILHA_URL é o endereço do app da Web do Google (código em planilha/Codigo.gs).
// Também pode vir da variável de ambiente PRESENCA_URL na Vercel.
const PLANILHA_URL = process.env.PRESENCA_URL || '';

const texto = (v, max) => (typeof v === 'string' ? v.replace(/\s+/g, ' ').trim().slice(0, max) : '');

module.exports = async (req, res) => {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ error: 'Método não permitido' });
  }
  if (!PLANILHA_URL) return res.status(503).json({ error: 'As confirmações ainda não abriram' });

  let body = req.body;
  if (typeof body === 'string') {
    try { body = JSON.parse(body); } catch { body = null; }
  }
  body = body || {};
  // Campo invisível no formulário: só robôs preenchem.
  if (body.site) return res.status(200).json({ ok: true });

  const nome = texto(body.nome, 80);
  if (!nome || typeof body.vai !== 'boolean') return res.status(400).json({ error: 'Dados incompletos' });
  const lista = body.vai && Array.isArray(body.acompanhantes) ? body.acompanhantes.slice(0, 10) : [];
  const acompanhantes = lista
    .map((a) => ({ nome: texto(a && a.nome, 80), idade: a && a.idade === 'Criança' ? 'Criança' : 'Adulto' }))
    .filter((a) => a.nome);

  try {
    const r = await fetch(PLANILHA_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ nome, vai: body.vai, acompanhantes, recado: texto(body.recado, 400) }),
    });
    const d = await r.json();
    if (!r.ok || d.ok !== true) throw new Error('Resposta inesperada da planilha');
    return res.status(200).json({ ok: true });
  } catch (e) {
    console.error('Falha ao gravar a confirmação:', e.message);
    return res.status(502).json({ error: 'Não foi possível gravar a confirmação' });
  }
};
