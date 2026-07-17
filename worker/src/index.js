/**
 * 公共工事 採用単価 検索API (Cloudflare Worker + KV)
 *
 * データは KV キー "projects" に、プロジェクト（工事）単位の配列として
 * 1本のJSONで保持する。件数が少数〜中規模（数百件の資料程度）である前提で
 * シンプルな read-modify-write 方式にしている。
 *
 * 「採用単価の年月」は、資料に明記がないため以下のルールで算出する:
 *   契約日（無ければ入札日）の offsetMonths ヶ月前 = 採用単価の年月
 *   デフォルト offsetMonths = 2 （契約日の前々月）
 *   priceMonthManual = true の場合は priceMonth を算出せずそのまま採用する。
 *   契約日・入札日とも不明な場合は priceMonth は null（表示は「不明」）。
 */

const CORS_HEADERS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET,POST,PUT,DELETE,OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type, X-Admin-Token',
};

function json(data, status = 200) {
  return new Response(JSON.stringify(data), {
    status,
    headers: { 'Content-Type': 'application/json; charset=utf-8', ...CORS_HEADERS },
  });
}

function toReiwaLabel(yearMonth) {
  if (!yearMonth) return '不明';
  const [y, m] = yearMonth.split('-').map(Number);
  const reiwaYear = y - 2018; // 2019 = 令和1年
  if (reiwaYear <= 0) return `${y}.${m}月単価`;
  return `R${reiwaYear}.${m}月単価`;
}

function subtractMonths(dateStr, months) {
  const [y, m] = dateStr.split('-').map(Number);
  const d = new Date(Date.UTC(y, m - 1, 1));
  d.setUTCMonth(d.getUTCMonth() - months);
  const yy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  return `${yy}-${mm}`;
}

function computePriceMonth(project) {
  if (project.priceMonthManual) return project.priceMonth || null;
  const base = project.contractDate || project.bidDate;
  if (!base) return null;
  return subtractMonths(base, project.offsetMonths ?? 2);
}

async function loadProjects(env) {
  const raw = await env.TANKA_KV.get('projects');
  return raw ? JSON.parse(raw) : [];
}

async function saveProjects(env, projects) {
  await env.TANKA_KV.put('projects', JSON.stringify(projects));
}

function requireAdmin(request, env) {
  if (!env.ADMIN_TOKEN) return false;
  const token = request.headers.get('X-Admin-Token');
  return token === env.ADMIN_TOKEN;
}

function projectSummary(p) {
  const priceMonth = computePriceMonth(p);
  return {
    id: p.id,
    projectName: p.projectName,
    orderer: p.orderer || null,
    contractDate: p.contractDate || null,
    bidDate: p.bidDate || null,
    offsetMonths: p.offsetMonths ?? 2,
    priceMonthManual: !!p.priceMonthManual,
    priceMonth,
    priceMonthLabel: toReiwaLabel(priceMonth),
    itemCount: (p.items || []).length,
    sourceFile: p.sourceFile || null,
    registeredAt: p.registeredAt || null,
  };
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const { pathname } = url;

    if (request.method === 'OPTIONS') {
      return new Response(null, { headers: CORS_HEADERS });
    }

    try {
      if (pathname === '/api/health') {
        return json({ ok: true });
      }

      // 単価検索: 名称・規格・カテゴリを対象に部分一致検索
      if (pathname === '/api/search' && request.method === 'GET') {
        const q = (url.searchParams.get('q') || '').trim().toLowerCase();
        const projects = await loadProjects(env);
        const results = [];
        for (const p of projects) {
          const priceMonth = computePriceMonth(p);
          const priceMonthLabel = toReiwaLabel(priceMonth);
          for (const item of p.items || []) {
            const hay = `${item.name || ''} ${item.spec || ''} ${item.category || ''}`.toLowerCase();
            if (!q || hay.includes(q)) {
              results.push({
                ...item,
                projectId: p.id,
                projectName: p.projectName,
                orderer: p.orderer || null,
                contractDate: p.contractDate || null,
                bidDate: p.bidDate || null,
                priceMonth,
                priceMonthLabel,
                sourceFile: p.sourceFile || null,
              });
            }
          }
        }
        results.sort((a, b) => (b.priceMonth || '').localeCompare(a.priceMonth || ''));
        return json({ count: results.length, results });
      }

      // プロジェクト一覧
      if (pathname === '/api/projects' && request.method === 'GET') {
        const projects = await loadProjects(env);
        const summary = projects.map(projectSummary);
        return json({ count: summary.length, projects: summary });
      }

      // プロジェクト詳細
      if (pathname.match(/^\/api\/projects\/[^/]+$/) && request.method === 'GET') {
        const id = pathname.split('/').pop();
        const projects = await loadProjects(env);
        const p = projects.find((x) => x.id === id);
        if (!p) return json({ error: 'not found' }, 404);
        const priceMonth = computePriceMonth(p);
        return json({ ...p, priceMonth, priceMonthLabel: toReiwaLabel(priceMonth) });
      }

      // プロジェクト新規登録（管理者トークン必須）
      if (pathname === '/api/projects' && request.method === 'POST') {
        if (!requireAdmin(request, env)) return json({ error: 'unauthorized' }, 401);
        const body = await request.json();
        if (!body.projectName || !Array.isArray(body.items)) {
          return json({ error: 'projectName と items[] は必須です' }, 400);
        }
        const projects = await loadProjects(env);
        const project = {
          id: crypto.randomUUID(),
          projectName: body.projectName,
          orderer: body.orderer || null,
          contractDate: body.contractDate || null,
          bidDate: body.bidDate || null,
          priceMonth: body.priceMonth || null,
          priceMonthManual: !!body.priceMonthManual,
          offsetMonths: body.offsetMonths ?? 2,
          sourceFile: body.sourceFile || null,
          registeredAt: new Date().toISOString().slice(0, 10),
          items: body.items,
        };
        projects.push(project);
        await saveProjects(env, projects);
        return json({ ok: true, id: project.id }, 201);
      }

      // プロジェクト更新（契約日が後日判明した場合の修正など）
      if (pathname.match(/^\/api\/projects\/[^/]+$/) && request.method === 'PUT') {
        if (!requireAdmin(request, env)) return json({ error: 'unauthorized' }, 401);
        const id = pathname.split('/').pop();
        const body = await request.json();
        const projects = await loadProjects(env);
        const idx = projects.findIndex((x) => x.id === id);
        if (idx === -1) return json({ error: 'not found' }, 404);
        projects[idx] = { ...projects[idx], ...body, id };
        await saveProjects(env, projects);
        return json({ ok: true });
      }

      // プロジェクト削除
      if (pathname.match(/^\/api\/projects\/[^/]+$/) && request.method === 'DELETE') {
        if (!requireAdmin(request, env)) return json({ error: 'unauthorized' }, 401);
        const id = pathname.split('/').pop();
        const projects = await loadProjects(env);
        const next = projects.filter((x) => x.id !== id);
        await saveProjects(env, next);
        return json({ ok: true });
      }

      return json({ error: 'not found' }, 404);
    } catch (e) {
      return json({ error: e.message }, 500);
    }
  },
};
