const now = () => new Date().toISOString();
const sha = async s => [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)))].map(b => b.toString(16).padStart(2, '0')).join('');
const q = (env, sql, ...a) => env.DB.prepare(sql).bind(...a);
const all = async (env, sql, ...a) => (await q(env, sql, ...a).all()).results;
const marks = a => a.map(() => '?').join(',');
const audit = (env, u, action, target, before, after) => q(env, 'INSERT INTO audit_log(actor,action,target,before,after,at) VALUES(?,?,?,?,?,?)', u.id, action, target, before, after, now());
const str = (v, max) => typeof v === 'string' && v.length > 0 && v.length <= max;
const valid = e => e && /^[0-9a-f-]{36}$/i.test(e.event_id) && str(e.session_id, 64) && str(e.barcode, 64) && str(e.employee_name, 80) && (e.note == null || (typeof e.note === 'string' && e.note.length <= 500)) && !isNaN(Date.parse(e.scanned_at)) && !isNaN(Date.parse(e.client_created_at));

async function enqueue(env, ids) {
  for (let i = 0; i < ids.length; i += 50) {
    const part = ids.slice(i, i + 50);
    try {
      await env.QUEUE.sendBatch(part.map(id => ({ body: id })));
      await q(env, `UPDATE events SET enqueued_at=? WHERE event_id IN (${marks(part)})`, now(), ...part).run();
    } catch (err) { console.error('enqueue', err.message); } // cron sẽ gửi lại
  }
}

async function api(req, env) {
  const url = new URL(req.url), path = url.pathname, m = req.method;
  const token = (req.headers.get('Authorization') || '').replace(/^Bearer /, '');
  const u = token && await q(env, 'SELECT id,name,role FROM users WHERE token_hash=? AND active=1', await sha(token)).first();
  if (!u) return [401, { error: 'Chưa xác thực' }];
  let body = {};
  if (m === 'POST' || m === 'PATCH') {
    const text = await req.text();
    if (text.length > 100000) return [413, { error: 'Dữ liệu quá lớn' }];
    try { body = JSON.parse(text || '{}') || {}; } catch { return [400, { error: 'JSON không hợp lệ' }]; }
  }
  const mgr = u.role === 'manager';

  if (m === 'GET' && path === '/v1/me') return [200, u];
  if (m === 'GET' && path === '/v1/sessions') return [200, await all(env, 'SELECT * FROM sessions ORDER BY created_at DESC LIMIT 50')];

  if (m === 'POST' && path === '/v1/events') {
    if (!Array.isArray(body.events) || body.events.length > 50) return [400, { error: 'Cần 1-50 sự kiện' }];
    const results = [], queue = [];
    for (const e of body.events) {
      if (!valid(e)) { results.push({ event_id: e?.event_id, status: 'rejected', error: 'Dữ liệu sai' }); continue; }
      const s = await q(env, 'SELECT status FROM sessions WHERE id=?', e.session_id).first();
      if (!s) { results.push({ event_id: e.event_id, status: 'rejected', error: 'Phiên không tồn tại' }); continue; }
      const status = s.status === 'open' ? 'accepted' : 'held';
      const r = await q(env, 'INSERT OR IGNORE INTO events(event_id,session_id,barcode,employee_name,user_id,note,scanned_at,client_created_at,received_at,status) VALUES(?,?,?,?,?,?,?,?,?,?)',
        e.event_id, e.session_id, e.barcode, e.employee_name, u.id, e.note || '', e.scanned_at, e.client_created_at, now(), status).run();
      const row = await q(env, 'SELECT status,user_id FROM events WHERE event_id=?', e.event_id).first();
      if (row.user_id !== u.id) { results.push({ event_id: e.event_id, status: 'rejected', error: 'Trùng ID' }); continue; }
      results.push({ event_id: e.event_id, status: row.status });
      if (r.meta.changes && status === 'accepted') queue.push(e.event_id);
    }
    await enqueue(env, queue);
    return [200, { results }];
  }

  if (m === 'GET' && path === '/v1/events') {
    const sid = url.searchParams.get('session_id') || '';
    const limit = Math.min(Math.max(parseInt(url.searchParams.get('limit')) || 10, 1), 200);
    return [200, await all(env, "SELECT * FROM events WHERE (?1='' OR session_id=?1) AND (?2=1 OR user_id=?3) ORDER BY scanned_at DESC LIMIT ?4", sid, mgr ? 1 : 0, u.id, limit)];
  }

  let p = path.match(/^\/v1\/events\/([\w-]+)\/note$/);
  if (m === 'PATCH' && p) {
    if (typeof body.note !== 'string' || body.note.length > 500) return [400, { error: 'Ghi chú sai' }];
    const old = await q(env, 'SELECT note,user_id,status FROM events WHERE event_id=?', p[1]).first();
    if (!old) return [404, { error: 'Không tìm thấy' }];
    if (!mgr && old.user_id !== u.id) return [403, { error: 'Không có quyền' }];
    if (old.note === body.note) return [200, { status: old.status }];
    const status = old.status === 'held' ? 'held' : 'accepted';
    await env.DB.batch([
      q(env, 'UPDATE events SET note=?,status=?,rev=rev+1,enqueued_at=NULL WHERE event_id=?', body.note, status, p[1]),
      audit(env, u, 'note', p[1], old.note, body.note)]);
    if (status === 'accepted') await enqueue(env, [p[1]]);
    return [200, { status }];
  }

  if (!mgr) return [403, { error: 'Chỉ quản trị viên' }];

  if (m === 'POST' && path === '/v1/users') {
    if (!str(body.name, 80) || !['staff', 'manager'].includes(body.role)) return [400, { error: 'Cần name, role' }];
    const id = crypto.randomUUID(), newToken = crypto.randomUUID() + crypto.randomUUID();
    await env.DB.batch([q(env, 'INSERT INTO users(id,token_hash,name,role) VALUES(?,?,?,?)', id, await sha(newToken), body.name, body.role), audit(env, u, 'user_create', id, null, body.role)]);
    return [201, { id, token: newToken }];
  }
  if (m === 'POST' && path === '/v1/sessions') {
    if (!str(body.name, 120)) return [400, { error: 'Cần tên phiên' }];
    const id = crypto.randomUUID();
    await env.DB.batch([q(env, 'INSERT INTO sessions(id,name,created_at) VALUES(?,?,?)', id, body.name, now()), audit(env, u, 'session_create', id, null, body.name)]);
    return [201, { id }];
  }
  p = path.match(/^\/v1\/sessions\/([\w-]+)\/(open|close)$/);
  if (m === 'POST' && p) {
    const status = p[2] === 'open' ? 'open' : 'closed';
    const old = await q(env, 'SELECT status FROM sessions WHERE id=?', p[1]).first();
    if (!old) return [404, { error: 'Không tìm thấy' }];
    await env.DB.batch([q(env, 'UPDATE sessions SET status=?,closed_at=? WHERE id=?', status, status === 'closed' ? now() : null, p[1]), audit(env, u, 'session_' + p[2], p[1], old.status, status)]);
    return [200, { status }];
  }
  if (m === 'GET' && path === '/v1/status') return [200, {
    counts: await all(env, 'SELECT status,COUNT(*) n FROM events GROUP BY status'),
    last_synced: (await q(env, 'SELECT MAX(synced_at) t FROM events').first()).t,
    errors: await all(env, "SELECT event_id,status,last_error FROM events WHERE status IN('failed','held') OR last_error IS NOT NULL ORDER BY received_at DESC LIMIT 20") }];
  if (m === 'GET' && path === '/v1/report') return [200, await all(env, 'SELECT employee_name,COUNT(*) scans,COUNT(DISTINCT barcode) barcodes FROM events WHERE session_id=? GROUP BY employee_name', url.searchParams.get('session_id') || '')];
  if (m === 'POST' && path === '/v1/retry') { // gửi lại lỗi và duyệt bản ghi của phiên đã đóng
    const ids = (await all(env, "SELECT event_id FROM events WHERE status IN('failed','held') LIMIT 200")).map(r => r.event_id);
    for (let i = 0; i < ids.length; i += 50) {
      const part = ids.slice(i, i + 50);
      await q(env, `UPDATE events SET status='accepted',enqueued_at=NULL,last_error=NULL WHERE event_id IN (${marks(part)})`, ...part).run();
    }
    await audit(env, u, 'retry', null, null, String(ids.length)).run();
    await enqueue(env, ids);
    return [200, { retried: ids.length }];
  }
  if (m === 'GET' && path === '/v1/audit') return [200, await all(env, 'SELECT * FROM audit_log ORDER BY id DESC LIMIT 100')];
  return [404, { error: 'Không tìm thấy' }];
}

export default {
  async fetch(req, env) {
    const h = { 'Access-Control-Allow-Origin': env.ALLOWED_ORIGIN, 'Access-Control-Allow-Headers': 'Authorization,Content-Type', 'Access-Control-Allow-Methods': 'GET,POST,PATCH' };
    if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: h });
    let out;
    try { out = await api(req, env); } catch (err) { console.error(err.stack); out = [500, { error: 'Lỗi máy chủ' }]; }
    return Response.json(out[1], { status: out[0], headers: h });
  },

  async queue(batch, env) {
    const ids = [...new Set(batch.messages.map(x => x.body))];
    if (batch.queue === 'kiemke-dlq') {
      await q(env, `UPDATE events SET status='failed' WHERE status='accepted' AND event_id IN (${marks(ids)})`, ...ids).run();
      return batch.ackAll();
    }
    try {
      const rows = await all(env, `SELECT event_id,session_id,scanned_at,employee_name,barcode,note,received_at,rev FROM events WHERE status='accepted' AND event_id IN (${marks(ids)})`, ...ids);
      if (rows.length) {
        const res = await fetch(env.GAS_URL, { method: 'POST', body: JSON.stringify({ secret: env.GAS_SECRET, events: rows }), signal: AbortSignal.timeout(30000) });
        const data = await res.json();
        if (!res.ok || !data.ok) throw new Error(data.error || 'Apps Script HTTP ' + res.status);
        const done = new Set([...data.written, ...data.existing]);
        if (rows.some(r => !done.has(r.event_id))) throw new Error('Apps Script xác nhận thiếu');
        await env.DB.batch(rows.map(r => q(env, "UPDATE events SET status='synced',synced_at=?,last_error=NULL WHERE event_id=? AND rev=?", now(), r.event_id, r.rev)));
      }
      batch.ackAll();
    } catch (err) {
      await q(env, `UPDATE events SET last_error=? WHERE event_id IN (${marks(ids)})`, String(err.message).slice(0, 300), ...ids).run();
      for (const x of batch.messages) x.retry({ delaySeconds: Math.min(30 * x.attempts, 600) });
    }
  },

  async scheduled(_, env) {
    const old = new Date(Date.now() - 2 * 3600e3).toISOString();
    const rows = await all(env, "SELECT event_id FROM events WHERE status='accepted' AND (enqueued_at IS NULL OR enqueued_at<?) LIMIT 500", old);
    await enqueue(env, rows.map(r => r.event_id));
  }
};
