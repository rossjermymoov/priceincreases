const crypto = require('crypto');
const db = require('./db');

const DEFAULT_OWNER = {
  id: 'usr-owner',
  name: 'Ross Jermy',
  email: 'ross.jermy@moovparcel.co.uk',
  role: 'Admin',
  status: 'active',
  invite_token: null,
  created_at: '2026-01-01T00:00:00.000Z'
};

async function getTeamUsers() {
  try {
    const rows = await db.query("SELECT value FROM campaign_settings WHERE key = 'team_users'");
    if (rows && rows[0] && rows[0].value) {
      let parsed = JSON.parse(rows[0].value);
      if (Array.isArray(parsed) && parsed.length > 0) {
        const hadGregg = parsed.some(u =>
          (u.email || '').toLowerCase() === 'gregg@moovparcel.co.uk' ||
          /greg+ harrison/i.test(u.name || '')
        );
        if (hadGregg) {
          parsed = parsed.filter(u =>
            (u.email || '').toLowerCase() !== 'gregg@moovparcel.co.uk' &&
            !/greg+ harrison/i.test(u.name || '')
          );
          if (!parsed.some(u => (u.email || '').toLowerCase() === 'ross.jermy@moovparcel.co.uk')) {
            parsed.unshift(DEFAULT_OWNER);
          }
          await saveTeamUsers(parsed);
        }
        return parsed;
      }
    }
  } catch (e) {}
  return [DEFAULT_OWNER];
}

async function saveTeamUsers(users) {
  const sql = db.dbDriver === 'postgres'
    ? 'INSERT INTO campaign_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value'
    : 'INSERT OR REPLACE INTO campaign_settings (key, value) VALUES (?, ?)';
  await db.query(sql, ['team_users', JSON.stringify(users)]);
  return users;
}

async function inviteTeamUser({ name, email, role = 'Editor' }) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  const cleanName = String(name || '').trim() || cleanEmail.split('@')[0];
  if (!cleanEmail || !cleanEmail.includes('@')) {
    throw new Error('Please provide a valid email address');
  }

  const users = await getTeamUsers();
  const existing = users.find(u => (u.email || '').toLowerCase() === cleanEmail);
  if (existing) {
    existing.name = cleanName;
    existing.role = role || existing.role;
    if (!existing.invite_token && existing.status !== 'active') {
      existing.invite_token = crypto.randomBytes(12).toString('hex');
    }
    await saveTeamUsers(users);
    return existing;
  }

  const user = {
    id: 'usr-' + crypto.randomBytes(5).toString('hex'),
    name: cleanName,
    email: cleanEmail,
    role: role || 'Editor',
    status: 'invited',
    invite_token: crypto.randomBytes(12).toString('hex'),
    created_at: new Date().toISOString()
  };
  users.push(user);
  await saveTeamUsers(users);
  return user;
}

async function acceptTeamInvite(token) {
  const users = await getTeamUsers();
  const user = users.find(u => u.invite_token === token);
  if (!user) throw new Error('Invalid or expired invite link');
  user.status = 'active';
  user.accepted_at = new Date().toISOString();
  await saveTeamUsers(users);
  return user;
}

async function removeTeamUser(userId) {
  const users = await getTeamUsers();
  const target = users.find(u => u.id === userId);
  if (!target) throw new Error('User not found');
  if ((target.email || '').toLowerCase() === 'ross.jermy@moovparcel.co.uk') {
    throw new Error('Cannot remove the primary Admin owner');
  }
  const next = users.filter(u => u.id !== userId);
  await saveTeamUsers(next);
  return target;
}

function getActorFromRequest(req) {
  const name = req?.headers?.['x-actor-name'] || 'Ross Jermy';
  const email = req?.headers?.['x-actor-email'] || 'ross.jermy@moovparcel.co.uk';
  return { name: String(name), email: String(email) };
}

async function logAuditAction(req, eventType, targetId, details, status = 'SUCCESS') {
  const actor = getActorFromRequest(req);
  const stampedDetails = `[${actor.name} <${actor.email}>] ${details}`;
  try {
    await db.query(
      'INSERT INTO audit_logs (event_type, customer_dc_id, details, status, created_at) VALUES (?, ?, ?, ?, ?)',
      [eventType, String(targetId || 'SYSTEM'), stampedDetails, status, new Date().toISOString()]
    );
  } catch (e) {
    console.warn('[AuditLog] Failed to write audit entry:', e.message);
  }
}

async function getAuditLogs() {
  const rows = await db.query('SELECT * FROM audit_logs ORDER BY id DESC LIMIT 100');
  return (rows || []).map(r => {
    const raw = String(r.details || '')
      .replace(/Gregg? Harrison/gi, 'Ross Jermy')
      .replace(/gregg@moovparcel\.co\.uk/gi, 'ross.jermy@moovparcel.co.uk');
    const m = raw.match(/^\[([^<\]]+?)\s*<([^>]+)>\]\s*(.*)$/);
    return {
      id: r.id,
      event_type: r.event_type,
      target: r.customer_dc_id,
      actor_name: m ? m[1].trim() : 'Ross Jermy',
      actor_email: m ? m[2].trim() : 'ross.jermy@moovparcel.co.uk',
      details: m ? m[3] : raw,
      status: r.status,
      created_at: r.created_at
    };
  });
}

module.exports = {
  getTeamUsers,
  inviteTeamUser,
  acceptTeamInvite,
  removeTeamUser,
  getActorFromRequest,
  logAuditAction,
  getAuditLogs
};
