// Pure functions only — no GAS APIs. Unit-tested by test/scoring.test.js via eval.
// A verbatim copy lives in Index.html for live point display; keep both in sync.
function _mins(hhmm) { const p = String(hhmm).split(':'); return (+p[0]) * 60 + (+p[1]); }

function slotStatus(slot, now) {
  const wd = String(slot.weekdays || '').split(',').map(Number);
  if (!wd.includes(now.getDay())) return 'closed';
  const t = now.getHours() * 60 + now.getMinutes();
  if (t < _mins(slot.start) || t > _mins(slot.end)) return 'closed';
  return t < _mins(slot.fullUntil) ? 'full' : 'late';
}

function pointsFor(basePoints, status, isTeam, settings, bonusPct) {
  if (status === 'closed') return 0;
  let p = Number(basePoints) * (status === 'full' ? 1 : Number(settings.lateRatePct) / 100);
  p = p * ((Number(bonusPct) || 100) / 100); // per-slot multiplier, default 100%
  if (isTeam) p = p * Number(settings.teamworkRatePct) / 100;
  return Math.round(p);
}

function _addDays(dstr, n) {
  const d = new Date(dstr + 'T00:00:00');
  d.setDate(d.getDate() + n);
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}

function calcStreak(days, todayStr) {
  const set = new Set(days);
  let cur = set.has(todayStr) ? todayStr : _addDays(todayStr, -1);
  if (!set.has(cur)) return 0;
  let n = 0;
  while (set.has(cur)) { n++; cur = _addDays(cur, -1); }
  return n;
}

function calcBalance(submissions, redemptions, kidId) {
  let b = 0;
  submissions.forEach(s => {
    if (s.status === 'approved' && String(s.kidIds).split(',').includes(kidId))
      b += Number(s.pointsAwardedPerKid) || 0;
  });
  redemptions.forEach(r => {
    if (r.kidId === kidId && (r.status === 'pending' || r.status === 'approved'))
      b -= Number(r.points) || 0;
  });
  return b;
}

function weekPoints(submissions, kidId, mondayStr) {
  const end = _addDays(mondayStr, 7);
  let b = 0;
  submissions.forEach(s => {
    if (s.status === 'approved' && String(s.kidIds).split(',').includes(kidId)
        && s.date >= mondayStr && s.date < end)
      b += Number(s.pointsAwardedPerKid) || 0;
  });
  return b;
}

function badgeFor(streak) {
  const tiers = [30, 14, 7, 3];
  for (let i = 0; i < tiers.length; i++) if (streak >= tiers[i]) return tiers[i];
  return null;
}
