export const ADMIN_STORAGE_KEY = 'dcode_admin_settings_v1';
export const GH_TOKEN_KEY = 'dcode_gh_publish_token';
export const GH_REPO = 'armzasan/macro-templat.dcode';
export const GH_STATUS_PATH = 'public/module-status.json';
const ADMIN_PASS_HASH = '2aedc710d16be76761c4864f3edf5d9084102d12f5df6ccd77d3aebb4972d96e';

export const CONTROLLED_MODULES = [
  { id: 'pana', no: '01', label: 'ใบปะหน้า (pana)', hasEditor: true },
  { id: 'gin', no: '02', label: 'ใบเรียง GIN', hasEditor: true },
  { id: 'stock', no: '03', label: 'Macro Stock', hasEditor: true },
  { id: 'billing', no: '04', label: 'ใบวางบิล', hasEditor: false },
  { id: 'dt_discount', no: '05', label: 'Macro DT Discount V2.3.1', hasEditor: false },
];

export function resolveModuleAccess(id, remoteStatus = {}, localStatus = {}) {
  const r = remoteStatus?.[id] || {};
  const l = localStatus?.[id] || {};
  return {
    allowEdit: l.allowEdit ?? r.allowEdit ?? true,
    allowDownload: l.allowDownload ?? r.allowDownload ?? true,
    note: l.note ?? r.note ?? '',
  };
}

export function resolveAnnouncement(remoteStatus = {}, localStatus = {}) {
  const r = remoteStatus?._announcement || {};
  const l = localStatus?._announcement || {};
  return {
    enabled: l.enabled ?? r.enabled ?? false,
    title: l.title ?? r.title ?? '',
    message: l.message ?? r.message ?? '',
    updatedAt: l.updatedAt ?? r.updatedAt ?? '',
  };
}

export function resolveMaintenance(remoteStatus = {}, localStatus = {}) {
  const r = remoteStatus?._maintenance || {};
  const l = localStatus?._maintenance || {};
  return {
    enabled: l.enabled ?? r.enabled ?? false,
    title: l.title ?? r.title ?? '',
    message: l.message ?? r.message ?? '',
    eta: l.eta ?? r.eta ?? '',
    updatedAt: l.updatedAt ?? r.updatedAt ?? '',
  };
}

export function resolveExtraModules(remoteStatus = {}, localStatus = {}) {
  const list = Array.isArray(localStatus?._extraModules)
    ? localStatus._extraModules
    : Array.isArray(remoteStatus?._extraModules)
      ? remoteStatus._extraModules
      : [];
  return list.filter((m) => m && m.id && m.title && m.downloadFile);
}

export function uint8ToBase64(bytes) {
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

export async function githubPutFile(token, repoPath, base64Content, message) {
  const apiUrl = `https://api.github.com/repos/${GH_REPO}/contents/${repoPath}`;
  const headers = {
    Authorization: `Bearer ${token}`,
    Accept: 'application/vnd.github+json',
  };
  const curRes = await fetch(apiUrl, { headers });
  let sha;
  if (curRes.ok) {
    sha = (await curRes.json()).sha;
  } else if (curRes.status !== 404) {
    throw new Error(`GitHub API ${curRes.status} (ตรวจสอบ Token หรือสิทธิ์ Contents)`);
  }
  const putRes = await fetch(apiUrl, {
    method: 'PUT',
    headers: { ...headers, 'Content-Type': 'application/json' },
    body: JSON.stringify({
      message,
      content: base64Content,
      branch: 'main',
      ...(sha ? { sha } : {}),
    }),
  });
  if (!putRes.ok) {
    const errBody = await putRes.text();
    throw new Error(`อัปเดตไม่สำเร็จ (${putRes.status}): ${errBody.slice(0, 140)}`);
  }
}

export async function githubDeleteFile(token, repoPath, message) {
  const apiUrl = `https://api.github.com/repos/${GH_REPO}/contents/${repoPath}`;
  const headers = {
    Authorization: `Bearer ${token}`,
    Accept: 'application/vnd.github+json',
  };
  const curRes = await fetch(apiUrl, { headers });
  if (!curRes.ok) return;
  const { sha } = await curRes.json();
  if (!sha) return;
  await fetch(apiUrl, {
    method: 'DELETE',
    headers: { ...headers, 'Content-Type': 'application/json' },
    body: JSON.stringify({ message, sha, branch: 'main' }),
  });
}

export async function verifyAdminPassword(input) {
  if (!globalThis.crypto?.subtle) {
    throw new Error('กรุณาเปิดผ่าน https:// หรือ localhost เพื่อเข้าสู่ระบบหลังบ้าน');
  }
  const data = new TextEncoder().encode(input);
  const digest = await globalThis.crypto.subtle.digest('SHA-256', data);
  const hex = Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
  return hex === ADMIN_PASS_HASH;
}

const EMPTY_ADMIN = {
  defaults: {},
  formulaOverrides: {},
  ginFormulas: {},
  ginProductMaster: [],
  stockProductSequence: null,
  moduleStatus: {},
};

export function loadAdminSettings() {
  try {
    const raw = localStorage.getItem(ADMIN_STORAGE_KEY);
    if (!raw) return { ...EMPTY_ADMIN };
    const parsed = JSON.parse(raw);
    return {
      defaults: parsed.defaults || {},
      formulaOverrides: parsed.formulaOverrides || {},
      ginFormulas: parsed.ginFormulas && typeof parsed.ginFormulas === 'object' ? parsed.ginFormulas : {},
      ginProductMaster: Array.isArray(parsed.ginProductMaster) ? parsed.ginProductMaster : [],
      stockProductSequence: parsed.stockProductSequence || null,
      moduleStatus: parsed.moduleStatus && typeof parsed.moduleStatus === 'object' ? parsed.moduleStatus : {},
    };
  } catch {
    return { ...EMPTY_ADMIN };
  }
}

export function saveAdminSettings(settings) {
  localStorage.setItem(ADMIN_STORAGE_KEY, JSON.stringify(settings));
}
