// Reads title, author and dates from docProps/core.xml, shared by all three file types.
export async function readCoreProps(zip) {
  const file = zip.file('docProps/core.xml');
  if (!file) return {};
  const xml = new DOMParser().parseFromString(await file.async('string'), 'application/xml');
  const get = (name) => xml.getElementsByTagNameNS('*', name)[0]?.textContent?.trim() || '';
  return {
    title: get('title'),
    subject: get('subject'),
    author: get('creator'),
    lastModifiedBy: get('lastModifiedBy'),
    created: get('created'),
    modified: get('modified'),
  };
}

export function formatDate(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? iso : d.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
}

export function formatBytes(n) {
  if (!Number.isFinite(n)) return '';
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / 1024 / 1024).toFixed(1)} MB`;
}
