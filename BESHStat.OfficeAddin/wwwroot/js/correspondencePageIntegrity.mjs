const prefix = 'competing-risk-fragment-v1/';
const placeholder = '0'.repeat(64);
const maximumDocument = 8 * 1024 * 1024;
const maximumTablePayload = 699052;
const encoder = new TextEncoder();
const hex = Array.from({ length: 256 }, (_, byte) => byte.toString(16).padStart(2, '0').toUpperCase());

function frame(document) {
    const end = document.indexOf('\n');
    if (document.length > maximumDocument || !document.startsWith(prefix) || end <= prefix.length || end > 4096)
        throw new Error('Invalid correspondence frame');
    const header = JSON.parse(document.slice(prefix.length, end));
    if (header.Profile !== 'ca-retained-v1' && header.Profile !== 'mca-retained-v1') return undefined;
    const payload = document.slice(end + 1);
    if (header.Table !== null && payload.length > maximumTablePayload)
        throw new Error('Invalid correspondence table payload length');
    if (typeof header.Digest !== 'string' || !/^[0-9A-F]{64}$/.test(header.Digest))
        throw new Error('Invalid correspondence digest');
    return { end, payload, digest: header.Digest };
}

async function hash(payload) {
    const digest = new Uint8Array(await globalThis.crypto.subtle.digest('SHA-256', encoder.encode(payload)));
    let result = '';
    for (const byte of digest) result += hex[byte];
    return result;
}

export async function sealCorrespondencePage(document) {
    const page = frame(document);
    if (!page || page.digest !== placeholder) throw new Error('Missing correspondence digest slot');
    const marker = '"Digest":"';
    const header = document.slice(0, page.end);
    const slot = header.indexOf(marker + placeholder);
    if (slot < 0) throw new Error('Missing correspondence digest slot');
    const offset = slot + marker.length;
    const digest = await hash(page.payload);
    return header.slice(0, offset) + digest + document.slice(offset + placeholder.length);
}

export async function verifyCorrespondencePage(document) {
    // Ordinary worksheets retain their managed parser and digest path.
    const page = frame(document);
    return !page || page.digest === await hash(page.payload);
}
