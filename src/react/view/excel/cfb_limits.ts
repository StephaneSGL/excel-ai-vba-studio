import { spreadsheetLimit } from './spreadsheet_limits';

// Validate the allocation graph before the legacy parser follows CFB chains.
// Cycles/overlapping chains can otherwise loop or repeatedly concatenate data
// even when the input file itself is small. No workbook stream is interpreted.
export function assertCfbBounds(buffer: ArrayBuffer): void {
    const bytes = new Uint8Array(buffer);
    const view = new DataView(buffer);
    const fail = (reason: string): never => spreadsheetLimit(`legacy XLS container: ${reason}`);
    if (bytes.length > 128 * 1024 * 1024) fail('input bytes');
    if (bytes.length < 512 || ![0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((v, i) => bytes[i] === v)) fail('header');
    const major = view.getUint16(26, true), shift = view.getUint16(30, true);
    if (!((major === 3 && shift === 9) || (major === 4 && shift === 12))
        || view.getUint16(32, true) !== 6 || view.getUint32(56, true) !== 4096) fail('sector geometry');
    const sectorSize = 2 ** shift;
    if (bytes.length % sectorSize) fail('partial sector');
    const sectors = bytes.length / sectorSize - 1;
    const checkSector = (id: number): number => {
        if (!Number.isInteger(id) || id < 0 || id >= sectors) fail('sector outside file');
        return id;
    };
    const offset = (id: number) => (checkSector(id) + 1) * sectorSize;
    const fatCount = view.getUint32(44, true);
    const miniCount = view.getUint32(64, true);
    const difatCount = view.getUint32(72, true);
    if (!fatCount || fatCount > sectors || miniCount > sectors || difatCount > sectors || difatCount > 128) fail('allocation counts');
    const fatSectors: number[] = [];
    const reserved = new Set<number>();
    const addFat = (id: number) => {
        if (id === -1) return;
        checkSector(id);
        if (reserved.has(id) || fatSectors.length >= fatCount) fail('duplicate FAT sector');
        reserved.add(id); fatSectors.push(id);
    };
    for (let i = 0; i < 109; i++) addFat(view.getInt32(76 + i * 4, true));
    let difat = view.getInt32(68, true);
    for (let i = 0; i < difatCount; i++) {
        const start = offset(difat);
        if (reserved.has(difat)) fail('cyclic DIFAT');
        reserved.add(difat);
        for (let p = 0; p < sectorSize - 4; p += 4) addFat(view.getInt32(start + p, true));
        difat = view.getInt32(start + sectorSize - 4, true);
    }
    if ((difat !== -2 && difat !== -1) || fatSectors.length !== fatCount
        || fatCount * (sectorSize / 4) < sectors) fail('incomplete FAT');
    const fat = (id: number) => {
        checkSector(id);
        return view.getInt32(offset(fatSectors[Math.floor(id * 4 / sectorSize)]) + id * 4 % sectorSize, true);
    };
    // Every allocated sector has at most one predecessor. This also excludes
    // overlapping tails that the dependency would concatenate more than once.
    const validateGraph = (length: number, next: (id: number) => number, mini = false) => {
        const incoming = new Uint8Array(length), state = new Uint8Array(length);
        for (let i = 0; i < length; i++) {
            const n = next(i);
            if (n < (mini ? -2 : -4) || n >= length) fail('allocation pointer');
            if (n >= 0 && ++incoming[n] > 1) fail('overlapping allocation chains');
        }
        for (let i = 0; i < length; i++) {
            let cursor = i;
            while (cursor >= 0 && state[cursor] === 0) {
                state[cursor] = 1; cursor = next(cursor);
            }
            if (cursor >= 0 && state[cursor] === 1) fail('cyclic allocation chain');
            cursor = i;
            while (cursor >= 0 && state[cursor] === 1) {
                state[cursor] = 2; cursor = next(cursor);
            }
        }
    };
    validateGraph(sectors, fat);
    // The dependency starts scanning at the directory sector. Its inner loop
    // does not stop at a tail visited from an earlier start. Even an acyclic
    // descending chain can therefore concatenate O(n^2) sectors. Compute the
    // exact cost in O(n), without performing those concatenations.
    const directoryStart = checkSector(view.getInt32(48, true));
    const lengths = new Uint32Array(sectors);
    for (let i = 0; i < sectors; i++) {
        if (lengths[i]) continue;
        const pending: number[] = [];
        let cursor = i;
        while (cursor >= 0 && !lengths[cursor]) { pending.push(cursor); cursor = fat(cursor); }
        let length = cursor < 0 ? 0 : lengths[cursor];
        while (pending.length) lengths[pending.pop()!] = ++length;
    }
    const scanned = new Uint8Array(sectors);
    let concatenatedBytes = 0;
    for (let i = 0; i < sectors; i++) {
        const start = (i + directoryStart) % sectors;
        if (scanned[start]) continue;
        concatenatedBytes += lengths[start] * sectorSize;
        if (concatenatedBytes > 128 * 1024 * 1024) fail('sector concatenation work');
        for (let id = start; id >= 0 && !scanned[id]; id = fat(id)) scanned[id] = 1;
    }
    const owned = new Set(reserved);
    const chain = (head: number, minimum = 0): number[] => {
        const result: number[] = [];
        for (let id = head; id >= 0; id = fat(id)) {
            checkSector(id);
            if (owned.has(id)) fail('shared stream sectors');
            owned.add(id); result.push(id);
        }
        if (result.length < minimum) fail('truncated stream');
        return result;
    };
    const directory = chain(view.getInt32(48, true), 1);
    const entryCount = directory.length * sectorSize / 128;
    if (entryCount > 16_384) fail('too many directory entries');
    const entryOffset = (i: number) => offset(directory[Math.floor(i * 128 / sectorSize)]) + i * 128 % sectorSize;
    const entries: Array<{ type: number; head: number; size: number; links: number[] }> = [];
    let hasWorkbook = false;
    for (let i = 0; i < entryCount; i++) {
        const p = entryOffset(i), type = view.getUint8(p + 66), nameLength = view.getUint16(p + 64, true);
        const links = [68, 72, 76].map(delta => view.getInt32(p + delta, true));
        const head = view.getInt32(p + 116, true), size = view.getUint32(p + 120, true);
        if (![0, 1, 2, 5].includes(type) || (i === 0 ? type !== 5 : type === 5)) fail('directory entry type');
        if (type && (nameLength < 2 || nameLength > 64 || nameLength % 2)) fail('directory name');
        if (view.getUint32(p + 124, true) !== 0 || size > bytes.length || ((type === 0 || type === 1) && size !== 0)) fail('stream size');
        if (!type) {
            if (links.some(id => id !== -1 && id !== 0)) fail('unused directory links');
        } else {
            if (links.some(id => id !== -1 && (id <= 0 || id >= entryCount))) fail('directory pointer');
            let name = '';
            for (let n = 0; n < nameLength - 2; n += 2) name += String.fromCharCode(view.getUint16(p + n, true));
            if (type === 2 && /^(?:Workbook|Book)$/i.test(name)) hasWorkbook = true;
        }
        entries.push({ type, head, size, links });
    }
    if (!hasWorkbook) fail('missing Workbook stream');
    // Parent/sibling cycles in the directory can also trap build_full_paths.
    const visiting = new Uint8Array(entryCount), parents = new Uint8Array(entryCount);
    const visit = (id: number, depth: number): void => {
        if (depth > 128 || visiting[id] === 1) fail('cyclic or overdeep directory');
        if (visiting[id] === 2) return;
        visiting[id] = 1;
        for (const child of entries[id].links) if (child !== -1) {
            if (!entries[child].type || ++parents[child] > 1) fail('shared directory entry');
            visit(child, depth + 1);
        }
        visiting[id] = 2;
    };
    for (let i = 0; i < entries.length; i++) if (entries[i].type) visit(i, 0);
    const miniFatSectors = miniCount ? chain(view.getInt32(60, true), miniCount) : [];
    const root = entries[0];
    if (root.size) chain(root.head, Math.ceil(root.size / sectorSize));
    const miniSlots = Math.ceil(root.size / 64);
    if (miniSlots && miniFatSectors.length * sectorSize / 4 < miniSlots) fail('missing mini FAT');
    const miniNext = (id: number) => view.getInt32(offset(miniFatSectors[Math.floor(id * 4 / sectorSize)]) + id * 4 % sectorSize, true);
    validateGraph(miniSlots, miniNext, true);
    const miniOwned = new Set<number>();
    for (const entry of entries.slice(1)) if (entry.type === 2 && entry.size) {
        if (entry.size >= 4096) { chain(entry.head, Math.ceil(entry.size / sectorSize)); continue; }
        let length = 0;
        for (let id = entry.head; id >= 0; id = miniNext(id)) {
            if (id >= miniSlots || miniOwned.has(id)) fail('shared or invalid mini stream');
            miniOwned.add(id); length++;
        }
        if (length < Math.ceil(entry.size / 64)) fail('truncated mini stream');
    }
}
