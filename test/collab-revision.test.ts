/**
 * The revision of the operations a client speaks (`OPS_REV`): a room's copies all speak one, the highest that joined.
 * A client of a lower one is refused, and those connected when a newer one joins are told to load the editor again.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { CollabHub, type HubConnection } from '../src/collab/hub'
import { OPS_REV, type Batch, type ClientMsg, type HubMsg, type Snapshot } from '../src/collab/protocol'
import { MemoryBlobStore, RoomStore } from '../src/collab/store'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { baseOf, prepareOf } from './collab-fuzz-lib'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const NEWER = 'This shared document needs a newer version of the editor'
const MOVED = 'This shared document is now edited with a newer version of the editor: load the page again to go on'

/** a client as the hub sees one: what it was sent, and its connection */
async function client(hub: CollabHub, hello: Partial<Extract<ClientMsg, { t: 'hello' }>> & { name: string }): Promise<{ got: HubMsg[]; conn: HubConnection }> {
  const got: HubMsg[] = []
  const conn = hub.connect((m) => got.push(m))
  const { name, ...rest } = hello
  conn.receive({ t: 'hello', room: 'r', user: { name }, ...rest })
  for (let i = 0; i < 100 && !got.length; i++) await sleep(2)
  return { got, conn }
}
const kinds = (got: HubMsg[]) => got.map((m) => (m.t === 'error' ? m.message : m.t))

describe('the revision of a room', () => {
  test('clients that say none work together as before', async () => {
    const hub = new CollabHub()
    const a = await client(hub, { name: 'a' })
    const b = await client(hub, { name: 'b' })
    a.conn.receive({ t: 'ops', id: 'x1', base: 0, ops: [{ n: 1 }] })
    await sleep(5)
    expect(kinds(a.got)).toEqual(['welcome', 'join', 'batch'])
    expect(kinds(b.got)).toEqual(['welcome', 'batch'])
    expect(hub.rooms.get('r')!.rev).toBe(0)
    expect(hub.rooms.get('r')!.log[0].rev).toBeUndefined()
  })

  test('a newer client joins: the room is its revision, and the copies of an older one are told to load the editor again', async () => {
    const hub = new CollabHub()
    const old = await client(hub, { name: 'old' })
    const same = await client(hub, { name: 'same', rev: 1 })
    expect(kinds(old.got)).toEqual(['welcome', 'join', MOVED])
    const r = hub.rooms.get('r')!
    expect([r.rev, [...r.peers.values()].map((p) => p.info.name)]).toEqual([1, ['same']])
    // what the old one sends now is not of the room, and it cannot join again as it is
    old.conn.receive({ t: 'ops', id: 'x1', base: 0, ops: [{ n: 1 }] })
    old.conn.receive({ t: 'hello', room: 'r', user: { name: 'old' } })
    await sleep(5)
    expect(kinds(old.got).slice(3)).toEqual(['Not joined', NEWER])
    expect(r.seq).toBe(0)
    // (the newer one saw it leave, and is alone in a room of its revision)
    expect(kinds(same.got)).toEqual(['welcome', 'leave'])
    const peer = await client(hub, { name: 'peer', rev: 1 })
    same.conn.receive({ t: 'ops', id: 'y1', base: 0, ops: [{ n: 1 }] })
    await sleep(5)
    expect(kinds(peer.got)).toEqual(['welcome', 'batch'])
    expect(r.log[0].rev).toBe(1)
    // closing the connection that was taken out changes nothing
    old.conn.close()
    expect(r.peers.size).toBe(2)
  })

  test('a room keeps the revision of what it holds: after a restart, from its log or from its snapshot', async () => {
    const batch = (seq: number, rev?: number): Batch => ({ seq, site: 1, base: seq - 1, id: `b${seq}`, ops: [{ n: seq }], ...(rev ? { rev } : {}) })
    const fromLog = new CollabHub({ loadLog: () => [batch(1), batch(2, 1)] })
    expect(kinds((await client(fromLog, { name: 'old' })).got)).toEqual([NEWER])
    expect(fromLog.rooms.get('r')!.peers.size).toBe(0)
    expect(kinds((await client(fromLog, { name: 'new', rev: 1 })).got)).toEqual(['welcome'])
    // (the batches of revision 1 are in the snapshot, and no longer in the log)
    const snapshot: Snapshot = { seq: 2, ctx: [], rev: 1 }
    const fromSnap = new CollabHub({ loadLog: () => ({ log: [batch(3)], snapshot }) })
    expect(kinds((await client(fromSnap, { name: 'old', base: 2 })).got)).toEqual([NEWER])
    expect(kinds((await client(fromSnap, { name: 'new', base: 2, rev: 1 })).got)).toEqual(['welcome'])
    // a reconnecting client is held to it too
    expect(kinds((await client(fromSnap, { name: 'back', have: 3 })).got)).toEqual([NEWER])
  })

  test('the fingerprints of the copies that were taken out are not held against the newer one', async () => {
    const hub = new CollabHub()
    const a = await client(hub, { name: 'a' })
    const b = await client(hub, { name: 'b' })
    for (const x of [a, b]) x.conn.receive({ t: 'digest', seq: 0, d: 'of-the-old-revision' })
    const c = await client(hub, { name: 'c', rev: 1 })
    // (the same document, as its revision fingerprints it)
    c.conn.receive({ t: 'digest', seq: 0, d: 'of-the-new-revision' })
    await sleep(5)
    expect(kinds(c.got)).toEqual(['welcome', 'leave', 'leave'])
  })

  test('a revision the hub does not know is refused, and takes nobody out', async () => {
    const hub = new CollabHub()
    const a = await client(hub, { name: 'a', rev: OPS_REV })
    const far = await client(hub, { name: 'far', rev: OPS_REV + 1 })
    expect(kinds(far.got)).toEqual(['The server of this shared document runs an older version than this editor'])
    expect(kinds(a.got)).toEqual(['welcome'])
    expect([hub.rooms.get('r')!.rev, hub.rooms.get('r')!.peers.size]).toEqual([OPS_REV, 1])
    // (a hub that only relays, told to: the room moves)
    const relay = new CollabHub({ maxRev: OPS_REV + 1 })
    const old = await client(relay, { name: 'old', rev: OPS_REV })
    expect(kinds((await client(relay, { name: 'far', rev: OPS_REV + 1 })).got)).toEqual(['welcome', 'leave'])
    expect(kinds(old.got).at(-1)).toBe(MOVED)
  })

  test('a malformed revision is no hello', async () => {
    const hub = new CollabHub()
    const got: HubMsg[] = []
    hub.connect((m) => got.push(m)).receive({ t: 'hello', room: 'r', user: { name: 'x' }, rev: -1 } as never)
    expect(kinds(got)).toEqual(['Malformed message'])
  })

  test('this editor says its revision; `compact` and the store keep it with the snapshot', async () => {
    const hub = new CollabHub()
    const file = await baseOf('xlsx')
    const c = await DocumentClient.open(file, { worker: false })
    await prepareOf('xlsx', c)
    const collab = startCollab(c, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'Ann' } })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(5)
    await c.call('xlsx.set', 0, [{ r: 1, c: 0, input: 'cherry' }])
    for (let i = 0; i < 300 && (collab.pending || !hub.rooms.get('r')?.log.length); i++) await sleep(5)
    const r = hub.rooms.get('r')!
    expect([r.rev, r.log[0].rev]).toEqual([OPS_REV, OPS_REV])
    const server = await DocumentClient.open(file, { worker: false })
    await prepareOf('xlsx', server)
    const snap = await compact(server, { batches: r.log })
    expect(snap.rev).toBe(OPS_REV)
    // (and one taken from it, with nothing after: the revision of what it holds)
    const next = await DocumentClient.open(await server.call('save'), { worker: false })
    await prepareOf('xlsx', next)
    expect((await compact(next, { from: snap, batches: [] })).rev).toBe(OPS_REV)
    // a history made by a newer editor than this one is not applied (a server older than its clients takes no snapshot)
    const newer = await DocumentClient.open(file, { worker: false })
    await prepareOf('xlsx', newer)
    await expect(compact(newer, { batches: r.log.map((b) => ({ ...b, rev: OPS_REV + 1 })) })).rejects.toThrow('newer version of the editor')
    newer.destroy()
    const store = new RoomStore(new MemoryBlobStore(), { flushMs: 0 })
    const head = await store.create('r', new Uint8Array([1]), { name: 'a.xlsx', type: 'application/octet-stream' })
    for (const b of r.log) store.append('r', b)
    await store.flush()
    await store.save('r', head, { ...snap, sites: r.nextSite }, new Uint8Array(await (await server.call('save')).arrayBuffer()))
    expect((await store.snapshot('r', snap.seq))!.rev).toBe(OPS_REV)
    expect((await store.batches('r', 0))[0].rev).toBe(OPS_REV)
    // a hub that loads the room from the store refuses a client from before
    const again = new CollabHub({ loadLog: (room) => store.load(room) })
    expect(kinds((await client(again, { name: 'old', base: snap.seq })).got)).toEqual([NEWER])
    for (const x of [c, server, next]) x.destroy()
    collab.close()
  })
})
