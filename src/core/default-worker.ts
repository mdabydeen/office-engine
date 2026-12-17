// The engine's worker, bundled into the page (`?worker&inline`: no extra file to host).
//
// `client.ts` imports this module by value, through `#default-worker` in package.json: the `browser` condition picks
// this file, any other environment (unit tests, Node) picks `no-default-worker.ts`. Being a value the client reads, the
// worker stays in every bundle that opens a document: a production build cannot shake it out, whatever barrel or
// `sideEffects` list stands in between. Do not register it with a side-effect import instead: a production build drops
// such an import whenever it skips the module that holds it (a barrel not listed in `sideEffects`), and the engine then
// runs on the main thread, in builds only.
import DocWorker from './worker/worker?worker&inline'

export const defaultWorker: (() => Worker) | undefined = () => new DocWorker({ name: 'office-engine' })
