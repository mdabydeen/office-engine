// `#default-worker` outside a browser bundle (unit tests, Node): no worker, so `DocumentClient` runs the engine
// on the calling thread unless a factory is passed or registered. See `default-worker.ts`.
export const defaultWorker: (() => Worker) | undefined = undefined
