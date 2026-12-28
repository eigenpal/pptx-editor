// The servers of the consumer checks. Ported from docx-editor/scripts/consumer-server.mjs at
// eigenpal/docx-editor@01cffaf2.
import { once } from 'node:events';
import { createServer } from 'node:net';

/** A free loopback port that the system chooses, so parallel checks cannot collide. */
export async function availablePort() {
  const socket = createServer();
  socket.listen(0, '127.0.0.1');
  await once(socket, 'listening');
  const { port } = socket.address();
  socket.close();
  await once(socket, 'close');
  return port;
}

/**
 * Stop a server that was started with `detached: true`, and wait for its exit, so that nothing
 * still reads a build that the caller replaces or removes. The negative pid signals the whole
 * process group: the server and anything it started.
 */
export async function stopServer(server) {
  if (server.exitCode !== null || server.signalCode !== null) return;
  const exited = once(server, 'exit');
  const signal = (name) => {
    try {
      process.kill(-server.pid, name);
    } catch {
      // The group has already exited.
    }
  };
  signal('SIGTERM');
  const timeout = setTimeout(() => signal('SIGKILL'), 10_000);
  try {
    await exited;
  } finally {
    clearTimeout(timeout);
  }
}
