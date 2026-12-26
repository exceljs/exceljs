module.exports = async function* iterateStream(stream) {
  const contents = [];
  stream.on('data', data => contents.push(data));

  let resolveStreamEndedPromise;
  const streamEndedPromise = new Promise(resolve => (resolveStreamEndedPromise = resolve));

  let ended = false;
  stream.on('end', () => {
    ended = true;
    resolveStreamEndedPromise();
  });

  // the "error" event of a destroyed stream may already be over
  let error = stream.errored || false;
  stream.on('error', err => {
    error = err;
    resolveStreamEndedPromise();
  });

  // Some streams (e.g. unzipper's Parse) emit "end" while chunks are still buffered.
  // read() passes those on to the "data" listener above.
  const drain = () => {
    while (stream.read() !== null);
    return contents.length > 0;
  };

  if (error) throw error;
  while (!ended || contents.length > 0 || drain()) {
    if (contents.length === 0) {
      stream.resume();
      // eslint-disable-next-line no-await-in-loop
      await Promise.race([once(stream, 'data'), streamEndedPromise]);
    } else {
      stream.pause();
      const data = contents.shift();
      yield data;
    }
    if (error) throw error;
  }
  if (error) throw error;
  resolveStreamEndedPromise();
};

function once(eventEmitter, type) {
  // TODO: Use require('events').once when node v10 is dropped
  return new Promise(resolve => {
    let fired = false;
    const handler = () => {
      if (!fired) {
        fired = true;
        eventEmitter.removeListener(type, handler);
        resolve();
      }
    };
    eventEmitter.addListener(type, handler);
  });
}
