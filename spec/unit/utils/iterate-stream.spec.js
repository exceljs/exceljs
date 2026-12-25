const {PassThrough} = require('stream');

const iterateStream = verquire('utils/iterate-stream');

describe('iterateStream', () => {
  it('yields chunks that are still buffered when "end" is emitted early', async () => {
    // unzipper's Parse stream emits "end" on "finish", before its entries have been read
    const stream = new PassThrough({objectMode: true});
    const finished = new Promise(resolve => {
      stream.on('finish', () => {
        stream.emit('end');
        resolve();
      });
    });
    ['a', 'b', 'c'].forEach(chunk => stream.write(chunk));

    const chunks = [];
    for await (const chunk of iterateStream(stream)) {
      chunks.push(chunk);
      if (chunk === 'a') {
        ['d', 'e'].forEach(late => stream.write(late));
        stream.end();
        await finished;
      }
    }
    expect(chunks).to.deep.equal(['a', 'b', 'c', 'd', 'e']);
  });
});
