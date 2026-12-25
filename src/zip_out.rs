//! A small ZIP writer for the XLSX packages elixcee writes, with one thing the
//! `zip` crate cannot do: compress one large entry on several threads.
//!
//! A large worksheet is cut into chunks that are deflated independently and
//! in parallel, each ending on a byte boundary (a sync flush), and joined in
//! order into a single valid Deflate stream, the way `pigz` does it; their
//! CRC-32s are combined. Everything else is written as an ordinary streamed
//! entry. Entries use data descriptors (no seeking back), the layout the
//! `zip` crate's stream writer produced before. Entries and offsets must stay
//! below 4 GiB, as they had to before (no ZIP64).

use std::io::{self, Write};

/// Uncompressed bytes per independently compressed worksheet chunk. Small
/// enough to keep memory flat (a few chunks per thread are in flight), large
/// enough that restarting the Deflate dictionary costs under 1% of the size.
pub(crate) const SHEET_CHUNK_BYTES: usize = 256 * 1024;
/// Most helper threads for one entry. Four keep up with XML generation at
/// level 3; more would only hold more chunks in memory.
const MAX_DEFLATE_THREADS: usize = 4;

/// Helper threads to compress a large entry with: the cores beside the
/// one producing the bytes, at least one, at most `MAX_DEFLATE_THREADS`.
pub(crate) fn deflate_threads() -> usize {
    std::thread::available_parallelism()
        .map_or(1, |n| n.get().saturating_sub(1))
        .clamp(1, MAX_DEFLATE_THREADS)
}

const LOCAL_HEADER: u32 = 0x0403_4b50;
const DATA_DESCRIPTOR: u32 = 0x0807_4b50;
const CENTRAL_HEADER: u32 = 0x0201_4b50;
const END_OF_CENTRAL_DIR: u32 = 0x0605_4b50;
/// Bit 3: sizes and CRC follow in a data descriptor. Bit 11: UTF-8 name.
const FLAG_DESCRIPTOR: u16 = 1 << 3;
const FLAG_UTF8: u16 = 1 << 11;
/// MS-DOS date for 1980-01-01 (the `zip` crate's default), time 00:00.
const DOS_DATE: u16 = (1 << 5) | 1;
const DOS_TIME: u16 = 0;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Method {
    #[cfg_attr(not(test), allow(dead_code))]
    Stored,
    Deflated(u32),
}

impl Method {
    fn code(self) -> u16 {
        match self {
            Method::Stored => 0,
            Method::Deflated(_) => 8,
        }
    }
}

struct Entry {
    name: Vec<u8>,
    /// MS-DOS modification time and date.
    time: u16,
    date: u16,
    method: u16,
    flags: u16,
    crc: u32,
    compressed: u64,
    uncompressed: u64,
    offset: u64,
}

/// Counts what goes to the underlying writer, so entries know their offsets.
struct Counting<W> {
    inner: W,
    written: u64,
}

impl<W: Write> Write for Counting<W> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let n = self.inner.write(bytes)?;
        self.written += n as u64;
        Ok(n)
    }
    fn flush(&mut self) -> io::Result<()> {
        self.inner.flush()
    }
}

/// The entry being streamed by `Write`.
struct Open {
    entry: Entry,
    hasher: crc32fast::Hasher,
    deflate: Option<flate2::Compress>,
    scratch: Vec<u8>,
}

pub(crate) struct ZipOut<W: Write> {
    out: Counting<W>,
    entries: Vec<Entry>,
    open: Option<Open>,
}

fn too_large() -> io::Error {
    io::Error::other("ZIP entry or archive is 4 GiB or larger")
}

fn u32_of(value: u64) -> io::Result<u32> {
    u32::try_from(value).map_err(|_| too_large())
}

impl<W: Write> ZipOut<W> {
    pub(crate) fn new(inner: W) -> Self {
        ZipOut {
            out: Counting { inner, written: 0 },
            entries: Vec::new(),
            open: None,
        }
    }

    fn local_header(&mut self, entry: &Entry, crc: u32, sizes: (u64, u64)) -> io::Result<()> {
        let mut header = Vec::with_capacity(30 + entry.name.len());
        header.extend_from_slice(&LOCAL_HEADER.to_le_bytes());
        header.extend_from_slice(&20u16.to_le_bytes());
        header.extend_from_slice(&entry.flags.to_le_bytes());
        header.extend_from_slice(&entry.method.to_le_bytes());
        header.extend_from_slice(&entry.time.to_le_bytes());
        header.extend_from_slice(&entry.date.to_le_bytes());
        header.extend_from_slice(&crc.to_le_bytes());
        header.extend_from_slice(&u32_of(sizes.0)?.to_le_bytes());
        header.extend_from_slice(&u32_of(sizes.1)?.to_le_bytes());
        header.extend_from_slice(&(entry.name.len() as u16).to_le_bytes());
        header.extend_from_slice(&0u16.to_le_bytes());
        header.extend_from_slice(&entry.name);
        self.out.write_all(&header)
    }

    fn new_entry(&mut self, name: &[u8], method: u16, descriptor: bool) -> io::Result<Entry> {
        if name.len() > u16::MAX as usize {
            return Err(io::Error::other("ZIP entry name is too long"));
        }
        let mut flags = if descriptor { FLAG_DESCRIPTOR } else { 0 };
        if !name.is_ascii() && std::str::from_utf8(name).is_ok() {
            flags |= FLAG_UTF8;
        }
        Ok(Entry {
            name: name.to_vec(),
            time: DOS_TIME,
            date: DOS_DATE,
            method,
            flags,
            crc: 0,
            compressed: 0,
            uncompressed: 0,
            offset: self.out.written,
        })
    }

    /// Start a streamed entry; its bytes are then written with `Write`.
    pub(crate) fn start_file(&mut self, name: &str, method: Method) -> io::Result<()> {
        self.finish_file()?;
        let entry = self.new_entry(name.as_bytes(), method.code(), true)?;
        self.local_header(&entry, 0, (0, 0))?;
        let deflate = match method {
            Method::Stored => None,
            Method::Deflated(level) => Some(flate2::Compress::new(
                flate2::Compression::new(level.min(9)),
                false,
            )),
        };
        self.open = Some(Open {
            entry,
            hasher: crc32fast::Hasher::new(),
            deflate,
            scratch: Vec::new(),
        });
        Ok(())
    }

    fn feed(&mut self, bytes: &[u8], finish: bool) -> io::Result<()> {
        let Some(open) = self.open.as_mut() else {
            return Err(io::Error::other("no ZIP entry is open"));
        };
        open.hasher.update(bytes);
        open.entry.uncompressed += bytes.len() as u64;
        let Some(deflate) = open.deflate.as_mut() else {
            open.entry.compressed += bytes.len() as u64;
            return self.out.write_all(bytes);
        };
        let flush = if finish {
            flate2::FlushCompress::Finish
        } else {
            flate2::FlushCompress::None
        };
        let mut input = bytes;
        loop {
            open.scratch.clear();
            open.scratch.reserve(64 * 1024);
            let before_in = deflate.total_in();
            let status = deflate
                .compress_vec(input, &mut open.scratch, flush)
                .map_err(io::Error::other)?;
            input = &input[(deflate.total_in() - before_in) as usize..];
            open.entry.compressed += open.scratch.len() as u64;
            self.out.write_all(&open.scratch)?;
            let done = if finish {
                status == flate2::Status::StreamEnd
            } else {
                input.is_empty()
            };
            if done {
                return Ok(());
            }
        }
    }

    fn finish_file(&mut self) -> io::Result<()> {
        if self.open.is_none() {
            return Ok(());
        }
        self.feed(&[], true)?;
        let open = self.open.take().expect("checked above");
        let mut entry = open.entry;
        entry.crc = open.hasher.finalize();
        self.descriptor(&entry)?;
        self.entries.push(entry);
        Ok(())
    }

    fn descriptor(&mut self, entry: &Entry) -> io::Result<()> {
        let mut bytes = Vec::with_capacity(16);
        bytes.extend_from_slice(&DATA_DESCRIPTOR.to_le_bytes());
        bytes.extend_from_slice(&entry.crc.to_le_bytes());
        bytes.extend_from_slice(&u32_of(entry.compressed)?.to_le_bytes());
        bytes.extend_from_slice(&u32_of(entry.uncompressed)?.to_le_bytes());
        self.out.write_all(&bytes)
    }

    /// Copy an entry of another archive without recompressing it. `file`
    /// must come from `ZipArchive::by_name_raw`/`by_index_raw`, so that
    /// reading it yields the stored (compressed) bytes.
    pub(crate) fn raw_copy_file<R: io::Read>(
        &mut self,
        mut file: zip::read::ZipFile<'_, R>,
    ) -> io::Result<()> {
        self.finish_file()?;
        if file.encrypted() {
            return Err(io::Error::other("cannot copy an encrypted ZIP entry"));
        }
        // Any method: the bytes are copied, never decoded.
        #[allow(deprecated)]
        let method = file.compression().to_u16();
        let name = file.name_raw().to_vec();
        let mut entry = self.new_entry(&name, method, false)?;
        if let Some(modified) = file.last_modified() {
            entry.time = modified.timepart();
            entry.date = modified.datepart();
        }
        entry.crc = file.crc32();
        entry.compressed = file.compressed_size();
        entry.uncompressed = file.size();
        self.local_header(&entry, entry.crc, (entry.compressed, entry.uncompressed))?;
        let copied = io::copy(&mut file, &mut self.out)?;
        if copied != entry.compressed {
            return Err(io::Error::other(format!(
                "ZIP entry {} is shorter than its header says",
                String::from_utf8_lossy(&name)
            )));
        }
        self.entries.push(entry);
        Ok(())
    }

    /// Start entry `name`, deflated at `level` by `threads` helper threads
    /// in `chunk_bytes` pieces. The archive moves into the returned entry
    /// and comes back from [`ParallelEntry::finish`].
    pub(crate) fn start_parallel(
        mut self,
        name: &str,
        level: u32,
        threads: usize,
        chunk_bytes: usize,
    ) -> io::Result<ParallelEntry<W>>
    where
        W: Send + 'static,
    {
        self.finish_file()?;
        let entry = self.new_entry(name.as_bytes(), 8, true)?;
        self.local_header(&entry, 0, (0, 0))?;
        ParallelEntry::spawn(self, entry, level, threads.max(1), chunk_bytes.max(1))
    }

    /// Write entry `name`, its bytes made by `produce`, through
    /// [`start_parallel`](Self::start_parallel).
    #[cfg(test)]
    pub(crate) fn write_parallel<F>(
        self,
        name: &str,
        level: u32,
        threads: usize,
        produce: F,
    ) -> io::Result<Self>
    where
        W: Send + 'static,
        F: FnOnce(&mut dyn Write) -> io::Result<()>,
    {
        let mut entry = self.start_parallel(name, level, threads, SHEET_CHUNK_BYTES)?;
        match produce(&mut entry) {
            Ok(()) => entry.finish(),
            Err(error) => {
                drop(entry);
                Err(error)
            }
        }
    }

    /// Write the central directory and return the underlying writer.
    pub(crate) fn finish(mut self) -> io::Result<W> {
        self.finish_file()?;
        let start = self.out.written;
        let entries = std::mem::take(&mut self.entries);
        if entries.len() > u16::MAX as usize {
            return Err(io::Error::other("too many ZIP entries"));
        }
        for entry in &entries {
            let mut header = Vec::with_capacity(46 + entry.name.len());
            header.extend_from_slice(&CENTRAL_HEADER.to_le_bytes());
            header.extend_from_slice(&20u16.to_le_bytes()); // made by
            header.extend_from_slice(&20u16.to_le_bytes()); // needed
            header.extend_from_slice(&entry.flags.to_le_bytes());
            header.extend_from_slice(&entry.method.to_le_bytes());
            header.extend_from_slice(&entry.time.to_le_bytes());
            header.extend_from_slice(&entry.date.to_le_bytes());
            header.extend_from_slice(&entry.crc.to_le_bytes());
            header.extend_from_slice(&u32_of(entry.compressed)?.to_le_bytes());
            header.extend_from_slice(&u32_of(entry.uncompressed)?.to_le_bytes());
            header.extend_from_slice(&(entry.name.len() as u16).to_le_bytes());
            header.extend_from_slice(&0u16.to_le_bytes()); // extra
            header.extend_from_slice(&0u16.to_le_bytes()); // comment
            header.extend_from_slice(&0u16.to_le_bytes()); // disk
            header.extend_from_slice(&0u16.to_le_bytes()); // internal attrs
            header.extend_from_slice(&0u32.to_le_bytes()); // external attrs
            header.extend_from_slice(&u32_of(entry.offset)?.to_le_bytes());
            header.extend_from_slice(&entry.name);
            self.out.write_all(&header)?;
        }
        let size = self.out.written - start;
        let mut end = Vec::with_capacity(22);
        end.extend_from_slice(&END_OF_CENTRAL_DIR.to_le_bytes());
        end.extend_from_slice(&0u16.to_le_bytes());
        end.extend_from_slice(&0u16.to_le_bytes());
        end.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        end.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        end.extend_from_slice(&u32_of(size)?.to_le_bytes());
        end.extend_from_slice(&u32_of(start)?.to_le_bytes());
        end.extend_from_slice(&0u16.to_le_bytes());
        self.out.write_all(&end)?;
        Ok(self.out.inner)
    }
}

impl<W: Write> Write for ZipOut<W> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        self.feed(bytes, false)?;
        Ok(bytes.len())
    }
    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

/// One compressed chunk: its bytes, the CRC-32 and length of its input.
struct Compressed {
    data: Vec<u8>,
    crc: u32,
    len: u64,
}

/// A chunk starting with this makes its worker panic.
#[cfg(test)]
const PANIC_MARKER: &[u8] = b"\0elixcee-test-panic";

fn compress_chunk(input: &[u8], level: u32, last: bool) -> io::Result<Compressed> {
    #[cfg(test)]
    assert!(!input.starts_with(PANIC_MARKER), "test panic");
    let mut deflate = flate2::Compress::new(flate2::Compression::new(level.min(9)), false);
    let mut data = Vec::with_capacity(input.len() / 4 + 1024);
    // A sync flush ends a non-final chunk on a byte boundary with its
    // blocks closed, so the next chunk's stream can simply follow it.
    let flush = if last {
        flate2::FlushCompress::Finish
    } else {
        flate2::FlushCompress::Sync
    };
    loop {
        let consumed = deflate.total_in() as usize;
        let status = deflate
            .compress_vec(&input[consumed..], &mut data, flush)
            .map_err(io::Error::other)?;
        let done = deflate.total_in() as usize == input.len()
            && if last {
                status == flate2::Status::StreamEnd
            } else {
                // Sync flush is complete once output stops filling up.
                data.len() < data.capacity()
            };
        if done {
            break;
        }
        data.reserve(data.capacity().max(64 * 1024));
    }
    let mut hasher = crc32fast::Hasher::new();
    hasher.update(input);
    Ok(Compressed {
        data,
        crc: hasher.finalize(),
        len: input.len() as u64,
    })
}

type Job = (usize, Vec<u8>, bool);
type Done = (usize, Vec<u8>, io::Result<Compressed>);
/// CRC-32, compressed and uncompressed size, and the number of chunks.
type Totals = (u32, u64, u64, usize);
type WriterThread<W> = std::thread::JoinHandle<io::Result<(ZipOut<W>, Totals)>>;

/// A ZIP entry being compressed in parallel. Bytes written to it are cut
/// into chunks; worker threads deflate the chunks and a writer thread, which
/// holds the archive meanwhile, appends them in order. At most a few chunks
/// per thread are in flight, so memory stays bounded.
pub(crate) struct ParallelEntry<W: Write + Send + 'static> {
    buf: Vec<u8>,
    chunk_bytes: usize,
    next_index: usize,
    in_flight: usize,
    max_in_flight: usize,
    jobs: Option<std::sync::mpsc::SyncSender<Job>>,
    /// Input buffers handed back once their chunk is written.
    returned: std::sync::Mutex<std::sync::mpsc::Receiver<Vec<u8>>>,
    workers: Vec<std::thread::JoinHandle<()>>,
    writer: Option<WriterThread<W>>,
    entry: Option<Entry>,
}

impl<W: Write + Send + 'static> ParallelEntry<W> {
    fn spawn(
        zip: ZipOut<W>,
        entry: Entry,
        level: u32,
        threads: usize,
        chunk_bytes: usize,
    ) -> io::Result<Self> {
        use std::sync::{Arc, Mutex, mpsc};
        let (job_tx, job_rx) = mpsc::sync_channel::<Job>(threads);
        let job_rx = Arc::new(Mutex::new(job_rx));
        let (done_tx, done_rx) = mpsc::channel::<Done>();
        let (returned_tx, returned_rx) = mpsc::channel::<Vec<u8>>();
        let mut workers = Vec::with_capacity(threads);
        for _ in 0..threads {
            let (job_rx, done_tx) = (Arc::clone(&job_rx), done_tx.clone());
            let worker = std::thread::Builder::new()
                .name("elixcee-deflate".into())
                .spawn(move || {
                    loop {
                        let job = job_rx.lock().ok().and_then(|rx| rx.recv().ok());
                        let Some((index, chunk, last)) = job else {
                            return;
                        };
                        // A panic must reach the writer as an error: a worker that
                        // just died would leave its chunk missing, which hangs
                        // the producer or, for the last chunk, goes unnoticed.
                        let result =
                            std::panic::catch_unwind(|| compress_chunk(&chunk, level, last))
                                .unwrap_or_else(|_| {
                                    Err(io::Error::other("a compression thread panicked"))
                                });
                        if done_tx.send((index, chunk, result)).is_err() {
                            return;
                        }
                    }
                });
            match worker {
                Ok(worker) => workers.push(worker),
                // Fewer workers still work; none at all is an error.
                Err(error) if workers.is_empty() => return Err(error),
                Err(_) => break,
            }
        }
        drop(done_tx);
        let writer = std::thread::Builder::new()
            .name("elixcee-zip-write".into())
            .spawn(move || write_in_order(zip, done_rx, returned_tx))?;
        let max_in_flight = workers.len() * 3;
        Ok(ParallelEntry {
            buf: Vec::new(),
            chunk_bytes,
            next_index: 0,
            in_flight: 0,
            max_in_flight,
            jobs: Some(job_tx),
            returned: Mutex::new(returned_rx),
            workers,
            writer: Some(writer),
            entry: Some(entry),
        })
    }

    /// Hand over a whole chunk without copying it; `chunk` comes back as an
    /// empty buffer to fill next.
    // Only the stream writer, which wasm builds leave out, hands over chunks.
    #[cfg_attr(target_family = "wasm", allow(dead_code))]
    pub(crate) fn submit(&mut self, chunk: &mut Vec<u8>) -> io::Result<()> {
        if !self.buf.is_empty() {
            self.send(false)?;
        }
        std::mem::swap(&mut self.buf, chunk);
        let sent = self.send(false);
        std::mem::swap(&mut self.buf, chunk);
        sent
    }

    fn send(&mut self, last: bool) -> io::Result<()> {
        let returned = self
            .returned
            .get_mut()
            .map_err(|_| io::Error::other("compression state poisoned"))?;
        let mut next = None;
        while next.is_none() && self.in_flight >= self.max_in_flight {
            // Wait for the oldest chunk to be written.
            match returned.recv() {
                Ok(buf) => {
                    self.in_flight -= 1;
                    next = Some(buf);
                }
                Err(_) => return Err(io::Error::other("compression threads stopped")),
            }
        }
        while let Ok(buf) = returned.try_recv() {
            self.in_flight -= 1;
            next.get_or_insert(buf);
        }
        let mut next = next.unwrap_or_else(|| Vec::with_capacity(self.chunk_bytes + 64 * 1024));
        next.clear();
        let chunk = std::mem::replace(&mut self.buf, next);
        let jobs = self
            .jobs
            .as_ref()
            .ok_or_else(|| io::Error::other("entry is closed"))?;
        jobs.send((self.next_index, chunk, last))
            .map_err(|_| io::Error::other("compression threads stopped"))?;
        self.next_index += 1;
        self.in_flight += 1;
        Ok(())
    }

    /// Stop the threads and return the writer thread's result.
    fn stop(&mut self) -> io::Result<(ZipOut<W>, Totals)> {
        self.jobs = None;
        for worker in self.workers.drain(..) {
            let _ = worker.join();
        }
        match self.writer.take() {
            Some(writer) => writer
                .join()
                .unwrap_or_else(|_| Err(io::Error::other("ZIP writer thread panicked"))),
            None => Err(io::Error::other("entry is closed")),
        }
    }

    /// End the entry and return the archive.
    pub(crate) fn finish(mut self) -> io::Result<ZipOut<W>> {
        // The last chunk (possibly empty) ends the Deflate stream.
        let sent = self.send(true);
        let (mut zip, (crc, compressed, uncompressed, chunks)) = self.stop()?;
        sent?;
        if chunks != self.next_index {
            return Err(io::Error::other("a compressed chunk went missing"));
        }
        let mut entry = self
            .entry
            .take()
            .ok_or_else(|| io::Error::other("entry is closed"))?;
        entry.crc = crc;
        entry.compressed = compressed;
        entry.uncompressed = uncompressed;
        zip.descriptor(&entry)?;
        zip.entries.push(entry);
        Ok(zip)
    }
}

impl<W: Write + Send + 'static> Write for ParallelEntry<W> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        self.buf.extend_from_slice(bytes);
        if self.buf.len() >= self.chunk_bytes {
            self.send(false)?;
        }
        Ok(bytes.len())
    }
    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

impl<W: Write + Send + 'static> Drop for ParallelEntry<W> {
    fn drop(&mut self) {
        if self.writer.is_some() {
            let _ = self.stop();
        }
    }
}

/// The writer thread: append compressed chunks in order, combining CRCs.
fn write_in_order<W: Write>(
    mut zip: ZipOut<W>,
    done: std::sync::mpsc::Receiver<Done>,
    returned: std::sync::mpsc::Sender<Vec<u8>>,
) -> io::Result<(ZipOut<W>, Totals)> {
    let mut pending = std::collections::BTreeMap::new();
    let mut next = 0usize;
    let mut crc: Option<crc32fast::Hasher> = None;
    let (mut compressed, mut uncompressed) = (0u64, 0u64);
    for (index, input, result) in done {
        pending.insert(index, (input, result?));
        while let Some((input, chunk)) = pending.remove(&next) {
            zip.out.write_all(&chunk.data)?;
            let part = crc32fast::Hasher::new_with_initial_len(chunk.crc, chunk.len);
            match crc.as_mut() {
                Some(hasher) => hasher.combine(&part),
                None => crc = Some(part),
            }
            compressed += chunk.data.len() as u64;
            uncompressed += chunk.len;
            next += 1;
            let _ = returned.send(input);
        }
    }
    if !pending.is_empty() {
        return Err(io::Error::other("a compressed chunk went missing"));
    }
    let crc = crc.map_or(0, |hasher| hasher.finalize());
    Ok((zip, (crc, compressed, uncompressed, next)))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Read;

    fn read_back(bytes: Vec<u8>) -> Vec<(String, Vec<u8>)> {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        (0..archive.len())
            .map(|i| {
                let mut file = archive.by_index(i).unwrap();
                let mut data = Vec::new();
                file.read_to_end(&mut data).unwrap();
                (file.name().unwrap().into_owned(), data)
            })
            .collect()
    }

    fn sample(len: usize) -> Vec<u8> {
        (0..len)
            .map(|i| b"<c r=\"A1\"><v>12345</v></c>\n"[i % 27] ^ ((i / 1000) as u8 & 3))
            .collect()
    }

    #[test]
    fn entries_of_every_kind_read_back() {
        let big = sample(SHEET_CHUNK_BYTES * 3 + 12_345);
        let mut zip = ZipOut::new(Vec::new());
        zip.start_file("a.xml", Method::Deflated(6)).unwrap();
        zip.write_all(b"hello ").unwrap();
        zip.write_all(b"world").unwrap();
        zip.start_file("empty.xml", Method::Deflated(6)).unwrap();
        zip.start_file("stored.bin", Method::Stored).unwrap();
        zip.write_all(b"raw").unwrap();
        for threads in [1, 2, 4] {
            let name = format!("xl/sheet{threads}.xml");
            zip = zip
                .write_parallel(&name, 3, threads, |out| {
                    for piece in big.chunks(7777) {
                        out.write_all(piece)?;
                    }
                    Ok(())
                })
                .unwrap();
        }
        zip = zip
            .write_parallel("small.xml", 3, 4, |out| out.write_all(b"tiny"))
            .unwrap();
        zip = zip.write_parallel("nothing.xml", 3, 4, |_| Ok(())).unwrap();
        zip.start_file("日本語.xml", Method::Deflated(1)).unwrap();
        zip.write_all("名前".as_bytes()).unwrap();
        let files = read_back(zip.finish().unwrap());
        let names: Vec<&str> = files.iter().map(|(n, _)| n.as_str()).collect();
        assert_eq!(
            names,
            [
                "a.xml",
                "empty.xml",
                "stored.bin",
                "xl/sheet1.xml",
                "xl/sheet2.xml",
                "xl/sheet4.xml",
                "small.xml",
                "nothing.xml",
                "日本語.xml"
            ]
        );
        assert_eq!(files[0].1, b"hello world");
        assert!(files[1].1.is_empty());
        assert_eq!(files[2].1, b"raw");
        for (_, data) in &files[3..6] {
            assert_eq!(data, &big);
        }
        assert_eq!(files[6].1, b"tiny");
        assert!(files[7].1.is_empty());
        assert_eq!(files[8].1, "名前".as_bytes());
    }

    #[test]
    fn raw_copy_keeps_the_compressed_bytes() {
        let mut source = ZipOut::new(Vec::new());
        source.start_file("x.xml", Method::Deflated(6)).unwrap();
        source.write_all(&sample(100_000)).unwrap();
        source.start_file("y.bin", Method::Stored).unwrap();
        source.write_all(b"stored").unwrap();
        let bytes = source.finish().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut copy = ZipOut::new(Vec::new());
        copy.raw_copy_file(archive.by_name_raw(b"x.xml").unwrap())
            .unwrap();
        copy.raw_copy_file(archive.by_name_raw(b"y.bin").unwrap())
            .unwrap();
        let files = read_back(copy.finish().unwrap());
        assert_eq!(files[0].1, sample(100_000));
        assert_eq!(files[1].1, b"stored");
    }

    #[test]
    fn a_producer_error_is_returned() {
        let zip = ZipOut::new(Vec::new());
        let error = zip
            .write_parallel("s.xml", 3, 4, |out| {
                out.write_all(&sample(SHEET_CHUNK_BYTES * 2))?;
                Err(io::Error::other("stop"))
            })
            .err()
            .unwrap();
        assert_eq!(error.to_string(), "stop");
    }

    /// Run `write` on another thread and fail instead of hanging.
    fn within_a_minute(write: impl FnOnce() -> bool + Send + 'static) -> bool {
        let (tx, rx) = std::sync::mpsc::channel();
        std::thread::spawn(move || tx.send(write()));
        rx.recv_timeout(std::time::Duration::from_secs(60))
            .expect("the parallel ZIP writer hung")
    }

    // The two cases formal/tla/ParallelZip.tla found.
    #[test]
    fn a_worker_panic_on_an_early_chunk_is_an_error_not_a_hang() {
        assert!(within_a_minute(|| {
            let mut data = sample(SHEET_CHUNK_BYTES * 20);
            data[..PANIC_MARKER.len()].copy_from_slice(PANIC_MARKER);
            ZipOut::new(Vec::new())
                .write_parallel("s.xml", 3, 4, |out| {
                    for piece in data.chunks(SHEET_CHUNK_BYTES) {
                        out.write_all(piece)?;
                    }
                    Ok(())
                })
                .is_err()
        }));
    }

    #[test]
    fn a_worker_panic_on_the_last_chunk_is_not_a_success() {
        assert!(within_a_minute(|| {
            ZipOut::new(Vec::new())
                .write_parallel("s.xml", 3, 4, |out| {
                    out.write_all(&sample(SHEET_CHUNK_BYTES))?;
                    out.write_all(PANIC_MARKER)
                })
                .is_err()
        }));
    }
}
