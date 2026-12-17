//! Small helpers for splitting one large in-memory pass (a sort, a
//! regrouping) across a few scoped threads.

/// A raw pointer that threads write disjoint parts of a buffer through.
pub(crate) struct SendPtr<T>(pub(crate) *mut T);
// SAFETY: callers only write disjoint elements through it, each from one
// thread, and join the threads before reading the buffer.
unsafe impl<T: Send> Send for SendPtr<T> {}
unsafe impl<T: Send> Sync for SendPtr<T> {}

/// Threads for a pass over `len` items: one below ~256k items or where
/// threads are unavailable, else up to four.
pub(crate) fn threads(len: usize) -> usize {
    if cfg!(target_family = "wasm") || len < 1 << 18 {
        return 1;
    }
    std::thread::available_parallelism().map_or(1, |n| n.get().min(4))
}

/// Runs `job` on every item, the first on this thread and the rest on
/// scoped helper threads, returning the results in order.
pub(crate) fn run_chunks<I, R, F>(items: I, job: F) -> Vec<R>
where
    I: Iterator,
    I::Item: Send,
    R: Send,
    F: Fn(I::Item) -> R + Sync,
{
    let mut items = items;
    let Some(first) = items.next() else {
        return Vec::new();
    };
    let rest: Vec<I::Item> = items.collect();
    if rest.is_empty() || cfg!(target_family = "wasm") {
        return std::iter::once(first).chain(rest).map(&job).collect();
    }
    std::thread::scope(|scope| {
        let job = &job;
        let handles: Vec<_> = rest
            .into_iter()
            .map(|item| scope.spawn(move || job(item)))
            .collect();
        let mut out = Vec::with_capacity(handles.len() + 1);
        out.push(job(first));
        out.extend(handles.into_iter().map(|handle| {
            handle
                .join()
                .unwrap_or_else(|e| std::panic::resume_unwind(e))
        }));
        out
    })
}
