//! Dedicated single-threaded apartment (STA) worker for Windows COM automation.
//!
//! Keeps all Excel / Word / WPS COM calls strictly serialized inside a persistent STA thread
//! (`COINIT_APARTMENTTHREADED`) so heavy reference scans and batch formula rewrites never block
//! the Tauri UI / WebView main thread.

use std::sync::{mpsc, OnceLock};

type StaJob = Box<dyn FnOnce() + Send + 'static>;

fn sta_sender() -> &'static mpsc::Sender<StaJob> {
    static SENDER: OnceLock<mpsc::Sender<StaJob>> = OnceLock::new();
    SENDER.get_or_init(|| {
        let (tx, rx) = mpsc::channel::<StaJob>();
        std::thread::Builder::new()
            .name("snm-com-sta".to_string())
            .spawn(move || {
                #[cfg(windows)]
                let _com_guard = crate::com_util::ComGuard::init();

                while let Ok(job) = rx.recv() {
                    job();
                }
            })
            .expect("failed to spawn dedicated COM STA worker thread");
        tx
    })
}

/// Dispatch a blocking COM task onto the dedicated STA worker thread and await its result
/// asynchronously without blocking the Tauri main/UI thread.
pub async fn run_on_sta<T, F>(task: F) -> Result<T, String>
where
    T: Send + 'static,
    F: FnOnce() -> Result<T, String> + Send + 'static,
{
    let (reply_tx, reply_rx) = mpsc::channel::<Result<T, String>>();
    sta_sender()
        .send(Box::new(move || {
            let res = task();
            let _ = reply_tx.send(res);
        }))
        .map_err(|_| "COM STA worker thread is unavailable".to_string())?;

    tauri::async_runtime::spawn_blocking(move || {
        reply_rx
            .recv()
            .map_err(|_| "COM STA worker dropped response channel".to_string())?
    })
    .await
    .map_err(|e| format!("COM STA task join failed: {e}"))?
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn executes_jobs_on_consistent_dedicated_sta_thread() {
        let tid1 = tauri::async_runtime::block_on(run_on_sta(|| Ok(std::thread::current().id())))
            .expect("first STA job failed");
        let tid2 = tauri::async_runtime::block_on(run_on_sta(|| Ok(std::thread::current().id())))
            .expect("second STA job failed");
        assert_eq!(tid1, tid2, "all COM jobs must run on the same STA thread");
        assert_ne!(
            tid1,
            std::thread::current().id(),
            "COM STA worker must run off the caller/UI thread"
        );
    }
}
