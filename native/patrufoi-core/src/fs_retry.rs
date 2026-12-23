use std::path::{Path, PathBuf};
use std::time::Duration;
use std::{fs, io, thread};

/// Pauzele dintre încercări, în milisecunde; în total cam 2 secunde (ca în `fs-safe.ts`).
const DELAYS_MS: [u64; 7] = [20, 50, 100, 200, 350, 500, 800];

/// 5 = acces refuzat, 32 = fișier deschis de alt program, 33 = porțiune blocată (coduri Windows).
fn is_lock_error(e: &io::Error) -> bool {
    cfg!(windows) && matches!(e.raw_os_error(), Some(5 | 32 | 33))
}

/// Fișier temporar lângă țintă, cu numele procesului în el: două salvări suprapuse nu scriu în același loc.
pub fn temp_sibling(out: &Path) -> PathBuf {
    out.with_extension(format!("{}.patrufoi.tmp", std::process::id()))
}

/// Redenumește peste țintă și reîncearcă scurt dacă alt program (antivirus, sincronizare) o ține deschisă.
pub fn rename_with_retry(from: &Path, to: &Path) -> io::Result<()> {
    for ms in DELAYS_MS {
        match fs::rename(from, to) {
            Err(e) if is_lock_error(&e) => thread::sleep(Duration::from_millis(ms)),
            other => return other,
        }
    }
    fs::rename(from, to)
}

#[cfg(all(test, windows))]
mod tests {
    use super::*;
    use std::os::windows::fs::OpenOptionsExt;

    fn setup(name: &str) -> (PathBuf, PathBuf, PathBuf) {
        let dir = std::env::temp_dir().join(format!("pf-retry-{name}-{}", std::process::id()));
        fs::create_dir_all(&dir).unwrap();
        let (from, to) = (dir.join("nou.tmp"), dir.join("tinta.xlsx"));
        fs::write(&from, "nou").unwrap();
        fs::write(&to, "vechi").unwrap();
        (dir, from, to)
    }

    fn lock(path: &Path) -> fs::File {
        fs::OpenOptions::new().read(true).share_mode(0).open(path).unwrap()
    }

    #[test]
    fn rename_waits_for_a_short_lock() {
        let (dir, from, to) = setup("scurt");
        let held = lock(&to);
        let release = thread::spawn(move || {
            thread::sleep(Duration::from_millis(300));
            drop(held);
        });
        rename_with_retry(&from, &to).unwrap();
        release.join().unwrap();
        assert_eq!(fs::read_to_string(&to).unwrap(), "nou");
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn rename_reports_a_lasting_lock_and_keeps_the_target() {
        let (dir, from, to) = setup("lung");
        let held = lock(&to);
        let err = rename_with_retry(&from, &to).unwrap_err();
        assert!(is_lock_error(&err), "{err}");
        drop(held);
        assert_eq!(fs::read_to_string(&to).unwrap(), "vechi");
        fs::remove_dir_all(dir).unwrap();
    }
}
