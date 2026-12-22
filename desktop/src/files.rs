//! Reading, watching and saving the user's files.
use std::fs::{self, File, Metadata};
use std::io::{self, Write};
use std::path::{Path, PathBuf};
use std::time::UNIX_EPOCH;

/// Identifies a version of a file: changes whenever another program writes it.
pub fn stamp(path: &Path) -> io::Result<String> {
    Ok(stamp_of(&fs::metadata(path)?))
}
fn stamp_of(m: &Metadata) -> String {
    let t = m.modified().ok().and_then(|t| t.duration_since(UNIX_EPOCH).ok());
    format!("{}-{}", t.map_or(0, |t| t.as_nanos()), m.len())
}

/// `balls.xlsx` -> `balls.bga-backup.xlsx`
pub fn backup_path(path: &Path) -> PathBuf {
    let ext = path.extension().map(|e| format!(".{}", e.to_string_lossy())).unwrap_or_default();
    let stem = path.file_stem().unwrap_or_default().to_string_lossy();
    path.with_file_name(format!("{stem}.bga-backup{ext}"))
}

/// Replaces a file in one step: a crash or full disk leaves either the old or the new file, never half of one.
pub fn replace(path: &Path, bytes: &[u8]) -> io::Result<()> {
    // write through a link instead of replacing it
    let path = fs::canonicalize(path).unwrap_or_else(|_| path.to_path_buf());
    let old = fs::metadata(&path).ok();
    if old.as_ref().is_some_and(|m| m.permissions().readonly()) {
        return Err(io::Error::new(io::ErrorKind::PermissionDenied, "the file is read-only"));
    }
    let name = path.file_name().unwrap_or_default().to_string_lossy();
    let tmp = path.with_file_name(format!(".{name}.{}.tmp", std::process::id()));
    let write = || -> io::Result<()> {
        let mut f = File::create(&tmp)?;
        f.write_all(bytes)?;
        if let Some(m) = &old {
            f.set_permissions(m.permissions())?;
        }
        f.sync_all()?;
        drop(f);
        fs::rename(&tmp, &path)
    };
    write().inspect_err(|_| {
        let _ = fs::remove_file(&tmp);
    })
}

pub enum Saved {
    /// The new stamp
    Done(String),
    /// Another program changed the file since `expected`; nothing was written
    Conflict,
}

/// Saves over the original. `expected` is the stamp of the version the edits are based on.
pub fn save(path: &Path, bytes: &[u8], expected: &str, backup: bool) -> io::Result<Saved> {
    if stamp(path)? != expected {
        return Ok(Saved::Conflict);
    }
    if backup {
        fs::copy(path, backup_path(path))?;
    }
    replace(path, bytes)?;
    Ok(Saved::Done(stamp(path)?))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn dir(name: &str) -> PathBuf {
        let d = std::env::temp_dir().join(format!("bga-viewer-{}-{name}", std::process::id()));
        fs::create_dir_all(&d).unwrap();
        d
    }

    #[test]
    fn saves_with_backup_and_leaves_no_temporary_file() {
        let d = dir("save");
        let f = d.join("balls.v2.csv");
        fs::write(&f, "old").unwrap();
        let s = stamp(&f).unwrap();
        let Saved::Done(s2) = save(&f, b"newer", &s, true).unwrap() else { panic!("conflict") };
        assert_eq!(s2, stamp(&f).unwrap());
        assert_eq!(fs::read(&f).unwrap(), b"newer");
        assert_eq!(fs::read(d.join("balls.v2.bga-backup.csv")).unwrap(), b"old");
        assert_eq!(fs::read_dir(&d).unwrap().count(), 2);
        // later saves leave the backup alone
        save(&f, b"newest", &s2, false).unwrap();
        assert_eq!(fs::read(d.join("balls.v2.bga-backup.csv")).unwrap(), b"old");
        fs::remove_dir_all(d).unwrap();
    }

    #[test]
    fn does_not_overwrite_a_changed_file() {
        let d = dir("conflict");
        let f = d.join("a.csv");
        fs::write(&f, "one").unwrap();
        let s = stamp(&f).unwrap();
        fs::write(&f, "changed elsewhere").unwrap();
        assert!(matches!(save(&f, b"mine", &s, true).unwrap(), Saved::Conflict));
        assert_eq!(fs::read(&f).unwrap(), b"changed elsewhere");
        assert!(!backup_path(&f).exists());
        fs::remove_dir_all(d).unwrap();
    }

    #[test]
    fn refuses_a_read_only_file() {
        let d = dir("readonly");
        let f = d.join("a.csv");
        fs::write(&f, "one").unwrap();
        let mut p = fs::metadata(&f).unwrap().permissions();
        p.set_readonly(true);
        fs::set_permissions(&f, p.clone()).unwrap();
        assert!(replace(&f, b"two").is_err());
        assert_eq!(fs::read(&f).unwrap(), b"one");
        #[allow(clippy::permissions_set_readonly_false)]
        p.set_readonly(false);
        fs::set_permissions(&f, p).unwrap();
        fs::remove_dir_all(d).unwrap();
    }
}
