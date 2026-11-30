# v2.5.1

The New Zealand register works again when the NZ CAA website blocks the
download.

**Downloads:** `VRS_Database_Updater_x64.exe` and `Rules.csv`.

Upgrading is just replacing the executable. Your working folder, `Rules.csv`
and `settings.json` carry over unchanged.

---

## NZ CAA register CSV is kept

The NZ CAA website (aviation.govt.nz) now answers the program's download with
a bot-protection page instead of the register CSV, so the New Zealand download
fails. The error asked you to save the CSV by hand, but the next run deleted
that copy before trying the download again, and every successful run deleted
the CSV after reading it.

Now:

- **The CSV is kept** in the working folder as
  `Aircraft-Register-for-website.csv`, the name the website gives it, so a copy
  saved from your browser is used as it is. An existing `nz_caa_register.csv`
  is renamed to it once.
- **It is never deleted.** A download only replaces it when a real CSV arrives.
- **When the download is blocked or fails,** the kept CSV is used instead, and
  the log says when it was saved. If there is no CSV yet, the log gives the
  address of the NZ CAA aircraft register page and the file name to save it
  as.
- **`NZCAADatabase.sqb` takes the date of the CSV** rather than the time of the
  run. A database built from an old CSV therefore doesn't look up to date, and
  later runs keep trying to download a newer one once the NZ CAA age limit has
  passed.

To refresh the New Zealand data by hand, open the
[NZ CAA aircraft register page](https://www.aviation.govt.nz/aircraft/aircraft-registration/aircraft-register-search/)
in a browser, download the CSV into the working folder, and run the update.
