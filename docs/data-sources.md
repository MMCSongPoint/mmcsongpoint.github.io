# Song data kept outside the app (for later)

Files in Google Drive that hold information about the songs. Some the app reads already; the rest are noted here so
they can be brought into the app later.

| File | What's in it | Used by the app? |
|---|---|---|
| `SongPoint/Hymn tune index.xlsx` | Tune groups (songs that share a melody), built from the soprano lines of the MIDIs. Rebuild once every song has a MIDI. | Yes: tune groups, main tune, "same tune" list |
| `SongPoint/First Lines.xlsx` | The opening words of each song | Yes: search by first line |
| `SongPoint/Topical Index.xlsx` | Topics | Yes: Topical Index |
| `SongPoint/Hymnal Scores/_tools/copyright.csv` | Book, No., Status (Yes / Likely / No (public domain) / Unclear …), Note: copyright status of hymns; copyrighted ones have no score, so no AI chord sheet | Library check (No Score, ©) |
| `SongPoint/Hymnal Scores/_tools/Zions_Praises_Credits.xlsx` | Credits / metadata for each song (words, music, copyright…) — being filled in | Not yet |
| `SongPoint/Hymnal Scores/_tools/Christian_Hymnal_Credits.xlsx` | Same, Christian Hymnal | Not yet |
| `SongPoint/Hymnal Scores/_tools/SFP_Credits.xlsx` | Same, SFP | Not yet |

Ideas for later: a song details / credits view (author, composer, copyright, tune name), a © tag on copyrighted songs,
and one copyright list that also covers the Worship Team and Misc songs (from the copyright lines in their chord sheets).
