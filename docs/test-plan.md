# Test plan

All 7 test cases pass on the dummy data set (12 loads, 60 tracking rows).

| # | Test | Setup | Expected result | Result |
| --- | --- | --- | --- | --- |
| 1 | Normal run | Both files in `Incoming` | Report matches the expected table below; `Process complete` email | Pass |
| 2 | Second run, same day | Copy both files back to `Incoming`, run again | New file with `_v2` suffix | Pass |
| 3 | Tracking file missing | Only the TMS file in `Incoming` | Stop email after about 30 s; TMS file stays in `Incoming` | Pass |
| 4 | Incoming empty | No files | Stop email: no TMS file | Pass |
| 5 | No match | Change `LD500682` to `LD599999` in the tracking file | `LD500682` shows `Not tracking` | Pass |
| 6 | Blank city | Clear `LastCity` for `LD500683` | `In IN as of 12/15 15:59 ET` | Pass |
| 7 | Forced failure | Rename the macro in **Run Excel macro** | FAILED email naming step `Run Formatter macro`; Excel closed; files left in place | Pass |

## Expected output (test 1)

| LoadNumber | Current location |
| --- | --- |
| LD500682 | In Greensboro, NC as of 12/15 16:19 ET |
| LD500683 | In Indianapolis, IN as of 12/15 15:59 ET |
| LD500684 | In Indianapolis, IN as of 12/15 14:34 ET |
| LD500697 | In Allentown, PA as of 12/15 15:45 ET |
| LD500704 | In Atlanta, GA as of 12/15 16:30 ET |
| LD500705 | In Allentown, PA as of 12/15 15:43 ET |
| LD500709 | In Harrisburg, PA as of 12/15 09:09 ET |
| LD500686 | In St. Louis, MO as of 12/15 15:10 CT |
| LD500689 | In Savannah, GA as of 12/15 16:01 ET |
| LD500692 | In Reno, NV as of 12/15 14:28 PT |
| LD500696 | In Knoxville, TN as of 12/15 14:42 ET |
| LD500700 | In Kansas City, MO as of 12/15 12:42 CT |
