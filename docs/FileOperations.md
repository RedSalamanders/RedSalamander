# File Operations (Copy/Move/Delete)

Select files in one pane and open the destination in the other. You can keep working while files transfer.

| To… | Use |
|---|---|
| [Copy or move](#copy-and-move-between-panes) | **F5** to copy, **F6** to move. If Preview covers the destination, check the folder in the dialog first. |
| Review the destination and choose what happens to matching names | **Shift+F5** or **Shift+F6** |
| [Delete](#delete-vs-permanent-delete) | **F8** to use the Recycle Bin where available. **Shift+F8** asks to delete permanently. |
| Keep both files when a Move finds a matching name | **Skip item** leaves the source and destination unchanged. **Keep both** moves the source under a new name. |
| [Keep the destination and remove the source](#keep-the-destination-and-remove-the-source) | **Delete this source file** applies once. When available, **Collision rules → Delete source files with matching names…** applies to the whole Move. This can discard files with different contents. Folders and links are excluded. |

![File operations popup](res/file-operations-popup.png)

This native harness capture shows the current card layout using invented file names and paths.
Its [capture provenance](res/file-operations-popup.provenance.json) records the deterministic scenario and build.

## File Operations popup (UI tour)

The **File Operations** popup opens automatically when an operation is still running after about half a second, and right away when a task has to wait, needs a decision from you, or ends with something to review. A short operation that finishes cleanly before then does not open it. It is safe to keep using the main window while it runs. Closing the popup does **not** stop the operation.

### Footer controls (global)

- **Pause all** pauses current tasks, including tasks still preparing or waiting in the queue. **Resume all** releases those pauses. Tasks you paused individually still need to be resumed on their own cards.
- **Cancel all**: requests cancellation of unfinished tasks after confirmation. Cards show Stopping while workers stop safely; the terminal result replaces that state. A task that had not changed anything yet (still preparing, waiting in the queue, or waiting for your answer before it starts) ends **Canceled** with the line **Not started; nothing was changed** and no warning, so **Auto-dismiss** clears it like any canceled task. When every finished task left in the **Completed** group ended cleanly, the group folds once after Cancel all so its badges and **Clear completed** are in view; open it again with its chevron.
- **Create Folder** (`F7`) opens the name prompt using the listing already displayed. If you accept the suggested name and it is occupied, the task uses the next available numbered name. If you enter a custom name, the task uses that exact name. The folder is created in the location where you opened the prompt, even if you navigate elsewhere while it runs. If it takes long enough to appear in File Operations, the card shows progress and any error.
- **Exiting while operations run**: RedSalamander asks whether to cancel all operations and exit (it does not ask when every task is already stopping). After you accept, it closes as soon as the tasks have stopped; waiting tasks never start. Until then, closing again just brings this popup forward, and the pane refuses new copy, move, delete, rename, **Create Folder**, **Pack**, and **Unpack** commands and explains that the app is closing. Operations running in a Compare Directories window count too: they are canceled with the others and RedSalamander waits for them before closing.
- **Closing a Compare Directories window while its operations run**: the Compare window has its own operations popup. Closing it asks whether to cancel them and close the window; choose Cancel to keep them running. After you accept, the window closes once they have stopped, and new operations in that window are refused until then.
- **Queue / Parallel**:
  - **Queue** runs tasks one at a time. If a question holds up other tasks, the card shows how many are waiting. Answer it or cancel that task to let the queue continue.
  - **Parallel** allows multiple tasks to run at the same time.
  - The popup remembers this choice for future work, including after a restart. A fresh profile uses **Queue**.
  - **Start** in the options for a copy or move can choose a different mode for that task.
  - Parallel mode uses shared, bounded worker pools so thread count stays under control even with multiple in-flight operations.
  - Switching to **Queue** while several tasks are active pauses all but one at the next safe checkpoint.
- **Clear completed** removes the clean completed and canceled results shown in the **Completed** group. Results with warnings, failures or uncertain outcomes stay on their own cards. A task that finishes just before you click stays, and an interrupted-Move notice stays until you dismiss its card.
- The footer also shows a quick summary of how many tasks are running, paused, stopping, waiting, or need attention. While some tasks are still being counted it adds **Still counting: N** (see [“Counting items…” and totals](#counting-items-and-totals)).

### Each task card

Each task shows:

- Operation and original subject on the left, with status on the right. One selected file or folder keeps its name; a selection keeps its file/folder counts (or item count when kinds are unknown), including when the card is collapsed or finished.
- Expanded Copy/Move cards pair transferred amount with percentage. Directly below, folder/file counts sit beside remaining time. Overall progress sits above the source/destination paths and throughput history. Short facts wrap when needed.
- Folder/file fractions count successfully completed objects inside the selection, including nested files. A folder completes when its operation and children finish. When a route supplies totals without completion counts, the card shows **Folders: N · Files: N**. Fractions appear only for completion counts the route actually supplies; for example **Folders: 2/8 · Files: 12/240**, or **Folders: 8 · Files: 12/240** when folder completion is unavailable. Unavailable counts are stated explicitly.
- When a Copy's byte total is unknown, it shows copied-file counts when available, otherwise bytes written, and keeps the progress indeterminate. A known zero-byte selection can show file progress.
- **From** / **To** (or **Deleting**) paths
- Item/byte progress and “Remaining” time (once the totals are final; while items are still being counted, live counters are shown instead, see [“Counting items…” and totals](#counting-items-and-totals))
- Current file activity (including multiple in-flight files when copying/moving)
- Throughput graph colors in rainbow mode, weighted by each active stream's byte share so parallel copies show balanced color bands when streams progress evenly
- **Speed**: what the task moved over the last 5 seconds, so a stall during active work lowers the displayed rate. When nothing has moved for longer than usual for that copy (at least 0.6 seconds, more for a copy that reports in coarse steps), the card says what the copy is waiting on next to the speed (**Finalizing file…**, **Waiting for the destination…**, **Waiting for the source…** or **Waiting for storage…**) and the throughput graph hatches that stretch. A copy held at its speed limit, and a task that is stopping, are not called waiting. A paused or queued task, or one waiting for a decision or credentials, adds no samples. On resume, measurement restarts with the existing graph history. Stopping preserves that history. Moving files to a network share from another drive writes each block straight through to the share, so the speed shows what the share accepts as it goes. A copy to a network share lets Windows hold part of the data in memory first, so with a very large file the card can say **Waiting for the destination…** while Windows sends what it holds.

Task controls (what you can click):

- **Collapse/expand**: hide/show details while keeping the operation's original name or selection summary visible. Long names shorten in the middle; their full text remains available to accessibility and in the tooltip.
- **Throughput**: hide or show the history plot. Speed stays at the right of the Throughput heading, and remaining time stays beside the counts above the paths. Your plot choice survives collapsing the card.
  Delete plots items per second. Copy and Move plot bytes per second.
- **Pause / Resume**: pauses the task at the next safe checkpoint.
- **Cancel** requests cancellation of this task. The card shows **Stopping** until the worker stops safely and reports the result. You can still inspect the source and destination paths while the task stops.
- **Skip counting**: shown while the card is counting ahead of the work. It stops the count from running ahead so the operation can use its full speed. It does not skip any check (see [“Counting items…” and totals](#counting-items-and-totals)).
- **Speed Limit** *(Copy/Move)*: sets a per-task bandwidth cap:
  - **Unlimited**
  - Presets include `1`, `5`, `10`, `50`, `100` and `500 MiB/s`, plus `1 GiB/s`.
  - **Custom…** accepts inputs such as `3 KiB/s`, `4 MiB/s` or `1 GiB/s`. `/s` is optional and older spellings such as `4MB` still work.
- **More...** *(completed tasks)*: opens the commands that apply to the finished task, such as **Reveal item**, **Open destination**, **Show log** and **Export issues**. When only one command applies, the task shows that command as its own button instead of a menu.
- **Dismiss**: removes a completed task summary from the popup.

On Copy/Move cards, when automatic parallelism is in use, a small line below the action buttons reads
**Parallel transfers: up to N (automatic)**. This is the effective maximum, so fewer files can
be active at a particular moment. These routine facts are visible directly on the expanded card;
there is no separate Technical details button. The Issues pane still provides detailed diagnostics.
Delete cards keep their item-based progress and do not show a transfer-concurrency note.
The source tooltip lists other active transfers and updates as they finish.

If a source file or folder disappears before a queued Copy or Move reaches it, the task fails with
a source-not-found explanation and asks you to check the original location and start again. Its
result lists the missing item separately; it does not say that the item was left in place or offer
to cut that missing source again. A destination that lacks a required capability still reports its
own unsupported-operation error when the source exists.

### Rename a file or folder

Press **F2**, edit the name, and press **Enter**. On an SMB share that supports guarded same-folder
rename, F2 can also rename files and folders when the share does not report exact item IDs.
On OneDrive Personal, F2 renames files and folders stored on the connected drive within their current folder.
On a Connection Manager FTP, SFTP or SCP connection, F2 can rename an ordinary file or folder within
its current folder. RedSalamander checks the target name just before asking the server to rename. A name created
by another client after that check can still be replaced by the server.
If RedSalamander finds that the chosen name is already taken, **Keep both** uses a new name and preserves the existing item.
RedSalamander checks the exact spelling for case-only changes. A result it cannot verify appears as
**Outcome unknown** with details in the File Operations popup. Refresh the folder before trying
again. If a network interruption stopped a case-only rename, look for the original name,
the requested spelling and a sibling ending in `.rs-bak`. That sibling can hold your only
copy. Check its contents before deleting or renaming anything.

### Informational task cards

Background work such as **Compare Directories** can appear as a read-only **informational** card. Change Case can show an informational card while it scans the selection. Once the scan produces a rename plan, File Operations shows the scheduled task with its ordinary queue, progress, cancellation and results.

The Files menu offers **Batch Rename** and **Change Case** when the provider supports scheduled
Rename, including configured FTP, SFTP and SCP connections. If a provider lacks this support,
the corresponding shortcuts show a warning in the pane. [Batch Rename and Change Case](BatchRename.md)
Informational cards appear for work that takes about 700 ms or longer. They show the current path and basic progress counters, and can be dismissed when complete.

### “Counting items…” and totals

A folder's total is fixed as soon as the folder has been listed, not when its last file is copied:
for an ordinary folder, even one with thousands of files, the percentage and remaining time appear
within moments of the start. An extremely large folder (hundreds of thousands of names), a deep tree
of busy folders, or a copy to or from another provider is listed while the first files copy, so its
total is fixed once the listing has caught up.

For Copy and Move of selected files on local disks, RedSalamander freshly checks the size of every selected file before starting payload transfers. A Ctrl+A selection therefore reaches a correct total without waiting for earlier files to finish copying. These are current disk metadata checks; the sizes displayed in the pane are not reused. Zero-byte files count too. Unreadable items, links and folders still require their normal checks or traversal. Network sources keep their existing counting path so a separate list of remote size requests does not hold up the first transfer.

RedSalamander does not scan a folder tree twice just to get totals. Copy, Move and Delete use one traversal to count a tree while handing each item to the operation as it is found. A task starts with a brief **Preparing...** step in which RedSalamander checks the selection and destination. Deleting to the Recycle Bin is carried out by Windows, which reports only the items you selected, so that card counts your selection rather than everything inside a folder.

**Waiting for credentials** means the task needs a password, passphrase, or Windows Hello. Other running tasks keep their own speed and remaining-time estimates.

Preparing status details show elapsed time after the first second. For a queued permanent folder Delete, the elapsed time for final checks starts when the task gets its turn.

On a supported SMB share in Parallel mode, Delete can remove unrelated files and folders while a
transfer is running. An item in the same selection that overlaps the transfer waits for it to finish.

While the count is still open, the totals are not final, so the card shows what is known instead of guessing:

- Copy/Move shows bytes written first, followed by **Counting…** or **Counting… Folders: N · Files: N**, next to the counting signal. The Counting label marks provisional totals; those numbers are not completed counts.
- Delete retains its **Found so far** row and separate work-done row, including committed file/folder counts when the provider supplies them.
- The progress bar is indeterminate (a moving bar) instead of filling to a percentage, because the total can still grow. The card never shows a fraction of a growing total.
- Once data is moving at a steady speed, a provisional **Remaining** time can appear, marked `(still counting)`. It can go up or down while the count goes on, and it is hidden while the task is paused or stalled.

When the count ends, the totals become final. The bar turns into a percentage bar, **Remaining** switches to the regular estimate (it can take a moment of steady progress before the first estimate appears), and the counting signal goes away for good. A single file of known size is counted before any data moves, so its card shows a percentage bar from the first moment. With several selected items, the card keeps counting until every one of them has been counted. For very large trees, counting can take a while; the card keeps showing live counters until it ends.

**Skip counting** appears on a card while the count is running ahead of the work. Counting ahead keeps some of the operation's parallel capacity free for the count; **Skip counting** gives that capacity back at the next safe checkpoint, so the operation can use the full parallelism and bandwidth it is configured for (a Speed Limit you set still applies). It does not skip the count or any check: every folder is still listed, every name is still validated and every conflict is still asked about. The operation now counts as it goes (the card says **Counting while working**), and the totals arrive when the whole selection has been reached. Skipping is one-way for that task; the button does not come back.

The footer follows the same rule. While some tasks are still being counted, its bar shows progress over the tasks whose totals are already final, and its summary reads `N% of the work counted so far`, followed by `Still counting: N` for the tasks that are not counted yet. If no running task has final totals yet, the footer bar stays indeterminate and shows no percentage. The Windows taskbar button also stays indeterminate while any running task is still being counted.

For developer details see [Streaming discovery and scheduling](../Specs/FileSystem/FileSystem_FileOperations.md#streaming-discovery-and-scheduling) and [dev/FileOperationsEngine.md](dev/FileOperationsEngine.md).

![Copy while file and folder counting is still open](res/file-operations-counting.png)

This synthetic harness frame shows provisional counts while the total is provisional;
its [provenance](res/file-operations-counting.provenance.json) records the capture.

### Reading counts and task states

A Move can know the recursive totals without receiving separate completed-file
and completed-folder receipts. It then shows simple totals:

![Move with known folder/file totals](res/file-operations-move-totals.png)

A Copy can receive file completion receipts before folder completion is available.
The file fraction remains useful; the folder value remains a total:

![Copy with a total folder count and completed-file fraction](res/file-operations-file-progress.png)

Pausing preserves the known counts and progress. Resume continues the same task:

![Paused copy with its progress retained](res/file-operations-paused.png)

A task that needs an answer keeps its place in the queue. Its card shows how many
other tasks are waiting. Answer on the card or over the pane to let work continue.
On a queued task, **Start now** requests an earlier start.

![Copy waiting in the queue](res/file-operations-queued.png)

Each example uses private synthetic state. The [capture inventory](res/README.md)
links the exact native images to their source/build and scenario provenance.

### Conflicts (overwrite, retry, skip…)

If a task hits a conflict (destination exists, read-only, access denied, sharing violation, disk full, path too long, etc.), the task shows an inline prompt with action buttons such as:

- **Replace**
- **Retry**
- **Skip item**
- **Cancel**

If two selected files would end up with the same name, RedSalamander protects the file
it saved first. **Replace** and **Delete this source file** stay unavailable for the
second file, even if you checked **Apply to all**. Choose **Keep both** where available
to give it a new name, or **Skip item** to leave the second original alone.

When copying files between local folders, RedSalamander can finish independent files
before asking about matching names. This also works for some Moves that copy files first.
A direct rename still asks as it goes.

When you copy one folder into an existing folder on the same fixed local drive, files directly
inside it can wait for an answer while other files copy. With **Verify** on, files in
existing subfolders can wait too. A Bridge Copy within one SMB share can also collect
conflicts in existing subfolders when the server provides stable file and directory IDs
and RedSalamander can hold both directory paths in place. If someone swaps the target
while a collected question is open, the answer cannot replace the new file.
**Conflicts left to check** includes the current file.
If the list fills up or a file needs an immediate decision, you may see a question earlier.

**Skip item** with **Apply to all** covers matching conflicts already on the list and any
that follow. A Skip rule for writable files doesn’t skip a read-only destination. If you
cancel at the next question, completed files stay in place and settled skips still count.

A folder copy can also collect source files it couldn’t open because
they were in use and whose destination names were free. If **Retry all locked** appears, close
those files in the other app. It checks each collected lock once. Unchanged files that are still
busy stay on the list. **Retry** checks just the file shown.

If space runs out while replacing a collected file, RedSalamander may offer **Retry** after
clearing its partial copy. Free some space first. Retry replaces the file only if both files are
unchanged. If the retry fails, the drive disconnects or it becomes write-protected, the batch
stops. Completed copies stay in place. Check the destination before copying the remaining files.

If a Move cannot confirm whether an original was removed, choose **Check original location**
from the card’s menu. Compare the original with the destination and read **Details** before
deciding what to do. **Mark checked and dismiss** closes the card and leaves both locations alone.

A FAT32 drive cannot store a file of 4 GiB or more. The file stays at its original
location and other eligible files can continue. Freeing space does not change this limit.

Use **Apply to all** to repeat an eligible choice for similar conflicts in this task. The checkbox
appears when the prompt offers a choice that can repeat. When only Skip can repeat, it reads
**Apply to all when skipping**. If the destination is full, free some space
and choose **Retry**. **Skip when full** skips this item and any later item that runs out
of space at the same destination during this task. Smaller files may still fit.

If access is denied, check permissions for the location shown and choose **Retry**. The
remaining count includes the blocked item. A selected folder counts once.

If a destination cannot keep both a file's EFS encryption and its sparse allocation, the task explains
both effects in one question before writing the file's contents. For Move, **Copy and keep source**
writes the destination copy and keeps the original encrypted file.

If a copy needs to download an online-only file, choose **Download and continue**
or **Cancel**. Canceling here leaves the original and any existing destination
unchanged. Agreeing to download a file doesn’t approve losing its extra data.

If a file’s protection or streams cannot be checked, that file stays in place. Check access
to the original and try again. A share that cannot identify the original may also prevent
the transfer of an encrypted or online-only file.

If you stop a Move after a file arrives but before verification finishes, the original stays in place. Check both files before removing either one.

If the copy has arrived but the original could not be removed, **Retry removal** tries
only that last step. **Keep original** leaves both files in place. If RedSalamander
cannot confirm the outcome, check both locations before doing anything else.
If Issues reports that access to remove the original was denied, check permissions
on the source. **Retry removal** appears when RedSalamander can safely retry removal
on that exact original.
A Move to another drive may leave the original without its read-only protection if
Windows cannot restore it. If you see that warning, check the original file and
turn **Read-only** back on in **Properties** if needed.

#### Keep the destination and remove the source

During a Move, **Delete this source file** keeps the existing destination and sends only the
source file to the Recycle Bin. Check **Apply to all** to repeat the choice for later pairs
with the same size and date comparison when that rule is available.

To apply this choice to matching files for the rest of the Move, open **Collision rules**.
Choose an offered size or date rule to test that relation for each later pair.
**Delete all sources with this size and date comparison** uses both displayed comparisons.
For example, choosing it on a smaller, older source applies it to later smaller, older sources.
If either comparison changes, RedSalamander asks again. An answer for one file keeps the
rule. A new collision rule or an eligible **Apply to all** answer replaces it. For equal size
and date, choose **Delete all sources that match destination size and date**.

If **Delete source files with matching names…** is available, choose it and confirm.
This rule asks for separate consent because **the files can have different contents, sizes and dates**.
The full name, including the extension, must match under the destination folder’s naming rules.
A Windows short name cannot authorize bulk removal. Folders merge as usual. The rule
excludes links, file/folder mismatches and earlier outputs from this task. If RedSalamander
cannot exclude an earlier output, it withholds the rule. A change to either file while you
answer prevents automatic removal. All task-wide source removal rules require stable
identities and revisions for both files. **Delete this source file** may still be available for an individually checked pair on
a share that cannot provide stable identities. RedSalamander keeps the source if it detects a
change or cannot tell the files apart. The source can still
change between the last check and Windows recycling it. A successful removal reads
**Source removed · destination kept**. It does not mean the contents matched.
If Windows reports that the original was permanently removed instead of recycled, RedSalamander
reports a failure and leaves the destination alone. Check Details for the affected file.

For a move from the native C: volume to a direct SMB destination, **Delete this source file** requires the destination to be registered for separate storage. The registration covers a verified directory and its descendants. [Configure verified SMB destinations](SettingsFile.md#verified-smb-destinations).

When RedSalamander knows Recycle is unavailable at the source, it offers **Permanently delete**,
**Keep source**, and **Cancel**. Permanent-delete approval covers eligible sources at that location
for the rest of the task. **Keep source** skips removal for this item and continues the Move. If
Windows reports an access, sharing, lock, or Recycle availability problem and confirms it kept the
source, RedSalamander rechecks both files and retries Recycle once. If Recycle still refuses and
permanent deletion is available, a separate question offers **Permanently delete**, **Keep source**,
or **Cancel**. An item-specific refusal limits approval to that file. If either file changes after
you answer, the source is kept and the task says why.

#### Compare matching files

When a file with the same name already exists, the question shows the size and date of both files and how they compare: the file being copied or moved is **Newer** or **Older**, **Larger** or **Smaller** than the existing one, and the existing file's line says the opposite. When both have the same size and date, one line says **Same size and date** instead. This compares size and date only, not the content of the files. Dates within two seconds of each other count as the same, because some disks store dates only that precisely. **One hour apart, same size** appears when the two dates differ by exactly one hour: some disks and servers shift file times when daylight-saving time changes, so the files may be the same.

**Collision rules.** A rule answers the displayed pair and applies to matching pairs later in the task.
The prompt for a single selected regular file keeps the ordinary actions. If several rules fit the
displayed pair, open **Collision rules…** to choose. The matching-name Delete source rule always
appears in that menu when offered.

- **Replace** rules replace destination files that are older, newer, smaller or larger than their sources.
- **Skip all with the same size and date** skips pairs with both facts in common. Skipping during a Move keeps the source.
- **Delete source** rules keep the destination file. In an eligible Move, you can delete sources by their relative age or size, by equal size or equal size and date, or by both displayed comparisons.

Each rule checks its comparison on every pair. When rules disagree, RedSalamander asks again. The **Issues** pane counts the times each rule applied. The finished task card reports the actual operation results.

![Destination-exists decision with synthetic file metadata](res/file-operations-conflict.png)

The conflict example shows the decision on its task card. It does not perform an
overwrite or any other operation on the displayed example paths.

### Answering a question from the pane

When a task waits for your decision about a folder that one of the panes shows (for example, a permanent delete of items in the left pane, a name collision in the folder the right pane shows, or a warning that another task is working in the same place), the same question also appears over that pane, with the same buttons. You can answer it there or on the task card: the first answer counts, and the other copy of the question disappears. Closing the question over the pane (its **X**) does not answer it; the question stays on the task card.

- When a question appears while RedSalamander is in the foreground, it takes keyboard focus immediately, even if you were using the other pane. The initial highlighted answer is safe, such as **Cancel** for permanent deletion or **Queue after these tasks** when Parallel can offer a choice. A background RedSalamander window never requests the foreground.
- Use **Tab** / **Shift+Tab** and the arrow keys immediately to move between choices; **Enter** or **Space** activates the selected choice, and **Esc** chooses the safe escape answer (usually **Cancel**). No click, **Ctrl+Tab**, or waiting period is required. Holding a key so it repeats cannot answer another decision.
- **F6** (or **Shift+F6**) on the question sends the focus back to the pane without answering: the question stays over the pane and on the task card and does not take the focus again; click it when you want to answer it there. While the question has the focus, the main window's keyboard shortcuts do not reach it, so press **F6** first to use them (for example to open the File Operations window).
- When the question over the pane is answered while it still has the focus, the focus goes back to the pane. If you moved the focus somewhere else in the meantime, it stays where you put it. **Alt+F4** while the question has the focus closes the window, as it would from the pane.
- If you move the pane to another folder, the question leaves the pane and stays on the task card; come back and it returns. While a dialog of the main window is open (for example **Change Attributes**), the question waits until the dialog is closed.
- **Apply to all** stays in sync between the task card and the pane. Changing it in either place updates both.
- While any decision is waiting, the status bar of each pane shows **N decision(s) pending — click to open**, even when you closed the File Operations window; click it to open the window. When decisions start to wait while you work in the main window, the File Operations window's taskbar button flashes once (once for a series of questions, not once per question).
- To keep questions only on the task cards, turn off **Also show file-operation questions over the pane** in **Preferences -> File Operations**.

Confirmations asked before a task starts (for example **Copy with Options** or a delete to the Recycle Bin that asks first) appear over the pane you started them from.

### Results: warnings, errors and notes

The card shows **Warnings** and **Errors** only when their counts are greater than zero. Open **Details** to see notes about the operation.

- Questions you answered, such as **Replace** or **Queue after these tasks**
- Files you chose to skip and links skipped by your link setting
- Inherited permissions, unsupported metadata and the number of folders whose dates or attributes could not be restored
- Files copied with your agreement when Move was unavailable

Notes never count as warnings, never keep a successful card open, and are always kept in the task log and in **Export issues**. To see them on the cards (`Notes: N`, and as **Last note** when there is no warning) and in the issues pane, turn on **Show informational notes from file operations** in Preferences -> File Operations.

On an expanded finished card, **Last note** wraps to show the complete message above the progress bar and buttons. Resizing the popup reflows the text; use the popup scrollbar if a long message makes the card taller than the window.

![Failed Move with the complete Last note wrapped above its controls](res/file-operations-wrapped-note.png)

The [capture provenance](res/file-operations-wrapped-note.provenance.json) identifies
the invented Workshop fixture. Its layout assertions require the complete note
to fit, occupy multiple lines and precede the progress bar.

A Skip you choose counts as a completed decision. For example, **9 moved · 1 skipped**
means both conflicting files were kept. If another file failed, the result might read
**8 moved · 1 skipped · 1 failed**. Open **Issues** for the file and reason. A copy that
arrived with the original kept is counted separately. If RedSalamander cannot confirm
removal, check both locations before acting again.

If a file blocks a folder and you choose **Skip**, that folder counts once. Its contents
stay in place. The result still shows the files that copied. If you stop the task after
an error, the card keeps the known counts and leaves out any unknown remainder.

![Completed copy result](res/file-operations-completed.png)

The completed example shows a clean terminal result. Failures and uncertain results stay available for
review. If you pasted a Cut selection and some originals remain, the Completed entry
keeps the recovery commands even with automatic dismissal on. You can cut the retained
items again when RedSalamander can still identify all of them.

### What a copy keeps

A copy tries to keep timestamps, attributes, named streams, extended attributes and the **Mark of the Web**, which identifies files downloaded from the internet. Files usually inherit permissions from the destination folder. You’ll see a warning if this replaces permissions set specifically on the original.

If RedSalamander cannot read the original’s metadata, it reports a failed item in Issues and keeps the original and any existing destination in place. The result still counts files that already moved.

Copy and Move restore a new folder’s dates after its contents finish when the destination can identify the folder RedSalamander created. This includes Windows network shares that report a usable folder file index. If the destination cannot confirm the folder’s identity, the folder keeps its current dates and the task log counts it. Existing merge folders keep their own settings.

If RedSalamander knows a destination cannot store a download marker, another named stream or an extended attribute, it asks before publishing the copy. Choose **Copy anyway** to accept the listed losses, **Skip item** to leave that file alone, or **Cancel** to stop. **Apply to all** covers the same losses at that destination during this task. If you agree to lose a download marker and a later file would lose another stream too, you’ll be asked again.

Some copies, including direct local copies, can discover a loss only after writing the file. The copy stays in place and the card reports what was lost.

If a Move discovers one of these losses while the copy is still staged, **Skip item** leaves both the original and any existing destination file in place. The rest of the task can continue.

If a Move discovers one of these losses after publishing the destination, RedSalamander keeps the original. A verified destination is reported as **Copied; source kept**, with the reason in Issues.

## Copy and move between panes

These commands use the **focused pane** as the source and the **other pane’s current folder** as the destination:

- Press `F5` to **copy to the other pane**.
- Press `F6` to **move to the other pane**.

If Preview covers the other folder, check the destination in the options dialog. A remote
destination includes its provider and any mount, so you can distinguish folders with the
same name. **Cancel** leaves Preview open and the files unchanged. Switch to the Folder
tab to see the destination directly. Use `Shift+F5` or `Shift+F6` to review the same options
with the folder visible.

You can browse elsewhere during a transfer. The task keeps the destination you chose.
When F5 or F6 starts directly with at least 128 ordinary files from one folder on fixed
local drives, you may see **Preparing**. You can cancel at this stage before any files
change. If the task detects that someone replaced the destination folder while it waited,
it stops. Check the folder before trying again. A local Move also leaves a file alone if
it detects that someone replaced the original under the same name.

Under **If a file exists**, leave **Ask** selected or choose **Skip**, **Keep both** or
**Replace older destination** for this task. The last choice replaces a writable file
only when the incoming file is newer and RedSalamander can safely replace the existing
one. Other conflicts still ask. The next command starts at **Ask**.

**Replaced older files** counts confirmed replacements among published destination files.
A rule can apply even if a later change prevents the replacement. You can review
those decisions in **Issues**.

To review a command before it starts, go to **Preferences → Confirmation**. Turn on
**Copy**, **Move**, **Paste**, **Drag and drop**, or **Delete (Recycle Bin)**. All five
start off. For example, turn on **Move** to review F6 while keeping Cut and Paste quick.
Turn on **Paste** to review a pasted move before it consumes the Cut list. An existing
dialog counts once. Permanent deletion still requires confirmation.

- If both panes point to the same effective destination folder, RedSalamander blocks the operation to prevent accidental self-copy/self-move.
- To make a copy beside the original, hold Ctrl while dragging the item into the same folder. RedSalamander gives the copy a new name.
- If source/destination are different file-system contexts, RedSalamander uses a cross-filesystem bridge (read → write). Files can start copying as soon as their parent destination directory exists, while read-only destinations still reject writes.
- Clipboard paste and the item menu's **Move…** use the same File Operations task workflow as `F5`/`F6`. **Move…** takes the selection from the current pane and uses a Windows folder as the destination, including when the source is on a connected provider.
- If a Move can only copy, RedSalamander asks whether to copy and keep the originals before starting. For a mixed selection it shows how many items will move and how many will be copied. **Cancel** keeps the files and any cut list intact. **Move with Options** includes this information in its options dialog. If a provider root changes before preparation, RedSalamander keeps the originals and asks you to check the paths and start the operation again.
- Providers that advertise an operation as unsupported block that command before a task starts.

## Delete vs permanent delete

- For an online-only file, RedSalamander asks Windows to avoid downloading the contents when checking or deleting it. Windows and the sync service control what happens when the file goes to the Recycle Bin.
- **Move to Recycle Bin** in ViewerSpace asks before sending the selection to the Windows Recycle Bin. Cancel is the default.
- **Delete** (`Del` / `F8`) uses the Recycle Bin where supported. When RedSalamander already knows some selected items cannot be recycled, it asks for permanent deletion before starting. On a mixed selection, the question identifies the items to be permanently deleted and gives the number to be recycled. **Cancel** leaves the whole selection in place.
  A read-only file that can be recycled normally needs no extra approval. A refused long path
  or a sparse or compressed file whose logical size exceeds its volume's capacity gets a
  separate permanent-delete question. **Skip** keeps that file and continues with the other items.

  After a refused Recycle attempt, the original must still be present for permanent deletion to be offered. When Windows specifically reports that the source has no Recycle Bin, the question offers **Permanently delete** and **Cancel**. Approval covers eligible items at that source location for the rest of the task.
  If a file exceeds the explicit Recycle Bin size limit that RedSalamander reads for its local drive, it stays in place. The question lets you skip that file or approve permanent deletion. The other files can still go to the Recycle Bin.
  For an item-specific refusal or when the location's availability is unknown, **Skip** keeps the item and continues the task. On an eligible multi-item Delete, **Delete all remaining permanently** can cover later refused items at the same location that pass their own checks. A per-item folder question shows its count and size when they can be determined. Permanent deletion of a folder includes its contents. If a checked item changed after the Recycle refusal, the task keeps it and stops. With **Continue on error** enabled, a refused Recycle attempt leaves the original in place, records the failure and continues. If Windows permanently removes an item while attempting to recycle it, the task records a failed item with its source removed.
  Context-menu, Find and Viewer Recycle can group items from the same Local folder into a batch.
  If Windows gives conflicting results for an item, check its original location and the
  Recycle Bin. RedSalamander won’t retry it or offer permanent deletion.
  A command that asks before starting still asks once for the request.
- **Permanent Delete** (`Shift+F8` / `Shift+Del`) asks for confirmation and bypasses the Recycle Bin.
  The dialog shows the selected provider path or **Multiple locations**.
  If a read-only item stops a folder deletion, check the selected folder and the item named
  in the question. The count, when available, shows what has already been deleted in that
  folder. **Skip** keeps the rest of that folder and continues with the next selection.
For example, **1 deleted · 1 skipped** means one item was removed and the rest of the
folder was left in place. **Cancel** stops further deletions. Neither choice restores
items already removed.

## Progress UI: tasks, pause, cancel, mode, speed limit

When an operation starts, RedSalamander creates a **task** and shows it in the File Operations popup:

- Selected disk files get fresh sizes before Copy/Move transfers begin; folders are counted by their single traversal while work runs. Totals and **Remaining** time become final when counting ends, and **Skip counting** stops the count from running ahead of the work (see [“Counting items…” and totals](#counting-items-and-totals)).
- Tasks can be **Paused** and **Canceled**.
- Execution mode can be **Queue** (tasks run one after another) or **Parallel** (multiple tasks run concurrently).
- Copy/Move tasks support a per-task **Speed Limit**.
- While a task is running or stopping, RedSalamander asks Windows not to put the computer to sleep on its own. The request is given back when every task has finished, is paused, or is only waiting for your answer. The screen can still turn off, and closing the lid or choosing Sleep still puts the computer to sleep. There is no setting for this.

## Defaults and settings

### Preferences -> File Operations

This page owns host-wide defaults that apply to newly created tasks (the label in parentheses is the section heading on the page):

- **Verify copied files** (Verification): after a file is copied, compares the copy with the original, which may read every copied byte again. Off by default. With it on, a task's bar has two halves, copying then verifying; a divider in the verifying color separates them, and the verifying half fills with hatching in that color. A finished task reads **100%** only when everything was verified; otherwise its card says **Not verified** or **Verified N%** next to the bar. **Copy with Options** (`Shift+F5`) and **Move with Options** (`Shift+F6`) can change it for a single task without changing Preferences.
- **Default speed limit** (Bandwidth) sets the initial speed for Copy and Move. Choose **Unlimited**, a preset through `1 GiB/s`, or a custom rate. In **Copy with Options** and **Move with Options**, choose a preset or use **Custom…** to edit the rate for that transfer. Canceling the editor keeps the selected rate. Accept the start options to apply the rate to the task.
- **Custom limit** accepts inputs such as `128 KiB/s`, `5 MiB/s` or `1 GiB/s`.
- **Auto-dismiss successful tasks** (Advanced): clears successful and canceled tasks, including deliberate skips. A pasted Cut with remaining originals stays available for recovery.
- **Copy links** (Advanced) chooses how Copy handles link objects. **Provider default** uses the source plugin’s setting, **Preserve** copies the links, and **Skip** leaves them out. **Copy with Options** can change the choice for one transfer.
- **Show informational notes from file operations** (Advanced): shows notes about expected outcomes (inherited permissions, questions you answered, skipped links) on task cards and in the issues pane. Off by default; the notes are always kept in the task log (see [Results: warnings, errors and notes](#results-warnings-errors-and-notes)).
- **Also show file-operation questions over the pane** (Advanced): when a task waits for your decision about a folder a pane shows, the question also appears over that pane (see [Answering a question from the pane](#answering-a-question-from-the-pane)). On by default; the question always stays on the task card.
- **Cross-FS bridge buffer (KB)** (Advanced): sets the per-buffer size (`512` to `16384`) used by the host bridge when copying between different file systems. Two buffers are allocated per active bridged transfer.

Counting items is automatic, so there is nothing to configure for it. The page also includes a reminder that plugin-owned settings stay under **Preferences -> Plugins -> File System**.

### Preferences -> Plugins -> File System

These plugin-owned settings control how the FileSystem plugin executes work:

- **Concurrency mode**: `Manual` uses the configured copy/move and delete budgets, while `Auto` resolves a budget from the source/destination storage characteristics at task start.
- **Copy/move max concurrency**: worker budget in Manual mode. With an effective budget of four, one folder and its equivalent selected files can both transfer four files concurrently, including managed Move to an SMB share. Auto uses its resolved budget even when an inactive Manual value of one remains saved. Verification and provider limits can narrow the budget.
- **Delete max concurrency** and **Recycle Bin delete concurrency**: plugin default worker budgets for delete paths.
- **Recycle Bin batch size**: cap used when batching recycle-bin deletes through `IFileOperation::DeleteItems()`.
- **Search max directory walkers**: worker budget used by recursive name-only search directory walking.

### Per-connection and per-task overrides

- A non-zero **per-connection** copy/move override takes precedence over the FileSystem plugin default for tasks created through that connection.
- A **per-task** speed limit chosen in the File Operations popup overrides the global default for that task only.
- Global File Operations preferences affect newly created tasks; they do not retune already-running operations.

## Diagnostics (logs and issue reports)

The popup can open/create files under your user profile:

- File-operations daily logs: `%LocalAppData%\\RedSalamander\\Logs\\FileOperations-YYYYMMDD.log`
- Per-task exported issue reports: `%LocalAppData%\\RedSalamander\\Logs\\FileOperations-Issues-Task...txt`

Advanced logging options (retention and verbosity) are in Preferences → **Advanced** → **File Operations**.

## Failed items / issues pane

When operations encounter errors, they can be reviewed in the issues UI:

- Open or hide the pane from **Options → Issues** in the File Operations popup or **View → File Operation Issues** (`Ctrl+J` by default).
- Issues are listed oldest first until you sort a column. Select one to see its details: only the facts that apply are shown (a delete has no destination, and an ordinary failure has no decision or result). **Copy details** copies the selected issue. For a file that already existed at the destination, the details also show the size and date of both files and how they compare, as the question did.
- A partial Move can leave some items already copied to the destination and some originals left in place. Review each item's source, destination, and cleanup result before retrying or removing either copy.

![File operations issues pane](res/file-operations-issues.png)

This is the current Issues pane with a selected failure and its details, using invented file names
and paths. The [capture provenance](res/file-operations-issues.provenance.json) records the synthetic scenario and build.

## Leftovers from an interrupted copy or move

If a replacement runs out of space and RedSalamander cannot confirm removal of the temporary file, it stops. Open **Details** for the filename and check both copies before trying again.

If a copy or move is interrupted before it can clean up (for example when RedSalamander closes unexpectedly), a temporary file can be left next to the destination. RedSalamander recognizes these files by the generated names it gives them and never hides them. An incomplete file ends in `.rs-tmp` after a long random token, for example `harbor-timelapse.mp4.60d51a8a47eba25f7f7b699fb5137228_0.rs-tmp`. These files are not hidden: they show up in panes, Find Files and Compare Directories like any other item, with a warning icon and the label **Possibly incomplete file (left by an interrupted copy or move)**. RedSalamander also recognizes the temporary names it uses on remote and device locations (FTP, SFTP and SCP uploads, S3 backups, MTP device writes). A backup or rename leftover (a name ending in `.rs-bak` after the random token, an S3 `.rs-bak-…` key or a `.redsalamander-rollback-…` file) can be the only complete copy of a file, so it is labeled **Possibly an original kept by an interrupted copy or move** instead: check it before deleting anything. The mark is based on the name only, so it is a hint rather than proof, and RedSalamander never deletes or repairs these files on its own.

- Selecting, viewing, opening, copying, exporting and reading the properties of a marked file work as usual, with no extra question. **Properties** adds a **File Operations** section that explains why the file is marked.
- Focus a marked file and open its context menu: the **Leftover from an interrupted operation** submenu offers **Inspect read-only** (opens the built-in viewer, never an external program), **Reveal in pane** and, for files on a Windows drive or network share (not for remote or cloud connections), **Open location in File Explorer**.
- Renaming, moving, deleting or overwriting a marked file asks first, because its data may be incomplete. **Cancel** is the default answer.
- **Commands -> Clean Up Leftovers of Interrupted Operations...** (also in the marked file's context submenu whenever the folder has a marked file) lists the marked files of the current folder, optionally with its subfolders, with their size and date. The search of subfolders is limited (folders searched, files listed, depth) and says which limit stopped it. Files in a folder that an operation running in the same window is working in are not listed, and the list says how many were left out. Leftovers start checked; possible originals start unchecked; a box you change keeps its state when you include or leave out the subfolders. **Cancel** is the default (Enter and Esc also cancel). **Delete Selected...** uses the location the list was opened on even if the pane has moved on. It uses the Recycle Bin where available. When permanent deletion can verify every checked item, one question also explains the risk that an item may be incomplete or the only copy of an original. If a checked item changes before confirmation, the request stops. Cleanup only starts when you ask for it. On a location that cannot delete files (for example an MTP device) the list shows the leftovers but offers no **Delete Selected...** and says why.
- If RedSalamander cannot confirm that a marked file is still the same file (some network shares cannot tell, and a file that is open elsewhere cannot be checked), it does not start the operation and says so. The message names up to three of the files, each with a plain reason. **Retry** (offered when a file could not be opened; close the programs using it first), **Open location in File Explorer** (Windows drives and network shares only; check or remove the file there yourself) and **Close** (the default) are the choices. Closing the message is the whole answer: RedSalamander does not show a second error. Deleting such a file is the exception, see below.

### Network shares that cannot identify files

When you move a file to such a share and a file with that name is already there, RedSalamander asks what to do, as for any other name collision. The question shows the size and date of both files and offers **Replace**, **Keep both**, **Skip** and **Cancel**. Check **Apply to all** to repeat an eligible choice for matching items. Nothing is changed before you answer.

**Replace** on such a share works like this: the new file is first copied completely under a temporary name, then it takes the place of the existing file in one step. Just before that step RedSalamander checks that the existing file still has the size and dates you were shown. If it changed in the meantime, nothing is replaced and the question is asked again with the file as it is now. If the existing file is in use by another program, it is not replaced and both files stay. The task adds one note saying that replaced files were checked by name, size and dates, because the share cannot identify files more precisely. **Replace** is not offered when the existing item is a link or a folder.

When you move a folder to such a share and a folder with that name is already there, the two folders are merged, as on any other drive: the folder itself raises no question, and each file that is already there asks what to do, with the choices above. A file you skip stays in the source folder, and that folder is kept; a source folder that the move emptied is removed. A folder moved onto a file with the same name offers **Keep both**, **Skip** and **Cancel**. If the folder on the share is a link, the move stops before anything changes.

**Copy** can read ordinary files from these shares. If RedSalamander can open a source only by name and finds a download marker, another data stream or extended attributes that it cannot carry over, it stops that copy. The original and any existing destination stay in place.

**Move** checks the source file’s size, dates, attributes and file number when available. It removes the original only after delivering the copy and checking those facts again. If the file changed, is in use, or has extra data that the copy could not carry, you’ll see **Copied; source kept** and the reason. A change that preserves all the facts the share reports can go undetected.

A folder is removed only when empty. After **Replace**, the original stays if RedSalamander cannot establish that the old destination and source were different files. If the source cannot be inspected, is encrypted, or is an online-only placeholder that can only be opened by name, the operation stops before reading the file’s contents.

Some network shares (for example some NAS devices) cannot tell RedSalamander which file a name refers to. On such a share a permanent delete asks once more, on its own card: **Delete by name** or **Cancel** (the default). If a selected item changed while that question waited, nothing is deleted. Right before each selected item is deleted it is checked again: a file must still have the same size, dates and attributes (and the same file number when the share reports one). For a selected folder, RedSalamander lists everything inside it when it asks, and deletes only what it listed: if anything in the folder changed or was added by the time the delete starts, nothing is deleted; each item inside is checked again right before it is deleted, and an item added while the delete runs is never deleted: it is kept, with the folder that holds it (the delete then says how many of the listed items it deleted and that the folder and the rest were kept). An item that changed is not deleted, and RedSalamander asks what to do next. Two limits remain: a change that keeps a file's size and dates cannot be noticed, so such a file is deleted with its new content; and some network shares report a recent change late, so a delete that should have been refused may instead stop after deleting part of the folder. A folder with more than 200,000 items, more than 32 MiB of item paths in all, or nested more than 128 levels deep, cannot be deleted by name: delete its subfolders separately; the same holds for a Recycle Bin delete that falls back to deleting by name, which then says why. After an item-specific or unclassified Recycle refusal, the task offers **Delete by name**, **Skip** for that item and, on eligible multi-item tasks, **Delete all remaining by name**. When the source location is known to have no Recycle Bin, the location-scoped **Permanently delete** question explains the same checks by name. If another RedSalamander operation is working on the item or its folder, the delete by name is refused; an operation started later that works in that folder waits for the delete and offers Cancel while waiting. Large folders are listed and deleted several items at a time, as an ordinary delete is. A file another program has open is not deleted: if the program opened it after you answered, close the program and choose **Retry**; if it was already open when the delete started, the delete stops with both reasons in its details, so close the program and start the delete again. An archive's delete-after-packing or delete-after-unpacking never deletes by name on such a share. Moving, renaming or overwriting a leftover on such a share still needs File Explorer.

## Properties

Open item properties with **Files -> Properties** or `Alt+Enter`.

Properties work through the active file-system plugin. Local files show name, path, type, size, timestamps, attributes, shortcut/link/reparse targets when present, and named streams when present. Remote/cloud plugins can expose their own metadata through the same dialog. `Ctrl+C` copies the full property text; `Esc` closes the dialog.

## Clipboard copy/paste (Windows Explorer format)

Folder view supports a basic Explorer-style clipboard for **Windows paths**:

- `Ctrl+C`: copy selection to the clipboard as `CF_HDROP`
- `Ctrl+X`: cut selection to the clipboard as `CF_HDROP` with the Explorer move drop effect
- `Ctrl+V`: paste into the current folder. A copied selection starts Copy, and a cut selection starts Move.
- **Paste Shortcut**: create `.lnk` shortcuts in the current local folder for file paths on the clipboard, using unique shortcut names

Limitations:

- Clipboard Copy and Cut are available for Windows paths in the built-in local filesystem. On other providers these shortcuts leave the current clipboard intact. Paste Shortcut also requires a local destination.
- Clipboard paste queues a File Operations task. Destination conflicts use the same inline questions as F5 and F6. If the clipboard changes before a cut selection's Move can start, the files stay in place and RedSalamander keeps the newer clipboard contents. If you cancel before the clipboard is used, you can paste the same Cut selection again once the task has stopped.

## Change attributes

Use `Ctrl+F8` for the selected files or folders. Enable **Include subdirectories** to
apply changes below the selected folders. **Cancel** on the File Operations card stops
further changes. Items already updated stay changed. If nothing changes, the command
finishes quietly. Check the named file if the task reports a read-only restoration failure.

## Creating files from ShellNew templates

Files -> New lists Windows ShellNew templates for local folders. Template entries prompt for a new file name, create the file from the selected `NullFile`, `Data`, or `FileName` template, refresh the pane, and focus the created item when it is visible. ShellNew command templates are not invoked by this safe path.

## ZIP Pack / Unpack

When replacing an existing extracted file, Unpack keeps a competing change and reports a conflict.

**Delete archive after unpacking** requires separate permanent-delete approval and a surviving file for every payload. RedSalamander keeps the selected archives if the mask excludes a file, an archive produces no files, a conflict skips an entry, or a later extraction overwrites an earlier result. It also keeps the archives if it cannot verify and hold all the outputs through cleanup, including operations with more than 4,096 output files. If recovery copies remain, the pane shows their paths.

Use **Files -> Pack** (`Alt+F5`) and choose ZIP or 7z for the selected local files and folders. Pack uses the focused item when nothing is selected. Use **Files -> Unpack** (`Alt+F6`) on a focused or selected ZIP archive to extract it to a destination folder.

After you confirm the options, Pack runs in File Operations. You can keep using the panes while Pack creates the archive. Cancel before publication keeps the previous archive and the sources. Pack preserves selected empty directories and reports the created archive. The ZIP format writes deterministic stored entries without compression. If publication fails, the previous file stays intact. If the archive omits any selected item or child, Pack keeps the originals and explains why, even when **Delete files from disk after packing to archive** is selected. When you approve Delete after for regular files, Pack checks the approved versions while reading and holds off content writes during each read. If a source changed before the read or a writer already has it open, Pack keeps the source files and any previous archive. After publication, Pack checks the source versions again before cleanup and keeps changed files. For a selection that includes a folder, Pack checks the full tree before it asks whether to delete the originals. Cancel at that question keeps the sources and any previous archive. Pack checks the tree again after it publishes the archive. A changed tree or a read-only item stops cleanup and leaves the archive available. If Pack cannot prove the tree before asking, it keeps the originals and reports that in the pane. Unpack also appears in File Operations while it runs. Cancel keeps entries already extracted and leaves the original archives in place. Unpack validates archive entry paths before writing so unsafe absolute, parent-relative, drive-qualified, or alternate-stream paths are rejected. If **Skip existing files** leaves requested entries unextracted, RedSalamander keeps the selected archives and explains why, even when **Delete archive after unpacking** is selected. With approved Delete after, Unpack checks the selected archive version before reading and holds off content writes while reading it. A busy or changed archive stays in place. If an archive changes after extraction, the cleanup check keeps it and reports the change in File Operations. When a regular source file may be left over from an interrupted transfer, the Pack or Unpack Delete after confirmation also explains that risk.

## Drag & drop

- Dragging items **between panes** queues a task and uses the same progress UI as `F5`/`F6`.
- Dragging to external apps (Explorer, editors, …) uses standard Windows drop formats when possible.
