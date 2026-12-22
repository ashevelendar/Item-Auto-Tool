# SharePoint AX Item Code Write-back

This feature writes newly assigned AX Item Codes back to the original SharePoint detail list rows.

## Matching and update rules

- Finished Goods items are matched in `Item Request - FG`.
- Raw Material and Packaging items are matched in `Item Request - RMPKG`.
- The match is the exact `Sys 21 Item Code`.
- The value written is the assigned six-digit `NewAXItemCode`, into `AX Item Code`.
- A SharePoint row whose `AX Item Code` is already populated is **Skipped**. It is not overwritten, and the worker continues with the next queue item.
- No match or more than one match is marked **Failed**, with a reason recorded in the queue. No ambiguous row is updated.
- Existing AX release rows are excluded from the queue.

## Files

- `modSharePointAXWriteback.bas`: creates the queue table, queues new codes, launches the worker, performs write-back, and exposes queue status/retry helpers.
- `Form_Main.cls`: updated `ButtonUpAxId_Click` to queue the SharePoint write-back after successful AX code assignment. The full-process completion message reports the queue/worker result.

## How it runs

The main Access session creates `tblSharePointAXUpdateQueue` locally. It then writes a small Windows Script Host script into the current user's TEMP folder and launches a separate, hidden Access instance against the same front-end database.

The secondary Access instance processes that batch. This keeps slow SharePoint-linked-table writes out of the main Access process, so the main session can continue with Description Update and Export.

No extra Access form is required. The worker runs in its own hidden Access instance rather than a Timer event in the main UI.

## Installation

1. Back up the Access front-end file.
2. In the VBA editor, use **File > Import File** and import `modSharePointAXWriteback.bas`.
3. Apply the updated `ButtonUpAxId_Click` procedure from `Form_Main.cls` to the existing Main form module. Do not import the exported `Form_Main.cls` as a separate ordinary class module. The required integration is:
   - Clear `SPAX_LastQueueMessage` at the start of the click procedure.
   - Declare `sharePointWritebackStarted As Boolean`.
   - In the **new-item branch only**, after `NewAXItemCodeCheck` has passed and the `LastItemUpdate` update succeeds, call `sharePointWritebackStarted = SPAX_QueueAndLaunch()`. Do not add this to the earlier Item Release branch, which exits before new codes are assigned.
   - Include `SPAX_LastQueueMessage` in the completion message.
4. Compile the VBA project (**Debug > Compile**).
5. Test with a small validated batch before using it for a normal production batch.

The queue table `tblSharePointAXUpdateQueue` is created automatically on the first run. The worker script is also generated automatically in the user's TEMP folder.

## Monitoring and recovery

Run these public procedures from the Immediate Window (Ctrl+G) or assign them to buttons if useful:

- `SPAX_ShowQueueStatus`: shows counts for Pending, Processing, Completed, Skipped and Failed.
- `SPAX_RetryPendingWritebacks`: launches workers for batches that still contain Pending rows.
- `SPAX_ResetInterruptedWritebacks`: after confirming that no worker is running, asks for confirmation, resets rows left in Processing to Pending, and relaunches them. Do not use this while a worker may still be running.

The queue table contains the item-level outcome, worker claim and error text. It is retained as a local audit log; it is not automatically cleared. A worker claims a batch before processing so a second worker cannot claim the same pending rows.

## Operational requirements and limitations

- The Access front-end must be saved to a normal local or network path and opened in shared mode, not exclusively.
- Microsoft Access and Windows Script Host must be available to the signed-in Windows user.
- The linked tables must be named exactly `Item Request - FG` and `Item Request - RMPKG`, with the fields `Sys 21 Item Code` and `AX Item Code`.
- The worker opens another instance of the same front-end. This should be tested in a copy of the database first, because the actual SharePoint connector, Access startup configuration, corporate Windows Script Host policy, and multi-instance file-lock behaviour are environment-specific.
- A worker launch means the batch was handed to the background process, not that all SharePoint rows have completed. Check the queue table for the final outcomes.
