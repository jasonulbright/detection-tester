# Import a manifest

**Import Stage Manifest...** fills the clause from the `Detection` block of a `stage-manifest.json` file.

## What it does

The tool reads the file, picks the type of the detection and fills the fields. A manifest with a connector and clauses becomes a Compound detection. The tool does not run the test until you select **Test Detection**.

## When to use it

Use it to test the detection of a package that Application Packager staged.

## Requirements

A JSON file with a `Detection` block.

## Steps

### Import a manifest

1. Select **Import Stage Manifest...**. The Open dialog is titled **Import Stage Manifest**.
2. Select the file and select **Open**.
3. If the manifest has script text, the dialog `Imported Script` shows the full text of each script. Read it and select **Close**.
4. Review the fields. For a single clause, they show the clause. For a Compound detection, the type is **Compound (Import-Only)**, the **Connector** shows `And` or `Or`, and the list **Clauses** shows one line for each clause.

![A Compound detection after the import](../images/import-compound.png)

Then select **Test Detection**. If the clause has an imported script that you did not confirm, the dialog `Run Imported Script` asks `Run script from imported manifest?` and shows the full text. Select **Run** to run it, or **Cancel** to stop. The tool does not ask again for the same text in the same session. A script that you change in the box is not an imported script.

The result shows **Pass** when the clauses satisfy the connector. The detail line reads, for example, `And: 2/2 clauses passed - DETECTED`.

![The result of the Compound test](../images/import-compound-run.png)

A line of the Clauses list starts with `RK:` for a registry key, `RKV:` for a registry value, `FILE:` for a file or `SCRIPT` for a script. A script line also shows the number of characters, the word `imported` and the first 60 characters.

### Import a file with no Detection block

A file with no `Detection` block does not change the fields. The result shows **Import failed** and the reason.

![The message for a file with no Detection block](../images/import-failed.png)

## Options and settings of this page

The Compound clauses cannot be edited in the window. Edit the source manifest and import it again. After **Use Selected** on a Compound history row, the clauses come back from the history.

## Limits

- The import reads only the `Detection` block.
- The tool does not read a manifest that is larger than 5 MB.
- A Compound detection is test-only. The tool cannot author one.

## Troubleshooting

| Message | Cause | Fix |
|---|---|---|
| The manifest could not be imported. Select a stage-manifest.json file with a Detection block. | The file has no `Detection` block, is not valid JSON, is larger than 5 MB, or cannot be read. | Import the `stage-manifest.json` of a staged build. Check the log for the exact reason. |

## Links

- [Create applications in Configuration Manager](https://learn.microsoft.com/intune/configmgr/apps/deploy-use/create-applications): Describes detection methods of an application.
