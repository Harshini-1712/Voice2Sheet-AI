# Voice2Sheet verification checklist

## Natural English requests

Add your Gemini API key as GEMINI_API_KEY in .env beside app.py, then restart the server. The app displays whether a key is configured. A configured key must also have access to the model in GEMINI_MODEL. Voice recognition and typed input both feed the same command handler.

- [ ] Ask “Could you locate person number one and tell me only their January sales?” Check that the selected record and field are correct.
- [ ] Ask “Find the entry for Ravi”, then “Just what he sold in the first month, please.” Check that the follow-up uses the matched record.
- [ ] Ask “Could you put four hundred and twenty in D2 for me?” Confirm the proposed edit and check D2.
- [ ] Ask “Add the numbers from C2 through C10 and put the total in C11.” Confirm and check the formula.
- [ ] Ask “Put that total somewhere.” Check that the assistant asks where to put it.
- [ ] Ask “How many people work in IT?” Check the category count against the Department column.

The complete sentence, recent conversation, sheet names, headers, and search context now reach Gemini before the built-in keyword parser. The assistant maps requests to supported spreadsheet operations and asks for missing details. Requests involving several operations may require a follow-up.

Syntax checks, three extraction tests, and two isolated route checks with a mocked AI provider passed during preparation. Full workbook tests and live AI interpretation remain unverified because this environment could not install the required dependencies and no live API key was configured.

## Workbook workflow

Use a workbook with more than 100 rows, columns beyond Z, and at least two sheets. Put ID, January Sales, February Sales, and Department columns on the Sales sheet. Give ID 1 a known January value.

- [ ] Upload the workbook. Use **Next rows** to reach the final row, scroll sideways to the final column, and check their values against Excel.
- [ ] Search for a name, then try **Find number 1** and **Find number one**. The assistant should name the matching sheet and ask which fields you want.
- [ ] Say or type **Jan month oda sales matum**. The result should show January Sales for the matching record without showing February Sales. Select **Back to worksheet** to return to the sheet.
- [ ] Type **Could you put 420 in cell D2?** Then try an equivalent voice request for a different cell. Check the worksheet preview and confirm any requested change.
- [ ] With a valid Gemini key, try a paraphrase outside the examples. If Gemini is unavailable, try a standard local command such as **Put 420 in D2**.
- [ ] Switch to a second sheet and edit D2 there. Switch back and confirm each sheet kept its own value.
- [ ] Close and reopen the browser. Then stop and restart the app from the same project folder. Check that the active sheet, edited cells, and command history survive both.
- [ ] Use **Rename sheet** or type **Rename sheet Sales to Monthly Sales**. Check the tab name and downloaded workbook.
- [ ] Use **Count category**, then enter **Count records in Department = IT**. Compare the result with the workbook.
- [ ] Create a bar chart from a range with headers and two columns, such as **Create a bar chart from A1:B20**. Check the chart panel, the displayed data, and the chart in the downloaded workbook.
- [ ] Open **Available actions and example phrases** in the sidebar and check that the examples are visible.

The app listens at http://localhost:5000 when started with python app.py. Use the same project folder between runs. Gemini requires a valid GEMINI_API_KEY in .env. The project retains a single local workspace, and uploading another workbook makes that workbook active.
