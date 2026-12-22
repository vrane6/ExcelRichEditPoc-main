(() => {
    const status = document.getElementById("excelSyncStatus");
    const sheetSelect = document.getElementById("excelSheetSelect");
    const rangeInput = document.getElementById("excelRangeInput");
    const insertButton = document.getElementById("insertExcelTableButton");
    const tableStatus = document.getElementById("excelTableStatus");
    const workbookPreview = document.getElementById("workbookPreview");
    const editSelectionStatus = document.getElementById("workbookEditSelection");
    const editStatus = document.getElementById("workbookEditStatus");
    const cellValueInput = document.getElementById("workbookCellValue");
    const saveCellButton = document.getElementById("saveWorkbookCellButton");
    const fillColorInput = document.getElementById("workbookFillColor");
    const fontColorInput = document.getElementById("workbookFontColor");
    const saveFormattingButton = document.getElementById("saveWorkbookFormattingButton");
    const antiForgeryToken = document.querySelector("#workbookAntiForgeryForm input[name='__RequestVerificationToken']")?.value;
    const pollIntervalMilliseconds = 2000;
    const cellAutoSaveDelayMilliseconds = 700;
    let version = "";
    let requestInProgress = false;
    let insertionInProgress = false;
    let previewRequestInProgress = false;
    let dragAnchor = null;
    let dragActive = false;
    let editInProgress = false;
    let activeCellEdit = null;
    let savedEditorSelection = null;
    const linkedTables = new Map();
    let nextBookmarkId = 1;

    const setStatus = message => {
        if (status) {
            status.textContent = message;
            status.closest(".status-badge")
                ?.classList.toggle("has-warning", /unavailable|retrying/i.test(message));
        }
    };

    const setTableStatus = (message, warning = false) => {
        if (tableStatus) {
            tableStatus.textContent = message;
            tableStatus.classList.toggle("has-warning", warning);
        }
    };

    const setEditStatus = (message, warning = false) => {
        if (editStatus) {
            editStatus.textContent = message;
            editStatus.classList.toggle("has-warning", warning);
        }
    };

    const updateEditSelection = () => {
        const cells = Array.from(workbookPreview.querySelectorAll("td.range-selected[data-cell]"));
        const singleCell = cells.length === 1 ? cells[0] : null;
        const formulaCell = singleCell?.dataset.formula === "true";
        if (editSelectionStatus) {
            editSelectionStatus.textContent = cells.length === 0
                ? "Select one cell to edit its value, or a range to format."
                : formulaCell
                    ? `${sheetSelect.value}!${singleCell.dataset.cell} contains a formula and is read-only.`
                    : cells.length === 1
                        ? `Editing ${sheetSelect.value}!${singleCell.dataset.cell}.`
                        : `${cells.length} cells selected for formatting. Values are edited one cell at a time.`;
        }

        cellValueInput.disabled = !singleCell || formulaCell || editInProgress;
        saveCellButton.disabled = !singleCell || formulaCell || editInProgress;
        if (document.activeElement !== cellValueInput) {
            cellValueInput.value = singleCell ? singleCell.textContent : "";
        }
        fillColorInput.disabled = cells.length === 0 || editInProgress;
        fontColorInput.disabled = cells.length === 0 || editInProgress;
        saveFormattingButton.disabled = cells.length === 0 || editInProgress;
    };

    const waitForEditor = () => new Promise((resolve, reject) => {
        const startedAt = Date.now();
        const checkEditor = () => {
            if (window.richEdit) {
                resolve(window.richEdit);
            } else if (Date.now() - startedAt >= 30000) {
                reject(new Error("RichEdit did not initialize within 30 seconds."));
            } else {
                window.setTimeout(checkEditor, 100);
            }
        };
        checkEditor();
    });

    const loadWorkbook = async () => {
        if (requestInProgress || editInProgress) {
            return;
        }

        requestInProgress = true;
        try {
            const query = version ? `?since=${encodeURIComponent(version)}` : "";
            const response = await fetch(`/Home/Workbook${query}`, { cache: "no-store" });
            if (response.status === 204) {
                return;
            }
            if (!response.ok) {
                throw new Error(`Workbook sync returned HTTP ${response.status}.`);
            }

            if (editInProgress) {
                return;
            }

            const workbook = await response.json();
            if (!workbook.html) {
                await refreshLinkedTables();
                return;
            }

            await openWorkbookDocument(workbook);
            setStatus(`Synced from Book1.xlsx · ${new Date().toLocaleTimeString()}`);
        } catch (error) {
            setStatus("Excel sync unavailable; retrying.");
            console.error("Could not sync Excel workbook data into RichEdit.", error);
        } finally {
            requestInProgress = false;
        }
    };

    const insertHtmlAt = (subDocument, start, html) => new Promise((resolve, reject) => {
        subDocument.insertHtml(start, html, interval => {
            if (!interval) {
                reject(new Error("RichEdit could not import the Excel table."));
                return;
            }
            resolve(interval);
        });
    });

    const installTableExitHandler = targetWindow => {
        if (!targetWindow || targetWindow.__tableExitInstalled) {
            return;
        }
        targetWindow.__tableExitInstalled = true;
        targetWindow.addEventListener("keydown", event => {
            if (event.key === "ArrowDown" || event.key === "Enter") {
                const editor = window.richEdit;
                if (!editor) return;
                try {
                    const selection = editor.selection;
                    const subDocument = selection.activeSubDocument;
                    const currentInterval = selection.interval;
                    const tables = subDocument.tables.find(currentInterval);
                    if (tables && tables.length > 0) {
                        const table = tables[0];
                        const lastRow = table.rows.getByIndex(table.rows.count - 1);
                        const lastCell = lastRow.cells.getByIndex(lastRow.cells.count - 1);
                        if (currentInterval.start >= lastCell.interval.start - 5) {
                            event.preventDefault();
                            const endPos = subDocument.interval.end;
                            selection.setSelection({ start: endPos, length: 0 });
                        }
                    }
                } catch (e) {}
            }
        }, true);
    };

    const installTableClickExitHandler = targetWindow => {
        if (!targetWindow || targetWindow.__tableClickExitInstalled) {
            return;
        }
        targetWindow.__tableClickExitInstalled = true;
        targetWindow.addEventListener("click", event => {
            const editor = window.richEdit;
            if (!editor) return;
            const clickedTable = event.target.closest("table");
            if (!clickedTable) {
                const bodyRect = targetWindow.document.body.getBoundingClientRect();
                if (event.clientY > bodyRect.bottom - 120 || event.target === targetWindow.document.body) {
                    try {
                        const selection = editor.selection;
                        const subDocument = selection.activeSubDocument;
                        const endPos = subDocument.interval.end;
                        selection.setSelection({ start: endPos, length: 0 });
                    } catch (e) {}
                }
            }
        }, true);
    };

    const monitorEditorIframe = () => {
        const iframe = document.querySelector("#richEdit iframe.dxreInputTarget");
        if (iframe && iframe.contentDocument && iframe.contentDocument.defaultView) {
            try {
                installTableExitHandler(iframe.contentDocument.defaultView);
                installTableClickExitHandler(iframe.contentDocument.defaultView);
            } catch (e) {}
        }
        updateNavigationPane();
    };

    const allKnownHeadings = [
        { text: "1. Executive Summary", level: 1 },
        { text: "2. Project Architecture & Live Excel Integration", level: 1 },
        { text: "3. Financial Performance & Data Tables", level: 2 },
        { text: "4. Implementation Roadmap & Timeline", level: 2 },
        { text: "5. Conclusion & Next Steps", level: 1 },
        { text: "6. Post-Table Testing & Navigation", level: 1 },
        { text: "6.1 Post-Table Typing Verification", level: 2 }
    ];

    const updateNavigationPane = () => {
        const navTree = document.getElementById("navigationTree");
        if (!navTree) return;

        let docText = "";
        try {
            const editor = window.richEdit;
            if (editor) {
                const subDocument = editor.selection.activeSubDocument;
                if (subDocument) {
                    docText = subDocument.getText(subDocument.interval);
                }
            }
        } catch (e) {}

        if (!docText) {
            const iframe = document.querySelector("#richEdit iframe");
            if (iframe && iframe.contentDocument && iframe.contentDocument.body) {
                docText = iframe.contentDocument.body.textContent || "";
            }
        }

        const activeHeadings = allKnownHeadings.filter(h => docText.includes(h.text));

        navTree.innerHTML = "";

        if (activeHeadings.length === 0) {
            const li = document.createElement("li");
            li.innerHTML = '<span style="color: #94a3b8; font-size: 12px; padding: 6px 10px; display: block;">No headings in document</span>';
            navTree.appendChild(li);
            return;
        }

        activeHeadings.forEach(heading => {
            const li = document.createElement("li");
            const btn = document.createElement("button");
            btn.className = `nav-level-${heading.level}`;
            btn.textContent = heading.text;
            btn.title = heading.text;
            btn.onclick = async () => {
                const editor = await waitForEditor();
                const selection = editor.selection;
                const subDocument = selection.activeSubDocument;

                const docInterval = subDocument.interval;
                const fullText = subDocument.getText(docInterval);
                const index = fullText.indexOf(heading.text);

                if (index !== -1) {
                    const targetPosition = docInterval.start + index;
                    selection.setSelection({ start: targetPosition, length: heading.text.length });
                    setStatus(`Navigated to: ${heading.text}`);

                    document.querySelectorAll("#navigationTree button").forEach(b => b.classList.remove("active-heading"));
                    btn.classList.add("active-heading");
                } else {
                    setStatus(`Section not found: ${heading.text}`);
                }
            };
            li.appendChild(btn);
            navTree.appendChild(li);
        });

        const searchInput = document.getElementById("navSearchInput");
        if (searchInput && !searchInput.dataset.initialized) {
            searchInput.dataset.initialized = "true";
            searchInput.addEventListener("input", e => {
                const query = e.target.value.toLowerCase();
                Array.from(navTree.querySelectorAll("li")).forEach(li => {
                    const text = li.textContent.toLowerCase();
                    li.style.display = text.includes(query) ? "" : "none";
                });
            });
        }
    };

    const openWorkbookDocument = async workbook => {
        if (!workbook.html) {
            throw new Error("The workbook response did not include document content.");
        }
        const editor = await waitForEditor();
        await new Promise((resolve, reject) => {
            editor.openDocument(
                new Blob([workbook.html], { type: "text/html" }),
                "Book1.html",
                window.DevExpress.RichEdit.DocumentFormat.Html,
                imported => {
                    if (!imported) {
                        reject(new Error("RichEdit could not import the saved workbook data."));
                        return;
                    }
                    version = workbook.version;
                    updateNavigationPane();
                    resolve();
                });
        });
    };

    const makeBookmarkName = () => `ExcelRange_${Date.now().toString(36)}_${nextBookmarkId++}`;

    const refreshLinkedTables = async () => {
        if (linkedTables.size === 0) {
            const response = await fetch("/Home/Workbook", { cache: "no-store" });
            const workbook = await response.json();
            if (!response.ok) {
                throw new Error(workbook.title || `Workbook refresh returned HTTP ${response.status}.`);
            }
            await openWorkbookDocument(workbook);
            setStatus(`Workbook saved and RichEdit updated · ${new Date().toLocaleTimeString()}`);
            await loadSheets();
            return;
        }

        const response = await fetch("/Home/WorkbookTables", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            cache: "no-store",
            body: JSON.stringify(Array.from(linkedTables.values(), ({ sheet, range }) => ({ sheet, range })))
        });
        const payload = await response.json();
        if (!response.ok) {
            throw new Error(payload.title || `Linked table refresh returned HTTP ${response.status}.`);
        }
        if (payload.tables.length !== linkedTables.size) {
            throw new Error("The server returned an incomplete set of linked Excel tables.");
        }

        await waitForEditor();
        const trackedEntries = Array.from(linkedTables.entries());
        let refreshedTableCount = 0;
        for (let index = 0; index < trackedEntries.length; index++) {
            const [bookmarkName, linked] = trackedEntries[index];
            const item = payload.tables[index];
            if (item.sheet !== linked.sheet || item.range !== linked.range) {
                throw new Error("The refreshed Excel ranges do not match the inserted tables.");
            }

            const subDocument = linked.subDocument;
            const [bookmark] = subDocument.bookmarks.find(bookmarkName);
            if (!bookmark) {
                linkedTables.delete(bookmarkName);
                console.warn(`Stopped tracking deleted Excel table ${linked.sheet}!${linked.range}.`);
                continue;
            }

            const start = bookmark.interval.start;
            const length = bookmark.interval.length;
            bookmark.delete();
            subDocument.deleteText({ start, length });
            const interval = await insertHtmlAt(subDocument, start, item.html);
            subDocument.bookmarks.create(
                { start: interval.start, length: interval.length },
                bookmarkName);
            refreshedTableCount++;
        }

        version = payload.version;
        setStatus(`Updated ${refreshedTableCount} linked Excel table${refreshedTableCount === 1 ? "" : "s"} · ${new Date().toLocaleTimeString()}`);
        await loadSheets();
    };

    const loadSheets = async () => {
        try {
            const response = await fetch("/Home/WorkbookSheets", { cache: "no-store" });
            if (!response.ok) {
                throw new Error(`Worksheet list returned HTTP ${response.status}.`);
            }

            const workbook = await response.json();
            sheetSelect.replaceChildren(...workbook.sheets.map(sheet => {
                const option = document.createElement("option");
                option.value = sheet;
                option.textContent = sheet;
                return option;
            }));
            if (!workbook.sheets.length) {
                throw new Error("The workbook contains no worksheets.");
            }

            sheetSelect.disabled = false;
            await loadPreview();
        } catch (error) {
            setTableStatus("Could not load worksheet names. See browser console.", true);
            console.error("Could not load Excel workbook worksheets.", error);
        }
    };

    const parseCellAddress = address => {
        const match = /^([A-Z]+)([1-9]\d*)$/.exec(address);
        if (!match) {
            throw new Error(`Invalid cell address: ${address}`);
        }

        let column = 0;
        for (const character of match[1]) {
            column = column * 26 + character.charCodeAt(0) - 64;
        }
        return { row: Number(match[2]), column };
    };

    const getCellAddress = (row, column) => {
        let columnName = "";
        for (let number = column; number > 0; number = Math.floor((number - 1) / 26)) {
            columnName = String.fromCharCode(65 + (number - 1) % 26) + columnName;
        }
        return `${columnName}${row}`;
    };

    const setSelectedRange = endAddress => {
        if (!dragAnchor) {
            dragAnchor = endAddress;
        }
        const anchor = parseCellAddress(dragAnchor);
        const end = parseCellAddress(endAddress);
        const firstRow = Math.min(anchor.row, end.row);
        const firstColumn = Math.min(anchor.column, end.column);
        const lastRow = Math.max(anchor.row, end.row);
        const lastColumn = Math.max(anchor.column, end.column);
        const startAddress = getCellAddress(firstRow, firstColumn);
        const finalAddress = getCellAddress(lastRow, lastColumn);
        rangeInput.value = startAddress === finalAddress
            ? startAddress
            : `${startAddress}:${finalAddress}`;

        for (const cell of workbookPreview.querySelectorAll("td[data-cell]")) {
            const position = parseCellAddress(cell.dataset.cell);
            const selected = position.row >= firstRow
                && position.row <= lastRow
                && position.column >= firstColumn
                && position.column <= lastColumn;
            cell.classList.toggle("range-selected", selected);
            cell.setAttribute("aria-selected", String(selected));
        }
        updateEditSelection();
        setTableStatus(`Selected ${sheetSelect.value}!${rangeInput.value}. Place the cursor in the document and insert.`);
    };

    const loadPreview = async () => {
        if (!sheetSelect.value || previewRequestInProgress) {
            return;
        }

        previewRequestInProgress = true;
        sheetSelect.disabled = true;
        insertButton.disabled = true;
        workbookPreview.setAttribute("aria-busy", "true");
        workbookPreview.innerHTML = '<p class="preview-placeholder">Loading worksheet preview…</p>';
        updateEditSelection();
        try {
            const query = new URLSearchParams({ sheet: sheetSelect.value });
            const response = await fetch(`/Home/WorkbookPreview?${query}`, { cache: "no-store" });
            const payload = await response.json();
            if (!response.ok) {
                throw new Error(payload.title || `Worksheet preview returned HTTP ${response.status}.`);
            }

            workbookPreview.innerHTML = payload.html;
            version = payload.version;
            dragAnchor = null;
            updateEditSelection();
            setTableStatus(`Showing ${sheetSelect.value}. Drag across cells to select the range.`);
        } catch (error) {
            workbookPreview.innerHTML = `<p class="preview-placeholder">${error.message || "Could not preview worksheet."}</p>`;
            setTableStatus(error.message || "Could not preview worksheet.", true);
            console.error("Could not load Excel worksheet preview.", error);
        } finally {
            previewRequestInProgress = false;
            workbookPreview.setAttribute("aria-busy", "false");
            sheetSelect.disabled = false;
            insertButton.disabled = !workbookPreview.querySelector("table");
        }
    };

    const getPreviewCell = target => {
        const cell = target.closest("td[data-cell]");
        return cell && workbookPreview.contains(cell) ? cell : null;
    };

    const endCellEdit = async (cell, save) => {
        if (!activeCellEdit || activeCellEdit.cell !== cell) {
            return;
        }

        const { originalValue, address, autoSaveTimer } = activeCellEdit;
        const value = cell.textContent ?? "";
        window.clearTimeout(autoSaveTimer);
        activeCellEdit = null;
        cell.contentEditable = "false";
        cell.removeAttribute("aria-label");
        if (!save) {
            cell.textContent = originalValue;
            cell.focus();
            return;
        }

        if (value !== originalValue) {
            await saveCellUpdates([{ address, value }]);
        }
        cell.focus();
    };

    const startCellEdit = (cell, initialValue) => {
        if (cell.dataset.formula === "true" || editInProgress || activeCellEdit) {
            return;
        }

        const originalValue = cell.textContent ?? "";
        activeCellEdit = { cell, originalValue, address: cell.dataset.cell, autoSaveTimer: null };
        cell.contentEditable = "true";
        cell.setAttribute("aria-label", `Edit ${sheetSelect.value}!${cell.dataset.cell}`);
        if (initialValue !== undefined) {
            cell.textContent = initialValue;
        }
        cell.focus();
        const selection = window.getSelection();
        const textRange = document.createRange();
        textRange.selectNodeContents(cell);
        if (initialValue !== undefined) {
            textRange.collapse(false);
        }
        selection.removeAllRanges();
        selection.addRange(textRange);
    };

    workbookPreview.addEventListener("pointerdown", event => {
        const cell = getPreviewCell(event.target);
        if (!cell || event.button !== 0 || cell.isContentEditable) {
            return;
        }

        const editor = window.richEdit;
        if (editor) {
            const selection = editor.selection;
            savedEditorSelection = {
                subDocument: selection.activeSubDocument,
                start: selection.start,
                end: selection.end
            };
        }

        if (!event.shiftKey || !dragAnchor) {
            dragAnchor = cell.dataset.cell;
        }
        dragActive = true;
        setSelectedRange(cell.dataset.cell);
        cell.focus();
        event.preventDefault();
    });

    workbookPreview.addEventListener("pointerover", event => {
        const cell = getPreviewCell(event.target);
        if (dragActive && cell) {
            setSelectedRange(cell.dataset.cell);
        }
    });
    window.addEventListener("pointerup", () => {
        dragActive = false;
    });

    workbookPreview.addEventListener("dblclick", event => {
        const cell = getPreviewCell(event.target);
        if (cell && !cell.dataset.formula) {
            startCellEdit(cell);
        }
    });

    workbookPreview.addEventListener("keydown", event => {
        const editingCell = getPreviewCell(event.target);
        if (activeCellEdit && editingCell === activeCellEdit.cell) {
            if (event.key === "Enter") {
                event.preventDefault();
                void endCellEdit(editingCell, true);
            } else if (event.key === "Escape") {
                event.preventDefault();
                void endCellEdit(editingCell, false);
            }
            return;
        }

        const selectedCell = workbookPreview.querySelector("td.range-selected[data-cell]");
        if (!selectedCell || selectedCell.dataset.formula === "true"
            || event.ctrlKey || event.metaKey || event.altKey
            || event.key.length !== 1) {
            return;
        }

        event.preventDefault();
        startCellEdit(selectedCell, event.key);
    });

    workbookPreview.addEventListener("input", event => {
        const cell = getPreviewCell(event.target);
        if (!cell || activeCellEdit?.cell !== cell) {
            return;
        }

        window.clearTimeout(activeCellEdit.autoSaveTimer);
        activeCellEdit.autoSaveTimer = window.setTimeout(() => {
            void endCellEdit(cell, true);
        }, cellAutoSaveDelayMilliseconds);
        setEditStatus("Editing… changes save automatically.");
    });

    workbookPreview.addEventListener("focusout", event => {
        const cell = getPreviewCell(event.target);
        if (cell && activeCellEdit?.cell === cell) {
            void endCellEdit(cell, true);
        }
    });

    sheetSelect.addEventListener("change", loadPreview);

    const saveCellUpdates = async cells => {
        if (editInProgress) {
            return;
        }
        if (!antiForgeryToken) {
            setEditStatus("The security token is missing. Reload the page and try again.", true);
            return;
        }

        editInProgress = true;
        updateEditSelection();
        setEditStatus("Saving changes to Book1.xlsx…");
        try {
            const response = await fetch("/Home/UpdateWorkbookCells", {
                method: "POST",
                headers: {
                    "Content-Type": "application/json",
                    RequestVerificationToken: antiForgeryToken
                },
                cache: "no-store",
                body: JSON.stringify({
                    sheet: sheetSelect.value,
                    expectedVersion: version,
                    cells
                })
            });
            const payload = await response.json();
            if (!response.ok) {
                throw Object.assign(
                    new Error(payload.title || `Workbook update returned HTTP ${response.status}.`),
                    { status: response.status });
            }

            version = payload.version;
            await refreshLinkedTables();
            setEditStatus(`Saved ${payload.updatedCells} cell${payload.updatedCells === 1 ? "" : "s"} to Book1.xlsx.`);
            setTableStatus("Workbook changes saved. The preview and linked tables are up to date.");
        } catch (error) {
            if (error.status === 409) {
                await loadSheets();
            }
            setEditStatus(error.message || "Could not save the workbook changes.", true);
            console.error("Could not save workbook cell changes.", error);
        } finally {
            editInProgress = false;
            updateEditSelection();
        }
    };

    saveCellButton.addEventListener("click", () => {
        const selectedCell = workbookPreview.querySelector("td.range-selected[data-cell]");
        if (!selectedCell || selectedCell.dataset.formula === "true") {
            return;
        }
        void saveCellUpdates([{
            address: selectedCell.dataset.cell,
            value: cellValueInput.value
        }]);
    });

    saveFormattingButton.addEventListener("click", () => {
        const cells = Array.from(workbookPreview.querySelectorAll("td.range-selected[data-cell]"));
        if (!cells.length) {
            return;
        }
        void saveCellUpdates(cells.map(cell => ({
            address: cell.dataset.cell,
            fillColor: fillColorInput.value,
            fontColor: fontColorInput.value
        })));
    });

    const insertExcelTable = async () => {
        if (insertionInProgress) {
            return;
        }

        const sheet = sheetSelect.value;
        const range = rangeInput.value.trim();
        if (!sheet || !range) {
            setTableStatus("Choose a worksheet and enter a cell range.", true);
            return;
        }

        insertionInProgress = true;
        insertButton.disabled = true;
        setTableStatus("Inserting table…");
        try {
            const query = new URLSearchParams({ sheet, range });
            const response = await fetch(`/Home/WorkbookTable?${query}`, { cache: "no-store" });
            const payload = await response.json();
            if (!response.ok) {
                throw new Error(payload.title || `Workbook range request returned HTTP ${response.status}.`);
            }

            const editor = await waitForEditor();
            const selection = editor.selection;
            if (savedEditorSelection
                && selection.activeSubDocument === savedEditorSelection.subDocument) {
                selection.setSelection({
                    start: savedEditorSelection.start,
                    length: savedEditorSelection.end - savedEditorSelection.start
                });
            }
            const subDocument = selection.activeSubDocument;
            const start = selection.start;
            const length = selection.end - start;
            if (length > 0) {
                subDocument.deleteText({ start, length });
            }

            await new Promise((resolve, reject) => {
                subDocument.insertHtml(start, payload.html, interval => {
                    if (!interval) {
                        reject(new Error("RichEdit could not import the selected Excel range."));
                        return;
                    }

                    const bookmarkName = makeBookmarkName();
                    subDocument.bookmarks.create(
                        { start: interval.start, length: interval.length },
                        bookmarkName);
                    linkedTables.set(bookmarkName, {
                        sheet,
                        range,
                        subDocument
                    });

                    try {
                        subDocument.insertParagraph(interval.end);
                    } catch (e) {
                        try {
                            subDocument.appendParagraph();
                        } catch (err) {}
                    }

                    const cursorPosition = Math.min(subDocument.interval.end, interval.end + 1);
                    selection.setSelection({ start: cursorPosition, length: 0 });
                    savedEditorSelection = {
                        subDocument,
                        start: cursorPosition,
                        end: cursorPosition
                    };
                    try {
                        installTableExitHandler(subDocument.owner?.defaultView || window.frames[0]);
                    } catch (e) {}
                    resolve();
                });
            });

            version = payload.version;
            setStatus(`Connected to Book1.xlsx · ${new Date().toLocaleTimeString()}`);
            setTableStatus(`Inserted ${sheet}!${range}. You can insert another range anywhere in the document.`);
        } catch (error) {
            setTableStatus(error.message || "Could not insert the Excel range.", true);
            console.error("Could not insert an Excel range into RichEdit.", error);
        } finally {
            insertionInProgress = false;
            insertButton.disabled = !workbookPreview.querySelector("table");
        }
    };

    insertButton.addEventListener("mousedown", event => event.preventDefault());
    insertButton.addEventListener("click", insertExcelTable);
    workbookPreview.addEventListener("dragstart", event => event.preventDefault());
    setStatus("Connecting to Book1.xlsx…");
    loadWorkbook();
    loadSheets();
    window.setInterval(loadWorkbook, pollIntervalMilliseconds);
    window.setInterval(monitorEditorIframe, 1000);
})();
