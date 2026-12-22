(() => {
    const attachedDocuments = new WeakSet();
    const originalAddEventListener = EventTarget.prototype.addEventListener;
    const originalRemoveEventListener = EventTarget.prototype.removeEventListener;
    const listenerWrappers = new WeakMap();

    const updatePasteStatus = message => {
        const status = document.getElementById("pasteStatusText");
        if (status) {
            status.textContent = message;
            const badge = status.closest(".status-badge");
            badge?.classList.toggle(
                "has-warning",
                /no HTML table|formats are unavailable|could not import|was not pasted|could not be installed|paste failed/i.test(message));
        }
    };

    const formattingProperties = [
        "border",
        "border-bottom",
        "border-left",
        "border-right",
        "border-top",
        "border-bottom-color",
        "border-bottom-style",
        "border-bottom-width",
        "border-left-color",
        "border-left-style",
        "border-left-width",
        "border-right-color",
        "border-right-style",
        "border-right-width",
        "border-top-color",
        "border-top-style",
        "border-top-width",
        "border-color",
        "border-style",
        "border-width",
        "color",
        "font-family",
        "font-size",
        "font-style",
        "font-weight",
        "height",
        "max-width",
        "min-width",
        "text-align",
        "text-decoration",
        "vertical-align",
        "width"
    ];

    const getSelectorSpecificity = selector => {
        const ids = (selector.match(/#[\w-]+/g) || []).length;
        const classes = (selector.match(/\.[\w-]+|\[[^\]]+\]|:(?!:)[\w-]+(?:\([^)]*\))?/g) || []).length;
        const types = (selector
            .replace(/\[[^\]]+\]/g, " ")
            .replace(/#[\w-]+|\.[\w-]+|:{1,2}[\w-]+(?:\([^)]*\))?/g, " ")
            .match(/(^|[\s>+~])[\w-]+/g) || []).length;
        return ids * 1_000_000 + classes * 1_000 + types;
    };

    const getMatchingSpecificity = (element, selectorText) => selectorText
        .split(",")
        .map(selector => selector.trim())
        .filter(selector => {
            try {
                return element.matches(selector);
            } catch (error) {
                console.debug("Skipping unsupported selector from clipboard HTML.", selector, error);
                return false;
            }
        })
        .reduce((highest, selector) => Math.max(highest, getSelectorSpecificity(selector)), -1);

    const getWinningStyleRule = (element, property, styleRules) => {
        let winner = null;

        for (const rule of styleRules) {
            const specificity = getMatchingSpecificity(element, rule.selectorText);
            const value = rule.style.getPropertyValue(property);
            if (specificity < 0 || !value) {
                continue;
            }

            const important = rule.style.getPropertyPriority(property) === "important";
            if (!winner
                || Number(important) > Number(winner.important)
                || (important === winner.important && specificity > winner.specificity)
                || (important === winner.important && specificity === winner.specificity)) {
                winner = { value, important, specificity };
            }
        }

        return winner?.value ?? "";
    };

    const getBackgroundColor = (element, styleRules) => {
        const inlineStyle = element.style;
        let color = inlineStyle.backgroundColor || inlineStyle.background;
        if (!color) {
            color = getWinningStyleRule(element, "background-color", styleRules)
                || getWinningStyleRule(element, "background", styleRules);
        }
        if (!color) {
            color = element.getAttribute("bgcolor");
        }

        if (!color) {
            return "";
        }

        const normalizedStyle = document.createElement("span").style;
        normalizedStyle.background = color;
        return normalizedStyle.backgroundColor;
    };

    const isVisibleBorder = value =>
        Boolean(value)
        && !/(?:^|\s)(?:none|hidden)(?:\s|$)/i.test(value)
        && !/(?:^|\s)0(?:\.0+)?(?:px|pt|pc|in|cm|mm|em|rem)?(?:\s|$)/i.test(value);

    const hasVisibleSourceBorders = (parsedHtml, styleRules) => {
        const tableElements = Array.from(parsedHtml.querySelectorAll("table"));
        for (const table of tableElements) {
            const borderAttribute = table.getAttribute("border");
            if (borderAttribute !== null
                && (borderAttribute.trim() === "" || Number.parseFloat(borderAttribute) > 0)) {
                return true;
            }
            if (table.getAttribute("rules")
                && table.getAttribute("rules").toLowerCase() !== "none") {
                return true;
            }
        }

        for (const element of parsedHtml.querySelectorAll("table, tr, td, th")) {
            const borderAttribute = element.getAttribute("border");
            if (borderAttribute !== null
                && (borderAttribute.trim() === "" || Number.parseFloat(borderAttribute) > 0)) {
                return true;
            }

            for (const property of [
                "border",
                "border-top",
                "border-right",
                "border-bottom",
                "border-left",
                "border-style",
                "border-top-style",
                "border-right-style",
                "border-bottom-style",
                "border-left-style"
            ]) {
                if (isVisibleBorder(getRuleProperty(element, property, styleRules))) {
                    return true;
                }
            }

            for (const property of [
                "border-width",
                "border-top-width",
                "border-right-width",
                "border-bottom-width",
                "border-left-width"
            ]) {
                const value = getRuleProperty(element, property, styleRules);
                if (value && value.split(/\s+/).some(width => {
                    const parsedWidth = Number.parseFloat(width);
                    return Number.isFinite(parsedWidth) && parsedWidth > 0;
                })) {
                    return true;
                }
            }
        }

        return false;
    };

    const removeDefaultTableBorders = (subDocument, interval) => {
        const noBorder = () => ({ style: 0, color: "#FFFFFF", width: 0 });
        const tables = subDocument.tables.find(interval);
        for (const table of tables) {
            table.borders = {
                top: noBorder(),
                right: noBorder(),
                bottom: noBorder(),
                left: noBorder(),
                insideHorizontal: noBorder(),
                insideVertical: noBorder()
            };

            for (let rowIndex = 0; rowIndex < table.rows.count; rowIndex++) {
                const row = table.rows.getByIndex(rowIndex);
                for (let cellIndex = 0; cellIndex < row.cells.count; cellIndex++) {
                    const cell = row.cells.getByIndex(cellIndex);
                    cell.borders = {
                        top: noBorder(),
                        right: noBorder(),
                        bottom: noBorder(),
                        left: noBorder()
                    };
                }
            }
        }
    };

    const normalizeColor = color => {
        const normalized = document.createElement("span");
        normalized.style.color = color;
        const value = normalized.style.color;
        const rgb = value.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
        if (rgb) {
            return `#${rgb.slice(1, 4)
                .map(channel => Number(channel).toString(16).padStart(2, "0"))
                .join("")}`.toUpperCase();
        }

        return /^#[\da-f]{3}(?:[\da-f]{3})?$/i.test(value) ? value.toUpperCase() : "";
    };

    const getCellTextColorOverrides = (parsedHtml, styleRules) =>
        Array.from(parsedHtml.querySelectorAll("table")).map(table =>
            Array.from(table.querySelectorAll("tr"))
                .filter(row => row.closest("table") === table)
                .map(row => Array.from(row.querySelectorAll("td, th"))
                    .filter(cell => cell.closest("tr") === row)
                    .map(cell => {
                        const textNodes = [];
                        const walker = parsedHtml.createTreeWalker(cell, NodeFilter.SHOW_TEXT);
                        while (walker.nextNode()) {
                            if (walker.currentNode.textContent?.trim()) {
                                textNodes.push(walker.currentNode);
                            }
                        }

                        const colors = textNodes.map(node => normalizeColor(
                            getInheritedStyleProperty(node.parentElement, "color", styleRules)));
                        if (!colors.length || colors.some(color => !color)) {
                            return "";
                        }

                        const [color, ...remainingColors] = colors;
                        return remainingColors.every(candidate => candidate === color) ? color : "";
                    })));

    const applyCellTextColors = (subDocument, interval, sourceTableColors) => {
        const importedTables = subDocument.tables.find(interval);
        let appliedColorCount = 0;

        for (let tableIndex = 0; tableIndex < sourceTableColors.length; tableIndex++) {
            const table = importedTables[tableIndex];
            if (!table) {
                console.warn("RichEdit did not create a table for an Excel HTML table.");
                continue;
            }

            const sourceRows = sourceTableColors[tableIndex];
            for (let rowIndex = 0; rowIndex < sourceRows.length; rowIndex++) {
                const row = table.rows.getByIndex(rowIndex);
                if (!row) {
                    console.warn("RichEdit did not create a row for an Excel HTML table.", rowIndex);
                    continue;
                }

                for (let cellIndex = 0; cellIndex < sourceRows[rowIndex].length; cellIndex++) {
                    const color = sourceRows[rowIndex][cellIndex];
                    const cell = row.cells.getByIndex(cellIndex);
                    if (!color || !cell) {
                        continue;
                    }

                    const cellInterval = cell.interval;
                    const textLength = Math.max(0, cellInterval.length - 1);
                    if (textLength) {
                        subDocument.setCharacterProperties(
                            { start: cellInterval.start, length: textLength },
                            { foreColor: color });
                        appliedColorCount++;
                    }
                }
            }
        }

        return appliedColorCount;
    };

    const preserveSourceTableDimensions = (subDocument, interval, sourceTables) => {
        const importedTables = subDocument.tables.find(interval);
        let preservedDimensionTableCount = 0;

        for (let tableIndex = 0; tableIndex < sourceTables.length; tableIndex++) {
            const table = importedTables[tableIndex];
            const source = sourceTables[tableIndex];
            if (!table) {
                continue;
            }

            const hasExplicitWidths = source.cellWidths.some(row =>
                row.some(width => width !== null));
            const hasExplicitHeights = source.rowHeights.some(height => height !== null);
            if (!hasExplicitWidths && !hasExplicitHeights) {
                continue;
            }

            preservedDimensionTableCount++;
            if (hasExplicitWidths) {
                table.autoFit = false;
            }

            for (let rowIndex = 0; rowIndex < source.cellWidths.length; rowIndex++) {
                const row = table.rows.getByIndex(rowIndex);
                if (!row) {
                    console.warn("RichEdit did not create a row for an Excel HTML table.", rowIndex);
                    continue;
                }

                const rowHeight = source.rowHeights[rowIndex];
                if (rowHeight !== null && rowHeight !== undefined) {
                    row.height = {
                        type: window.DevExpress.RichEdit.TableRowHeightType.Exact,
                        value: rowHeight
                    };
                }

                for (let cellIndex = 0; cellIndex < source.cellWidths[rowIndex].length; cellIndex++) {
                    const width = source.cellWidths[rowIndex][cellIndex];
                    const cell = row.cells.getByIndex(cellIndex);
                    if (width !== null && cell) {
                        cell.width = {
                            type: window.DevExpress.RichEdit.TableWidthType.Twips,
                            value: width
                        };
                    }
                }
            }

            const firstRowWidths = source.cellWidths[0];
            if (hasExplicitWidths
                && firstRowWidths?.length
                && firstRowWidths.every(width => width !== null && width > 0)) {
                table.width = {
                    type: window.DevExpress.RichEdit.TableWidthType.Twips,
                    value: firstRowWidths.reduce((total, width) => total + width, 0)
                };
            }
        }

        return preservedDimensionTableCount;
    };

    const getLengthInTwips = (value, dimension) => {
        if (!value || /%$/.test(value.trim())) {
            return null;
        }

        const measurement = document.createElement("div");
        measurement.style.cssText = "position:absolute;visibility:hidden;box-sizing:content-box;padding:0;border:0;margin:0";
        measurement.style[dimension] = value;
        if (!measurement.style[dimension]) {
            return null;
        }

        document.body.append(measurement);
        const rect = measurement.getBoundingClientRect();
        const sizeInPixels = dimension === "width" ? rect.width : rect.height;
        measurement.remove();
        return Number.isFinite(sizeInPixels) && sizeInPixels > 0
            ? Math.round(sizeInPixels * 15)
            : null;
    };

    const getRuleProperty = (element, property, styleRules) => {
        if (property === "color" && element.tagName === "FONT") {
            const fontColor = element.getAttribute("color");
            if (fontColor) {
                return fontColor;
            }
        }

        let value = element.style.getPropertyValue(property);
        if (value) {
            return value;
        }

        return getWinningStyleRule(element, property, styleRules);
    };

    const isBoldWeight = weight =>
        weight === "bold" || weight === "bolder" || Number.parseInt(weight, 10) >= 600;

    const getInheritedStyleProperty = (element, property, styleRules) => {
        for (let current = element; current; current = current.parentElement) {
            const value = getRuleProperty(current, property, styleRules);
            if (value) {
                return value;
            }
        }

        return "";
    };

    const preserveTextFormatting = (cell, styleRules) => {
        const walker = cell.ownerDocument.createTreeWalker(cell, NodeFilter.SHOW_TEXT);
        const textNodes = [];
        while (walker.nextNode()) {
            textNodes.push(walker.currentNode);
        }

        for (const textNode of textNodes) {
            const parent = textNode.parentElement;
            if (!textNode.textContent?.trim() || !parent) {
                continue;
            }

            const bold = isBoldWeight(getInheritedStyleProperty(parent, "font-weight", styleRules))
                && !parent.closest("b, strong");
            const styles = [
                "color",
                "font-family",
                "font-size",
                "font-style",
                "text-decoration"
            ].map(property => [property, getInheritedStyleProperty(parent, property, styleRules)])
                .filter(([, value]) => value);

            if (!bold && !styles.length) {
                continue;
            }

            const wrapper = cell.ownerDocument.createElement(bold ? "strong" : "span");
            for (const [property, value] of styles) {
                wrapper.style.setProperty(property, value);
            }
            textNode.replaceWith(wrapper);
            wrapper.append(textNode);
        }
    };

    const inlineExcelFormatting = html => {
        const parsedHtml = new DOMParser().parseFromString(html, "text/html");
        const styleRules = Array.from(parsedHtml.querySelectorAll("style"))
            .flatMap(style => Array.from(style.sheet?.cssRules ?? []))
            .filter(rule => rule.type === CSSRule.STYLE_RULE && rule.style);
        const elements = Array.from(parsedHtml.body.querySelectorAll("*"));

        for (const element of elements) {
            for (const dimension of ["width", "height"]) {
                const attribute = element.getAttribute(dimension);
                if (attribute && !element.style[dimension]) {
                    const trimmedAttribute = attribute.trim();
                    element.style[dimension] = /^\d+(?:\.\d+)?$/.test(trimmedAttribute)
                        ? `${trimmedAttribute}px`
                        : trimmedAttribute;
                }
            }

            const existingProperties = new Set(
                Array.from(element.style, property => property.toLowerCase()));
            for (const property of formattingProperties) {
                if (!existingProperties.has(property)) {
                    const value = getWinningStyleRule(element, property, styleRules);
                    if (value) {
                        element.style.setProperty(property, value);
                    }
                }
            }
        }

        let cellBackgroundCount = 0;
        let boldCellCount = 0;

        for (const cell of parsedHtml.querySelectorAll("td, th")) {
            preserveTextFormatting(cell, styleRules);
            const textNodes = [];
            const walker = parsedHtml.createTreeWalker(cell, NodeFilter.SHOW_TEXT);
            while (walker.nextNode()) {
                textNodes.push(walker.currentNode);
            }
            if (textNodes.some(textNode =>
                Boolean(textNode.parentElement?.closest("b, strong"))
                || isBoldWeight(getInheritedStyleProperty(
                    textNode.parentElement, "font-weight", styleRules)))) {
                boldCellCount++;
            }

            const color = getBackgroundColor(cell, styleRules)
                || getBackgroundColor(cell.parentElement, styleRules);
            if (!color) {
                continue;
            }

            cell.style.backgroundColor = color;
            cell.setAttribute("bgcolor", color);
            cellBackgroundCount++;
        }

        const sourceTables = Array.from(parsedHtml.querySelectorAll("table"))
            .map(table => {
                const columns = Array.from(table.querySelectorAll("col"))
                    .filter(column => column.closest("table") === table);
                const columnWidths = columns.map(column => getLengthInTwips(column.style.width, "width"));
                const rows = Array.from(table.querySelectorAll("tr"))
                    .filter(row => row.closest("table") === table);
                const firstRowCells = Array.from(rows[0]?.querySelectorAll("td, th") ?? [])
                    .filter(cell => cell.closest("tr") === rows[0]);

                let columnIndex = 0;
                for (const cell of firstRowCells) {
                    const span = Math.max(1, Number.parseInt(cell.getAttribute("colspan"), 10) || 1);
                    const cellWidth = getLengthInTwips(cell.style.width, "width");
                    const spannedWidths = columnWidths.slice(columnIndex, columnIndex + span);
                    if (cellWidth !== null
                        && (spannedWidths.length !== span || spannedWidths.some(width => width === null))) {
                        if (span === 1) {
                            columnWidths[columnIndex] = cellWidth;
                        } else if (spannedWidths.every(width => width === null)) {
                            const widthPerColumn = Math.floor(cellWidth / span);
                            for (let offset = 0; offset < span; offset++) {
                                columnWidths[columnIndex + offset] = widthPerColumn;
                            }
                        }
                    }
                    columnIndex += span;
                }

                const cellWidths = rows.map(row => {
                    const cells = Array.from(row.querySelectorAll("td, th"))
                        .filter(cell => cell.closest("tr") === row);
                    let column = 0;
                    return cells.map(cell => {
                        const span = Math.max(1, Number.parseInt(cell.getAttribute("colspan"), 10) || 1);
                        const widths = columnWidths.slice(column, column + span);
                        const columnWidth = widths.length === span && widths.every(width => width !== null)
                            ? widths.reduce((total, width) => total + width, 0)
                            : getLengthInTwips(cell.style.width, "width");
                        column += span;
                        return columnWidth;
                    });
                });

                const rowHeights = rows.map(row => {
                    const rowHeight = getLengthInTwips(row.style.height, "height");
                    if (rowHeight !== null) {
                        return rowHeight;
                    }

                    const cells = Array.from(row.querySelectorAll("td, th"))
                        .filter(cell => cell.closest("tr") === row);
                    const cellHeights = cells
                        .map(cell => getLengthInTwips(cell.style.height, "height"))
                        .filter(height => height !== null);
                    return cellHeights.length ? Math.max(...cellHeights) : null;
                });

                return { cellWidths, rowHeights };
            });

        return {
            html: parsedHtml.body.innerHTML,
            cellBackgroundCount,
            boldCellCount,
            hasVisibleBorders: hasVisibleSourceBorders(parsedHtml, styleRules),
            cellTextColors: getCellTextColorOverrides(parsedHtml, styleRules),
            sourceTables
        };
    };

    const pasteExcelHtmlTable = event => {
        const clipboard = event.clipboardData;
        if (!clipboard) {
            return;
        }

        const html = clipboard.getData("text/html");
        const types = Array.from(clipboard.types ?? []);
        const hasTable = /<table\b/i.test(html);

        if (!hasTable) {
            updatePasteStatus(types.length
                ? `No HTML table in clipboard (${types.join(", ")}); using the standard paste.`
                : "Clipboard formats are unavailable; using the standard paste.");
            return;
        }

        const editor = window.richEdit;
        if (!editor) {
            updatePasteStatus("RichEdit is not ready; the table was not pasted.");
            console.error("RichEdit is not initialized; cannot paste the HTML table.");
            return;
        }

        event.preventDefault();
        event.stopImmediatePropagation();

        try {
            const normalizedHtml = inlineExcelFormatting(html);
            const selection = editor.selection;
            const subDocument = selection.activeSubDocument;
            const start = selection.start;
            const length = selection.end - start;

            if (length > 0) {
                subDocument.deleteText({ start, length });
            }

            subDocument.insertHtml(start, normalizedHtml.html, interval => {
                if (!interval) {
                    updatePasteStatus("RichEdit could not import the Excel HTML table.");
                    return;
                }

                if (!normalizedHtml.hasVisibleBorders) {
                    removeDefaultTableBorders(subDocument, interval);
                }
                const preservedDimensionTableCount = preserveSourceTableDimensions(
                    subDocument, interval, normalizedHtml.sourceTables);
                const fontColorCount = applyCellTextColors(
                    subDocument, interval, normalizedHtml.cellTextColors);
                selection.setSelection(interval.end);
                const fillStatus = normalizedHtml.cellBackgroundCount
                    ? `; preserved ${normalizedHtml.cellBackgroundCount} cell fills`
                    : "";
                const fontColorStatus = fontColorCount
                    ? ` and ${fontColorCount} cell font colors`
                    : "";
                const boldStatus = normalizedHtml.boldCellCount
                    ? ` and bold text in ${normalizedHtml.boldCellCount} cells`
                    : "";
                const borderStatus = normalizedHtml.hasVisibleBorders
                    ? ""
                    : "; no source borders (editor defaults removed)";
                const dimensionStatus = preservedDimensionTableCount
                    ? `; preserved source dimensions in ${preservedDimensionTableCount} table${preservedDimensionTableCount === 1 ? "" : "s"}`
                    : "";
                updatePasteStatus(`Pasted Excel HTML table (${types.join(", ")})${fillStatus}${fontColorStatus}${boldStatus}${dimensionStatus}${borderStatus}.`);
            });
        } catch (error) {
            updatePasteStatus("Excel HTML table paste failed; see browser console.");
            console.error("Failed to paste Excel's HTML table into RichEdit.", error);
        }
    };

    const isRichEditInputDocument = target =>
        target?.nodeType === Node.DOCUMENT_NODE &&
        target.defaultView?.frameElement?.matches("#richEdit iframe.dxreInputTarget");

    const wrapListener = (target, type, listener, options) => {
        let wrappers = listenerWrappers.get(target);
        if (!wrappers) {
            wrappers = new Map();
            listenerWrappers.set(target, wrappers);
        }

        const capture = typeof options === "boolean" ? options : Boolean(options?.capture);
        const key = `${type}:${capture}`;
        let listeners = wrappers.get(key);
        if (!listeners) {
            listeners = new WeakMap();
            wrappers.set(key, listeners);
        }

        let wrapped = listeners.get(listener);
        if (!wrapped) {
            wrapped = function (event) {
                return typeof listener === "function"
                    ? listener.call(this, event)
                    : listener.handleEvent(event);
            };
            listeners.set(listener, wrapped);
        }

        return wrapped;
    };

    const installPasteCapture = targetWindow => {
        if (!targetWindow) {
            return;
        }

        const eventTarget = targetWindow.EventTarget.prototype;
        const addEventListener = eventTarget.addEventListener;
        const removeEventListener = eventTarget.removeEventListener;

        eventTarget.addEventListener = function (type, listener, options) {
            if (type === "paste" && listener && isRichEditInputDocument(this)) {
                if (!attachedDocuments.has(this)) {
                    attachedDocuments.add(this);
                    addEventListener.call(this, "paste", pasteExcelHtmlTable, true);
                }

                listener = wrapListener(this, type, listener, options);
            }

            return addEventListener.call(this, type, listener, options);
        };

        eventTarget.removeEventListener = function (type, listener, options) {
            if (type === "paste" && listener && isRichEditInputDocument(this)) {
                const capture = typeof options === "boolean" ? options : Boolean(options?.capture);
                const wrapped = listenerWrappers.get(this)?.get(`${type}:${capture}`)?.get(listener);
                if (wrapped) {
                    listener = wrapped;
                }
            }

            return removeEventListener.call(this, type, listener, options);
        };
    };

    const contentDocumentDescriptor =
        Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentDocument");
    if (!contentDocumentDescriptor?.get || !contentDocumentDescriptor.configurable) {
        console.error("Could not install the Excel paste handler before RichEdit initialization.");
        updatePasteStatus("Excel paste handler could not be installed.");
        return;
    }

    Object.defineProperty(HTMLIFrameElement.prototype, "contentDocument", {
        configurable: contentDocumentDescriptor.configurable,
        enumerable: contentDocumentDescriptor.enumerable,
        get() {
            const contentDocument = contentDocumentDescriptor.get.call(this);
            if (this.matches("#richEdit iframe.dxreInputTarget")) {
                installPasteCapture(contentDocument?.defaultView);
            }

            return contentDocument;
        }
    });
})();
