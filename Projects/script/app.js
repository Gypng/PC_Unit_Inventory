(function () {
            const state = {
                workbook: null,
                worksheet: null,
                fileHandle: null,
                sheetName: "",
                fileName: "",
                headerRow: 0,
                columns: null,
                records: [],
                editingRow: null
            };

            const elements = {
                importButton: document.getElementById("import-button"),
                exportButton: document.getElementById("export-button"),
                fileInput: document.getElementById("file-input"),
                fileName: document.getElementById("file-name"),
                fileStatus: document.getElementById("file-status"),
                addButton: document.getElementById("add-button"),
                searchInput: document.getElementById("search-input"),
                areaFilter: document.getElementById("area-filter"),
                remarksFilter: document.getElementById("remarks-filter"),
                remarksSummary: document.getElementById("remarks-summary-items"),
                rows: document.getElementById("inventory-rows"),
                recordCount: document.getElementById("record-count"),
                dialog: document.getElementById("record-dialog"),
                form: document.getElementById("record-form"),
                toast: document.getElementById("toast")
            };

            let toastTimer;

            function normalizeHeader(value) {
                return String(value || "").toLowerCase().replace(/[^a-z0-9]/g, "");
            }

            function cellValue(worksheet, row, column) {
                if (column === undefined) return "";
                const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: column })];
                if (!cell || cell.v === undefined || cell.v === null) return "";
                return String(cell.w !== undefined ? cell.w : cell.v).trim();
            }

            function findColumns(headers) {
                const normalized = headers.map(normalizeHeader);
                const find = function (names) {
                    return normalized.findIndex(function (header) { return names.indexOf(header) !== -1; });
                };
                const columns = {
                    serial: find(["serialnumber", "serialno", "serial"]),
                    remarks: find(["remarks", "status"]),
                    otherRemarks: find(["otherremarks", "additionalremarks"]),
                    area: find(["area", "location"])
                };
                return columns.serial === -1 ? null : columns;
            }

            function findInventorySheet(workbook) {
                const preferred = workbook.SheetNames.indexOf("Storage_PC");
                if (preferred !== -1) return preferred;
                for (let index = 0; index < workbook.SheetNames.length; index += 1) {
                    const worksheet = workbook.Sheets[workbook.SheetNames[index]];
                    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "", raw: false, range: 0 });
                    for (let row = 0; row < Math.min(rows.length, 20); row += 1) {
                        if (findColumns(rows[row])) return index;
                    }
                }
                return -1;
            }

            function setWorkbook(workbook, fileName, fileHandle) {
                const sheetIndex = findInventorySheet(workbook);
                if (sheetIndex < 0) throw new Error("Could not find a sheet with a Serial Number column.");

                const sheetName = workbook.SheetNames[sheetIndex];
                const worksheet = workbook.Sheets[sheetName];
                const matrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "", raw: false, blankrows: true });
                let headerRow = -1;
                let columns = null;
                for (let row = 0; row < Math.min(matrix.length, 20); row += 1) {
                    const found = findColumns(matrix[row]);
                    if (found) {
                        headerRow = row;
                        columns = found;
                        break;
                    }
                }
                if (headerRow < 0) throw new Error("Could not read the inventory headers from the selected sheet.");
                if (columns.area < 0) throw new Error("The inventory sheet needs an Area column.");

                const range = XLSX.utils.decode_range(worksheet["!ref"] || "A1:A1");
                const records = [];
                for (let row = headerRow + 1; row <= range.e.r; row += 1) {
                    const record = {
                        serial: cellValue(worksheet, row, columns.serial),
                        remarks: cellValue(worksheet, row, columns.remarks),
                        otherRemarks: cellValue(worksheet, row, columns.otherRemarks),
                        area: cellValue(worksheet, row, columns.area),
                        row: row
                    };
                    if (record.serial || record.area || record.remarks || record.otherRemarks) records.push(record);
                }

                state.workbook = workbook;
                state.worksheet = worksheet;
                state.fileHandle = fileHandle || null;
                state.sheetName = sheetName;
                state.fileName = fileName;
                state.headerRow = headerRow;
                state.columns = columns;
                state.records = records;
                elements.fileName.textContent = fileName;
                elements.fileStatus.textContent = state.fileHandle
                    ? "Direct save enabled · " + sheetName
                    : "Loaded sheet: " + sheetName;
                elements.exportButton.querySelector("span").textContent = state.fileHandle
                    ? "Save original Excel"
                    : "Download updated Excel";
                elements.exportButton.disabled = false;
                elements.addButton.disabled = false;
                elements.searchInput.disabled = false;
                elements.areaFilter.disabled = false;
                elements.remarksFilter.disabled = false;
                elements.searchInput.value = "";
                elements.areaFilter.value = "";
                elements.remarksFilter.value = "";
                render();
                showToast("Loaded " + records.length + " PC unit records.");
            }

            function showToast(message, isError) {
                window.clearTimeout(toastTimer);
                elements.toast.textContent = message;
                elements.toast.classList.toggle("error", Boolean(isError));
                elements.toast.classList.add("show");
                toastTimer = window.setTimeout(function () { elements.toast.classList.remove("show"); }, 3500);
            }

            function addCell(row, column, value) {
                if (column === undefined || column < 0) return;
                const address = XLSX.utils.encode_cell({ r: row, c: column });
                if (!value) {
                    delete state.worksheet[address];
                    return;
                }
                const cell = state.worksheet[address] || {};
                cell.t = "s";
                cell.v = value;
                delete cell.f;
                delete cell.w;
                state.worksheet[address] = cell;
            }

            function writeRecord(record) {
                addCell(record.row, state.columns.serial, record.serial);
                addCell(record.row, state.columns.area, record.area);
                addCell(record.row, state.columns.remarks, record.remarks);
                addCell(record.row, state.columns.otherRemarks, record.otherRemarks);

                const range = XLSX.utils.decode_range(state.worksheet["!ref"] || "A1:A1");
                range.e.r = Math.max(range.e.r, record.row);
                range.e.c = Math.max(range.e.c, state.columns.serial, state.columns.area, state.columns.remarks, state.columns.otherRemarks);
                state.worksheet["!ref"] = XLSX.utils.encode_range(range);
            }

            function render() {
                updateOptions();
                const query = elements.searchInput.value.trim().toLowerCase();
                const area = elements.areaFilter.value;
                const remarkFilter = elements.remarksFilter.value;
                let selectedRemark = "";
                if (remarkFilter.indexOf("remark:") === 0) selectedRemark = decodeURIComponent(remarkFilter.slice(7));
                const visibleRecords = state.records.filter(function (record) {
                    const searchable = [record.serial, record.area, record.remarks, record.otherRemarks].join(" ").toLowerCase();
                    const matchesRemark = !remarkFilter
                        || (remarkFilter === "__blank__" ? !record.remarks : record.remarks === selectedRemark);
                    return (!query || searchable.indexOf(query) !== -1)
                        && (!area || record.area === area)
                        && matchesRemark;
                });
                const storageCount = state.records.filter(function (record) { return record.area.trim().toLowerCase() === "storage area"; }).length;
                const serverCount = state.records.filter(function (record) { return record.area.trim().toLowerCase() === "server area"; }).length;
                document.getElementById("total-count").textContent = state.records.length.toLocaleString();
                document.getElementById("storage-count").textContent = storageCount.toLocaleString();
                document.getElementById("server-count").textContent = serverCount.toLocaleString();
                elements.recordCount.textContent = visibleRecords.length + " of " + state.records.length + " records";

                updateRemarksSummary();
                elements.rows.replaceChildren();
                if (!visibleRecords.length) {
                    const row = document.createElement("tr");
                    const cell = document.createElement("td");
                    cell.className = "empty-cell";
                    cell.colSpan = 5;
                    const title = document.createElement("strong");
                    const detail = document.createElement("span");
                    title.textContent = state.records.length ? "No matching records" : "No inventory records yet";
                    detail.textContent = state.records.length ? "Try another search or area filter." : "Use Add PC unit to create the first record.";
                    cell.append(title, detail);
                    row.appendChild(cell);
                    elements.rows.appendChild(row);
                    return;
                }

                visibleRecords.forEach(function (record) {
                    const row = document.createElement("tr");
                    appendTextCell(row, record.serial, "serial-cell");
                    const areaCell = document.createElement("td");
                    if (record.area) {
                        const tag = document.createElement("span");
                        tag.className = "area-tag" + (record.area.trim().toLowerCase() === "server area" ? " server" : "");
                        tag.textContent = record.area;
                        areaCell.appendChild(tag);
                    } else {
                        areaCell.textContent = "—";
                    }
                    row.appendChild(areaCell);
                    appendTextCell(row, record.remarks);
                    appendTextCell(row, record.otherRemarks);

                    const actions = document.createElement("td");
                    actions.style.whiteSpace = "nowrap";
                    const editButton = document.createElement("button");
                    editButton.className = "button button-small";
                    editButton.type = "button";
                    editButton.textContent = "Edit";
                    editButton.setAttribute("aria-label", "Edit " + (record.serial || "PC unit"));
                    editButton.addEventListener("click", function () { openDialog(record); });
                    const deleteButton = document.createElement("button");
                    deleteButton.className = "button button-small button-danger";
                    deleteButton.type = "button";
                    deleteButton.textContent = "Delete";
                    deleteButton.setAttribute("aria-label", "Delete " + (record.serial || "PC unit"));
                    deleteButton.style.marginLeft = "6px";
                    deleteButton.addEventListener("click", function () { deleteRecord(record); });
                    actions.append(editButton, deleteButton);
                    row.appendChild(actions);
                    elements.rows.appendChild(row);
                });
            }

            function appendTextCell(row, text, className) {
                const cell = document.createElement("td");
                cell.textContent = text || "—";
                if (className) cell.className = className;
                row.appendChild(cell);
            }

            function updateOptions() {
                const current = elements.areaFilter.value;
                const areas = Array.from(new Set(state.records.map(function (record) { return record.area; }).filter(Boolean)))
                    .sort(function (a, b) { return a.localeCompare(b); });
                elements.areaFilter.replaceChildren(new Option("All areas", ""));
                areas.forEach(function (area) { elements.areaFilter.add(new Option(area, area)); });
                if (areas.indexOf(current) !== -1) elements.areaFilter.value = current;

                const remarks = Array.from(new Set(state.records.map(function (record) { return record.remarks; }).filter(Boolean)))
                    .sort(function (a, b) { return a.localeCompare(b); });
                const currentRemark = elements.remarksFilter.value;
                elements.remarksFilter.replaceChildren(new Option("All remarks", ""));
                remarks.forEach(function (remark) {
                    elements.remarksFilter.add(new Option(remark, "remark:" + encodeURIComponent(remark)));
                });
                const hasBlankRemarks = state.records.some(function (record) { return !record.remarks; });
                if (hasBlankRemarks) elements.remarksFilter.add(new Option("No remarks", "__blank__"));
                const currentExists = currentRemark === "__blank__"
                    ? hasBlankRemarks
                    : remarks.some(function (remark) { return "remark:" + encodeURIComponent(remark) === currentRemark; });
                elements.remarksFilter.value = currentExists ? currentRemark : "";
            }

            function updateRemarksSummary() {
                elements.remarksSummary.replaceChildren();
                if (!state.records.length) {
                    const empty = document.createElement("span");
                    empty.className = "remarks-summary-empty";
                    empty.textContent = "No inventory records yet.";
                    elements.remarksSummary.appendChild(empty);
                    return;
                }

                const counts = new Map();
                state.records.forEach(function (record) {
                    const remark = record.remarks || "";
                    counts.set(remark, (counts.get(remark) || 0) + 1);
                });
                const selected = elements.remarksFilter.value;
                Array.from(counts.entries())
                    .sort(function (a, b) { return b[1] - a[1] || a[0].localeCompare(b[0]); })
                    .forEach(function (entry) {
                        const remark = entry[0];
                        const key = remark ? "remark:" + encodeURIComponent(remark) : "__blank__";
                        const button = document.createElement("button");
                        button.className = "remark-summary-item";
                        button.type = "button";
                        button.setAttribute("aria-pressed", String(selected === key));
                        button.setAttribute("aria-label", (remark || "No remarks") + ": " + entry[1] + " " + (entry[1] === 1 ? "unit" : "units") + ". Filter by this remark.");
                        const name = document.createElement("span");
                        name.className = "remark-summary-name";
                        name.textContent = remark || "No remarks";
                        const count = document.createElement("span");
                        count.className = "remark-summary-count";
                        count.textContent = entry[1].toLocaleString();
                        button.append(name, count);
                        button.addEventListener("click", function () {
                            elements.remarksFilter.value = elements.remarksFilter.value === key ? "" : key;
                            render();
                        });
                        elements.remarksSummary.appendChild(button);
                    });
            }

            function openDialog(record) {
                state.editingRow = record ? record.row : null;
                elements.form.reset();
                document.getElementById("dialog-title").textContent = record ? "Edit PC unit" : "Add PC unit";
                document.getElementById("submit-record").textContent = record ? "Save changes" : "Add PC unit";
                document.getElementById("serial-input").value = record ? record.serial : "";
                document.getElementById("area-input").value = record ? record.area : "";
                document.getElementById("remarks-input").value = record ? record.remarks : "";
                document.getElementById("other-remarks-input").value = record ? record.otherRemarks : "";
                elements.dialog.showModal();
                document.getElementById("serial-input").focus();
            }

            function saveRecord(event) {
                event.preventDefault();
                const serial = document.getElementById("serial-input").value.trim();
                const editedRecord = state.records.find(function (record) { return record.row === state.editingRow; });
                if (!serial) {
                    document.getElementById("serial-input").focus();
                    return;
                }
                const duplicate = state.records.some(function (record) {
                    return record.row !== state.editingRow && record.serial.toLowerCase() === serial.toLowerCase();
                });
                if (duplicate) {
                    showToast("That serial number is already in the inventory.", true);
                    document.getElementById("serial-input").focus();
                    return;
                }

                const record = {
                    serial: serial,
                    area: document.getElementById("area-input").value.trim(),
                    remarks: document.getElementById("remarks-input").value.trim(),
                    otherRemarks: document.getElementById("other-remarks-input").value.trim(),
                    row: editedRecord ? editedRecord.row : nextAvailableRow()
                };
                writeRecord(record);
                if (editedRecord) {
                    state.records[state.records.indexOf(editedRecord)] = record;
                } else {
                    state.records.push(record);
                }
                elements.dialog.close();
                render();
                showToast(editedRecord ? "PC unit updated. Save the workbook to keep your changes." : "PC unit added. Save the workbook to keep your changes.");
            }

            function nextAvailableRow() {
                const range = XLSX.utils.decode_range(state.worksheet["!ref"] || "A1:A1");
                let row = Math.max(range.e.r + 1, state.headerRow + 1);
                while (state.records.some(function (record) { return record.row === row; })) row += 1;
                return row;
            }

            function deleteRecord(record) {
                if (!window.confirm("Delete PC unit " + (record.serial || "without a serial number") + "? Save the workbook afterward to keep this change.")) return;
                [state.columns.serial, state.columns.area, state.columns.remarks, state.columns.otherRemarks].forEach(function (column) {
                    if (column >= 0) delete state.worksheet[XLSX.utils.encode_cell({ r: record.row, c: column })];
                });
                state.records = state.records.filter(function (item) { return item !== record; });
                render();
                showToast("PC unit deleted. Save the workbook to keep your changes.");
            }

            async function loadWorkbookFile(file, fileHandle) {
                if (!window.XLSX) {
                    showToast("Excel support could not load. Check your internet connection and reload the page.", true);
                    return;
                }
                try {
                    const workbook = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: false, cellStyles: true });
                    setWorkbook(workbook, file.name, fileHandle);
                } catch (error) {
                    showToast(error.message || "Could not open that Excel workbook.", true);
                }
            }

            elements.importButton.addEventListener("click", async function () {
                if (typeof window.showOpenFilePicker !== "function") {
                    elements.fileInput.click();
                    return;
                }
                let fileHandle;
                try {
                    const handles = await window.showOpenFilePicker({
                        multiple: false,
                        types: [{
                            description: "Excel workbook",
                            accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] }
                        }]
                    });
                    fileHandle = handles[0];
                } catch (error) {
                    if (error.name === "AbortError") return;
                    if (error.name === "SecurityError" || error.name === "NotSupportedError") {
                        elements.fileInput.click();
                        return;
                    }
                    showToast(error.message || "Could not open the file picker.", true);
                    return;
                }
                await loadWorkbookFile(await fileHandle.getFile(), fileHandle);
            });

            elements.fileInput.addEventListener("change", async function (event) {
                const file = event.target.files && event.target.files[0];
                if (!file) return;
                await loadWorkbookFile(file, null);
                elements.fileInput.value = "";
            });

            function downloadWorkbook(bytes, exportName) {
                const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
                const url = URL.createObjectURL(blob);
                const link = document.createElement("a");
                link.href = url;
                link.download = exportName;
                link.click();
                window.setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
            }

            elements.exportButton.addEventListener("click", async function () {
                if (!state.workbook || !window.XLSX) return;
                const baseName = state.fileName.replace(/\.(xlsx|xlsm?|xlsb)$/i, "");
                const exportName = (baseName || "PC_Unit_Inventory") + "-updated.xlsx";
                try {
                    const bytes = XLSX.write(state.workbook, { bookType: "xlsx", type: "array", cellStyles: true });
                    if (!state.fileHandle) {
                        downloadWorkbook(bytes, exportName);
                        elements.fileStatus.textContent = "Downloaded updated workbook";
                        showToast("Downloaded " + exportName + ".");
                        return;
                    }

                    if (!window.confirm("Save these changes directly to " + state.fileName + "? This will replace the selected Excel file.")) return;
                    const permission = await state.fileHandle.requestPermission({ mode: "readwrite" });
                    if (permission !== "granted") {
                        downloadWorkbook(bytes, exportName);
                        elements.fileStatus.textContent = "Permission denied; downloaded updated copy";
                        showToast("Write permission was not granted. Downloaded " + exportName + " instead.", true);
                        return;
                    }

                    const writable = await state.fileHandle.createWritable();
                    await writable.write(bytes);
                    await writable.close();
                    elements.fileStatus.textContent = "Saved changes to original workbook";
                    showToast("Saved changes to " + state.fileName + ".");
                } catch (error) {
                    showToast(error.message || "Could not save the updated workbook.", true);
                }
            });
            elements.addButton.addEventListener("click", function () { openDialog(null); });
            elements.searchInput.addEventListener("input", render);
            elements.areaFilter.addEventListener("change", render);
            elements.remarksFilter.addEventListener("change", render);
            elements.form.addEventListener("submit", saveRecord);
            document.getElementById("close-dialog").addEventListener("click", function () { elements.dialog.close(); });
            document.getElementById("cancel-dialog").addEventListener("click", function () { elements.dialog.close(); });
        }());
