
/* ORIOR SAC Multi Excel Export v0.2.3
   One-Click Export - Testversion
*/

(function () {
  "use strict";

  const EXCELJS_URL =
    "https://orirosac.github.io/sac-excel-export-widget-v2/src/exceljs.min.js";

  let excelLoading = null;

  function loadExcelJS() {
    if (window.ExcelJS) {
      return Promise.resolve(window.ExcelJS);
    }

    if (excelLoading) {
      return excelLoading;
    }

    excelLoading = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = EXCELJS_URL;

      script.onload = () => {
        if (window.ExcelJS) {
          resolve(window.ExcelJS);
        } else {
          reject(new Error(
            "ExcelJS konnte nicht initialisiert werden."
          ));
        }
      };

      script.onerror = () => {
        reject(new Error(
          "ExcelJS konnte nicht geladen werden."
        ));
      };

      document.head.appendChild(script);
    }).catch(error => {
      excelLoading = null;
      throw error;
    });

    return excelLoading;
  }

  const template = document.createElement("template");

  template.innerHTML = `
    <style>
      :host {
        display: block;
        font-family: Arial, sans-serif;
      }

      button {
        width: 100%;
        padding: 10px 14px;
        background: #EAF5FF;
        color: #063D75;
        border: 1px solid #8BB9E5;
        border-radius: 5px;
        cursor: pointer;
      }

      button:disabled {
        opacity: 0.6;
        cursor: wait;
      }
    </style>

    <button type="button">Excel exportieren</button>
  `;

  class MultiExcelExport extends HTMLElement {
    constructor() {
      super();

      this.attachShadow({ mode: "open" });
      this.shadowRoot.appendChild(
        template.content.cloneNode(true)
      );

      this._payload = "";
      this._fileName = "sac-multi-export.xlsx";

      // Status fuer Ein-Klick-Export
      this._waitingForPayload = false;
      this._exporting = false;

      this._button = this.shadowRoot.querySelector("button");

      this._button.addEventListener(
        "click",
        () => this.requestExport()
      );
    }

    setPayload(payload) {
      this._payload = payload || "";

      // Nur nach einer Exportanforderung starten
      if (this._waitingForPayload && this._payload) {
        this._waitingForPayload = false;
        this.exportExcel();
      }
    }

    setFileName(fileName) {
      this._fileName =
        fileName || "sac-multi-export.xlsx";
    }

    onCustomWidgetAfterUpdate(changedProperties) {
      if (
        Object.prototype.hasOwnProperty.call(
          changedProperties,
          "payload"
        )
      ) {
        this.setPayload(changedProperties.payload);
      }

      if (
        Object.prototype.hasOwnProperty.call(
          changedProperties,
          "fileName"
        )
      ) {
        this.setFileName(changedProperties.fileName);
      }
    }

    requestExport() {
      if (this._waitingForPayload || this._exporting) {
        return;
      }

      // Alte Daten nicht erneut exportieren
      this._payload = "";
      this._waitingForPayload = true;

      this._button.disabled = true;
      this._button.textContent = "Export wird vorbereitet...";

      // SAC-Ereignis ausloesen
      this.dispatchEvent(
        new CustomEvent("onExportRequested", {
          bubbles: true,
          composed: true
        })
      );

      console.log("EXPORT ANGEFORDERT");
    }

    async exportExcel() {
      if (this._exporting) {
        return;
      }

      this._exporting = true;
      this._waitingForPayload = false;
      this._button.disabled = true;
      this._button.textContent = "Excel wird erstellt...";

      try {
        if (!this._payload) {
          throw new Error("Keine Exportdaten vorhanden.");
        }

        const payload =
          typeof this._payload === "string"
            ? JSON.parse(this._payload)
            : this._payload;

        if (
          !payload ||
          !Array.isArray(payload.sheets) ||
          payload.sheets.length === 0
        ) {
          throw new Error(
            "Ungueltiges Multi-Sheet-Payload."
          );
        }

        const ExcelJS = await loadExcelJS();
        const workbook = new ExcelJS.Workbook();

        const numberFormat = "#,##0.00";

        for (const sheetData of payload.sheets) {

          const sheetName = String(
            sheetData.name || "Export"
          )
            .replace(/[\\/*?:[\]]/g, "_")
            .substring(0, 31);

          const worksheet = workbook.addWorksheet(sheetName);

          const columns = sheetData.columns || [];
          const rows = sheetData.rows || [];

          if (columns.length === 0) {
            continue;
          }

          worksheet.columns = columns.map(column => ({
            header: column.label || column.key,
            key: column.key,
            width: 22
          }));

          // WEISSER HEADER
          const headerRow = worksheet.getRow(1);
          headerRow.height = 25;

          for (
            let col = 1;
            col <= columns.length;
            col++
          ) {
            const cell = headerRow.getCell(col);

            cell.font = {
              name: "Arial",
              size: 10,
              bold: true,
              color: { argb: "FF000000" }
            };

            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFFFFFFF" }
            };

            cell.alignment = {
              vertical: "middle",
              horizontal: "left"
            };
          }

          // DATENZEILEN
          for (const row of rows) {
            const safeRow = {};

            for (const column of columns) {
              const value = row[column.key];

              if (
                typeof value === "string" &&
                /^\s*[=+@-]/.test(value) &&
                value.trim() !== "-"
              ) {
                safeRow[column.key] = "'" + value;
              } else {
                safeRow[column.key] =
                  value == null ? "" : value;
              }
            }

            const excelRow = worksheet.addRow(safeRow);

            excelRow.eachCell(cell => {
              cell.font = {
                name: "Arial",
                size: 10,
                color: { argb: "FF000000" }
              };

              cell.alignment = {
                vertical: "middle"
              };

              if (typeof cell.value === "number") {
                cell.numFmt = numberFormat;
                cell.alignment = {
                  horizontal: "right",
                  vertical: "middle"
                };
              }
            });
          }

          // SPALTENBREITE
          for (
            let col = 1;
            col <= columns.length;
            col++
          ) {
            const worksheetColumn =
              worksheet.getColumn(col);

            let maxLength = String(
              columns[col - 1].label ||
              columns[col - 1].key
            ).length;

            worksheetColumn.eachCell(
              { includeEmpty: false },
              cell => {
                const cellText =
                  cell.value == null
                    ? ""
                    : String(cell.value);

                if (cellText.length > maxLength) {
                  maxLength = cellText.length;
                }
              }
            );

            worksheetColumn.width = Math.min(
              60,
              Math.max(12, maxLength + 3)
            );
          }

          worksheet.views = [
            { state: "frozen", ySplit: 1 }
          ];

          worksheet.autoFilter = {
            from: { row: 1, column: 1 },
            to: { row: 1, column: columns.length }
          };
        }

        const buffer = await workbook.xlsx.writeBuffer();

        const blob = new Blob([buffer], {
          type:
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        });

        // DATUM OHNE UHRZEIT
        const now = new Date();

        const dateString = [
          now.getFullYear(),
          String(now.getMonth() + 1).padStart(2, "0"),
          String(now.getDate()).padStart(2, "0")
        ].join("-");

        const baseName = String(this._fileName)
          .replace(/\.xlsx$/i, "");

        const fileName =
          baseName + "_" + dateString + ".xlsx";

        const url = URL.createObjectURL(blob);
        const anchor = document.createElement("a");

        anchor.href = url;
        anchor.download = fileName;

        document.body.appendChild(anchor);
        anchor.click();
        anchor.remove();

        setTimeout(
          () => URL.revokeObjectURL(url),
          1000
        );

        console.log("ONE CLICK EXPORT ERFOLGREICH");
        console.log(fileName);

      } catch (error) {

        console.error(
          "Multi Excel Export Fehler:",
          error
        );

        this.dispatchEvent(
          new CustomEvent("onExportError", {
            detail: {
              message: String(error.message || error)
            }
          })
        );

      } finally {
        this._exporting = false;
        this._waitingForPayload = false;
        this._button.disabled = false;
        this._button.textContent = "Excel exportieren";
      }
    }
  }

  if (
    !customElements.get(
      "orior-multi-excel-export-v023"
    )
  ) {
    customElements.define(
      "orior-multi-excel-export-v023",
      MultiExcelExport
    );
  }
})();
