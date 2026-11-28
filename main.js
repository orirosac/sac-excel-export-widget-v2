
/* SAC Multi-Sheet Excel Export Widget v0.2.0 */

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
          reject(new Error("ExcelJS konnte nicht initialisiert werden."));
        }
      };

      script.onerror = () => {
        reject(new Error("ExcelJS konnte nicht geladen werden."));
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

      this._button = this.shadowRoot.querySelector("button");
      this._button.addEventListener("click", () => this.exportExcel());
    }

    setPayload(payload) {
      this._payload = payload;
    }

    setFileName(fileName) {
      this._fileName = fileName || "sac-multi-export.xlsx";
    }

    onCustomWidgetAfterUpdate(changedProperties) {
      if (Object.prototype.hasOwnProperty.call(changedProperties, "payload")) {
        this.setPayload(changedProperties.payload);
      }

      if (Object.prototype.hasOwnProperty.call(changedProperties, "fileName")) {
        this.setFileName(changedProperties.fileName);
      }
    }

    async exportExcel() {
      if (this._button.disabled) {
        return;
      }

      this._button.disabled = true;

      try {
        if (!this._payload) {
          throw new Error("Keine Exportdaten vorhanden.");
        }

        const payload =
          typeof this._payload === "string"
            ? JSON.parse(this._payload)
            : this._payload;

        if (!payload || !Array.isArray(payload.sheets)) {
          throw new Error("Ungueltiges Multi-Sheet-Payload.");
        }

        const ExcelJS = await loadExcelJS();
        const workbook = new ExcelJS.Workbook();

        for (const sheetData of payload.sheets) {
          const sheetName = (sheetData.name || "Export")
            .replace(/[\\/*?:[\]]/g, "_")
            .substring(0, 31);

          const worksheet = workbook.addWorksheet(sheetName);

          const columns = sheetData.columns || [];
          const rows = sheetData.rows || [];

          worksheet.columns = columns.map(c => ({
            header: c.label || c.key,
            key: c.key,
            width: 22
          }));

          const headerRow = worksheet.getRow(1);
          headerRow.font = {
            bold: true,
            color: { argb: "FFFFFFFF" }
          };
          headerRow.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FF063D75" }
          };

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
                safeRow[column.key] = value == null ? "" : value;
              }
            }

            worksheet.addRow(safeRow);
          }

          worksheet.views = [
            { state: "frozen", ySplit: 1 }
          ];

          worksheet.autoFilter = {
            from: "A1",
            to: { row: 1, column: columns.length }
          };
        }

        const buffer = await workbook.xlsx.writeBuffer();

        const blob = new Blob([buffer], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        });

        const now = new Date();
        const dateString = [
          now.getFullYear(),
          String(now.getMonth() + 1).padStart(2, "0"),
          String(now.getDate()).padStart(2, "0")
        ].join("-");

        const baseName = this._fileName.replace(/\.xlsx$/i, "");
        const fileName = `${baseName}_${dateString}.xlsx`;

        const url = URL.createObjectURL(blob);
        const anchor = document.createElement("a");

        anchor.href = url;
        anchor.download = fileName;
        anchor.click();

        setTimeout(() => URL.revokeObjectURL(url), 1000);

      } catch (error) {
        console.error("Multi Excel Export Fehler:", error);

        this.dispatchEvent(
          new CustomEvent("onExportError", {
            detail: {
              message: String(error.message || error)
            }
          })
        );
      } finally {
        this._button.disabled = false;
      }
    }
  }

  if (!customElements.get("orior-multi-excel-export")) {
    customElements.define(
      "orior-multi-excel-export",
      MultiExcelExport
    );
  }
})();
