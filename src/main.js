
/* SAC Multi-Sheet Excel Export Widget v0.2.1 */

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
          reject(
            new Error("ExcelJS konnte nicht initialisiert werden.")
          );
        }
      };

      script.onerror = () => {
        reject(
          new Error("ExcelJS konnte nicht geladen werden.")
        );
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

      this._button.addEventListener(
        "click",
        () => this.exportExcel()
      );
    }

    setPayload(payload) {
      this._payload = payload;
    }

    setFileName(fileName) {
      this._fileName = fileName || "sac-multi-export.xlsx";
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

        // SCHWEIZER ZAHLENFORMAT
        // Excel passt Trennzeichen an die Regionseinstellungen an.
        const swissNumberFormat = "#,##0.00";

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

          // SPALTEN DEFINIEREN
          worksheet.columns = columns.map(column => ({
            header: column.label || column.key,
            key: column.key,
            width: 22
          }));

          // HEADER FORMATIEREN
          // Nur vorhandene Spalten werden blau.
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
              color: {
                argb: "FFFFFFFF"
              }
            };

            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: {
                argb: "FF063D75"
              }
            };

            cell.alignment = {
              vertical: "middle",
              horizontal: "left"
            };
          }

          // DATENZEILEN ERSTELLEN
          for (const row of rows) {

            const safeRow = {};

            for (const column of columns) {

              const value = row[column.key];

              if (
                typeof value === "string" &&
                /^\s*[=+@-]/.test(value) &&
                value.trim() !== "-"
              ) {
                // Schutz vor Excel-Formeleinschleusung
                safeRow[column.key] = "'" + value;
              } else {
                safeRow[column.key] =
                  value == null ? "" : value;
              }
            }

            const excelRow = worksheet.addRow(safeRow);

            // SCHWEIZER ZAHLENFORMAT
            excelRow.eachCell(cell => {

              cell.font = {
                name: "Arial",
                size: 10
              };

              cell.alignment = {
                vertical: "middle"
              };

              if (typeof cell.value === "number") {

                cell.numFmt = swissNumberFormat;

                cell.alignment = {
                  horizontal: "right",
                  vertical: "middle"
                };
              }
            });
          }

          // AUTOMATISCHE SPALTENBREITE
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

                let cellText = "";

                if (
                  cell.value !== null &&
                  cell.value !== undefined
                ) {
                  cellText = String(cell.value);
                }

                if (cellText.length > maxLength) {
                  maxLength = cellText.length;
                }
              }
            );

            // Mindestbreite 12, Maximalbreite 45
            worksheetColumn.width = Math.min(
              45,
              Math.max(12, maxLength + 3)
            );
          }

          // ERSTE ZEILE FIXIEREN
          worksheet.views = [
            {
              state: "frozen",
              ySplit: 1
            }
          ];

          // EXCEL-FILTER
          worksheet.autoFilter = {
            from: {
              row: 1,
              column: 1
            },
            to: {
              row: 1,
              column: columns.length
            }
          };
        }

        // EXCEL-DATEI ERSTELLEN
        const buffer = await workbook.xlsx.writeBuffer();

        const blob = new Blob(
          [buffer],
          {
            type:
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          }
        );

        // EXPORTDATUM OHNE UHRZEIT
        const now = new Date();

        const dateString = [
          now.getFullYear(),
          String(now.getMonth() + 1).padStart(2, "0"),
          String(now.getDate()).padStart(2, "0")
        ].join("-");

        const baseName = this._fileName.replace(
          /\.xlsx$/i,
          ""
        );

        const fileName =
          baseName + "_" + dateString + ".xlsx";

        // DOWNLOAD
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

        console.log("MULTI EXCEL EXPORT ERFOLGREICH");
        console.log(fileName);

      } catch (error) {

        console.error(
          "Multi Excel Export Fehler:",
          error
        );

        this.dispatchEvent(
          new CustomEvent("onExportError", {
            detail: {
              message: String(
                error.message || error
              )
            }
          })
        );

      } finally {
        this._button.disabled = false;
      }
    }
  }

  if (
    !customElements.get(
      "orior-multi-excel-export"
    )
  ) {
    customElements.define(
      "orior-multi-excel-export",
      MultiExcelExport
    );
  }
})();
