import { Component, AfterViewInit } from '@angular/core';
import * as GC from '@mescius/spread-sheets';
import { SpreadSheetsModule } from '@mescius/spread-sheets-angular';
import * as ExcelIO from '@mescius/spread-excelio';

@Component({
  selector: 'app-spreadsheet',
  standalone: true,
  imports: [SpreadSheetsModule],
  templateUrl: './spreadsheet.component.html',
  styleUrls: ['./spreadsheet.component.scss'],
})
export class SpreadsheetComponent implements AfterViewInit {
  spread!: GC.Spread.Sheets.Workbook;

  // Layout
  hostStyle = {
    width: '100%',
    height: '95vh',
    backgroundColor: 'white',
  };

  /** -----------------------------
   *  SPREAD INITIALIZATION
   *  ----------------------------- */
  initSpread(args: { spread: GC.Spread.Sheets.Workbook }) {
    this.spread = args.spread;
    //options
    this.spread.options.tabStripVisible = true;
    this.spread.options.newTabVisible = true;
    this.spread.options.tabEditable = true;
    this.spread.options.tabNavigationVisible = true;
    this.spread.options.grayAreaBackColor = 'gray';
    this.spread.options.backgroundImage = 'schneider.png';
    this.spread.options.backgroundImageLayout =
      GC.Spread.Sheets.ImageLayout.center;

    // Create 3 sheets initially like your reference
    this.spread.setSheetCount(3);

    // Apply protection and setup each sheet
    for (let i = 0; i < this.spread.getSheetCount(); i++) {
      const sheet = this.spread.getSheet(i);
      sheet.name(`Sheet${i + 1}`);
      this.setupSheet(sheet);
    }

    // React to active sheet change
    this.spread.bind(GC.Spread.Sheets.Events.ActiveSheetChanged, () => {
      const active = this.spread.getActiveSheet();

      // Reset all sheet tab colors
      for (let i = 0; i < this.spread.getSheetCount(); i++) {
        const sheet = this.spread.getSheet(i);
        sheet.options.sheetTabColor = '#d9d9d9'; // light gray for inactive
      }

      // Highlight active one
      active.options.sheetTabColor = 'green';

      // Reapply protection if needed
      this.applySheetProtection(active);
    });

    // Add global workbook events
    this.addWorkbookEvents();
  }

  /** Setup sheet formatting, protection, and content */
  private setupSheet(sheet: GC.Spread.Sheets.Worksheet) {
  sheet.getRange(-1, -1, -1, -1).locked(false);
  sheet.name(sheet.name());
  sheet.setValue(0, 0, `${sheet.name()} Formula Demo`);
  sheet.getCell(0, 0).font('bold 13px Segoe UI').foreColor('blue');

  // Data
  sheet.setValue(1, 0, 10);
  sheet.setValue(2, 0, 20);
  sheet.setValue(3, 0, 30);
  sheet.setValue(1, 1, 5);
  sheet.setValue(2, 1, 15);
  sheet.setValue(3, 1, 25);

  // Formulas
  sheet.setFormula(4, 0, '=SUM(A2:A4)');
  sheet.setFormula(4, 1, '=AVERAGE(B2:B4)');
  sheet.setFormula(5, 0, '=A2*B2');
  sheet.setFormula(6, 0, '=IF(A2>15,"High","Low")');

  // Between sheets
  const nextSheet = this.spread.getSheetCount() > 1 ? this.spread.getSheet(1) : null;
  if (nextSheet) nextSheet.setFormula(0, 0, '=Sheet1!A5');

  this.applySheetProtection(sheet);
}


  /** Protection setup */
  private applySheetProtection(sheet: GC.Spread.Sheets.Worksheet) {
    sheet.options.protectionOptions = {
      allowSelectLockedCells: true,
      allowSelectUnlockedCells: true,
      allowSort: true,
      allowInsertRows: true,
      allowDeleteRows: false,
      allowInsertColumns: true,
      allowDeleteColumns: false,
      allowEditObjects: false,
      allowDragInsertRows: false,
      allowResizeColumns: true,
      allowResizeRows: true,
    };

    sheet.options.isProtected = true;
  }

  /** Global workbook-level event listeners */
  private addWorkbookEvents() {
    this.spread.bind(
      GC.Spread.Sheets.Events.ValueChanged,
      (e: any, info: any) => {
        console.log(
          `🧾 [${info.sheet?.name()}] R${info.row}C${info.col} = ${
            info.newValue
          }`
        );
      }
    );
  }

  /** -----------------------------
   *  FILE IMPORT / EXPORT
   *  ----------------------------- */
  ngAfterViewInit() {
    const fileInput = document.getElementById(
      'selectedFile'
    ) as HTMLInputElement;
    const exportBtn = document.getElementById('exportBtn') as HTMLButtonElement;
    const exportType = document.getElementById(
      'exportFileType'
    ) as HTMLSelectElement;

    // Import handler
    // Import handler
    fileInput.addEventListener('change', (e: Event) => {
      const file = (e.target as HTMLInputElement).files?.[0];
      if (!file || !this.spread) return;

      const fileName = file.name.toLowerCase();
      const reader = new FileReader();

      if (fileName.endsWith('.xlsx')) {
        const excelIo = new ExcelIO.IO();

        reader.onload = (event: any) => {
          const data = event.target.result;
          excelIo.open(data, (json: any) => {
            this.spread.fromJSON(json);

            setTimeout(() => {
              this.reapplyDefaultSettings();
              this.addWorkbookEvents();
              alert('  Excel file imported successfully!');
            }, 300);
          });
        };

        reader.readAsArrayBuffer(file);
      } else if (fileName.endsWith('.ssjson')) {
        reader.onload = (event: any) => {
          const json = JSON.parse(event.target.result);
          this.spread.fromJSON(json);
          setTimeout(() => {
            for (let i = 0; i < this.spread.getSheetCount(); i++) {
              const sheet = this.spread.getSheet(i);
              if (!sheet) continue;
              sheet.options.isProtected = false;
              sheet.getRange(-1, -1, -1, -1).locked(false);
              this.applySheetProtection(sheet);
            }
          }, 200);
          alert('  SSJSON file imported successfully!');
        };
        reader.readAsText(file);
      }
    });

    // Export handler
    exportBtn.addEventListener('click', () => {
      if (!this.spread) return;
      const type = exportType.value;
      const json = this.spread.toJSON();

      if (type === 'xlsx') {
        const excelIo = new ExcelIO.IO();
        excelIo.save(
          json,
          (blob: Blob) => this.downloadFile(blob, 'export.xlsx'),
          (error: any) => alert('❌ Export failed: ' + error)
        );
      } else {
        const blob = new Blob([JSON.stringify(json)], {
          type: 'application/json',
        });
        this.downloadFile(blob, 'export.ssjson');
      }
    });
  }

  private downloadFile(blob: Blob, fileName: string) {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = fileName;
    link.click();
  }
  private reapplyDefaultSettings() {
    this.spread.options.tabStripVisible = true;
    this.spread.options.newTabVisible = true;
    this.spread.options.tabEditable = true;
    this.spread.options.tabNavigationVisible = true;
    this.spread.options.grayAreaBackColor = 'gray';
    // this.spread.options.backgroundImage = 'schneider.png';
    // this.spread.options.backgroundImageLayout = GC.Spread.Sheets.ImageLayout.center;

    for (let i = 0; i < this.spread.getSheetCount(); i++) {
      const sheet = this.spread.getSheet(i);
      if (!sheet) continue;

      // Reset zoom / gridlines / row/col defaults
      sheet.zoom(1.0);
      sheet.options.gridline = {
        showVerticalGridline: true,
        showHorizontalGridline: true,
      };
      sheet.defaults.rowHeight = 25;
      sheet.defaults.colWidth = 80;

      // Unlock + reapply protection
      sheet.getRange(-1, -1, -1, -1).locked(false);
      this.applySheetProtection(sheet);
    }
  }

  /** -----------------------------
   *  MULTI-SHEET MANAGEMENT (your reference)
   *  ----------------------------- */
  addSheet() {
    const spread = this.spread;
    const activeIndex = spread.getActiveSheetIndex();
    const newIndex = Math.max(0, activeIndex + 1);
    spread.addSheet(newIndex);
    spread.setActiveSheetIndex(newIndex);
  }

  removeSheet() {
    const spread = this.spread;
    const activeIndex = spread.getActiveSheetIndex();
    if (activeIndex >= 0) spread.removeSheet(activeIndex);
  }

  clearSheets() {
    this.spread.clearSheets();
  }

  setActiveSheetByIndex(index: number) {
    if (index >= 0 && index < this.spread.getSheetCount()) {
      this.spread.setActiveSheetIndex(index);
    }
  }
}
