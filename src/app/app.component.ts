import { Component } from '@angular/core';
import { RouterOutlet } from '@angular/router';
import { SpreadsheetComponent } from "./spreadsheet/spreadsheet.component";

@Component({
  selector: 'app-root',
  imports: [SpreadsheetComponent],
  templateUrl: './app.component.html',
  styleUrl: './app.component.scss'
})
export class AppComponent {
  title = 'spreadJsTut';
}
