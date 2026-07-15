import { Component } from '@angular/core';
import { ExcelGridComponent } from './excel-grid/excel-grid.component';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [ExcelGridComponent],
  template: `<app-excel-grid />`,
  styles: [`
    :host {
      display: block;
      height: 100vh;
      font-family: 'Segoe UI', sans-serif;
    }
  `]
})
export class AppComponent {}
