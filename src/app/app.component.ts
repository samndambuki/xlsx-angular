import { Component } from '@angular/core';
import { RouterOutlet } from '@angular/router';
import { ExcelEditorComponent } from './components/excel-editor/excel-editor.component';

@Component({
  selector: 'app-root',
  imports: [ExcelEditorComponent],
  templateUrl: './app.component.html',
  styleUrl: './app.component.sass',
})
export class AppComponent {
  title = 'excel-row-manager';
}
