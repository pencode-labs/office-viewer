import { ActionLocation, Match, log, serveExtension } from '@pencode/peb';
import { createViewer } from './viewer.js';
await serveExtension({ actions: [{
  id: 'office', text: 'Office Viewer', tooltip: 'Office 预览',
  icon: 'resources/office.svg', location: ActionLocation.OpenWith, default: true,
  selectors: ['.docx', '.xlsx', '.pptx', '.csv', '.DOCX', '.XLSX', '.PPTX', '.CSV'].map(pattern => ({ match: Match.FileSuffix, pattern })),
}, {
  id: 'excel-diff', text: 'Excel 单元格对比', location: ActionLocation.CompareWith,
  selectors: ['.xlsx', '.XLSX'].map(pattern => ({ match: Match.FileSuffix, pattern })),
}] }, { newEditor: createViewer }).catch(error => {
  log('ERROR', error instanceof Error ? error.stack ?? error.message : String(error));
  process.exitCode = 1;
});
