import WebViewer from '@pdftron/webviewer';

const app = document.getElementById('app');
const licenseKey = import.meta.env.VITE_PDFTRONKEY;

let officeEditor;

WebViewer({
  path: '/webviewer',
  enableOfficeEditing: true,
  enableFilePicker: true,
  licenseKey,
  initialDoc: 'https://pdftron.s3.amazonaws.com/downloads/pl/legal-contract.docx',
}, app).then(instance => {

  const { documentViewer } = instance.Core;
  let isDocumentLoaded = false;

  documentViewer.addEventListener('documentLoaded', () => {
    const document = documentViewer.getDocument();
    officeEditor = document.getOfficeEditor();
    isDocumentLoaded = true;
    console.log('Document loaded and officeEditor ready');
  });

  const insertTextBtn = document.createElement('button');
  insertTextBtn.textContent = 'Insert Text';
  insertTextBtn.style.position = 'absolute';
  insertTextBtn.style.top = '10px';
  insertTextBtn.style.left = '10px';
  insertTextBtn.style.zIndex = '10000';
  insertTextBtn.style.padding = '10px';
  app.appendChild(insertTextBtn);

  insertTextBtn.addEventListener('click', async () => {
    if (!isDocumentLoaded || !officeEditor) {
      console.log('Document not loaded yet');
      return;
    }

    try {
      officeEditor.focusContent();
      
      const placeholderText = 'Hello World';
      await navigator.clipboard.writeText(placeholderText);
      
      officeEditor.pasteText(false);
      console.log('Text inserted successfully!');
    } catch (err) {
      console.warn('Failed to insert text:', err);
    }
  });
});