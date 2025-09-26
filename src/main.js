import WebViewer from '@pdftron/webviewer';

const app = document.getElementById('app');
const licenseKey = import.meta.env.VITE_PDFTRONKEY;

let officeEditor;
let doc; 

WebViewer({
  path: '/webviewer',
  enableOfficeEditing: true,
  enableFilePicker: true,
  licenseKey,
  initialDoc: 'https://pdftron.s3.amazonaws.com/downloads/pl/legal-contract.docx',
}, app).then(instance => {

  const { documentViewer } = instance.Core;
  let isDocumentLoaded = false;

  documentViewer.addEventListener('documentLoaded', async () => {
    doc = documentViewer.getDocument();
    officeEditor = doc.getOfficeEditor();
    isDocumentLoaded = true;
    console.log('Document loaded and officeEditor ready');
    
    try {
      const text = await doc.loadPageText(1);
      console.log('Page 1 text:', text);
    } catch (err) {
      console.log('Error extracting text:', err);
      try {
        const textList = await doc.getTextList();
        console.log('Text list:', textList);
      } catch (e) {
        console.log('Fallback also failed:', e);
      }
    }
  });

  const insertTextBtn = document.createElement('button');
  insertTextBtn.textContent = 'Insert Text';
  insertTextBtn.style.position = 'absolute';
  insertTextBtn.style.top = '10px';
  insertTextBtn.style.left = '10px';
  insertTextBtn.style.zIndex = '10000';
  insertTextBtn.style.padding = '10px';
  app.appendChild(insertTextBtn);

  const extractTextBtn = document.createElement('button');
  extractTextBtn.textContent = 'Extract Text';
  extractTextBtn.style.position = 'absolute';
  extractTextBtn.style.top = '50px';
  extractTextBtn.style.left = '10px';
  extractTextBtn.style.zIndex = '10000';
  extractTextBtn.style.padding = '10px';
  app.appendChild(extractTextBtn);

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

  extractTextBtn.addEventListener('click', async () => {
    if (!isDocumentLoaded || !doc) {
      console.log('Document not loaded yet');
      return;
    }

    try {
      const text = await doc.loadPageText(1);
      console.log('Extracted text:', text);
    } catch (err) {
      console.warn('Text extraction failed:', err);
    }
  });
});