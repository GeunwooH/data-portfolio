Tesseract.js 7.0.0 and tesseract.js-core 7.0.0 (Apache-2.0, see LICENSE files), copied unchanged from
the npm packages for the demo's opt-in scanned-page OCR. Only the LSTM core builds are kept: the worker
picks relaxed-SIMD, SIMD or plain by browser support. Language data (kor, eng) is not stored here; it
comes from https://tessdata.projectnaptha.com/4.0.0/ when OCR is ticked.

    npm pack tesseract.js@7.0.0 tesseract.js-core@7.0.0
