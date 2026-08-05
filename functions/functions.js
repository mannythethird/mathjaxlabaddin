/* global Office, Word, console */

let dialog = null;

Office.onReady(() => {
  // Office.js is loaded and ready. Nothing else needed at load time -
  // the ribbon button calls showMathDialog directly.
});

// --- Entry point wired to the ribbon button in manifest.xml ---
function showMathDialog(event) {
  // NOTE: replace with your real hosted URL before deploying.
  const dialogUrl = "https://YOUR-DOMAIN/dialog/mathdialog.html";

  Office.context.ui.displayDialogAsync(
    dialogUrl,
    { height: 55, width: 45, displayInIframe: false },
    (asyncResult) => {
      if (asyncResult.status === Office.AsyncResultStatus.Failed) {
        console.error("Dialog failed to open: " + asyncResult.error.message);
        event.completed();
        return;
      }
      dialog = asyncResult.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, onDialogMessage);
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
        dialog = null;
      });
      event.completed();
    }
  );
}

async function onDialogMessage(arg) {
  let data;
  try {
    data = JSON.parse(arg.message);
  } catch (e) {
    console.error("Could not parse dialog message", e);
    return;
  }

  if (data.action === "cancel") {
    if (dialog) dialog.close();
    dialog = null;
    return;
  }

  if (data.action === "insert") {
    try {
      await insertEquation(data.svg, data.width, data.height);
    } catch (e) {
      console.error("Insert failed", e);
    } finally {
      if (dialog) dialog.close();
      dialog = null;
    }
  }
}

// Tries to insert the equation as a native vector SVG picture. Word Online's
// support for SVG via the Add-in API has historically been inconsistent, so
// if that insert throws or silently produces a broken image, we fall back to
// rasterizing the same SVG to a high-resolution PNG (crisp at normal reading
// zoom, and works everywhere).
async function insertEquation(svgMarkup, widthPx, heightPx) {
  const svgBase64 = btoa(unescape(encodeURIComponent(svgMarkup)));

  try {
    await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.insertInlinePictureFromBase64(svgBase64, Word.InsertLocation.replace);
      await context.sync();
    });
    return;
  } catch (svgError) {
    console.warn("Native SVG insert failed, falling back to PNG rasterization:", svgError);
  }

  const pngBase64 = await svgToPngBase64(svgMarkup, widthPx, heightPx, 4);
  await Word.run(async (context) => {
    const range = context.document.getSelection();
    range.insertInlinePictureFromBase64(pngBase64, Word.InsertLocation.replace);
    await context.sync();
  });
}

// Rasterizes an SVG string to a base64 PNG at `scale`x resolution using an
// offscreen canvas. This runs inside the (hidden) function-file document,
// which has its own DOM, so Image/canvas are available here.
function svgToPngBase64(svgMarkup, widthPx, heightPx, scale) {
  return new Promise((resolve, reject) => {
    const w = Math.max(1, Math.ceil(widthPx || 200));
    const h = Math.max(1, Math.ceil(heightPx || 60));
    const svgBlob = new Blob([svgMarkup], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(svgBlob);
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement("canvas");
      canvas.width = w * scale;
      canvas.height = h * scale;
      const ctx = canvas.getContext("2d");
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, w, h);
      URL.revokeObjectURL(url);
      resolve(canvas.toDataURL("image/png").split(",")[1]);
    };
    img.onerror = (e) => {
      URL.revokeObjectURL(url);
      reject(e);
    };
    img.src = url;
  });
}

// Required so the ribbon Action ExecuteFunction can find this by name.
Office.actions.associate("showMathDialog", showMathDialog);
