function moveTruck(url) {
  const truck = event.currentTarget.querySelector('.truck');
  truck.classList.add('move');
  const wheels = event.currentTarget.querySelectorAll('.wheel');
  wheels.forEach(w => w.style.animation = "wheel-spin 0.8s linear infinite");
  setTimeout(() => window.location.href = url, 1000);
}

window.addEventListener("DOMContentLoaded", () => {
  const fileInput = document.getElementById("fileInput");
  const processBtn = document.getElementById("processBtn");
  const convertBtn = document.getElementById("convertBtn");
  const downloadBtn = document.getElementById("downloadBtn");
  const status = document.getElementById("status");
  if (!fileInput) return;

  let workbook, processedWorkbook, saadWorkbook, saadReady = false;

  // Barra de progreso
  const progressBar = document.createElement("div");
  Object.assign(progressBar.style, {
    width: "0%",
    height: "8px",
    borderRadius: "5px",
    backgroundColor: "#3867d6",
    marginTop: "10px",
    transition: "width 0.2s ease",
    display: "none"
  });
  status.insertAdjacentElement("afterend", progressBar);

  // --- Cargar archivo ---
  fileInput.addEventListener("change", e => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = event => {
      const data = new Uint8Array(event.target.result);
      workbook = XLSX.read(data, { type: "array" });
      status.textContent = `Archivo cargado: ${file.name}`;
      processBtn.disabled = false;
    };
    reader.readAsArrayBuffer(file);
  });

  // --- Procesar ---
  processBtn.addEventListener("click", () => {
    if (!workbook) return;
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(sheet, { header: 1 });

    for (let i = 1; i < data.length; i++) {
      if (!data[i] || data[i].length === 0) continue;
      data[i][15] = "";        
      data[i][24] = 1;         
      data[i][28] = "0.01";    
      data[i][29] = 1;         
    }

    const newSheet = XLSX.utils.aoa_to_sheet(data);
    processedWorkbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(processedWorkbook, newSheet, sheetName);
    status.textContent = "Archivo procesado correctamente. Ahora podés convertirlo a SAAD.";
    convertBtn.disabled = false;
  });

  // --- Convertir (mantiene todas las hojas y fórmulas intactas) ---
  convertBtn.addEventListener("click", async () => {
    if (!processedWorkbook) return;

    try {
      const response = await fetch("templatesaad.xls");
      const blob = await response.arrayBuffer();
      saadWorkbook = XLSX.read(blob, { type: "array" });

      const saadSheet = saadWorkbook.Sheets["TMS"];
      const procSheetName = processedWorkbook.SheetNames[0];
      const procSheet = processedWorkbook.Sheets[procSheetName];
      const procData = XLSX.utils.sheet_to_json(procSheet, { header: 1 });

      status.textContent = "Copiando datos en la hoja TMS...";
      progressBar.style.display = "block";
      progressBar.style.width = "0%";

      let i = 1;
      const chunkSize = 400;

      function processChunk() {
        const end = Math.min(i + chunkSize, procData.length);
        for (; i < end; i++) {
          const row = procData[i];
          if (!row) continue;
          for (let c = 0; c < row.length; c++) {
            const cellAddress = XLSX.utils.encode_cell({ r: i, c });
            const value = row[c];
            saadSheet[cellAddress] = saadSheet[cellAddress] || {};
            saadSheet[cellAddress].t = typeof value === "number" ? "n" : "s";
            saadSheet[cellAddress].v = value;
          }
        }
        const progress = Math.round((i / procData.length) * 100);
        progressBar.style.width = progress + "%";
        status.textContent = `Copiando... ${progress}%`;

        if (i < procData.length) {
          setTimeout(processChunk, 5);
        } else {
          saadReady = true;
          progressBar.style.width = "100%";
          progressBar.style.backgroundColor = "#2ecc71";
          status.textContent = "Datos copiados";
          downloadBtn.disabled = false;
          setTimeout(() => (progressBar.style.display = "none"), 2000);
        }
      }

      processChunk();
    } catch (err) {
      console.error(err);
      status.textContent = "Error al cargar el template SAAD. Verificá que esté en la misma carpeta.";
      progressBar.style.display = "none";
    }
  });

  // --- Descargar en formato XLSX (pero con nombre .xls) ---
  downloadBtn.addEventListener("click", () => {
    if (saadReady && saadWorkbook) {
      XLSX.writeFile(saadWorkbook, "Archivo_SAAD_Listo.xls", { bookType: "xlsx" }); 
      status.textContent = "Archivo descargado";
    } else if (processedWorkbook) {
      XLSX.writeFile(processedWorkbook, "Archivo_Procesado_VGR.xls", { bookType: "xlsx" });
      status.textContent = "Archivo procesado descargado";
    }
  });
});
