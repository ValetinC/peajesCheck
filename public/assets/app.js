const form = document.querySelector("#upload-form");
const pdfInput = document.querySelector("#pdf-files");
const telepeajeInput = document.querySelector("#telepeaje-files");
const pdfCount = document.querySelector("#pdf-count");
const fileList = document.querySelector("#file-list");
const dropZone = document.querySelector("#drop-zone");
const telepeajeNames = document.querySelector("#telepeaje-names");
const submitButton = document.querySelector("#submit-button");
const buttonLabel = submitButton.querySelector(".button-label");
const statusMessage = document.querySelector("#status");

function updateFileList() {
  const files = Array.from(pdfInput.files);
  pdfCount.textContent = `${files.length} ${files.length === 1 ? "archivo" : "archivos"}`;
  fileList.replaceChildren(
    ...files.map((file) => {
      const item = document.createElement("li");
      item.textContent = file.name;
      item.title = file.name;
      return item;
    }),
  );
  telepeajeNames.textContent = telepeajeInput.files.length
    ? Array.from(telepeajeInput.files, (file) => file.name).join(", ")
    : "No se seleccionaron archivos";
  submitButton.disabled = !files.length && !telepeajeInput.files.length;
}

pdfInput.addEventListener("change", updateFileList);
telepeajeInput.addEventListener("change", updateFileList);

for (const eventName of ["dragenter", "dragover"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add("dragging");
  });
}

for (const eventName of ["dragleave", "drop"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove("dragging");
  });
}

dropZone.addEventListener("drop", (event) => {
  const files = Array.from(event.dataTransfer.files).filter((file) =>
    file.name.toLowerCase().endsWith(".pdf"),
  );
  if (!files.length) {
    showStatus("Suelta archivos con extensión PDF.", true);
    return;
  }
  const transfer = new DataTransfer();
  for (const file of files) transfer.items.add(file);
  pdfInput.files = transfer.files;
  updateFileList();
});

function showStatus(message, isError = false) {
  statusMessage.hidden = false;
  statusMessage.textContent = message;
  statusMessage.classList.toggle("error", isError);
}

function getDownloadName(response) {
  const disposition = response.headers.get("Content-Disposition") || "";
  const utf8Name = disposition.match(/filename\*=UTF-8''([^;]+)/i);
  if (utf8Name) return decodeURIComponent(utf8Name[1]);
  const plainName = disposition.match(/filename="?([^";]+)"?/i);
  return plainName ? plainName[1] : "PEAJES.xlsx";
}

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  if (!pdfInput.files.length && !telepeajeInput.files.length) return;

  const formData = new FormData();
  for (const file of pdfInput.files) formData.append("pdfs", file);
  for (const file of telepeajeInput.files) {
    formData.append("telepeajes", file);
  }

  submitButton.disabled = true;
  submitButton.classList.add("is-processing");
  submitButton.setAttribute("aria-busy", "true");
  buttonLabel.textContent = "Generando Excel…";
  showStatus("Generando el Excel. Esto puede tardar unos momentos.");
  statusMessage.classList.remove("error");

  try {
    const response = await fetch("/api/procesar", {
      method: "POST",
      body: formData,
    });

    if (!response.ok) {
      const contentType = response.headers.get("content-type") || "";
      const result = contentType.includes("application/json")
        ? await response.json()
        : {};
      const details = result.detalles ? `\n${result.detalles}` : "";
      const fallback =
        response.status === 413
          ? "Los archivos superan el límite de tamaño permitido por el alojamiento."
          : "No se pudo generar el Excel.";
      throw new Error(`${result.error || fallback}${details}`);
    }

    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = getDownloadName(response);
    document.body.append(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);

    const encodedInfo = response.headers.get("X-Processing-Info") || "";
    const info = encodedInfo ? decodeURIComponent(encodedInfo) : "Excel generado correctamente.";
    showStatus(
      `${info}\nLa descarga se inició. Puedes cargar otro lote y generar otro Excel sin cerrar esta página.`,
    );
  } catch (error) {
    const message =
      error instanceof TypeError
        ? "No se pudo conectar con el servidor. Verifica tu conexión e inténtalo nuevamente."
        : error.message || "Ocurrió un error al procesar los archivos.";
    showStatus(message, true);
  } finally {
    buttonLabel.textContent = "Generar y descargar Excel";
    submitButton.classList.remove("is-processing");
    submitButton.removeAttribute("aria-busy");
    updateFileList();
  }
});

updateFileList();
