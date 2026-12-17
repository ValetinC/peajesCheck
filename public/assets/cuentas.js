const accountsList = document.querySelector("#accounts-list");
const accountsCount = document.querySelector("#accounts-count");
const resultsCount = document.querySelector("#accounts-results-count");
const searchInput = document.querySelector("#accounts-search");
const alphabetIndex = document.querySelector("#alphabet-index");
const resetFilter = document.querySelector("#reset-accounts-filter");
const accountIndex = document.querySelector("#account-index");
const accountSave = document.querySelector("#account-save");
const accountCancel = document.querySelector("#account-cancel");
const statusMessage = document.querySelector("#accounts-status");

let cuentas = [];
let activeLetter = "";

const accountFields = [
  ["tarjeta", "#account-tarjeta"],
  ["tag", "#account-tag"],
  ["dominio", "#account-dominio"],
  ["cuenta", "#account-cuenta"],
  ["chofer", "#account-chofer"],
  ["observaciones", "#account-observaciones"],
];

function showStatus(message, isError = false) {
  statusMessage.hidden = false;
  statusMessage.textContent = message;
  statusMessage.classList.toggle("error", isError);
}

function persistAccounts() {
  localStorage.setItem("clasificador_peajes_cuentas", JSON.stringify(cuentas));
  renderAccounts();
}

function readAccountForm() {
  const cuenta = {};
  for (const [field, selector] of accountFields) {
    cuenta[field] = document.querySelector(selector).value.trim() || null;
  }
  return cuenta;
}

function clearAccountForm() {
  accountIndex.value = "";
  for (const [, selector] of accountFields) {
    document.querySelector(selector).value = "";
  }
  accountSave.textContent = "Agregar cuenta";
  accountCancel.hidden = true;
}

function editAccount(index) {
  const cuenta = cuentas[index];
  accountIndex.value = String(index);
  for (const [field, selector] of accountFields) {
    document.querySelector(selector).value = cuenta[field] ?? "";
  }
  accountSave.textContent = "Guardar cambios";
  accountCancel.hidden = false;
  document.querySelector("#account-form").scrollIntoView({ block: "nearest" });
}

function accountSearchValue(cuenta) {
  return [
    cuenta.tarjeta,
    cuenta.tag,
    cuenta.dominio,
    cuenta.cuenta,
    cuenta.chofer,
    cuenta.observaciones,
  ].map((value) => String(value ?? "")).join(" ").toLowerCase();
}

function firstLetter(cuenta) {
  const value = String(cuenta.dominio || cuenta.chofer || cuenta.tag || cuenta.tarjeta || "").trim();
  return /^\d/.test(value) ? "#" : value.charAt(0).toUpperCase();
}

function renderAlphabetIndex() {
  alphabetIndex.replaceChildren();
  const letters = new Set(cuentas.map(firstLetter).filter(Boolean));
  const alphabet = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M",
    "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "#"];

  for (const letter of alphabet) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "alphabet-button";
    button.textContent = letter;
    button.disabled = !letters.has(letter);
    button.classList.toggle("active", activeLetter === letter);
    button.addEventListener("click", () => {
      activeLetter = activeLetter === letter ? "" : letter;
      renderAccounts();
    });
    alphabetIndex.append(button);
  }
}

function renderAccounts() {
  const query = searchInput.value.trim().toLowerCase();
  const filtered = cuentas
    .map((cuenta, originalIndex) => ({ cuenta, originalIndex }))
    .filter(({ cuenta }) => {
      const matchesSearch = !query || accountSearchValue(cuenta).includes(query);
      const matchesLetter = !activeLetter || firstLetter(cuenta) === activeLetter;
      return matchesSearch && matchesLetter;
    })
    .sort((left, right) => {
      const leftKey = firstLetter(left.cuenta) + " " + accountSearchValue(left.cuenta);
      const rightKey = firstLetter(right.cuenta) + " " + accountSearchValue(right.cuenta);
      return leftKey.localeCompare(rightKey, "es");
    });

  accountsCount.textContent = `${cuentas.length} ${cuentas.length === 1 ? "cuenta" : "cuentas"}`;
  resultsCount.textContent = `${filtered.length} ${filtered.length === 1 ? "resultado" : "resultados"}`;
  resetFilter.hidden = !query && !activeLetter;

  accountsList.replaceChildren(
    ...filtered.map(({ cuenta, originalIndex }) => {
      const row = document.createElement("tr");
      for (const field of ["tarjeta", "tag", "dominio", "cuenta", "chofer", "observaciones"]) {
        const cell = document.createElement("td");
        cell.textContent = cuenta[field] ?? "";
        row.append(cell);
      }

      const actions = document.createElement("td");
      actions.className = "account-actions";

      const edit = document.createElement("button");
      edit.type = "button";
      edit.className = "account-action";
      edit.textContent = "Editar";
      edit.addEventListener("click", () => editAccount(originalIndex));

      const remove = document.createElement("button");
      remove.type = "button";
      remove.className = "account-action danger";
      remove.textContent = "Eliminar";
      remove.addEventListener("click", () => {
        if (!window.confirm("¿Eliminar esta cuenta?")) return;
        cuentas.splice(originalIndex, 1);
        persistAccounts();
        clearAccountForm();
        showStatus("Cuenta eliminada.");
      });

      actions.append(edit, remove);
      row.append(actions);
      return row;
    }),
  );

  renderAlphabetIndex();
}

accountSave.addEventListener("click", () => {
  const cuenta = readAccountForm();
  if (!cuenta.tag && !cuenta.tarjeta) {
    showStatus("La cuenta debe tener al menos una tarjeta o un TAG.", true);
    document.querySelector("#account-tag").focus();
    return;
  }
  const index = accountIndex.value === "" ? -1 : Number(accountIndex.value);
  if (index >= 0) cuentas[index] = cuenta;
  else cuentas.push(cuenta);
  persistAccounts();
  clearAccountForm();
  showStatus(index >= 0 ? "Cuenta actualizada." : "Cuenta agregada.");
});

accountCancel.addEventListener("click", clearAccountForm);
searchInput.addEventListener("input", renderAccounts);
resetFilter.addEventListener("click", () => {
  searchInput.value = "";
  activeLetter = "";
  renderAccounts();
});

async function loadAccounts() {
  const stored = localStorage.getItem("clasificador_peajes_cuentas");
  if (stored !== null) {
    try {
      const parsed = JSON.parse(stored);
      if (Array.isArray(parsed)) cuentas = parsed;
    } catch {
      localStorage.removeItem("clasificador_peajes_cuentas");
    }
  }

  if (stored === null) {
    try {
      const response = await fetch("/api/cuentas");
      if (response.ok) {
        const result = await response.json();
        if (Array.isArray(result.cuentas)) {
          cuentas = result.cuentas;
          localStorage.setItem(
            "clasificador_peajes_cuentas",
            JSON.stringify(cuentas),
          );
        }
      }
    } catch {
      showStatus("No se pudo cargar la lista inicial de cuentas.", true);
    }
  }
  renderAccounts();
}

loadAccounts();
