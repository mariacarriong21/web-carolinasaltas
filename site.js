const menuToggle = document.querySelector(".menu-toggle");
const mainNav = document.querySelector("#main-nav");

if (menuToggle && mainNav) {
  menuToggle.addEventListener("click", () => {
    const isOpen = mainNav.classList.toggle("open");
    menuToggle.setAttribute("aria-expanded", String(isOpen));
    menuToggle.setAttribute("aria-label", isOpen ? "Cerrar menú" : "Abrir menú");
    menuToggle.textContent = isOpen ? "×" : "☰";
  });

  mainNav.querySelectorAll("a").forEach((link) => {
    link.addEventListener("click", () => {
      mainNav.classList.remove("open");
      menuToggle.setAttribute("aria-expanded", "false");
      menuToggle.setAttribute("aria-label", "Abrir menú");
      menuToggle.textContent = "☰";
    });
  });
}

const contactForm = document.querySelector("#contact-form");
if (contactForm) {
  contactForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const data = new FormData(contactForm);
    const contactAddress = "";
    const subject = encodeURIComponent(`[Carolinas Altas] ${data.get("subject")}`);
    const body = encodeURIComponent(
      `Hola, soy ${data.get("name")} (${data.get("email")}).\n\n${data.get("message")}`
    );
    const recipient = contactAddress ? `${contactAddress}?` : "?";
    document.querySelector("#form-status").textContent = contactAddress
      ? "Se abrirá tu aplicación de correo con el destinatario y el mensaje preparados."
      : "Se abrirá tu aplicación de correo para que elijas el destinatario y envíes el mensaje.";
    window.location.href = `mailto:${recipient}subject=${subject}&body=${body}`;
  });
}

const currentYear = document.querySelector("#current-year");
if (currentYear) currentYear.textContent = new Date().getFullYear();

const siteRoot = new URL(".", document.currentScript.src);
const sheetJsUrl = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";

function loadSheetJs() {
  if (window.XLSX) return Promise.resolve();

  return new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = sheetJsUrl;
    script.onload = resolve;
    script.onerror = () => reject(new Error("No se pudo cargar el lector de archivos Excel."));
    document.head.append(script);
  });
}

function cellText(value) {
  if (value === null || value === undefined) return "";
  if (typeof value === "number" && Number.isInteger(value)) return String(value);
  return String(value).trim();
}

function normalizeHeader(value) {
  return cellText(value).toUpperCase();
}

function readTable(workbook, sheetName) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) throw new Error(`No se encuentra la hoja «${sheetName}» en el Excel.`);

  const [headerRow, ...rows] = window.XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: ""
  });
  if (!headerRow) throw new Error(`La hoja «${sheetName}» está vacía.`);

  const headers = headerRow.map(normalizeHeader);
  return rows
    .filter((row) => row.some((value) => cellText(value)))
    .map((row) => Object.fromEntries(headers.map((header, index) => [header, cellText(row[index])])));
}

function readKeyValueSheet(workbook, sheetName) {
  const rows = window.XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
    header: 1,
    raw: true,
    defval: ""
  });
  const values = new Map();
  rows.forEach(([key, value]) => {
    const normalizedKey = normalizeHeader(key);
    if (normalizedKey) values.set(normalizedKey, cellText(value));
  });
  return values;
}

function isAvailable(value) {
  const text = cellText(value);
  return Boolean(text && !["—", "–", "-"].includes(text));
}

function renderNames(list, value, fallback) {
  list.replaceChildren();
  const names = cellText(value).split(/\r?\n/).map((name) => name.trim()).filter(Boolean);
  (names.length ? names : [fallback]).forEach((name) => {
    const item = document.createElement("li");
    item.textContent = name;
    list.append(item);
  });
}

function renderPresident(container, period, name, role, photoPath) {
  const entry = document.createElement("article");
  entry.className = "president-entry";

  const photo = createPhotoFrame(photoPath, name, "president-photo");

  const details = document.createElement("div");
  const recordYear = document.createElement("div");
  recordYear.className = "record-year";
  recordYear.textContent = role ? `${period} · Presidencia ${role}` : `Presidencia · ${period}`;

  const heading = document.createElement("h3");
  heading.textContent = name || "Nombre pendiente";

  details.append(recordYear, heading);
  entry.append(photo, details);
  container.append(entry);
}

function appendRecord(container, label, title, description) {
  const article = document.createElement("article");
  article.className = "record";

  const recordYear = document.createElement("div");
  recordYear.className = "record-year";
  recordYear.textContent = label;

  const content = document.createElement("div");
  const heading = document.createElement("h3");
  heading.textContent = title;
  content.append(heading);

  if (description) {
    const paragraph = document.createElement("p");
    paragraph.textContent = description;
    content.append(paragraph);
  }

  article.append(recordYear, content);
  container.append(article);
}

function historyYears(beauties, monuments) {
  return [...new Set(
    [...beauties, ...monuments]
      .map((record) => record["AÑO"])
    .filter((year) => year && !["2020", "2021"].includes(year))
  )].sort((a, b) => Number(b) - Number(a));
}

function renderHistoryIndex(container, beauties, monuments) {
  container.replaceChildren();
  historyYears(beauties, monuments).forEach((year) => {
    const link = document.createElement("a");
    link.className = "history-year-link";
    link.href = `historia/historia-anio.html?year=${encodeURIComponent(year)}`;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    link.textContent = year;
    container.append(link);
  });
}

function appendHistorySection(container, title) {
  const section = document.createElement("section");
  section.className = "history-detail-section";
  const heading = document.createElement("h2");
  heading.textContent = title;
  const grid = document.createElement("div");
  grid.className = "history-photo-grid";
  section.append(heading, grid);
  container.append(section);
  return grid;
}

function localImagePath(value) {
  const path = cellText(value);
  if (!isAvailable(path)) return "";

  try {
    const url = new URL(path, siteRoot);
    return url.origin === window.location.origin ? url.href : "";
  } catch {
    return "";
  }
}

function createPhotoFrame(photoPath, alt, className) {
  const frame = document.createElement("div");
  frame.className = className;
  const placeholder = document.createElement("div");
  placeholder.className = "photo-placeholder";
  placeholder.textContent = "Foto pendiente";

  const image = document.createElement("img");
  image.alt = alt;
  image.loading = "lazy";
  const imageUrl = localImagePath(photoPath);
  image.hidden = !imageUrl;
  if (imageUrl) {
    image.addEventListener("load", () => {
      placeholder.hidden = true;
    }, { once: true });
    image.addEventListener("error", () => {
      image.hidden = true;
    }, { once: true });
    image.src = imageUrl;
  }
  frame.append(image, placeholder);
  return frame;
}

function appendHistoryPhoto(grid, label, title, description, photoPath) {
  const figure = document.createElement("figure");
  figure.className = "history-photo-card";
  const frame = createPhotoFrame(photoPath, `${label}: ${title}`, "history-photo-frame");

  const caption = document.createElement("figcaption");
  const category = document.createElement("div");
  category.className = "eyebrow";
  category.textContent = label;
  const heading = document.createElement("h3");
  heading.textContent = title;
  caption.append(category, heading);
  if (description) {
    const details = document.createElement("p");
    details.textContent = description;
    caption.append(details);
  }

  figure.append(frame, caption);
  grid.append(figure);
}

function renderHistoryYear(container, year, beauties, monuments) {
  container.replaceChildren();
  const beautyRecord = beauties.find((record) => record["AÑO"] === year);
  const yearMonuments = monuments.filter((record) => record["AÑO"] === year);
  const monumentsByType = new Map(
    yearMonuments
      .filter((record) => isAvailable(record["TIPO"]))
      .map((record) => [record["TIPO"].toUpperCase(), record])
  );

  const monumentsGrid = appendHistorySection(container, "Monumentos");
  [
    ["ADULTA", "Monumento adulto"],
    ["INFANTIL", "Monumento infantil"]
  ].forEach(([type, label]) => {
    const record = monumentsByType.get(type);
    const title = record && isAvailable(record["LEMA"]) ? record["LEMA"] : `${label} pendiente`;
    const description = record
      ? [record["CATEGORÍA"], record["ARTISTA"], record["PREMIO"]].filter(isAvailable).join(" · ")
      : "Información pendiente de completar en el Excel.";
    appendHistoryPhoto(
      monumentsGrid,
      label,
      title,
      description,
      record ? record["FOTO"] : ""
    );
  });

  const beautiesGrid = appendHistorySection(container, "Bellezas");
  [
    ["ADULTA", "Bellea adulta"],
    ["INFANTIL", "Bellea infantil"]
  ].forEach(([type, label]) => {
    const name = beautyRecord && isAvailable(beautyRecord[type]) ? beautyRecord[type] : "Nombre pendiente";
    appendHistoryPhoto(
      beautiesGrid,
      label,
      name,
      isAvailable(name) ? "" : "Información pendiente de completar en el Excel.",
      beautyRecord ? beautyRecord[`FOTO ${type}`] : ""
    );
  });
}

function renderCurrentMonuments(container, year, monuments) {
  const currentMonuments = monuments.filter((record) => record["AÃ‘O"] === year);
  container.replaceChildren();
  [
    ["ADULTA", "Monumento adulto"],
    ["INFANTIL", "Monumento infantil"]
  ].forEach(([type, label]) => {
    const record = currentMonuments.find((item) => normalizeHeader(item["TIPO"]) === type);
    const title = record && isAvailable(record["LEMA"]) ? record["LEMA"] : `${label} pendiente`;
    const description = record
      ? [record["CATEGORÃA"], record["ARTISTA"], record["PREMIO"]].filter(isAvailable).join(" Â· ")
      : "InformaciÃ³n pendiente de completar en el Excel.";
    appendHistoryPhoto(container, label, title, description, record ? record["FOTO"] : "");
  });
}

function renderFireArchive(container, records) {
  container.replaceChildren();
  records
    .filter((record) => isAvailable(record["AÑO"]) && isAvailable(record["NOMBRE"]))
    .sort((a, b) => Number(b["AÑO"]) - Number(a["AÑO"]))
    .forEach((record) => {
      const entry = document.createElement("article");
      entry.className = "fire-entry";

      const year = document.createElement("div");
      year.className = "record-year";
      year.textContent = record["AÑO"];

      const photo = createPhotoFrame(
        record["FOTO"],
        `${record["AÑO"]}: ${record["NOMBRE"]}`,
        "fire-photo-frame"
      );

      const details = document.createElement("div");
      const name = document.createElement("h3");
      name.textContent = record["NOMBRE"];
      details.append(name);
      if (isAvailable(record["CARGO"])) {
        const role = document.createElement("p");
        role.textContent = record["CARGO"];
        details.append(role);
      }

      entry.append(year, photo, details);
      container.append(entry);
    });
}

function renderCommissionLists(records) {
  document.querySelectorAll("[data-commission-list]").forEach((list) => {
    const type = normalizeHeader(list.dataset.commissionList);
    const names = records
      .filter((record) => normalizeHeader(record["COMISION"]) === type && isAvailable(record["NOMBRE"]))
      .map((record) => record["NOMBRE"]);
    renderNames(list, names.join("\n"), "Listado de nombres pendiente de recibir.");
  });
}

function calendarDate(value) {
  if (typeof value !== "number") return cellText(value) || "Por confirmar";

  const date = window.XLSX.SSF.parse_date_code(value);
  return date ? `${date.d}/${date.m}/${date.y}` : cellText(value);
}

function renderCalendar(container, records) {
  container.replaceChildren();
  const events = records.filter((record) => isAvailable(record["ACTO"]));

  if (!events.length) {
    const empty = document.createElement("article");
    empty.className = "event";
    const date = document.createElement("div");
    date.className = "event-date";
    date.textContent = "Por confirmar";
    const details = document.createElement("div");
    const title = document.createElement("h3");
    title.textContent = "Actos pendientes";
    const description = document.createElement("p");
    description.textContent = "Añade los actos en la hoja CALENDARIO del Excel.";
    details.append(title, description);
    empty.append(date, details);
    container.append(empty);
    return;
  }

  events.forEach((record) => {
    const event = document.createElement("article");
    event.className = "event";

    const date = document.createElement("div");
    date.className = "event-date";
    date.textContent = isAvailable(record["FECHA"]) ? calendarDate(record["FECHA"]) : "Por confirmar";

    const details = document.createElement("div");
    const title = document.createElement("h3");
    title.textContent = record["ACTO"];
    details.append(title);
    if (isAvailable(record["DESCRIPCION"])) {
      const description = document.createElement("p");
      description.textContent = record["DESCRIPCION"];
      details.append(description);
    }

    event.append(date, details);
    container.append(event);
  });
}

async function loadSeasonData() {
  await loadSheetJs();

  const response = await fetch(new URL("WEB-CAROLINAS-ALTAS.xlsx", siteRoot));
  if (!response.ok) {
    throw new Error(`No se pudo cargar el archivo Excel (${response.status}).`);
  }

  const workbook = window.XLSX.read(await response.arrayBuffer(), { type: "array" });
  const currentData = readKeyValueSheet(workbook, "ACTUALIDAD");
  const year = currentData.get("AÑO");
  if (!year || !/^\d{4}$/.test(year)) throw new Error("La hoja ACTUALIDAD no contiene un año válido.");

  document.querySelectorAll(".topline-right").forEach((element) => {
    element.textContent = `Alicante · Hogueras ${year}`;
  });

  const heroKicker = document.querySelector(".hero-kicker");
  if (heroKicker) heroKicker.textContent = `Hoguera Carolinas Altas · ${year}`;

  if (document.body.dataset.page === "inicio") {
    document.title = `Hoguera Carolinas Altas | Hogueras ${year}`;
  }

  if (document.body.dataset.page === "calendario") {
    document.title = `Calendario ${year} | Hoguera Carolinas Altas`;
    const description = document.querySelector('meta[name="description"]');
    if (description) {
      description.content = `Calendario de actos y actividades de la Hoguera Carolinas Altas en ${year}.`;
    }
    const calendarYear = document.querySelector("[data-season-year]");
    if (calendarYear) calendarYear.textContent = year;
    const juneDate = document.querySelector("[data-season-month]");
    if (juneDate) juneDate.textContent = `Junio ${year}`;
  }

  document.querySelectorAll("[data-actualidad-field]").forEach((element) => {
    const field = element.dataset.actualidadField;
    if (element.matches("ul")) {
      renderNames(element, currentData.get(field) || "", "Listado pendiente de confirmar.");
    } else {
      element.textContent = currentData.get(field) || "Nombre pendiente";
    }
  });

  const currentMonuments = document.querySelector("[data-current-monuments]");
  if (currentMonuments) {
    const seasonYear = document.querySelector("[data-season-year]");
    if (seasonYear) seasonYear.textContent = year;
    renderCurrentMonuments(currentMonuments, year, readTable(workbook, "MONUMENTOS"));
  }

  document.querySelectorAll("[data-actualidad-photo]").forEach((element) => {
    const field = element.dataset.actualidadPhoto;
    element.replaceWith(createPhotoFrame(currentData.get(field) || "", field, "actuality-photo-frame"));
  });

  const historyArchive = document.querySelector("[data-history-archive]");
  if (historyArchive) {
    renderHistoryIndex(historyArchive, readTable(workbook, "BELLEZAS"), readTable(workbook, "MONUMENTOS"));
  }

  const historyDetail = document.querySelector("[data-history-detail]");
  if (historyDetail) {
    const year = new URLSearchParams(window.location.search).get("year");
    const beauties = readTable(workbook, "BELLEZAS");
    const monuments = readTable(workbook, "MONUMENTOS");
    const years = historyYears(beauties, monuments);
    if (!year || !/^\d{4}$/.test(year) || !years.includes(year)) {
      throw new Error("El año de Historia no existe en el Excel o no es válido.");
    }

    renderHistoryYear(historyDetail, year, beauties, monuments);
    const yearIndex = years.indexOf(year);
    const currentYearLabel = document.querySelector("[data-history-year-current]");
    if (currentYearLabel) currentYearLabel.textContent = year;
    [
      ["[data-history-previous]", years[yearIndex + 1], "previous"],
      ["[data-history-next]", years[yearIndex - 1], "next"]
    ].forEach(([selector, neighborYear, direction]) => {
      const link = document.querySelector(selector);
      if (!link) return;
      if (!neighborYear) {
        link.hidden = true;
        link.removeAttribute("href");
        return;
      }
      link.href = `historia/historia-anio.html?year=${encodeURIComponent(neighborYear)}`;
      link.textContent = direction === "previous" ? `← ${neighborYear}` : `${neighborYear} →`;
      link.setAttribute("aria-label", `Ir al año ${neighborYear}`);
    });
    const title = document.querySelector("[data-history-year-title]");
    if (title) title.textContent = `Historia · ${year}`;
    const breadcrumb = document.querySelector("[data-history-year-breadcrumb]");
    if (breadcrumb) breadcrumb.textContent = year;
    document.title = `Historia ${year} | Hoguera Carolinas Altas`;
  }

  const fireArchive = document.querySelector("[data-fire-archive]");
  if (fireArchive) renderFireArchive(fireArchive, readTable(workbook, "FUEGO"));

  const commissionLists = document.querySelector("[data-commission-list]");
  if (commissionLists) renderCommissionLists(readTable(workbook, "COMISIONADOS"));

  const calendarEvents = document.querySelector("[data-calendar-events]");
  if (calendarEvents) renderCalendar(calendarEvents, readTable(workbook, "CALENDARIO"));

  const presidentList = document.querySelector("[data-presidency-records]");
  if (presidentList) {
    presidentList.replaceChildren();
    readTable(workbook, "PRESIDENTES").forEach((record) => {
      if (isAvailable(record["PRESIDENCIA"]) && isAvailable(record["NOMBRE"])) {
        renderPresident(presidentList, record["PRESIDENCIA"], record["NOMBRE"], "", record["FOTO"]);
      }
    });
    if (isAvailable(currentData.get("PRESIDENTE INFANTIL"))) {
      renderPresident(
        presidentList,
        year,
        currentData.get("PRESIDENTE INFANTIL"),
        "infantil",
        currentData.get("FOTO PRESIDENTE INFANTIL")
      );
    }
  }
}

loadSeasonData().catch((error) => {
  console.error("Error al cargar los datos del Excel:", error);
  let status = document.querySelector("#data-status");
  if (!status) {
    status = document.createElement("div");
    status.id = "data-status";
    status.className = "page-note";
    status.setAttribute("role", "alert");
    document.querySelector("main")?.prepend(status);
  }
  if (status) {
    status.hidden = false;
    status.textContent = "No se pudieron cargar los datos de WEB-CAROLINAS-ALTAS.xlsx. Comprueba que el archivo esté junto a la web, que la página se abra desde un servidor y que haya conexión para cargar el lector de Excel.";
  }
});
