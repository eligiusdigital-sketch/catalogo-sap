document.addEventListener("DOMContentLoaded", () => {
  const EXCEL_FILE_PATH = "materiales.xlsx?v=" + Date.now();

  // Selectores de Navegación (Tabs)
  const btnTabMateriales = document.getElementById("btnTabMateriales");
  const btnTabCompradores = document.getElementById("btnTabCompradores");
  const viewMateriales = document.getElementById("viewMateriales");
  const viewCompradores = document.getElementById("viewCompradores");

  // Selectores del DOM de Cuadrículas y Controles
  const catalogGrid = document.getElementById("catalogGrid");
  const buyersGrid = document.getElementById("buyersGrid");
  const txtBuscar = document.getElementById("txtBuscar");
  const selCategoria = document.getElementById("selCategoria");
  const selGrupo = document.getElementById("selGrupo");

  // Selectores de la Ventana Emergente Dividida
  const productModal = document.getElementById("productModal");
  const closeModalBtn = document.getElementById("closeModalBtn");
  const modalImageContainer = document.getElementById("modalImageContainer");
  const modalBadgeCat = document.getElementById("modalBadgeCat");
  const modalBadgeGrp = document.getElementById("modalBadgeGrp");
  const modalTitle = document.getElementById("modalTitle");
  const modalSpecCodigo = document.getElementById("modalSpecCodigo");
  const modalSpecUnidad = document.getElementById("modalSpecUnidad");
  const modalSpecGrupo = document.getElementById("modalSpecGrupo");
  const modalDescription = document.getElementById("modalDescription");
  const btnCopiarGrande = document.getElementById("btnCopiarGrande");

  let categoriasLista = [];
  let gruposLista = [];
  let materialesLista = [];

  // INTERCAMBIO DE PANTALLAS
  btnTabMateriales.addEventListener("click", () => {
    btnTabMateriales.classList.add("active");
    btnTabCompradores.classList.remove("active");
    viewMateriales.classList.add("active");
    viewCompradores.classList.remove("active");
  });

  btnTabCompradores.addEventListener("click", () => {
    btnTabCompradores.classList.add("active");
    btnTabMateriales.classList.remove("active");
    viewCompradores.classList.add("active");
    viewMateriales.classList.remove("active");
  });

  // LECTURA DEL EXCEL MULTIPESTAÑA
  async function cargarExcelLocal() {
    try {
      const respuesta = await fetch(EXCEL_FILE_PATH);
      if (!respuesta.ok) throw new Error("No se pudo mapear el archivo Excel.");

      const arrayBuffer = await respuesta.arrayBuffer();
      const data = new Uint8Array(arrayBuffer);
      const workbook = XLSX.read(data, { type: "array" });

      const nombrePestanaCategorias = workbook.SheetNames.find(
        (n) =>
          n
            .toLowerCase()
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "") === "categorias",
      );
      const nombrePestanaGrupos = workbook.SheetNames.find(
        (n) =>
          n
            .toLowerCase()
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "") === "grupos",
      );
      const nombrePestanaMateriales = workbook.SheetNames.find(
        (n) =>
          n
            .toLowerCase()
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "") === "materiales",
      );
      const nombrePestanaCompradores = workbook.SheetNames.find(
        (n) =>
          n
            .toLowerCase()
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "") === "compradores",
      );

      // 1. Cargar Categorías
      if (nombrePestanaCategorias) {
        const jsonCat = XLSX.utils.sheet_to_json(
          workbook.Sheets[nombrePestanaCategorias],
        );
        selCategoria.innerHTML = '<option value="todos">-- Todas --</option>';
        jsonCat.forEach((fila) => {
          const key = Object.keys(fila).find(
            (k) =>
              k
                .toLowerCase()
                .normalize("NFD")
                .replace(/[\u0300-\u036f]/g, "") === "categoria",
          );
          if (key && fila[key]) {
            const val = fila[key].toString().trim();
            if (!categoriasLista.includes(val)) {
              categoriasLista.push(val);
              const opt = document.createElement("option");
              opt.value = val;
              opt.textContent = val;
              selCategoria.appendChild(opt);
            }
          }
        });
      }

      // 2. Cargar Grupos
      if (nombrePestanaGrupos) {
        const jsonGrp = XLSX.utils.sheet_to_json(
          workbook.Sheets[nombrePestanaGrupos],
        );
        jsonGrp.forEach((fila) => {
          const cCode =
            fila[Object.keys(fila).find((k) => k.toLowerCase() === "codigo")];
          const cName =
            fila[Object.keys(fila).find((k) => k.toLowerCase() === "nombre")];
          const cPadre =
            fila[Object.keys(fila).find((k) => k.toLowerCase() === "padre")];
          if (cCode && cName && cPadre) {
            gruposLista.push({
              codigo: cCode.toString().trim(),
              nombre: cName.toString().trim(),
              padre: cPadre.toString().trim(),
            });
          }
        });
      }

      // 3. Cargar Materiales
      if (nombrePestanaMateriales) {
        const jsonMat = XLSX.utils.sheet_to_json(
          workbook.Sheets[nombrePestanaMateriales],
        );
        catalogGrid.innerHTML = "";
        jsonMat.forEach((fila, idx) => {
          const keyCodigo = Object.keys(fila).find(
            (k) => k.toLowerCase() === "codigo",
          );
          const keyNombre = Object.keys(fila).find(
            (k) => k.toLowerCase() === "nombre",
          );
          if (!keyCodigo || !keyNombre || !fila[keyCodigo] || !fila[keyNombre])
            return;

          const item = {
            id: idx + 1,
            codigo: fila[keyCodigo].toString().trim(),
            nombre: fila[keyNombre].toString().trim(),
            categoria:
              fila[
                Object.keys(fila).find((k) => k.toLowerCase() === "categoria")
              ] || "",
            grupoCodigo:
              fila[
                Object.keys(fila).find((k) => k.toLowerCase() === "grupocodigo")
              ] || "",
            grupoNombre:
              fila[
                Object.keys(fila).find((k) => k.toLowerCase() === "gruponombre")
              ] || "",
            unidad:
              fila[
                Object.keys(fila).find((k) => k.toLowerCase() === "unidad")
              ] || "UN",
            imagen:
              fila[
                Object.keys(fila).find((k) => k.toLowerCase() === "imagen")
              ] || "",
            descripcion:
              fila[
                Object.keys(fila).find((k) => k.toLowerCase() === "descripcion")
              ] || "",
          };

          materialesLista.push(item);

          const card = document.createElement("div");
          card.className = "product-card";
          card.setAttribute("data-nombre", item.nombre.toLowerCase());
          card.setAttribute("data-categoria", item.categoria);
          card.setAttribute("data-grupocodigo", item.grupoCodigo);

          const estiloImg =
            item.imagen !== ""
              ? `style="background-image: url('${item.imagen}')"`
              : "";
          const textoImg = item.imagen !== "" ? "" : "[ Sin Imagen ]";

          card.innerHTML = `
                        <div class="card-image-box" ${estiloImg}>${textoImg}</div>
                        <div class="card-info">
                            <h3 class="p-nombre">${item.nombre}</h3>
                            <p class="p-grupo"><strong>Grupo:</strong> ${item.grupoCodigo} ${item.grupoNombre}</p>
                            <div class="p-code-action">
                                <span class="p-codigo">${item.codigo}</span>
                                <button class="btn-copiar">Copiar</button>
                            </div>
                        </div>
                    `;
          card.addEventListener("click", () => openModalDetails(item));
          card.querySelector(".btn-copiar").addEventListener("click", (e) => {
            e.stopPropagation();
            ejecutarcopiado(item.codigo, e.target);
          });
          catalogGrid.appendChild(card);
        });
      }

      // 4. Cargar Compradores
      if (nombrePestanaCompradores) {
        const jsonBuy = XLSX.utils.sheet_to_json(
          workbook.Sheets[nombrePestanaCompradores],
        );
        buyersGrid.innerHTML = "";

        jsonBuy.forEach((fila) => {
          const nombre =
            fila[Object.keys(fila).find((k) => k.toLowerCase() === "nombre")];
          const telefono =
            fila[
              Object.keys(fila).find((k) => k.toLowerCase() === "telefono")
            ] || "N/A";
          const correo =
            fila[Object.keys(fila).find((k) => k.toLowerCase() === "correo")] ||
            "N/A";
          const categoria =
            fila[
              Object.keys(fila).find((k) => k.toLowerCase() === "categoria")
            ] || "GENERAL";
          const imagen =
            fila[Object.keys(fila).find((k) => k.toLowerCase() === "imagen")] ||
            "";

          if (!nombre) return;

          const cardB = document.createElement("div");
          cardB.className = "buyer-card";

          const estiloAvatar =
            imagen !== "" ? `style="background-image: url('${imagen}')"` : "";
          const letraAvatar = imagen !== "" ? "" : renameToChar(nombre);

          cardB.innerHTML = `
                        <div class="buyer-portrait-box" ${estiloAvatar}>${letraAvatar}</div>
                        <div class="buyer-info-box">
                            <span class="b-tag">${categoria}</span>
                            <h3 class="b-name">${nombre}</h3>
                            <a href="tel:${telefono}" class="b-info">📞 ${telefono}</a>
                            <a href="mailto:${correo}" class="b-info">✉ ${correo}</a>
                        </div>
                    `;
          buyersGrid.appendChild(cardB);
        });
      }

      ejecutarFiltradoGlobal();
    } catch (error) {
      console.error(error);
      catalogGrid.innerHTML = `<div class="no-results-msg" style="color:red; font-weight:bold;">Error de sincronización con materiales.xlsx.</div>`;
    }
  }

  function renameToChar(str) {
    return str ? str.toString().charAt(0) : "";
  }

  // FILTRADO DE INTERFAZ
  selCategoria.addEventListener("change", function () {
    const catSel = this.value;
    selGrupo.innerHTML =
      '<option value="todos">-- Todos los Grupos --</option>';
    if (catSel === "todos") {
      selGrupo.disabled = true;
    } else {
      selGrupo.disabled = false;
      gruposLista
        .filter((g) => g.padre === catSel)
        .forEach((g) => {
          const opt = document.createElement("option");
          opt.value = g.codigo;
          opt.textContent = `${g.codigo} - ${g.nombre}`;
          selGrupo.appendChild(opt);
        });
    }
    ejecutarFiltradoGlobal();
  });

  selGrupo.addEventListener("change", ejecutarFiltradoGlobal);
  txtBuscar.addEventListener("input", ejecutarFiltradoGlobal);

  function ejecutarFiltradoGlobal() {
    const query = txtBuscar.value.toLowerCase().trim();
    const catFiltro = selCategoria.value;
    const grpFiltro = selGrupo.value;
    let visibles = 0;

    Array.from(catalogGrid.querySelectorAll(".product-card")).forEach(
      (card) => {
        const cNom = card.getAttribute("data-nombre") || "";
        const cCat = card.getAttribute("data-categoria") || "";
        const cGrp = card.getAttribute("data-grupocodigo") || "";

        if (
          cNom.startsWith(query) &&
          (catFiltro === "todos" || cCat === catFiltro) &&
          (grpFiltro === "todos" || cGrp === grpFiltro)
        ) {
          card.style.display = "flex";
          visibles++;
        } else {
          card.style.display = "none";
        }
      },
    );

    const msg = catalogGrid.querySelector(".no-results-msg");
    if (visibles === 0 && materialesLista.length > 0) {
      if (!msg) {
        const div = document.createElement("div");
        div.className = "no-results-msg";
        div.textContent = "No hay materiales que inicien con ese criterio.";
        catalogGrid.appendChild(div);
      }
    } else if (msg) {
      msg.remove();
    }
  }

  // CONTROL DEL MODAL DIVIDIDO HORIZONTAL (70% IMAGEN / 30% TEXTOS)
  function openModalDetails(item) {
    if (item.imagen && item.imagen.trim() !== "") {
      modalImageContainer.innerHTML = `<img src="${item.imagen}" alt="${item.nombre}">`;
    } else {
      modalImageContainer.innerHTML = `<div class="modal-pane-placeholder">[ No hay imagen disponible para este material ]</div>`;
    }

    modalBadgeCat.textContent = item.categoria || "N/A";
    modalBadgeGrp.textContent = `${item.grupoCodigo} - ${item.grupoNombre}`;
    modalTitle.textContent = item.nombre;
    modalSpecCodigo.textContent = item.codigo;
    modalSpecUnidad.textContent = item.unidad;
    modalSpecGrupo.textContent = `${item.grupoCodigo} ${item.grupoNombre}`;

    modalDescription.textContent = item.descripcion
      ? item.descripcion.replace(/\\n/g, "\n")
      : "No se ha ingresado una descripción técnica extendida.";

    btnCopiarGrande.onclick = () =>
      ejecutarcopiado(item.codigo, btnCopiarGrande, true);
    productModal.classList.add("active");
  }

  closeModalBtn.addEventListener("click", () =>
    productModal.classList.remove("active"),
  );
  productModal.addEventListener("click", (e) => {
    if (e.target === productModal) productModal.classList.remove("active");
  });

  function ejecutarcopiado(txt, btn, esG = false) {
    navigator.clipboard.writeText(txt).then(() => {
      btn.textContent = esG ? "¡Código Copiado!" : "✔";
      btn.classList.add("copied");
      setTimeout(() => {
        btn.textContent = esG ? "Copiar Código para SAP" : "Copiar";
        btn.classList.remove("copied");
      }, 1200);
    });
  }

  cargarExcelLocal();
});
