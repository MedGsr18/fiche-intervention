import "./style.css";

const app = document.querySelector<HTMLDivElement>("#app");
if (!app) {
  throw new Error("Root #app introuvable");
}

app.innerHTML = `
  <div class="toolbar">
    <div>
      <h1>Fiche d'intervention — 1 page A4</h1>
      <p>À l'impression : marges « Aucune / None » et désactiver en-têtes/pieds de page.</p>
    </div>
    <div class="actions">
      <a class="btn-ghost link-btn" href="/Fiche_intervention_SAS.xlsx" download>Excel</a>
      <a class="btn-ghost link-btn" href="/Fiche_intervention_SAS.docx" download>Word</a>
      <button type="button" class="btn-ghost" id="btn-reset">Réinitialiser</button>
      <button type="button" class="btn-primary" id="btn-print">Imprimer / PDF</button>
    </div>
  </div>

  <form class="sheet" id="fiche" autocomplete="off">
    <header class="sheet-header">
      <div class="brand">
        <img
          class="brand-logo"
          src="/logo-sas-informatique.png"
          alt="SAS Informatique"
          width="180"
          height="69"
        />
        <h2 class="sheet-title">Fiche d'intervention</h2>
      </div>
      <div class="meta-grid">
        <div class="field">
          <label for="num">N° fiche</label>
          <input id="num" name="num" />
        </div>
        <div class="field">
          <label for="date">Date</label>
          <input id="date" name="date" />
        </div>
        <div class="field">
          <label for="arrivee">Arrivée</label>
          <input id="arrivee" name="arrivee" />
        </div>
        <div class="field">
          <label for="depart">Départ</label>
          <input id="depart" name="depart" />
        </div>
      </div>
    </header>

    <section class="section">
      <div class="section-head">
        <h3 class="section-title">Client & technicien</h3>
        <span class="section-num">1–2</span>
      </div>
      <div class="row-3">
        <div class="field">
          <label for="client">Nom / Société</label>
          <input id="client" name="client" />
        </div>
        <div class="field">
          <label for="contact">Contact sur place</label>
          <input id="contact" name="contact" />
        </div>
        <div class="field">
          <label for="tech">Technicien</label>
          <input id="tech" name="tech" />
        </div>
      </div>
      <div class="compact-grid">
        <div class="field">
          <label for="adresse">Adresse</label>
          <input id="adresse" name="adresse" />
        </div>
        <div class="field">
          <label for="tel">Téléphone</label>
          <input id="tel" name="tel" type="tel" />
        </div>
        <div class="field">
          <label for="email">Email</label>
          <input id="email" name="email" type="email" />
        </div>
      </div>
    </section>

    <section class="section section-equip">
      <div class="section-head">
        <h3 class="section-title">Équipement & nature</h3>
        <span class="section-num">3–4</span>
      </div>
      <div class="split-checks">
        <div class="field">
          <span class="section-label">Type de matériel (plusieurs possibles)</span>
          <div class="checks" style="margin-top: 0.8mm">
            ${check("mat-pc", "Ordinateur")}
            ${check("mat-print", "Imprimante")}
            ${check("mat-copy", "Photocopieur")}
            ${check("mat-srv", "Serveur")}
            ${check("mat-net", "Réseau / Switch")}
            ${check("mat-autre", "Autre")}
          </div>
        </div>
        <div class="field">
          <span class="section-label">Nature</span>
          <div class="checks" style="margin-top: 0.8mm">
            ${check("nat-dep", "Dépannage")}
            ${check("nat-maint", "Maintenance")}
            ${check("nat-inst", "Installation")}
            ${check("nat-conf", "Configuration")}
            ${check("nat-form", "Formation")}
            ${check("nat-autre", "Autre")}
          </div>
        </div>
      </div>
      <div class="equip-table" aria-label="Liste des équipements">
        <div class="equip-head" aria-hidden="true">
          <span>Type / description</span>
          <span>Marque / Modèle</span>
          <span>N° Série</span>
          <span>Système / OS</span>
          <span>N° Inventaire</span>
        </div>
        ${equipRow(1)}
        ${equipRow(2)}
        ${equipRow(3)}
        ${equipRow(4)}
      </div>
    </section>

    <div class="row-2 row-write">
      <section class="section section-write">
        <div class="section-head">
          <h3 class="section-title">Problème signalé</h3>
          <span class="section-num">5</span>
        </div>
        <div class="field">
          <label for="probleme" class="visually-hidden" style="position:absolute;left:-9999px">Problème</label>
          <textarea id="probleme" name="probleme" class="write" rows="5"></textarea>
        </div>
      </section>
      <section class="section section-write">
        <div class="section-head">
          <h3 class="section-title">Diagnostic</h3>
          <span class="section-num">6</span>
        </div>
        <div class="field">
          <label for="diagnostic" class="visually-hidden" style="position:absolute;left:-9999px">Diagnostic</label>
          <textarea id="diagnostic" name="diagnostic" class="write" rows="5"></textarea>
        </div>
      </section>
    </div>

    <section class="section section-write section-travaux">
      <div class="section-head">
        <h3 class="section-title">Travaux effectués</h3>
        <span class="section-num">7</span>
      </div>
      <div class="field">
        <label for="travaux" class="visually-hidden" style="position:absolute;left:-9999px">Travaux</label>
        <textarea id="travaux" name="travaux" class="write" rows="5"></textarea>
      </div>
      <div class="row-2" style="margin-top: 1.2mm; align-items: end">
        <div class="field">
          <span class="section-label">Pièces remplacées</span>
          <div class="checks" style="margin-top: 0.6mm">
            ${check("pieces-oui", "Oui")}
            ${check("pieces-non", "Non")}
          </div>
        </div>
        <div class="field">
          <label for="pieces">Détail pièces</label>
          <input id="pieces" name="pieces" />
        </div>
      </div>
    </section>

    <section class="section">
      <div class="section-head">
        <h3 class="section-title">Résultat</h3>
        <span class="section-num">8</span>
      </div>
      <div class="status-row">
        <label class="check status-ok"><input type="checkbox" name="statut" value="resolu" /> Résolu</label>
        <label class="check status-warn"><input type="checkbox" name="statut" value="partiel" /> Partiel</label>
        <label class="check status-bad"><input type="checkbox" name="statut" value="non" /> Non résolu</label>
        <label class="check"><input type="checkbox" name="statut" value="suivi" /> À suivre</label>
      </div>
      <div class="field">
        <label for="obs">Observations / recommandations</label>
        <textarea id="obs" name="obs" class="short" rows="1"></textarea>
      </div>
    </section>

    <div class="sign-row">
      <div class="sign-box">
        <strong>Signature technicien</strong>
        <div class="sign-space"></div>
        <div class="sign-line">Nom & cachet</div>
      </div>
      <div class="sign-box">
        <strong>Signature client</strong>
        <div class="sign-space"></div>
        <div class="sign-line">Nom & cachet</div>
      </div>
    </div>

    <p class="footer-note">Document confidentiel — à conserver dans le dossier client · Format 1 page A4</p>
  </form>
`;

function check(id: string, label: string): string {
  return `<label class="check"><input type="checkbox" id="${id}" name="${id}" /> ${label}</label>`;
}

function equipRow(n: number): string {
  return `
    <div class="equip-row">
      <input name="eq${n}-type" aria-label="Équipement ${n} type" />
      <input name="eq${n}-marque" aria-label="Équipement ${n} marque" />
      <input name="eq${n}-serie" aria-label="Équipement ${n} série" />
      <input name="eq${n}-os" aria-label="Équipement ${n} OS" />
      <input name="eq${n}-inv" aria-label="Équipement ${n} inventaire" />
    </div>
  `;
}

const form = document.querySelector<HTMLFormElement>("#fiche");
const printBtn = document.querySelector<HTMLButtonElement>("#btn-print");
const resetBtn = document.querySelector<HTMLButtonElement>("#btn-reset");

printBtn?.addEventListener("click", () => {
  // Hint the browser: prefer one page by ensuring sheet height is locked first
  document.documentElement.style.height = "297mm";
  window.print();
});

resetBtn?.addEventListener("click", () => {
  form?.reset();
  localStorage.removeItem("fiche-intervention");
});

const STORAGE_KEY = "fiche-intervention";

function collect(): Record<string, string | boolean> {
  const data: Record<string, string | boolean> = {};
  if (!form) return data;
  for (const el of Array.from(form.elements)) {
    if (!(el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement)) continue;
    if (!el.name) continue;
    if (el instanceof HTMLInputElement && el.type === "checkbox") {
      data[el.name] = el.checked;
    } else {
      data[el.name] = el.value;
    }
  }
  return data;
}

function restore(data: Record<string, string | boolean>) {
  if (!form) return;
  for (const [name, value] of Object.entries(data)) {
    const fields = form.elements.namedItem(name);
    if (!fields) continue;
    const el = fields instanceof RadioNodeList ? fields[0] : fields;
    if (el instanceof HTMLInputElement && el.type === "checkbox") {
      el.checked = Boolean(value);
    } else if (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement) {
      el.value = String(value ?? "");
    }
  }
}

try {
  const raw = localStorage.getItem(STORAGE_KEY);
  if (raw) restore(JSON.parse(raw) as Record<string, string | boolean>);
} catch {
  // ignore corrupt draft
}

form?.addEventListener("input", () => {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(collect()));
});

form?.addEventListener("change", () => {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(collect()));
});

form?.querySelectorAll<HTMLInputElement>('input[name="statut"]').forEach((box) => {
  box.addEventListener("change", () => {
    if (!box.checked) return;
    form.querySelectorAll<HTMLInputElement>('input[name="statut"]').forEach((other) => {
      if (other !== box) other.checked = false;
    });
    localStorage.setItem(STORAGE_KEY, JSON.stringify(collect()));
  });
});

const piecesOui = document.querySelector<HTMLInputElement>("#pieces-oui");
const piecesNon = document.querySelector<HTMLInputElement>("#pieces-non");
piecesOui?.addEventListener("change", () => {
  if (piecesOui.checked && piecesNon) piecesNon.checked = false;
});
piecesNon?.addEventListener("change", () => {
  if (piecesNon.checked && piecesOui) piecesOui.checked = false;
});
