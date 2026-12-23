// Champ « plusieurs dates » : un calendrier, un bouton Ajouter, et les dates choisies en étiquettes.
// Les dates sont gardées au format de l'app : JJ/MM/AAAA.
class ChampDates {
    constructor(conteneur, options = {}) {
        this.conteneur = conteneur;
        this.suggestions = options.suggestions || (() => []);
        this.liste = [];
        conteneur.innerHTML = `
            <div class="date-multi-saisie">
                <input type="date" class="form-control date-multi-input">
                <button type="button" class="btn btn-secondary date-multi-ajouter">إضافة</button>
            </div>
            <div class="date-multi-suggestions"></div>
            <div class="date-multi-liste"></div>`;
        this.input = conteneur.querySelector('.date-multi-input');
        this.input.addEventListener('change', () => this.ajouterDepuisCalendrier());
        conteneur.querySelector('.date-multi-ajouter').addEventListener('click', () => this.ajouterDepuisCalendrier());
        conteneur.addEventListener('click', (e) => {
            const retirer = e.target.closest('[data-retirer]');
            if (retirer) { this.retirer(retirer.dataset.retirer); return; }
            const sugg = e.target.closest('[data-suggestion]');
            if (sugg) this.basculer(sugg.dataset.suggestion);
        });
    }

    static cle(txt) {
        const m = String(txt).trim().match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
        return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : String(txt).trim();
    }

    static texte(iso) {
        const [a, m, j] = iso.split('-');
        return `${j}/${m}/${a}`;
    }

    ajouterDepuisCalendrier() {
        if (!this.input.value) return;
        this.ajouter(ChampDates.texte(this.input.value));
        this.input.value = '';
    }

    ajouter(txt) {
        const cle = ChampDates.cle(txt);
        if (!this.liste.some(d => ChampDates.cle(d) === cle)) this.liste.push(ChampDates.texte(cle).includes('undefined') ? txt : ChampDates.texte(cle));
        this.afficher();
    }

    retirer(txt) {
        const cle = ChampDates.cle(txt);
        this.liste = this.liste.filter(d => ChampDates.cle(d) !== cle);
        this.afficher();
    }

    basculer(txt) {
        const cle = ChampDates.cle(txt);
        if (this.liste.some(d => ChampDates.cle(d) === cle)) this.retirer(txt); else this.ajouter(txt);
    }

    definir(dates) {
        this.liste = [];
        (dates || []).forEach(d => this.ajouter(d));
        this.afficher();
    }

    dates() {
        return [...this.liste];
    }

    desactiver(oui) {
        this.conteneur.classList.toggle('disabled', !!oui);
        this.conteneur.querySelectorAll('input, button').forEach(el => { el.disabled = !!oui; });
    }

    afficher() {
        const echapper = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
        const choisies = new Set(this.liste.map(d => ChampDates.cle(d)));
        this.liste.sort((a, b) => ChampDates.cle(a).localeCompare(ChampDates.cle(b)));
        const sugg = [...new Set(this.suggestions().map(d => ChampDates.cle(d)))].sort();
        this.conteneur.querySelector('.date-multi-suggestions').innerHTML = sugg.length
            ? `<span class="muted">أيام الامتحانات:</span>` + sugg.map(c =>
                `<button type="button" class="date-sugg${choisies.has(c) ? ' active' : ''}" data-suggestion="${ChampDates.texte(c)}">${ChampDates.texte(c)}</button>`).join('')
            : '';
        this.conteneur.querySelector('.date-multi-liste').innerHTML = this.liste.length
            ? this.liste.map(d => `<span class="date-chip">${echapper(d)}<button type="button" data-retirer="${echapper(d)}" aria-label="حذف">×</button></span>`).join('')
            : '<span class="muted">لم يتم اختيار أي يوم بعد.</span>';
    }
}

class ApplicationAffectation {
    static CRENEAUX_DEFAUT = [
        { debut: '08:00', fin: '12:00' }, { debut: '14:00', fin: '18:00' },
        { debut: '08:00', fin: '10:00' }, { debut: '10:30', fin: '12:30' },
        { debut: '14:00', fin: '16:00' }, { debut: '16:30', fin: '18:30' }
    ];

    constructor() {
        this.professeurs = [];
        this.salles = [];
        this.matieres = [];
        this.affectations = [];
        this.reserves = [];          // surveillants de réserve : { matiere, date_heure, periode, professeur }
        this.dates_examens = [];
        this.type_examen = "امتحان عادي";
        this.selectedProfessorIndex = null;
        this.selectedSubjects = new Set();
        this.sallesConfig = [];      // [{ nom, profs }] ; profs vide = nombre général
        this.creneaux = ApplicationAffectation.CRENEAUX_DEFAUT.map(c => ({ ...c }));
        this.historique = [];        // états précédents pour « تراجع »
        this.vueResultats = 'matiere';
        this.sessions = null;        // { active, liste: [{ id, nom, annee, cree, modifie, archivee, data }] }
        this.porteeBilan = 'session';

        this.init();
    }

    init() {
        const joursExamens = () => this.joursExamens().map(j => j.date);
        this.joursIndispo = new ChampDates(document.getElementById('unavailabilityDays'), { suggestions: joursExamens });
        this.bindEvents();
        this.chargerEtablissement();
        this.loadFromLocalStorage();
        this.ajusterSalles();
        this.chargerSessions();
        this.updateStats();
        this.updateStatus("جاهز • نظام توزيع الأساتذة");
    }

    bindEvents() {
        // Navigation
        document.querySelectorAll('.nav-tab').forEach(tab => {
            tab.addEventListener('click', (e) => this.switchTab(e.currentTarget.dataset.tab));
        });

        document.getElementById('mobileMenuBtn').addEventListener('click', () => {
            document.querySelector('.nav-tabs').classList.toggle('active');
        });

        // Boutons Accueil
        document.getElementById('startConfig').addEventListener('click', () => {
            this.switchTab('professeurs');
        });

        // Boutons Professeurs
        document.getElementById('importExcelBtn').addEventListener('click', () => this.importerExcel());
        document.getElementById('addProfessorBtn').addEventListener('click', () => this.showProfessorModal());
        document.getElementById('editProfessorBtn').addEventListener('click', () => this.modifierProfesseur());
        document.getElementById('deleteProfessorBtn').addEventListener('click', () => this.supprimerProfesseur());
        document.getElementById('deleteAllProfessorsBtn').addEventListener('click', () => this.supprimerTousLesProfesseurs());
        document.getElementById('manageUnavailabilityBtn').addEventListener('click', () => this.gererIndisponibilites());
        document.getElementById('deleteUnavailabilityBtn').addEventListener('click', () => this.supprimerIndisponibilite());

        // Les réglages (salles, réserve, contraintes) sont mémorisés dès qu'ils changent
        ['examType', 'roomCount', 'profsPerRoom', 'reserveCount', 'maxPerDay', 'constraint1', 'constraint2', 'constraint3', 'constraint4', 'constraint5', 'constraint6']
            .forEach(id => document.getElementById(id).addEventListener('change', () => this.saveToLocalStorage()));

        // Équité
        document.getElementById('rebalanceBtn').addEventListener('click', () => this.reequilibrer());

        // Annulation : bouton de la barre de statut et Ctrl+Z (hors champs de saisie)
        document.getElementById('undoBtn').addEventListener('click', () => this.annuler());
        document.addEventListener('keydown', (e) => {
            if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'z' &&
                !e.target.closest('input, textarea, select, [contenteditable]') && !Swal.isVisible()) {
                e.preventDefault();
                this.annuler();
            }
        });

        // Salles
        document.getElementById('roomCount').addEventListener('change', () => { this.ajusterSalles(); this.saveToLocalStorage(); });
        document.getElementById('profsPerRoom').addEventListener('change', () => this.majResumeSalles());
        document.getElementById('editRoomsBtn').addEventListener('click', () => this.ouvrirSalles());
        document.getElementById('addRoomBtn').addEventListener('click', () => this.ajouterLigneSalle());
        document.getElementById('saveRoomsBtn').addEventListener('click', () => this.sauverSalles());
        document.getElementById('sallesTableBody').addEventListener('click', (e) => {
            const btn = e.target.closest('.del-salle');
            if (btn) { btn.closest('tr').remove(); this.majLignesSalles(); }
        });
        document.getElementById('sallesTableBody').addEventListener('input', () => this.majLignesSalles());
        document.querySelectorAll('#sallesModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('sallesModal'));
        });

        // Résultats : vue par matière / par professeur
        document.querySelectorAll('#vueBar .seg-btn').forEach(btn => btn.addEventListener('click', () => {
            this.vueResultats = btn.dataset.vue;
            this.afficherResultats();
        }));
        document.getElementById('vueProfsSearch').addEventListener('input', () => this.afficherVueProfs());
        document.getElementById('vueProfs').addEventListener('click', (e) => {
            const ajout = e.target.closest('.add-seance');
            if (ajout) { this.ajouterSeanceProf(ajout.dataset.prof); return; }
            const cellule = e.target.closest('.cell-prof');
            if (cellule) this.ouvrirEditionAffectation(cellule);
        });

        // Bilan final
        document.getElementById('bilanPdfBtn').addEventListener('click', () => this.genererBilanPdf());
        const graphe = document.getElementById('bilanChart');
        graphe.addEventListener('mousemove', (e) => this.survolBilan(e));
        graphe.addEventListener('mouseleave', () => { document.getElementById('bilanTooltip').hidden = true; this.survolBilan(null); });
        document.querySelectorAll('#bilanPortee .seg-btn').forEach(btn => btn.addEventListener('click', () => {
            if (btn.disabled) return;
            this.porteeBilan = btn.dataset.portee;
            this.afficherBilan();
        }));

        // Sessions d'examen
        document.getElementById('sessionBtn').addEventListener('click', () => this.ouvrirGestionSessions());
        document.getElementById('newSessionBtn').addEventListener('click', () => this.ouvrirNouvelleSession());
        document.getElementById('showArchivedSessions').addEventListener('change', () => this.afficherSessions());
        document.getElementById('createSessionBtn').addEventListener('click', () => this.creerSession());
        document.getElementById('sessionsList').addEventListener('click', (e) => {
            const btn = e.target.closest('[data-act]');
            const item = e.target.closest('.session-item');
            if (!item) return;
            const id = item.dataset.id;
            const act = btn ? btn.dataset.act : (id !== this.sessions.active ? 'ouvrir' : null);
            if (act === 'ouvrir') this.ouvrirSession(id);
            else if (act === 'renommer') this.renommerSession(id);
            else if (act === 'dupliquer') this.ouvrirNouvelleSession(id);
            else if (act === 'archiver') this.basculerArchive(id);
            else if (act === 'supprimer') this.supprimerSession(id);
        });
        document.querySelectorAll('#newSessionModal input[name="nsMode"], #nsAffect, #nsSource').forEach(el =>
            el.addEventListener('change', () => this.majNouvelleSessionUI()));
        ['sessionsModal', 'newSessionModal'].forEach(id => document.querySelectorAll(`#${id} .close-btn`).forEach(btn =>
            btn.addEventListener('click', () => this.closeModal(id))));

        // Modification manuelle : clic sur un nom (ou une case vide) du tableau des résultats
        document.getElementById('assignmentsTableBody').addEventListener('click', (e) => {
            const cellule = e.target.closest('.cell-prof');
            if (cellule) this.ouvrirEditionAffectation(cellule);
        });
        document.getElementById('applyEditAssignmentBtn').addEventListener('click', () => this.appliquerEdition());
        document.getElementById('removeAssignmentBtn').addEventListener('click', () => this.supprimerEdition());
        document.getElementById('editShowAll').addEventListener('change', () => this.remplirCandidats());
        document.getElementById('editAssignmentSelect').addEventListener('dblclick', () => this.appliquerEdition());
        document.querySelectorAll('#editAssignmentModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('editAssignmentModal'));
        });

        // Logo de l'établissement
        document.getElementById('chooseLogoBtn').addEventListener('click', () => document.getElementById('logoInput').click());
        document.getElementById('logoInput').addEventListener('change', (e) => {
            this.chargerLogo(e.target.files[0]);
            e.target.value = '';
        });
        document.getElementById('removeLogoBtn').addEventListener('click', () => {
            this.logo = '';
            this.afficherLogo();
            this.sauverEtablissement();
        });

        // Contenu de la convocation : niveau, session, colonnes du tableau
        ['convNiveau', 'convDoura', 'convColSalle', 'convColCollegues', 'convocationAvance', 'convocationNote'].forEach(id => {
            document.getElementById(id).addEventListener('change', () => this.sauverEtablissement());
        });

        // Numérotation des convocations
        ['convocationNumeroter', 'convocationNumeroDebut'].forEach(id => {
            document.getElementById(id).addEventListener('change', () => {
                this.sauverEtablissement();
                this.majConvocationUI();
            });
        });

        // Planning d'affichage
        document.getElementById('planningBtn').addEventListener('click', () => this.ouvrirPlanning());
        document.getElementById('generatePlanningBtn').addEventListener('click', () => this.genererPlanning());
        document.querySelectorAll('#planningModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('planningModal'));
        });

        // Convocations PDF
        document.getElementById('convocationBtn').addEventListener('click', () => this.ouvrirConvocations());
        document.getElementById('generateConvocationBtn').addEventListener('click', () => this.genererConvocations());
        document.querySelectorAll('#convocationModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('convocationModal'));
        });
        document.querySelectorAll('input[name="convocationMode"], #convocationMatiere, #convocationProf, #convocationTousType')
            .forEach(el => el.addEventListener('change', () => this.majConvocationUI()));

        // Infos de l'établissement : saisies une fois dans l'onglet « المؤسسة », sauvegardées en direct
        document.querySelectorAll('#etabForm input[type="text"]').forEach(input => {
            input.addEventListener('input', () => {
                this.majApercuEtablissement();
                clearTimeout(this._minuterieEtab);
                this._minuterieEtab = setTimeout(() => this.sauverEtablissement(), 600);
            });
        });
        // Depuis une fenêtre de document : aller modifier les infos de l'établissement
        document.querySelectorAll('.edit-etab-btn').forEach(btn => {
            btn.addEventListener('click', () => {
                document.querySelectorAll('.modal.active').forEach(m => m.classList.remove('active'));
                this.switchTab('etablissement');
            });
        });

        document.getElementById('extractSubjectsBtn').addEventListener('click', () => this.extraireMatieres());

        // Boutons Paramètres
        document.getElementById('generateSubjectsForm').addEventListener('click', () => this.genererFormulaireMatieres());
        document.getElementById('fillFromProfessors').addEventListener('click', () => this.remplirMatieresDepuisProfesseurs());
        document.getElementById('deleteSubjectBtn').addEventListener('click', () => this.supprimerMatiere());

        // Boutons Affectations
        document.getElementById('generateAssignmentsBtn').addEventListener('click', () => this.genererAffectations());
        document.getElementById('exportExcelBtn').addEventListener('click', () => this.showExcelConfigModal());

        // Modal Professeur
        document.getElementById('saveProfessorBtn').addEventListener('click', () => this.saveProfessor());
        document.querySelectorAll('#professorModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('professorModal'));
        });

        // Modal Indisponibilités
        document.getElementById('saveUnavailabilityBtn').addEventListener('click', () => this.saveUnavailability());
        document.querySelectorAll('#unavailabilityModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('unavailabilityModal'));
        });

        // Modal Matières
        document.getElementById('useSelectedSubjectsBtn').addEventListener('click', () => this.utiliserMatieresSelectionnees());
        document.getElementById('deleteSelectedSubjectsBtn').addEventListener('click', () => this.supprimerMatieresSelectionnees());
        document.querySelectorAll('#subjectsExtractModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('subjectsExtractModal'));
        });

        // Modal Excel
        document.getElementById('generateExcelBtn').addEventListener('click', () => this.genererExcel());
        document.getElementById('generateExportPdfBtn').addEventListener('click', () => this.genererPdfAffectations());
        document.querySelectorAll('input[name="exportScope"], #exportMatiere, #exportBilan')
            .forEach(el => el.addEventListener('change', () => this.majExportUI()));
        document.querySelectorAll('#excelConfigModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('excelConfigModal'));
        });

        // Fermer les modals en cliquant en dehors
        document.querySelectorAll('.modal').forEach(modal => {
            modal.addEventListener('click', (e) => {
                if (e.target === modal) {
                    this.closeModal(modal.id);
                }
            });
        });

        // Recherche, filtre et tri de la liste des professeurs
        this.triProfs = { cle: null, sens: 1 };
        document.getElementById('profSearch').addEventListener('input', () => this.afficherProfesseurs());
        document.getElementById('profFilter').addEventListener('change', () => this.afficherProfesseurs());
        document.querySelectorAll('#professorsTable th.sortable').forEach(th => {
            th.addEventListener('click', () => {
                const cle = th.dataset.sort;
                this.triProfs = { cle, sens: this.triProfs.cle === cle ? -this.triProfs.sens : 1 };
                this.afficherProfesseurs();
            });
        });

        // Exemption de surveillance
        document.getElementById('toggleExemptBtn').addEventListener('click', () => this.basculerExemption());
        document.getElementById('exemptCheck').addEventListener('change', () => this.majChampExemption());

        // Feuilles d'émargement
        document.getElementById('emargementBtn').addEventListener('click', () => this.ouvrirEmargement());
        document.getElementById('generateEmargementBtn').addEventListener('click', () => this.genererEmargement());
        document.querySelectorAll('#emargementModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('emargementModal'));
        });

        // Sélection de ligne dans le tableau des professeurs
        document.addEventListener('click', (e) => {
            const row = e.target.closest('tr[data-index]');
            if (row && e.target.closest('#professorsTableBody')) {
                this.selectProfessorRow(row);
            }
        });
    }

    // ========== SESSIONS D'EXAMEN ==========

    nouvelId() { return 's' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }

    sessionActive() { return this.sessions ? this.sessions.liste.find(x => x.id === this.sessions.active) : null; }

    // Ce qui appartient à une session (la liste des profs et l'établissement sont communs)
    donneesSession() {
        return {
            matieres: this.matieres, affectations: this.affectations, reserves: this.reserves,
            type_examen: this.type_examen, parametres: this.lireParametres(), salles: this.sallesConfig,
            rapport: this.rapportNonAffectes || null,
            indispos: Object.fromEntries(this.professeurs.filter(p => (p.indisponibilites || []).length).map(p => [p.nom, p.indisponibilites]))
        };
    }

    chargerSessions() {
        let st = null;
        try { st = JSON.parse(localStorage.getItem('affectation_sessions')); } catch (e) { st = null; }
        if (st && Array.isArray(st.liste)) st.liste = st.liste.filter(x => !x.supprimee); // corbeille vidée au démarrage
        if (!st || !Array.isArray(st.liste) || !st.liste.length) {
            // Première ouverture : les données actuelles deviennent la première session
            const etab = this.lireEtablissement();
            const id = this.nouvelId();
            st = { active: id, liste: [{
                id, nom: `${this.type_examen || 'امتحان'} ${etab.academicYear || ''}`.trim(),
                annee: etab.academicYear || '', cree: Date.now(), modifie: Date.now(), archivee: false, data: null
            }] };
        }
        if (!st.liste.some(x => x.id === st.active)) st.active = st.liste[0].id;
        this.sessions = st;
        this.sauverSessionCourante();   // la copie de travail est la référence pour la session active
        this.majBoutonSession();
        this.afficherBilan();
    }

    ecrireSessions() {
        try { localStorage.setItem('affectation_sessions', JSON.stringify(this.sessions)); }
        catch (e) { console.error('Sessions non enregistrées', e); }
    }

    sauverSessionCourante() {
        const s = this.sessionActive();
        if (!s) return;
        s.data = JSON.parse(JSON.stringify(this.donneesSession()));
        s.modifie = Date.now();
        this.ecrireSessions();
    }

    majBoutonSession() {
        const s = this.sessionActive();
        document.getElementById('sessionBtnNom').textContent = s ? s.nom : '—';
        document.getElementById('sessionBtnBadge').hidden = !(s && s.archivee);
    }

    appliquerSession(s) {
        const d = JSON.parse(JSON.stringify(s.data || {}));
        this.matieres = d.matieres || [];
        this.affectations = d.affectations || [];
        this.reserves = d.reserves || [];
        this.type_examen = d.type_examen || 'امتحان عادي';
        this.sallesConfig = d.salles || [];
        this.salles = this.sallesConfig.map(x => x.nom);
        this.rapportNonAffectes = d.rapport || {};
        if (d.parametres) this.appliquerParametres(d.parametres);
        document.getElementById('examType').value = this.type_examen;
        const ind = d.indispos || {};
        this.professeurs.forEach(p => { p.indisponibilites = ind[p.nom] || []; });
    }

    // Réaffiche toute l'application après un changement d'état global (session, annulation)
    rafraichirTout() {
        document.getElementById('roomCount').value = this.sallesConfig.length || document.getElementById('roomCount').value;
        this.ajusterSalles();
        document.getElementById('subjectCount').value = this.matieres.length;
        if (this.matieres.length) this.genererFormulaireMatieres();
        else document.getElementById('subjectsFormContainer').innerHTML = '';
        this.selectedProfessorIndex = null;
        this.afficherProfesseurs();
        this.updateStats();
        if (this.affectations.length === 0) document.getElementById('nonAffectesSection')?.remove();
        this.rafraichirResultats();
    }

    ouvrirSession(id, { silencieux = false } = {}) {
        const cible = this.sessions.liste.find(x => x.id === id && !x.supprimee);
        if (!cible) return;
        if (id !== this.sessions.active) {
            this.sauverSessionCourante();
            this.sessions.active = id;
            this.appliquerSession(cible);
            this.historique = [];        // l'historique d'annulation appartient à la session quittée
            this.majBoutonAnnuler();
            this.porteeBilan = 'session';
            this.rafraichirTout();
            this.saveToLocalStorage();
        }
        this.majBoutonSession();
        this.closeModal('sessionsModal');
        if (!silencieux) this.toast(`تم فتح الدورة «${this.echapper(cible.nom)}»` + (cible.archivee ? ' (مؤرشفة)' : ''), { type: 'info' });
    }

    debutSession(s) {
        const dates = ((s.data && s.data.matieres) || []).map(m => m && this.dateDepuisTexte(m.date)).filter(Boolean);
        return dates.length ? Math.min(...dates.map(d => d.getTime())) : (s.cree || 0);
    }

    infosSession(s) {
        const d = s.data || {};
        const mats = (d.matieres || []).filter(m => m && m.nom);
        const dates = mats.map(m => this.dateDepuisTexte(m.date)).filter(Boolean).sort((a, b) => a - b);
        const f = x => this.dateVersTexte(x);
        const plage = !dates.length ? 'بدون تواريخ'
            : (dates[0].getTime() === dates[dates.length - 1].getTime() ? f(dates[0]) : `من ${f(dates[0])} إلى ${f(dates[dates.length - 1])}`);
        const nAff = (d.affectations || []).length;
        return {
            plage, matieres: mats.length, nAff,
            etat: nAff ? `تم التوزيع (${nAff} حراسة)` : 'لم يتم التوزيع بعد',
            modifie: new Date(s.modifie || s.cree || Date.now()).toLocaleDateString('fr-FR')
        };
    }

    ouvrirGestionSessions() {
        this.sauverSessionCourante();
        this.afficherSessions();
        this.showModal('sessionsModal');
    }

    afficherSessions() {
        const e = t => this.echapper(t);
        const avecArchives = document.getElementById('showArchivedSessions').checked;
        const toutes = this.sessions.liste.filter(x => !x.supprimee);
        const nbArch = toutes.filter(x => x.archivee).length;
        document.getElementById('archivedCount').textContent = nbArch ? `(${nbArch})` : '';
        const liste = toutes.filter(x => avecArchives || !x.archivee || x.id === this.sessions.active)
            .sort((a, b) => (b.id === this.sessions.active) - (a.id === this.sessions.active) || this.debutSession(b) - this.debutSession(a));
        document.getElementById('sessionsList').innerHTML = liste.map(x => {
            const i = this.infosSession(x);
            const active = x.id === this.sessions.active;
            return `<div class="session-item${active ? ' active' : ''}${x.archivee ? ' archivee' : ''}" data-id="${e(x.id)}">
                <div class="session-info">
                    <div class="session-nom">${e(x.nom)}
                        ${active ? '<span class="tag tag-active">الحالية</span>' : ''}${x.archivee ? '<span class="tag">مؤرشفة</span>' : ''}</div>
                    <div class="session-meta">
                        <span>${e(x.annee || 'بدون سنة')}</span><span>${e((x.data && x.data.type_examen) || '')}</span>
                        <span>${i.matieres} مادة</span><span>${e(i.plage)}</span>
                        <span class="${i.nAff ? 'ok' : 'attente'}">${e(i.etat)}</span>
                    </div>
                </div>
                <div class="session-actions">
                    ${active ? '' : '<button type="button" class="btn-mini primaire" data-act="ouvrir">فتح</button>'}
                    <button type="button" class="btn-mini" data-act="renommer">تعديل</button>
                    <button type="button" class="btn-mini" data-act="dupliquer">نسخ</button>
                    <button type="button" class="btn-mini" data-act="archiver">${x.archivee ? 'استرجاع' : 'أرشفة'}</button>
                    <button type="button" class="btn-mini danger" data-act="supprimer">حذف</button>
                </div>
            </div>`;
        }).join('');
    }

    ouvrirNouvelleSession(sourceId = null) {
        this.sauverSessionCourante();
        const e = t => this.echapper(t);
        const etab = this.lireEtablissement();
        const src = this.sessions.liste.find(x => x.id === (sourceId || this.sessions.active));
        document.getElementById('newSessionTitle').textContent = sourceId ? 'نسخ دورة' : 'دورة جديدة';
        document.getElementById('nsNom').value = sourceId && src ? `${src.nom} (نسخة)` : '';
        document.getElementById('nsType').value = (src && src.data && src.data.type_examen) || this.type_examen || 'امتحان عادي';
        document.getElementById('nsAnnee').value = (src && src.annee) || etab.academicYear || '';
        document.getElementById('nsSource').innerHTML = this.sessions.liste.filter(x => !x.supprimee)
            .map(x => `<option value="${e(x.id)}"${src && x.id === src.id ? ' selected' : ''}>${e(x.nom)}${x.archivee ? ' (مؤرشفة)' : ''}</option>`).join('');
        document.querySelector('#newSessionModal input[name="nsMode"][value="copie"]').checked = true;
        document.getElementById('nsMatieres').checked = true;
        document.getElementById('nsSalles').checked = true;
        document.getElementById('nsIndispos').checked = false;
        document.getElementById('nsAffect').checked = false;
        this.majNouvelleSessionUI();
        this.showModal('newSessionModal');
        setTimeout(() => document.getElementById('nsNom').focus(), 50);
    }

    majNouvelleSessionUI() {
        const copie = document.querySelector('#newSessionModal input[name="nsMode"]:checked').value === 'copie';
        document.querySelectorAll('#newSessionModal .choice-card').forEach(c =>
            c.classList.toggle('selected', c.querySelector('input').checked));
        const zone = document.getElementById('nsCopieOptions');
        zone.classList.toggle('disabled', !copie);
        zone.querySelectorAll('input, select').forEach(el => { el.disabled = !copie; });
        // Copier la répartition suppose de copier aussi les matières
        const affect = document.getElementById('nsAffect').checked;
        if (copie && affect) document.getElementById('nsMatieres').checked = true;
        if (copie) document.getElementById('nsMatieres').disabled = affect;
    }

    creerSession() {
        const nom = document.getElementById('nsNom').value.trim();
        if (!nom) { Swal.fire('تنبيه', 'يرجى إدخال اسم الدورة', 'warning'); return; }
        if (this.sessions.liste.some(x => !x.supprimee && x.nom === nom)) {
            Swal.fire('تنبيه', `توجد دورة باسم «${nom}»`, 'warning');
            return;
        }
        this.sauverSessionCourante();
        const copie = document.querySelector('#newSessionModal input[name="nsMode"]:checked').value === 'copie';
        const src = copie ? this.sessions.liste.find(x => x.id === document.getElementById('nsSource').value) : null;
        const d = src ? JSON.parse(JSON.stringify(src.data || {})) : {};
        const coche = id => copie && document.getElementById(id).checked;
        const type = document.getElementById('nsType').value.trim() || 'امتحان عادي';
        const params = coche('nsSalles') && d.parametres ? d.parametres : this.lireParametres();
        const data = {
            matieres: coche('nsMatieres') ? (d.matieres || []) : [],
            affectations: coche('nsAffect') ? (d.affectations || []) : [],
            reserves: coche('nsAffect') ? (d.reserves || []) : [],
            rapport: coche('nsAffect') ? (d.rapport || null) : null,
            type_examen: type,
            parametres: { ...params, examType: type },
            salles: coche('nsSalles') ? (d.salles || []) : this.sallesConfig.map(x => ({ ...x })),
            indispos: coche('nsIndispos') ? (d.indispos || {}) : {}
        };
        const id = this.nouvelId();
        this.sessions.liste.push({
            id, nom, annee: document.getElementById('nsAnnee').value.trim(),
            cree: Date.now(), modifie: Date.now(), archivee: false, data
        });
        this.ecrireSessions();
        this.closeModal('newSessionModal');
        this.ouvrirSession(id, { silencieux: true });
        this.toast(`تم إنشاء الدورة «${this.echapper(nom)}» وفتحها` + (data.matieres.length && !data.affectations.length ? ' — عدّل التواريخ ثم ولّد التوزيع' : ''));
        this.switchTab('parametres');
    }

    async renommerSession(id) {
        const x = this.sessions.liste.find(s => s.id === id);
        if (!x) return;
        const e = t => this.echapper(t);
        const res = await Swal.fire({
            title: 'تعديل الدورة',
            html: `<div class="swal-form">
                <label for="swNom">اسم الدورة</label><input id="swNom" class="swal2-input" value="${e(x.nom)}">
                <label for="swAnnee">السنة الدراسية</label><input id="swAnnee" class="swal2-input" value="${e(x.annee || '')}" placeholder="2025-2026">
            </div>`,
            showCancelButton: true, confirmButtonText: 'حفظ', cancelButtonText: 'إلغاء',
            preConfirm: () => {
                const nom = document.getElementById('swNom').value.trim();
                if (!nom) { Swal.showValidationMessage('يرجى إدخال اسم الدورة'); return false; }
                if (this.sessions.liste.some(s => s.id !== id && !s.supprimee && s.nom === nom)) {
                    Swal.showValidationMessage('يوجد دورة بنفس الاسم'); return false;
                }
                return { nom, annee: document.getElementById('swAnnee').value.trim() };
            }
        });
        if (!res.isConfirmed) return;
        Object.assign(x, res.value);
        this.ecrireSessions();
        this.majBoutonSession();
        this.afficherSessions();
        this.afficherBilan();
        if (!document.getElementById('sessionsModal').classList.contains('active')) this.showModal('sessionsModal');
    }

    basculerArchive(id) {
        const x = this.sessions.liste.find(s => s.id === id);
        if (!x) return;
        x.archivee = !x.archivee;
        this.ecrireSessions();
        this.majBoutonSession();
        this.afficherSessions();
        this.toast(x.archivee ? `تمت أرشفة «${this.echapper(x.nom)}» — تبقى متاحة للاطلاع والطباعة` : `تم استرجاع «${this.echapper(x.nom)}»`, { type: 'info' });
    }

    supprimerSession(id) {
        const x = this.sessions.liste.find(s => s.id === id);
        const restantes = this.sessions.liste.filter(s => !s.supprimee && s.id !== id);
        if (!x) return;
        if (!restantes.length) {
            Swal.fire('تنبيه', 'لا يمكن حذف الدورة الوحيدة. أنشئ دورة أخرى أولا.', 'info');
            return;
        }
        if (id === this.sessions.active) {
            const suivante = restantes.filter(s => !s.archivee).sort((a, b) => (b.modifie || 0) - (a.modifie || 0))[0] || restantes[0];
            this.ouvrirSession(suivante.id, { silencieux: true });
        }
        x.supprimee = true;   // corbeille : récupérable jusqu'à la fermeture de l'application
        this.ecrireSessions();
        this.afficherSessions();
        this.afficherBilan();
        this.toast(`تم حذف الدورة «${this.echapper(x.nom)}»`, {
            type: 'warning', duree: 9000,
            action: { libelle: 'تراجع', fn: () => {
                x.supprimee = false;
                this.ecrireSessions();
                if (document.getElementById('sessionsModal').classList.contains('active')) this.afficherSessions();
                this.afficherBilan();
                this.toast(`تم استرجاع الدورة «${this.echapper(x.nom)}»`, { type: 'info' });
            } }
        });
    }

    // Sessions de la même année scolaire que la session active
    sessionsAnnee() {
        const cur = this.sessionActive();
        const annee = cur ? (cur.annee || '') : '';
        return this.sessions.liste.filter(x => !x.supprimee && (x.annee || '') === annee);
    }

    // Surveillances, réserves et minutes par prof dans les données d'une session
    statsSession(data) {
        const mats = data.matieres || [];
        const toutes = [...(data.affectations || []), ...(data.reserves || [])];
        const cache = {};
        const duree = nom => {
            if (nom in cache) return cache[nom];
            const m = mats.find(x => x && x.nom === nom);
            let d = m ? m.heure_debut : '', f = m ? m.heure_fin : '';
            if (!m) {
                const a = toutes.find(x => x.matiere === nom);
                [d, f] = (String((a && a.date_heure) || '').split(' ')[1] || '').split('-');
            }
            const x = this.minutes(d), y = this.minutes(f);
            return (cache[nom] = x !== null && y !== null && y > x ? y - x : 0);
        };
        const st = {};
        const g = n => (st[n] ??= { surv: 0, min: 0, res: 0, minRes: 0 });
        (data.affectations || []).forEach(a => { const v = g(a.professeur); v.surv++; v.min += duree(a.matiere); });
        (data.reserves || []).forEach(r => { const v = g(r.professeur); v.res++; v.minRes += duree(r.matiere); });
        return { st, seances: new Set((data.affectations || []).map(a => a.matiere)).size };
    }

    donneesBilanAnnuel() {
        const cur = this.sessionActive();
        const sessions = this.sessionsAnnee()
            .map(x => x.id === this.sessions.active ? { ...x, data: this.donneesSession() } : x)
            .filter(x => ((x.data && x.data.affectations) || []).length)
            .sort((a, b) => this.debutSession(a) - this.debutSession(b));
        const stats = sessions.map(x => this.statsSession(x.data));
        const noms = new Set();
        stats.forEach(t => Object.keys(t.st).forEach(n => noms.add(n)));
        this.professeurs.filter(p => !p.exempte).forEach(p => noms.add(p.nom));
        const vide = { surv: 0, min: 0, res: 0, minRes: 0 };
        const somme = (arr, k) => arr.reduce((t, v) => t + v[k], 0);
        const lignes = [...noms].map(nom => {
            const p = this.professeurs.find(x => x.nom === nom) || {};
            const par = stats.map(t => t.st[nom] || vide);
            return {
                nom, matiere: p.matiere || '', numero: p.numero || '', exempte: !!p.exempte, parSession: par,
                surv: somme(par, 'surv'), res: somme(par, 'res'), minSurv: somme(par, 'min'), minRes: somme(par, 'minRes')
            };
        }).filter(l => !(l.exempte && !l.minSurv && !l.minRes))
          .sort((a, b) => b.minSurv - a.minSurv || b.surv - a.surv || a.nom.localeCompare(b.nom, 'ar'));
        const v = lignes.map(l => l.minSurv);
        const total = v.reduce((t, x) => t + x, 0);
        return {
            annuel: true, annee: cur ? cur.annee || '' : '',
            sessions: sessions.map(x => ({ id: x.id, nom: x.nom })),
            lignes, exemptes: this.professeurs.filter(p => p.exempte),
            total, moyenne: v.length ? total / v.length : 0,
            max: v.length ? Math.max(...v) : 0, min: v.length ? Math.min(...v) : 0,
            totalRes: lignes.reduce((t, l) => t + l.minRes, 0),
            seances: stats.reduce((t, x) => t + x.seances, 0)
        };
    }

    // ========== MESSAGES ET ANNULATION ==========

    // Petit message en bas de l'écran qui disparaît seul ; avec un bouton « تراجع » si annulable.
    toast(message, { type = 'success', annulable = false, duree, action } = {}) {
        const zone = document.getElementById('toastZone');
        if (!zone) return;
        const el = document.createElement('div');
        el.className = `toast toast-${type}`;
        el.innerHTML = `<span class="toast-msg"></span>${annulable && this.historique.length ? '<button type="button" class="toast-undo">تراجع</button>' : ''}<button type="button" class="toast-close" aria-label="إغلاق">×</button>`;
        el.querySelector('.toast-msg').innerHTML = message;
        const fermer = () => { el.classList.add('sortie'); setTimeout(() => el.remove(), 250); };
        el.querySelector('.toast-close').addEventListener('click', fermer);
        if (action) {
            el.querySelector('.toast-close').insertAdjacentHTML('beforebegin', '<button type="button" class="toast-undo"></button>');
            const b = el.querySelector('.toast-undo');
            b.textContent = action.libelle;
            b.addEventListener('click', () => { fermer(); action.fn(); });
        }
        const undo = action ? el.querySelector('.toast-undo') : el.querySelector('.toast-undo');
        if (undo && !action) undo.addEventListener('click', () => { fermer(); this.annuler(); });
        if (undo) zone.querySelectorAll('.toast-undo').forEach(b => b.remove()); // seul le dernier message peut annuler
        zone.appendChild(el);
        while (zone.children.length > 3) zone.firstElementChild.remove();
        setTimeout(fermer, duree || (undo ? 7000 : 3500));
        this.updateStatus(message.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim());
    }

    // Mémorise l'état AVANT une modification, pour pouvoir revenir en arrière
    memoriser(libelle) {
        this.historique.push({
            libelle,
            etat: JSON.stringify({
                professeurs: this.professeurs, matieres: this.matieres, affectations: this.affectations,
                reserves: this.reserves, salles: this.sallesConfig, rapport: this.rapportNonAffectes || null,
                type_examen: this.type_examen
            })
        });
        if (this.historique.length > 30) this.historique.shift();
        this.majBoutonAnnuler();
    }

    majBoutonAnnuler() {
        const btn = document.getElementById('undoBtn');
        if (!btn) return;
        const dernier = this.historique[this.historique.length - 1];
        btn.disabled = !dernier;
        btn.title = dernier ? `تراجع عن: ${dernier.libelle} (Ctrl+Z)` : 'لا يوجد ما يمكن التراجع عنه';
    }

    annuler() {
        const dernier = this.historique.pop();
        if (!dernier) { this.toast('لا يوجد ما يمكن التراجع عنه', { type: 'info' }); return; }
        const etat = JSON.parse(dernier.etat);
        this.professeurs = etat.professeurs;
        this.matieres = etat.matieres;
        this.affectations = etat.affectations;
        this.reserves = etat.reserves;
        this.sallesConfig = etat.salles || [];
        this.rapportNonAffectes = etat.rapport || {};
        this.type_examen = etat.type_examen || this.type_examen;
        this.selectedProfessorIndex = null;

        document.getElementById('roomCount').value = this.sallesConfig.length || document.getElementById('roomCount').value;
        this.majResumeSalles();
        document.getElementById('subjectCount').value = this.matieres.length;
        if (this.matieres.length) this.genererFormulaireMatieres();
        else document.getElementById('subjectsFormContainer').innerHTML = '';
        this.afficherProfesseurs();
        this.updateStats();
        if (this.affectations.length === 0) document.getElementById('nonAffectesSection')?.remove();
        this.rafraichirResultats();
        this.saveToLocalStorage();
        this.majBoutonAnnuler();
        this.toast(`تم التراجع عن: ${this.echapper(dernier.libelle)}`, { type: 'info' });
    }

    // ========== GESTION DE L'INTERFACE ==========

    switchTab(tabName) {
        document.querySelectorAll('.tab-content').forEach(tab => {
            tab.classList.remove('active');
        });
        document.querySelectorAll('.nav-tab').forEach(tab => {
            tab.classList.remove('active');
        });
        document.getElementById(tabName).classList.add('active');
        document.querySelector(`[data-tab="${tabName}"]`).classList.add('active');
        document.querySelector('.nav-tabs').classList.remove('active');
        this.updateStatus(`تم التبديل إلى ${this.getTabName(tabName)}`);
    }

    getTabName(tabId) {
        const names = {
            'accueil': 'الصفحة الرئيسية',
            'etablissement': 'معلومات المؤسسة',
            'professeurs': 'الأساتذة',
            'parametres': 'الإعدادات',
            'affectations': 'التوزيع'
        };
        return names[tabId] || tabId;
    }

    showModal(modalId) {
        this.majApercuEtablissement();
        document.getElementById(modalId).classList.add('active');
    }

    closeModal(modalId) {
        document.getElementById(modalId).classList.remove('active');
    }

    updateStatus(message) {
        const statusElement = document.getElementById('statusMessage');
        if (statusElement) {
            statusElement.textContent = message;
        } else {
            console.log("Status: " + message);
        }
    }

    // ========== GESTION DES DONNÉES ==========

    // Réglages de l'onglet الإعدادات (salles, réserve, contraintes…)
    lireParametres() {
        const val = id => document.getElementById(id)?.value;
        const coche = id => !!document.getElementById(id)?.checked;
        return {
            examType: val('examType'),
            roomCount: val('roomCount'),
            profsPerRoom: val('profsPerRoom'),
            reserveCount: val('reserveCount'),
            maxPerDay: val('maxPerDay'),
            constraint1: coche('constraint1'),
            constraint2: coche('constraint2'),
            constraint3: coche('constraint3'),
            constraint4: coche('constraint4'),
            constraint5: coche('constraint5'),
            constraint6: coche('constraint6')
        };
    }

    appliquerParametres(p) {
        if (!p) return;
        ['examType', 'roomCount', 'profsPerRoom', 'reserveCount', 'maxPerDay'].forEach(id => {
            const el = document.getElementById(id);
            if (el && p[id] !== undefined && p[id] !== null && p[id] !== '') el.value = p[id];
        });
        ['constraint1', 'constraint2', 'constraint3', 'constraint4', 'constraint5', 'constraint6'].forEach(id => {
            const el = document.getElementById(id);
            if (el && typeof p[id] === 'boolean') el.checked = p[id];
        });
    }

    saveToLocalStorage() {
        const data = {
            professeurs: this.professeurs,
            matieres: this.matieres,
            affectations: this.affectations,
            reserves: this.reserves,
            type_examen: this.type_examen,
            parametres: this.lireParametres(),
            salles: this.sallesConfig,
            creneaux: this.creneaux
        };
        localStorage.setItem('affectation_app', JSON.stringify(data));
        if (this.sessions) this.sauverSessionCourante();
        this.planifierSauvegarde();
    }

    loadFromLocalStorage() {
        const data = JSON.parse(localStorage.getItem('affectation_app'));
        if (data) {
            this.professeurs = data.professeurs || [];
            this.matieres = data.matieres || [];
            this.affectations = data.affectations || [];
            this.reserves = data.reserves || [];
            this.type_examen = data.type_examen || "امتحان عادي";
            this.appliquerParametres(data.parametres);
            if (Array.isArray(data.salles)) this.sallesConfig = data.salles;
            if (Array.isArray(data.creneaux) && data.creneaux.length) this.creneaux = data.creneaux;

            this.afficherProfesseurs();
            this.updateStats();
            if (this.affectations.length > 0) this.rafraichirResultats();
            // Réafficher le formulaire des matières déjà saisies
            if (this.matieres.length > 0) {
                document.getElementById('subjectCount').value = this.matieres.length;
                this.genererFormulaireMatieres();
            }
        }
    }

    // ========== SAUVEGARDE AUTOMATIQUE DE SECOURS ==========

    donneesCompletes() {
        return {
            application: 'affectation_app',
            version: 2,
            date_export: new Date().toISOString(),
            professeurs: this.professeurs,
            matieres: this.matieres,
            affectations: this.affectations,
            reserves: this.reserves,
            type_examen: this.type_examen,
            parametres: this.lireParametres(),
            salles: this.sallesConfig,
            creneaux: this.creneaux,
            sessions: this.sessions,
            etablissement: this.lireEtablissement()
        };
    }

    // Regroupe les modifications rapprochées : une écriture 1,5 s après la dernière
    planifierSauvegarde() {
        if (!window.desktop || !window.desktop.backupSave) return;
        clearTimeout(this._minuterieSauvegarde);
        this._minuterieSauvegarde = setTimeout(() => this.sauvegarderMaintenant(), 1500);
    }

    async sauvegarderMaintenant() {
        if (!window.desktop || !window.desktop.backupSave) return;
        const res = await window.desktop.backupSave(JSON.stringify(this.donneesCompletes(), null, 2));
        const info = document.getElementById('backupInfo');
        if (!info) return;
        if (res && res.ok) {
            const d = new Date(res.date);
            info.textContent = `آخر نسخة احتياطية: ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
            info.classList.remove('backup-error');
        } else {
            info.textContent = 'تعذر حفظ النسخة الاحتياطية';
            info.classList.add('backup-error');
        }
    }

    // ========== OUTILS INDISPONIBILITÉS ==========

    // "05/12/2024", "5-12-2024" et " 5/12/2024 " deviennent tous "5/12/2024"
    normaliserDate(date) {
        const txt = String(date || '').trim();
        const parts = txt.split(/[\/\-.]/);
        if (parts.length === 3 && parts.every(p => /^\d+$/.test(p.trim()))) {
            return parts.map(p => String(parseInt(p, 10))).join('/');
        }
        return txt;
    }

    // Les matières utilisent "صباح"/"مساء", les indisponibilités "matin"/"soir"
    normaliserPeriode(periode) {
        const p = String(periode || '').trim();
        if (p === 'matin' || p === 'صباح' || p === 'ص') return 'matin';
        if (p === 'soir' || p === 'مساء' || p === 'م') return 'soir';
        return p;
    }

    estIndisponible(prof, date, periode) {
        const d = this.normaliserDate(date);
        const p = this.normaliserPeriode(periode);
        return (prof.indisponibilites || []).some(([jour, per]) =>
            this.normaliserDate(jour) === d && this.normaliserPeriode(per) === p);
    }

    // Jours d'examen (dates uniques) avec leurs périodes, tirés des matières
    joursExamens() {
        const jours = new Map(); // date normalisée -> { date, periodes:Set }
        this.matieres.forEach(m => {
            if (!m || !m.date || !String(m.date).trim()) return;
            const cle = this.normaliserDate(m.date);
            if (!jours.has(cle)) jours.set(cle, { date: String(m.date).trim(), periodes: new Set() });
            jours.get(cle).periodes.add(this.normaliserPeriode(m.periode) || 'matin');
        });
        return [...jours.values()];
    }

    // ========== INFORMATIONS DE L'ÉTABLISSEMENT ==========

    lireEtablissement() {
        const val = id => (document.getElementById(id)?.value || '').trim();
        return {
            faculty: val('faculty'),             // الوزارة
            facultyName: val('facultyName'),     // الأكاديمية
            universityName: val('universityName'), // المديرية
            ecoleName: val('ecoleName'),         // المؤسسة
            academicYear: val('academicYear'),   // السنة الدراسية
            ville: val('etabVille'),
            avance: val('convocationAvance'),
            note: document.getElementById('convocationNote')?.value || '',
            directeur: val('etabDirecteur'),
            directeurNom: val('etabDirecteurNom'),
            logo: this.logo || '',                       // image en data URL
            numeroter: !!document.getElementById('convocationNumeroter')?.checked,
            numeroDebut: val('convocationNumeroDebut'),  // prochain numéro de convocation
            niveau: val('convNiveau'),                   // niveau concerné (ex. الثالثة إعدادي)
            doura: val('convDoura'),                     // libellé de la session (ex. دورة يناير 2027)
            colSalle: document.getElementById('convColSalle') ? document.getElementById('convColSalle').checked : true,
            colCollegues: document.getElementById('convColCollegues') ? document.getElementById('convColCollegues').checked : true
        };
    }

    sauverEtablissement() {
        localStorage.setItem('affectation_etablissement', JSON.stringify(this.lireEtablissement()));
        this.planifierSauvegarde();
        this.majApercuEtablissement();
        const etat = document.getElementById('etabSaveState');
        if (etat) {
            etat.textContent = 'تم الحفظ';
            etat.classList.add('flash');
            clearTimeout(this._minuterieEtat);
            this._minuterieEtat = setTimeout(() => { etat.textContent = 'محفوظة تلقائيا'; etat.classList.remove('flash'); }, 1500);
        }
    }

    // Aperçu de l'en-tête des documents (onglet « المؤسسة ») et résumé dans les fenêtres de documents
    majApercuEtablissement() {
        const etab = this.lireEtablissement();
        const apercu = document.getElementById('etabPreview');
        if (apercu) apercu.innerHTML = this.enteteDocument(etab);
        const e = t => this.echapper(t);
        const manque = !etab.ecoleName || !etab.academicYear;
        document.querySelectorAll('.etab-summary').forEach(box => {
            box.classList.toggle('incomplet', manque);
            box.querySelector('.etab-summary-text').innerHTML = manque
                ? 'معلومات المؤسسة غير مكتملة (اسم المؤسسة أو السنة الدراسية).'
                : `<span class="muted">رأس الوثائق:</span> <b>${e(etab.ecoleName)}</b> • ${e(etab.academicYear)}${etab.logo ? ' • مع الشعار' : ''}`;
        });
    }

    chargerEtablissement(data) {
        let etab = data;
        if (!etab) {
            try { etab = JSON.parse(localStorage.getItem('affectation_etablissement')); } catch (e) { etab = null; }
        }
        if (!etab) { this.majApercuEtablissement(); return; }
        // L'ancienne valeur par défaut « مدير المؤسسة » devient « المسؤول » (ce n'est pas toujours le directeur qui signe)
        if (etab.directeur === 'مدير المؤسسة') etab = { ...etab, directeur: 'المسؤول' };
        const ids = {
            faculty: 'faculty', facultyName: 'facultyName', universityName: 'universityName',
            ecoleName: 'ecoleName', academicYear: 'academicYear', ville: 'etabVille',
            avance: 'convocationAvance', note: 'convocationNote', directeur: 'etabDirecteur',
            directeurNom: 'etabDirecteurNom', numeroDebut: 'convocationNumeroDebut',
            niveau: 'convNiveau', doura: 'convDoura'
        };
        Object.entries(ids).forEach(([cle, id]) => {
            const el = document.getElementById(id);
            if (el && etab[cle] !== undefined && etab[cle] !== '') el.value = etab[cle];
        });
        if (typeof etab.numeroter === 'boolean') document.getElementById('convocationNumeroter').checked = etab.numeroter;
        if (typeof etab.colSalle === 'boolean') document.getElementById('convColSalle').checked = etab.colSalle;
        if (typeof etab.colCollegues === 'boolean') document.getElementById('convColCollegues').checked = etab.colCollegues;
        this.logo = etab.logo || '';
        this.afficherLogo();
        this.majApercuEtablissement();
    }

    // ---------- Logo ----------

    afficherLogo() {
        const apercu = document.getElementById('logoPreview');
        if (!apercu) return;
        apercu.innerHTML = this.logo ? `<img src="${this.logo}" alt="">` : '<i class="fas fa-image"></i>';
        document.getElementById('removeLogoBtn').style.display = this.logo ? '' : 'none';
    }

    // Lit l'image choisie et la réduit (max 400 px) pour garder un fichier de données léger
    chargerLogo(fichier) {
        if (!fichier) return;
        if (!/^image\//.test(fichier.type)) {
            Swal.fire('خطأ', 'يرجى اختيار صورة (PNG أو JPG)', 'error');
            return;
        }
        const lecteur = new FileReader();
        lecteur.onload = () => {
            const img = new Image();
            img.onload = () => {
                const echelle = Math.min(1, 400 / Math.max(img.width, img.height));
                const canvas = document.createElement('canvas');
                canvas.width = Math.round(img.width * echelle);
                canvas.height = Math.round(img.height * echelle);
                canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
                this.logo = canvas.toDataURL('image/png');
                this.afficherLogo();
                this.sauverEtablissement();
            };
            img.onerror = () => Swal.fire('خطأ', 'تعذر قراءة الصورة', 'error');
            img.src = lecteur.result;
        };
        lecteur.readAsDataURL(fichier);
    }

    // ========== CONVOCATIONS (PDF) ==========

    echapper(txt) {
        return String(txt ?? '').replace(/[&<>"']/g, c =>
            ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    }

    // "5/12/2024" -> objet Date (ou null si le format n'est pas reconnu)
    dateDepuisTexte(txt) {
        const p = this.normaliserDate(txt).split('/');
        if (p.length !== 3) return null;
        let [j, m, a] = p.map(Number);
        if (a < 100) a += 2000;
        const d = new Date(a, m - 1, j);
        return isNaN(d) ? null : d;
    }

    // Date JS -> "15/06/2026"
    dateVersTexte(d) {
        return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
    }

    // "15/06/2026" -> "2026-06-15" (format du calendrier) ; "" si non reconnu
    dateVersIso(txt) {
        const d = this.dateDepuisTexte(txt);
        if (!d) return '';
        return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    }

    // "2026-06-15" -> "15/06/2026"
    isoVersTexte(iso) {
        const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
        return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso || '');
    }

    jourSemaine(txt) {
        const d = this.dateDepuisTexte(txt);
        return d ? ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'][d.getDay()] : '';
    }

    // Toutes les séances de surveillance, enrichies (date, horaire, collègues), triées par date
    seancesSurveillance() {
        const infoMatiere = {};
        this.matieres.forEach(m => { if (m && m.nom) infoMatiere[m.nom] = m; });

        // Surveillants + réserves (une réserve n'a pas de salle)
        const toutes = [
            ...this.affectations.map(a => ({ ...a, reserve: false })),
            ...(this.reserves || []).map(r => ({ ...r, salle: '', reserve: true }))
        ];
        return toutes.map(a => {
            const m = infoMatiere[a.matiere];
            let date = m ? m.date : '';
            let debut = m ? m.heure_debut : '';
            let fin = m ? m.heure_fin : '';
            if (!m && a.date_heure) { // repli : "date hh:mm-hh:mm"
                const [d, h = ''] = String(a.date_heure).split(' ');
                date = d;
                [debut, fin] = h.split('-');
            }
            const collegues = a.reserve ? [] : this.affectations
                .filter(b => b.matiere === a.matiere && b.salle === a.salle && b.professeur !== a.professeur)
                .map(b => b.professeur);
            const t = this.dateDepuisTexte(date);
            return {
                professeur: a.professeur,
                matiere: a.matiere,
                salle: a.salle,
                reserve: a.reserve,
                date: String(date || '').trim(),
                jour: this.jourSemaine(date),
                debut: debut || '',
                fin: fin || '',
                periode: this.normaliserPeriode(a.periode || (m && m.periode)),
                collegues,
                tri: (t ? t.getTime() : 0) + (debut ? parseInt(debut.replace(':', ''), 10) : 0)
            };
        }).sort((x, y) => x.tri - y.tri);
    }

    ouvrirConvocations() {
        if (!this.affectations || this.affectations.length === 0) {
            Swal.fire('تنبيه', 'لا يوجد توزيع بعد. يرجى توليد التوزيع أولاً', 'warning');
            return;
        }
        const seances = this.seancesSurveillance();

        const matieres = [...new Set(seances.map(s => s.matiere))];
        document.getElementById('convocationMatiere').innerHTML = matieres.map(m => {
            const n = new Set(seances.filter(s => s.matiere === m).map(s => s.professeur)).size;
            return `<option value="${this.echapper(m)}">${this.echapper(m)} (${n} أستاذ)</option>`;
        }).join('');

        const profs = [...new Set(seances.map(s => s.professeur))].sort((a, b) => a.localeCompare(b, 'ar'));
        document.getElementById('convocationProf').innerHTML = profs.map(p => {
            const n = seances.filter(s => s.professeur === p).length;
            return `<option value="${this.echapper(p)}">${this.echapper(p)} (${n} حصة)</option>`;
        }).join('');

        const dateInput = document.getElementById('convocationDate');
        if (!dateInput.value) {
            const d = new Date();
            dateInput.value = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
        }

        this.majConvocationUI();
        this.showModal('convocationModal');
    }

    majConvocationUI() {
        const mode = document.querySelector('input[name="convocationMode"]:checked').value;
        document.getElementById('convocationMatiereGroup').style.display = mode === 'matiere' ? '' : 'none';
        document.getElementById('convocationProfGroup').style.display = mode === 'prof' ? '' : 'none';
        document.getElementById('convocationTousGroup').style.display = mode === 'tous' ? '' : 'none';
        document.querySelectorAll('#convocationModal .choice-card').forEach(c =>
            c.classList.toggle('selected', c.querySelector('input').checked));

        const pages = this.pagesConvocation();
        document.querySelector('#convocationInfo span').textContent =
            `سيحتوي ملف PDF على ${pages.length} صفحة (استدعاء واحد في كل صفحة).`;

        const numeroter = document.getElementById('convocationNumeroter').checked;
        const champ = document.getElementById('convocationNumeroDebut');
        champ.disabled = !numeroter;
        const debut = Math.max(1, parseInt(champ.value, 10) || 1);
        document.getElementById('convocationNumeroApercu').textContent = numeroter && pages.length
            ? `(الأرقام من ${String(debut).padStart(3, '0')} إلى ${String(debut + pages.length - 1).padStart(3, '0')})` : '';
    }

    // Liste des convocations à imprimer : [{ professeur, seances: [...] }]
    pagesConvocation() {
        const mode = document.querySelector('input[name="convocationMode"]:checked').value;
        const seances = this.seancesSurveillance();
        const parProf = liste => {
            const map = new Map();
            liste.forEach(s => {
                if (!map.has(s.professeur)) map.set(s.professeur, []);
                map.get(s.professeur).push(s);
            });
            return [...map.entries()]
                .sort((a, b) => a[0].localeCompare(b[0], 'ar'))
                .map(([professeur, ss]) => ({ professeur, seances: ss }));
        };

        if (mode === 'matiere') {
            const m = document.getElementById('convocationMatiere').value;
            return parProf(seances.filter(s => s.matiere === m));
        }
        if (mode === 'prof') {
            const p = document.getElementById('convocationProf').value;
            return parProf(seances.filter(s => s.professeur === p));
        }
        if (document.getElementById('convocationTousType').value === 'matiere') {
            const matieres = [...new Set(seances.map(s => s.matiere))];
            return matieres.flatMap(m => parProf(seances.filter(s => s.matiere === m)));
        }
        return parProf(seances);
    }

    nomFichierConvocation(pages) {
        const mode = document.querySelector('input[name="convocationMode"]:checked').value;
        let nom = 'استدعاءات_جميع_الأساتذة';
        if (mode === 'matiere') nom = `استدعاءات_${document.getElementById('convocationMatiere').value}`;
        if (mode === 'prof') nom = `استدعاء_${pages[0]?.professeur || ''}`;
        return nom.replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, '_') + '.pdf';
    }

    async genererConvocations() {
        const pages = this.pagesConvocation();
        if (pages.length === 0) {
            Swal.fire('تنبيه', 'لا توجد استدعاءات لهذا الاختيار', 'warning');
            return;
        }
        this.sauverEtablissement();
        const ok = await this.imprimerDocument(this.documentConvocations(pages), this.nomFichierConvocation(pages),
            document.getElementById('generateConvocationBtn'));
        if (!ok) return;
        // La prochaine série de convocations continue la numérotation
        if (document.getElementById('convocationNumeroter').checked) {
            const champ = document.getElementById('convocationNumeroDebut');
            champ.value = Math.max(1, parseInt(champ.value, 10) || 1) + pages.length;
            this.sauverEtablissement();
        }
        this.closeModal('convocationModal');
        this.toast(`تم حفظ ${pages.length} استدعاء في ملف PDF`);
    }

    // Transforme un document HTML en PDF (application desktop) ou ouvre l'impression (navigateur).
    // Renvoie true si le PDF a été créé / l'impression lancée.
    async imprimerDocument(html, nomFichier, bouton) {
        html = html.replace('</style>', this.cssEntete() + '</style>');
        if (window.desktop && window.desktop.savePdf) {
            if (bouton) bouton.disabled = true;
            try {
                const res = await window.desktop.savePdf(html, nomFichier);
                if (res.ok) {
                    this.updateStatus(`تم حفظ الملف: ${res.path}`);
                    return true;
                }
                if (!res.canceled) Swal.fire('خطأ', `تعذر إنشاء ملف PDF: ${res.error || ''}`, 'error');
                return false;
            } finally {
                if (bouton) bouton.disabled = false;
            }
        }
        const url = URL.createObjectURL(new Blob([html], { type: 'text/html' }));
        const w = window.open(url, '_blank');
        if (!w) {
            Swal.fire('تنبيه', 'يرجى السماح بالنوافذ المنبثقة', 'warning');
            return false;
        }
        w.addEventListener('load', () => {
            w.document.fonts.ready.then(() => { w.focus(); w.print(); });
        });
        return true;
    }

    // En-tête officiel commun (convocations et planning) : institution | logo | année + numéro
    enteteDocument(etab, numero, date) {
        const e = t => this.echapper(t);
        const dateDoc = date === undefined ? this.dateDocument() : date;
        return `
                <header class="entete entete3">
                    <div class="inst">
                        <div class="royaume">المملكة المغربية</div>
                        ${etab.faculty ? `<div>${e(etab.faculty)}</div>` : ''}
                        ${etab.facultyName ? `<div>${e(etab.facultyName)}</div>` : ''}
                        ${etab.universityName ? `<div>${e(etab.universityName)}</div>` : ''}
                        ${etab.ecoleName ? `<div class="ecole">${e(etab.ecoleName)}</div>` : ''}
                    </div>
                    <div class="logo">${etab.logo ? `<img src="${etab.logo}" alt="">` : ''}</div>
                    <div class="meta">
                        ${etab.academicYear ? `<div><span>السنة الدراسية:</span> <b><bdi dir="ltr">${e(etab.academicYear)}</bdi></b></div>` : ''}
                        ${dateDoc ? `<div><span>التاريخ:</span> <b><bdi dir="ltr">${e(dateDoc)}</bdi></b></div>` : ''}
                        ${numero !== undefined ? `<div><span>رقم:</span> ${numero}</div>` : ''}
                    </div>
                </header>`;
    }

    // Date portée sur les documents : la date choisie pour les convocations, sinon aujourd'hui
    dateDocument() {
        const dv = document.getElementById('convocationDate')?.value; // AAAA-MM-JJ
        if (dv) { const [a, m, j] = dv.split('-'); return `${j}/${m}/${a}`; }
        return this.dateVersTexte(new Date());
    }

    // Mise en page de l'en-tête, ajoutée à tous les PDF : trois colonnes de largeur fixe, contenu centré
    cssEntete() {
        return `
    .entete.entete3 { display: grid; grid-template-columns: 38% 24% 38%; align-items: center; justify-content: stretch; gap: 0; }
    .entete3 > div { text-align: center; min-width: 0; }
    .entete3 .inst { text-align: center; }
    .entete3 .logo { display: flex; align-items: center; justify-content: center; padding: 0 2mm; }
    .entete3 .logo img { max-width: 100%; max-height: 30mm; }
    .entete3 .meta { text-align: center; direction: rtl; white-space: normal; }
`;
    }

    // Fusion des dates : pour chaque ligne, nombre de lignes consécutives du même jour
    // (0 si la ligne prolonge le groupe précédent) et numéro du groupe (pour l'alternance des couleurs)
    groupesParDate(liste, cle) {
        const res = [];
        let groupe = -1;
        for (let i = 0; i < liste.length; i++) {
            const k = cle(liste[i]);
            if (i > 0 && k && k === cle(liste[i - 1])) { res.push({ span: 0, groupe }); continue; }
            let n = 1;
            while (k && i + n < liste.length && cle(liste[i + n]) === k) n++;
            res.push({ span: n, groupe: ++groupe });
        }
        return res;
    }

    documentConvocations(pages) {
        const e = t => this.echapper(t);
        const etab = this.lireEtablissement();
        const base = location.href.replace(/[^/]*$/, '');
        const typeExamen = this.type_examen || 'الامتحان';
        const avance = parseInt(etab.avance, 10);

        let dateEmission = '';
        const dv = document.getElementById('convocationDate').value; // AAAA-MM-JJ
        if (dv) { const [a, m, j] = dv.split('-'); dateEmission = `${j}/${m}/${a}`; }
        const colSalle = etab.colSalle !== false;
        const colCollegues = etab.colCollegues !== false;

        const infoProf = nom => this.professeurs.find(p => p.nom === nom) || {};

        const numeroDebut = Math.max(1, parseInt(etab.numeroDebut, 10) || 1);
        const page = ({ professeur, seances }, indexPage) => {
            const prof = infoProf(professeur);
            const numero = etab.numeroter ? String(numeroDebut + indexPage).padStart(3, '0') : '';
            // Plus il y a de séances, plus la mise en page se resserre ; au-delà, la suite passe en page 2
            const densite = seances.length > 10 ? ' tres-compact' : (seances.length > 5 ? ' compact' : '');
            // Autres surveillants de la salle : une colonne chacun (المراقب الثاني، الثالث...)
            const nbAutres = colCollegues ? Math.max(0, ...seances.map(s => s.collegues.length)) : 0;
            const rangs = ['الثاني', 'الثالث', 'الرابع', 'الخامس', 'السادس'];
            const badgeRes = '<span class="badge-res">احتياطي</span>';
            const grp = this.groupesParDate(seances, s => this.normaliserDate(s.date));
            const lignes = seances.map((s, i) => `
                <tr${grp[i].groupe % 2 ? ' class="alt"' : ''}>
                    <td class="c">${i + 1}</td>
                    ${grp[i].span ? `<td class="nowrap date-cell"${grp[i].span > 1 ? ` rowspan="${grp[i].span}"` : ''}>${s.jour ? `<span class="jour">${e(s.jour)}</span> ` : ''}${e(s.date)}</td>` : ''}
                    <td><b>${e(s.matiere)}</b>${!colSalle && s.reserve ? ' ' + badgeRes : ''}</td>
                    <td class="c ltr nowrap">${e(s.debut)}${s.fin ? ' - ' + e(s.fin) : ''}</td>
                    ${colSalle ? `<td class="c nowrap">${s.reserve ? badgeRes : e(s.salle)}</td>` : ''}
                    ${colCollegues ? Array.from({ length: nbAutres }, (_, k) => `<td class="small nowrap">${s.collegues[k] ? e(s.collegues[k]) : '—'}</td>`).join('') : ''}
                </tr>`).join('');

            // Largeurs des colonnes selon celles qui sont affichées
            const cols = [['ر.ت', 5, 'c'], ['التاريخ', 22, ''], ['المادة', 22, ''], ['التوقيت', 15, 'c']];
            if (colSalle) cols.push(['القاعة', 11, 'c']);
            for (let k = 0; k < nbAutres; k++) cols.push([`المراقب ${rangs[k] || k + 2}`, nbAutres > 1 ? 17 : 25, 'c']);
            const total = cols.reduce((t, c) => t + c[1], 0);
            const entetes = cols.map(([t, w, c]) => `<th${c ? ` class="${c}"` : ''} style="width:${(w * 100 / total).toFixed(1)}%">${t}</th>`).join('');

            const consignes = [
                Number.isInteger(avance) && avance > 0
                    ? `عليكم الحضور إلى مركز الامتحان <b>${avance} دقيقة</b> قبل موعد إجراء الامتحان حسب التوقيت المحدد أعلاه.`
                    : 'عليكم الحضور إلى مركز الامتحان قبل موعد إجراء الامتحان حسب التوقيت المحدد أعلاه.',
                'الالتزام بالجدولة أعلاه.'
            ];
            if (seances.some(s => s.reserve)) {
                consignes.push('بالنسبة للحصص المشار إليها بـ <b>«احتياطي»</b>: الحضور في الموعد والبقاء رهن إشارة الإدارة طيلة مدة الامتحان.');
            }
            if (etab.note.trim()) consignes.push(e(etab.note.trim()).replace(/\n/g, '<br>'));

            const qualite = e(etab.directeur || 'المسؤول');
            const niveau = etab.niveau ? ` لمستوى <b>${e(etab.niveau)}</b>` : '';
            const doura = etab.doura ? ` – <b>${e(etab.doura)}</b> –` : '';
            const annee = etab.academicYear ? ` برسم السنة الدراسية <bdi dir="ltr">${e(etab.academicYear)}</bdi>` : '';

            return `
            <section class="page${densite}">
                ${this.enteteDocument(etab, numero ? `<b><bdi dir="ltr">${numero}</bdi></b>` : '............', dateEmission)}

                <div class="adresse">
                    <div class="de">من ${qualite}</div>
                    <div class="a">إلى</div>
                    <div class="dest">
                        <div><span>الأستاذ(ة):</span> <b class="nom">${e(professeur)}</b></div>
                        <div class="ligne2">
                            ${prof.numero ? `<div><span>ر.ت:</span> <b>${e(prof.numero)}</b></div>` : ''}
                            ${prof.matiere ? `<div><span>مادة التدريس:</span> <b>${e(prof.matiere)}</b></div>` : ''}
                        </div>
                    </div>
                </div>

                <div class="objet"><span>الموضوع:</span> استدعاء لمراقبة إجراء ${e(typeExamen)}.</div>
                <div class="salut">سلام تام بوجود مولانا الإمام دام له النصر والتمكين</div>

                <p class="texte">
                    وبعد، ففي إطار الإجراءات المتعلقة بتنظيم ${e(typeExamen)}${niveau}${doura}${annee}،
                    وتفعيلا للمقتضيات التنظيمية المرتبطة بتنظيم هذه الامتحانات، وخاصة المقتضيات الواردة بالمقرر الوزاري
                    والمراسلات الوزارية الواردة في هذا الشأن، يشرفني استدعاؤكم للمشاركة في مراقبة إجراء ${e(typeExamen)}،
                    وذلك وفق التواريخ والمواقيت المبينة أسفله:
                </p>

                <table class="seances">
                    <thead><tr>${entetes}</tr></thead>
                    <tbody>${lignes}</tbody>
                </table>

                <p class="texte">ولي اليقين أنكم ستؤدون هذه المهمة بما تتطلبه من جدية ومسؤولية، وذلك لما عهد فيكم من خدمة صالح الناشئة التعليمية.</p>
                <p class="texte fin">وتقبلوا فائق التقدير والاحترام، والسلام.</p>

                <footer class="pied">
                    <div class="fait">
                        ${etab.ville || dateEmission ? `حرر ${etab.ville ? `بـ <b>${e(etab.ville)}</b>` : ''} ${dateEmission ? `في <b>${dateEmission}</b>` : ''}` : ''}
                        <div class="accuse">
                            <div>إمضاء الأستاذ(ة) بالتوصل:</div>
                            <div class="zone"></div>
                        </div>
                    </div>
                    <div class="signature">
                        <div class="qualite">${qualite}</div>
                        ${etab.directeurNom ? `<div class="nom-dir">${e(etab.directeurNom)}</div>` : ''}
                        <div class="zone">التوقيع والخاتم</div>
                    </div>
                </footer>

                <div class="consignes">
                    <div class="consignes-titre">هام جدا:</div>
                    <ol>${consignes.map(c => `<li>${c}</li>`).join('')}</ol>
                </div>
            </section>`;
        };

        return `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<base href="${e(base)}">
<title>استدعاءات الحراسة</title>
<link rel="stylesheet" href="vendor/cairo/cairo.css">
<style>
    @page { size: A4; margin: 0; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    html, body { background: #fff; }
    body { font-family: 'Cairo', 'Segoe UI', Tahoma, sans-serif; color: #1d2939; font-size: 12.5pt; line-height: 1.7;
           -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    /* Une convocation = une page A4 */
    .page { width: 210mm; height: 297mm; padding: 14mm 16mm 12mm; display: flex; flex-direction: column;
            page-break-after: always; break-after: page; overflow: hidden; position: relative; }
    /* Très nombreuses séances : la convocation continue sur la page suivante au lieu d'être coupée
       (marges et en-tête du tableau répétés) */
    .page.suite { height: auto; overflow: visible; display: block;
                  box-decoration-break: clone; -webkit-box-decoration-break: clone; }
    .suite .pied { margin-top: 6mm; }
    .page:last-child { page-break-after: auto; break-after: auto; }
    .page::before { content: ""; position: absolute; top: 0; right: 0; left: 0; height: 5mm; background: #14325c;
                    border-bottom: 1.2mm solid #c9a227; }

    .entete { display: flex; justify-content: space-between; align-items: flex-start; margin-top: 4mm;
              padding-bottom: 4mm; border-bottom: 1.5px solid #14325c; }
    .inst { font-size: 10pt; line-height: 1.6; color: #344054; }
    .inst .royaume { font-weight: 700; font-size: 11.5pt; color: #14325c; }
    .inst .ecole { font-weight: 700; color: #14325c; }
    .meta { font-size: 10pt; text-align: left; direction: rtl; line-height: 1.9; }
    .meta span { color: #667085; }
    .entete .logo { flex: 0 0 auto; display: flex; align-items: center; justify-content: center; padding: 0 4mm; }
    .entete .logo img { max-height: 24mm; max-width: 40mm; object-fit: contain; }

    .adresse { text-align: center; margin: 5mm 0 3mm; line-height: 1.6; }
    .adresse .de { font-weight: 700; color: #14325c; font-size: 12.5pt; }
    .adresse .a { font-weight: 700; color: #14325c; margin: 1mm 0; }
    .adresse .dest { display: inline-block; text-align: right; background: #f3f6fb; border-right: 4px solid #14325c;
                     border-radius: 6px; padding: 2.5mm 7mm; min-width: 110mm; }
    .adresse .dest span { color: #475467; }
    .adresse .nom { font-size: 14pt; color: #14325c; }
    .adresse .ligne2 { display: flex; gap: 10mm; font-size: 11pt; }
    .objet { margin: 3mm 0 1mm; font-weight: 700; color: #14325c; font-size: 13pt; }
    .objet span { text-decoration: underline; text-underline-offset: 2mm; }
    .salut { text-align: center; font-weight: 600; margin: 2mm 0; }

    .texte { margin: 2mm 0 3mm; text-align: justify; }
    .texte.fin { text-align: center; margin-top: 1mm; }

    table.seances { width: 100%; border-collapse: collapse; font-size: 11pt; margin-bottom: 4mm; }
    .seances th { background: #14325c; color: #fff; font-weight: 600; padding: 2.2mm 3mm; text-align: right;
                  border: 1px solid #14325c; }
    .seances td { padding: 2.2mm 3mm; border: 1px solid #d0d5dd; vertical-align: middle; }
    .seances tbody tr.alt td { background: #f8fafc; }
    .seances td.date-cell { text-align: center; font-weight: 600; }
    .seances .c { text-align: center; }
    .seances .ltr { direction: ltr; }
    .seances .nowrap { white-space: nowrap; }
    .seances .small { font-size: 9.5pt; color: #475467; line-height: 1.5; }
    .jour { color: #475467; }
    .badge-res { display: inline-block; padding: 0 3mm; border-radius: 999px; background: #fdf3e2; color: #a46200;
                 border: 1px solid #f0d9a8; font-size: 9.5pt; font-weight: 600; }

    .seances thead { display: table-header-group; }
    .seances tr { break-inside: avoid; page-break-inside: avoid; }
    .consignes, .pied { break-inside: avoid; page-break-inside: avoid; }
    .consignes { border: 1.5px solid #14325c; border-radius: 6px; padding: 2mm 6mm; font-size: 10.5pt; margin-top: 4mm; line-height: 1.6; }
    .consignes-titre { font-weight: 700; color: #b42318; text-decoration: underline; }
    .consignes ol { padding-right: 6mm; }

    .pied { margin-top: auto; display: flex; justify-content: space-between; align-items: flex-end; gap: 10mm; }
    .fait { font-size: 11pt; }
    .accuse { margin-top: 6mm; font-size: 10pt; color: #475467; }
    .accuse .zone { width: 55mm; height: 16mm; border-bottom: 1px dotted #98a2b3; }
    .signature { text-align: center; min-width: 65mm; }
    .signature .qualite { font-weight: 700; color: #14325c; }
    .signature .nom-dir { font-weight: 600; line-height: 1.3; margin-top: 0.5mm; }
    .signature .zone { margin-top: 2mm; height: 30mm; border: 1px solid #d0d5dd; border-radius: 6px;
                       color: #98a2b3; font-size: 9pt; padding-top: 22mm; }

    /* 6 à 10 séances */
    .compact .adresse { margin: 3mm 0 2mm; line-height: 1.5; }
    .compact .adresse .dest { padding: 1.5mm 6mm; }
    .compact .texte { margin: 1.5mm 0 2mm; line-height: 1.6; }
    .compact table.seances { font-size: 10pt; }
    .compact .seances th, .compact .seances td { padding: 1.4mm 2.5mm; }
    .compact .seances td { line-height: 1.4; }
    .compact .consignes { padding: 2mm 5mm; font-size: 9.5pt; line-height: 1.55; }
    .compact .accuse .zone { height: 10mm; }
    .compact .signature .zone { height: 24mm; padding-top: 17mm; }
    /* plus de 10 séances */
    .tres-compact { padding-top: 11mm; padding-bottom: 9mm; }
    .tres-compact .entete { margin-top: 2mm; padding-bottom: 2.5mm; }
    .tres-compact .inst, .tres-compact .meta { font-size: 9pt; line-height: 1.45; }
    .tres-compact .entete .logo img { max-height: 18mm; }
    .tres-compact .adresse { margin: 2mm 0 1mm; line-height: 1.4; font-size: 11pt; }
    .tres-compact .adresse .nom { font-size: 12.5pt; }
    .tres-compact .objet { font-size: 11.5pt; margin-top: 1.5mm; }
    .tres-compact .salut { margin: 1mm 0; font-size: 11pt; }
    .tres-compact .texte { margin: 1mm 0 1.5mm; font-size: 10.5pt; line-height: 1.5; }
    .tres-compact table.seances { font-size: 9.5pt; margin-bottom: 3mm; }
    .tres-compact .seances th, .tres-compact .seances td { padding: 1mm 2mm; line-height: 1.35; }
    .tres-compact .seances .small { font-size: 8.5pt; line-height: 1.3; }
    .tres-compact .consignes { padding: 1.5mm 5mm; font-size: 9pt; line-height: 1.45; }
    .tres-compact .accuse { margin-top: 3mm; }
    .tres-compact .accuse .zone { height: 9mm; }
    .tres-compact .signature .zone { height: 22mm; padding-top: 15mm; }
</style>
</head>
<body>
${pages.map((p, i) => page(p, i)).join('\n')}
<script>
    // Ajustement à la hauteur réelle : si une convocation dépasse la page, elle se resserre
    // (compact, puis très compact) ; si elle dépasse encore, elle continue sur la page suivante.
    document.fonts.ready.then(() => document.querySelectorAll('.page').forEach(p => {
        const deborde = () => p.scrollHeight > p.clientHeight + 1;
        for (const niveau of ['compact', 'tres-compact']) {
            if (!deborde() || p.classList.contains('tres-compact')) break;
            if (!p.classList.contains(niveau)) { p.classList.remove('compact'); p.classList.add(niveau); }
        }
        if (deborde()) p.classList.add('suite');
    }));
</script>
</body>
</html>`;
    }

    // ========== FEUILLES D'ÉMARGEMENT (PDF) ==========

    ouvrirEmargement() {
        if (!this.affectations || this.affectations.length === 0) {
            Swal.fire('تنبيه', 'لا يوجد توزيع بعد. يرجى توليد التوزيع أولاً', 'warning');
            return;
        }
        const e = t => this.echapper(t);
        const seances = this.donneesExport('tous');
        const jours = [];
        seances.forEach(m => {
            let j = jours.find(x => this.normaliserDate(x.date) === this.normaliserDate(m.date));
            if (!j) { j = { date: m.date, jour: m.jour, n: 0 }; jours.push(j); }
            j.n++;
        });
        document.getElementById('emargementPortee').innerHTML =
            `<option value="tous">جميع الحصص (${seances.length} حصة)</option>` +
            `<optgroup label="حسب اليوم">${jours.map(j => `<option value="jour:${e(j.date)}">${e(j.jour)} ${e(j.date)} — ${j.n} حصة</option>`).join('')}</optgroup>` +
            `<optgroup label="حسب المادة">${seances.map(m => `<option value="matiere:${e(m.nom)}">${e(m.nom)} — ${e(m.date)}</option>`).join('')}</optgroup>`;
        this.showModal('emargementModal');
    }

    async genererEmargement() {
        const choix = document.getElementById('emargementPortee').value;
        const seances = this.donneesExport('tous').filter(m => choix === 'tous'
            || (choix.startsWith('jour:') && this.normaliserDate(m.date) === this.normaliserDate(choix.slice(5)))
            || (choix.startsWith('matiere:') && m.nom === choix.slice(8)));
        if (seances.length === 0) return;
        this.sauverEtablissement();
        const html = this.documentEmargement(seances, {
            reserves: document.getElementById('emargementReserves').checked,
            sortie: document.getElementById('emargementSortie').checked
        });
        const suffixe = choix === 'tous' ? '' : '_' + choix.split(':').slice(1).join(':');
        const nom = `أوراق_التوقيع${suffixe}`.replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, '_') + '.pdf';
        const ok = await this.imprimerDocument(html, nom, document.getElementById('generateEmargementBtn'));
        if (ok) {
            this.closeModal('emargementModal');
            this.toast(`تم حفظ أوراق التوقيع (${seances.length} حصة)`);
        }
    }

    documentEmargement(seances, opts) {
        const e = t => this.echapper(t);
        const etab = this.lireEtablissement();
        const base = location.href.replace(/[^/]*$/, '');
        const typeExamen = this.type_examen || 'الامتحان';
        const numero = nom => (this.professeurs.find(p => p.nom === nom) || {}).numero || '';
        const colsVides = opts.sortie ? '<td></td><td></td><td></td>' : '<td></td><td></td>';

        const page = m => {
            let n = 0;
            const lignesSalles = m.salles.map(s => s.profs.map((prof, k) => `
                <tr class="${k === 0 ? 'debut-salle' : ''}">
                    ${k === 0 ? `<td class="salle" rowspan="${s.profs.length}">${e(s.salle)}</td>` : ''}
                    <td class="c">${++n}</td>
                    <td class="nom">${e(prof)}</td>
                    <td class="c">${e(numero(prof)) || '—'}</td>
                    ${colsVides}
                </tr>`).join('')).join('');
            const lignesRes = opts.reserves && m.reserves.length ? m.reserves.map((prof, k) => `
                <tr class="reserve${k === 0 ? ' debut-salle' : ''}">
                    ${k === 0 ? `<td class="salle" rowspan="${m.reserves.length}">الاحتياط</td>` : ''}
                    <td class="c">${++n}</td>
                    <td class="nom">${e(prof)}</td>
                    <td class="c">${e(numero(prof)) || '—'}</td>
                    ${colsVides}
                </tr>`).join('') : '';
            return `
            <section class="page">
                ${this.enteteDocument(etab)}
                <div class="titre">
                    <h1>ورقة توقيع الحراس</h1>
                    <div class="infos">
                        <span><b>${e(m.nom)}</b></span>
                        <span>${e(m.jour)} <bdi dir="ltr">${e(m.date)}</bdi></span>
                        <span class="ltr">${e(m.debut)}${m.fin ? ' - ' + e(m.fin) : ''}</span>
                        <span>${e(typeExamen)}</span>
                    </div>
                </div>
                <table class="emarg">
                    <thead>
                        <tr>
                            <th style="width:13%">القاعة</th>
                            <th class="c" style="width:6%">ر.ت</th>
                            <th style="width:${opts.sortie ? 27 : 33}%">اسم الأستاذ(ة)</th>
                            <th class="c" style="width:13%">رقم التأجير</th>
                            <th class="c" style="width:12%">ساعة الحضور</th>
                            ${opts.sortie ? '<th class="c" style="width:12%">ساعة الخروج</th>' : ''}
                            <th class="c">التوقيع</th>
                        </tr>
                    </thead>
                    <tbody>${lignesSalles}${lignesRes}</tbody>
                </table>
                <div class="pied">
                    <div class="obs">
                        <div class="obs-titre">ملاحظات (غياب، تأخر، تعويض...):</div>
                        <div class="ligne"></div><div class="ligne"></div>
                    </div>
                    <div class="signature">
                        <div class="qualite">${e(etab.directeur || 'المسؤول')}</div>
                        ${etab.directeurNom ? `<div class="nom-dir">${e(etab.directeurNom)}</div>` : ''}
                        <div class="zone"></div>
                    </div>
                </div>
            </section>`;
        };

        return `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<base href="${e(base)}">
<title>أوراق توقيع الحراس</title>
<link rel="stylesheet" href="vendor/cairo/cairo.css">
<style>
    @page { size: A4; margin: 0; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: 'Cairo', 'Segoe UI', Tahoma, sans-serif; color: #1d2939; font-size: 10.5pt; line-height: 1.5;
           -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    /* Une séance par page ; si elle a beaucoup de salles, elle continue sur la suivante (en-tête du tableau répété) */
    .page { width: 210mm; padding: 10mm 13mm 9mm; position: relative; page-break-after: always; break-after: page;
            box-decoration-break: clone; -webkit-box-decoration-break: clone; }
    .page:last-child { page-break-after: auto; break-after: auto; }
    .page::before { content: ""; position: absolute; top: 0; right: 0; left: 0; height: 3.5mm; background: #14325c;
                    border-bottom: 1mm solid #c9a227; }
    .entete { display: flex; justify-content: space-between; align-items: center; margin-top: 1mm;
              padding-bottom: 2.5mm; border-bottom: 1.5px solid #14325c; }
    .inst { font-size: 8.5pt; line-height: 1.45; color: #344054; }
    .inst .royaume { font-weight: 700; font-size: 9.5pt; color: #14325c; }
    .inst .ecole { font-weight: 700; color: #14325c; }
    .entete .logo img { max-height: 16mm; max-width: 32mm; object-fit: contain; }
    .meta { font-size: 9pt; text-align: left; }
    .meta span { color: #667085; }
    .titre { text-align: center; margin: 4mm 0 3.5mm; }
    .titre h1 { font-size: 17pt; color: #14325c; line-height: 1.3; }
    .infos { display: inline-flex; gap: 0; margin-top: 1.5mm; border: 1px solid #14325c; border-radius: 999px; overflow: hidden; }
    .infos span { padding: 0.6mm 5mm; font-size: 10pt; border-left: 1px solid #d0d5dd; }
    .infos span:last-child { border-left: none; }
    .infos span:first-child { background: #14325c; color: #fff; }
    .ltr { direction: ltr; unicode-bidi: isolate; }
    table.emarg { width: 100%; border-collapse: collapse; }
    .emarg thead { display: table-header-group; }
    .emarg th { background: #14325c; color: #fff; font-weight: 600; padding: 1.6mm 2mm; border: 1px solid #14325c;
                text-align: right; font-size: 9.5pt; white-space: nowrap; }
    .emarg td { border: 1px solid #c9d1dc; padding: 0 2mm; height: 9mm; vertical-align: middle; }
    .emarg tr { break-inside: avoid; page-break-inside: avoid; }
    .emarg .c, .emarg th.c { text-align: center; }
    .emarg td.salle { font-weight: 700; color: #14325c; background: #eef3fb; text-align: center; }
    .emarg tr.debut-salle td { border-top: 1.6px solid #14325c; }
    .emarg td.nom { font-weight: 600; }
    .emarg tr.reserve td { background: #fdf8ee; }
    .emarg tr.reserve td.salle { background: #fdf3e2; color: #a46200; }
    .pied { display: flex; justify-content: space-between; gap: 10mm; margin-top: 5mm; break-inside: avoid; page-break-inside: avoid; }
    .obs { flex: 1; font-size: 9.5pt; color: #475467; }
    .obs-titre { font-weight: 600; margin-bottom: 1mm; }
    .obs .ligne { border-bottom: 1px dotted #98a2b3; height: 8mm; }
    .signature { text-align: center; min-width: 58mm; font-size: 10pt; }
    .signature .qualite { font-weight: 700; color: #14325c; }
    .signature .nom-dir { font-weight: 600; line-height: 1.3; margin-top: 0.5mm; }
    .signature .zone { margin-top: 1.5mm; height: 20mm; border: 1px solid #d0d5dd; border-radius: 6px; }
</style>
</head>
<body>
${seances.map(page).join('\n')}
</body>
</html>`;
    }

    // ========== PLANNING D'AFFICHAGE (PDF) ==========

    // Jours d'examen avec, pour chacun, ses séances (salles -> surveillants, réserves)
    joursPlanning() {
        const matieres = [...new Set([...this.affectations.map(a => a.matiere), ...(this.reserves || []).map(r => r.matiere)])];
        // Toutes les salles utilisées : une salle restée sans surveillant doit apparaître (vide) au lieu de disparaître
        const toutesSalles = [...new Set(this.affectations.map(a => a.salle))];
        const seances = matieres.map(nom => {
            const info = this.infoSeance(nom);
            const salles = new Map(toutesSalles.map(x => [x, []]));
            this.affectations.filter(a => a.matiere === nom).forEach(a => {
                if (!salles.has(a.salle)) salles.set(a.salle, []);
                salles.get(a.salle).push(a.professeur);
            });
            const d = this.dateDepuisTexte(info.date);
            return {
                ...info,
                salles,
                reserves: (this.reserves || []).filter(r => r.matiere === nom).map(r => r.professeur),
                cle: this.normaliserDate(info.date),
                tri: (d ? d.getTime() : 0) + (info.debut ? parseInt(info.debut.replace(':', ''), 10) : 0)
            };
        }).sort((a, b) => a.tri - b.tri);

        const jours = new Map();
        seances.forEach(s => {
            if (!jours.has(s.cle)) jours.set(s.cle, { cle: s.cle, date: s.date, jour: this.jourSemaine(s.date), seances: [] });
            jours.get(s.cle).seances.push(s);
        });
        return [...jours.values()];
    }

    ouvrirPlanning() {
        if (!this.affectations || this.affectations.length === 0) {
            Swal.fire('تنبيه', 'لا يوجد توزيع بعد. يرجى توليد التوزيع أولاً', 'warning');
            return;
        }
        const e = t => this.echapper(t);
        const jours = this.joursPlanning();
        document.getElementById('planningJour').innerHTML =
            `<option value="tous">جميع الأيام (${jours.reduce((t, j) => t + j.seances.length, 0)} صفحة)</option>` +
            jours.map(j => `<option value="${e(j.cle)}">${e(j.jour)} ${e(j.date)} — ${j.seances.length} صفحة</option>`).join('');
        this.showModal('planningModal');
    }

    async genererPlanning() {
        const choix = document.getElementById('planningJour').value;
        const jours = this.joursPlanning().filter(j => choix === 'tous' || j.cle === choix);
        if (jours.length === 0) return;
        this.sauverEtablissement();
        const html = this.documentPlanning(jours, {
            reserves: document.getElementById('planningReserves').checked,
            signature: document.getElementById('planningSignature').checked
        });
        const nom = (choix === 'tous' ? 'جدول_الحراسة' : `جدول_الحراسة_${jours[0].date}`)
            .replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, '_') + '.pdf';
        const ok = await this.imprimerDocument(html, nom, document.getElementById('generatePlanningBtn'));
        if (ok) {
            this.closeModal('planningModal');
            this.toast(`تم حفظ جدول الحراسة (${jours.reduce((t, j) => t + j.seances.length, 0)} صفحة)`);
        }
    }

    documentPlanning(jours, opts) {
        const e = t => this.echapper(t);
        const etab = this.lireEtablissement();
        const base = location.href.replace(/[^/]*$/, '');
        const typeExamen = this.type_examen || 'الامتحان';
        const numSalle = s => parseInt(String(s).replace(/\D+/g, ''), 10) || 0;
        const d = new Date();
        const aujourdhui = this.dateVersTexte(d);

        const page = (j) => {
            const liste = profs => profs.map(p => `<span class="nom">${e(p)}</span>`).join('<span class="sep">•</span>');
            // Places restées vides dans la salle (manque de surveillants)
            const manque = (salle, profs) => {
                const n = this.besoinSalle(salle) - profs.length;
                if (n <= 0) return '';
                return `${profs.length ? '<span class="sep">•</span>' : ''}<span class="manque">${profs.length ? `ينقص ${n}` : 'بدون حراسة'}</span>`;
            };
            const blocs = j.seances.map(s => {
                const salles = [...s.salles.keys()]
                    .sort((a, b) => numSalle(a) - numSalle(b) || String(a).localeCompare(String(b), 'ar'));
                const lignes = salles.map(salle => `
                    <tr${s.salles.get(salle).length ? '' : ' class="vide-salle"'}><td class="salle">${e(salle)}</td><td>${liste(s.salles.get(salle))}${manque(salle, s.salles.get(salle))}</td></tr>`).join('');
                const reserve = opts.reserves && s.reserves.length ? `
                    <tr class="reserve"><td class="salle">الاحتياط</td><td>${liste(s.reserves)}</td></tr>` : '';
                return `
                <div class="bloc">
                    <div class="bloc-titre">
                        <span class="mat">${e(s.matiere)}</span>
                        <span class="heure"><bdi dir="ltr">${e(s.debut)}${s.fin ? ' - ' + e(s.fin) : ''}</bdi></span>
                    </div>
                    <table class="planning">
                        <thead><tr><th class="col-salle">القاعة</th><th>الأساتذة المكلفون بالحراسة</th></tr></thead>
                        <tbody>${lignes}${reserve}</tbody>
                    </table>
                </div>`;
            }).join('');
            const maxSalles = Math.max(...j.seances.map(s => s.salles.size));

            return `
            <section class="page${maxSalles > 12 || j.seances.length > 2 ? ' dense' : ''}">
                ${this.enteteDocument(etab, undefined, aujourdhui)}
                <div class="titre">
                    <h1>جدول حراسة ${e(typeExamen)}</h1>
                    <div class="jour">${e(j.jour)} <bdi dir="ltr">${e(j.date)}</bdi></div>
                </div>
                <div class="blocs${j.seances.length === 1 ? ' un' : ''}">${blocs}</div>
                <footer class="pied">
                    <div class="note">المرجو من السادة الأساتذة الحضور قبل بداية كل حصة${parseInt(etab.avance, 10) > 0 ? ` بـ ${parseInt(etab.avance, 10)} دقيقة` : ''}.</div>
                    ${opts.signature ? `
                    <div class="signature">
                        <div>${etab.ville ? `حرر بـ ${e(etab.ville)} في ` : 'بتاريخ '}<bdi dir="ltr">${aujourdhui}</bdi></div>
                        <div class="qualite">${e(etab.directeur || 'المسؤول')}</div>
                        ${etab.directeurNom ? `<div class="nom-dir">${e(etab.directeurNom)}</div>` : ''}
                        <div class="espace-sign"></div>
                    </div>` : ''}
                </footer>
            </section>`;
        };

        return `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<base href="${e(base)}">
<title>جدول الحراسة</title>
<link rel="stylesheet" href="vendor/cairo/cairo.css">
<style>
    @page { size: A4 landscape; margin: 0; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: 'Cairo', 'Segoe UI', Tahoma, sans-serif; color: #1d2939; font-size: 11pt; line-height: 1.5;
           -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .page { width: 297mm; min-height: 210mm; padding: 8mm 12mm 6mm; position: relative;
            page-break-after: always; break-after: page; display: flex; flex-direction: column; }
    .page:last-child { page-break-after: auto; break-after: auto; }
    .page::before { content: ""; position: absolute; top: 0; right: 0; left: 0; height: 3.5mm; background: #14325c;
                    border-bottom: 1mm solid #c9a227; }
    .entete { display: flex; justify-content: space-between; align-items: center; margin-top: 1mm;
              padding-bottom: 2mm; border-bottom: 1.5px solid #14325c; }
    .inst { font-size: 8.5pt; line-height: 1.4; color: #344054; }
    .inst .royaume { font-weight: 700; font-size: 9.5pt; color: #14325c; }
    .inst .ecole { font-weight: 700; color: #14325c; }
    .entete .logo img { max-height: 15mm; max-width: 32mm; object-fit: contain; }
    .meta { font-size: 9pt; text-align: left; }
    .meta span { color: #667085; }
    .titre { display: flex; justify-content: center; align-items: center; gap: 6mm; margin: 3mm 0 2.5mm; }
    .titre h1 { font-size: 17pt; color: #14325c; line-height: 1.3; }
    .titre .jour { padding: 0.5mm 6mm; border-radius: 999px; background: #14325c; color: #fff; font-weight: 600; font-size: 12pt; }
    table.planning { width: 100%; border-collapse: collapse; table-layout: fixed; }
    .planning th { background: #14325c; color: #fff; padding: 1.5mm 2mm; border: 1px solid #14325c; text-align: center; line-height: 1.3; }
    .planning th .mat { font-size: 11pt; font-weight: 700; }
    .planning th .heure { font-size: 9pt; color: #e8d48f; font-weight: 600; }
    .planning th.col-salle { width: 24mm; }
    .blocs { display: grid; grid-template-columns: 1fr 1fr; gap: 4mm 6mm; align-items: start; }
    .blocs.un { grid-template-columns: 1fr; }
    .bloc { break-inside: avoid; page-break-inside: avoid; }
    .bloc-titre { display: flex; justify-content: space-between; align-items: center; padding: 1.2mm 3mm;
                  background: #f3f6fb; border: 1px solid #14325c; border-bottom: none; border-radius: 6px 6px 0 0; }
    .bloc-titre .mat { font-weight: 700; color: #14325c; font-size: 12pt; }
    .bloc-titre .heure { font-weight: 700; color: #a46200; font-size: 10.5pt; }
    .bloc .planning th { font-size: 10pt; padding: 1.2mm 2mm; }
    .planning td { border: 1px solid #d0d5dd; padding: 1.3mm 2mm; text-align: center; vertical-align: middle; font-size: 10.5pt; line-height: 1.45; }
    .planning td .nom { white-space: nowrap; }
    .planning td .sep { color: #c9a227; margin: 0 2.5mm; }
    .planning tbody tr:nth-child(even) td { background: #f8fafc; }
    .planning td.salle { font-weight: 700; color: #14325c; background: #f3f6fb !important; }
    .planning tr.reserve td { background: #fdf3e2 !important; color: #7a4a00; border-top: 2px solid #c9a227; }
    .planning tr.reserve td.salle { color: #a46200; }
    .planning tr { page-break-inside: avoid; }
    .dense .planning td { padding: 0.8mm 2mm; font-size: 9.5pt; line-height: 1.35; }
    .dense .titre { margin: 2mm 0 1.5mm; }
    .vide { color: #c0c6d0; }
    .planning .manque { color: #b42318; font-weight: 700; }
    .planning tr.vide-salle td { background: #fef3f2 !important; }
    .pied { margin-top: auto; padding-top: 3mm; display: flex; justify-content: space-between; align-items: flex-start; gap: 10mm; font-size: 9.5pt; }
    .note { color: #475467; }
    .signature { text-align: center; min-width: 60mm; line-height: 1.5; }
    .signature .qualite { font-weight: 700; color: #14325c; }
    .signature .nom-dir { font-weight: 600; line-height: 1.3; margin-top: 0.5mm; }
    .signature .espace-sign { height: 16mm; }
</style>
</head>
<body>
${jours.flatMap(j => j.seances.map(s => ({ ...j, seances: [s] }))).map(page).join('\n')}
</body>
</html>`;
    }

    // ========== GESTION DES PROFESSEURS ==========

    afficherProfesseurs() {
        const tbody = document.getElementById('professorsTableBody');
        tbody.innerHTML = '';
        const e = t => this.echapper(t);
        const nbIndispo = p => (p.indisponibilites || []).length;
        const statut = p => p.exempte ? 2 : (nbIndispo(p) ? 1 : 0);

        // Recherche (sans tenir compte des voyelles courtes ni des formes de alef/ya/ta marbouta)
        const normaliser = t => String(t || '').toLowerCase()
            .replace(/[\u064B-\u0652\u0640]/g, '').replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').trim();
        const recherche = normaliser(document.getElementById('profSearch')?.value);
        const filtre = document.getElementById('profFilter')?.value || 'tous';

        let lignes = this.professeurs.map((prof, index) => ({ prof, index })).filter(({ prof }) => {
            if (recherche && !normaliser(`${prof.nom} ${prof.matiere} ${prof.numero || ''}`).includes(recherche)) return false;
            if (filtre === 'dispo') return !prof.exempte && nbIndispo(prof) === 0;
            if (filtre === 'indispo') return nbIndispo(prof) > 0;
            if (filtre === 'exempte') return !!prof.exempte;
            if (filtre === 'sansMatiere') return !String(prof.matiere || '').trim();
            return true;
        });

        const { cle, sens } = this.triProfs || {};
        if (cle) {
            const valeur = ({ prof }) => cle === 'indispo' ? nbIndispo(prof)
                : cle === 'statut' ? statut(prof) : String(prof[cle] || '');
            lignes.sort((a, b) => {
                const va = valeur(a), vb = valeur(b);
                const r = typeof va === 'number' ? va - vb : va.localeCompare(vb, 'ar', { numeric: true });
                return r * sens;
            });
        }
        document.querySelectorAll('#professorsTable th.sortable').forEach(th => {
            th.classList.toggle('tri-asc', th.dataset.sort === cle && sens === 1);
            th.classList.toggle('tri-desc', th.dataset.sort === cle && sens === -1);
        });

        lignes.forEach(({ prof, index }) => {
            const indispoText = nbIndispo(prof)
                ? prof.indisponibilites.map(([jour, periode]) => `${e(jour)}-${periode === 'matin' ? 'صباح' : 'مساء'}`).join(', ')
                : 'لا يوجد';
            const badge = prof.exempte
                ? `<span class="status-badge status-exempt" title="${e(prof.motifExemption || '')}">معفى${prof.motifExemption ? ' — ' + e(prof.motifExemption) : ''}</span>`
                : nbIndispo(prof)
                    ? '<span class="status-badge status-unavailable">غير متاح</span>'
                    : '<span class="status-badge status-available">متاح</span>';
            const tr = document.createElement('tr');
            tr.dataset.index = index;
            if (index === this.selectedProfessorIndex) tr.classList.add('selected-row');
            if (prof.exempte) tr.classList.add('row-exempt');
            tr.innerHTML = `
                <td>${e(prof.nom)}</td>
                <td>${e(prof.matiere)}</td>
                <td>${e(prof.numero || '')}</td>
                <td>${indispoText}</td>
                <td>${badge}</td>
            `;
            tbody.appendChild(tr);
        });

        const info = document.getElementById('profCountInfo');
        if (info) {
            info.textContent = lignes.length === this.professeurs.length
                ? `${this.professeurs.length} أستاذ`
                : `عرض ${lignes.length} من ${this.professeurs.length}`;
        }
        if (lignes.length === 0 && this.professeurs.length) {
            tbody.innerHTML = '<tr><td colspan="5" class="empty-row">لا توجد نتائج مطابقة للبحث.</td></tr>';
        }
    }

    selectProfessorRow(row) {
        document.querySelectorAll('#professorsTableBody tr').forEach(r => {
            r.classList.remove('selected-row');
        });
        row.classList.add('selected-row');
        this.selectedProfessorIndex = parseInt(row.dataset.index);
    }

    showProfessorModal(professor = null) {
        const modal = document.getElementById('professorModal');
        const title = document.getElementById('modalTitle');
        const form = document.getElementById('professorForm');
        
        if (professor) {
            title.textContent = 'تعديل الأستاذ';
            document.getElementById('fullName').value = professor.nom || '';
            document.getElementById('subject').value = professor.matiere || '';
            document.getElementById('rentalNumber').value = professor.numero || '';
            document.getElementById('exemptCheck').checked = !!professor.exempte;
            document.getElementById('exemptReason').value = professor.motifExemption || '';
        } else {
            title.textContent = 'إضافة أستاذ جديد';
            form.reset();
        }
        this.majChampExemption();
                
        this.showModal('professorModal');
    }

    saveProfessor() {
        const nom = document.getElementById('fullName').value.trim();
        const matiere = document.getElementById('subject').value.trim();
        const numero = document.getElementById('rentalNumber').value.trim();
        
        if (!nom || !matiere) {
            Swal.fire('خطأ', 'يرجى ملء جميع الحقول الإلزامية', 'error');
            return;
        }
        
        const exempte = document.getElementById('exemptCheck').checked;
        const modification = this.selectedProfessorIndex !== null && document.getElementById('modalTitle').textContent === 'تعديل الأستاذ';
        this.memoriser(modification ? `تعديل ${nom}` : `إضافة ${nom}`);
        const professeur = {
            nom: nom,
            matiere: matiere,
            numero: numero,
            indisponibilites: [],
            exempte,
            motifExemption: exempte ? document.getElementById('exemptReason').value.trim() : ''
        };

        if (this.selectedProfessorIndex !== null && document.getElementById('modalTitle').textContent === 'تعديل الأستاذ') {
            const ancien = this.professeurs[this.selectedProfessorIndex];
            this.professeurs[this.selectedProfessorIndex] = { ...ancien, ...professeur, indisponibilites: ancien.indisponibilites || [] };
        } else {
            this.professeurs.push(professeur);
        }
        
        this.afficherProfesseurs();
        this.updateStats();
        this.saveToLocalStorage();
        this.closeModal('professorModal');
        this.selectedProfessorIndex = null;
        
        this.toast(`تم حفظ الأستاذ <b>${this.echapper(nom)}</b>`, { annulable: true });
    }

    majChampExemption() {
        document.getElementById('exemptReasonGroup').style.display =
            document.getElementById('exemptCheck').checked ? '' : 'none';
    }

    // Bouton « إعفاء من الحراسة » : bascule l'exemption du professeur sélectionné
    async basculerExemption() {
        if (this.selectedProfessorIndex === null) {
            Swal.fire('تنبيه', 'يرجى اختيار أستاذ أولاً', 'warning');
            return;
        }
        const prof = this.professeurs[this.selectedProfessorIndex];
        if (prof.exempte) {
            this.memoriser(`إلغاء إعفاء ${prof.nom}`);
            prof.exempte = false;
            prof.motifExemption = '';
        } else {
            const res = await Swal.fire({
                title: `إعفاء ${prof.nom} من الحراسة`,
                input: 'text',
                inputLabel: 'سبب الإعفاء (اختياري)',
                inputPlaceholder: 'مثال: المدير، الحارس العام، رخصة مرضية',
                showCancelButton: true,
                confirmButtonText: 'إعفاء',
                cancelButtonText: 'إلغاء'
            });
            if (!res.isConfirmed) return;
            this.memoriser(`إعفاء ${prof.nom}`);
            prof.exempte = true;
            prof.motifExemption = (res.value || '').trim();
        }
        this.afficherProfesseurs();
        this.updateStats();
        this.saveToLocalStorage();
        this.toast((prof.exempte ? `تم إعفاء <b>${this.echapper(prof.nom)}</b> من الحراسة` : `لم يعد <b>${this.echapper(prof.nom)}</b> معفى`) +
            (this.affectations.length ? ' — أعد توليد التوزيع ليؤخذ بعين الاعتبار' : ''), { annulable: true });
    }

    modifierProfesseur() {
        if (this.selectedProfessorIndex === null) {
            Swal.fire('تنبيه', 'يرجى اختيار أستاذ أولاً', 'warning');
            return;
        }
        const professeur = this.professeurs[this.selectedProfessorIndex];
        this.showProfessorModal(professeur);
    }

    supprimerProfesseur() {
        if (this.selectedProfessorIndex === null) {
            Swal.fire('تنبيه', 'يرجى اختيار أستاذ أولاً', 'warning');
            return;
        }
        
        const nom = this.professeurs[this.selectedProfessorIndex].nom;
        this.memoriser(`حذف ${nom}`);
        this.professeurs.splice(this.selectedProfessorIndex, 1);
        this.afficherProfesseurs();
        this.updateStats();
        this.saveToLocalStorage();
        this.selectedProfessorIndex = null;
        this.toast(`تم حذف <b>${this.echapper(nom)}</b>`, { annulable: true });
    }

    supprimerTousLesProfesseurs() {
        if (this.professeurs.length === 0) {
            Swal.fire('تنبيه', 'لا يوجد أساتذة في القائمة', 'info');
            return;
        }
        
        Swal.fire({
            title: 'تأكيد الحذف الكامل',
            html: `
                <div style="text-align: right; margin: 20px 0;">
                    <p>هل أنت متأكد من حذف جميع الأساتذة؟</p>
                    <p style="color: #d33; font-weight: bold; margin-top: 10px;">
                        ⚠️ سيتم حذف ${this.professeurs.length} أستاذ من القائمة!
                    </p>
                    <p style="margin-top: 15px; color: #666;">
                        يمكنك التراجع عن هذه العملية بزر «تراجع».
                    </p>
                </div>
            `,
            icon: 'warning',
            showCancelButton: true,
            confirmButtonText: 'نعم، احذف الكل',
            cancelButtonText: 'إلغاء',
            confirmButtonColor: '#d33',
            focusCancel: true
        }).then((result) => {
            if (result.isConfirmed) {
                const count = this.professeurs.length;
                this.memoriser('حذف جميع الأساتذة');
                this.professeurs = [];
                this.affectations = [];
                this.reserves = [];
                this.afficherProfesseurs();
                this.updateStats();
                this.saveToLocalStorage();
                this.selectedProfessorIndex = null;
                
                const assignmentsTable = document.getElementById('assignmentsTableBody');
                if (assignmentsTable) assignmentsTable.innerHTML = '';
                const statsContainer = document.getElementById('assignmentsStats');
                if (statsContainer) statsContainer.innerHTML = '';
                const nonAffectesSection = document.getElementById('nonAffectesSection');
                if (nonAffectesSection) nonAffectesSection.remove();
                
                this.rafraichirResultats();
                this.toast(`تم حذف جميع الأساتذة (${count} أستاذ)`, { annulable: true });
            }
        });
    }

    gererIndisponibilites() {
        if (this.selectedProfessorIndex === null) {
            Swal.fire('تنبيه', 'يرجى اختيار أستاذ أولاً', 'warning');
            return;
        }
        
        const professeur = this.professeurs[this.selectedProfessorIndex];
        document.getElementById('unavailabilityTitle').textContent = `إدارة عدم التوفر - ${professeur.nom}`;
        
        if (professeur.indisponibilites && professeur.indisponibilites.length > 0) {
            const jours = [...new Set(professeur.indisponibilites.map(([jour]) => jour))];
            this.joursIndispo.definir(jours);
            const periodes = [...new Set(professeur.indisponibilites.map(([, periode]) => periode))];
            document.getElementById('morningPeriod').checked = periodes.includes('matin');
            document.getElementById('eveningPeriod').checked = periodes.includes('soir');
        } else {
            this.joursIndispo.definir([]);
            document.getElementById('morningPeriod').checked = false;
            document.getElementById('eveningPeriod').checked = false;
        }
        
        this.showModal('unavailabilityModal');
    }

    saveUnavailability() {
        const jours = this.joursIndispo.dates();
        const matin = document.getElementById('morningPeriod').checked;
        const soir = document.getElementById('eveningPeriod').checked;
        
        if (jours.length === 0) {
            Swal.fire('خطأ', 'يرجى اختيار يوم واحد على الأقل من التقويم', 'error');
            return;
        }
        if (!matin && !soir) {
            Swal.fire('خطأ', 'يرجى اختيار فترة عدم التوفر على الأقل', 'error');
            return;
        }
        
        const indisponibilites = [];
        jours.forEach(jour => {
            if (matin) indisponibilites.push([jour, 'matin']);
            if (soir) indisponibilites.push([jour, 'soir']);
        });
        
        this.memoriser(`عدم توفر ${this.professeurs[this.selectedProfessorIndex].nom}`);
        this.professeurs[this.selectedProfessorIndex].indisponibilites = indisponibilites;
        this.afficherProfesseurs();
        this.updateStats();
        this.saveToLocalStorage();
        this.closeModal('unavailabilityModal');
        this.toast('تم تحديث عدم التوفر', { annulable: true });
    }

    supprimerIndisponibilite() {
        if (this.selectedProfessorIndex === null) {
            Swal.fire('تنبيه', 'يرجى اختيار أستاذ أولاً', 'warning');
            return;
        }
        
        const professeur = this.professeurs[this.selectedProfessorIndex];
        if (!professeur.indisponibilites || professeur.indisponibilites.length === 0) {
            Swal.fire('تنبيه', 'لا توجد فترات عدم توفر لحذفها', 'info');
            return;
        }
        
        Swal.fire({
            title: 'حذف عدم التوفر',
            html: `
                <div style="text-align: right; margin: 20px 0;">
                    <p>اختر فترات عدم التوفر التي تريد حذفها:</p>
                    <div style="max-height: 300px; overflow-y: auto; margin-top: 15px;">
                        ${professeur.indisponibilites.map(([jour, periode], index) => `
                            <div class="checkbox-group" style="margin-bottom: 10px;">
                                <input type="checkbox" id="indispo_${index}" value="${index}">
                                <label for="indispo_${index}" style="color: black; font-weight: normal;">
                                    ${jour} - ${periode === 'matin' ? 'صباح' : 'مساء'}
                                </label>
                            </div>
                        `).join('')}
                    </div>
                </div>
            `,
            showCancelButton: true,
            confirmButtonText: 'حذف المحدد',
            cancelButtonText: 'إلغاء',
            confirmButtonColor: '#d33',
            preConfirm: () => {
                const checkboxes = document.querySelectorAll('input[type="checkbox"]:checked');
                return Array.from(checkboxes).map(cb => parseInt(cb.value));
            }
        }).then((result) => {
            if (result.isConfirmed && result.value.length > 0) {
                const indices = result.value.sort((a, b) => b - a);
                this.memoriser(`حذف عدم توفر ${professeur.nom}`);
                indices.forEach(index => {
                    professeur.indisponibilites.splice(index, 1);
                });
                this.afficherProfesseurs();
                this.updateStats();
                this.saveToLocalStorage();
                this.toast(`تم حذف ${indices.length} فترة عدم توفر`, { annulable: true });
            }
        });
    }

    importerExcel() {
        const input = document.createElement('input');
        input.type = 'file';
        input.accept = '.xlsx,.xls';
        
        input.onchange = (e) => {
            const file = e.target.files[0];
            if (!file) return;
            
            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                    const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                    
                    if (jsonData.length === 0) {
                        Swal.fire('خطأ', 'الملف فارغ', 'error');
                        return;
                    }
                    
                    const headers = jsonData[0];
                    let nomIndex = -1;
                    let matiereIndex = -1;
                    let numeroIndex = -1;

                    headers.forEach((header, index) => {
                        const headerStr = String(header || '').trim();
                        // Colonne facultative : numéro (رقم التأجير / PPR)
                        if (numeroIndex === -1 && (headerStr.includes('رقم') || /ppr|num[eé]ro|matricule/i.test(headerStr))) {
                            numeroIndex = index;
                            return;
                        }
                        if (headerStr.includes('اسم') || headerStr.includes('الاسم') || headerStr.includes('name') || headerStr.includes('Name')) {
                            nomIndex = index;
                        }
                        if (headerStr.includes('مادة') || headerStr.includes('المادة') || headerStr.includes('subject') || headerStr.includes('Subject') || headerStr.includes('matière')) {
                            matiereIndex = index;
                        }
                    });
                    
                    if (nomIndex === -1 && headers.length > 0) nomIndex = 0;
                    if (matiereIndex === -1 && headers.length > 1) matiereIndex = 1;
                    
                    if (nomIndex === -1 || matiereIndex === -1) {
                        Swal.fire('خطأ', 'الملف لا يحتوي على الأعمدة المطلوبة (الاسم الكامل، المادة)', 'error');
                        return;
                    }
                    
                    const nouveauxProfs = [];
                    for (let i = 1; i < jsonData.length; i++) {
                        const row = jsonData[i];
                        if (!row || row.length === 0) continue;
                        const nom = String(row[nomIndex] || '').trim();
                        const matiere = String(row[matiereIndex] || '').trim();
                        const numero = numeroIndex >= 0 ? String(row[numeroIndex] ?? '').trim() : '';
                        if (nom && matiere) {
                            nouveauxProfs.push({ nom, matiere, numero, indisponibilites: [] });
                        }
                    }
                    
                    if (this.professeurs.length > 0) {
                        Swal.fire({
                            title: 'خيارات الاستيراد',
                            html: `
                                <div style="text-align: right; margin: 20px 0;">
                                    <p>تم العثور على ${nouveauxProfs.length} أستاذ في الملف.</p>
                                    <p>اختر طريقة الاستيراد:</p>
                                    <div style="margin-top: 20px;">
                                        <button id="ajouterBtn" class="swal2-confirm swal2-styled" 
                                                style="background-color: #28a745; margin: 5px; width: 200px;">
                                            إضافة إلى القائمة الحالية
                                        </button>
                                        <br>
                                        <button id="remplacerBtn" class="swal2-confirm swal2-styled" 
                                                style="background-color: #dc3545; margin: 5px; width: 200px;">
                                            استبدال القائمة الحالية
                                        </button>
                                    </div>
                                </div>
                            `,
                            showCancelButton: true,
                            cancelButtonText: 'إلغاء',
                            showConfirmButton: false,
                            allowOutsideClick: false,
                            didOpen: () => {
                                document.getElementById('ajouterBtn').addEventListener('click', () => {
                                    this.memoriser('استيراد Excel'); this.professeurs.push(...nouveauxProfs);
                                    this.finaliserImportExcel(nouveauxProfs.length, 'إضافة');
                                    Swal.close();
                                });
                                document.getElementById('remplacerBtn').addEventListener('click', () => {
                                    this.memoriser('استيراد Excel'); this.professeurs = nouveauxProfs;
                                    this.finaliserImportExcel(nouveauxProfs.length, 'استبدال');
                                    Swal.close();
                                });
                            }
                        });
                    } else {
                        this.memoriser('استيراد Excel'); this.professeurs = nouveauxProfs;
                        this.finaliserImportExcel(nouveauxProfs.length, 'إضافة');
                    }
                    
                } catch (error) {
                    Swal.fire('خطأ', `خطأ في قراءة الملف: ${error.message}`, 'error');
                }
            };
            reader.readAsArrayBuffer(file);
        };
        input.click();
    }

    finaliserImportExcel(count, operation) {
        this.afficherProfesseurs();
        this.updateStats();
        this.saveToLocalStorage();
        
        const matieres = this.obtenirListeMatieres();
        const message = `تم ${operation} <b>${count}</b> أستاذ` +
            (matieres.length ? ` • ${matieres.length} مادة مكتشفة` : '');
        this.toast(message, { annulable: true });
    }

    // ========== GESTION DES MATIÈRES ==========

    obtenirListeMatieres() {
        if (!this.professeurs.length) return [];
        const matieresCount = {};
        this.professeurs.forEach(prof => {
            const matiere = typeof prof.matiere === 'string' ? prof.matiere.trim() : String(prof.matiere || '').trim();
            if (matiere) {
                matieresCount[matiere] = (matieresCount[matiere] || 0) + 1;
            }
        });
        return Object.entries(matieresCount).sort((a, b) => b[1] - a[1]);
    }

    extraireMatieres() {
        if (!this.professeurs.length) {
            Swal.fire('تنبيه', 'لا يوجد أساتذة. يرجى استيراد الأساتذة أولاً.', 'warning');
            return;
        }
        
        const matieres = this.obtenirListeMatieres();
        const tbody = document.getElementById('extractedSubjectsBody');
        tbody.innerHTML = '';
        this.selectedSubjects.clear();
        
        matieres.forEach(([matiere, count], index) => {
            const tr = document.createElement('tr');
            tr.dataset.index = index;
            tr.dataset.matiere = matiere;
            tr.innerHTML = `
                <td><input type="checkbox" id="subject_${index}"></td>
                <td>${matiere}</td>
                <td>${count}</td>
            `;
            tr.addEventListener('click', (e) => {
                if (e.target.type !== 'checkbox') {
                    const checkbox = tr.querySelector('input[type="checkbox"]');
                    checkbox.checked = !checkbox.checked;
                    this.toggleSubjectSelection(checkbox.checked, matiere);
                }
            });
            const checkbox = tr.querySelector('input[type="checkbox"]');
            checkbox.addEventListener('change', (e) => {
                this.toggleSubjectSelection(e.target.checked, matiere);
            });
            tbody.appendChild(tr);
        });
        
        this.showModal('subjectsExtractModal');
    }

    toggleSubjectSelection(checked, matiere) {
        if (checked) {
            this.selectedSubjects.add(matiere);
        } else {
            this.selectedSubjects.delete(matiere);
        }
    }

    utiliserMatieresSelectionnees() {
        if (this.selectedSubjects.size === 0) {
            Swal.fire('تنبيه', 'يرجى اختيار مادة واحدة على الأقل', 'warning');
            return;
        }
        
        const matieresArray = Array.from(this.selectedSubjects);
        const nbrMatieres = matieresArray.length;
        
        document.getElementById('subjectCount').value = nbrMatieres;
        this.genererFormulaireMatieres();
        
        const tbody = document.getElementById('subjectsTableBody');
        if (!tbody) return;
        
        for (let i = 0; i < nbrMatieres; i++) {
            if (i < this.matieres.length) {
                this.matieres[i].nom = matieresArray[i];
            }
        }
        
        this.remplirFormulaireMatieres();
        this.closeModal('subjectsExtractModal');
        this.toast(`تم تحميل ${nbrMatieres} مادة من قائمة الأساتذة`);
    }

    supprimerMatieresSelectionnees() {
        if (this.selectedSubjects.size === 0) {
            Swal.fire('تنبيه', 'يرجى اختيار مادة واحدة على الأقل للحذف', 'warning');
            return;
        }
        
        const matieresArray = Array.from(this.selectedSubjects);
        
        Swal.fire({
            title: 'تأكيد الحذف',
            html: `هل أنت متأكد من حذف ${matieresArray.length} مادة من قائمة المواد فقط؟<br><br>
                   <strong>ملاحظة:</strong> لن يتم حذف هذه المواد من قائمة الأساتذة.<br><br>
                   ${matieresArray.map(m => `• ${m}`).join('<br>')}`,
            icon: 'warning',
            showCancelButton: true,
            confirmButtonText: 'نعم، احذف',
            cancelButtonText: 'إلغاء',
            confirmButtonColor: '#d33'
        }).then((result) => {
            if (result.isConfirmed) {
                this.memoriser(`حذف ${matieresArray.length} مادة`);
                const matieresASupprimer = new Set(matieresArray);
                this.matieres = this.matieres.filter(matiere => !matieresASupprimer.has(matiere.nom));
                document.getElementById('subjectCount').value = this.matieres.length;
                this.genererFormulaireMatieres();
                this.remplirFormulaireMatieres();
                this.saveToLocalStorage();
                this.closeModal('subjectsExtractModal');
                this.toast(`تم حذف ${matieresArray.length} مادة من قائمة المواد`, { annulable: true });
            }
        });
    }

    remplirMatieresDepuisProfesseurs() {
        const matieres = this.obtenirListeMatieres();
        if (matieres.length === 0) {
            Swal.fire('تنبيه', 'لا توجد مواد في قائمة الأساتذة', 'warning');
            return;
        }
        this.selectedSubjects.clear();
        matieres.forEach(([matiere]) => this.selectedSubjects.add(matiere));
        this.utiliserMatieresSelectionnees();
    }

    genererFormulaireMatieres() {
        try {
            const nbrMatieres = parseInt(document.getElementById('subjectCount').value) || 0;
            if (nbrMatieres < 0) {
                Swal.fire('خطأ', 'عدد المواد يجب أن يكون موجباً أو صفراً', 'error');
                return;
            }
            
            const container = document.getElementById('subjectsFormContainer');
            container.innerHTML = '';
            
            if (nbrMatieres === 0) {
                this.matieres = [];
                this.saveToLocalStorage();
                return;
            }
            
            container.appendChild(this.barreCreneaux());
            const table = document.createElement('table');
            table.className = 'data-table subjects-table';
            table.innerHTML = `
                <thead>
                    <tr>
                        <th class="drag-col"></th>
                        <th>اسم المادة</th>
                        <th>تاريخ الامتحان</th>
                        <th>توقيت جاهز</th>
                        <th>الفترة</th>
                        <th>وقت البدء</th>
                        <th>وقت الانتهاء</th>
                        <th>المدة</th>
                        <th></th>
                    </tr>
                </thead>
                <tbody id="subjectsTableBody"></tbody>
            `;
            container.appendChild(table);
            
            if (this.matieres.length > nbrMatieres) {
                this.matieres = this.matieres.slice(0, nbrMatieres);
            } else {
                while (this.matieres.length < nbrMatieres) {
                    const i = this.matieres.length;
                    // Date proposée : 2 matières par jour à partir de la dernière date (ou d'aujourd'hui)
                    const precedente = i > 0 ? this.dateDepuisTexte(this.matieres[i - 1].date) : null;
                    const jour = precedente ? new Date(precedente) : new Date();
                    if (precedente && i % 2 === 0) jour.setDate(jour.getDate() + 1);
                    this.matieres.push({
                        nom: '',
                        date: this.dateVersTexte(jour),
                        periode: i % 2 === 0 ? 'صباح' : 'مساء',
                        heure_debut: i % 2 === 0 ? '08:00' : '14:00',
                        heure_fin: i % 2 === 0 ? '12:00' : '18:00',
                        duree: '04:00'
                    });
                }
            }
            
            const tbody = document.getElementById('subjectsTableBody');
            tbody.innerHTML = '';
            
            this.matieres.forEach((matiere, i) => {
                const tr = document.createElement('tr');
                tr.dataset.index = i;
                tr.innerHTML = `
                    <td class="drag-cell"><span class="drag-handle" title="اسحب لتغيير ترتيب المادة"><i class="fas fa-grip-vertical"></i></span></td>
                    <td><input type="text" class="form-control" data-field="nom" data-index="${i}" value="${matiere.nom || ''}"></td>
                    <td><input type="date" class="form-control" data-field="date" data-index="${i}" value="${this.dateVersIso(matiere.date)}"></td>
                    <td>${this.selectCreneau(i, matiere)}</td>
                    <td>
                        <select class="form-control" data-field="periode" data-index="${i}">
                            <option value="صباح" ${matiere.periode === 'صباح' ? 'selected' : ''}>صباح</option>
                            <option value="مساء" ${matiere.periode === 'مساء' ? 'selected' : ''}>مساء</option>
                        </select>
                    </td>
                    <td><input type="time" class="form-control" data-field="heure_debut" data-index="${i}" value="${matiere.heure_debut}"></td>
                    <td><input type="time" class="form-control" data-field="heure_fin" data-index="${i}" value="${matiere.heure_fin}"></td>
                    <td><input type="text" class="form-control" data-field="duree" data-index="${i}" value="${matiere.duree || ''}" readonly></td>
                    <td class="row-actions">
                        <button type="button" class="btn-mini dup-matiere" data-index="${i}" title="نسخ هذا السطر أسفله">نسخ</button>
                        <button type="button" class="btn-mini danger del-matiere" data-index="${i}" title="حذف هذه المادة">حذف</button>
                    </td>
                `;
                tbody.appendChild(tr);
            });
            
            // Glisser-déposer : on saisit la poignée, on lâche au-dessus ou au-dessous d'une autre ligne
            let source = null;
            const nettoyer = () => tbody.querySelectorAll('.drop-avant, .drop-apres, .dragging')
                .forEach(x => x.classList.remove('drop-avant', 'drop-apres', 'dragging'));
            tbody.addEventListener('mousedown', (e) => {
                const poignee = e.target.closest('.drag-handle');
                if (poignee) poignee.closest('tr').draggable = true;
            });
            tbody.addEventListener('mouseup', () => tbody.querySelectorAll('tr[draggable="true"]').forEach(tr => { tr.draggable = false; }));
            tbody.addEventListener('dragstart', (e) => {
                const tr = e.target.closest('tr');
                if (!tr || !tr.draggable) { e.preventDefault(); return; }
                source = parseInt(tr.dataset.index, 10);
                tr.classList.add('dragging');
                e.dataTransfer.effectAllowed = 'move';
                e.dataTransfer.setData('text/plain', String(source));
            });
            tbody.addEventListener('dragover', (e) => {
                if (source === null) return;
                e.preventDefault();
                const tr = e.target.closest('tr');
                tbody.querySelectorAll('.drop-avant, .drop-apres').forEach(x => x.classList.remove('drop-avant', 'drop-apres'));
                if (!tr || parseInt(tr.dataset.index, 10) === source) return;
                const r = tr.getBoundingClientRect();
                tr.classList.add(e.clientY < r.top + r.height / 2 ? 'drop-avant' : 'drop-apres');
            });
            tbody.addEventListener('drop', (e) => {
                e.preventDefault();
                const tr = e.target.closest('tr');
                const de = source;
                if (de === null || !tr) return;
                const apres = tr.classList.contains('drop-apres');
                const cible = parseInt(tr.dataset.index, 10);
                nettoyer();
                source = null;
                if (cible !== de) this.deplacerMatiere(de, apres ? cible + 1 : cible);
            });
            tbody.addEventListener('dragend', (e) => {
                nettoyer();
                source = null;
                const tr = e.target.closest && e.target.closest('tr');
                if (tr) tr.draggable = false;
            });

            tbody.addEventListener('click', (e) => {
                const dup = e.target.closest('.dup-matiere');
                if (dup) { this.dupliquerMatiere(parseInt(dup.dataset.index, 10)); return; }
                const del = e.target.closest('.del-matiere');
                if (del) this.supprimerLigneMatiere(parseInt(del.dataset.index, 10));
            });

            tbody.addEventListener('change', (e) => {
                const target = e.target;
                const index = parseInt(target.dataset.index);
                if (target.classList.contains('creneau-select')) {
                    if (target.value) this.appliquerCreneau(index, target.value);
                    return;
                }
                if (!isNaN(index) && index >= 0 && index < this.matieres.length) {
                    if (target.dataset.field === 'periode') {
                        this.updateHeuresPeriode(index, target.value);
                    } else if (target.dataset.field === 'heure_debut' || target.dataset.field === 'heure_fin') {
                        this.calculerDuree(index);
                    }
                    this.sauvegarderMatiere(index);
                    this.majSelectCreneau(index);
                }
            });
            
            tbody.addEventListener('input', (e) => {
                const target = e.target;
                const index = parseInt(target.dataset.index);
                if (!isNaN(index) && index >= 0 && index < this.matieres.length && target.type === 'text') {
                    this.sauvegarderMatiere(index);
                }
            });
            
            this.saveToLocalStorage();
            
        } catch (error) {
            Swal.fire('خطأ', `خطأ في توليد نموذج المواد: ${error.message}`, 'error');
        }
    }

    // Déplace une matière à la position « vers » (index avant déplacement)
    deplacerMatiere(de, vers) {
        if (vers > de) vers--;
        if (vers === de || de < 0 || de >= this.matieres.length) return;
        this.memoriser('ترتيب المواد');
        const [m] = this.matieres.splice(de, 1);
        this.matieres.splice(vers, 0, m);
        this.genererFormulaireMatieres();
        this.toast(`تم نقل «${this.echapper(m.nom || 'المادة')}» إلى الرتبة ${vers + 1}`, { annulable: true });
    }

    updateHeuresPeriode(index, periode) {
        const heureDebutInput = document.querySelector(`[data-field="heure_debut"][data-index="${index}"]`);
        const heureFinInput = document.querySelector(`[data-field="heure_fin"][data-index="${index}"]`);
        const dureeInput = document.querySelector(`[data-field="duree"][data-index="${index}"]`);
        
        if (periode === 'صباح') {
            heureDebutInput.value = '08:00';
            heureFinInput.value = '12:00';
        } else {
            heureDebutInput.value = '14:00';
            heureFinInput.value = '18:00';
        }
        dureeInput.value = '04:00';
        
        if (index < this.matieres.length) {
            this.matieres[index].periode = periode;
            this.matieres[index].heure_debut = heureDebutInput.value;
            this.matieres[index].heure_fin = heureFinInput.value;
            this.matieres[index].duree = '04:00';
        }
        this.saveToLocalStorage();
    }

    calculerDuree(index) {
        const heureDebutInput = document.querySelector(`[data-field="heure_debut"][data-index="${index}"]`);
        const heureFinInput = document.querySelector(`[data-field="heure_fin"][data-index="${index}"]`);
        const dureeInput = document.querySelector(`[data-field="duree"][data-index="${index}"]`);
        
        if (!heureDebutInput || !heureFinInput || !dureeInput) return;
        if (!heureDebutInput.value || !heureFinInput.value) {
            dureeInput.value = '00:00';
            return;
        }
        
        const [h1, m1] = heureDebutInput.value.split(':').map(Number);
        const [h2, m2] = heureFinInput.value.split(':').map(Number);
        let totalMinutes = (h2 * 60 + m2) - (h1 * 60 + m1);
        if (totalMinutes < 0) totalMinutes += 24 * 60;
        
        const heures = Math.floor(totalMinutes / 60);
        const minutes = totalMinutes % 60;
        dureeInput.value = `${heures.toString().padStart(2, '0')}:${minutes.toString().padStart(2, '0')}`;
        
        if (index < this.matieres.length) {
            this.matieres[index].duree = dureeInput.value;
        }
        this.saveToLocalStorage();
    }

    // ---------- Horaires prédéfinis ----------

    texteCreneau(c) { return `${c.debut} - ${c.fin}`; }

    selectCreneau(i, m) {
        const actuel = this.creneaux.findIndex(c => c.debut === m.heure_debut && c.fin === m.heure_fin);
        return `<select class="form-control creneau-select" data-index="${i}">
            <option value="">${actuel < 0 ? 'توقيت مخصص' : 'اختر...'}</option>
            ${this.creneaux.map((c, k) => `<option value="${k}"${k === actuel ? ' selected' : ''}>${this.texteCreneau(c)}</option>`).join('')}
        </select>`;
    }

    majSelectCreneau(i) {
        const sel = document.querySelector(`#subjectsTableBody .creneau-select[data-index="${i}"]`);
        if (sel) sel.outerHTML = this.selectCreneau(i, this.matieres[i]);
    }

    appliquerCreneau(index, k) {
        const c = this.creneaux[parseInt(k, 10)];
        const m = this.matieres[index];
        if (!c || !m) return;
        m.heure_debut = c.debut;
        m.heure_fin = c.fin;
        m.periode = (this.minutes(c.debut) ?? 0) < 13 * 60 ? 'صباح' : 'مساء';
        const val = (f, v) => { const el = document.querySelector(`#subjectsTableBody [data-field="${f}"][data-index="${index}"]`); if (el) el.value = v; };
        val('heure_debut', c.debut); val('heure_fin', c.fin); val('periode', m.periode);
        this.calculerDuree(index);
        this.saveToLocalStorage();
    }

    // Barre des horaires prédéfinis (au-dessus du tableau des matières)
    barreCreneaux() {
        const barre = document.createElement('div');
        barre.className = 'creneaux-bar';
        const rendre = () => {
            barre.innerHTML = `
                <span class="creneaux-label">التوقيتات الجاهزة:</span>
                ${this.creneaux.map((c, k) => `<span class="creneau-chip ltr">${this.texteCreneau(c)}<button type="button" data-k="${k}" title="حذف">×</button></span>`).join('')}
                <span class="creneau-ajout">
                    <input type="time" class="form-control creneau-debut" value="08:00">
                    <span>إلى</span>
                    <input type="time" class="form-control creneau-fin" value="10:00">
                    <button type="button" class="btn-mini creneau-add">+ إضافة توقيت</button>
                </span>
                <button type="button" class="btn-mini creneau-tous" title="تطبيق التوقيت المختار على جميع المواد">تطبيق على الكل...</button>`;
        };
        rendre();
        barre.addEventListener('click', async (e) => {
            const suppr = e.target.closest('.creneau-chip button');
            if (suppr) {
                this.creneaux.splice(parseInt(suppr.dataset.k, 10), 1);
            } else if (e.target.closest('.creneau-add')) {
                const debut = barre.querySelector('.creneau-debut').value, fin = barre.querySelector('.creneau-fin').value;
                if (!debut || !fin || this.minutes(fin) <= this.minutes(debut)) {
                    Swal.fire('تنبيه', 'ساعة النهاية يجب أن تكون بعد ساعة البداية', 'warning');
                    return;
                }
                if (this.creneaux.some(c => c.debut === debut && c.fin === fin)) return;
                this.creneaux.push({ debut, fin });
                this.creneaux.sort((a, b) => this.minutes(a.debut) - this.minutes(b.debut) || this.minutes(a.fin) - this.minutes(b.fin));
            } else if (e.target.closest('.creneau-tous')) {
                const res = await Swal.fire({
                    title: 'تطبيق توقيت على جميع المواد',
                    input: 'select',
                    inputOptions: Object.fromEntries(this.creneaux.map((c, k) => [k, this.texteCreneau(c)])),
                    showCancelButton: true, confirmButtonText: 'تطبيق', cancelButtonText: 'إلغاء'
                });
                if (!res.isConfirmed || res.value === '') return;
                this.memoriser('تطبيق توقيت على جميع المواد');
                this.matieres.forEach((_, i) => this.appliquerCreneau(i, res.value));
                this.genererFormulaireMatieres();
                this.toast(`تم تطبيق التوقيت ${this.texteCreneau(this.creneaux[res.value])} على جميع المواد`, { annulable: true });
                return;
            } else return;
            this.saveToLocalStorage();
            rendre();
            document.querySelectorAll('#subjectsTableBody .creneau-select').forEach(sel => this.majSelectCreneau(parseInt(sel.dataset.index, 10)));
        });
        return barre;
    }

    dupliquerMatiere(index) {
        const m = this.matieres[index];
        if (!m) return;
        this.memoriser(`نسخ المادة ${m.nom || index + 1}`);
        this.matieres.splice(index + 1, 0, { ...m, nom: m.nom ? `${m.nom} (2)` : '' });
        document.getElementById('subjectCount').value = this.matieres.length;
        this.genererFormulaireMatieres();
        const champ = document.querySelector(`#subjectsTableBody [data-field="nom"][data-index="${index + 1}"]`);
        if (champ) { champ.focus(); champ.select(); }
        this.toast('تم نسخ السطر — غيّر اسم المادة الجديدة', { annulable: true });
    }

    supprimerLigneMatiere(index) {
        const m = this.matieres[index];
        if (!m) return;
        this.memoriser(`حذف المادة ${m.nom || index + 1}`);
        this.matieres.splice(index, 1);
        document.getElementById('subjectCount').value = this.matieres.length;
        if (this.matieres.length) this.genererFormulaireMatieres();
        else { document.getElementById('subjectsFormContainer').innerHTML = ''; this.saveToLocalStorage(); }
        this.toast(`تم حذف المادة <b>${this.echapper(m.nom || String(index + 1))}</b>`, { annulable: true });
    }

    sauvegarderMatiere(index) {
        if (index >= this.matieres.length) return;
        // Uniquement les champs du formulaire des matières
        const inputs = document.querySelectorAll(`#subjectsTableBody [data-field][data-index="${index}"]`);
        inputs.forEach(input => {
            const field = input.dataset.field;
            // Le calendrier donne AAAA-MM-JJ ; l'app garde le format JJ/MM/AAAA
            this.matieres[index][field] = field === 'date' ? this.isoVersTexte(input.value) : input.value;
        });
        this.saveToLocalStorage();
    }

    remplirFormulaireMatieres() {
        const tbody = document.getElementById('subjectsTableBody');
        if (!tbody) return;
        this.matieres.forEach((matiere, index) => {
            const inputs = document.querySelectorAll(`#subjectsTableBody [data-field][data-index="${index}"]`);
            inputs.forEach(input => {
                const field = input.dataset.field;
                input.value = field === 'date' ? this.dateVersIso(matiere.date) : (matiere[field] || '');
            });
        });
    }

    supprimerMatiere() {
        if (this.matieres.length === 0) {
            Swal.fire('تنبيه', 'لا توجد مواد للحذف', 'warning');
            return;
        }
        
        Swal.fire({
            title: 'حذف مادة',
            input: 'select',
            inputOptions: this.matieres.reduce((options, matiere, index) => {
                options[index] = matiere.nom || `مادة ${index + 1}`;
                return options;
            }, {}),
            inputPlaceholder: 'اختر المادة للحذف',
            showCancelButton: true,
            confirmButtonText: 'حذف',
            cancelButtonText: 'إلغاء',
            confirmButtonColor: '#d33'
        }).then((result) => {
            if (result.isConfirmed) {
                const index = parseInt(result.value);
                this.memoriser(`حذف المادة ${this.matieres[index].nom || index + 1}`);
                this.matieres.splice(index, 1);
                document.getElementById('subjectCount').value = this.matieres.length;
                this.genererFormulaireMatieres();
                this.remplirFormulaireMatieres();
                this.saveToLocalStorage();
                this.toast('تم حذف المادة', { annulable: true });
            }
        });
    }

    // ========== GÉNÉRATION DES AFFECTATIONS ==========

    genererAffectations() {
        try {
            if (this.professeurs.length === 0) {
                Swal.fire('خطأ', 'يرجى استيراد أو إضافة أساتذة أولاً', 'error');
                return;
            }
            
            const nbrSalles = parseInt(document.getElementById('roomCount').value) || 0;
            const nbrProfsSalle = parseInt(document.getElementById('profsPerRoom').value) || 2;
            const matieresValides = this.matieres.filter(m => m.nom && m.nom.trim());
            
            if (matieresValides.length === 0) {
                Swal.fire('خطأ', 'يرجى ملء المواد أولاً', 'error');
                return;
            }
            
            this.type_examen = document.getElementById('examType').value.trim() || "امتحان عادي";
            
            if (nbrSalles <= 0) {
                Swal.fire('خطأ', 'يرجى إدخال عدد القاعات', 'error');
                return;
            }
            
            this.ajusterSalles();
            this.salles = this.sallesConfig.map(x => x.nom);

            // Vérifier les données avant de générer ; les erreurs bloquent, les avertissements se confirment
            const verif = this.verifierAvantGeneration(nbrSalles, nbrProfsSalle, matieresValides);
            if (verif.erreurs.length || verif.avertissements.length) {
                this.afficherVerification(verif).then(continuer => {
                    if (continuer) this.executerGeneration(nbrProfsSalle, matieresValides);
                });
                return;
            }
            this.executerGeneration(nbrProfsSalle, matieresValides);
        } catch (error) {
            Swal.fire('خطأ', `خطأ في التوليد: ${error.message}`, 'error');
        }
    }

    executerGeneration(nbrProfsSalle, matieresValides) {
        try {
            this.memoriser(this.affectations.length ? 'إعادة توليد التوزيع' : 'توليد التوزيع');
            this.affectations = this.calculerAffectations(nbrProfsSalle, matieresValides);

            this.rafraichirResultats();
            this.saveToLocalStorage();

            const nbRes = parseInt(document.getElementById('reserveCount')?.value, 10) || 0;
            const manque = matieresValides.length * nbRes - this.reserves.length;
            this.switchTab('affectations');
            this.toast('تم توليد التوزيع' +
                (manque > 0 ? ` • تعذر إيجاد ${manque} أستاذ احتياطي (لا يوجد أساتذة متاحون كفاية)` : ''),
                { annulable: true, type: manque > 0 ? 'warning' : 'success' });
            
        } catch (error) {
            Swal.fire('خطأ', `خطأ في التوليد: ${error.message}`, 'error');
        }
    }

    // Contrôle des données avant génération. Retourne { erreurs: [...], avertissements: [...] }
    // Chaque élément : { texte, onglet } ; onglet = où aller pour corriger.
    verifierAvantGeneration(nbrSalles, nbrProfsSalle, matieres) {
        const erreurs = [], avertissements = [];
        const nbRes = Math.max(0, parseInt(document.getElementById('reserveCount')?.value, 10) || 0);
        const max = parseInt(document.getElementById('maxPerDay')?.value, 10) || 0;
        const pasPropreMatiere = document.getElementById('constraint1')?.checked;
        const actifs = this.professeurs.filter(p => !p.exempte);
        const parSeance = this.sallesConfig.reduce((t, x) => t + this.besoinSalle(x.nom), 0);
        const noms = this.sallesConfig.map(x => x.nom.trim());
        noms.filter((n, i) => noms.indexOf(n) !== i).filter((n, i, a) => a.indexOf(n) === i).forEach(n => {
            erreurs.push({ texte: `اسم القاعة «${n}» مكرر. يجب أن يكون لكل قاعة اسم مختلف.`, onglet: 'parametres' });
        });
        if (noms.some(n => !n)) erreurs.push({ texte: 'توجد قاعة بدون اسم.', onglet: 'parametres' });

        if (actifs.length === 0) {
            erreurs.push({ texte: 'جميع الأساتذة معفون من الحراسة.', onglet: 'professeurs' });
        }

        // Matières : nom unique, date, horaires cohérents
        const vus = new Map();
        matieres.forEach(m => {
            const nom = m.nom.trim();
            vus.set(nom, (vus.get(nom) || 0) + 1);
            if (!m.date || !this.dateDepuisTexte(m.date)) {
                erreurs.push({ texte: `مادة «${nom}»: لم يتم تحديد التاريخ.`, onglet: 'parametres' });
            }
            const d = this.minutes(m.heure_debut), f = this.minutes(m.heure_fin);
            if (d === null || f === null) {
                erreurs.push({ texte: `مادة «${nom}»: توقيت البداية أو النهاية غير محدد.`, onglet: 'parametres' });
            } else if (f <= d) {
                erreurs.push({ texte: `مادة «${nom}»: ساعة النهاية (${m.heure_fin}) قبل ساعة البداية (${m.heure_debut}).`, onglet: 'parametres' });
            }
        });
        vus.forEach((n, nom) => {
            if (n > 1) erreurs.push({ texte: `المادة «${nom}» مكررة ${n} مرات. يجب أن يكون لكل مادة اسم مختلف.`, onglet: 'parametres' });
        });

        // Séances qui se chevauchent (un prof ne peut pas surveiller les deux)
        for (let i = 0; i < matieres.length; i++) {
            for (let j = i + 1; j < matieres.length; j++) {
                const a = matieres[i], b = matieres[j];
                if (!a.date || this.normaliserDate(a.date) !== this.normaliserDate(b.date)) continue;
                const d1 = this.minutes(a.heure_debut), f1 = this.minutes(a.heure_fin);
                const d2 = this.minutes(b.heure_debut), f2 = this.minutes(b.heure_fin);
                if ([d1, f1, d2, f2].includes(null)) continue;
                if (d1 < f2 && d2 < f1) {
                    avertissements.push({ texte: `«${a.nom}» و«${b.nom}» في نفس اليوم (${a.date}) ويتداخل توقيتهما: يلزم أساتذة أكثر لتغطية الحصتين معا.`, onglet: 'parametres' });
                }
            }
        }

        // Nombre de profs disponibles pour chaque séance
        matieres.forEach(m => {
            if (!m.date) return;
            const dispo = actifs.filter(p => !this.estIndisponible(p, m.date, m.periode) &&
                !(pasPropreMatiere && String(p.matiere || '').trim() === m.nom)).length;
            if (dispo < parSeance) {
                avertissements.push({ texte: `«${m.nom}»: ${dispo} أستاذ متاح فقط لـ ${parSeance} خانة (${nbrSalles} قاعة). ستبقى ${parSeance - dispo} خانة على الأقل فارغة.`, onglet: 'professeurs' });
            } else if (dispo < parSeance + nbRes) {
                avertissements.push({ texte: `«${m.nom}»: لا يوجد أساتذة كفاية للاحتياط (${dispo - parSeance} من ${nbRes}).`, onglet: 'parametres' });
            }
        });

        // Maximum par jour : capacité de chaque journée
        if (max > 0) {
            const parJour = new Map();
            matieres.forEach(m => {
                if (!m.date) return;
                const k = this.normaliserDate(m.date);
                if (!parJour.has(k)) parJour.set(k, { date: m.date, n: 0 });
                parJour.get(k).n++;
            });
            parJour.forEach(({ date, n }) => {
                const besoin = n * (parSeance + nbRes);
                const capacite = actifs.length * Math.min(max, n);
                if (capacite < besoin) {
                    avertissements.push({ texte: `يوم ${date}: الحد الأقصى (${max} في اليوم) لا يكفي — يلزم ${besoin} حراسة والمتاح ${capacite} فقط.`, onglet: 'parametres' });
                }
            });
        }

        // Capacité de chaque journée : combien de séances un même prof peut prendre ce jour-là
        // (séances qui se chevauchent ; قيد 5 = pas deux séances collées ; maximum par jour)
        const pasCollees = document.getElementById('constraint5')?.checked;
        const joursCap = new Map();
        matieres.forEach(m => {
            if (!m.date) return;
            const k = this.normaliserDate(m.date);
            if (!joursCap.has(k)) joursCap.set(k, { date: m.date, liste: [] });
            joursCap.get(k).liste.push(m);
        });
        joursCap.forEach(({ date, liste }) => {
            if (liste.length < 2) return;
            liste.sort((a, b) => (this.minutes(a.heure_debut) ?? 0) - (this.minutes(b.heure_debut) ?? 0));
            // Nombre maximal de séances compatibles entre elles pour un même prof (choix glouton par heure)
            let n = 0, derniere = null;
            liste.forEach(m => {
                if (derniere) {
                    const pause = (this.minutes(m.heure_debut) ?? 0) - (this.minutes(derniere.heure_fin) ?? 0);
                    if (pause < 0 || (pasCollees && pause < 30)) return;
                }
                n++; derniere = m;
            });
            // Si seul le maximum par jour limite, l'avertissement ci-dessus suffit
            if (n >= (max > 0 ? Math.min(max, liste.length) : liste.length)) return;
            if (max > 0) n = Math.min(n, max);
            const besoin = liste.length * (parSeance + nbRes);
            const capacite = actifs.length * n;
            if (capacite < besoin) {
                const causes = [];
                if (pasCollees) causes.push('«تجنب حصتين متتاليتين»');
                else causes.push('تداخل التوقيت بين الحصص');
                if (max > 0) causes.push(`الحد الأقصى (${max} في اليوم)`);
                avertissements.push({ texte: `يوم ${date}: ${liste.length} حصص، وكل أستاذ يمكنه حراسة ${n} فقط بسبب ${causes.join(' و')}. يلزم ${besoin} خانة والمتاح ${capacite} فقط: ستبقى ${besoin - capacite} خانة فارغة تقريبا. ألغِ أحد هذه القيود أو أضف أساتذة.`, onglet: 'parametres' });
            }
        });

        const etab = this.lireEtablissement();
        if (!etab.ecoleName || !etab.academicYear) {
            avertissements.push({ texte: 'معلومات المؤسسة غير مكتملة: ستظهر ناقصة في الاستدعاءات والوثائق.', onglet: 'etablissement' });
        }
        const sansMatiere = this.professeurs.filter(p => !String(p.matiere || '').trim()).length;
        if (sansMatiere && pasPropreMatiere) {
            avertissements.push({ texte: `${sansMatiere} أستاذ بدون مادة: لا يمكن تطبيق قيد «لا يراقب مادته» عليهم.`, onglet: 'professeurs' });
        }
        return { erreurs, avertissements };
    }

    // Affiche le résultat de la vérification. Résout true si l'utilisateur choisit de générer quand même.
    async afficherVerification({ erreurs, avertissements }) {
        const e = t => this.echapper(t);
        const liste = (items, classe) => `<ul class="verif-liste ${classe}">${items.map(x =>
            `<li><span>${e(x.texte)}</span><button type="button" class="verif-aller" data-onglet="${x.onglet}">تصحيح</button></li>`).join('')}</ul>`;
        const html = `<div class="verif">
            ${erreurs.length ? `<div class="verif-titre erreur">يجب تصحيح ${erreurs.length === 1 ? 'هذا الخطأ' : `هذه الأخطاء (${erreurs.length})`} قبل التوليد</div>${liste(erreurs, 'erreur')}` : ''}
            ${avertissements.length ? `<div class="verif-titre avert">تنبيهات (${avertissements.length})</div>${liste(avertissements, 'avert')}` : ''}
        </div>`;
        const bloque = erreurs.length > 0;
        const res = await Swal.fire({
            title: 'التحقق قبل التوليد',
            html,
            icon: bloque ? 'error' : 'warning',
            width: 680,
            showCancelButton: !bloque,
            confirmButtonText: bloque ? 'حسنا' : 'متابعة التوليد',
            cancelButtonText: 'الرجوع للتصحيح',
            didOpen: (popup) => {
                popup.querySelectorAll('.verif-aller').forEach(btn => btn.addEventListener('click', () => {
                    Swal.close();
                    this.switchTab(btn.dataset.onglet);
                }));
            }
        });
        return !bloque && res.isConfirmed;
    }

    calculerAffectations(nbrProfsSalle, matieres) {
        const affectations = [];
        const historiqueProfs = {};
        // Nombre de surveillances déjà données à chaque prof (pour l'équilibre)
        const charge = {};
        // Équilibre annuel : on part des surveillances déjà faites dans les autres sessions de la même année
        const annuel = !!document.getElementById('constraint6')?.checked && !!this.sessions;
        if (annuel) {
            this.sessionsAnnee().filter(x => x.id !== this.sessions.active).forEach(x => {
                Object.entries(this.statsSession(x.data || {}).st).forEach(([nom, v]) => { charge[nom] = (charge[nom] || 0) + v.surv; });
            });
        }
        const equilibre = !!document.getElementById('constraint4')?.checked || annuel;
        // Stocker les infos des matières pour le rapport post-calcul
        this._matieresInfo = {};
        matieres.forEach(m => {
            this._matieresInfo[m.nom] = {
                date: m.date,
                periode: m.periode,
                demiJournee: `${m.date}-${m.periode}`
            };
        });

        matieres.forEach(matiere => {
            const demiJournee = `${matiere.date}-${matiere.periode}`;
            const dateHeure = `${matiere.date} ${matiere.heure_debut}-${matiere.heure_fin}`;

            this.salles.forEach(salle => {
                const profsAffectesASalle = [];
                const profsDisponibles = [...this.professeurs];

                for (let i = profsDisponibles.length - 1; i > 0; i--) {
                    const j = Math.floor(Math.random() * (i + 1));
                    [profsDisponibles[i], profsDisponibles[j]] = [profsDisponibles[j], profsDisponibles[i]];
                }
                // Équilibre : les moins chargés d'abord (l'ordre aléatoire départage les ex æquo)
                if (equilibre) {
                    profsDisponibles.sort((a, b) => (charge[a.nom] || 0) - (charge[b.nom] || 0));
                }

                for (let i = 0; i < this.besoinSalle(salle); i++) {
                    let profTrouve = null;

                    for (const prof of profsDisponibles) {
                        if (!profsAffectesASalle.includes(prof) &&
                            this.estProfesseurValide(prof, salle, demiJournee, matiere.nom, affectations, historiqueProfs)) {
                            profTrouve = prof;
                            break;
                        }
                    }

                    if (profTrouve) {
                        profsAffectesASalle.push(profTrouve);
                        const profId = profTrouve.nom;

                        if (!historiqueProfs[profId]) {
                            historiqueProfs[profId] = { salles: new Set(), matieres: new Set(), creneaux: new Set() };
                        }

                        historiqueProfs[profId].salles.add(salle);
                        historiqueProfs[profId].matieres.add(matiere.nom);
                        historiqueProfs[profId].creneaux.add(demiJournee);

                        affectations.push({
                            matiere: matiere.nom,
                            date_heure: dateHeure,
                            salle: salle,
                            professeur: profTrouve.nom,
                            periode: matiere.periode
                        });
                        charge[profTrouve.nom] = (charge[profTrouve.nom] || 0) + 1;
                    }
                }
            });

            // Places restées vides : on déplace des collègues d'une salle à l'autre pour les remplir
            this.salles.forEach(salle => {
                const occupees = () => affectations.filter(a => a.matiere === matiere.nom && a.salle === salle).length;
                while (occupees() < this.besoinSalle(salle) &&
                       this.comblerPlace(salle, matiere, affectations, historiqueProfs, charge)) { /* place suivante */ }
            });
        });

        // ── Surveillants de réserve pour chaque séance ──
        const nbReserve = Math.max(0, parseInt(document.getElementById('reserveCount')?.value, 10) || 0);
        this.reserves = [];
        matieres.forEach(matiere => {
            const dateHeure = `${matiere.date} ${matiere.heure_debut}-${matiere.heure_fin}`;
            const candidats = [...this.professeurs];
            for (let i = candidats.length - 1; i > 0; i--) {
                const j = Math.floor(Math.random() * (i + 1));
                [candidats[i], candidats[j]] = [candidats[j], candidats[i]];
            }
            // Les moins sollicités d'abord (une réserve compte pour une demi-surveillance)
            const poids = nom => (charge[nom] || 0) + 0.5 * this.reserves.filter(r => r.professeur === nom).length;
            candidats.sort((a, b) => poids(a.nom) - poids(b.nom));
            let pris = 0;
            for (const prof of candidats) {
                if (pris >= nbReserve) break;
                const raisons = this.raisonsIndisponibilite(prof.nom, matiere.nom, null, { affectations, reserves: this.reserves });
                if (raisons.length === 0) {
                    this.reserves.push({ matiere: matiere.nom, date_heure: dateHeure, periode: matiere.periode, professeur: prof.nom });
                    pris++;
                }
            }
        });

        // ── Construire le rapport APRÈS que toutes les affectations sont finalisées ──
        // Cela garantit que historiqueProfs est complet et cohérent.
        this.rapportNonAffectes = {};

        const pasPropreMatiere = document.getElementById('constraint1').checked;
        const pasMemeSalle    = document.getElementById('constraint2').checked;

        matieres.forEach(matiere => {
            const demiJournee = `${matiere.date}-${matiere.periode}`;
            const [date, periode] = [matiere.date, matiere.periode];

            // Ensemble des profs effectivement affectés à cette matière (dédupliqué)
            const profsAffectesSet = new Set(
                affectations.filter(a => a.matiere === matiere.nom).map(a => a.professeur)
            );

            this.rapportNonAffectes[matiere.nom] = {};

            this.professeurs.forEach(prof => {
                if (profsAffectesSet.has(prof.nom)) {
                    // Affecté — ne pas inclure dans le rapport des non-affectés
                    return;
                }

                // Ce prof n'a PAS été affecté à cette matière — calculer pourquoi
                const indispos = prof.indisponibilites || [];
                const profMatiere = typeof prof.matiere === 'string' ? prof.matiere.trim() : String(prof.matiere || '').trim();
                const hist = historiqueProfs[prof.nom];
                const raisons = [];

                if (prof.exempte) {
                    raisons.push('معفى من الحراسة');
                } else if (this.estIndisponible(prof, date, periode)) {
                    raisons.push('غير متوفر في هذا اليوم/الفترة');
                }
                if (!prof.exempte) {
                    raisons.push(...this.raisonsRegles(prof, matiere.nom, affectations, this.reserves)
                        .filter(r => !raisons.includes(r)));
                }
                if (pasPropreMatiere && profMatiere === matiere.nom) {
                    raisons.push('يدرّس هذه المادة (قيد 1)');
                }
                if (pasMemeSalle && hist && hist.salles.size >= this.salles.length) {
                    raisons.push('استنفد جميع القاعات (قيد 2)');
                }
                if (raisons.length === 0) {
                    raisons.push('لم تتوفر خانة شاغرة مناسبة');
                }

                this.rapportNonAffectes[matiere.nom][prof.nom] = {
                    prof,
                    raison: raisons.join(' | ')
                };
            });
        });

        return affectations;
    }

    // Remplit une place vide de la salle en respectant toutes les règles : avec un prof libre, sinon en y
    // déplaçant un surveillant d'une autre salle, dont la place est comblée à son tour (2 déplacements au plus).
    // Retourne false, sans rien changer, si c'est impossible.
    comblerPlace(salle, matiere, affectations, historique, charge, vues = [salle]) {
        const demiJournee = `${matiere.date}-${matiere.periode}`;
        const valide = prof => this.estProfesseurValide(prof, salle, demiJournee, matiere.nom, affectations, historique);

        const libre = this.professeurs.filter(valide)
            .sort((a, b) => (charge[a.nom] || 0) - (charge[b.nom] || 0))[0];
        if (libre) {
            const h = historique[libre.nom] ||
                (historique[libre.nom] = { salles: new Set(), matieres: new Set(), creneaux: new Set() });
            h.salles.add(salle);
            h.matieres.add(matiere.nom);
            h.creneaux.add(demiJournee);
            affectations.push({
                matiere: matiere.nom,
                date_heure: `${matiere.date} ${matiere.heure_debut}-${matiere.heure_fin}`,
                salle, professeur: libre.nom, periode: matiere.periode
            });
            charge[libre.nom] = (charge[libre.nom] || 0) + 1;
            return true;
        }
        if (vues.length > 2) return false;

        for (const a of affectations.filter(x => x.matiere === matiere.nom && !vues.includes(x.salle))) {
            const prof = this.professeurs.find(p => p.nom === a.professeur);
            const i = affectations.indexOf(a);
            affectations.splice(i, 1);
            const possible = prof && valide(prof);
            affectations.splice(i, 0, a);
            if (!possible) continue;

            const ancienne = a.salle, sallesProf = historique[prof.nom].salles;
            historique[prof.nom].salles = new Set([...sallesProf].filter(x => x !== ancienne)).add(salle);
            a.salle = salle;
            if (this.comblerPlace(ancienne, matiere, affectations, historique, charge, [...vues, ancienne])) return true;
            a.salle = ancienne;
            historique[prof.nom].salles = sallesProf;
        }
        return false;
    }

    estProfesseurValide(prof, salle, demiJournee, matiere, affectationsExistantes, historique) {
        // La date peut contenir des « - » : on coupe sur le dernier
        const sep = demiJournee.lastIndexOf('-');
        const date = demiJournee.slice(0, sep);
        const periode = demiJournee.slice(sep + 1);

        if (this.estIndisponible(prof, date, periode)) return false;

        // Règle absolue : un prof ne peut pas surveiller deux salles de la même séance
        if (affectationsExistantes.some(a => a.matiere === matiere && a.professeur === prof.nom)) return false;

        const pasPropreMatiere = document.getElementById('constraint1').checked;
        const pasMemeSalle = document.getElementById('constraint2').checked;
        const pasMemeGroupe = document.getElementById('constraint3').checked;
        
        const profId = prof.nom;
        const profMatiere = typeof prof.matiere === 'string' ? prof.matiere.trim() : String(prof.matiere || '').trim();
        
        if (pasPropreMatiere && profMatiere === matiere) return false;
        if (pasMemeSalle && historique[profId] && historique[profId].salles.has(salle)) return false;
        if (pasMemeGroupe && this.dejaEnsemble(profId, matiere, salle, affectationsExistantes)) return false;
        if (this.raisonsRegles(prof, matiere, affectationsExistantes, []).length) return false;

        return true;
    }

    // ========== SALLES ==========

    profsParDefaut() {
        return Math.max(1, parseInt(document.getElementById('profsPerRoom')?.value, 10) || 2);
    }

    // Nombre de surveillants voulus dans une salle (personnalisé ou nombre général)
    besoinSalle(nom) {
        const x = this.sallesConfig.find(c => c.nom === nom);
        const n = x ? parseInt(x.profs, 10) : NaN;
        return n > 0 ? n : this.profsParDefaut();
    }

    // Aligne la liste des salles sur « عدد القاعات » en gardant les noms déjà saisis
    ajusterSalles() {
        const n = Math.max(0, parseInt(document.getElementById('roomCount')?.value, 10) || 0);
        const pris = new Set(this.sallesConfig.map(x => x.nom));
        let k = 1;
        while (this.sallesConfig.length < n) {
            while (pris.has(`القاعة ${k}`)) k++;
            pris.add(`القاعة ${k}`);
            this.sallesConfig.push({ nom: `القاعة ${k}`, profs: '' });
        }
        if (this.sallesConfig.length > n) this.sallesConfig = this.sallesConfig.slice(0, n);
        this.majResumeSalles();
    }

    majResumeSalles() {
        const el = document.getElementById('sallesResume');
        if (!el) return;
        const n = this.sallesConfig.length;
        const total = this.sallesConfig.reduce((t, x) => t + this.besoinSalle(x.nom), 0);
        const perso = this.sallesConfig.some((x, i) => x.nom !== `القاعة ${i + 1}`) || this.sallesConfig.some(x => parseInt(x.profs, 10) > 0);
        el.innerHTML = n ? `<b>${n}</b> قاعة • <b>${total}</b> حارس في كل حصة${perso ? ' • أسماء وأعداد مخصصة' : ''}` : 'لا توجد قاعات';
    }

    ouvrirSalles() {
        this.ajusterSalles();
        const e = t => this.echapper(t);
        document.getElementById('sallesTableBody').innerHTML = this.sallesConfig.map(x => this.ligneSalle(x.nom, x.profs)).join('');
        this.majLignesSalles();
        this.showModal('sallesModal');
    }

    ligneSalle(nom, profs) {
        const e = t => this.echapper(t);
        return `<tr>
            <td class="c num-salle"></td>
            <td><input type="text" class="form-control salle-nom" value="${e(nom)}"></td>
            <td><input type="number" class="form-control salle-profs" min="1" value="${e(profs || '')}" placeholder="${this.profsParDefaut()}"></td>
            <td class="c"><button type="button" class="btn-icon del-salle" title="حذف القاعة">×</button></td>
        </tr>`;
    }

    ajouterLigneSalle() {
        const tbody = document.getElementById('sallesTableBody');
        const noms = new Set([...tbody.querySelectorAll('.salle-nom')].map(i => i.value.trim()));
        let k = tbody.children.length + 1;
        while (noms.has(`القاعة ${k}`)) k++;
        tbody.insertAdjacentHTML('beforeend', this.ligneSalle(`القاعة ${k}`, ''));
        this.majLignesSalles();
        tbody.lastElementChild.querySelector('.salle-nom').select();
    }

    majLignesSalles() {
        const lignes = [...document.querySelectorAll('#sallesTableBody tr')];
        let total = 0;
        const noms = lignes.map(tr => tr.querySelector('.salle-nom').value.trim());
        lignes.forEach((tr, i) => {
            tr.querySelector('.num-salle').textContent = i + 1;
            total += parseInt(tr.querySelector('.salle-profs').value, 10) || this.profsParDefaut();
            tr.querySelector('.salle-nom').classList.toggle('invalide', !noms[i] || noms.indexOf(noms[i]) !== i);
        });
        document.getElementById('sallesTotal').textContent = `${lignes.length} قاعة • ${total} حارس في كل حصة`;
    }

    sauverSalles() {
        const lignes = [...document.querySelectorAll('#sallesTableBody tr')].map(tr => ({
            nom: tr.querySelector('.salle-nom').value.trim(),
            profs: tr.querySelector('.salle-profs').value.trim()
        }));
        const noms = lignes.map(l => l.nom);
        if (noms.some(n => !n)) { Swal.fire('تنبيه', 'يرجى تسمية جميع القاعات', 'warning'); return; }
        const double = noms.find((n, i) => noms.indexOf(n) !== i);
        if (double) { Swal.fire('تنبيه', `اسم القاعة «${double}» مكرر`, 'warning'); return; }
        this.memoriser('تعديل القاعات');
        this.sallesConfig = lignes;
        document.getElementById('roomCount').value = lignes.length;
        this.majResumeSalles();
        this.saveToLocalStorage();
        this.closeModal('sallesModal');
        this.toast(`تم حفظ ${lignes.length} قاعة` + (this.affectations.length ? ' — أعد توليد التوزيع لتطبيقها' : ''), { annulable: true });
    }

    // ========== SÉANCES, CONTRAINTES ET CHARGE ==========

    // "08:30" -> 510 (minutes) ; null si l'heure est absente ou invalide
    minutes(heure) {
        const m = String(heure || '').match(/^(\d{1,2}):(\d{2})/);
        return m ? parseInt(m[1], 10) * 60 + parseInt(m[2], 10) : null;
    }

    // Deux séances le même jour avec moins de 30 minutes entre elles (ou qui se chevauchent)
    seancesCollees(nom1, nom2) {
        const a = this.infoSeance(nom1), b = this.infoSeance(nom2);
        if (!a.date || this.normaliserDate(a.date) !== this.normaliserDate(b.date)) return false;
        const d1 = this.minutes(a.debut), f1 = this.minutes(a.fin), d2 = this.minutes(b.debut), f2 = this.minutes(b.fin);
        if ([d1, f1, d2, f2].includes(null)) return false;
        const pause = Math.max(d2 - f1, d1 - f2);
        return pause < 30;
    }

    // Deux séances le même jour dont les horaires se chevauchent (un prof ne peut pas être aux deux)
    seancesChevauchent(nom1, nom2) {
        const a = this.infoSeance(nom1), b = this.infoSeance(nom2);
        if (!a.date || this.normaliserDate(a.date) !== this.normaliserDate(b.date)) return false;
        const d1 = this.minutes(a.debut), f1 = this.minutes(a.fin), d2 = this.minutes(b.debut), f2 = this.minutes(b.fin);
        if ([d1, f1, d2, f2].includes(null)) return false;
        return d1 < f2 && d2 < f1;
    }

    // قيد 3 : collègue de la salle avec qui ce prof a déjà surveillé dans une autre séance (null si aucun)
    dejaEnsemble(nomProf, nomMatiere, salle, affectations, compte = () => true) {
        const collegues = affectations
            .filter(a => compte(a) && a.matiere === nomMatiere && a.salle === salle && a.professeur !== nomProf)
            .map(a => a.professeur);
        if (!collegues.length) return null;
        const places = new Set(affectations
            .filter(a => compte(a) && a.professeur === nomProf && a.matiere !== nomMatiere)
            .map(a => a.matiere + '|' + a.salle));
        return collegues.find(c => affectations.some(a => compte(a) && a.professeur === c &&
            a.matiere !== nomMatiere && places.has(a.matiere + '|' + a.salle))) || null;
    }

    // Règles propres au professeur (exemption, maximum par jour, séances collées).
    // Les surveillances ET les réserves comptent. Liste vide = rien ne s'y oppose.
    raisonsRegles(prof, nomMatiere, affectations, reserves, compte = () => true) {
        const raisons = [];
        if (prof.exempte) {
            raisons.push('معفى من الحراسة' + (prof.motifExemption ? ` (${prof.motifExemption})` : ''));
            return raisons;
        }
        const seance = this.infoSeance(nomMatiere);
        const jour = this.normaliserDate(seance.date);
        const autres = new Set([...affectations, ...reserves]
            .filter(a => compte(a) && a.professeur === prof.nom && a.matiere !== nomMatiere)
            .map(a => a.matiere));
        const memeJour = [...autres].filter(m => this.normaliserDate(this.infoSeance(m).date) === jour);
        const max = parseInt(document.getElementById('maxPerDay')?.value, 10) || 0;
        if (max > 0 && memeJour.length >= max) {
            raisons.push(`بلغ الحد الأقصى (${max}) في هذا اليوم`);
        }
        if (memeJour.some(m => this.seancesChevauchent(m, nomMatiere))) {
            raisons.push('يحرس حصة أخرى في نفس التوقيت');
        } else if (document.getElementById('constraint5')?.checked && memeJour.some(m => this.seancesCollees(m, nomMatiere))) {
            raisons.push('حصة متتالية بدون استراحة');
        }
        return raisons;
    }

    // Infos d'une séance (= une matière) : date, période, horaire
    infoSeance(nomMatiere) {
        const m = this.matieres.find(x => x && x.nom === nomMatiere);
        const a = this.affectations.find(x => x.matiere === nomMatiere) ||
                  (this.reserves || []).find(x => x.matiere === nomMatiere);
        let date = m ? m.date : '', debut = m ? m.heure_debut : '', fin = m ? m.heure_fin : '';
        if (!m && a && a.date_heure) {
            const [d, h = ''] = String(a.date_heure).split(' ');
            date = d; [debut, fin] = h.split('-');
        }
        const periode = m ? m.periode : (a ? a.periode : '');
        return {
            matiere: nomMatiere, date, debut: debut || '', fin: fin || '', periode,
            date_heure: a ? a.date_heure : `${date} ${debut}-${fin}`
        };
    }

    // Pourquoi ce prof ne peut PAS être placé sur cette séance (liste vide = possible).
    // salle = null pour une place de réserve. "ignorer" = entrées à ne pas compter (celle qu'on remplace).
    raisonsIndisponibilite(nomProf, nomMatiere, salle, etat = {}, ignorer = []) {
        const affectations = etat.affectations || this.affectations;
        const reserves = etat.reserves || this.reserves || [];
        const prof = this.professeurs.find(p => p.nom === nomProf);
        if (!prof) return ['غير موجود في قائمة الأساتذة'];
        const seance = this.infoSeance(nomMatiere);
        const m = this.matieres.find(x => x && x.nom === nomMatiere);
        if (m) { seance.date = m.date; seance.periode = m.periode; }
        const compte = e => !ignorer.includes(e);
        const memeDemiJournee = a => {
            const s = this.infoSeance(a.matiere);
            return this.normaliserDate(s.date) === this.normaliserDate(seance.date) &&
                   this.normaliserPeriode(s.periode) === this.normaliserPeriode(seance.periode);
        };
        const raisons = [];

        if (this.estIndisponible(prof, seance.date, seance.periode)) raisons.push('غير متوفر في هذه الفترة');
        if (affectations.some(a => compte(a) && a.matiere === nomMatiere && a.professeur === nomProf)) {
            raisons.push('يحرس في قاعة أخرى لنفس الحصة');
        }
        if (reserves.some(r => compte(r) && r.matiere === nomMatiere && r.professeur === nomProf)) {
            raisons.push('احتياطي في نفس الحصة');
        }
        const profMatiere = String(prof.matiere || '').trim();
        if (document.getElementById('constraint1')?.checked && profMatiere === nomMatiere) {
            raisons.push('يدرّس هذه المادة');
        }
        // Une réserve doit toujours être libre sur toute la demi-journée
        if (!salle &&
            [...affectations, ...reserves].some(a => compte(a) && a.professeur === nomProf && a.matiere !== nomMatiere && memeDemiJournee(a))) {
            raisons.push('مشغول بمادة أخرى في نفس الفترة');
        }
        if (salle && document.getElementById('constraint3')?.checked) {
            const c = this.dejaEnsemble(nomProf, nomMatiere, salle, affectations, compte);
            if (c) raisons.push(`سبق أن حرس مع ${c}`);
        }
        if (salle && document.getElementById('constraint2')?.checked &&
            affectations.some(a => compte(a) && a.professeur === nomProf && a.salle === salle && a.matiere !== nomMatiere)) {
            raisons.push('سبق أن حرس في نفس القاعة');
        }
        raisons.push(...this.raisonsRegles(prof, nomMatiere, affectations, reserves, compte));
        return raisons;
    }

    // { nom: { surv, res } } pour tous les professeurs
    chargeProfs() {
        const c = {};
        this.professeurs.forEach(p => { c[p.nom] = { surv: 0, res: 0 }; });
        this.affectations.forEach(a => { if (c[a.professeur]) c[a.professeur].surv++; });
        (this.reserves || []).forEach(r => { if (c[r.professeur]) c[r.professeur].res++; });
        return c;
    }

    rafraichirResultats() {
        this.afficherResultats();
        this.afficherStatsAffectations();
        this.afficherProfsNonAffectes();
        this.afficherEquite();
        this.afficherBilan();
    }

    afficherResultats() {
        const tbody = document.getElementById('assignmentsTableBody');
        tbody.innerHTML = '';
        const hint = document.getElementById('editHint');
        if (hint) hint.style.display = this.affectations.length ? '' : 'none';
        const parProf = this.vueResultats === 'prof' && this.affectations.length > 0;
        document.getElementById('vueBar').style.display = this.affectations.length ? '' : 'none';
        document.querySelectorAll('#vueBar .seg-btn').forEach(b => b.classList.toggle('active', b.dataset.vue === this.vueResultats));
        document.getElementById('vueProfsSearch').style.display = parProf ? '' : 'none';
        document.getElementById('vueMatieres').style.display = parProf ? 'none' : '';
        document.getElementById('vueProfs').style.display = parProf ? '' : 'none';
        if (this.affectations.length === 0) return;
        if (parProf) { this.afficherVueProfs(); return; }

        const e = t => this.echapper(t);
        // Grouper par matière puis par salle, en gardant l'index de chaque affectation
        const parMatiere = new Map();
        this.affectations.forEach((a, index) => {
            if (!parMatiere.has(a.matiere)) parMatiere.set(a.matiere, new Map());
            const salles = parMatiere.get(a.matiere);
            if (!salles.has(a.salle)) salles.set(a.salle, { date_heure: a.date_heure, entrees: [] });
            salles.get(a.salle).entrees.push(index);
        });
        let nbrProfsSalle = 1;
        parMatiere.forEach(salles => salles.forEach((s, nom) => { nbrProfsSalle = Math.max(nbrProfsSalle, s.entrees.length, this.besoinSalle(nom)); }));

        const thead = document.querySelector('#assignmentsTable thead tr');
        let entete = '<th>الحالة</th>';
        for (let i = nbrProfsSalle; i >= 1; i--) entete += `<th>الأستاذ ${i}</th>`;
        thead.innerHTML = entete + '<th>القاعة</th><th>تاريخ ووقت الامتحان</th><th>المادة</th>';

        const cellule = (index) => {
            const a = this.affectations[index];
            return `<td class="cell-prof" data-type="surv" data-index="${index}">${e(a.professeur)}</td>`;
        };
        const celluleVide = (matiere, salle) =>
            `<td class="cell-prof cell-vide" data-type="vide" data-matiere="${e(matiere)}" data-salle="${e(salle)}"><i class="fas fa-plus"></i></td>`;

        parMatiere.forEach((salles, matiere) => {
            salles.forEach((info, salle) => {
                const tr = document.createElement('tr');
                const besoin = this.besoinSalle(salle);
                const complet = info.entrees.length >= besoin;
                let html = `<td>${complet ? '<span class="status-badge status-available">مكتمل</span>' : '<span class="status-badge status-unavailable">ناقص</span>'}</td>`;
                for (let i = nbrProfsSalle - 1; i >= 0; i--) {
                    html += info.entrees[i] !== undefined ? cellule(info.entrees[i])
                        : (i < besoin ? celluleVide(matiere, salle) : '<td class="cell-na"></td>');
                }
                html += `<td>${e(salle)}</td><td>${e(info.date_heure)}</td><td>${e(matiere)}</td>`;
                tr.innerHTML = html;
                tbody.appendChild(tr);
            });

            // Ligne de réserve de la séance
            const reserves = (this.reserves || []).map((r, i) => ({ r, i })).filter(x => x.r.matiere === matiere);
            const tr = document.createElement('tr');
            tr.className = 'reserve-row';
            const noms = reserves.map(x =>
                `<span class="chip cell-prof" data-type="reserve" data-index="${x.i}">${e(x.r.professeur)}</span>`).join('');
            tr.innerHTML = `<td colspan="${nbrProfsSalle + 4}">
                    <span class="reserve-label">الاحتياط — ${e(matiere)}:</span>
                    ${noms || '<span class="muted">لا يوجد</span>'}
                    <span class="chip chip-add cell-prof" data-type="reserve-vide" data-matiere="${e(matiere)}">+ إضافة</span>
                </td>`;
            tbody.appendChild(tr);
        });
    }

    // Vue « حسب الأستاذ » : les séances de chaque prof, cliquables pour les modifier
    afficherVueProfs() {
        const zone = document.getElementById('vueProfs');
        const e = t => this.echapper(t);
        const recherche = (document.getElementById('vueProfsSearch').value || '').trim();
        const minutes = this.minutesParProf();
        const lignes = this.professeurs
            .filter(p => !recherche || `${p.nom} ${p.matiere}`.includes(recherche))
            .map(p => {
                const seances = [
                    ...this.affectations.map((a, i) => ({ a, i, type: 'surv' })),
                    ...(this.reserves || []).map((a, i) => ({ a, i, type: 'reserve' }))
                ].filter(x => x.a.professeur === p.nom)
                 .map(x => ({ ...x, info: this.infoSeance(x.a.matiere) }))
                 .sort((x, y) => this.cleTri(x.info) - this.cleTri(y.info));
                return { p, seances };
            })
            .sort((x, y) => (x.p.exempte - y.p.exempte) || y.seances.length - x.seances.length || x.p.nom.localeCompare(y.p.nom, 'ar'));

        zone.innerHTML = `<table class="data-table vue-profs-table">
            <thead><tr><th style="width:20%">الأستاذ</th><th style="width:12%">المادة</th><th class="c" style="width:8%">الحصص</th><th class="c" style="width:8%">الساعات</th><th>الحصص (انقر للتعويض أو الإزالة)</th></tr></thead>
            <tbody>${lignes.map(({ p, seances }) => `<tr class="${p.exempte ? 'row-exempt' : ''}">
                <td><b>${e(p.nom)}</b></td>
                <td>${e(p.matiere || '')}</td>
                <td class="c">${seances.filter(x => x.type === 'surv').length}${seances.some(x => x.type === 'reserve') ? ` <span class="muted">+${seances.filter(x => x.type === 'reserve').length} احت.</span>` : ''}</td>
                <td class="c">${this.formatHeures(minutes[p.nom]?.surv || 0)}</td>
                <td class="seances-cell">${p.exempte ? `<span class="muted">معفى من الحراسة${p.motifExemption ? ' — ' + e(p.motifExemption) : ''}</span>` :
                    seances.map(x => `<span class="seance-chip cell-prof${x.type === 'reserve' ? ' reserve' : ''}" data-type="${x.type}" data-index="${x.i}" title="${e(x.info.jour || '')} ${e(x.info.date)} ${e(x.info.debut)}-${e(x.info.fin)}">
                        <b>${e(x.a.matiere)}</b><span>${e(x.info.date)}</span><span class="ltr">${e(x.info.debut)}</span><span>${x.type === 'reserve' ? 'احتياطي' : e(x.a.salle)}</span></span>`).join('') +
                    `<button type="button" class="seance-add add-seance" data-prof="${e(p.nom)}">+ حصة</button>`}</td>
            </tr>`).join('')}</tbody></table>`;
        if (!lignes.length) zone.innerHTML = '<p class="empty-row">لا توجد نتائج مطابقة للبحث.</p>';
    }

    cleTri(info) {
        const d = this.dateDepuisTexte(info.date);
        return (d ? d.getTime() : 0) + (this.minutes(info.debut) || 0) * 60000;
    }

    // Ajouter une séance à un prof : place libre dans une salle ou en réserve, sans enfreindre les règles
    async ajouterSeanceProf(nom) {
        const e = t => this.echapper(t);
        const options = {};
        const seances = [...new Set(this.affectations.map(a => a.matiere))]
            .map(m => this.infoSeance(m)).sort((a, b) => this.cleTri(a) - this.cleTri(b));
        seances.forEach(s => {
            const groupe = {};
            const salles = [...new Set([...this.sallesConfig.map(x => x.nom), ...this.salles, ...this.affectations.map(a => a.salle)])];
            salles.forEach(salle => {
                const n = this.affectations.filter(a => a.matiere === s.matiere && a.salle === salle).length;
                if (n < this.besoinSalle(salle) && this.raisonsIndisponibilite(nom, s.matiere, salle).length === 0) {
                    groupe[`surv|${s.matiere}|${salle}`] = `${salle} (${n}/${this.besoinSalle(salle)})`;
                }
            });
            if (this.raisonsIndisponibilite(nom, s.matiere, null).length === 0) groupe[`res|${s.matiere}|`] = 'احتياطي';
            if (Object.keys(groupe).length) options[`${s.matiere} — ${s.date} ${s.debut}`] = groupe;
        });
        if (!Object.keys(options).length) {
            Swal.fire('تنبيه', `لا توجد حصة يمكن إضافة ${nom} إليها دون مخالفة القيود (عدم التوفر، الحد اليومي، الحصص المتتالية...).`, 'info');
            return;
        }
        const res = await Swal.fire({
            title: `إضافة حصة لـ ${e(nom)}`,
            input: 'select', inputOptions: options, inputPlaceholder: 'اختر الحصة والقاعة',
            showCancelButton: true, confirmButtonText: 'إضافة', cancelButtonText: 'إلغاء',
            inputValidator: v => !v && 'يرجى الاختيار'
        });
        if (!res.isConfirmed) return;
        const [type, matiere, salle] = res.value.split('|');
        const s = this.infoSeance(matiere);
        this.memoriser(`إضافة حصة لـ ${nom}`);
        if (type === 'surv') this.affectations.push({ matiere, date_heure: s.date_heure, salle, professeur: nom, periode: s.periode });
        else this.reserves.push({ matiere, date_heure: s.date_heure, periode: s.periode, professeur: nom });
        this.rafraichirResultats();
        this.saveToLocalStorage();
        this.toast(`تمت إضافة <b>${e(nom)}</b> إلى ${e(matiere)} (${type === 'surv' ? e(salle) : 'احتياطي'})`, { annulable: true });
    }

    // ========== BILAN FINAL : HEURES DE SURVEILLANCE ==========

    dureeSeance(nomMatiere) {
        const s = this.infoSeance(nomMatiere);
        const d = this.minutes(s.debut), f = this.minutes(s.fin);
        return d !== null && f !== null && f > d ? f - d : 0;
    }

    // { nom: { surv: minutes, res: minutes } }
    minutesParProf() {
        const m = {};
        this.professeurs.forEach(p => { m[p.nom] = { surv: 0, res: 0 }; });
        const duree = {};
        const d = nom => (duree[nom] ??= this.dureeSeance(nom));
        this.affectations.forEach(a => { if (m[a.professeur]) m[a.professeur].surv += d(a.matiere); });
        (this.reserves || []).forEach(r => { if (m[r.professeur]) m[r.professeur].res += d(r.matiere); });
        return m;
    }

    formatHeures(minutes) {
        if (!minutes) return '0';
        const h = Math.floor(minutes / 60), mn = minutes % 60;
        return mn ? `${h}س ${String(mn).padStart(2, '0')}د` : `${h}س`;
    }

    donneesBilan() {
        const charge = this.chargeProfs();
        const minutes = this.minutesParProf();
        const lignes = this.professeurs.filter(p => !p.exempte).map(p => ({
            nom: p.nom, matiere: p.matiere || '', numero: p.numero || '',
            surv: charge[p.nom].surv, res: charge[p.nom].res,
            minSurv: minutes[p.nom].surv, minRes: minutes[p.nom].res
        })).sort((a, b) => b.minSurv - a.minSurv || b.surv - a.surv || a.nom.localeCompare(b.nom, 'ar'));
        const v = lignes.map(l => l.minSurv);
        const total = v.reduce((t, x) => t + x, 0);
        return {
            lignes,
            exemptes: this.professeurs.filter(p => p.exempte),
            total, moyenne: v.length ? total / v.length : 0,
            max: v.length ? Math.max(...v) : 0, min: v.length ? Math.min(...v) : 0,
            totalRes: lignes.reduce((t, l) => t + l.minRes, 0),
            seances: new Set(this.affectations.map(a => a.matiere)).size
        };
    }

    afficherBilan() {
        const section = document.getElementById('bilanSection');
        if (!section) return;
        const annuel = this.sessions ? this.donneesBilanAnnuel() : null;
        const aSession = this.affectations.length > 0;
        const aAnnee = !!(annuel && annuel.sessions.length);
        if (!aSession && !aAnnee) { section.style.display = 'none'; return; }
        if (!aSession) this.porteeBilan = 'annee';
        const parAnnee = this.porteeBilan === 'annee' && aAnnee;
        document.querySelectorAll('#bilanPortee .seg-btn').forEach(btn => {
            btn.classList.toggle('active', (btn.dataset.portee === 'annee') === parAnnee);
            btn.disabled = btn.dataset.portee === 'session' && !aSession;
        });
        const b = parAnnee ? annuel : this.donneesBilan();
        if (!b.lignes.length) { section.style.display = 'none'; return; }
        section.style.display = '';
        const e = t => this.echapper(t);
        const note = document.getElementById('bilanNote');
        note.hidden = !parAnnee;
        if (parAnnee) {
            note.innerHTML = `مجموع ${b.sessions.length} دورة في السنة الدراسية <b>${e(b.annee || '—')}</b>: ${b.sessions.map(x => e(x.nom)).join('، ')}` +
                (b.sessions.length < 2 ? '<br><span class="muted">أنشئ دورات أخرى لنفس السنة (زر «الدورة» في الأعلى) لتظهر هنا مجموع السنة.</span>' : '');
        }
        document.getElementById('bilanChartTitre').textContent = parAnnee ? 'مجموع ساعات الحراسة لكل أستاذ خلال السنة' : 'ساعات الحراسة لكل أستاذ';
        const kpi = (titre, valeur, note = '') => `<div class="kpi"><span>${titre}</span><b>${valeur}</b>${note ? `<small>${note}</small>` : ''}</div>`;
        document.getElementById('bilanKpis').innerHTML =
            (parAnnee ? kpi('عدد الدورات', b.sessions.length, e(b.annee || '')) : '') +
            kpi('مجموع ساعات الحراسة', this.formatHeures(b.total), `${b.seances} حصة`) +
            kpi('المعدل لكل أستاذ', this.formatHeures(Math.round(b.moyenne)), `${b.lignes.length} أستاذ`) +
            kpi('الأكثر', this.formatHeures(b.max)) +
            kpi('الأقل', this.formatHeures(b.min)) +
            kpi('ساعات الاحتياط', this.formatHeures(b.totalRes));
        this._bilan = b;
        document.getElementById('bilanChart').innerHTML = this.svgBilan(b, { interactif: true });
    }

    // Graphe en barres horizontales : heures par prof (une seule série, triée), ligne de la moyenne.
    svgBilan(b, { interactif = false, largeur = 900 } = {}) {
        const e = t => this.echapper(t);
        const n = b.lignes.length;
        const pas = n > 45 ? 14 : (n > 30 ? 17 : 21);       // hauteur d'une ligne
        const barre = Math.max(6, pas - 6);
        const gauche = 54, droite = 190, haut = 26, bas = 8; // droite = noms (RTL)
        const lg = largeur - gauche - droite;
        const h = haut + n * pas + bas;
        const maxH = Math.max(1, Math.ceil(b.max / 60));
        const pasGrad = maxH <= 6 ? 1 : (maxH <= 14 ? 2 : (maxH <= 30 ? 5 : 10));
        const finEchelle = Math.ceil(maxH / pasGrad) * pasGrad * 60;
        // RTL : les barres partent de la droite (près des noms) vers la gauche
        const x = m => gauche + lg - (m / finEchelle) * lg;
        let grille = '';
        for (let v = 0; v <= finEchelle; v += pasGrad * 60) {
            grille += `<line x1="${x(v)}" x2="${x(v)}" y1="${haut - 4}" y2="${h - bas}" class="g-grid"/>` +
                `<text x="${x(v)}" y="${haut - 10}" class="g-axe" text-anchor="middle">${v / 60}س</text>`;
        }
        const barres = b.lignes.map((l, i) => {
            const y = haut + i * pas + (pas - barre) / 2;
            const w = Math.max(l.minSurv ? 3 : 0, x(0) - x(l.minSurv));
            const r = Math.min(4, barre / 2);
            // coin arrondi seulement à l'extrémité de la donnée (à gauche), base droite collée à l'axe
            const chemin = w > 0 ? `M${x(0)},${y} H${x(0) - w + r} Q${x(0) - w},${y} ${x(0) - w},${y + r} V${y + barre - r} Q${x(0) - w},${y + barre} ${x(0) - w + r},${y + barre} H${x(0)} Z` : '';
            return `<g class="g-ligne" data-i="${i}">
                <rect x="0" y="${haut + i * pas}" width="${largeur}" height="${pas}" class="g-hit"/>
                <text x="${largeur - 6}" y="${y + barre / 2}" class="g-nom" text-anchor="end" dominant-baseline="central">${e(l.nom)}</text>
                ${chemin ? `<path d="${chemin}" class="g-barre"/>` : ''}
            </g>`;
        }).join('');
        const xm = x(b.moyenne);
        const moyenne = `<line x1="${xm}" x2="${xm}" y1="${haut - 4}" y2="${h - bas}" class="g-moy"/>
            <text x="${xm - 4}" y="${h - bas - 4}" class="g-moy-txt" text-anchor="end">المعدل ${this.formatHeures(Math.round(b.moyenne))}</text>`;
        return `<svg viewBox="0 0 ${largeur} ${h}" width="100%" direction="ltr" style="direction:ltr" xmlns="http://www.w3.org/2000/svg" class="graphe-bilan${interactif ? ' interactif' : ''}" role="img" aria-label="ساعات الحراسة لكل أستاذ">
            <style>
                .g-grid { stroke: #e4e7ec; stroke-width: 1; }
                .g-axe { font-size: 11px; fill: #667085; font-family: inherit; }
                .g-nom { font-size: ${pas < 17 ? 10 : 12}px; fill: #344054; font-family: inherit; direction: ltr; unicode-bidi: plaintext; }
                .g-barre { fill: #14325c; }
                .g-hit { fill: transparent; }
                .g-moy { stroke: #c9a227; stroke-width: 2; stroke-dasharray: 5 4; }
                .g-moy-txt { font-size: 11px; fill: #8a6d12; font-weight: 700; font-family: inherit; }
                .interactif .g-ligne { cursor: default; }
                .interactif .g-ligne.actif .g-hit { fill: #f2f5fa; }
                .interactif .g-ligne.actif .g-barre { fill: #1f5fbf; }
                .interactif.survol .g-ligne:not(.actif) .g-barre { opacity: .55; }
            </style>
            ${grille}${barres}${moyenne}
        </svg>`;
    }

    survolBilan(evt) {
        const svg = document.querySelector('#bilanChart svg');
        const tip = document.getElementById('bilanTooltip');
        if (!svg || !this._bilan) return;
        svg.querySelectorAll('.g-ligne.actif').forEach(g => g.classList.remove('actif'));
        const g = evt && evt.target.closest('.g-ligne');
        svg.classList.toggle('survol', !!g);
        if (!g) { tip.hidden = true; return; }
        g.classList.add('actif');
        const l = this._bilan.lignes[parseInt(g.dataset.i, 10)];
        const ecart = l.minSurv - this._bilan.moyenne;
        tip.innerHTML = `<b>${this.echapper(l.nom)}</b><span>${this.echapper(l.matiere)}</span>
            <div><span>ساعات الحراسة</span><b>${this.formatHeures(l.minSurv)}</b></div>
            <div><span>عدد الحصص</span><b>${l.surv}</b></div>
            ${l.res ? `<div><span>الاحتياط</span><b>${l.res} (${this.formatHeures(l.minRes)})</b></div>` : ''}
            <div><span>مقارنة بالمعدل</span><b>${ecart >= 0 ? '+' : '−'}${this.formatHeures(Math.round(Math.abs(ecart)))}</b></div>
            ${l.parSession ? `<hr>${this._bilan.sessions.map((x, i) => `<div><span>${this.echapper(x.nom)}</span><b>${this.formatHeures(l.parSession[i].min)}</b></div>`).join('')}` : ''}`;
        const zone = document.querySelector('.bilan-chart-wrap').getBoundingClientRect();
        tip.hidden = false;
        let left = evt.clientX - zone.left + 14;
        if (left + tip.offsetWidth > zone.width) left = evt.clientX - zone.left - tip.offsetWidth - 14;
        tip.style.left = left + 'px';
        tip.style.top = (evt.clientY - zone.top + 12) + 'px';
    }

    async genererBilanPdf() {
        const annuel = this.porteeBilan === 'annee' || !this.affectations.length;
        const b = annuel ? this.donneesBilanAnnuel() : this.donneesBilan();
        if (!b.lignes.length) return;
        this.sauverEtablissement();
        const nom = annuel ? `الحصيلة_السنوية_${b.annee || ''}.pdf`.replace(/[\\/:*?"<>|]+/g, '-') : 'حصيلة_الحراسة.pdf';
        const ok = await this.imprimerDocument(this.documentBilan(b), nom, document.getElementById('bilanPdfBtn'));
        if (ok) this.toast(annuel ? 'تم حفظ الحصيلة السنوية PDF' : 'تم حفظ حصيلة الحراسة PDF');
    }

    // Tableau annuel : une colonne d'heures par session (jusqu'à 5), puis les totaux
    tableBilanAnnuel(b, lignes) {
        const e = t => this.echapper(t);
        const detail = b.sessions.length <= 5;
        const h = m => m ? this.formatHeures(m) : '—';
        return `<table class="annuel">
        <thead><tr><th class="c" style="width:6%">ر.ت</th><th>الاسم الكامل</th><th>المادة</th>
            ${detail ? b.sessions.map(x => `<th class="c session-col">${e(x.nom)}</th>`).join('') : ''}
            <th class="c">مجموع الساعات</th><th class="c">الحصص</th><th class="c">ساعات الاحتياط</th></tr></thead>
        <tbody>${lignes.map((l, i) => `<tr><td class="c">${i + 1}</td><td>${e(l.nom)}</td><td>${e(l.matiere)}</td>
            ${detail ? l.parSession.map(v => `<td class="c">${h(v.min)}</td>`).join('') : ''}
            <td class="c"><b>${h(l.minSurv)}</b></td><td class="c">${l.surv}</td><td class="c">${h(l.minRes)}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td colspan="3">المجموع (${lignes.length} أستاذ)</td>
            ${detail ? b.sessions.map((x, k) => `<td class="c">${h(lignes.reduce((t, l) => t + l.parSession[k].min, 0))}</td>`).join('') : ''}
            <td class="c">${h(b.total)}</td><td class="c">${lignes.reduce((t, l) => t + l.surv, 0)}</td><td class="c">${h(b.totalRes)}</td></tr></tfoot>
    </table>`;
    }

    documentBilan(b) {
        const e = t => this.echapper(t);
        const etab = this.lireEtablissement();
        const base = location.href.replace(/[^/]*$/, '');
        const lignes = b.lignes.slice().sort((x, y) => x.nom.localeCompare(y.nom, 'ar'));
        return `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<base href="${e(base)}">
<title>حصيلة الحراسة</title>
<link rel="stylesheet" href="vendor/cairo/cairo.css">
<style>
    @page { size: A4; margin: 0; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: 'Cairo', 'Segoe UI', Tahoma, sans-serif; color: #1d2939; font-size: 10pt; line-height: 1.5;
           -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .page { width: 210mm; padding: 11mm 14mm 10mm; position: relative; page-break-after: always; break-after: page;
            box-decoration-break: clone; -webkit-box-decoration-break: clone; }
    .page:last-child { page-break-after: auto; break-after: auto; }
    .page::before { content: ""; position: absolute; top: 0; right: 0; left: 0; height: 3.5mm; background: #14325c; border-bottom: 1mm solid #c9a227; }
    .entete { display: flex; justify-content: space-between; align-items: center; margin-top: 1mm; padding-bottom: 2.5mm; border-bottom: 1.5px solid #14325c; }
    .inst { font-size: 8.5pt; line-height: 1.45; color: #344054; }
    .inst .royaume { font-weight: 700; font-size: 9.5pt; color: #14325c; }
    .inst .ecole { font-weight: 700; color: #14325c; }
    .entete .logo img { max-height: 16mm; max-width: 32mm; object-fit: contain; }
    .meta { font-size: 9pt; text-align: left; }
    .meta span { color: #667085; }
    h1 { text-align: center; font-size: 17pt; color: #14325c; margin: 4mm 0 1mm; }
    .sous-titre { text-align: center; color: #667085; font-size: 10pt; margin-bottom: 4mm; }
    .kpis { display: grid; grid-template-columns: repeat(5, 1fr); gap: 2.5mm; margin-bottom: 4mm; }
    .kpi { border: 1px solid #d0d5dd; border-radius: 6px; padding: 2mm; text-align: center; }
    .kpi span { display: block; font-size: 8.5pt; color: #667085; }
    .kpi b { font-size: 13pt; color: #14325c; }
    .graphe { border: 1px solid #e4e7ec; border-radius: 6px; padding: 2mm 2mm 1mm; break-inside: avoid; }
    .graphe-titre { font-weight: 700; color: #14325c; font-size: 10pt; margin-bottom: 1mm; }
    .graphe-titre span { font-weight: 400; color: #667085; font-size: 8.5pt; margin-inline-start: 3mm; }
    h2 { font-size: 12pt; color: #14325c; margin: 0 0 2mm; }
    table { width: 100%; border-collapse: collapse; }
    thead { display: table-header-group; }
    th { background: #14325c; color: #fff; font-weight: 600; padding: 1.4mm 2mm; border: 1px solid #14325c; font-size: 9pt; text-align: right; white-space: nowrap; }
    td { border: 1px solid #d5dbe4; padding: 0.5mm 2mm; font-size: 8.7pt; line-height: 1.3; }
    tr { break-inside: avoid; }
    tbody tr:nth-child(even) td { background: #f7f9fc; }
    .c { text-align: center; }
    tfoot { display: table-row-group; }
    table.annuel th.session-col { white-space: normal; font-size: 8pt; line-height: 1.25; }
    table.annuel td { white-space: nowrap; font-size: 8.3pt; }
    tfoot td { font-weight: 700; background: #eef3fb; color: #14325c; }
    .exemptes { margin-top: 3mm; font-size: 9pt; color: #475467; }
    .pied { display: flex; justify-content: space-between; align-items: flex-start; margin-top: 4mm; break-inside: avoid; }
    .fait { font-size: 10pt; }
    .signature { text-align: center; min-width: 62mm; }
    .signature .qualite { font-weight: 700; color: #14325c; }
    .signature .nom-dir { font-weight: 600; line-height: 1.3; margin-top: 0.5mm; }
    .signature .zone { margin-top: 1mm; height: 19mm; border: 1px solid #d0d5dd; border-radius: 6px; color: #98a2b3; font-size: 8.5pt; padding-top: 12.5mm; }
</style>
</head>
<body>
<section class="page">
    ${this.enteteDocument(etab)}
    <h1>${b.annuel ? 'الحصيلة السنوية للحراسة' : 'حصيلة الحراسة'}</h1>
    <div class="sous-titre">${b.annuel ? `السنة الدراسية ${e(b.annee || etab.academicYear || '')} • ${b.sessions.map(x => e(x.nom)).join('، ')}`
        : `${e(this.type_examen || 'الامتحان')} • السنة الدراسية ${e(etab.academicYear || '')}`}</div>
    <div class="kpis">
        <div class="kpi"><span>مجموع الساعات</span><b>${this.formatHeures(b.total)}</b></div>
        <div class="kpi"><span>${b.annuel ? 'عدد الدورات' : 'عدد الحصص'}</span><b>${b.annuel ? b.sessions.length : b.seances}</b></div>
        <div class="kpi"><span>المعدل لكل أستاذ</span><b>${this.formatHeures(Math.round(b.moyenne))}</b></div>
        <div class="kpi"><span>الأكثر</span><b>${this.formatHeures(b.max)}</b></div>
        <div class="kpi"><span>الأقل</span><b>${this.formatHeures(b.min)}</b></div>
    </div>
    <div class="graphe">
        <div class="graphe-titre">${b.annuel ? 'مجموع ساعات الحراسة لكل أستاذ خلال السنة' : 'ساعات الحراسة لكل أستاذ'} <span>مرتبة من الأكثر إلى الأقل • الخط المتقطع = المعدل</span></div>
        ${this.svgBilan(b, { largeur: 760 })}
    </div>
</section>
<section class="page">
    <h2>التفصيل حسب الأستاذ</h2>
    ${b.annuel ? this.tableBilanAnnuel(b, lignes) : `<table>
        <thead><tr><th class="c" style="width:7%">ر.ت</th><th>الاسم الكامل</th><th>المادة</th><th class="c">رقم التأجير</th>
            <th class="c">الحصص</th><th class="c">ساعات الحراسة</th><th class="c">الاحتياط</th><th class="c">ساعات الاحتياط</th></tr></thead>
        <tbody>${lignes.map((l, i) => `<tr><td class="c">${i + 1}</td><td>${e(l.nom)}</td><td>${e(l.matiere)}</td><td class="c">${e(l.numero) || '—'}</td>
            <td class="c">${l.surv}</td><td class="c"><b>${this.formatHeures(l.minSurv)}</b></td><td class="c">${l.res || '—'}</td><td class="c">${l.minRes ? this.formatHeures(l.minRes) : '—'}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td colspan="4">المجموع (${lignes.length} أستاذ)</td><td class="c">${lignes.reduce((t, l) => t + l.surv, 0)}</td>
            <td class="c">${this.formatHeures(b.total)}</td><td class="c">${lignes.reduce((t, l) => t + l.res, 0)}</td><td class="c">${this.formatHeures(b.totalRes)}</td></tr></tfoot>
    </table>`}
    ${b.exemptes.length ? `<p class="exemptes"><b>المعفون من الحراسة:</b> ${b.exemptes.map(p => e(p.nom) + (p.motifExemption ? ` (${e(p.motifExemption)})` : '')).join('، ')}</p>` : ''}
    <div class="pied">
        <div class="fait">${etab.ville ? `حرر بـ ${e(etab.ville)} في: ` : 'في: '}<bdi dir="ltr">${e(this.dateVersTexte(new Date()))}</bdi></div>
        <div class="signature">
            <div class="qualite">${e(etab.directeur || 'المسؤول')}</div>
            ${etab.directeurNom ? `<div class="nom-dir">${e(etab.directeurNom)}</div>` : ''}
            <div class="zone">التوقيع والخاتم</div>
        </div>
    </div>
</section>
</body>
</html>`;
    }

    // ========== ÉQUITÉ ==========

    afficherEquite() {
        const section = document.getElementById('equitySection');
        if (!section) return;
        if (this.affectations.length === 0) { section.style.display = 'none'; return; }
        section.style.display = '';

        const e = t => this.echapper(t);
        const charge = this.chargeProfs();
        const liste = this.professeurs.filter(p => !p.exempte).map(p => ({ prof: p, ...charge[p.nom] }))
            .sort((a, b) => b.surv - a.surv || b.res - a.res || a.prof.nom.localeCompare(b.prof.nom, 'ar'));
        if (liste.length === 0) { section.style.display = 'none'; return; }
        const valeurs = liste.map(x => x.surv);
        const max = Math.max(...valeurs), min = Math.min(...valeurs);
        const moy = valeurs.reduce((s, v) => s + v, 0) / (valeurs.length || 1);
        const ecart = max - min;

        document.getElementById('equitySummary').innerHTML = `
            <div class="eq-item"><span>المعدل</span><b>${moy.toFixed(1)}</b></div>
            <div class="eq-item"><span>الأقل</span><b>${min}</b></div>
            <div class="eq-item"><span>الأكثر</span><b>${max}</b></div>
            <div class="eq-verdict ${ecart <= 1 ? 'ok' : 'warn'}">
                ${ecart <= 1 ? 'التوزيع متوازن' : `فرق ${ecart} حراسات بين الأساتذة — يمكنك الضغط على «موازنة التوزيع»`}
            </div>`;

        document.getElementById('equityTableBody').innerHTML = liste.map(x => {
            const niveau = x.surv > Math.ceil(moy) ? 'haut' : (x.surv < Math.floor(moy) ? 'bas' : 'ok');
            const largeur = max ? Math.round((x.surv / max) * 100) : 0;
            return `<tr>
                <td>${e(x.prof.nom)}</td>
                <td>${e(x.prof.matiere || '')}</td>
                <td class="c"><b>${x.surv}</b></td>
                <td class="c">${x.res || '—'}</td>
                <td><div class="bar"><div class="bar-fill ${niveau}" style="width:${largeur}%"></div></div></td>
            </tr>`;
        }).join('');
    }

    // Déplace des surveillances des profs les plus chargés vers les moins chargés,
    // en respectant les indisponibilités et les contraintes cochées.
    reequilibrer() {
        if (this.affectations.length === 0) return;
        this.memoriser('موازنة التوزيع');
        let deplacements = 0;
        const bloques = new Set();
        for (let tour = 0; tour < 2000; tour++) {
            const charge = this.chargeProfs();
            const tries = this.professeurs.map(p => p.nom).sort((a, b) => charge[b].surv - charge[a].surv);
            const plein = tries.find(n => !bloques.has(n));
            if (!plein) break;
            const legers = tries.filter(n => charge[n].surv < charge[plein].surv - 1).reverse();
            if (legers.length === 0) break; // déjà équilibré (écart ≤ 1)

            let fait = false;
            for (const leger of legers) {
                const a = this.affectations.find(x => x.professeur === plein &&
                    this.raisonsIndisponibilite(leger, x.matiere, x.salle, {}, [x]).length === 0);
                if (a) { a.professeur = leger; deplacements++; fait = true; break; }
            }
            if (!fait) bloques.add(plein);
        }
        this.rafraichirResultats();
        this.saveToLocalStorage();
        const valeurs = Object.values(this.chargeProfs()).map(c => c.surv);
        const ecart = Math.max(...valeurs) - Math.min(...valeurs);
        if (!deplacements) this.historique.pop(), this.majBoutonAnnuler();
        this.toast((deplacements ? `تم نقل ${deplacements} حراسة • ` : 'لا يوجد تغيير • ') +
            (ecart <= 1 ? 'التوزيع الآن متوازن' : `أقصى فرق متبقٍ: ${ecart} (بسبب عدم التوفر أو القيود)`),
            { annulable: deplacements > 0, type: deplacements ? 'success' : 'info' });
    }

    // ========== MODIFICATION MANUELLE ==========

    ouvrirEditionAffectation(cellule) {
        const type = cellule.dataset.type;
        const cible = { type };
        if (type === 'surv' || type === 'reserve') {
            cible.index = parseInt(cellule.dataset.index, 10);
            const entree = type === 'surv' ? this.affectations[cible.index] : this.reserves[cible.index];
            if (!entree) return;
            cible.matiere = entree.matiere;
            cible.salle = type === 'surv' ? entree.salle : null;
            cible.actuel = entree.professeur;
        } else {
            cible.matiere = cellule.dataset.matiere;
            cible.salle = type === 'vide' ? cellule.dataset.salle : null;
            cible.actuel = null;
        }
        this._edition = cible;

        const s = this.infoSeance(cible.matiere);
        const e = t => this.echapper(t);
        document.getElementById('editAssignmentTitle').textContent =
            cible.actuel ? 'تعويض / مبادلة أستاذ' : (cible.salle ? 'إضافة حارس' : 'إضافة احتياطي');
        document.getElementById('editAssignmentInfo').innerHTML = `
            <div><span>المادة:</span> <b>${e(cible.matiere)}</b></div>
            <div><span>التاريخ:</span> <b>${e(s.date)}</b> <span class="ltr">${e(s.debut)}${s.fin ? ' - ' + e(s.fin) : ''}</span></div>
            <div><span>${cible.salle ? 'القاعة' : 'الدور'}:</span> <b>${cible.salle ? e(cible.salle) : 'احتياطي'}</b></div>
            ${cible.actuel ? `<div><span>الأستاذ الحالي:</span> <b>${e(cible.actuel)}</b></div>` : ''}`;
        document.getElementById('removeAssignmentBtn').style.display = cible.actuel ? '' : 'none';
        document.getElementById('editShowAll').checked = false;
        this.remplirCandidats();
        this.showModal('editAssignmentModal');
    }

    remplirCandidats() {
        const c = this._edition;
        if (!c) return;
        const e = t => this.echapper(t);
        const toutAfficher = document.getElementById('editShowAll').checked;
        const charge = this.chargeProfs();
        const entreeActuelle = c.type === 'surv' ? this.affectations[c.index]
            : (c.type === 'reserve' ? this.reserves[c.index] : null);
        const ignorer = entreeActuelle ? [entreeActuelle] : [];
        const groupes = { reserve: [], libre: [], echange: [], bloque: [] };

        this.professeurs.forEach(p => {
            if (p.nom === c.actuel) return;
            const ch = charge[p.nom] || { surv: 0, res: 0 };
            const detail = `${ch.surv} حراسة${ch.res ? ` + ${ch.res} احتياط` : ''}`;
            const resIdx = this.reserves.findIndex(r => r.matiere === c.matiere && r.professeur === p.nom);
            const survIdx = this.affectations.findIndex(a => a.matiere === c.matiere && a.professeur === p.nom);

            if (c.salle && resIdx >= 0) {
                groupes.reserve.push({ v: `reserve:${resIdx}`, t: `${p.nom} — احتياطي هذه الحصة (${detail})`, k: ch.surv });
            } else if (c.type === 'surv' && survIdx >= 0) {
                groupes.echange.push({ v: `echange:${survIdx}`, t: `${p.nom} — مبادلة مع ${this.affectations[survIdx].salle}`, k: ch.surv });
            } else {
                const raisons = this.raisonsIndisponibilite(p.nom, c.matiere, c.salle, {}, ignorer);
                if (raisons.length === 0) groupes.libre.push({ v: `prof:${p.nom}`, t: `${p.nom} (${detail})`, k: ch.surv + ch.res / 2 });
                else if (toutAfficher) groupes.bloque.push({ v: '', t: `${p.nom} — ${raisons.join('، ')}`, k: 0, off: true });
            }
        });

        const titres = { reserve: 'الاحتياط', libre: 'أساتذة متاحون', echange: 'مبادلة', bloque: 'غير متاحين' };
        const select = document.getElementById('editAssignmentSelect');
        select.innerHTML = Object.entries(groupes).filter(([, l]) => l.length).map(([g, l]) =>
            `<optgroup label="${titres[g]}">${l.sort((a, b) => a.k - b.k).map(o =>
                `<option value="${e(o.v)}"${o.off ? ' disabled' : ''}>${e(o.t)}</option>`).join('')}</optgroup>`).join('');
        const premier = select.querySelector('option:not([disabled])');
        if (premier) premier.selected = true;
    }

    appliquerEdition() {
        const c = this._edition;
        const choix = document.getElementById('editAssignmentSelect').value;
        if (!c || !choix) {
            Swal.fire('تنبيه', 'يرجى اختيار أستاذ', 'warning');
            return;
        }
        const [genre, valeur] = [choix.slice(0, choix.indexOf(':')), choix.slice(choix.indexOf(':') + 1)];
        const s = this.infoSeance(c.matiere);
        let nouveau;
        this.memoriser(c.actuel ? `تعويض ${c.actuel}` : `إضافة حارس (${c.matiere})`);

        if (genre === 'echange') {
            // Les deux profs échangent leurs salles
            const autre = this.affectations[parseInt(valeur, 10)];
            const moi = this.affectations[c.index];
            [moi.professeur, autre.professeur] = [autre.professeur, moi.professeur];
            nouveau = moi.professeur;
        } else {
            if (genre === 'reserve') {
                const idx = parseInt(valeur, 10);
                nouveau = this.reserves[idx].professeur;
                this.reserves.splice(idx, 1); // le réserviste devient surveillant
                if (c.type === 'reserve' && idx < c.index) c.index--;
            } else {
                nouveau = valeur;
            }
            if (c.type === 'surv') this.affectations[c.index].professeur = nouveau;
            else if (c.type === 'reserve') this.reserves[c.index].professeur = nouveau;
            else if (c.type === 'vide') this.affectations.push({ matiere: c.matiere, date_heure: s.date_heure, salle: c.salle, professeur: nouveau, periode: s.periode });
            else this.reserves.push({ matiere: c.matiere, date_heure: s.date_heure, periode: s.periode, professeur: nouveau });
        }

        this.closeModal('editAssignmentModal');
        this.rafraichirResultats();
        this.saveToLocalStorage();
        const msg = c.actuel ? `تم تعويض ${c.actuel} بـ ${nouveau}` : `تمت إضافة ${nouveau}`;
        this.toast(this.echapper(msg), { annulable: true });
    }

    supprimerEdition() {
        const c = this._edition;
        if (!c || !c.actuel) return;
        this.memoriser(`إزالة ${c.actuel}`);
        if (c.type === 'surv') this.affectations.splice(c.index, 1);
        else this.reserves.splice(c.index, 1);
        this.closeModal('editAssignmentModal');
        this.rafraichirResultats();
        this.saveToLocalStorage();
        this.toast(`تمت إزالة <b>${this.echapper(c.actuel)}</b> من ${c.type === 'surv' ? this.echapper(c.salle) : 'الاحتياط'} (${this.echapper(c.matiere)})`, { annulable: true });
    }

    afficherStatsAffectations() {
        const container = document.getElementById('assignmentsStats');
        container.innerHTML = '';
        if (this.affectations.length === 0) return;
        
        const totalAffectations = this.affectations.length;
        const matieresUniques = new Set(this.affectations.map(a => a.matiere)).size;
        const profsAffectes = new Set(this.affectations.map(a => a.professeur)).size;
        const sallesUtilisees = new Set(this.affectations.map(a => a.salle)).size;
        const totalProfs = this.professeurs.length;
        const profsNonAffectes = totalProfs - profsAffectes;
        
        const stats = [
            { icon: 'fas fa-list', title: 'إجمالي التوزيعات', value: totalAffectations },
            { icon: 'fas fa-book', title: 'المواد', value: matieresUniques },
            { icon: 'fas fa-users', title: 'الأساتذة الموزعين', value: profsAffectes },
            { icon: 'fas fa-user-times', title: 'الأساتذة غير الموزعين', value: profsNonAffectes },
            { icon: 'fas fa-school', title: 'القاعات المستخدمة', value: sallesUtilisees },
            { icon: 'fas fa-user-shield', title: 'الاحتياط', value: (this.reserves || []).length }
        ];
        
        stats.forEach(stat => {
            const card = document.createElement('div');
            card.className = 'stat-card';
            card.innerHTML = `
                <h3>${stat.title}</h3>
                <p>${stat.value}</p>
            `;
            container.appendChild(card);
        });
    }

    afficherProfsNonAffectes() {
        if (this.affectations.length === 0) return;
        
        let nonAffectesSection = document.getElementById('nonAffectesSection');
        if (!nonAffectesSection) {
            nonAffectesSection = document.createElement('div');
            nonAffectesSection.id = 'nonAffectesSection';
            nonAffectesSection.className = 'card';
            nonAffectesSection.innerHTML = `
                <div class="card-header">
                    <h2><i class="fas fa-user-times"></i> الأساتذة غير الموزعين حسب المادة</h2>
                </div>
                <div class="table-container" id="nonAffectesContainer"></div>
            `;
            const assignmentsTable = document.querySelector('#affectations .table-container');
            assignmentsTable.parentNode.insertBefore(nonAffectesSection, assignmentsTable.nextSibling);
        }
        
        const container = document.getElementById('nonAffectesContainer');
        container.innerHTML = '';
        
        const profsAffectes = new Set(this.affectations.map(a => a.professeur));
        const matieresNonAffectes = {};
        const profsSansMatiere = [];
        
        this.professeurs.forEach(prof => {
            if (!profsAffectes.has(prof.nom)) {
                const matiere = prof.matiere ? prof.matiere.trim() : 'غير محدد';
                if (matiere && matiere !== 'غير محدد') {
                    if (!matieresNonAffectes[matiere]) matieresNonAffectes[matiere] = [];
                    matieresNonAffectes[matiere].push(prof);
                } else {
                    profsSansMatiere.push(prof);
                }
            }
        });
        
        const table = document.createElement('table');
        table.className = 'data-table';
        table.innerHTML = `
            <thead>
                <tr>
                    <th>المادة</th>
                    <th>الاسم الكامل</th>
                    <th>رقم التأجير</th>
                    <th>فترات عدم التوفر</th>
                    <th>الحالة</th>
                </tr>
            </thead>
            <tbody id="nonAffectesTableBody"></tbody>
        `;
        container.appendChild(table);
        const tbody = document.getElementById('nonAffectesTableBody');
        
        Object.entries(matieresNonAffectes).forEach(([matiere, profs]) => {
            const matiereRow = document.createElement('tr');
            matiereRow.className = 'matiere-header-row';
            matiereRow.innerHTML = `<td colspan="5" class="group-title">${matiere} (${profs.length} أستاذ)</td>`;
            tbody.appendChild(matiereRow);
            
            profs.forEach(prof => {
                const indispoText = prof.indisponibilites && prof.indisponibilites.length > 0 
                    ? prof.indisponibilites.map(([jour, periode]) => `${jour}-${periode === 'matin' ? 'صباح' : 'مساء'}`).join(', ')
                    : 'لا يوجد';
                const tr = document.createElement('tr');
                tr.className = 'non-affecte-row';
                tr.innerHTML = `
                    <td></td>
                    <td>${prof.nom}</td>
                    <td>${prof.numero || ''}</td>
                    <td>${indispoText}</td>
                    <td><span class="status-badge status-unavailable">غير موزع</span></td>
                `;
                tbody.appendChild(tr);
            });
            
            const emptyRow = document.createElement('tr');
            emptyRow.innerHTML = '<td colspan="5" style="height: 10px;"></td>';
            tbody.appendChild(emptyRow);
        });
        
        if (profsSansMatiere.length > 0) {
            const sansMatiereRow = document.createElement('tr');
            sansMatiereRow.className = 'matiere-header-row';
            sansMatiereRow.innerHTML = `<td colspan="5" class="group-title group-title-danger">أساتذة بدون مادة محددة (${profsSansMatiere.length} أستاذ)</td>`;
            tbody.appendChild(sansMatiereRow);
            
            profsSansMatiere.forEach(prof => {
                const indispoText = prof.indisponibilites && prof.indisponibilites.length > 0 
                    ? prof.indisponibilites.map(([jour, periode]) => `${jour}-${periode === 'matin' ? 'صباح' : 'مساء'}`).join(', ')
                    : 'لا يوجد';
                const tr = document.createElement('tr');
                tr.className = 'non-affecte-row';
                tr.innerHTML = `
                    <td>غير محدد</td>
                    <td>${prof.nom}</td>
                    <td>${prof.numero || ''}</td>
                    <td>${indispoText}</td>
                    <td><span class="status-badge status-unavailable">غير موزع</span></td>
                `;
                tbody.appendChild(tr);
            });
        }
        
        const totalNonAffectes = this.professeurs.length - profsAffectes.size;
        const summaryRow = document.createElement('tr');
        summaryRow.className = 'summary-row';
        summaryRow.innerHTML = `<td colspan="5">إجمالي الأساتذة غير الموزعين: ${totalNonAffectes} من ${this.professeurs.length}</td>`;
        tbody.appendChild(summaryRow);
    }

    // ========== EXPORT EXCEL ==========


    /**
     * Returns professors NOT assigned to a specific subject (matiere).
     * A professor is considered "non-assigned for this subject" if:
     *  - They teach that subject (their prof.matiere matches), AND
     *  - They were never assigned to any room for that subject.
     * OR more broadly: any professor who does not appear in the assignments for that subject.
     * We use the broader definition: all profs whose name doesn't appear in affectations for this matiere.
     */
    /**
     * Retourne la liste des profs NON affectés à une matière donnée, avec raison.
     * Garantit : affectés (dédupliqués) + non-affectés = total profs.
     */
    obtenirProfsNonAffectesParMatiere(nomMatiere) {
        // Toujours calculé sur l'état actuel (les modifications manuelles comptent),
        // les surveillants et les réserves de cette séance sont exclus.
        const occupes = new Set([
            ...this.affectations.filter(a => a.matiere === nomMatiere).map(a => a.professeur),
            ...(this.reserves || []).filter(r => r.matiere === nomMatiere).map(r => r.professeur)
        ]);
        const rapport = (this.rapportNonAffectes && this.rapportNonAffectes[nomMatiere]) || {};
        return this.professeurs
            .filter(prof => !occupes.has(prof.nom))
            .map(prof => ({ ...prof, raison: rapport[prof.nom] ? rapport[prof.nom].raison : '' }));
    }

    // ========== EXPORT DU TABLEAU DES AFFECTATIONS (EXCEL / PDF) ==========

    showExcelConfigModal() {
        if (this.affectations.length === 0) {
            Swal.fire('تنبيه', 'يرجى توليد التوزيع أولاً', 'warning');
            return;
        }
        const e = t => this.echapper(t);
        const matieres = this.donneesExport('tous');
        document.getElementById('exportMatiere').innerHTML = matieres.map(m =>
            `<option value="${e(m.nom)}">${e(m.nom)} — ${e(m.jour)} ${e(m.date)}</option>`).join('');
        this.majExportUI();
        this.showModal('excelConfigModal');
    }

    majExportUI() {
        const scope = document.querySelector('input[name="exportScope"]:checked').value;
        document.getElementById('exportMatiereGroup').style.display = scope === 'matiere' ? '' : 'none';
        document.getElementById('exportBilanGroup').style.display = scope === 'tous' ? '' : 'none';
        document.querySelectorAll('#excelConfigModal .choice-card').forEach(c =>
            c.classList.toggle('selected', c.querySelector('input').checked));
        const n = new Set(this.affectations.map(a => a.matiere)).size;
        document.querySelector('#exportInfo span').textContent = scope === 'tous'
            ? `Excel: ورقة ملخص + ${n} ورقة (واحدة لكل مادة)${document.getElementById('exportBilan').checked ? ' + ورقة حصيلة الأساتذة' : ''}. PDF: صفحة الملخص ثم كل مادة في صفحة جديدة.`
            : 'ورقة Excel / صفحة PDF واحدة للمادة المختارة.';
    }

    optionsExport() {
        const scope = document.querySelector('input[name="exportScope"]:checked').value;
        return {
            scope,
            matiere: document.getElementById('exportMatiere').value,
            nonAffectes: document.getElementById('exportNonAffectes').checked,
            reserves: document.getElementById('exportReserves').checked,
            bilan: scope === 'tous' && document.getElementById('exportBilan').checked
        };
    }

    // Données de chaque séance, prêtes à exporter (triées par date et heure)
    donneesExport(scope, nomMatiere) {
        const numSalle = s => parseInt(String(s).replace(/\D+/g, ''), 10) || 0;
        const noms = [...new Set(this.affectations.map(a => a.matiere))]
            .filter(nom => scope !== 'matiere' || nom === nomMatiere);
        const liste = noms.map(nom => {
            const info = this.infoSeance(nom);
            const parSalle = new Map();
            this.affectations.filter(a => a.matiere === nom).forEach(a => {
                if (!parSalle.has(a.salle)) parSalle.set(a.salle, []);
                parSalle.get(a.salle).push(a.professeur);
            });
            const salles = [...parSalle.entries()]
                .sort((a, b) => numSalle(a[0]) - numSalle(b[0]) || String(a[0]).localeCompare(String(b[0]), 'ar'))
                .map(([salle, profs]) => ({ salle, profs }));
            const reserves = (this.reserves || []).filter(r => r.matiere === nom).map(r => r.professeur);
            // Salles où il manque un surveillant : un prof non affecté y est bloqué par une règle, pas « en trop »
            const incompletes = [...new Set(this.affectations.map(a => a.salle))]
                .filter(x => (parSalle.get(x) || []).length < this.besoinSalle(x));
            const nonAffectes = this.obtenirProfsNonAffectesParMatiere(nom)
                .map(p => {
                    let raisons = this.raisonsIndisponibilite(p.nom, nom, null);
                    if (!raisons.length) {
                        raisons = incompletes.flatMap(x => {
                            const r = this.raisonsIndisponibilite(p.nom, nom, x);
                            return r.length ? [`${x}: ${r.join('، ')}`] : [];
                        });
                    }
                    return {
                        nom: p.nom, matiere: p.matiere || '', numero: p.numero || '',
                        raison: raisons.length ? raisons.join('، ') : 'متاح (لم يُحتج إليه)'
                    };
                })
                .sort((a, b) => a.nom.localeCompare(b.nom, 'ar'));
            const d = this.dateDepuisTexte(info.date);
            return {
                nom, date: info.date, jour: this.jourSemaine(info.date), debut: info.debut, fin: info.fin,
                salles, reserves, nonAffectes,
                nbSurveillants: salles.reduce((s, x) => s + x.profs.length, 0),
                profsParSalle: Math.max(1, ...salles.map(x => Math.max(x.profs.length, this.besoinSalle(x.salle)))),
                tri: (d ? d.getTime() : 0) + (info.debut ? parseInt(info.debut.replace(':', ''), 10) : 0)
            };
        });
        return liste.sort((a, b) => a.tri - b.tri);
    }

    // Bilan par professeur : nombre de surveillances, de réserves, et les matières
    bilanProfesseurs() {
        const charge = this.chargeProfs();
        return this.professeurs.map(p => {
            const seances = this.affectations.filter(a => a.professeur === p.nom).map(a => a.matiere);
            const res = (this.reserves || []).filter(r => r.professeur === p.nom).map(r => r.matiere);
            return {
                nom: p.nom, matiere: p.matiere || '', numero: p.numero || '',
                surv: charge[p.nom].surv, res: charge[p.nom].res,
                detail: p.exempte ? `معفى من الحراسة${p.motifExemption ? ' (' + p.motifExemption + ')' : ''}`
                    : [...seances, ...res.map(m => `${m} (احتياط)`)].join('، ')
            };
        }).sort((a, b) => b.surv - a.surv || a.nom.localeCompare(b.nom, 'ar'));
    }

    nomFichierExport(opts, ext) {
        const base = opts.scope === 'matiere'
            ? `توزيع_الحراسة_${opts.matiere}`
            : `توزيع_الحراسة_${new Date().toISOString().slice(0, 10)}`;
        return base.replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, '_') + '.' + ext;
    }

    // ---------- Excel (ExcelJS : couleurs, bordures, fusion, mise en page d'impression) ----------

    async genererExcel() {
        if (typeof ExcelJS === 'undefined') {
            Swal.fire('خطأ', 'مكتبة Excel غير متوفرة', 'error');
            return;
        }
        const opts = this.optionsExport();
        const matieres = this.donneesExport(opts.scope, opts.matiere);
        if (matieres.length === 0) return;
        this.sauverEtablissement();
        const btn = document.getElementById('generateExcelBtn');
        btn.disabled = true;
        try {
            const wb = await this.classeurAffectations(matieres, opts);
            const buffer = await wb.xlsx.writeBuffer();
            const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = this.nomFichierExport(opts, 'xlsx');
            document.body.appendChild(a);
            a.click();
            a.remove();
            setTimeout(() => URL.revokeObjectURL(url), 5000);
            this.closeModal('excelConfigModal');
            this.updateStatus('تم إنشاء ملف Excel');
        } catch (err) {
            Swal.fire('خطأ', `خطأ في تصدير الإكسل: ${err.message}`, 'error');
        } finally {
            btn.disabled = false;
        }
    }

    async classeurAffectations(matieres, opts) {
        const etab = this.lireEtablissement();
        const wb = new ExcelJS.Workbook();
        wb.creator = 'Affectations Prof';
        wb.created = new Date();
        const logoId = etab.logo ? wb.addImage({ base64: etab.logo, extension: 'png' }) : null;

        const C = {
            navy: 'FF14325C', gold: 'FFC9A227', blanc: 'FFFFFFFF', zebra: 'FFF5F8FC', bord: 'FFC9D1DC',
            salle: 'FFE8F0FB', resFond: 'FFFDF3E2', resTexte: 'FF8A5300', rougeFond: 'FFFBEAEB', rouge: 'FFA6262D',
            grisFonce: 'FF475467', gris: 'FF667085', texte: 'FF1D2939', bandeau: 'FFE8EDF5'
        };
        const police = (extra = {}) => ({ name: 'Arial', size: 11, color: { argb: C.texte }, ...extra });
        const fond = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
        const trait = { style: 'thin', color: { argb: C.bord } };
        const bordure = { top: trait, left: trait, bottom: trait, right: trait };

        const nomsFeuilles = new Set();
        const nomFeuille = brut => {
            let n = String(brut).replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 31) || 'ورقة';
            const base = n;
            let k = 2;
            while (nomsFeuilles.has(n)) n = `${base.slice(0, 28)} ${k++}`;
            nomsFeuilles.add(n);
            return n;
        };
        const nouvelleFeuille = (nom, largeurs, paysage = false) => {
            const ws = wb.addWorksheet(nomFeuille(nom), {
                views: [{ rightToLeft: true, showGridLines: false }],
                pageSetup: {
                    paperSize: 9, orientation: paysage ? 'landscape' : 'portrait',
                    fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true,
                    margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.6, header: 0.2, footer: 0.25 }
                },
                headerFooter: { oddFooter: '&C&8&P / &N' }
            });
            ws.columns = largeurs.map(w => ({ width: w }));
            return ws;
        };
        // Ligne fusionnée sur toutes les colonnes
        const ligneFusion = (ws, r, nbCols, valeur, style = {}, hauteur) => {
            ws.mergeCells(r, 1, r, nbCols);
            const c = ws.getCell(r, 1);
            c.value = valeur;
            c.font = police(style.font);
            c.alignment = { horizontal: style.align || 'center', vertical: 'middle', wrapText: true, readingOrder: 'rtl' };
            if (style.fill) c.fill = fond(style.fill);
            if (hauteur) ws.getRow(r).height = hauteur;
            return r + 1;
        };
        // En-tête officiel : établissement à droite, logo à gauche, puis titre
        const entete = (ws, nbCols, titre, sousTitre) => {
            const lignes = ['المملكة المغربية', etab.faculty, etab.facultyName, etab.universityName, etab.ecoleName].filter(Boolean);
            const colTexte = logoId !== null && nbCols > 2 ? nbCols - 1 : nbCols;
            let r = 1;
            lignes.forEach((t, i) => {
                ws.mergeCells(r, 1, r, colTexte);
                const c = ws.getCell(r, 1);
                const fort = i === 0 || i === lignes.length - 1;
                c.value = t;
                c.font = police({ size: i === 0 ? 12 : 10, bold: fort, color: { argb: fort ? C.navy : C.gris } });
                c.alignment = { horizontal: 'right', vertical: 'middle', readingOrder: 'rtl' };
                r++;
            });
            if (logoId !== null) {
                ws.addImage(logoId, { tl: { col: nbCols - 1 + 0.2, row: 0.2 }, ext: { width: 78, height: 68 }, editAs: 'oneCell' });
            }
            const infos = [etab.academicYear ? `السنة الدراسية: ${etab.academicYear}` : '', this.type_examen || ''].filter(Boolean).join('     •     ');
            if (infos) r = ligneFusion(ws, r, nbCols, infos, { align: 'right', font: { size: 10, color: { argb: C.gris } } });
            for (let c = 1; c <= nbCols; c++) ws.getCell(r, c).border = { bottom: { style: 'medium', color: { argb: C.gold } } };
            ws.getRow(r).height = 6;
            r += 2;
            r = ligneFusion(ws, r, nbCols, titre, { fill: C.navy, font: { size: 15, bold: true, color: { argb: C.blanc } } }, 30);
            if (sousTitre) {
                r = ligneFusion(ws, r, nbCols, sousTitre, { fill: C.bandeau, font: { size: 11, bold: true, color: { argb: C.navy } } }, 22);
            }
            return r + 1;
        };
        const ligneEntete = (ws, r, valeurs, couleur = C.navy) => {
            valeurs.forEach((v, i) => {
                const c = ws.getCell(r, i + 1);
                c.value = v;
                c.font = police({ bold: true, color: { argb: C.blanc } });
                c.fill = fond(couleur);
                c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true, readingOrder: 'rtl' };
                c.border = bordure;
            });
            ws.getRow(r).height = 24;
            return r + 1;
        };
        const ligneDonnees = (ws, r, valeurs, opt = {}) => {
            valeurs.forEach((v, i) => {
                const c = ws.getCell(r, i + 1);
                c.value = v;
                c.font = police({ bold: !!(opt.gras && opt.gras.includes(i)), color: { argb: opt.couleur || C.texte } });
                c.alignment = {
                    horizontal: opt.centrer && opt.centrer.includes(i) ? 'center' : 'right',
                    vertical: 'middle', wrapText: true, readingOrder: 'rtl'
                };
                c.border = bordure;
                const f = opt.fond ? opt.fond(i) : (opt.zebra ? C.zebra : null);
                if (f) c.fill = fond(f);
            });
            ws.getRow(r).height = opt.hauteur || 21;
            return r + 1;
        };

        // --- Feuille « الملخص » (toutes les matières) ---
        if (opts.scope === 'tous') {
            const cols = ['ر.ت', 'المادة', 'اليوم', 'التاريخ', 'التوقيت', 'القاعات', 'الحراس', 'الاحتياط', 'غير الموزعين'];
            const ws = nouvelleFeuille('الملخص', [6, 26, 12, 13, 15, 10, 10, 11, 14], true);
            let r = entete(ws, cols.length, 'ملخص توزيع الحراسة', `${matieres.length} مادة   •   ${this.professeurs.length} أستاذ   •   ${this.affectations.length} حراسة`);
            r = ligneEntete(ws, r, cols);
            matieres.forEach((m, i) => {
                r = ligneDonnees(ws, r, [i + 1, m.nom, m.jour, m.date, `${m.debut} - ${m.fin}`, m.salles.length,
                    m.nbSurveillants, opts.reserves ? m.reserves.length : '—', m.nonAffectes.length],
                { centrer: [0, 2, 3, 4, 5, 6, 7, 8], gras: [1], zebra: i % 2 === 1 });
            });
        }

        // --- Une feuille par matière ---
        matieres.forEach(m => {
            const nP = m.profsParSalle;
            const nbCols = Math.max(3 + nP, 5);
            const largeurProf = Math.max(24, Math.round(96 / (nbCols - 2)));
            const ws = nouvelleFeuille(m.nom, [7, 16, ...Array(nbCols - 2).fill(largeurProf)]);
            let r = entete(ws, nbCols, `جدول حراسة مادة: ${m.nom}`,
                `${m.jour} ${m.date}   •   التوقيت: ${m.debut} - ${m.fin}   •   ${m.salles.length} قاعة`);

            // Tableau des surveillants (+ colonne « ملاحظات » libre pour l'impression)
            const cols = ['ر.ت', 'القاعة', ...Array.from({ length: nP }, (_, i) => `الأستاذ ${i + 1}`)];
            while (cols.length < nbCols) cols.push('ملاحظات');
            r = ligneEntete(ws, r, cols);
            m.salles.forEach((s, i) => {
                const vals = [i + 1, s.salle, ...Array.from({ length: nP }, (_, k) => s.profs[k] || '—')];
                while (vals.length < nbCols) vals.push('');
                r = ligneDonnees(ws, r, vals, {
                    centrer: [0, 1], gras: [1],
                    fond: k => (k === 1 ? C.salle : (i % 2 === 1 ? C.zebra : null))
                });
            });
            if (opts.reserves && m.reserves.length) {
                // Écrire d'abord, fusionner ensuite (écrire dans une cellule fusionnée écrase la cellule principale)
                ligneDonnees(ws, r, ['', 'الاحتياط', m.reserves.join('   •   '), ...Array(nbCols - 3).fill('')],
                    { centrer: [1, 2], gras: [1, 2], couleur: C.resTexte, fond: () => C.resFond });
                ws.mergeCells(r, 3, r, nbCols);
                r++;
            }

            // Professeurs non affectés à cette matière
            if (opts.nonAffectes) {
                r += 1;
                r = ligneFusion(ws, r, nbCols, `الأساتذة غير الموزعين على هذه المادة (${m.nonAffectes.length})`,
                    { fill: C.rougeFond, font: { bold: true, size: 12, color: { argb: C.rouge } } }, 24);
                if (m.nonAffectes.length === 0) {
                    r = ligneFusion(ws, r, nbCols, 'جميع الأساتذة موزعون أو احتياطيون في هذه الحصة',
                        { font: { color: { argb: C.gris } } }, 22);
                } else {
                    // « السبب » occupe les colonnes restantes
                    if (nbCols > 5) ws.mergeCells(r, 5, r, nbCols);
                    r = ligneEntete(ws, r, ['ر.ت', 'رقم التأجير', 'الاسم الكامل', 'مادة التدريس', 'السبب'], C.grisFonce);
                    m.nonAffectes.forEach((p, i) => {
                        if (nbCols > 5) ws.mergeCells(r, 5, r, nbCols);
                        r = ligneDonnees(ws, r, [i + 1, p.numero, p.nom, p.matiere, p.raison],
                            { centrer: [0, 1], zebra: i % 2 === 1 });
                    });
                }
            }

            // Totaux
            r += 1;
            ligneFusion(ws, r, nbCols,
                `✔ الحراس: ${m.nbSurveillants}     ${opts.reserves ? `الاحتياط: ${m.reserves.length}     ` : ''}✖ غير الموزعين: ${m.nonAffectes.length}     Σ مجموع الأساتذة: ${this.professeurs.length}`,
                { fill: C.navy, font: { bold: true, color: { argb: C.blanc } } }, 24);
        });

        // --- Bilan par professeur ---
        if (opts.bilan) {
            const cols = ['ر.ت', 'رقم التأجير', 'الاسم الكامل', 'مادة التدريس', 'الحراسات', 'الاحتياط', 'المواد'];
            const ws = nouvelleFeuille('حصيلة الأساتذة', [7, 14, 28, 20, 11, 11, 55], true);
            let r = entete(ws, cols.length, 'حصيلة الحراسات لكل أستاذ', null);
            r = ligneEntete(ws, r, cols);
            this.bilanProfesseurs().forEach((p, i) => {
                r = ligneDonnees(ws, r, [i + 1, p.numero, p.nom, p.matiere, p.surv, opts.reserves ? p.res : '—', p.detail || '—'],
                    { centrer: [0, 1, 4, 5], gras: [4], zebra: i % 2 === 1 });
            });
        }
        return wb;
    }

    // ---------- PDF ----------

    async genererPdfAffectations() {
        const opts = this.optionsExport();
        const matieres = this.donneesExport(opts.scope, opts.matiere);
        if (matieres.length === 0) return;
        this.sauverEtablissement();
        const ok = await this.imprimerDocument(this.documentAffectations(matieres, opts),
            this.nomFichierExport(opts, 'pdf'), document.getElementById('generateExportPdfBtn'));
        if (ok) {
            this.closeModal('excelConfigModal');
            this.toast('تم حفظ ملف PDF');
        }
    }

    documentAffectations(matieres, opts) {
        const e = t => this.echapper(t);
        const etab = this.lireEtablissement();
        const base = location.href.replace(/[^/]*$/, '');
        const typeExamen = this.type_examen || 'الامتحان';
        const heure = m => `<span class="ltr">${e(m.debut)}${m.fin ? ' - ' + e(m.fin) : ''}</span>`;

        const grpResume = this.groupesParDate(matieres, m => this.normaliserDate(m.date));
        const pageResume = () => `
            <section class="page">
                ${this.enteteDocument(etab)}
                <div class="titre"><h1>ملخص توزيع الحراسة</h1><div class="pill">${e(typeExamen)}</div></div>
                <div class="chiffres">
                    <div><b>${matieres.length}</b><span>مادة</span></div>
                    <div><b>${this.professeurs.length}</b><span>أستاذ</span></div>
                    <div><b>${this.affectations.length}</b><span>حراسة</span></div>
                    ${opts.reserves ? `<div><b>${(this.reserves || []).length}</b><span>احتياط</span></div>` : ''}
                </div>
                <table class="tab resume">
                    <thead><tr><th class="c">ر.ت</th><th>التاريخ</th><th>المادة</th><th class="c">التوقيت</th>
                        <th class="c">القاعات</th><th class="c">الحراس</th>${opts.reserves ? '<th class="c">الاحتياط</th>' : ''}<th class="c">غير الموزعين</th></tr></thead>
                    <tbody>${matieres.map((m, i) => `<tr${grpResume[i].groupe % 2 ? ' class="alt"' : ''}>
                        <td class="c">${i + 1}</td>${grpResume[i].span ? `<td class="nw date-cell"${grpResume[i].span > 1 ? ` rowspan="${grpResume[i].span}"` : ''}>${e(m.jour)} <bdi dir="ltr">${e(m.date)}</bdi></td>` : ''}<td><b>${e(m.nom)}</b></td>
                        <td class="c nw">${heure(m)}</td><td class="c">${m.salles.length}</td><td class="c">${m.nbSurveillants}</td>
                        ${opts.reserves ? `<td class="c">${m.reserves.length}</td>` : ''}<td class="c">${m.nonAffectes.length}</td></tr>`).join('')}
                    </tbody>
                </table>
            </section>`;

        const pageMatiere = (m) => {
            const nP = m.profsParSalle;
            const lignes = m.salles.length + (opts.nonAffectes ? m.nonAffectes.length : 0);
            return `
            <section class="page${lignes > 20 ? ' compact' : ''}">
                ${this.enteteDocument(etab)}
                <div class="titre">
                    <h1>جدول حراسة مادة: ${e(m.nom)}</h1>
                    <div class="pill">${e(m.jour)} <bdi dir="ltr">${e(m.date)}</bdi> • ${heure(m)} • ${m.salles.length} قاعة</div>
                </div>
                <table class="tab">
                    <thead><tr><th class="c" style="width:8%">ر.ت</th><th class="c" style="width:14%">القاعة</th>
                        ${Array.from({ length: nP }, (_, i) => `<th>الأستاذ ${i + 1}</th>`).join('')}</tr></thead>
                    <tbody>
                        ${m.salles.map((s, i) => `<tr><td class="c">${i + 1}</td><td class="c salle">${e(s.salle)}</td>
                            ${Array.from({ length: nP }, (_, k) => `<td>${s.profs[k] ? e(s.profs[k]) : '<span class="vide">—</span>'}</td>`).join('')}</tr>`).join('')}
                        ${opts.reserves && m.reserves.length ? `<tr class="reserve"><td></td><td class="c">الاحتياط</td>
                            <td colspan="${nP}">${m.reserves.map(e).join('<span class="sep">•</span>')}</td></tr>` : ''}
                    </tbody>
                </table>
                ${opts.nonAffectes ? `
                <h2 class="sous">الأساتذة غير الموزعين على هذه المادة <span>(${m.nonAffectes.length})</span></h2>
                ${m.nonAffectes.length ? `
                <table class="tab na">
                    <thead><tr><th class="c" style="width:7%">ر.ت</th><th class="c" style="width:14%">رقم التأجير</th>
                        <th style="width:26%">الاسم الكامل</th><th style="width:19%">مادة التدريس</th><th>السبب</th></tr></thead>
                    <tbody>${m.nonAffectes.map((p, i) => `<tr><td class="c">${i + 1}</td><td class="c">${e(p.numero) || '—'}</td>
                        <td>${e(p.nom)}</td><td>${e(p.matiere)}</td><td class="raison">${e(p.raison)}</td></tr>`).join('')}</tbody>
                </table>` : '<p class="vide-msg">جميع الأساتذة موزعون أو احتياطيون في هذه الحصة.</p>'}` : ''}
                <div class="totaux">
                    <span>✔ الحراس: <b>${m.nbSurveillants}</b></span>
                    ${opts.reserves ? `<span>الاحتياط: <b>${m.reserves.length}</b></span>` : ''}
                    <span>✖ غير الموزعين: <b>${m.nonAffectes.length}</b></span>
                    <span>Σ مجموع الأساتذة: <b>${this.professeurs.length}</b></span>
                </div>
            </section>`;
        };

        const pageBilan = () => `
            <section class="page">
                ${this.enteteDocument(etab)}
                <div class="titre"><h1>حصيلة الحراسات لكل أستاذ</h1></div>
                <table class="tab">
                    <thead><tr><th class="c" style="width:6%">ر.ت</th><th style="width:24%">الاسم الكامل</th><th style="width:16%">مادة التدريس</th>
                        <th class="c" style="width:9%">الحراسات</th>${opts.reserves ? '<th class="c" style="width:9%">الاحتياط</th>' : ''}<th>المواد</th></tr></thead>
                    <tbody>${this.bilanProfesseurs().map((p, i) => `<tr><td class="c">${i + 1}</td><td>${e(p.nom)}</td><td>${e(p.matiere)}</td>
                        <td class="c"><b>${p.surv}</b></td>${opts.reserves ? `<td class="c">${p.res || '—'}</td>` : ''}<td class="petit">${e(p.detail) || '—'}</td></tr>`).join('')}</tbody>
                </table>
            </section>`;

        const pages = [
            ...(opts.scope === 'tous' ? [pageResume()] : []),
            ...matieres.map(pageMatiere),
            ...(opts.bilan ? [pageBilan()] : [])
        ];

        return `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<base href="${e(base)}">
<title>توزيع الحراسة</title>
<link rel="stylesheet" href="vendor/cairo/cairo.css">
<style>
    @page { size: A4; margin: 0; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: 'Cairo', 'Segoe UI', Tahoma, sans-serif; color: #1d2939; font-size: 10.5pt; line-height: 1.5;
           -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .page { width: 210mm; padding: 9mm 13mm 8mm; position: relative; page-break-after: always; break-after: page; }
    .page:last-child { page-break-after: auto; break-after: auto; }
    .page::before { content: ""; position: absolute; top: 0; right: 0; left: 0; height: 3.5mm; background: #14325c; border-bottom: 1mm solid #c9a227; }
    .entete { display: flex; justify-content: space-between; align-items: center; margin-top: 1mm; padding-bottom: 2.5mm; border-bottom: 1.5px solid #14325c; }
    .inst { font-size: 9pt; line-height: 1.5; color: #344054; }
    .inst .royaume { font-weight: 700; font-size: 10pt; color: #14325c; }
    .inst .ecole { font-weight: 700; color: #14325c; }
    .entete .logo img { max-height: 18mm; max-width: 34mm; object-fit: contain; }
    .meta { font-size: 9pt; text-align: left; }
    .meta span { color: #667085; }
    .titre { text-align: center; margin: 5mm 0 4mm; }
    .titre h1 { font-size: 17pt; color: #14325c; line-height: 1.3; }
    .pill { display: inline-block; margin-top: 1.5mm; padding: 0.5mm 6mm; border-radius: 999px; background: #14325c; color: #fff; font-weight: 600; font-size: 10.5pt; }
    .chiffres { display: flex; gap: 4mm; justify-content: center; margin-bottom: 5mm; }
    .chiffres div { border: 1px solid #d0d5dd; border-radius: 6px; padding: 2mm 6mm; text-align: center; min-width: 30mm; }
    .chiffres b { display: block; font-size: 16pt; color: #14325c; line-height: 1.2; }
    .chiffres span { color: #667085; font-size: 9.5pt; }
    table.tab { width: 100%; border-collapse: collapse; margin-bottom: 3mm; }
    .tab thead { display: table-header-group; }
    .tab th { background: #14325c; color: #fff; font-weight: 600; padding: 1.5mm 2.5mm; border: 1px solid #14325c; text-align: right; font-size: 10pt; }
    .tab td { padding: 0.9mm 2.5mm; border: 1px solid #d0d5dd; vertical-align: middle; line-height: 1.4; }
    .tab .nw { white-space: nowrap; }
    .ltr { display: inline-block; direction: ltr; unicode-bidi: isolate; }
    .compact .tab td { padding: 0.5mm 2.5mm; font-size: 9.5pt; line-height: 1.3; }
    .compact .tab th { padding: 1.2mm 2.5mm; }
    .compact .titre { margin: 3mm 0 2.5mm; }
    .compact h2.sous { margin: 3mm 0 1.5mm; }
    .tab tbody tr:nth-child(even) td { background: #f8fafc; }
    .tab.resume tbody tr td { background: #fff; }
    .tab.resume tbody tr.alt td { background: #f8fafc; }
    .tab td.date-cell { text-align: center; font-weight: 600; }
    .tab tr { page-break-inside: avoid; }
    .tab .c, .tab th.c { text-align: center; }
    .tab td.salle { font-weight: 700; color: #14325c; background: #eef3fb !important; }
    .tab tr.reserve td { background: #fdf3e2 !important; color: #7a4a00; font-weight: 600; border-top: 2px solid #c9a227; }
    .tab .sep { color: #c9a227; margin: 0 3mm; }
    .tab .vide { color: #c0c6d0; }
    .tab.na th { background: #475467; border-color: #475467; }
    .tab .raison { font-size: 9.5pt; color: #475467; }
    .tab .petit { font-size: 9pt; color: #475467; }
    h2.sous { margin: 5mm 0 2mm; font-size: 12pt; color: #a6262d; background: #fbeaeb; border-right: 4px solid #c8323a;
              padding: 1.5mm 4mm; border-radius: 4px; page-break-after: avoid; }
    h2.sous span { color: #667085; font-weight: 400; }
    .vide-msg { color: #667085; padding: 2mm 4mm; }
    .totaux { display: flex; gap: 6mm; justify-content: center; flex-wrap: wrap; margin-top: 3mm; padding: 2mm 4mm;
              background: #14325c; color: #fff; border-radius: 4px; font-size: 10pt; page-break-inside: avoid; }
    .totaux b { color: #e8d48f; }
</style>
</head>
<body>
${pages.join('\n')}
</body>
</html>`;
    }

    // ========== STATISTIQUES ==========

    updateStats() {
        const totalProfs = this.professeurs.length;
        const exemptes = this.professeurs.filter(p => p.exempte).length;
        const unavailableProfs = this.professeurs.filter(p => !p.exempte && p.indisponibilites && p.indisponibilites.length > 0).length;
        const availableProfs = totalProfs - exemptes - unavailableProfs;
        const champExempt = document.getElementById('exemptProfs');
        if (champExempt) champExempt.textContent = exemptes;
        
        document.getElementById('totalProfs').textContent = totalProfs;
        document.getElementById('availableProfs').textContent = availableProfs;
        document.getElementById('unavailableProfs').textContent = unavailableProfs;
        document.getElementById('profCount').textContent = `الأساتذة: ${totalProfs}`;
    }
}

document.addEventListener('DOMContentLoaded', () => {
    window.app = new ApplicationAffectation();
});