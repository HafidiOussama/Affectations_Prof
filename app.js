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
        
        this.init();
    }

    init() {
        const joursExamens = () => this.joursExamens().map(j => j.date);
        this.joursIndispo = new ChampDates(document.getElementById('unavailabilityDays'), { suggestions: joursExamens });
        this.joursAleatoires = new ChampDates(document.getElementById('randomCustomDays'), { suggestions: joursExamens });
        this.bindEvents();
        this.chargerEtablissement();
        this.loadFromLocalStorage();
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
        ['examType', 'roomCount', 'profsPerRoom', 'reserveCount', 'constraint1', 'constraint2', 'constraint3', 'constraint4']
            .forEach(id => document.getElementById(id).addEventListener('change', () => this.saveToLocalStorage()));

        // Équité
        document.getElementById('rebalanceBtn').addEventListener('click', () => this.reequilibrer());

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

        // Indisponibilités aléatoires pour tous les professeurs
        document.getElementById('randomUnavailabilityBtn').addEventListener('click', () => this.ouvrirIndispoAleatoire());
        document.getElementById('applyRandomUnavailabilityBtn').addEventListener('click', () => this.appliquerIndispoAleatoire());
        document.querySelectorAll('#randomUnavailabilityModal .close-btn').forEach(btn => {
            btn.addEventListener('click', () => this.closeModal('randomUnavailabilityModal'));
        });
        document.querySelectorAll('input[name="randomSource"]').forEach(r => {
            r.addEventListener('change', () => {
                this.joursAleatoires.desactiver(!document.getElementById('randomSourceCustom').checked);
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

        // Sélection de ligne dans le tableau des professeurs
        document.addEventListener('click', (e) => {
            const row = e.target.closest('tr[data-index]');
            if (row && e.target.closest('#professorsTableBody')) {
                this.selectProfessorRow(row);
            }
        });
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
            constraint1: coche('constraint1'),
            constraint2: coche('constraint2'),
            constraint3: coche('constraint3'),
            constraint4: coche('constraint4')
        };
    }

    appliquerParametres(p) {
        if (!p) return;
        ['examType', 'roomCount', 'profsPerRoom', 'reserveCount'].forEach(id => {
            const el = document.getElementById(id);
            if (el && p[id] !== undefined && p[id] !== null && p[id] !== '') el.value = p[id];
        });
        ['constraint1', 'constraint2', 'constraint3', 'constraint4'].forEach(id => {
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
            parametres: this.lireParametres()
        };
        localStorage.setItem('affectation_app', JSON.stringify(data));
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

    // ========== INDISPONIBILITÉS ALÉATOIRES ==========

    ouvrirIndispoAleatoire() {
        if (this.professeurs.length === 0) {
            Swal.fire('تنبيه', 'لا يوجد أساتذة. يرجى إضافة الأساتذة أولاً', 'warning');
            return;
        }
        const jours = this.joursExamens();
        const nbFenetres = jours.reduce((n, j) => n + j.periodes.size, 0);
        const info = document.getElementById('randomExamDaysInfo');
        const optExams = document.getElementById('randomSourceExams');
        if (jours.length > 0) {
            info.textContent = `(${jours.length} يوم • ${nbFenetres} فترة)`;
            optExams.disabled = false;
            optExams.checked = true;
            this.joursAleatoires.desactiver(true);
        } else {
            info.textContent = '(لم يتم تحديد مواد بعد)';
            optExams.disabled = true;
            document.getElementById('randomSourceCustom').checked = true;
            this.joursAleatoires.desactiver(false);
        }
        this.joursAleatoires.afficher();
        this.showModal('randomUnavailabilityModal');
    }

    appliquerIndispoAleatoire() {
        const source = document.getElementById('randomSourceCustom').checked ? 'custom' : 'exams';
        const unite = document.getElementById('randomUnit').value;      // 'demi' | 'jour'
        const nombre = parseInt(document.getElementById('randomCount').value, 10);
        const cible = document.getElementById('randomTarget').value;     // 'all' | 'free'
        const mode = document.getElementById('randomMode').value;        // 'add' | 'replace'

        if (!Number.isInteger(nombre) || nombre < 1) {
            Swal.fire('خطأ', 'يرجى إدخال مدة صحيحة (1 أو أكثر)', 'error');
            return;
        }

        // 1) Liste des jours disponibles pour le tirage
        let jours;
        if (source === 'exams') {
            jours = this.joursExamens();
        } else {
            const vus = new Set();
            jours = this.joursAleatoires.dates().filter(j => {
                const cle = this.normaliserDate(j);
                if (vus.has(cle)) return false;
                vus.add(cle);
                return true;
            }).map(date => ({ date, periodes: new Set(['matin', 'soir']) }));
        }
        if (jours.length === 0) {
            Swal.fire('خطأ', 'لا توجد أيام للاختيار منها', 'error');
            return;
        }

        // 2) Unités tirables : une période (demi-journée) ou un jour entier
        const unites = unite === 'jour'
            ? jours.map(j => ({ cle: this.normaliserDate(j.date), creneaux: [[j.date, 'matin'], [j.date, 'soir']] }))
            : jours.flatMap(j => [...j.periodes].map(p => ({ cle: `${this.normaliserDate(j.date)}-${p}`, creneaux: [[j.date, p]] })));

        if (nombre > unites.length) {
            Swal.fire('خطأ', `المدة المطلوبة (${nombre}) أكبر من عدد ${unite === 'jour' ? 'الأيام' : 'الفترات'} المتاحة (${unites.length})`, 'error');
            return;
        }

        const profsCibles = this.professeurs.filter(p =>
            cible === 'all' || !p.indisponibilites || p.indisponibilites.length === 0);
        if (profsCibles.length === 0) {
            Swal.fire('تنبيه', 'لا يوجد أساتذة مطابقون للاختيار', 'info');
            return;
        }

        const texteUnite = unite === 'jour' ? 'يوم كامل' : 'فترة';
        Swal.fire({
            title: 'تأكيد التوزيع العشوائي',
            html: `سيتم إعطاء <b>${nombre} ${texteUnite}</b> من عدم التوفر لـ <b>${profsCibles.length}</b> أستاذ` +
                  (mode === 'replace' ? '<br>سيتم <b>استبدال</b> عدم التوفر الحالي لهؤلاء الأساتذة.' : ''),
            icon: 'question',
            showCancelButton: true,
            confirmButtonText: 'نعم، تطبيق',
            cancelButtonText: 'إلغاء'
        }).then(res => {
            if (!res.isConfirmed) return;

            const melanger = arr => {
                for (let i = arr.length - 1; i > 0; i--) {
                    const k = Math.floor(Math.random() * (i + 1));
                    [arr[i], arr[k]] = [arr[k], arr[i]];
                }
                return arr;
            };

            if (mode === 'replace') profsCibles.forEach(p => { p.indisponibilites = []; });

            // Charge de chaque unité = nb de profs déjà indisponibles dessus (pour équilibrer)
            const charge = new Map(unites.map(u => [u.cle, 0]));
            const uniteOccupee = (prof, u) => u.creneaux.some(([d, p]) => this.estIndisponible(prof, d, p));
            this.professeurs.forEach(prof => {
                unites.forEach(u => { if (uniteOccupee(prof, u)) charge.set(u.cle, charge.get(u.cle) + 1); });
            });

            melanger([...profsCibles]).forEach(prof => {
                // Unités libres pour ce prof, les moins chargées d'abord, ex æquo tirés au hasard
                const choix = melanger(unites.filter(u => !uniteOccupee(prof, u)))
                    .sort((a, b) => charge.get(a.cle) - charge.get(b.cle))
                    .slice(0, nombre);
                if (!prof.indisponibilites) prof.indisponibilites = [];
                choix.forEach(u => {
                    u.creneaux.forEach(([d, p]) => {
                        if (!this.estIndisponible(prof, d, p)) prof.indisponibilites.push([d, p]);
                    });
                    charge.set(u.cle, charge.get(u.cle) + 1);
                });
            });

            this.afficherProfesseurs();
            this.updateStats();
            this.saveToLocalStorage();
            this.closeModal('randomUnavailabilityModal');

            // Nombre minimum de profs encore disponibles sur une même période
            const minDispo = Math.min(...jours.flatMap(j => [...j.periodes].map(p =>
                this.professeurs.filter(prof => !this.estIndisponible(prof, j.date, p)).length)));
            Swal.fire({
                title: 'تم التوزيع',
                html: `تم إعطاء عدم التوفر لـ ${profsCibles.length} أستاذ.<br>` +
                      `أقل عدد من الأساتذة المتوفرين في نفس الفترة: <b>${minDispo}</b>`,
                icon: 'success'
            });
            this.updateStatus('تم التوزيع العشوائي لعدم التوفر');
        });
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
            numeroDebut: val('convocationNumeroDebut')   // prochain numéro de convocation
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
        const ids = {
            faculty: 'faculty', facultyName: 'facultyName', universityName: 'universityName',
            ecoleName: 'ecoleName', academicYear: 'academicYear', ville: 'etabVille',
            avance: 'convocationAvance', note: 'convocationNote', directeur: 'etabDirecteur',
            directeurNom: 'etabDirecteurNom', numeroDebut: 'convocationNumeroDebut'
        };
        Object.entries(ids).forEach(([cle, id]) => {
            const el = document.getElementById(id);
            if (el && etab[cle] !== undefined && etab[cle] !== '') el.value = etab[cle];
        });
        if (typeof etab.numeroter === 'boolean') document.getElementById('convocationNumeroter').checked = etab.numeroter;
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
        Swal.fire('تم', `تم حفظ ${pages.length} استدعاء في ملف PDF`, 'success');
    }

    // Transforme un document HTML en PDF (application desktop) ou ouvre l'impression (navigateur).
    // Renvoie true si le PDF a été créé / l'impression lancée.
    async imprimerDocument(html, nomFichier, bouton) {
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
    enteteDocument(etab, numero) {
        const e = t => this.echapper(t);
        return `
                <header class="entete">
                    <div class="inst">
                        <div class="royaume">المملكة المغربية</div>
                        ${etab.faculty ? `<div>${e(etab.faculty)}</div>` : ''}
                        ${etab.facultyName ? `<div>${e(etab.facultyName)}</div>` : ''}
                        ${etab.universityName ? `<div>${e(etab.universityName)}</div>` : ''}
                        ${etab.ecoleName ? `<div class="ecole">${e(etab.ecoleName)}</div>` : ''}
                    </div>
                    ${etab.logo ? `<div class="logo"><img src="${etab.logo}" alt=""></div>` : ''}
                    <div class="meta">
                        ${etab.academicYear ? `<div><span>السنة الدراسية:</span> <b><bdi dir="ltr">${e(etab.academicYear)}</bdi></b></div>` : ''}
                        ${numero !== undefined ? `<div><span>رقم:</span> ${numero}</div>` : ''}
                    </div>
                </header>`;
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

        const infoProf = nom => this.professeurs.find(p => p.nom === nom) || {};

        const numeroDebut = Math.max(1, parseInt(etab.numeroDebut, 10) || 1);
        const page = ({ professeur, seances }, indexPage) => {
            const prof = infoProf(professeur);
            const numero = etab.numeroter ? String(numeroDebut + indexPage).padStart(3, '0') : '';
            // Plus il y a de séances, plus la mise en page se resserre ; au-delà, la suite passe en page 2
            const densite = seances.length > 10 ? ' tres-compact' : (seances.length > 5 ? ' compact' : '');
            const lignes = seances.map((s, i) => `
                <tr>
                    <td class="c">${i + 1}</td>
                    <td><b>${e(s.matiere)}</b></td>
                    <td class="nowrap">${s.jour ? `<span class="jour">${e(s.jour)}</span> ` : ''}${e(s.date)}</td>
                    <td class="c ltr nowrap">${e(s.debut)}${s.fin ? ' - ' + e(s.fin) : ''}</td>
                    <td class="c nowrap">${s.reserve ? '<span class="badge-res">احتياطي</span>' : e(s.salle)}</td>
                    <td class="small">${s.collegues.length ? s.collegues.map(e).join(seances.length > 5 ? '، ' : '<br>') : '—'}</td>
                </tr>`).join('');

            const consignes = [
                Number.isInteger(avance) && avance > 0
                    ? `المرجو الحضور إلى المؤسسة قبل بداية الامتحان بـ <b>${avance} دقيقة</b> على الأقل.`
                    : 'المرجو الحضور إلى المؤسسة قبل بداية الامتحان.',
                'التقيد بالتوقيت المحدد وعدم مغادرة القاعة طيلة مدة الامتحان.',
                'السهر على تطبيق التعليمات والمذكرات المنظمة لإجراء الامتحانات.'
            ];
            if (seances.some(s => s.reserve)) {
                consignes.splice(1, 0, 'بالنسبة للحصص المشار إليها بـ <b>«احتياطي»</b>: المرجو الحضور في الموعد والبقاء رهن إشارة الإدارة طيلة مدة الامتحان.');
            }
            if (etab.note.trim()) consignes.push(e(etab.note.trim()).replace(/\n/g, '<br>'));

            return `
            <section class="page${densite}">
                ${this.enteteDocument(etab, numero ? `<b><bdi dir="ltr">${numero}</bdi></b>` : '............')}

                <div class="titre">
                    <h1>استدعاء</h1>
                    <div class="sous-titre">لحراسة ${e(typeExamen)}</div>
                </div>

                <div class="destinataire">
                    <div><span>إلى السيد(ة) الأستاذ(ة):</span> <b class="nom">${e(professeur)}</b></div>
                    <div class="ligne2">
                        ${prof.matiere ? `<div><span>مادة التدريس:</span> <b>${e(prof.matiere)}</b></div>` : ''}
                        ${prof.numero ? `<div><span>رقم التأجير:</span> <b>${e(prof.numero)}</b></div>` : ''}
                    </div>
                </div>

                <p class="texte">
                    تحية طيبة، وبعد،<br>
                    في إطار تنظيم ${e(typeExamen)}${etab.academicYear ? ` برسم السنة الدراسية <bdi dir="ltr">${e(etab.academicYear)}</bdi>` : ''}،
                    يشرفني أن أطلب منكم المشاركة في عملية الحراسة وفق الجدول التالي:
                </p>

                <table class="seances">
                    <thead>
                        <tr>
                            <th class="c" style="width:5%">ر.ت</th>
                            <th style="width:21%">المادة</th>
                            <th style="width:21%">التاريخ</th>
                            <th class="c" style="width:15%">التوقيت</th>
                            <th class="c" style="width:11%">القاعة</th>
                            <th style="width:27%">زملاء الحراسة</th>
                        </tr>
                    </thead>
                    <tbody>${lignes}</tbody>
                </table>

                <div class="consignes">
                    <div class="consignes-titre">توجيهات</div>
                    <ul>${consignes.map(c => `<li>${c}</li>`).join('')}</ul>
                </div>

                <p class="texte">وتقبلوا فائق عبارات التقدير والاحترام.</p>

                <footer class="pied">
                    <div class="fait">
                        ${etab.ville || dateEmission ? `حرر ${etab.ville ? `بـ <b>${e(etab.ville)}</b>` : ''} ${dateEmission ? `في <b>${dateEmission}</b>` : ''}` : ''}
                        <div class="accuse">
                            <div>إمضاء الأستاذ(ة) بالتوصل:</div>
                            <div class="zone"></div>
                        </div>
                    </div>
                    <div class="signature">
                        <div class="qualite">${e(etab.directeur || 'مدير المؤسسة')}</div>
                        ${etab.directeurNom ? `<div class="nom-dir">${e(etab.directeurNom)}</div>` : ''}
                        <div class="zone">التوقيع والخاتم</div>
                    </div>
                </footer>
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

    .titre { text-align: center; margin: 9mm 0 6mm; }
    .titre h1 { font-size: 30pt; color: #14325c; letter-spacing: 1px; line-height: 1.2; }
    .sous-titre { display: inline-block; margin-top: 2mm; padding: 1mm 7mm; border: 1.5px solid #c9a227;
                  border-radius: 999px; color: #14325c; font-weight: 600; font-size: 12pt; }

    .destinataire { background: #f3f6fb; border-right: 4px solid #14325c; border-radius: 6px; padding: 4mm 6mm; }
    .destinataire span { color: #475467; }
    .destinataire .nom { font-size: 15pt; color: #14325c; }
    .destinataire .ligne2 { display: flex; gap: 12mm; font-size: 11pt; }

    .texte { margin: 5mm 0 3mm; text-align: justify; }

    table.seances { width: 100%; border-collapse: collapse; font-size: 11pt; margin-bottom: 4mm; }
    .seances th { background: #14325c; color: #fff; font-weight: 600; padding: 2.2mm 3mm; text-align: right;
                  border: 1px solid #14325c; }
    .seances td { padding: 2.2mm 3mm; border: 1px solid #d0d5dd; vertical-align: middle; }
    .seances tbody tr:nth-child(even) td { background: #f8fafc; }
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
    .consignes { border: 1px dashed #98a2b3; border-radius: 6px; padding: 3mm 6mm; font-size: 10.5pt; }
    .consignes-titre { font-weight: 700; color: #14325c; margin-bottom: 1mm; }
    .consignes ul { padding-right: 5mm; }

    .pied { margin-top: auto; display: flex; justify-content: space-between; align-items: flex-end; gap: 10mm; }
    .fait { font-size: 11pt; }
    .accuse { margin-top: 6mm; font-size: 10pt; color: #475467; }
    .accuse .zone { width: 55mm; height: 16mm; border-bottom: 1px dotted #98a2b3; }
    .signature { text-align: center; min-width: 65mm; }
    .signature .qualite { font-weight: 700; color: #14325c; }
    .signature .nom-dir { font-size: 11pt; }
    .signature .zone { margin-top: 2mm; height: 30mm; border: 1px solid #d0d5dd; border-radius: 6px;
                       color: #98a2b3; font-size: 9pt; padding-top: 22mm; }

    /* 6 à 10 séances */
    .compact .titre { margin: 5mm 0 4mm; }
    .compact .titre h1 { font-size: 24pt; }
    .compact .destinataire { padding: 3mm 5mm; }
    .compact .texte { margin: 3mm 0 2mm; line-height: 1.6; }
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
    .tres-compact .titre { margin: 3mm 0 2.5mm; }
    .tres-compact .titre h1 { font-size: 20pt; }
    .tres-compact .sous-titre { font-size: 10.5pt; margin-top: 1mm; }
    .tres-compact .destinataire { padding: 2mm 5mm; line-height: 1.5; }
    .tres-compact .destinataire .nom { font-size: 13pt; }
    .tres-compact .texte { margin: 2mm 0 2mm; font-size: 11pt; line-height: 1.5; }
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

    // ========== PLANNING D'AFFICHAGE (PDF) ==========

    // Jours d'examen avec, pour chacun, ses séances (salles -> surveillants, réserves)
    joursPlanning() {
        const matieres = [...new Set([...this.affectations.map(a => a.matiere), ...(this.reserves || []).map(r => r.matiere)])];
        const seances = matieres.map(nom => {
            const info = this.infoSeance(nom);
            const salles = new Map();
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
            `<option value="tous">جميع الأيام (${jours.length} صفحة)</option>` +
            jours.map(j => `<option value="${e(j.cle)}">${e(j.jour)} ${e(j.date)} — ${j.seances.length} حصة</option>`).join('');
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
            Swal.fire('تم', `تم حفظ جدول الحراسة (${jours.length} صفحة)`, 'success');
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
            const salles = [...new Set(j.seances.flatMap(s => [...s.salles.keys()]))]
                .sort((a, b) => numSalle(a) - numSalle(b) || String(a).localeCompare(String(b), 'ar'));
            const entetes = j.seances.map(s => `
                <th>
                    <div class="mat">${e(s.matiere)}</div>
                    <div class="heure"><bdi dir="ltr">${e(s.debut)}${s.fin ? ' - ' + e(s.fin) : ''}</bdi></div>
                </th>`).join('');
            const lignes = salles.map(salle => `
                <tr>
                    <td class="salle">${e(salle)}</td>
                    ${j.seances.map(s => {
                        const profs = s.salles.get(salle);
                        return `<td>${profs && profs.length ? profs.map(p => `<span class="nom">${e(p)}</span>`).join('<span class="sep">•</span>') : '<span class="vide">—</span>'}</td>`;
                    }).join('')}
                </tr>`).join('');
            const ligneReserve = opts.reserves && j.seances.some(s => s.reserves.length) ? `
                <tr class="reserve">
                    <td class="salle">الاحتياط</td>
                    ${j.seances.map(s => `<td>${s.reserves.length ? s.reserves.map(p => `<span class="nom">${e(p)}</span>`).join('<span class="sep">•</span>') : '<span class="vide">—</span>'}</td>`).join('')}
                </tr>` : '';

            return `
            <section class="page${salles.length > 12 ? ' dense' : ''}">
                ${this.enteteDocument(etab)}
                <div class="titre">
                    <h1>جدول حراسة ${e(typeExamen)}</h1>
                    <div class="jour">${e(j.jour)} <bdi dir="ltr">${e(j.date)}</bdi></div>
                </div>
                <table class="planning">
                    <thead><tr><th class="col-salle">القاعة</th>${entetes}</tr></thead>
                    <tbody>${lignes}${ligneReserve}</tbody>
                </table>
                <footer class="pied">
                    <div class="note">المرجو من السادة الأساتذة الحضور قبل بداية كل حصة${parseInt(etab.avance, 10) > 0 ? ` بـ ${parseInt(etab.avance, 10)} دقيقة` : ''}.</div>
                    ${opts.signature ? `
                    <div class="signature">
                        <div>${etab.ville ? `حرر بـ ${e(etab.ville)} في ` : 'بتاريخ '}<bdi dir="ltr">${aujourdhui}</bdi></div>
                        <div class="qualite">${e(etab.directeur || 'مدير المؤسسة')}</div>
                        ${etab.directeurNom ? `<div>${e(etab.directeurNom)}</div>` : ''}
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
    .planning th.col-salle { width: 22mm; }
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
    .pied { margin-top: auto; padding-top: 3mm; display: flex; justify-content: space-between; align-items: flex-start; gap: 10mm; font-size: 9.5pt; }
    .note { color: #475467; }
    .signature { text-align: center; min-width: 60mm; line-height: 1.5; }
    .signature .qualite { font-weight: 700; color: #14325c; padding-bottom: 12mm; }
</style>
</head>
<body>
${jours.map(page).join('\n')}
</body>
</html>`;
    }

    // ========== GESTION DES PROFESSEURS ==========

    afficherProfesseurs() {
        const tbody = document.getElementById('professorsTableBody');
        tbody.innerHTML = '';
        
        this.professeurs.forEach((prof, index) => {
            const indispoText = prof.indisponibilites && prof.indisponibilites.length > 0 
                ? prof.indisponibilites.map(([jour, periode]) => `${jour}-${periode === 'matin' ? 'صباح' : 'مساء'}`).join(', ')
                : 'لا يوجد';
            
            const statut = prof.indisponibilites && prof.indisponibilites.length > 0 
                ? '<span class="status-badge status-unavailable">غير متاح</span>'
                : '<span class="status-badge status-available">متاح</span>';
            
            const tr = document.createElement('tr');
            tr.dataset.index = index;
            tr.innerHTML = `
                <td>${prof.nom}</td>
                <td>${prof.matiere}</td>
                <td>${prof.numero || ''}</td>
                <td>${indispoText}</td>
                <td>${statut}</td>
            `;
            tbody.appendChild(tr);
        });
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
        } else {
            title.textContent = 'إضافة أستاذ جديد';
            form.reset();
        }
        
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
        
        const professeur = {
            nom: nom,
            matiere: matiere,
            numero: numero,
            indisponibilites: []
        };
        
        if (this.selectedProfessorIndex !== null && document.getElementById('modalTitle').textContent === 'تعديل الأستاذ') {
            professeur.indisponibilites = this.professeurs[this.selectedProfessorIndex].indisponibilites || [];
            this.professeurs[this.selectedProfessorIndex] = professeur;
        } else {
            this.professeurs.push(professeur);
        }
        
        this.afficherProfesseurs();
        this.updateStats();
        this.saveToLocalStorage();
        this.closeModal('professorModal');
        this.selectedProfessorIndex = null;
        
        Swal.fire('نجاح', 'تم حفظ الأستاذ بنجاح', 'success');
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
        
        Swal.fire({
            title: 'تأكيد الحذف',
            text: 'هل أنت متأكد من حذف هذا الأستاذ؟',
            icon: 'warning',
            showCancelButton: true,
            confirmButtonText: 'نعم، احذف',
            cancelButtonText: 'إلغاء',
            confirmButtonColor: '#d33'
        }).then((result) => {
            if (result.isConfirmed) {
                this.professeurs.splice(this.selectedProfessorIndex, 1);
                this.afficherProfesseurs();
                this.updateStats();
                this.saveToLocalStorage();
                this.selectedProfessorIndex = null;
                Swal.fire('نجاح', 'تم حذف الأستاذ بنجاح', 'success');
            }
        });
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
                        هذه العملية لا يمكن التراجع عنها.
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
                
                Swal.fire({
                    title: 'نجاح',
                    text: `تم حذف جميع الأساتذة (${count} أستاذ) بنجاح`,
                    icon: 'success',
                    timer: 3000,
                    showConfirmButton: true
                });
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
        
        this.professeurs[this.selectedProfessorIndex].indisponibilites = indisponibilites;
        this.afficherProfesseurs();
        this.updateStats();
        this.saveToLocalStorage();
        this.closeModal('unavailabilityModal');
        Swal.fire('نجاح', 'تم تحديث عدم التوفر بنجاح', 'success');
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
                indices.forEach(index => {
                    professeur.indisponibilites.splice(index, 1);
                });
                this.afficherProfesseurs();
                this.updateStats();
                this.saveToLocalStorage();
                Swal.fire('نجاح', `تم حذف ${indices.length} فترة عدم توفر`, 'success');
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
                                    this.professeurs.push(...nouveauxProfs);
                                    this.finaliserImportExcel(nouveauxProfs.length, 'إضافة');
                                    Swal.close();
                                });
                                document.getElementById('remplacerBtn').addEventListener('click', () => {
                                    this.professeurs = nouveauxProfs;
                                    this.finaliserImportExcel(nouveauxProfs.length, 'استبدال');
                                    Swal.close();
                                });
                            }
                        });
                    } else {
                        this.professeurs = nouveauxProfs;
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
        let message = `تم ${operation} ${count} أستاذ بنجاح!`;
        
        if (matieres.length > 0) {
            message += `\n\n📚 تم اكتشاف ${matieres.length} مادة:`;
            matieres.slice(0, 5).forEach(([matiere, count]) => {
                message += `\n• ${matiere} (${count} أستاذ)`;
            });
            if (matieres.length > 5) message += '\n...';
        }
        Swal.fire('نجاح', message, 'success');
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
                this.matieres[i].date = `${(i % 30) + 1}/12/2024`;
            }
        }
        
        this.remplirFormulaireMatieres();
        this.closeModal('subjectsExtractModal');
        Swal.fire('نجاح', `تم تحميل ${nbrMatieres} مادة من قائمة الأساتذة`, 'success');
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
                const matieresASupprimer = new Set(matieresArray);
                this.matieres = this.matieres.filter(matiere => !matieresASupprimer.has(matiere.nom));
                document.getElementById('subjectCount').value = this.matieres.length;
                this.genererFormulaireMatieres();
                this.remplirFormulaireMatieres();
                this.saveToLocalStorage();
                this.closeModal('subjectsExtractModal');
                Swal.fire('نجاح', `تم حذف ${matieresArray.length} مادة من قائمة المواد فقط`, 'success');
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
            
            const table = document.createElement('table');
            table.className = 'data-table';
            table.innerHTML = `
                <thead>
                    <tr>
                        <th>اسم المادة</th>
                        <th>تاريخ الامتحان</th>
                        <th>الفترة</th>
                        <th>وقت البدء</th>
                        <th>وقت الانتهاء</th>
                        <th>المدة</th>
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
                tr.innerHTML = `
                    <td><input type="text" class="form-control" data-field="nom" data-index="${i}" value="${matiere.nom || ''}"></td>
                    <td><input type="date" class="form-control" data-field="date" data-index="${i}" value="${this.dateVersIso(matiere.date)}"></td>
                    <td>
                        <select class="form-control" data-field="periode" data-index="${i}">
                            <option value="صباح" ${matiere.periode === 'صباح' ? 'selected' : ''}>صباح</option>
                            <option value="مساء" ${matiere.periode === 'مساء' ? 'selected' : ''}>مساء</option>
                        </select>
                    </td>
                    <td><input type="time" class="form-control" data-field="heure_debut" data-index="${i}" value="${matiere.heure_debut}"></td>
                    <td><input type="time" class="form-control" data-field="heure_fin" data-index="${i}" value="${matiere.heure_fin}"></td>
                    <td><input type="text" class="form-control" data-field="duree" data-index="${i}" value="${matiere.duree}" readonly></td>
                `;
                tbody.appendChild(tr);
            });
            
            tbody.addEventListener('change', (e) => {
                const target = e.target;
                const index = parseInt(target.dataset.index);
                if (!isNaN(index) && index >= 0 && index < this.matieres.length) {
                    if (target.dataset.field === 'periode') {
                        this.updateHeuresPeriode(index, target.value);
                    } else if (target.dataset.field === 'heure_debut' || target.dataset.field === 'heure_fin') {
                        this.calculerDuree(index);
                    }
                    this.sauvegarderMatiere(index);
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
                this.matieres.splice(index, 1);
                document.getElementById('subjectCount').value = this.matieres.length;
                this.genererFormulaireMatieres();
                this.remplirFormulaireMatieres();
                this.saveToLocalStorage();
                Swal.fire('نجاح', 'تم حذف المادة بنجاح', 'success');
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
            
            this.salles = Array.from({ length: nbrSalles }, (_, i) => `القاعة ${i + 1}`);
            this.affectations = this.calculerAffectations(nbrProfsSalle, matieresValides);

            this.rafraichirResultats();
            this.saveToLocalStorage();

            const nbRes = parseInt(document.getElementById('reserveCount')?.value, 10) || 0;
            const manque = matieresValides.length * nbRes - this.reserves.length;
            Swal.fire('نجاح', 'تم توليد التوزيع بنجاح' +
                (manque > 0 ? `<br><small>تعذر إيجاد ${manque} أستاذ احتياطي (لا يوجد أساتذة متاحون كفاية).</small>` : ''), 'success');
            
        } catch (error) {
            Swal.fire('خطأ', `خطأ في التوليد: ${error.message}`, 'error');
        }
    }

    calculerAffectations(nbrProfsSalle, matieres) {
        const affectations = [];
        const historiqueProfs = {};
        // Nombre de surveillances déjà données à chaque prof (pour l'équilibre)
        const charge = {};
        const equilibre = !!document.getElementById('constraint4')?.checked;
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

                for (let i = 0; i < nbrProfsSalle; i++) {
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
        const pasMemeGroupe   = document.getElementById('constraint3').checked;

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

                if (this.estIndisponible(prof, date, periode)) {
                    raisons.push('غير متوفر في هذا اليوم/الفترة');
                }
                if (pasPropreMatiere && profMatiere === matiere.nom) {
                    raisons.push('يدرّس هذه المادة (قيد 1)');
                }
                if (pasMemeGroupe && hist && hist.creneaux.has(demiJournee)) {
                    raisons.push('موزع في نفس الفترة على مادة أخرى (قيد 3)');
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
        if (pasMemeGroupe && historique[profId] && historique[profId].creneaux.has(demiJournee)) return false;
        
        return true;
    }

    // ========== SÉANCES, CONTRAINTES ET CHARGE ==========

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
        if ((document.getElementById('constraint3')?.checked || !salle) &&
            [...affectations, ...reserves].some(a => compte(a) && a.professeur === nomProf && a.matiere !== nomMatiere && memeDemiJournee(a))) {
            raisons.push('مشغول بمادة أخرى في نفس الفترة');
        }
        if (salle && document.getElementById('constraint2')?.checked &&
            affectations.some(a => compte(a) && a.professeur === nomProf && a.salle === salle && a.matiere !== nomMatiere)) {
            raisons.push('سبق أن حرس في نفس القاعة');
        }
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
    }

    afficherResultats() {
        const tbody = document.getElementById('assignmentsTableBody');
        tbody.innerHTML = '';
        const hint = document.getElementById('editHint');
        if (hint) hint.style.display = this.affectations.length ? '' : 'none';
        if (this.affectations.length === 0) return;

        const e = t => this.echapper(t);
        // Grouper par matière puis par salle, en gardant l'index de chaque affectation
        const parMatiere = new Map();
        this.affectations.forEach((a, index) => {
            if (!parMatiere.has(a.matiere)) parMatiere.set(a.matiere, new Map());
            const salles = parMatiere.get(a.matiere);
            if (!salles.has(a.salle)) salles.set(a.salle, { date_heure: a.date_heure, entrees: [] });
            salles.get(a.salle).entrees.push(index);
        });
        let nbrProfsSalle = parseInt(document.getElementById('profsPerRoom').value, 10) || 2;
        parMatiere.forEach(salles => salles.forEach(s => { nbrProfsSalle = Math.max(nbrProfsSalle, s.entrees.length); }));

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
                const complet = info.entrees.length >= nbrProfsSalle;
                let html = `<td>${complet ? '<span class="status-badge status-available">مكتمل</span>' : '<span class="status-badge status-unavailable">ناقص</span>'}</td>`;
                for (let i = nbrProfsSalle - 1; i >= 0; i--) {
                    html += info.entrees[i] !== undefined ? cellule(info.entrees[i]) : celluleVide(matiere, salle);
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
            tr.innerHTML = `<td colspan="${nbrProfsSalle + 3}">
                    <span class="reserve-label">الاحتياط — ${e(matiere)}:</span>
                    ${noms || '<span class="muted">لا يوجد</span>'}
                    <span class="chip chip-add cell-prof" data-type="reserve-vide" data-matiere="${e(matiere)}">+ إضافة</span>
                </td>`;
            tbody.appendChild(tr);
        });
    }

    // ========== ÉQUITÉ ==========

    afficherEquite() {
        const section = document.getElementById('equitySection');
        if (!section) return;
        if (this.affectations.length === 0) { section.style.display = 'none'; return; }
        section.style.display = '';

        const e = t => this.echapper(t);
        const charge = this.chargeProfs();
        const liste = this.professeurs.map(p => ({ prof: p, ...charge[p.nom] }))
            .sort((a, b) => b.surv - a.surv || b.res - a.res || a.prof.nom.localeCompare(b.prof.nom, 'ar'));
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
        Swal.fire(deplacements ? 'تمت الموازنة' : 'لا يوجد تغيير',
            (deplacements ? `تم نقل ${deplacements} حراسة. ` : '') +
            (ecart <= 1 ? 'التوزيع الآن متوازن.' : `أقصى فرق متبقٍ: ${ecart} (بسبب عدم التوفر أو القيود).`),
            deplacements ? 'success' : 'info');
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
        this.updateStatus(msg);
        Swal.fire({ toast: true, position: 'bottom-start', icon: 'success', title: msg, showConfirmButton: false, timer: 2500 });
    }

    supprimerEdition() {
        const c = this._edition;
        if (!c || !c.actuel) return;
        Swal.fire({
            title: 'إزالة الأستاذ',
            text: `إزالة ${c.actuel} من ${c.type === 'surv' ? 'حراسة ' + c.salle : 'الاحتياط'} (${c.matiere})؟`,
            icon: 'warning',
            showCancelButton: true,
            confirmButtonText: 'نعم، إزالة',
            cancelButtonText: 'إلغاء'
        }).then(r => {
            if (!r.isConfirmed) return;
            if (c.type === 'surv') this.affectations.splice(c.index, 1);
            else this.reserves.splice(c.index, 1);
            this.closeModal('editAssignmentModal');
            this.rafraichirResultats();
            this.saveToLocalStorage();
            this.updateStatus(`تمت إزالة ${c.actuel}`);
        });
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
            const nonAffectes = this.obtenirProfsNonAffectesParMatiere(nom)
                .map(p => {
                    const raisons = this.raisonsIndisponibilite(p.nom, nom, null);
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
                profsParSalle: Math.max(parseInt(document.getElementById('profsPerRoom').value, 10) || 2,
                    ...salles.map(x => x.profs.length)),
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
                detail: [...seances, ...res.map(m => `${m} (احتياط)`)].join('، ')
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
            Swal.fire('تم', 'تم حفظ ملف PDF', 'success');
        }
    }

    documentAffectations(matieres, opts) {
        const e = t => this.echapper(t);
        const etab = this.lireEtablissement();
        const base = location.href.replace(/[^/]*$/, '');
        const typeExamen = this.type_examen || 'الامتحان';
        const heure = m => `<span class="ltr">${e(m.debut)}${m.fin ? ' - ' + e(m.fin) : ''}</span>`;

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
                <table class="tab">
                    <thead><tr><th class="c">ر.ت</th><th>المادة</th><th>التاريخ</th><th class="c">التوقيت</th>
                        <th class="c">القاعات</th><th class="c">الحراس</th>${opts.reserves ? '<th class="c">الاحتياط</th>' : ''}<th class="c">غير الموزعين</th></tr></thead>
                    <tbody>${matieres.map((m, i) => `<tr>
                        <td class="c">${i + 1}</td><td><b>${e(m.nom)}</b></td><td class="nw">${e(m.jour)} <bdi dir="ltr">${e(m.date)}</bdi></td>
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
        const availableProfs = this.professeurs.filter(p => !p.indisponibilites || p.indisponibilites.length === 0).length;
        const unavailableProfs = totalProfs - availableProfs;
        
        document.getElementById('totalProfs').textContent = totalProfs;
        document.getElementById('availableProfs').textContent = availableProfs;
        document.getElementById('unavailableProfs').textContent = unavailableProfs;
        document.getElementById('profCount').textContent = `الأساتذة: ${totalProfs}`;
    }
}

document.addEventListener('DOMContentLoaded', () => {
    window.app = new ApplicationAffectation();
});