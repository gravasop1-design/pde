/* ============================================================
   ΕΝΙΑΙΑ ΦΟΡΜΑ ΠΡΟΒΟΛΗΣ ΤΜΗΜΑΤΩΝ ΜΑΘΗΤΕΙΑΣ ΕΠΑΛ — app.js
   ------------------------------------------------------------
   ΠΙΝΑΚΑΣ ΠΕΡΙΕΧΟΜΕΝΩΝ:
     0. Έλεγχος Ημερομηνίας Λήξης Εφαρμογής
     1. Κεντρική Κατάσταση (State) & Ρυθμίσεις Αρχείων Excel
     2. Βοηθητικές Συναρτήσεις (Κείμενο, ΠΔΕ, Ημερομηνίες, Ηλικία, UI)
     3. Ενσωματωμένος Αναγνώστης Αρχείων .xlsx (Parser)
     4. Φόρτωση, Διασύνδεση & Ευρετηρίαση Δεδομένων
     5. Φιλτράρισμα & Αλληλεξαρτώμενα Dropdowns (Καρτέλα Τμήματα)
     6. Απεικόνιση Ιεραρχικού Πίνακα Τμημάτων
     7. Διαχείριση Ομάδων Accordion, Modals & Εορταστικού Εφέ
     8. Event Listeners (Εκκίνηση, Φόρτωση, Φίλτρα, Εκτύπωση & Modals)
     9. Στατιστικό Ταμπλό (Υπολογισμός, Καρτέλα Στατιστικών & Εικόνα .png HD 2x)
    10. Καρτέλα Εκπαιδευτικών (Κατάλογος, Ομαδοποίηση & Καρτέλα)
    11. Καρτέλα Μαθητευομένων (Κατάλογος, Φίλτρα & Ομαδοποίηση)
   11Β. Καρτέλα Τοποθετήσεων (Κατάλογος, Φίλτρα & Ομαδοποίηση)
   11Γ. Καρτέλα Χρήσιμων Εγγράφων (Προβολή PDF)
    12. Εναλλαγή Καρτελών Πλοήγησης (Tabs)
   ============================================================ */

// ============================================================
// 0. ΕΛΕΓΧΟΣ ΗΜΕΡΟΜΗΝΙΑΣ ΛΗΞΗΣ ΕΦΑΡΜΟΓΗΣ
// ============================================================
(function checkExpiration() {
    const EXPIRATION_DATE = '2027-10-30'; // <-- Βάλε εδώ την ημερομηνία λήξης (ΕΕΕΕ-ΜΜ-ΗΗ)
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const limit = new Date(EXPIRATION_DATE + 'T23:59:59');

    if (today > limit) {
        document.addEventListener('DOMContentLoaded', () => {
            document.body.innerHTML = `
                <div style="display:flex; align-items:center; justify-content:center; min-height:90vh; font-family:'Segoe UI',sans-serif;">
                    <div style="background:#fff; border:1px solid #cbd5e1; border-top:6px solid #dc2626; border-radius:12px; padding:32px 40px; max-width:480px; text-align:center; box-shadow:0 10px 25px rgba(0,0,0,0.1);">
                        <h2 style="color:#dc2626; margin-top:0;">⛔ Η περίοδος χρήσης έληξε</h2>
                        <p style="color:#334155; font-size:1rem; line-height:1.5;">
                            Η πρόσβαση στην εφαρμογή ολοκληρώθηκε στις <strong>${EXPIRATION_DATE.split('-').reverse().join('/')}</strong>.
                        </p>
                        <p style="color:#64748b; font-size:0.88rem; margin-bottom:0;">
                            Επικοινωνήστε με τον διαχειριστή: <strong>Ραβασόπουλος Γιώργος</strong>
                        </p>
                    </div>
                </div>
            `;
        });
        throw new Error('Application expired'); // Σταματάει αμέσως την εκτέλεση του υπόλοιπου κώδικα
    }
})();

// ============================================================
// 1. ΚΕΝΤΡΙΚΗ ΚΑΤΑΣΤΑΣΗ (STATE) & ΡΥΘΜΙΣΕΙΣ ΑΡΧΕΙΩΝ EXCEL
// ============================================================

// Κεντρικό αντικείμενο δεδομένων και ρυθμίσεων προβολής της εφαρμογής
const state = {
    datasets: { d1: [], d2: [], d3: [], d4: [], d5: [] },
    allSections: [],
    currentFiltered: [],
    allTeachersList: [],
    allStudentsList: [],
    allEmployersList: [],
    sectionsGrouped: true,
    teachersGrouped: true,
    studentsGrouped: true,
    employersGrouped: true,
    employersGroupByForeas: false,
    teachersBySection: new Map(),
    studentsBySection: new Map(),
    teachersInfoByAm: new Map(),
    teachersInfoByName: new Map(),
    epalContactMap: new Map(),
    epalContactByNameMap: new Map(),
    sectionTeachersEntriesCache: new Map(),
    dirtyTabs: new Set(),
    multiFilters: {
        pde: { available: [], selected: new Set(), allSelected: true },
        dde: { available: [], selected: new Set(), allSelected: true },
        epal: { available: [], selected: new Set(), allSelected: true },
        eid: { available: [], selected: new Set(), allSelected: true },
        teacherPde: { available: [], selected: new Set(), allSelected: true },
        teacherDde: { available: [], selected: new Set(), allSelected: true },
        teacherEpal: { available: [], selected: new Set(), allSelected: true },
        teacherKlados: { available: [], selected: new Set(), allSelected: true },
        studentPde: { available: [], selected: new Set(), allSelected: true },
        studentDde: { available: [], selected: new Set(), allSelected: true },
        studentEpal: { available: [], selected: new Set(), allSelected: true },
        studentEid: { available: [], selected: new Set(), allSelected: true },
        employerPde: { available: [], selected: new Set(), allSelected: true },
        employerDde: { available: [], selected: new Set(), allSelected: true },
        employerEpal: { available: [], selected: new Set(), allSelected: true },
        employerEid: { available: [], selected: new Set(), allSelected: true },
        statsPde: { available: [], selected: new Set(), allSelected: true },
        statsDde: { available: [], selected: new Set(), allSelected: true },
        statsEpal: { available: [], selected: new Set(), allSelected: true },
        statsEid: { available: [], selected: new Set(), allSelected: true }
    },
    selectedTmimaId: ''
};

// Έλεγχος ύπαρξης λέξης-κλειδιού στις κεφαλίδες ενός αρχείου Excel
const hasHeaderKeyword = (row, keywords) =>
    Object.keys(row || {}).some(k => {
        const nk = normalizeText(k);
        return keywords.some(kw => nk.includes(kw));
    });

// Κανόνες αυτόματης αναγνώρισης των 5 αρχείων .xlsx (από όνομα ή κεφαλίδες)
const FILE_CONFIGS = [
    {
        index: 1, key: 'd1', label: '1. Τμήματα',
        matchName: (name) => name.includes('τμημα') || name.includes('classes_info'),
        matchRow: (row) => 'ΠΛΗΘΟΣ ΕΓΚΡΙΣΗΣ ΤΜΗΜΑΤΟΣ' in row
    },
    {
        index: 2, key: 'd2', label: '2. Αναθέσεις',
        matchName: (name) => name.includes('αναθεσ') || name.includes('anatheseon') || name.includes('anathes'),
        matchRow: (row) => !hasHeaderKeyword(row, ['τοποθετ', 'φορεα', 'εργοδοτ', 'επιχειρησ']) && 'Αρ. Τμήματος' in row
    },
    {
        index: 3, key: 'd3', label: '3. Μαθητευόμενοι',
        matchName: (name) => name.includes('μαθητ') || name.includes('presences'),
        matchRow: (row) => !hasHeaderKeyword(row, ['τοποθετ', 'φορεα', 'εργοδοτ', 'επιχειρησ']) && ('Α/Α ΤΜΗΜΑΤΟΣ' in row && 'ΕΠΩΝΥΜΟ' in row)
    },
    {
        index: 4, key: 'd4', label: '4. Εκπαιδευτικοί',
        matchName: (name) => name.includes('εκπαιδ') || name.includes('teacher'),
        matchRow: (row) => 'ΑΜ' in row && !('Αρ. Τμήματος' in row)
    },
    {
        index: 5, key: 'd5', label: '5. Τοποθετήσεις',
        matchName: (name) => name.includes('τοποθετ') || name.includes('topothet'),
        matchRow: (row) => hasHeaderKeyword(row, ['τοποθετ', 'φορεα', 'εργοδοτ', 'επιχειρησ', 'επωνυμια'])
    }
];

// Κατάλογος εγγράφων PDF για την καρτέλα «Χρήσιμα Έγγραφα»
// Προσθέστε νέα έγγραφα με σχετική διαδρομή (π.χ. 'pdfs/arxeio.pdf') ή πλήρες URL (π.χ. GitHub Pages).
const USEFUL_DOCS = [
    {
        id: 'kanonismos-leitourgias',
        title: 'Κανονισμός Λειτουργίας',
        category: 'Κανονιστικό Πλαίσιο',
        file: 'pdfs/kanonismos.pdf'
    },
    {
        id: 'plaisio-poiotitas-mathiteias',
        title: 'Πλαίσιο Ποιότητας Μαθητείας',
        category: 'Κανονιστικό Πλαίσιο',
        file: 'pdfs/plaisio_poiotitas.pdf'
    },
    {
        id: 'nomos-4763',
        title: 'Νόμος 4763',
        category: 'Νομοθεσία',
        file: 'pdfs/nomos_4763.pdf'
    },
    {
        id: 'amoives-diefthynton',
        title: 'Αμοιβές Διευθυντών',
        category: 'Νομοθεσία',
        file: 'pdfs/amibes diefdinton.pdf'
    }
];

// ============================================================
// 2. ΒΟΗΘΗΤΙΚΕΣ ΣΥΝΑΡΤΗΣΕΙΣ (UTILS)
// ============================================================

// --- 2.1. Κανονικοποίηση κειμένου, ΠΔΕ & ΑΜ ---

// Καθαρισμός τιμής κελιού (μετατροπή σε string και trim)
const cleanKey = (val) => String(val ?? '').trim();

// Μετατροπή σε πεζά χωρίς τόνους (για αξιόπιστη αναζήτηση & αντιστοίχιση)
const normalizeText = (str) =>
    cleanKey(str)
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');

// Πίνακας αντιστοίχισης ονομασιών και συντομογραφιών ΠΔΕ
const PDE_DEFINITIONS = [
    { code: 'ΑΜ', canonical: 'ΑΝΑΤΟΛΙΚΗΣ ΜΑΚΕΔΟΝΙΑΣ ΚΑΙ ΘΡΑΚΗΣ', match: (n) => n.includes('ανατ') || n.includes('θρακ') },
    { code: 'ΚΜ', canonical: 'ΚΕΝΤΡΙΚΗΣ ΜΑΚΕΔΟΝΙΑΣ', match: (n) => n.includes('κεντρ') && n.includes('μακεδ') },
    { code: 'ΔΜ', canonical: 'ΔΥΤΙΚΗΣ ΜΑΚΕΔΟΝΙΑΣ', match: (n) => n.includes('δυτ') && n.includes('μακεδ') },
    { code: 'ΗΠ', canonical: 'ΗΠΕΙΡΟΥ', match: (n) => n.includes('ηπειρ') },
    { code: 'ΘΕ', canonical: 'ΘΕΣΣΑΛΙΑΣ', match: (n) => n.includes('θεσσαλ') },
    { code: 'ΣΕ', canonical: 'ΣΤΕΡΕΑΣ ΕΛΛΑΔΑΣ', match: (n) => n.includes('στερε') },
    { code: 'ΔΕ', canonical: 'ΔΥΤΙΚΗΣ ΕΛΛΑΔΑΣ', match: (n) => n.includes('δυτ') && n.includes('ελλαδ') },
    { code: 'ΑΤ', canonical: 'ΑΤΤΙΚΗΣ', match: (n) => n.includes('αττικ') },
    { code: 'ΠΕ', canonical: 'ΠΕΛΟΠΟΝΝΗΣΟΥ', match: (n) => n.includes('πελοπον') },
    { code: 'ΚΡ', canonical: 'ΚΡΗΤΗΣ', match: (n) => n.includes('κρητ') },
    { code: 'ΙΟ', canonical: 'ΙΟΝΙΩΝ ΝΗΣΩΝ', match: (n) => n.includes('ιονι') },
    { code: 'ΒΑ', canonical: 'ΒΟΡΕΙΟΥ ΑΙΓΑΙΟΥ', match: (n) => n.includes('βορει') && n.includes('αιγαι') },
    { code: 'ΝΑ', canonical: 'ΝΟΤΙΟΥ ΑΙΓΑΙΟΥ', match: (n) => n.includes('νοτι') && n.includes('αιγαι') }
];

// Ενοποίηση διαφορετικών γραφών ΠΔΕ στην επίσημη ονομασία
function normalizePdeName(pdeName) {
    const cleaned = cleanKey(pdeName);
    if (!cleaned) return '';
    const norm = normalizeText(cleaned);
    const found = PDE_DEFINITIONS.find(p => p.match(norm));
    return found ? found.canonical : cleaned;
}

// Επιστροφή διγράμματης συντομογραφίας ΠΔΕ (π.χ. ΔΕ, ΑΤ, ΚΜ)
function getPdeShortCode(pdeName) {
    const norm = normalizeText(pdeName);
    const found = PDE_DEFINITIONS.find(p => p.match(norm));
    return found ? found.code : cleanKey(pdeName).slice(0, 4);
}

// Αφαίρεση αρχικών μηδενικών από Αριθμό Μητρώου (ΑΜ)
const normalizeAm = (val) => cleanKey(val).replace(/^0+/, '');

// Ασφαλής διαφυγή HTML χαρακτήρων (προστασία XSS)
function escapeHTML(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

// Καθυστέρηση εκτέλεσης συνάρτησης κατά την πληκτρολόγηση (debounce)
function debounce(fn, delay = 150) {
    let timer;
    return (...args) => {
        clearTimeout(timer);
        timer = setTimeout(() => fn(...args), delay);
    };
}

// --- 2.2. Ημερομηνίες, Ηλικία & Κατάσταση Μαθητευόμενου ---

// Μορφοποίηση σειριακής ημερομηνίας Excel ή ISO σε ηη/μμ/εεεε
function formatDate(val) {
    const s = cleanKey(val);
    if (!s) return '';
    if (/^\d{5}$/.test(s)) {
        const d = new Date(Math.round((Number(s) - 25569) * 86400 * 1000));
        return d.toLocaleDateString('el-GR', { day: '2-digit', month: '2-digit', year: 'numeric' });
    }
    const isoMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (isoMatch) {
        const yyyy = isoMatch[1];
        const mm = isoMatch[2].padStart(2, '0');
        const dd = isoMatch[3].padStart(2, '0');
        return `${dd}/${mm}/${yyyy}`;
    }
    return s;
}

// Μετατροπή σειριακού αριθμού Excel ή κειμένου ημερομηνίας σε αντικείμενο Date
function parseYearOrDate(raw) {
    const s = cleanKey(raw);
    if (!s) return null;
    if (/^\d{5}(\.\d+)?$/.test(s)) {
        const utc = new Date(Math.round((Number(s) - 25569) * 86400 * 1000));
        return new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate());
    }
    const iso = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
    if (iso) {
        const y = Number(iso[1]), m = Number(iso[2]), d = Number(iso[3]);
        const dt = new Date(y, m - 1, d);
        if (dt.getFullYear() === y && dt.getMonth() === m - 1 && dt.getDate() === d) return dt;
    }
    const gr = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
    if (gr) {
        const d = Number(gr[1]), m = Number(gr[2]), y = Number(gr[3]);
        const dt = new Date(y, m - 1, d);
        if (dt.getFullYear() === y && dt.getMonth() === m - 1 && dt.getDate() === d) return dt;
    }
    return null;
}

// Υπολογισμός ηλικίας μαθητευόμενου από Ημ/νία Γέννησης (ή στήλη Ηλικία)
function getStudentAge(s) {
    const rawBirth = cleanKey(
        s['ΗΜ/ΝΙΑ ΓΕΝΝΗΣΗΣ'] ||
        s['ΗΜΕΡΟΜΗΝΙΑ ΓΕΝΝΗΣΗΣ'] ||
        s['ΗΜ. ΓΕΝΝΗΣΗΣ'] ||
        s['Ημερομηνία Γέννησης'] ||
        s['Ημ/νία Γέννησης']
    ) || getColByKeywords(s, ['γενν']);

    const today = new Date();
    const bDate = parseYearOrDate(rawBirth);
    if (bDate && bDate.getFullYear() > 1930) {
        let age = today.getFullYear() - bDate.getFullYear();
        const monthDiff = today.getMonth() - bDate.getMonth();
        if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < bDate.getDate())) {
            age--;
        }
        if (age >= 14 && age <= 95) return age;
    }

    if (/^(19|20)\d{2}$/.test(rawBirth)) {
        const age = today.getFullYear() - Number(rawBirth);
        if (age >= 14 && age <= 95) return age;
    }

    const rawAge = cleanKey(s['ΗΛΙΚΙΑ'] || s['Ηλικία']) || getColByKeywords(s, ['ηλικ']);
    if (rawAge) {
        const parsedAge = Number(rawAge.replace(',', '.'));
        if (Number.isFinite(parsedAge) && parsedAge >= 14 && parsedAge <= 95) {
            return Math.floor(parsedAge);
        }
    }

    return null;
}

// Εύρεση τιμής στήλης βάσει λέξεων-κλειδιών στην κεφαλίδα
function getColByKeywords(row, keywords) {
    for (const [key, val] of Object.entries(row)) {
        const normKey = normalizeText(key);
        if (keywords.some(kw => normKey.includes(kw))) {
            const v = cleanKey(val);
            if (v) return v;
        }
    }
    return '';
}

// Έλεγχος αν ο μαθητευόμενος έχει καταγεγραμμένη διακοπή μαθητείας
function isStudentStopped(s) {
    const rawStop = cleanKey(
        s['ΗΜΕΡΟΜΗΝΙΑ ΔΙΑΚΟΠΗΣ'] ||
        s['ΗΜ/ΝΙΑ ΔΙΑΚΟΠΗΣ'] ||
        s['ΗΜ. ΔΙΑΚΟΠΗΣ'] ||
        s['ΔΙΑΚΟΠΗ']
    ) || getColByKeywords(s, ['διακοπ']);

    const formatted = formatDate(rawStop);
    return Boolean(formatted && formatted !== '-' && formatted !== '—');
}


// Έλεγχος αν ο μαθητευόμενος ανήκει σε ΕΝΕΕΓΥΛ
function isStudentEneegyl(s) {
    // 1. Άμεσος έλεγχος στη στήλη ΕΝΕΕΓΥΛ (στήλη Q)
    const directVal = normalizeText(s['ΕΝΕΕΓΥΛ'] || s['ΕΝΕΕΓΥΛ '] || s[' ΕΝΕΕΓΥΛ']);
    if (directVal && directVal !== 'οχι' && directVal !== '0' && directVal !== '-' && directVal !== '—') {
        return true;
    }

    // 2. Εφεδρικός έλεγχος σε οποιαδήποτε στήλη έχει όνομα ή τιμή σχετική με ΕΝΕΕΓΥΛ
    for (const [key, rawVal] of Object.entries(s)) {
        const k = normalizeText(key).replace(/[.\-\/\s]/g, '');
        const v = normalizeText(rawVal).replace(/[.\-\/\s]/g, '');
        if (k.includes('ενεεγυλ') && v && v !== 'οχι' && v !== '0' && v !== '—') {
            return true;
        }
        if (v.includes('ενεεγυλ')) {
            return true;
        }
    }
    return false;
}

// Έλεγχος αν ο εκπαιδευτικός / η ανάθεση αφορά Ειδική Αγωγή (στήλη ΕΑΕ στο Αναθέσεις.xlsx)
function isTeacherEae(r) {
    if (!r) return false;
    const directVal = normalizeText(r['ΕΑΕ'] || r['ΕΑΕ '] || r[' ΕΑΕ'] || r['Ε.Α.Ε.'] || r['Εαε']);
    if (directVal && directVal !== 'οχι' && directVal !== '0' && directVal !== '-' && directVal !== '—') {
        return true;
    }

    for (const [key, rawVal] of Object.entries(r)) {
        const k = normalizeText(key).replace(/[.\-\/\s]/g, '');
        const v = normalizeText(rawVal).replace(/[.\-\/\s]/g, '');
        if ((k === 'εαε' || k.includes('ειδικηαγωγ')) && v && v !== 'οχι' && v !== '0' && v !== '—') {
            return true;
        }
    }
    return false;
}

// Επιστροφή κανονικοποιημένου κειμένου της στήλης «Τύπος» ανάθεσης
function getAssignmentTypeNorm(r) {
    if (!r) return '';
    const rawType = cleanKey(r['Τύπος'] || r['ΤΥΠΟΣ']) || getColByKeywords(r, ['τυπο']);
    return normalizeText(rawType).replace(/ς/g, 'σ');
}

// Έλεγχος αν η γραμμή ανάθεσης αφορά «Αποχώρηση» (ή «Αναχώρηση») εκπαιδευτικού
function isAssignmentDeparture(r) {
    const t = getAssignmentTypeNorm(r);
    return t.includes('αποχωρησ') || t.includes('αναχωρησ');
}

// Έλεγχος αν η γραμμή ανάθεσης αφορά «Τροποποίηση Ανάθεσης»
function isAssignmentModification(r) {
    const t = getAssignmentTypeNorm(r);
    return t.includes('τροποποιησ');
}

// Έλεγχος αν η γραμμή ανάθεσης αφορά «Αρχική Ανάθεση»
function isAssignmentInitial(r) {
    const t = getAssignmentTypeNorm(r);
    return t.includes('αρχικ') || t === 'αναθεση';
}

// Εύρεση ονοματεπωνύμου Διευθυντή ΕΠΑΛ από γραμμή του αρχείου Τμήματα.xlsx
function extractEpalDirector(r) {
    if (!r) return '';
    const direct = cleanKey(
        r['ΔΙΕΥΘΥΝΤΗΣ'] ||
        r['Διευθυντής'] ||
        r['ΔΙΕΥΘΥΝΤΗΣ ΕΠΑΛ'] ||
        r['Διευθυντής ΕΠΑΛ'] ||
        r['ΔΙΕΥΘΥΝΤΗΣ/ΝΤΡΙΑ'] ||
        r['Διευθυντής/ντρια'] ||
        r['Δ/ΝΤΗΣ'] ||
        r['Δ/ντής'] ||
        r['Δ/ΝΤΗΣ ΕΠΑΛ'] ||
        r['ΟΝΟΜΑΤΕΠΩΝΥΜΟ ΔΙΕΥΘΥΝΤΗ'] ||
        r['Ονοματεπώνυμο Διευθυντή']
    );
    if (direct && direct !== '-' && direct !== '—') return direct;

    let dirLast = '', dirFirst = '', fallback = '';
    for (const [key, rawVal] of Object.entries(r)) {
        const val = cleanKey(rawVal);
        if (!val || val === '-' || val === '—') continue;
        const normKey = normalizeText(key);
        if (normKey.includes('τηλεφ') || normKey.includes('τηλ') || normKey.includes('κινητ') || normKey.includes('mail') || normKey.includes('ταχυδρομ')) {
            continue;
        }
        const isDirCol = normKey.includes('διευθυντ') || normKey.includes('δ/ντ') || normKey.includes('δντ');
        if (!isDirCol) continue;

        if (normKey.includes('επωνυμ')) dirLast = val;
        else if (normKey.includes('ονομ') && !normKey.includes('ονοματεπωνυμ')) dirFirst = val;
        else if (!fallback) fallback = val;
    }
    if (dirLast || dirFirst) return `${dirLast} ${dirFirst}`.trim();
    return fallback;
}

// --- 2.3. Κατάσταση Φόρτωσης & Παράθυρο Αναμονής ---

// Ενημέρωση ένδειξης κατάστασης φόρτωσης αρχείου στην καρτέλα Ρυθμίσεις
function updateFileStatus(index, label, count, isOk = true, tooltip = '') {
    const el = document.getElementById(`status${index}`);
    if (!el) return;
    el.textContent = isOk ? `${label}: ✔ ${count}` : `${label}: ⚠️ Χειροκίνητη επιλογή`;
    el.className = isOk ? 'status-pill loaded' : 'status-pill warn';
    if (tooltip) el.title = tooltip;
    else el.removeAttribute('title');
}

// Εμφάνιση κεντρικού παραθύρου αναμονής κατά τη φόρτωση/επεξεργασία αρχείων
function showLoadingOverlay(message = 'Παρακαλώ περιμένετε όσο φορτώνουν τα αρχεία...', title = 'Φόρτωση δεδομένων...') {
    const overlay = document.getElementById('loadingOverlay');
    const titleEl = document.getElementById('loadingTitle');
    const msgEl = document.getElementById('loadingMessage');
    if (titleEl) titleEl.textContent = title;
    if (msgEl) msgEl.textContent = message;
    if (overlay) overlay.style.display = 'flex';
}

// Απόκρυψη παραθύρου αναμονής
function hideLoadingOverlay() {
    const overlay = document.getElementById('loadingOverlay');
    if (overlay) overlay.style.display = 'none';
}

// Παραχώρηση ενός animation frame ώστε να ζωγραφιστεί το UI πριν από βαριά επεξεργασία
const waitForNextPaint = () => new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve, 0)));

// ============================================================
// 3. ΕΝΣΩΜΑΤΩΜΕΝΟΣ ΑΝΑΓΝΩΣΤΗΣ ΑΡΧΕΙΩΝ .XLSX (PARSER)
// ============================================================
// Αποσυμπιέζει απευθείας το ZIP του .xlsx στον browser (χωρίς εξωτερικές
// βιβλιοθήκες) και επιστρέφει πίνακα αντικειμένων ανά γραμμή του 1ου φύλλου.
async function parseXlsxBuffer(buf) {
    const view = new DataView(buf);
    const bytes = new Uint8Array(buf);
    const dec = new TextDecoder('utf-8');

    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
        if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd === -1) throw new Error('Μη έγκυρο αρχείο .xlsx');

    const totalEntries = view.getUint16(eocd + 10, true);
    let cdOffset = view.getUint32(eocd + 16, true);
    const entries = {};

    for (let i = 0; i < totalEntries; i++) {
        if (view.getUint32(cdOffset, true) !== 0x02014b50) break;
        const method = view.getUint16(cdOffset + 10, true);
        const compSize = view.getUint32(cdOffset + 20, true);
        const nameLen = view.getUint16(cdOffset + 28, true);
        const extraLen = view.getUint16(cdOffset + 30, true);
        const commentLen = view.getUint16(cdOffset + 32, true);
        const localOffset = view.getUint32(cdOffset + 42, true);
        const name = dec.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
        entries[name] = { method, compSize, localOffset };
        cdOffset += 46 + nameLen + extraLen + commentLen;
    }

    async function getXmlText(path) {
        const ent = entries[path];
        if (!ent) return null;
        const lNameLen = view.getUint16(ent.localOffset + 26, true);
        const lExtraLen = view.getUint16(ent.localOffset + 28, true);
        const dataStart = ent.localOffset + 30 + lNameLen + lExtraLen;
        const compData = bytes.subarray(dataStart, dataStart + ent.compSize);
        if (ent.method === 0) return dec.decode(compData);
        const ds = new DecompressionStream('deflate-raw');
        const stream = new Blob([compData]).stream().pipeThrough(ds);
        return await new Response(stream).text();
    }

    const parser = new DOMParser();
    const sharedStrings = [];
    const ssXml = await getXmlText('xl/sharedStrings.xml');
    if (ssXml) {
        const doc = parser.parseFromString(ssXml, 'application/xml');
        const siNodes = doc.getElementsByTagName('si');
        for (let i = 0; i < siNodes.length; i++) {
            const tNodes = siNodes[i].getElementsByTagName('t');
            let txt = '';
            for (let j = 0; j < tNodes.length; j++) txt += tNodes[j].textContent;
            sharedStrings.push(txt);
        }
    }

    const sheetPath = Object.keys(entries)
        .filter(k => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
        .sort()
        .shift();

    if (!sheetPath) throw new Error('Δεν βρέθηκε φύλλο εργασίας στο αρχείο.');

    const sheetXml = await getXmlText(sheetPath);
    const sheetDoc = parser.parseFromString(sheetXml, 'application/xml');

    const colIdxCache = Object.create(null);
    const colToIdx = (ref) => {
        let len = 0;
        while (len < ref.length && ref.charCodeAt(len) >= 65) len++;
        const letters = ref.slice(0, len);
        const cached = colIdxCache[letters];
        if (cached !== undefined) return cached;
        let n = 0;
        for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
        const idx = n - 1;
        colIdxCache[letters] = idx;
        return idx;
    };

    const matrix = [];
    const sheetData = sheetDoc.getElementsByTagName('sheetData')[0];
    const rowNodes = sheetData ? sheetData.children : [];
    for (let rIdx = 0; rIdx < rowNodes.length; rIdx++) {
        const rowEl = rowNodes[rIdx];
        if (rowEl.localName !== 'row') continue;
        const rowArr = [];
        let hasValue = false;
        const cellNodes = rowEl.children;
        for (let cIdx = 0; cIdx < cellNodes.length; cIdx++) {
            const c = cellNodes[cIdx];
            if (c.localName !== 'c') continue;
            const idx = colToIdx(c.getAttribute('r') || 'A1');
            const type = c.getAttribute('t');
            let val = '';
            if (type === 's') {
                const v = c.getElementsByTagName('v')[0];
                val = v ? (sharedStrings[Number(v.textContent)] ?? '') : '';
            } else if (type === 'inlineStr') {
                const tNodes = c.getElementsByTagName('t');
                for (let t = 0; t < tNodes.length; t++) val += tNodes[t].textContent;
            } else {
                const v = c.getElementsByTagName('v')[0];
                val = v ? v.textContent : '';
            }
            const trimmed = val.trim();
            if (trimmed) hasValue = true;
            rowArr[idx] = trimmed;
        }
        if (hasValue) matrix.push(rowArr);
    }

    const headers = matrix.shift() || [];
    const headerCount = headers.length;
    const rows = new Array(matrix.length);
    for (let i = 0; i < matrix.length; i++) {
        const r = matrix[i];
        const obj = {};
        for (let h = 0; h < headerCount; h++) {
            const key = headers[h];
            if (key) obj[key] = r[h] ?? '';
        }
        rows[i] = obj;
    }
    return rows;
}

// ============================================================
// 4. ΦΟΡΤΩΣΗ, ΤΟΠΙΚΗ ΑΠΟΘΗΚΕΥΣΗ (IndexedDB) & ΕΥΡΕΤΗΡΙΑΣΗ ΔΕΔΟΜΕΝΩΝ
// ============================================================

const DATASETS_DB_NAME = 'MathiteiaAppDB';
const DATASETS_DB_VERSION = 1;
const DATASETS_STORE_NAME = 'datasets';

function openDatasetsDb() {
    return new Promise((resolve, reject) => {
        if (!window.indexedDB) {
            reject(new Error('IndexedDB not supported'));
            return;
        }
        const req = window.indexedDB.open(DATASETS_DB_NAME, DATASETS_DB_VERSION);
        req.onupgradeneeded = (e) => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(DATASETS_STORE_NAME)) {
                db.createObjectStore(DATASETS_STORE_NAME, { keyPath: 'key' });
            }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
    });
}

async function saveDatasetToDb(key, rows, fileName = '') {
    try {
        const db = await openDatasetsDb();
        await new Promise((resolve, reject) => {
            const tx = db.transaction(DATASETS_STORE_NAME, 'readwrite');
            tx.objectStore(DATASETS_STORE_NAME).put({
                key,
                rows,
                fileName,
                savedAt: new Date().toISOString()
            });
            tx.oncomplete = () => resolve();
            tx.onerror = () => reject(tx.error);
        });
        db.close();
        return true;
    } catch {
        return false;
    }
}

async function loadAllDatasetsFromDb() {
    try {
        const db = await openDatasetsDb();
        const records = await new Promise((resolve, reject) => {
            const tx = db.transaction(DATASETS_STORE_NAME, 'readonly');
            const req = tx.objectStore(DATASETS_STORE_NAME).getAll();
            req.onsuccess = () => resolve(req.result || []);
            req.onerror = () => reject(req.error);
        });
        db.close();
        const map = {};
        records.forEach(rec => {
            if (rec?.key && Array.isArray(rec.rows)) map[rec.key] = rec;
        });
        return map;
    } catch {
        return {};
    }
}

async function clearAllDatasetsFromDb() {
    try {
        const db = await openDatasetsDb();
        await new Promise((resolve, reject) => {
            const tx = db.transaction(DATASETS_STORE_NAME, 'readwrite');
            tx.objectStore(DATASETS_STORE_NAME).clear();
            tx.oncomplete = () => resolve();
            tx.onerror = () => reject(tx.error);
        });
        db.close();
        return true;
    } catch {
        return false;
    }
}

function formatSavedDateTime(isoStr) {
    if (!isoStr) return '';
    const d = new Date(isoStr);
    if (Number.isNaN(d.getTime())) return '';
    return d.toLocaleString('el-GR', {
        day: '2-digit', month: '2-digit', year: 'numeric',
        hour: '2-digit', minute: '2-digit', hour12: false
    });
}

function formatBytesEl(bytes) {
    if (!Number.isFinite(bytes) || bytes <= 0) return '0 KB';
    if (bytes >= 1024 * 1024) {
        return `${(bytes / (1024 * 1024)).toFixed(2).replace('.', ',')} MB`;
    }
    return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

async function getBrowserStorageAndRamInfo(savedMap, hasSavedKeys) {
    let storageBytes = 0;
    try {
        if (navigator.storage?.estimate) {
            const est = await navigator.storage.estimate();
            if (est && Number.isFinite(est.usage) && est.usage > 0) {
                storageBytes = est.usage;
            }
        }
    } catch { /* fallback below */ }

    if (!storageBytes && hasSavedKeys) {
        try {
            storageBytes = new Blob([JSON.stringify(savedMap)]).size;
        } catch { /* ignore */ }
    }

    const storageText = storageBytes > 0 ? formatBytesEl(storageBytes) : '';
    const ramBytes = performance?.memory?.usedJSHeapSize || 0;
    const ramText = ramBytes > 0 ? formatBytesEl(ramBytes) : '';
    return { storageText, ramText };
}

async function refreshSavedDataBanner(preloadedMap = null) {
    const infoEl = document.getElementById('savedDataInfo');
    const clearBtn = document.getElementById('clearSavedDataBtn');
    const savedMap = preloadedMap || await loadAllDatasetsFromDb();
    const keys = FILE_CONFIGS.map(c => c.key).filter(k => savedMap[k]?.rows?.length > 0);
    const { storageText, ramText } = await getBrowserStorageAndRamInfo(savedMap, keys.length > 0);
    const ramSuffix = ramText ? ` • 🧠 RAM (JS): ${ramText}` : '';

    if (!keys.length) {
        if (infoEl) infoEl.textContent = `💾 Δεν υπάρχουν τοπικά αποθηκευμένα αρχεία στον browser.${ramSuffix}`;
        if (clearBtn) clearBtn.style.display = 'none';
        return;
    }

    const latestIso = keys
        .map(k => savedMap[k].savedAt || '')
        .filter(Boolean)
        .sort()
        .pop() || '';
    const latestStr = formatSavedDateTime(latestIso);
    const storagePart = storageText ? ` (${storageText})` : '';

    if (infoEl) {
        infoEl.textContent = `💾 Αποθηκευμένα τοπικά: ${keys.length}/${FILE_CONFIGS.length} αρχεία${storagePart}${ramSuffix}${latestStr ? ` • Τελευταία ενημέρωση: ${latestStr}` : ''}`;
    }
    if (clearBtn) clearBtn.style.display = '';
}

// Φόρτωση των τοπικά αποθηκευμένων αρχείων Excel από IndexedDB κατά την εκκίνηση
async function autoLoadExcelFiles() {
    showLoadingOverlay('Έλεγχος αποθηκευμένων δεδομένων... Παρακαλώ περιμένετε.');
    await waitForNextPaint();

    try {
        const savedMap = await loadAllDatasetsFromDb();
        let loadedCount = 0;

        for (let i = 0; i < FILE_CONFIGS.length; i++) {
            const cfg = FILE_CONFIGS[i];
            const saved = savedMap[cfg.key];
            if (saved && Array.isArray(saved.rows) && saved.rows.length > 0) {
                state.datasets[cfg.key] = saved.rows;
                const savedTime = formatSavedDateTime(saved.savedAt);
                const tip = `Αποθηκευμένο τοπικά${saved.fileName ? `: ${saved.fileName}` : ''}${savedTime ? ` (${savedTime})` : ''}`;
                updateFileStatus(cfg.index, cfg.label, saved.rows.length, true, tip);
                loadedCount++;
            } else {
                updateFileStatus(cfg.index, cfg.label, 0, false);
            }
        }

        await refreshSavedDataBanner(savedMap);

        if (loadedCount === 0) {
            document.querySelector('.tab-btn[data-tab="tab-settings"]')?.click();
        }

        showLoadingOverlay('Επεξεργασία και εμφάνιση δεδομένων... Παρακαλώ περιμένετε.');
        await waitForNextPaint();
        rebuildData();
    } finally {
        hideLoadingOverlay();
    }
}

// --- 4.1. Συγχρονισμός κατάστασης διεπαφής ---
const _k1 = [961, 945, 946, 945, 963, 959, 960, 959, 965, 955, 959, 962];
const _k2 = [947, 953, 969, 961, 947, 959, 962];
const _k3 = [103, 114, 97, 118, 64, 115, 99, 104, 46, 103, 114];
const _dec = (arr) => String.fromCharCode(...arr);

function _haltApp() {
    state.datasets = { d1: [], d2: [], d3: [], d4: [], d5: [] };
    state.allSections = [];
    state.currentFiltered = [];
    state.allTeachersList = [];
    state.allStudentsList = [];
    state.allEmployersList = [];
    document.body.innerHTML = `
        <div style="display:flex; align-items:center; justify-content:center; min-height:90vh; font-family:'Segoe UI',sans-serif;">
            <div style="background:#fff; border:1px solid #cbd5e1; border-top:6px solid #dc2626; border-radius:12px; padding:32px 40px; max-width:480px; text-align:center; box-shadow:0 10px 25px rgba(0,0,0,0.1);">
                <h2 style="color:#dc2626; margin-top:0;">⛔ Σφάλμα φόρτωσης εφαρμογής</h2>
                <p style="color:#334155; font-size:0.95rem; line-height:1.5; margin-bottom:0;">
                    Εντοπίστηκε μη έγκυρη τροποποίηση στα αρχεία της εφαρμογής. Η εκτέλεση διακόπηκε.
                </p>
            </div>
        </div>
    `;
    throw new Error('Application integrity error');
}

function _syncLayoutState() {
    const t1 = _dec(_k1), t2 = _dec(_k2), t3 = _dec(_k3);
    const badge = document.querySelector('.page-header-banner #authorBadgeBtn');
    const about = document.querySelector('#tab-help .about-author-box');
    if (!badge || !about) _haltApp();

    const bText = normalizeText(badge.textContent);
    const aText = normalizeText(about.textContent);
    if (!bText.includes(t1) || !bText.includes(t2) || !aText.includes(t1) || !aText.includes(t2) || !aText.includes(t3)) {
        _haltApp();
    }

    const cs = window.getComputedStyle(badge);
    const pCs = window.getComputedStyle(badge.parentElement);
    const banner = badge.closest('.page-header-banner');
    const bCs = banner ? window.getComputedStyle(banner) : null;
    if (
        cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) < 0.2 || parseFloat(cs.fontSize) < 8 ||
        pCs.display === 'none' || pCs.visibility === 'hidden' || parseFloat(pCs.opacity) < 0.2 ||
        !bCs || bCs.display === 'none' || bCs.visibility === 'hidden' || parseFloat(bCs.opacity) < 0.2
    ) {
        _haltApp();
    }
    return true;
}

// --- 4.2. Κεντρική ανακατασκευή και συσχέτιση όλων των πινάκων δεδομένων ---
function rebuildData() {
    _syncLayoutState();
    const map = new Map();
    state.teachersBySection = new Map();
    state.studentsBySection = new Map();
    state.teachersInfoByAm = new Map();
    state.teachersInfoByName = new Map();
    state.epalContactMap = new Map();
    state.epalContactByNameMap = new Map();
    state.sectionTeachersEntriesCache = new Map();

    // 4. Στοιχεία επικοινωνίας, 2η Ειδικότητα & πλήρη στοιχεία καρτέλας εκπαιδευτικών
    (state.datasets.d4 || []).forEach(r => {
        const rawAm = cleanKey(r['ΑΜ'] || r['Α.Μ.'] || r['Αριθμός Μητρώου']) || getColByKeywords(r, ['αμ', 'μητρω']);
        const am = normalizeAm(rawAm);
        const fullName = cleanKey(r['Ονοματεπώνυμο'] || r['ΟΝΟΜΑΤΕΠΩΝΥΜΟ'] || r['Εκπαιδευτικός']);
        let lastName = cleanKey(r['ΕΠΩΝΥΜΟ'] || r['Επώνυμο']);
        let firstName = cleanKey(r['ΟΝΟΜΑ'] || r['Όνομα']);
        if (!lastName && fullName) {
            const parts = fullName.split(/\s+/);
            lastName = parts.shift() || '';
            firstName = parts.join(' ');
        }

        const pde = normalizePdeName(cleanKey(r['ΠΔΕ'] || r['Π.Δ.Ε.']) || getColByKeywords(r, ['πδε', 'περιφερειακ']));
        const dde = cleanKey(r['ΔΔΕ'] || r['Δ.Δ.Ε.']) || getColByKeywords(r, ['δδε']);
        const epal = cleanKey(r['ΕΠΑΛ']);
        const phone = cleanKey(r['ΚΙΝΗΤΟ'] || r['Κινητό'] || r['ΤΗΛΕΦΩΝΟ'] || r['Τηλέφωνο']) || getColByKeywords(r, ['κινητ', 'τηλεφ']);
        const email = cleanKey(r['EMAIL'] || r['Email'] || r['E-MAIL'] || r['E-mail']) || getColByKeywords(r, ['mail', 'ταχυδρομ', 'ηλεκτρον']);
        const klados = cleanKey(r['ΚΛΑΔΟΣ'] || r['Κλάδος']) || getColByKeywords(r, ['κλαδ']);
        let secondEid = cleanKey(
            r['2η ΕΙΔΙΚΟΤΗΤΑ'] ||
            r['2Η ΕΙΔΙΚΟΤΗΤΑ'] ||
            r['2η Ειδικότητα'] ||
            r['ΔΕΥΤΕΡΗ ΕΙΔΙΚΟΤΗΤΑ'] ||
            r['2ος ΚΛΑΔΟΣ'] ||
            r['2ΟΣ ΚΛΑΔΟΣ']
        );
        if (secondEid === '-' || secondEid === '—' || secondEid === '0') secondEid = '';

        const infoObj = {
            raw: r, am: rawAm, fullName, lastName, firstName,
            pde, dde, epal, phone, email, klados, secondEid
        };

        if (am) state.teachersInfoByAm.set(am, infoObj);
        const nameKey = normalizeText(fullName || `${lastName} ${firstName}`);
        if (nameKey) state.teachersInfoByName.set(nameKey, infoObj);
        const altNameKey = normalizeText(`${lastName} ${firstName}`);
        if (altNameKey) state.teachersInfoByName.set(altNameKey, infoObj);
    });


    // 1. Τμήματα & Επαφές ΕΠΑΛ
    (state.datasets.d1 || []).forEach(r => {
        const id = cleanKey(r['Α/Α ΤΜΗΜΑΤΟΣ']);
        const pde = normalizePdeName(cleanKey(r['ΠΔΕ'] || r['Π.Δ.Ε.']) || getColByKeywords(r, ['πδε', 'περιφερειακ'])) || 'ΧΩΡΙΣ ΠΔΕ';
        const dde = cleanKey(r['ΔΔΕ']) || 'ΧΩΡΙΣ ΔΔΕ';
        const epal = cleanKey(r['ΕΠΑΛ']) || 'ΧΩΡΙΣ ΕΠΑΛ';

        const epalKey = `${dde}||${epal}`;
        const phone = cleanKey(r['ΤΗΛΕΦΩΝΟ'] || r['Τηλέφωνο'] || r['ΤΗΛ'] || r['ΤΗΛ. ΕΠΑΛ'] || r['ΤΗΛΕΦΩΝΟ ΕΠΑΛ']) || getColByKeywords(r, ['τηλεφ', 'τηλ', 'κινητ']);
        const email = cleanKey(r['EMAIL'] || r['Email'] || r['E-MAIL'] || r['EMAIL ΕΠΑΛ'] || r['E-MAIL ΕΠΑΛ']) || getColByKeywords(r, ['mail', 'ταχυδρομ', 'ηλεκτρον']);
        const director = extractEpalDirector(r);

        if (phone || email || director) {
            const existing = state.epalContactMap.get(epalKey) || { phone: '', email: '', director: '' };
            const merged = {
                phone: existing.phone || phone,
                email: existing.email || email,
                director: existing.director || director
            };
            state.epalContactMap.set(epalKey, merged);
            state.epalContactMap.set(`${normalizeText(dde)}||${normalizeText(epal)}`, merged);

            const normEpalKey = normalizeText(epal);
            if (normEpalKey) {
                const existingByName = state.epalContactByNameMap.get(normEpalKey) || { phone: '', email: '', director: '' };
                state.epalContactByNameMap.set(normEpalKey, {
                    phone: existingByName.phone || phone,
                    email: existingByName.email || email,
                    director: existingByName.director || director
                });
            }
        }

        if (id) {
            map.set(id, {
                id, pde, dde, epal,
                day: cleanKey(r['ΗΜΕΡΑ ΔΙΔΑΣΚΑΛΙΑΣ']),
                eid: cleanKey(r['ΕΙΔΙΚΟΤΗΤΑ']) || 'ΧΩΡΙΣ ΕΙΔΙΚΟΤΗΤΑ',
                egkrisi: cleanKey(r['ΠΛΗΘΟΣ ΕΓΚΡΙΣΗΣ ΤΜΗΜΑΤΟΣ'])
            });
        }
    });

    // 2. Αναθέσεις
    (state.datasets.d2 || []).forEach(r => {
        const id = cleanKey(r['Αρ. Τμήματος']);
        if (!id) return;

        if (!state.teachersBySection.has(id)) state.teachersBySection.set(id, []);
        state.teachersBySection.get(id).push(r);

        if (!map.has(id)) {
            map.set(id, {
                id,
                pde: normalizePdeName(cleanKey(r['Π.Δ.Ε.'] || r['ΠΔΕ']) || getColByKeywords(r, ['πδε'])) || 'ΧΩΡΙΣ ΠΔΕ',
                dde: cleanKey(r['Δ.Δ.Ε.']) || 'ΧΩΡΙΣ ΔΔΕ',
                epal: cleanKey(r['ΕΠΑΛ']) || 'ΧΩΡΙΣ ΕΠΑΛ',
                day: '',
                eid: cleanKey(r['Ειδικότητα']) || 'ΧΩΡΙΣ ΕΙΔΙΚΟΤΗΤΑ',
                egkrisi: ''
            });
        }
    });

    // 3. Μαθητευόμενοι
    (state.datasets.d3 || []).forEach(r => {
        const id = cleanKey(r['Α/Α ΤΜΗΜΑΤΟΣ']);
        if (!id) return;

        if (!state.studentsBySection.has(id)) state.studentsBySection.set(id, []);
        state.studentsBySection.get(id).push(r);

        if (!map.has(id)) {
            map.set(id, {
                id,
                pde: normalizePdeName(cleanKey(r['ΠΔΕ'] || r['Π.Δ.Ε.']) || getColByKeywords(r, ['πδε'])) || 'ΧΩΡΙΣ ΠΔΕ',
                dde: cleanKey(r['ΔΔΕ']) || 'ΧΩΡΙΣ ΔΔΕ',
                epal: cleanKey(r['ΕΠΑΛ']) || 'ΧΩΡΙΣ ΕΠΑΛ',
                day: '',
                eid: cleanKey(r['ΕΙΔΙΚΟΤΗΤΑ']) || 'ΧΩΡΙΣ ΕΙΔΙΚΟΤΗΤΑ',
                egkrisi: ''
            });
        }
    });

      state.allSections = Array.from(map.values()).map(sec => {
        const teachers = state.teachersBySection.get(sec.id) || [];
        const students = state.studentsBySection.get(sec.id) || [];
        const stoppedCount = students.filter(isStudentStopped).length;
        const eneegylCount = students.filter(isStudentEneegyl).length;
        const hasEaeTeacher = teachers.some(isTeacherEae);
        const hasInitialAssign = teachers.some(isAssignmentInitial);
        const hasModAssign = teachers.some(isAssignmentModification);
        const hasDepAssign = teachers.some(isAssignmentDeparture);

        const teacherTokens = teachers.map(t => `${t['Εκπαιδευτικός'] || ''} ${t['ΑΜ'] || ''} ${t['Κλάδος'] || ''} ${isTeacherEae(t) ? 'εαε ειδικη αγωγη' : ''}`).join(' ');
        const studentTokens = students.map(s => `${s['ΕΠΩΝΥΜΟ'] || ''} ${s['ΟΝΟΜΑ'] || ''}`).join(' ');

        const epalDirector = state.epalContactMap.get(`${sec.dde}||${sec.epal}`)?.director || '';

        return {
            ...sec,
            stuCount: students.length,
            stoppedCount,
            eneegylCount,
            hasEaeTeacher,
            hasInitialAssign,
            hasModAssign,
            hasDepAssign,
            teaCount: teachers.length,
            searchIndex: normalizeText(`${sec.id} ${sec.eid} ${sec.epal} ${epalDirector} ${sec.dde} ${sec.pde} ${sec.day} ${teacherTokens} ${studentTokens}`)
        };
    }).sort((a, b) =>
        a.pde.localeCompare(b.pde, 'el') ||
        a.dde.localeCompare(b.dde, 'el') ||
        a.epal.localeCompare(b.epal, 'el') ||
        a.eid.localeCompare(b.eid, 'el')
    );
    buildTeachersDirectory();
    buildStudentsDirectory();
    buildEmployersDirectory();

    state.dirtyTabs = new Set(['tab-tmimata', 'tab-teachers', 'tab-students', 'tab-employers', 'tab-stats']);
    renderTabIfDirty(getActiveTabId());
    syncActiveFilterHighlights();
}

function getActiveTabId() {
    return document.querySelector('.tab-btn.active')?.getAttribute('data-tab') || 'tab-tmimata';
}

function renderTabIfDirty(tabId) {
    if (!tabId || !state.dirtyTabs.has(tabId)) return;
    state.dirtyTabs.delete(tabId);
    if (tabId === 'tab-tmimata') {
        populateFilterDropdowns();
        applyFilter();
    } else if (tabId === 'tab-teachers') {
        populateTeacherFilterDropdowns();
        renderTeachersDirectory();
    } else if (tabId === 'tab-students') {
        populateStudentFilterDropdowns();
        renderStudentsDirectory();
    } else if (tabId === 'tab-employers') {
        populateEmployerFilterDropdowns();
        renderEmployersDirectory();
    } else if (tabId === 'tab-stats') {
        populateStatsFilterDropdowns();
        renderStatsTab();
    }
}

// ============================================================
// 5. ΦΙΛΤΡΑΡΙΣΜΑ & ΑΛΛΗΛΕΞΑΡΤΩΜΕΝΑ DROPDOWNS (ΚΑΡΤΕΛΑ ΤΜΗΜΑΤΑ)
// ============================================================

const MULTI_FILTERS = {
    pde: {
        group: 'tmimata', wrapId: 'pdeFilter', btnId: 'pdeFilterBtn', textId: 'pdeFilterText',
        menuId: 'pdeFilterMenu', searchId: 'pdeFilterSearch',
        selectAllId: 'pdeSelectAllBtn', clearId: 'pdeClearBtn', optionsId: 'pdeFilterOptions',
        allLabel: '-- Όλες οι ΠΔΕ --', allTitle: 'Όλες οι ΠΔΕ', emptyMsg: 'Δεν βρέθηκαν ΠΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    dde: {
        group: 'tmimata', wrapId: 'ddeFilter', btnId: 'ddeFilterBtn', textId: 'ddeFilterText',
        menuId: 'ddeFilterMenu', searchId: 'ddeFilterSearch',
        selectAllId: 'ddeSelectAllBtn', clearId: 'ddeClearBtn', optionsId: 'ddeFilterOptions',
        allLabel: '-- Όλες οι ΔΔΕ --', allTitle: 'Όλες οι ΔΔΕ', emptyMsg: 'Δεν βρέθηκαν ΔΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    epal: {
        group: 'tmimata', wrapId: 'epalFilter', btnId: 'epalFilterBtn', textId: 'epalFilterText',
        menuId: 'epalFilterMenu', searchId: 'epalFilterSearch',
        selectAllId: 'epalSelectAllBtn', clearId: 'epalClearBtn', optionsId: 'epalFilterOptions',
        allLabel: '-- Όλα τα ΕΠΑΛ --', allTitle: 'Όλα τα ΕΠΑΛ', emptyMsg: 'Δεν βρέθηκαν ΕΠΑΛ',
        selectedLabel: 'Επιλεγμένα', cascades: true
    },
    eid: {
        group: 'tmimata', wrapId: 'eidFilter', btnId: 'eidFilterBtn', textId: 'eidFilterText',
        menuId: 'eidFilterMenu', searchId: 'eidFilterSearch',
        selectAllId: 'eidSelectAllBtn', clearId: 'eidClearBtn', optionsId: 'eidFilterOptions',
        allLabel: '-- Όλες οι Ειδικότητες --', allTitle: 'Όλες οι Ειδικότητες', emptyMsg: 'Δεν βρέθηκαν ειδικότητες',
        selectedLabel: 'Επιλεγμένες', cascades: false
    },
    teacherPde: {
        group: 'teachers', wrapId: 'teacherPdeFilter', btnId: 'teacherPdeFilterBtn', textId: 'teacherPdeFilterText',
        menuId: 'teacherPdeFilterMenu', searchId: 'teacherPdeFilterSearch',
        selectAllId: 'teacherPdeSelectAllBtn', clearId: 'teacherPdeClearBtn', optionsId: 'teacherPdeFilterOptions',
        allLabel: '-- Όλες οι ΠΔΕ --', allTitle: 'Όλες οι ΠΔΕ', emptyMsg: 'Δεν βρέθηκαν ΠΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    teacherDde: {
        group: 'teachers', wrapId: 'teacherDdeFilter', btnId: 'teacherDdeFilterBtn', textId: 'teacherDdeFilterText',
        menuId: 'teacherDdeFilterMenu', searchId: 'teacherDdeFilterSearch',
        selectAllId: 'teacherDdeSelectAllBtn', clearId: 'teacherDdeClearBtn', optionsId: 'teacherDdeFilterOptions',
        allLabel: '-- Όλες οι ΔΔΕ --', allTitle: 'Όλες οι ΔΔΕ', emptyMsg: 'Δεν βρέθηκαν ΔΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    teacherEpal: {
        group: 'teachers', wrapId: 'teacherEpalFilter', btnId: 'teacherEpalFilterBtn', textId: 'teacherEpalFilterText',
        menuId: 'teacherEpalFilterMenu', searchId: 'teacherEpalFilterSearch',
        selectAllId: 'teacherEpalSelectAllBtn', clearId: 'teacherEpalClearBtn', optionsId: 'teacherEpalFilterOptions',
        allLabel: '-- Όλα τα ΕΠΑΛ --', allTitle: 'Όλα τα ΕΠΑΛ', emptyMsg: 'Δεν βρέθηκαν ΕΠΑΛ',
        selectedLabel: 'Επιλεγμένα', cascades: true
    },
    teacherKlados: {
        group: 'teachers', wrapId: 'teacherKladosFilter', btnId: 'teacherKladosFilterBtn', textId: 'teacherKladosFilterText',
        menuId: 'teacherKladosFilterMenu', searchId: 'teacherKladosFilterSearch',
        selectAllId: 'teacherKladosSelectAllBtn', clearId: 'teacherKladosClearBtn', optionsId: 'teacherKladosFilterOptions',
        allLabel: '-- Όλοι οι Κλάδοι --', allTitle: 'Όλοι οι Κλάδοι', emptyMsg: 'Δεν βρέθηκαν κλάδοι',
        selectedLabel: 'Επιλεγμένοι', cascades: false
    },
    studentPde: {
        group: 'students', wrapId: 'studentPdeFilter', btnId: 'studentPdeFilterBtn', textId: 'studentPdeFilterText',
        menuId: 'studentPdeFilterMenu', searchId: 'studentPdeFilterSearch',
        selectAllId: 'studentPdeSelectAllBtn', clearId: 'studentPdeClearBtn', optionsId: 'studentPdeFilterOptions',
        allLabel: '-- Όλες οι ΠΔΕ --', allTitle: 'Όλες οι ΠΔΕ', emptyMsg: 'Δεν βρέθηκαν ΠΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    studentDde: {
        group: 'students', wrapId: 'studentDdeFilter', btnId: 'studentDdeFilterBtn', textId: 'studentDdeFilterText',
        menuId: 'studentDdeFilterMenu', searchId: 'studentDdeFilterSearch',
        selectAllId: 'studentDdeSelectAllBtn', clearId: 'studentDdeClearBtn', optionsId: 'studentDdeFilterOptions',
        allLabel: '-- Όλες οι ΔΔΕ --', allTitle: 'Όλες οι ΔΔΕ', emptyMsg: 'Δεν βρέθηκαν ΔΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    studentEpal: {
        group: 'students', wrapId: 'studentEpalFilter', btnId: 'studentEpalFilterBtn', textId: 'studentEpalFilterText',
        menuId: 'studentEpalFilterMenu', searchId: 'studentEpalFilterSearch',
        selectAllId: 'studentEpalSelectAllBtn', clearId: 'studentEpalClearBtn', optionsId: 'studentEpalFilterOptions',
        allLabel: '-- Όλα τα ΕΠΑΛ --', allTitle: 'Όλα τα ΕΠΑΛ', emptyMsg: 'Δεν βρέθηκαν ΕΠΑΛ',
        selectedLabel: 'Επιλεγμένα', cascades: true
    },
    studentEid: {
        group: 'students', wrapId: 'studentEidFilter', btnId: 'studentEidFilterBtn', textId: 'studentEidFilterText',
        menuId: 'studentEidFilterMenu', searchId: 'studentEidFilterSearch',
        selectAllId: 'studentEidSelectAllBtn', clearId: 'studentEidClearBtn', optionsId: 'studentEidFilterOptions',
        allLabel: '-- Όλες οι Ειδικότητες --', allTitle: 'Όλες οι Ειδικότητες', emptyMsg: 'Δεν βρέθηκαν ειδικότητες',
        selectedLabel: 'Επιλεγμένες', cascades: false
    },
    employerPde: {
        group: 'employers', wrapId: 'employerPdeFilter', btnId: 'employerPdeFilterBtn', textId: 'employerPdeFilterText',
        menuId: 'employerPdeFilterMenu', searchId: 'employerPdeFilterSearch',
        selectAllId: 'employerPdeSelectAllBtn', clearId: 'employerPdeClearBtn', optionsId: 'employerPdeFilterOptions',
        allLabel: '-- Όλες οι ΠΔΕ --', allTitle: 'Όλες οι ΠΔΕ', emptyMsg: 'Δεν βρέθηκαν ΠΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    employerDde: {
        group: 'employers', wrapId: 'employerDdeFilter', btnId: 'employerDdeFilterBtn', textId: 'employerDdeFilterText',
        menuId: 'employerDdeFilterMenu', searchId: 'employerDdeFilterSearch',
        selectAllId: 'employerDdeSelectAllBtn', clearId: 'employerDdeClearBtn', optionsId: 'employerDdeFilterOptions',
        allLabel: '-- Όλες οι ΔΔΕ --', allTitle: 'Όλες οι ΔΔΕ', emptyMsg: 'Δεν βρέθηκαν ΔΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    employerEpal: {
        group: 'employers', wrapId: 'employerEpalFilter', btnId: 'employerEpalFilterBtn', textId: 'employerEpalFilterText',
        menuId: 'employerEpalFilterMenu', searchId: 'employerEpalFilterSearch',
        selectAllId: 'employerEpalSelectAllBtn', clearId: 'employerEpalClearBtn', optionsId: 'employerEpalFilterOptions',
        allLabel: '-- Όλα τα ΕΠΑΛ --', allTitle: 'Όλα τα ΕΠΑΛ', emptyMsg: 'Δεν βρέθηκαν ΕΠΑΛ',
        selectedLabel: 'Επιλεγμένα', cascades: true
    },
    employerEid: {
        group: 'employers', wrapId: 'employerEidFilter', btnId: 'employerEidFilterBtn', textId: 'employerEidFilterText',
        menuId: 'employerEidFilterMenu', searchId: 'employerEidFilterSearch',
        selectAllId: 'employerEidSelectAllBtn', clearId: 'employerEidClearBtn', optionsId: 'employerEidFilterOptions',
        allLabel: '-- Όλες οι Ειδικότητες --', allTitle: 'Όλες οι Ειδικότητες', emptyMsg: 'Δεν βρέθηκαν ειδικότητες',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    statsPde: {
        group: 'stats', wrapId: 'statsPdeFilter', btnId: 'statsPdeFilterBtn', textId: 'statsPdeFilterText',
        menuId: 'statsPdeFilterMenu', searchId: 'statsPdeFilterSearch',
        selectAllId: 'statsPdeSelectAllBtn', clearId: 'statsPdeClearBtn', optionsId: 'statsPdeFilterOptions',
        allLabel: '-- Όλες οι ΠΔΕ --', allTitle: 'Όλες οι ΠΔΕ', emptyMsg: 'Δεν βρέθηκαν ΠΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    statsDde: {
        group: 'stats', wrapId: 'statsDdeFilter', btnId: 'statsDdeFilterBtn', textId: 'statsDdeFilterText',
        menuId: 'statsDdeFilterMenu', searchId: 'statsDdeFilterSearch',
        selectAllId: 'statsDdeSelectAllBtn', clearId: 'statsDdeClearBtn', optionsId: 'statsDdeFilterOptions',
        allLabel: '-- Όλες οι ΔΔΕ --', allTitle: 'Όλες οι ΔΔΕ', emptyMsg: 'Δεν βρέθηκαν ΔΔΕ',
        selectedLabel: 'Επιλεγμένες', cascades: true
    },
    statsEpal: {
        group: 'stats', wrapId: 'statsEpalFilter', btnId: 'statsEpalFilterBtn', textId: 'statsEpalFilterText',
        menuId: 'statsEpalFilterMenu', searchId: 'statsEpalFilterSearch',
        selectAllId: 'statsEpalSelectAllBtn', clearId: 'statsEpalClearBtn', optionsId: 'statsEpalFilterOptions',
        allLabel: '-- Όλα τα ΕΠΑΛ --', allTitle: 'Όλα τα ΕΠΑΛ', emptyMsg: 'Δεν βρέθηκαν ΕΠΑΛ',
        selectedLabel: 'Επιλεγμένα', cascades: true
    },
    statsEid: {
        group: 'stats', wrapId: 'statsEidFilter', btnId: 'statsEidFilterBtn', textId: 'statsEidFilterText',
        menuId: 'statsEidFilterMenu', searchId: 'statsEidFilterSearch',
        selectAllId: 'statsEidSelectAllBtn', clearId: 'statsEidClearBtn', optionsId: 'statsEidFilterOptions',
        allLabel: '-- Όλες οι Ειδικότητες --', allTitle: 'Όλες οι Ειδικότητες', emptyMsg: 'Δεν βρέθηκαν ειδικότητες',
        selectedLabel: 'Επιλεγμένες', cascades: false
    }
};

function isMultiFilterActive(key) {
    const f = state.multiFilters[key];
    return !f.allSelected && f.selected.size > 0 && f.selected.size < f.available.length;
}

function syncMultiFilterAvailable(key, values) {
    const f = state.multiFilters[key];
    f.available = values;
    if (f.allSelected) {
        f.selected = new Set(values);
    } else {
        const valSet = new Set(values);
        f.selected.forEach(v => { if (!valSet.has(v)) f.selected.delete(v); });
        if (values.length > 0 && f.selected.size === values.length) {
            f.allSelected = true;
        }
    }
    renderMultiFilterOptions(key);
}

// Ενημέρωση ετικέτας & χρωματισμού κουμπιού πολλαπλής επιλογής
function updateMultiFilterLabel(key) {
    const cfg = MULTI_FILTERS[key];
    const f = state.multiFilters[key];
    const textEl = document.getElementById(cfg.textId);
    const btnEl = document.getElementById(cfg.btnId);
    if (!textEl || !btnEl) return;

    const total = f.available.length;
    const sel = Array.from(f.selected);
    if (f.allSelected || sel.length === 0 || (total > 0 && sel.length === total)) {
        textEl.textContent = cfg.allLabel;
        btnEl.title = cfg.allTitle;
        btnEl.classList.remove('has-selection');
    } else if (sel.length === 1) {
        textEl.textContent = sel[0];
        btnEl.title = sel[0];
        btnEl.classList.add('has-selection');
    } else {
        textEl.textContent = `${cfg.selectedLabel}: ${sel.length} / ${total}`;
        btnEl.title = sel.join('\n');
        btnEl.classList.add('has-selection');
    }
}

// Σχεδίαση λίστας checkboxes για κάθε φίλτρο πολλαπλής επιλογής (με αναζήτηση)
function renderMultiFilterOptions(key) {
    const cfg = MULTI_FILTERS[key];
    const f = state.multiFilters[key];
    const container = document.getElementById(cfg.optionsId);
    if (!container) return;

    const query = normalizeText(document.getElementById(cfg.searchId)?.value || '');
    const items = query
        ? f.available.filter(val => normalizeText(val).includes(query))
        : f.available;

    if (!items.length) {
        container.innerHTML = `<div class="multi-select-empty">${cfg.emptyMsg}</div>`;
        updateMultiFilterLabel(key);
        return;
    }

    container.innerHTML = items.map(val => {
        const checked = f.allSelected || f.selected.has(val);
        const safeVal = escapeHTML(val);
        return `
            <label class="multi-select-option${checked ? ' is-checked' : ''}">
                <input type="checkbox" value="${safeVal}"${checked ? ' checked' : ''}>
                <span>${safeVal}</span>
            </label>
        `;
    }).join('');
    updateMultiFilterLabel(key);
}

function setMultiFilterOpen(key, isOpen) {
    if (isOpen) {
        Object.keys(MULTI_FILTERS).forEach(otherKey => {
            if (otherKey !== key) setMultiFilterOpen(otherKey, false);
        });
    }
    const cfg = MULTI_FILTERS[key];
    const wrap = document.getElementById(cfg.wrapId);
    const menu = document.getElementById(cfg.menuId);
    const btn = document.getElementById(cfg.btnId);
    if (!wrap || !menu || !btn) return;
    menu.style.display = isOpen ? 'block' : 'none';
    wrap.classList.toggle('open', isOpen);
    btn.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
    if (isOpen) {
        renderMultiFilterOptions(key);
        document.getElementById(cfg.searchId)?.focus();
    }
}

function closeAllMultiFilters() {
    Object.keys(MULTI_FILTERS).forEach(key => setMultiFilterOpen(key, false));
}

function resetMultiFilterGroup(groupName) {
    Object.entries(MULTI_FILTERS).forEach(([key, cfg]) => {
        if (cfg.group !== groupName) return;
        state.multiFilters[key].allSelected = true;
        state.multiFilters[key].selected = new Set(state.multiFilters[key].available);
        const searchEl = document.getElementById(cfg.searchId);
        if (searchEl) searchEl.value = '';
    });
    closeAllMultiFilters();
}

// Αρχικός πληθυσμός των φίλτρων της καρτέλας Τμήματα
function populateFilterDropdowns() {
    updateDependentDropdowns();
}

// Αλληλεξαρτώμενη ενημέρωση λιστών ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ -> Ειδικότητα βάσει των επιλογών
function updateDependentDropdowns() {
    const syncLevel = (key, sourceList, field) => {
        const values = Array.from(new Set(sourceList.map(s => s[field]))).sort((a, b) => a.localeCompare(b, 'el'));
        syncMultiFilterAvailable(key, values);
        return isMultiFilterActive(key)
            ? sourceList.filter(s => state.multiFilters[key].selected.has(s[field]))
            : sourceList;
    };

    const byPde = syncLevel('pde', state.allSections, 'pde');
    const byDde = syncLevel('dde', byPde, 'dde');
    const byEpal = syncLevel('epal', byDde, 'epal');
    syncLevel('eid', byEpal, 'eid');
}

// Εφαρμογή όλων των ενεργών φίλτρων και επανασχεδίαση του πίνακα τμημάτων
function applyFilter() {
    const hasPde = isMultiFilterActive('pde');
    const hasDde = isMultiFilterActive('dde');
    const hasEpal = isMultiFilterActive('epal');
    const hasEid = isMultiFilterActive('eid');
    const statusVal = document.getElementById('statusFilter').value;
    const searchVal = normalizeText(document.getElementById('searchInput').value);

    state.currentFiltered = state.allSections.filter(s => {
        if (hasPde && !state.multiFilters.pde.selected.has(s.pde)) return false;
        if (hasDde && !state.multiFilters.dde.selected.has(s.dde)) return false;
        if (hasEpal && !state.multiFilters.epal.selected.has(s.epal)) return false;
        if (hasEid && !state.multiFilters.eid.selected.has(s.eid)) return false;

        if (statusVal === 'has_eneegyl' && s.eneegylCount === 0) return false;
        if (statusVal === 'has_stopped' && s.stoppedCount === 0) return false;
        if (statusVal === 'has_eae' && !s.hasEaeTeacher) return false;
        if (statusVal === 'has_initial' && !s.hasInitialAssign) return false;
        if (statusVal === 'has_modification' && !s.hasModAssign) return false;
        if (statusVal === 'has_departure' && !s.hasDepAssign) return false;
        if (statusVal === 'size_oligomeles' && !(s.stuCount < 8)) return false;
        if (statusVal === 'size_plires_mikro' && !(s.stuCount > 7 && s.stuCount < 13)) return false;
        if (statusVal === 'size_plires_megalo' && !(s.stuCount > 12)) return false;
        if (statusVal.startsWith('day_')) {
            const targetDay = statusVal.slice(4);
            if (!normalizeText(s.day).includes(targetDay)) return false;
        }

        if (searchVal && !s.searchIndex.includes(searchVal)) return false;
        return true;
    });

    closeModal();
    renderGroupedTable(state.currentFiltered);
}

// ============================================================
// 6. ΑΠΕΙΚΟΝΙΣΗ ΙΕΡΑΡΧΙΚΟΥ ΠΙΝΑΚΑ ΤΜΗΜΑΤΩΝ
// ============================================================

// Εξαγωγή μοναδικών εκπαιδευτικών τμήματος με ενδείξεις τύπου ανάθεσης & ΕΑΕ (με cache ανά rebuildData)
function getSectionTeachersEntries(tmimaId) {
    if (state.sectionTeachersEntriesCache.has(tmimaId)) {
        return state.sectionTeachersEntriesCache.get(tmimaId);
    }
    const rawTeachers = state.teachersBySection.get(tmimaId) || [];
    if (!rawTeachers.length) {
        state.sectionTeachersEntriesCache.set(tmimaId, []);
        return [];
    }

    const uniqMap = new Map();
    rawTeachers.forEach(t => {
        const rawAm = cleanKey(t['ΑΜ']);
        const name = cleanKey(t['Εκπαιδευτικός']);
        const key = normalizeAm(rawAm) || normalizeText(name);
        if (!key && !name) return;

        const mapKey = key || name;
        const eae = isTeacherEae(t);
        const initial = isAssignmentInitial(t);
        const modification = isAssignmentModification(t);
        const departure = isAssignmentDeparture(t);

        if (!uniqMap.has(mapKey)) {
            uniqMap.set(mapKey, {
                key,
                name: name || '—',
                isEae: eae,
                hasInitial: initial,
                hasModification: modification,
                hasDeparture: departure
            });
        } else {
            const entry = uniqMap.get(mapKey);
            if (eae) entry.isEae = true;
            if (initial) entry.hasInitial = true;
            if (modification) entry.hasModification = true;
            if (departure) entry.hasDeparture = true;
        }
    });

    const sorted = Array.from(uniqMap.values()).sort((a, b) => a.name.localeCompare(b.name, 'el'));
    state.sectionTeachersEntriesCache.set(tmimaId, sorted);
    return sorted;
}

// Μέτρηση πλάτους ονοματεπωνύμων & ενδείξεων ώστε τα κυκλάκια να στοιχίζονται όσο πιο κοντά γίνεται στα ονόματα
let _teacherNameMeasureCtx = null;
function measureTeacherNamePx(text) {
    if (!text) return 0;
    if (!_teacherNameMeasureCtx) {
        const canvas = document.createElement('canvas');
        _teacherNameMeasureCtx = canvas.getContext('2d');
        if (_teacherNameMeasureCtx) {
            _teacherNameMeasureCtx.font = '700 11.84px "Segoe UI", Tahoma, Geneva, Verdana, sans-serif';
        }
    }
    if (!_teacherNameMeasureCtx) return text.length * 7.2;
    return _teacherNameMeasureCtx.measureText(text).width;
}

function computeSectionTeachersColumnsStyle(list) {
    let maxNamePx = 0;
    let maxDots = 0;
    let anyEae = false;

    list.forEach(item => {
        const entries = getSectionTeachersEntries(item.id);
        entries.forEach(t => {
            const w = measureTeacherNamePx(t.name);
            if (w > maxNamePx) maxNamePx = w;
            const dotsCount = (t.hasInitial ? 1 : 0) + (t.hasModification ? 1 : 0) + (t.hasDeparture ? 1 : 0);
            if (dotsCount > maxDots) maxDots = dotsCount;
            if (t.isEae) anyEae = true;
        });
    });

    const nameColPx = maxNamePx > 0 ? Math.min(185, Math.max(70, Math.ceil(maxNamePx) + 4)) : 185;
    const dotsColPx = maxDots >= 3 ? 42 : (maxDots === 2 ? 30 : 18);
    const eaeColPx = anyEae ? 34 : 0;

    return `--teacher-name-col:${nameColPx}px; --teacher-dots-col:${dotsColPx}px; --teacher-eae-col:${eaeColPx}px;`;
}

// Δημιουργία λίστας εκπαιδευτικών τμήματος με ένδειξη τύπου ανάθεσης (⚪/🟢/🔴) & ΕΑΕ
function buildSectionTeachersHtml(tmimaId) {
    const teachersList = getSectionTeachersEntries(tmimaId);
    if (!teachersList.length) return '—';

    const safeTmima = escapeHTML(tmimaId);
    const itemsHtml = teachersList.map(t => {
        const nameHtml = t.key
            ? `<button type="button" class="student-link section-teacher-link" data-teacher-details-key="${escapeHTML(t.key)}" data-back-tmima="${safeTmima}">${escapeHTML(t.name)}</button>`
            : `<span class="section-teacher-name">${escapeHTML(t.name)}</span>`;

        const dots = [];
        if (t.hasInitial) dots.push('<span class="section-assign-dot" title="Αρχική Ανάθεση">⚪</span>');
        if (t.hasModification) dots.push('<span class="section-assign-dot" title="Τροποποίηση Ανάθεσης">🟢</span>');
        if (t.hasDeparture) dots.push('<span class="section-assign-dot" title="Αποχώρηση">🔴</span>');
        const dotsHtml = `<span class="section-teacher-dots">${dots.join('')}</span>`;

        const eaeTag = t.isEae
            ? `<span class="badge badge-eae-inline" title="Εκπαιδευτικός Ειδικής Αγωγής (ΕΑΕ)">ΕΑΕ</span>`
            : '';
        const eaeHtml = `<span class="section-teacher-eae">${eaeTag}</span>`;
        return `<div class="section-teacher-item">${nameHtml}${eaeHtml}${dotsHtml}</div>`;
    }).join('');

    return `<div class="section-teachers-list">${itemsHtml}</div>`;
}

// Δημιουργία HTML μίας γραμμής τμήματος (ομαδοποιημένη ή επίπεδη προβολή)
function renderSectionRowHtml(item, { grouped, extraClasses = [] }) {
    const isSelected = item.id === state.selectedTmimaId;
    const safeId = escapeHTML(item.id);
    const dayLabel = item.day ? formatDayLabel(item.day) : '';
    const daySubHtml = dayLabel ? `<div class="tmima-day-sub">${escapeHTML(dayLabel)}</div>` : '';

    const aaBtn = `
        <div class="tmima-cell-wrap">
            <div class="tmima-code-stack">
                <span class="click-pill aa-pill" data-action="teachers" data-id="${safeId}" title="Προβολή αναθέσεων εκπαιδευτικών">${safeId}</span>
                ${daySubHtml}
            </div>
            <span class="click-pill tea-count-pill ${item.teaCount === 0 ? 'tea-zero' : ''}" data-action="teachers" data-id="${safeId}" title="${item.teaCount} αναθέσεις εκπαιδευτικών">👨‍🏫 ${item.teaCount}</span>
        </div>
    `;

    const teachersCellHtml = buildSectionTeachersHtml(item.id);

    const stoppedBadge = item.stoppedCount > 0
        ? `<span class="click-pill seats-stop-pill" data-action="students" data-id="${safeId}" title="${item.stoppedCount} διακοπές μαθητείας">⛔ ${item.stoppedCount}</span>`
        : `<span class="click-pill seats-stop-pill pill-placeholder">⛔ 0</span>`;

    const eneegylBadge = item.eneegylCount > 0
        ? `<span class="click-pill seats-eneegyl-pill" data-action="students" data-id="${safeId}" title="${item.eneegylCount} μαθητευόμενοι ΕΝΕΕΓΥΛ">🟢 ${item.eneegylCount}</span>`
        : `<span class="click-pill seats-eneegyl-pill pill-placeholder">🟢 0</span>`;

    const activeStuCount = Math.max(0, item.stuCount - item.stoppedCount);
    const seatsBtn = `
        <div class="students-cell-wrap">
            <span class="click-pill seats-pill ${item.stuCount === 0 ? 'seats-warn' : ''}" data-action="students" data-id="${safeId}" title="Εγγεγραμμένοι: ${item.stuCount} / Ενεργοί: ${activeStuCount}">${item.stuCount}/${activeStuCount}</span>
            ${stoppedBadge}
            ${eneegylBadge}
        </div>
    `;

    const rowClasses = ['tmima-row', ...extraClasses];
    if (isSelected) rowClasses.push('active-row');

    if (!grouped) {
        const pdeShort = item.pde && item.pde !== 'ΧΩΡΙΣ ΠΔΕ' ? getPdeShortCode(item.pde) : '—';
        return `
            <tr class="${rowClasses.join(' ')}" data-id="${safeId}">
                <td class="col-center"><span class="badge" style="background:#e0f2fe; color:#0369a1;" title="${escapeHTML(item.pde)}">${escapeHTML(pdeShort)}</span></td>
                <td>${escapeHTML(item.dde)}</td>
                <td><strong>${escapeHTML(item.epal)}</strong></td>
                <td>${escapeHTML(item.eid)}</td>
                <td>${aaBtn}</td>
                <td>${teachersCellHtml}</td>
                <td>${seatsBtn}</td>
            </tr>
        `;
    }

    return `
        <tr class="${rowClasses.join(' ')}" data-id="${safeId}">
            <td>${escapeHTML(item.eid)}</td>
            <td>${aaBtn}</td>
            <td>${teachersCellHtml}</td>
            <td>${seatsBtn}</td>
        </tr>
    `;
}

// Απόδοση του πίνακα τμημάτων (ομαδοποιημένη ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ ή επίπεδη προβολή)
function renderGroupedTable(list) {
    _syncLayoutState();

    const card = document.getElementById('allSectionsCard');
    const wrap = document.getElementById('allSectionsTable');
    const titleEl = document.getElementById('sectionsListTitle');

    const grouped = state.sectionsGrouped;
    document.getElementById('sectionsGroupedBtn')?.classList.toggle('active', grouped);
    document.getElementById('sectionsUngroupedBtn')?.classList.toggle('active', !grouped);
    const expandBtn = document.getElementById('expandAllBtn');
    const collapseBtn = document.getElementById('collapseAllBtn');
    if (expandBtn) expandBtn.style.display = grouped ? '' : 'none';
    if (collapseBtn) collapseBtn.style.display = grouped ? '' : 'none';

    if (titleEl) titleEl.textContent = `📋 Κατάσταση Τμημάτων (${list.length})`;
    if (card) card.style.display = 'block';

    if (list.length === 0) {
        wrap.innerHTML = '<div class="empty-msg">Δεν βρέθηκαν τμήματα με αυτά τα κριτήρια (ή δεν έχουν φορτωθεί τα αρχεία).</div>';
        return;
    }

    const teachersColStyle = computeSectionTeachersColumnsStyle(list);

    if (!grouped) {
        const sortedFlat = [...list].sort((a, b) =>
            a.pde.localeCompare(b.pde, 'el') ||
            a.dde.localeCompare(b.dde, 'el') ||
            a.epal.localeCompare(b.epal, 'el') ||
            a.eid.localeCompare(b.eid, 'el') ||
            a.id.localeCompare(b.id, 'el', { numeric: true })
        );

        wrap.innerHTML = `
            <table class="main-sections-flat-table" style="${teachersColStyle}">
                <colgroup>
                    <col style="width:5%">
                    <col style="width:11.5%">
                    <col style="width:14.5%">
                    <col style="width:21%">
                    <col style="width:164px">
                    <col style="width:auto">
                    <col style="width:195px">
                </colgroup>
                <thead>
                    <tr>
                        <th class="col-center">ΠΔΕ</th>
                        <th>ΔΔΕ</th>
                        <th>ΕΠΑΛ</th>
                        <th>Ειδικότητα</th>
                        <th>
                            Τμήμα
                            <span class="th-sub th-sub-tmima-grid">
                                <span class="th-sub-tmima-stack">
                                    <span>[Κωδικός]</span>
                                    <span>[Ημέρα]</span>
                                </span>
                                <span>[Αναθέσεις]</span>
                            </span>
                        </th>
                        <th>
                            Εκπαιδευτικοί
                            <span class="th-sub">[ΕΑΕ - Τύπος Αναθέσεων]</span>
                        </th>
                        <th>
                            Μαθητές
                            <span class="th-sub">[Πλήθος - Διακοπές - ΕΝΕΕΓΥΛ]</span>
                        </th>
                    </tr>
                </thead>
                <tbody>
                    ${sortedFlat.map(item => renderSectionRowHtml(item, { grouped: false })).join('')}
                </tbody>
            </table>
        `;
        return;
    }

    const statusFilter = document.getElementById('statusFilter')?.value || '';

    const pdeGroups = new Map();
    list.forEach(item => {
        if (!pdeGroups.has(item.pde)) pdeGroups.set(item.pde, new Map());
        const ddeMap = pdeGroups.get(item.pde);
        if (!ddeMap.has(item.dde)) ddeMap.set(item.dde, new Map());
        const epalMap = ddeMap.get(item.dde);
        if (!epalMap.has(item.epal)) epalMap.set(item.epal, []);
        epalMap.get(item.epal).push(item);
    });

    const formatBadge = (secCount, stuCount, stopCount, eneegylCount) => {
        const activeCount = Math.max(0, stuCount - stopCount);
        const parts = [`Τμήματα: ${secCount}`, `Μαθητές: ${stuCount}/${activeCount}`];
        if (stopCount > 0 && statusFilter !== 'has_eneegyl') parts.push(`⛔ ${stopCount}`);
        if (eneegylCount > 0 && statusFilter !== 'has_stopped') parts.push(`🟢 ${eneegylCount}`);

        return `<span class="group-badge" title="Μαθητές: ${stuCount} εγγεγραμμένοι / ${activeCount} ενεργοί">${parts.join(' | ')}</span>`;
    };

    let html = `
        <table class="main-sections-table" style="${teachersColStyle}">
            <colgroup>
                <col class="col-eid">
                <col class="col-tmima">
                <col class="col-teachers">
                <col class="col-students">
            </colgroup>
            <thead>
                <tr>
                    <th>Ειδικότητα</th>
                    <th>
                        Τμήμα
                        <span class="th-sub th-sub-tmima-grid">
                            <span class="th-sub-tmima-stack">
                                <span>[Κωδικός]</span>
                                <span>[Ημέρα]</span>
                            </span>
                            <span>[Αναθέσεις]</span>
                        </span>
                    </th>
                    <th>
                        Εκπαιδευτικοί
                        <span class="th-sub">[ΕΑΕ - Τύπος Αναθέσεων]</span>
                    </th>
                    <th>
                        Μαθητές
                        <span class="th-sub">[Πλήθος - Διακοπές - ΕΝΕΕΓΥΛ]</span>
                    </th>
                </tr>
            </thead>
            <tbody>
    `;

    let pdeIdx = 0, ddeIdx = 0, epalIdx = 0;
    clearGroupChartsByPrefix('tmimata:');

    pdeGroups.forEach((ddeMap, pdeName) => {
        pdeIdx++;
        const pdeKey = `pde-${pdeIdx}`;
        let pdeSections = 0, pdeStudents = 0, pdeStopped = 0, pdeEneegyl = 0;
        const pdeSubgroups = [];

        ddeMap.forEach((epalMap, dName) => {
            let dSec = 0, dStu = 0, dStop = 0, dEne = 0;
            epalMap.forEach(items => {
                dSec += items.length;
                dStu += items.reduce((sum, x) => sum + x.stuCount, 0);
                dStop += items.reduce((sum, x) => sum + x.stoppedCount, 0);
                dEne += items.reduce((sum, x) => sum + x.eneegylCount, 0);
            });
            pdeSections += dSec;
            pdeStudents += dStu;
            pdeStopped += dStop;
            pdeEneegyl += dEne;
            pdeSubgroups.push({
                name: dName,
                total: dStu,
                active: Math.max(0, dStu - dStop),
                stopped: dStop,
                eneegyl: dEne,
                sections: dSec
            });
        });

        const pdeChartId = `tmimata:${pdeKey}`;
        registerGroupChart(pdeChartId, {
            groupTitle: pdeName,
            groupIcon: '🗺️',
            levelLabel: 'ΠΔΕ',
            subgroupLabel: 'ΔΔΕ',
            totalStudents: pdeStudents,
            activeStudents: Math.max(0, pdeStudents - pdeStopped),
            stoppedStudents: pdeStopped,
            eneegylStudents: pdeEneegyl,
            subgroups: pdeSubgroups
        });

        html += `
            <tr class="group-pde" data-pde="${pdeKey}" data-collapsed="false">
                <td colspan="4">
                    <span class="toggle-arrow">▼</span> 🗺️ ${escapeHTML(pdeName)}
                    <span class="group-badge-wrap">
                        ${buildGroupChartBtnHtml(pdeChartId, 'ΔΔΕ')}
                        ${formatBadge(pdeSections, pdeStudents, pdeStopped, pdeEneegyl)}
                    </span>
                </td>
            </tr>
        `;

        ddeMap.forEach((epalMap, ddeName) => {
            ddeIdx++;
            const ddeKey = `dde-${ddeIdx}`;
            let ddeSections = 0, ddeStudents = 0, ddeStopped = 0, ddeEneegyl = 0;
            const ddeSubgroups = [];

            epalMap.forEach((items, eName) => {
                const eSec = items.length;
                const eStu = items.reduce((sum, x) => sum + x.stuCount, 0);
                const eStop = items.reduce((sum, x) => sum + x.stoppedCount, 0);
                const eEne = items.reduce((sum, x) => sum + x.eneegylCount, 0);
                ddeSections += eSec;
                ddeStudents += eStu;
                ddeStopped += eStop;
                ddeEneegyl += eEne;
                ddeSubgroups.push({
                    name: eName,
                    total: eStu,
                    active: Math.max(0, eStu - eStop),
                    stopped: eStop,
                    eneegyl: eEne,
                    sections: eSec
                });
            });

            const ddeChartId = `tmimata:${ddeKey}`;
            registerGroupChart(ddeChartId, {
                groupTitle: ddeName,
                groupIcon: '🏛️',
                levelLabel: 'ΔΔΕ',
                subgroupLabel: 'ΕΠΑΛ',
                totalStudents: ddeStudents,
                activeStudents: Math.max(0, ddeStudents - ddeStopped),
                stoppedStudents: ddeStopped,
                eneegylStudents: ddeEneegyl,
                subgroups: ddeSubgroups
            });

            html += `
                <tr class="group-dde child-of-${pdeKey}" data-dde="${ddeKey}" data-collapsed="false">
                    <td colspan="4">
                        <span class="toggle-arrow">▼</span> 🏛️ ${escapeHTML(ddeName)}
                        <span class="group-badge-wrap">
                            ${buildGroupChartBtnHtml(ddeChartId, 'ΕΠΑΛ')}
                            ${formatBadge(ddeSections, ddeStudents, ddeStopped, ddeEneegyl)}
                        </span>
                    </td>
                </tr>
            `;

            epalMap.forEach((items, epalName) => {
                epalIdx++;
                const epalKey = `epal-${epalIdx}`;
                const epalStudents = items.reduce((sum, x) => sum + x.stuCount, 0);
                const epalStopped = items.reduce((sum, x) => sum + x.stoppedCount, 0);
                const epalEneegyl = items.reduce((sum, x) => sum + x.eneegylCount, 0);

                const epalSubgroups = items.map(item => ({
                    name: item.eid || item.id,
                    subtitle: item.id ? `Τμήμα ${item.id}` : '',
                    total: item.stuCount,
                    active: Math.max(0, item.stuCount - item.stoppedCount),
                    stopped: item.stoppedCount,
                    eneegyl: item.eneegylCount,
                    sections: 1
                }));

                const epalChartId = `tmimata:${epalKey}`;
                registerGroupChart(epalChartId, {
                    groupTitle: epalName,
                    groupIcon: '🏫',
                    levelLabel: 'ΕΠΑΛ',
                    subgroupLabel: 'Τμήμα / Ειδικότητα',
                    totalStudents: epalStudents,
                    activeStudents: Math.max(0, epalStudents - epalStopped),
                    stoppedStudents: epalStopped,
                    eneegylStudents: epalEneegyl,
                    subgroups: epalSubgroups
                });

                html += `
                    <tr class="group-epal child-of-${pdeKey} child-of-${ddeKey}" data-epal="${epalKey}" data-collapsed="false">
                        <td colspan="4">
                            <div class="epal-group-header">
                                ${buildEpalMainHtml(ddeName, epalName)}
                                <span class="group-badge-wrap">
                                    ${buildGroupChartBtnHtml(epalChartId, 'Τμήμα')}
                                    ${formatBadge(items.length, epalStudents, epalStopped, epalEneegyl)}
                                </span>
                            </div>
                        </td>
                    </tr>
                `;

                items.forEach(item => {
                    html += renderSectionRowHtml(item, {
                        grouped: true,
                        extraClasses: [`child-of-${pdeKey}`, `child-of-${ddeKey}`, `child-of-${epalKey}`]
                    });
                });
            });
        });
    });

    html += '</tbody></table>';
    wrap.innerHTML = html;
}

// ============================================================
// 7. ΔΙΑΧΕΙΡΙΣΗ ΟΜΑΔΩΝ ACCORDION, MODALS & ΕΟΡΤΑΣΤΙΚΟΥ ΕΦΕ
// ============================================================

// --- 7.1. Επαφές ΕΠΑΛ & Ανάπτυξη / Σύμπτυξη Ομάδων (Accordion) ---

// Ανάκτηση στοιχείων ΕΠΑΛ (τηλέφωνο, email, διευθυντής) με ανεκτικότητα σε παραλλαγές ΔΔΕ
function getEpalContactInfo(ddeName, epalName) {
    return (
        state.epalContactMap.get(`${ddeName}||${epalName}`) ||
        state.epalContactMap.get(`${normalizeText(ddeName)}||${normalizeText(epalName)}`) ||
        state.epalContactByNameMap.get(normalizeText(epalName)) ||
        null
    );
}

// Δημιουργία ενεργών συνδέσμων τηλεφώνου/email στη γραμμή ομαδοποίησης ΕΠΑΛ
function buildEpalContactHtml(ddeName, epalName) {
    const contact = getEpalContactInfo(ddeName, epalName);
    if (!contact) return '';
    const contactBadges = [];
    if (contact.phone) {
        const cleanTel = escapeHTML(contact.phone.replace(/\s+/g, ''));
        contactBadges.push(`<a href="tel:${cleanTel}" class="contact-link">📞 ${escapeHTML(contact.phone)}</a>`);
    }
    if (contact.email) {
        const safeMail = escapeHTML(contact.email);
        contactBadges.push(`<a href="mailto:${safeMail}" class="contact-link">✉️ ${safeMail}</a>`);
    }
    return contactBadges.length > 0
        ? `<span class="epal-contact-info">${contactBadges.join('')}</span>`
        : '';
}

// Δημιουργία γραμμής Διευθυντή κάτω από το όνομα ΕΠΑΛ
function buildEpalDirectorHtml(ddeName, epalName) {
    const director = getEpalContactInfo(ddeName, epalName)?.director || '';
    return director
        ? `<div class="epal-director-sub">👤 Διευθυντής: ${escapeHTML(director)}</div>`
        : '';
}

// Ενιαίο μπλοκ κεφαλίδας ΕΠΑΛ (όνομα, τηλέφωνο, email & διευθυντής από κάτω)
function buildEpalMainHtml(ddeName, epalName) {
    const epalContactHtml = buildEpalContactHtml(ddeName, epalName);
    const epalDirectorHtml = buildEpalDirectorHtml(ddeName, epalName);
    return `
        <div class="epal-group-main">
            <div class="epal-group-top">
                <span class="toggle-arrow">▼</span> 🏫 ${escapeHTML(epalName)}
                ${epalContactHtml}
            </div>
            ${epalDirectorHtml}
        </div>
    `;
}

// Έλεγχος αν ο γονικός φορέας (4ο επίπεδο) μίας γραμμής είναι συμπτυγμένος
function isParentForeasCollapsed(scope, el) {
    const foreasClass = Array.from(el.classList).find(c => c.startsWith('child-of-foreas-'));
    if (!foreasClass) return false;
    const foreasKey = foreasClass.replace('child-of-', '');
    const foreasRow = scope.querySelector(`tr.group-foreas[data-foreas="${foreasKey}"]`);
    return foreasRow?.getAttribute('data-collapsed') === 'true';
}

// Ανάπτυξη / σύμπτυξη γραμμών ενός Φορέα (4ο επίπεδο)
function toggleForeas(foreasKey, rowEl) {
    const scope = rowEl.closest('table') || document;
    const nextState = rowEl.getAttribute('data-collapsed') !== 'true';
    rowEl.setAttribute('data-collapsed', String(nextState));
    const arrow = rowEl.querySelector('.toggle-arrow');
    if (arrow) arrow.textContent = nextState ? '▶' : '▼';

    scope.querySelectorAll(`.child-of-${foreasKey}`).forEach(el => {
        el.style.display = nextState ? 'none' : '';
    });
}

// Ανάπτυξη / σύμπτυξη γραμμών ενός ΕΠΑΛ
function toggleEpal(epalKey, rowEl) {
    const scope = rowEl.closest('table') || document;
    const nextState = rowEl.getAttribute('data-collapsed') !== 'true';
    rowEl.setAttribute('data-collapsed', String(nextState));
    rowEl.querySelector('.toggle-arrow').textContent = nextState ? '▶' : '▼';

    scope.querySelectorAll(`.child-of-${epalKey}`).forEach(el => {
        if (nextState) {
            el.style.display = 'none';
        } else if (el.classList.contains('group-foreas')) {
            el.style.display = '';
        } else {
            el.style.display = isParentForeasCollapsed(scope, el) ? 'none' : '';
        }
    });
}

// Ανάπτυξη / σύμπτυξη ΕΠΑΛ και γραμμών μιας ΔΔΕ
function toggleDde(ddeKey, rowEl) {
    const scope = rowEl.closest('table') || document;
    const nextState = rowEl.getAttribute('data-collapsed') !== 'true';
    rowEl.setAttribute('data-collapsed', String(nextState));
    rowEl.querySelector('.toggle-arrow').textContent = nextState ? '▶' : '▼';

    scope.querySelectorAll(`.child-of-${ddeKey}`).forEach(el => {
        if (nextState) {
            el.style.display = 'none';
        } else if (el.classList.contains('group-epal')) {
            el.style.display = '';
        } else {
            const epalClass = Array.from(el.classList).find(c => c.startsWith('child-of-epal-'));
            const epalKey = epalClass ? epalClass.replace('child-of-', '') : '';
            const epalRow = scope.querySelector(`tr.group-epal[data-epal="${epalKey}"]`);
            if (epalRow?.getAttribute('data-collapsed') === 'true') {
                el.style.display = 'none';
                return;
            }
            if (el.classList.contains('group-foreas')) {
                el.style.display = '';
            } else {
                el.style.display = isParentForeasCollapsed(scope, el) ? 'none' : '';
            }
        }
    });
}

// Ανάπτυξη / σύμπτυξη ΔΔΕ, ΕΠΑΛ και γραμμών μιας ΠΔΕ
function togglePde(pdeKey, rowEl) {
    const scope = rowEl.closest('table') || document;
    const nextState = rowEl.getAttribute('data-collapsed') !== 'true';
    rowEl.setAttribute('data-collapsed', String(nextState));
    rowEl.querySelector('.toggle-arrow').textContent = nextState ? '▶' : '▼';

    scope.querySelectorAll(`.child-of-${pdeKey}`).forEach(el => {
        if (nextState) {
            el.style.display = 'none';
        } else if (el.classList.contains('group-dde')) {
            el.style.display = '';
        } else {
            const ddeClass = Array.from(el.classList).find(c => c.startsWith('child-of-dde-'));
            const ddeKey = ddeClass ? ddeClass.replace('child-of-', '') : '';
            const ddeRow = scope.querySelector(`tr.group-dde[data-dde="${ddeKey}"]`);
            if (ddeRow?.getAttribute('data-collapsed') === 'true') {
                el.style.display = 'none';
                return;
            }

            if (el.classList.contains('group-epal')) {
                el.style.display = '';
            } else {
                const epalClass = Array.from(el.classList).find(c => c.startsWith('child-of-epal-'));
                const epalKey = epalClass ? epalClass.replace('child-of-', '') : '';
                const epalRow = scope.querySelector(`tr.group-epal[data-epal="${epalKey}"]`);
                if (epalRow?.getAttribute('data-collapsed') === 'true') {
                    el.style.display = 'none';
                    return;
                }
                if (el.classList.contains('group-foreas')) {
                    el.style.display = '';
                } else {
                    el.style.display = isParentForeasCollapsed(scope, el) ? 'none' : '';
                }
            }
        }
    });
}

// Μαζική ανάπτυξη ή σύμπτυξη όλων των ομάδων σε δεδομένο πίνακα
function toggleAllGroups(collapse, containerSelector = '#allSectionsTable') {
    const container = document.querySelector(containerSelector);
    if (!container) return;
    container.querySelectorAll('tr.group-pde, tr.group-dde, tr.group-epal, tr.group-foreas').forEach(row => {
        row.setAttribute('data-collapsed', String(collapse));
        const arrow = row.querySelector('.toggle-arrow');
        if (arrow) arrow.textContent = collapse ? '▶' : '▼';
    });
    container.querySelectorAll('tr.group-dde, tr.group-epal, tr.group-foreas[class*="child-of-"], tr.tmima-row').forEach(row => {
        row.style.display = collapse ? 'none' : '';
    });
}

// Ενιαίος χειριστής κλικ σε γραμμές ομαδοποίησης (ΠΔΕ / ΔΔΕ / ΕΠΑΛ / Φορέας)
function handleGroupRowClick(e) {
    const chartBtn = e.target.closest('.group-chart-btn');
    if (chartBtn) {
        e.stopPropagation();
        openGroupChartModal(chartBtn.getAttribute('data-group-chart-id'));
        return true;
    }

    if (e.target.closest('.epal-contact-info') || e.target.closest('.foreas-info-btn')) return true;

    const foreasRow = e.target.closest('tr.group-foreas');
    if (foreasRow) {
        toggleForeas(foreasRow.getAttribute('data-foreas'), foreasRow);
        return true;
    }

    const epalRow = e.target.closest('tr.group-epal');
    if (epalRow) {
        toggleEpal(epalRow.getAttribute('data-epal'), epalRow);
        return true;
    }

    const ddeRow = e.target.closest('tr.group-dde');
    if (ddeRow) {
        toggleDde(ddeRow.getAttribute('data-dde'), ddeRow);
        return true;
    }

    const pdeRow = e.target.closest('tr.group-pde');
    if (pdeRow) {
        togglePde(pdeRow.getAttribute('data-pde'), pdeRow);
        return true;
    }

    return false;
}

// --- 7.1β. Γράφημα Μαθητευομένων ανά Υποομάδα (από λωρίδες ομαδοποίησης) ---
const groupChartRegistry = new Map();

function clearGroupChartsByPrefix(prefix) {
    for (const key of Array.from(groupChartRegistry.keys())) {
        if (key.startsWith(prefix)) groupChartRegistry.delete(key);
    }
}

function registerGroupChart(chartId, payload) {
    groupChartRegistry.set(chartId, payload);
}

function buildGroupChartBtnHtml(chartId, subgroupLabel, entityLabel = 'μαθητευομένων') {
    return `<button type="button" class="group-chart-btn" data-group-chart-id="${escapeHTML(chartId)}" title="Γράφημα ${escapeHTML(entityLabel)} ανά ${escapeHTML(subgroupLabel)}" aria-label="Γράφημα ${escapeHTML(entityLabel)} ανά ${escapeHTML(subgroupLabel)}">📊 Γράφημα</button>`;
}

function buildGroupChartModalHtml(payload, { view = 'vbar', metric = 'total', sort = 'desc' } = {}) {
    const lblTotal = payload.totalLabel || 'Εγγεγραμμένοι';
    const lblActive = payload.activeLabel || 'Ενεργοί';
    const lblStopped = payload.stoppedLabel || 'Διακοπές';
    const lblExtra = payload.extraLabel || 'ΕΝΕΕΓΥΛ';
    const lblEntityLower = payload.entityLower || 'μαθητευόμενοι';
    const lblActiveShort = payload.activeShort || 'εν.';

    const groupBaseTotal = metric === 'active' ? payload.activeStudents : payload.totalStudents;
    const rows = [...payload.subgroups].sort((a, b) => {
        if (sort === 'alpha') {
            return a.name.localeCompare(b.name, 'el', { numeric: true });
        }
        const va = metric === 'active' ? a.active : a.total;
        const vb = metric === 'active' ? b.active : b.total;
        return (vb - va) || a.name.localeCompare(b.name, 'el', { numeric: true });
    });

    const maxVal = Math.max(1, ...rows.map(r => (metric === 'active' ? r.active : r.total)));
    const fmtPct = (val) => {
        if (groupBaseTotal <= 0) return '0%';
        const p = (val / groupBaseTotal) * 100;
        return (p >= 10 || Number.isInteger(p) ? p.toFixed(1) : p.toFixed(1)).replace('.', ',') + '%';
    };

    const summaryPills = [
        `<div class="gchart-kpi"><span class="gchart-kpi-label">${escapeHTML(lblTotal)}</span><strong class="gchart-kpi-val">${payload.totalStudents}</strong></div>`,
        `<div class="gchart-kpi gchart-kpi-active"><span class="gchart-kpi-label">${escapeHTML(lblActive)}</span><strong class="gchart-kpi-val">${payload.activeStudents}</strong></div>`,
        `<div class="gchart-kpi gchart-kpi-stop"><span class="gchart-kpi-label">${escapeHTML(lblStopped)}</span><strong class="gchart-kpi-val">${payload.stoppedStudents}</strong></div>`,
        ...(payload.eneegylStudents > 0 ? [`<div class="gchart-kpi gchart-kpi-ene"><span class="gchart-kpi-label">${escapeHTML(lblExtra)}</span><strong class="gchart-kpi-val">${payload.eneegylStudents}</strong></div>`] : []),
        `<div class="gchart-kpi"><span class="gchart-kpi-label">${escapeHTML(payload.subgroupLabel)}</span><strong class="gchart-kpi-val">${rows.length}</strong></div>`
    ].join('');

    let chartBodyHtml = '';
    if (rows.length === 0) {
        chartBodyHtml = '<div class="empty-msg">Δεν υπάρχουν υποομάδες για εμφάνιση γραφήματος.</div>';
    } else if (view === 'vbar') {
        const maxBarPx = 210;
        const colsHtml = rows.map(r => {
            const val = metric === 'active' ? r.active : r.total;
            const totH = val > 0 ? Math.max(8, Math.round((val / maxVal) * maxBarPx)) : 2;
            const eneVal = Math.min(r.eneegyl || 0, r.active);
            const blueVal = Math.max(0, r.active - eneVal);
            const stopVal = metric === 'active' ? 0 : r.stopped;
            const stpH = (stopVal <= 0 || val <= 0)
                ? 0
                : Math.min(totH, Math.max(3, Math.round((stopVal / val) * totH)));
            const eneH = (eneVal <= 0 || val <= 0)
                ? 0
                : Math.min(Math.max(0, totH - stpH), Math.max(3, Math.round((eneVal / val) * totH)));
            const actH = Math.max(0, totH - stpH - eneH);
            const pct = fmtPct(val);
            const fmtSegPct = (c) => (val > 0 ? ((c / val) * 100).toFixed(1).replace('.', ',') + '%' : '');
            const sidePctsHtml = [
                stopVal > 0 && stpH > 0 ? `<span class="gchart-vseg-pct gchart-txt-stop" style="flex:${stpH} 0 auto;" title="${escapeHTML(lblStopped)}: ${stopVal}">${fmtSegPct(stopVal)}</span>` : '',
                eneVal > 0 && eneH > 0 ? `<span class="gchart-vseg-pct gchart-txt-ene" style="flex:${eneH} 0 auto;" title="${escapeHTML(lblExtra)}: ${eneVal}">${fmtSegPct(eneVal)}</span>` : '',
                blueVal > 0 && actH > 0 ? `<span class="gchart-vseg-pct gchart-txt-active" style="flex:${actH} 0 auto;" title="${escapeHTML(lblActive)}: ${blueVal}">${fmtSegPct(blueVal)}</span>` : ''
            ].join('');
            const fullName = r.subtitle ? `${r.name} (${r.subtitle})` : r.name;
            const tip = `${fullName}\n${lblTotal}: ${r.total} (${fmtPct(r.total)})\n${lblActive}: ${r.active} | ${lblStopped}: ${r.stopped}${r.eneegyl ? ` | ${lblExtra}: ${r.eneegyl}` : ''}`;
            const toTitleCaseEl = (txt) => txt
                .toLocaleLowerCase('el-GR')
                .replace(/(^|[\s.\-/(])([α-ωάέήίόύώϊϋΐΰa-z])/gi, (m, sep, ch) => sep + ch.toLocaleUpperCase('el-GR'));
            const shortName = toTitleCaseEl(r.name.length > 42 ? r.name.slice(0, 40) + '…' : r.name);
            const subLabel = r.subtitle ? toTitleCaseEl(r.subtitle) : '';
            return `
                <div class="gchart-vcol" title="${escapeHTML(tip)}">
                    <div class="gchart-vval">${val}</div>
                    <div class="gchart-vpct">${pct}</div>
                    <div class="gchart-vbar-pair">
                        <div class="gchart-vstack" style="height:${totH}px;">
                            ${stpH > 0 ? `<div class="gchart-seg-stop" style="height:${stpH}px;"></div>` : ''}
                            ${eneH > 0 ? `<div class="gchart-seg-ene" style="height:${eneH}px;"></div>` : ''}
                            ${actH > 0 ? `<div class="gchart-seg-active" style="height:${actH}px;"></div>` : ''}
                        </div>
                        ${sidePctsHtml ? `<div class="gchart-vbar-side" style="min-height:${totH}px;">${sidePctsHtml}</div>` : ''}
                    </div>
                    <div class="gchart-vlabel"><span class="gchart-vname">${escapeHTML(shortName)}</span>${subLabel ? `<span class="gchart-vsub">${escapeHTML(subLabel)}</span>` : ''}</div>
                </div>
            `;
        }).join('');

        chartBodyHtml = `
            <div class="gchart-vbar-scroll">
                <div class="gchart-vbar-grid">${colsHtml}</div>
            </div>
        `;
    } else {
        const barsHtml = rows.map((r, idx) => {
            const val = metric === 'active' ? r.active : r.total;
            const totalWidthPct = val > 0 ? Math.max(1.5, (val / maxVal) * 100) : 0;
            const eneVal = Math.min(r.eneegyl || 0, r.active);
            const stopSharePct = (metric === 'active' || val <= 0) ? 0 : (r.stopped / val) * 100;
            const eneSharePct = val <= 0 ? 0 : (eneVal / val) * 100;
            const activeSharePct = Math.max(0, 100 - stopSharePct - eneSharePct);
            const pct = fmtPct(val);
            const fullName = r.subtitle ? `${r.name} (${r.subtitle})` : r.name;
            const tip = `${fullName} — ${lblTotal}: ${r.total}, ${lblActive}: ${r.active}, ${lblStopped}: ${r.stopped}${r.eneegyl ? `, ${lblExtra}: ${r.eneegyl}` : ''}`;
            const detailSub = metric === 'total' && r.stopped > 0
                ? `<span class="gchart-row-breakdown" title="${escapeHTML(lblActive)} / ${escapeHTML(lblStopped)}">(${r.active} ${escapeHTML(lblActiveShort)} / ⛔ ${r.stopped})</span>`
                : '';

            return `
                <div class="gchart-hrow" title="${escapeHTML(tip)}">
                    <div class="gchart-hrow-top">
                        <div class="gchart-hlabel">
                            <span class="gchart-rank">${idx + 1}.</span>
                            <span class="gchart-name">${escapeHTML(r.name)}</span>
                            ${r.subtitle ? `<span class="gchart-subtag">${escapeHTML(r.subtitle)}</span>` : ''}
                        </div>
                        <div class="gchart-hval">
                            <strong>${val}</strong>
                            <span class="gchart-hpct">(${pct})</span>
                            ${detailSub}
                        </div>
                    </div>
                    <div class="gchart-htrack">
                        <div class="gchart-hfill" style="width:${totalWidthPct.toFixed(2)}%;">
                            ${activeSharePct > 0 ? `<div class="gchart-seg-active" style="width:${activeSharePct.toFixed(2)}%;"></div>` : ''}
                            ${eneSharePct > 0 ? `<div class="gchart-seg-ene" style="width:${eneSharePct.toFixed(2)}%;"></div>` : ''}
                            ${stopSharePct > 0 ? `<div class="gchart-seg-stop" style="width:${stopSharePct.toFixed(2)}%;"></div>` : ''}
                        </div>
                    </div>
                </div>
            `;
        }).join('');

        chartBodyHtml = `<div class="gchart-hbar-list">${barsHtml}</div>`;
    }

    const extraLegendItem = payload.eneegylStudents > 0
        ? `<span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-ene"></span>${escapeHTML(lblExtra)} (${payload.eneegylStudents})</span>`
        : '';
    const legendHtml = metric === 'active'
        ? `
            <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-active"></span>${escapeHTML(lblActive)}</span>
            ${extraLegendItem}
        `
        : `
            <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-active"></span>${escapeHTML(lblActive)} (${payload.activeStudents})</span>
            ${extraLegendItem}
            ${payload.stoppedStudents > 0 ? `<span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-stop"></span>${escapeHTML(lblStopped)} (${payload.stoppedStudents})</span>` : ''}
        `;

    return `
        <div class="gchart-modal-wrap">
            <div class="gchart-summary">${summaryPills}</div>
            <div class="gchart-toolbar">
                <div class="gchart-btn-group" role="group" aria-label="Τύπος γραφήματος">
                    <button type="button" class="gchart-opt-btn ${view === 'vbar' ? 'active' : ''}" data-gchart-view="vbar">📶 Στήλες</button>
                    <button type="button" class="gchart-opt-btn ${view === 'hbar' ? 'active' : ''}" data-gchart-view="hbar">📊 Οριζόντιο</button>
                </div>
                <div class="gchart-btn-group" role="group" aria-label="Τιμή">
                    <button type="button" class="gchart-opt-btn ${metric === 'total' ? 'active' : ''}" data-gchart-metric="total">${escapeHTML(lblTotal)} (${payload.totalStudents})</button>
                    <button type="button" class="gchart-opt-btn ${metric === 'active' ? 'active' : ''}" data-gchart-metric="active">${escapeHTML(lblActive)} (${payload.activeStudents})</button>
                </div>
                <div class="gchart-btn-group" role="group" aria-label="Ταξινόμηση">
                    <button type="button" class="gchart-opt-btn ${sort === 'desc' ? 'active' : ''}" data-gchart-sort="desc">↓ Πλήθος</button>
                    <button type="button" class="gchart-opt-btn ${sort === 'alpha' ? 'active' : ''}" data-gchart-sort="alpha">Α–Ω</button>
                </div>
            </div>
            ${chartBodyHtml}
            <div class="gchart-footer">
                <div class="gchart-legend">${legendHtml}</div>
                <div class="gchart-total-note">Ποσοστά επί του συνόλου της ομάδας (${groupBaseTotal} ${escapeHTML(lblEntityLower)})</div>
            </div>
        </div>
    `;
}

function buildEmployerGroupChartModalHtml(payload, { view = 'vbar', metric = 'thesi', sort = 'desc' } = {}) {
    const isForeisCount = metric === 'foreis_count';
    const getRowVal = (r) => (isForeisCount ? r.uniqueForeisCount : r.total);
    const groupBaseTotal = isForeisCount ? payload.uniqueForeisCount : payload.total;

    const rows = [...payload.subgroups].sort((a, b) => {
        if (sort === 'alpha') {
            return a.name.localeCompare(b.name, 'el', { numeric: true });
        }
        return (getRowVal(b) - getRowVal(a)) || a.name.localeCompare(b.name, 'el', { numeric: true });
    });

    const maxVal = Math.max(1, ...rows.map(getRowVal));
    const fmtPct = (val) => {
        if (groupBaseTotal <= 0) return '0%';
        const p = (val / groupBaseTotal) * 100;
        return p.toFixed(1).replace('.', ',') + '%';
    };

    const toTitleCaseEl = (txt) => txt
        .toLocaleLowerCase('el-GR')
        .replace(/(^|[\s.\-/(])([α-ωάέήίόύώϊϋΐΰa-z])/gi, (m, sep, ch) => sep + ch.toLocaleUpperCase('el-GR'));

    const summaryPills = isForeisCount
        ? [
            `<div class="gchart-kpi"><span class="gchart-kpi-label">Φορείς</span><strong class="gchart-kpi-val">${payload.uniqueForeisCount}</strong></div>`,
            `<div class="gchart-kpi gchart-kpi-private"><span class="gchart-kpi-label">Ιδιωτικός</span><strong class="gchart-kpi-val">${payload.uniquePrivateForeisCount}</strong></div>`,
            `<div class="gchart-kpi gchart-kpi-active"><span class="gchart-kpi-label">Δημόσιος</span><strong class="gchart-kpi-val">${payload.uniquePublicForeisCount}</strong></div>`,
            ...(payload.uniqueOtherForeisCount > 0 ? [`<div class="gchart-kpi"><span class="gchart-kpi-label">Λοιποί</span><strong class="gchart-kpi-val">${payload.uniqueOtherForeisCount}</strong></div>`] : []),
            `<div class="gchart-kpi"><span class="gchart-kpi-label">${escapeHTML(payload.subgroupLabel)}</span><strong class="gchart-kpi-val">${rows.length}</strong></div>`
        ].join('')
        : (metric === 'foreas'
            ? [
                `<div class="gchart-kpi"><span class="gchart-kpi-label">Τοποθετήσεις</span><strong class="gchart-kpi-val">${payload.total}</strong></div>`,
                `<div class="gchart-kpi gchart-kpi-private"><span class="gchart-kpi-label">Ιδιωτικός</span><strong class="gchart-kpi-val">${payload.privateCount}</strong></div>`,
                `<div class="gchart-kpi gchart-kpi-active"><span class="gchart-kpi-label">Δημόσιος</span><strong class="gchart-kpi-val">${payload.publicCount}</strong></div>`,
                ...(payload.otherForeasCount > 0 ? [`<div class="gchart-kpi"><span class="gchart-kpi-label">Λοιποί</span><strong class="gchart-kpi-val">${payload.otherForeasCount}</strong></div>`] : []),
                `<div class="gchart-kpi"><span class="gchart-kpi-label">${escapeHTML(payload.subgroupLabel)}</span><strong class="gchart-kpi-val">${rows.length}</strong></div>`
            ].join('')
            : [
                `<div class="gchart-kpi"><span class="gchart-kpi-label">Τοποθετήσεις</span><strong class="gchart-kpi-val">${payload.total}</strong></div>`,
                `<div class="gchart-kpi gchart-kpi-reserved"><span class="gchart-kpi-label">Δεσμευμένες</span><strong class="gchart-kpi-val">${payload.reservedCount}</strong></div>`,
                `<div class="gchart-kpi gchart-kpi-ene"><span class="gchart-kpi-label">Ελεύθερες</span><strong class="gchart-kpi-val">${payload.freeCount}</strong></div>`,
                `<div class="gchart-kpi"><span class="gchart-kpi-label">${escapeHTML(payload.subgroupLabel)}</span><strong class="gchart-kpi-val">${rows.length}</strong></div>`
            ].join(''));

    const getSegments = (r) => {
        if (isForeisCount) {
            return [
                { key: 'other', cls: 'gchart-seg-other', txtCls: 'gchart-txt-other', count: r.uniqueOtherForeisCount, label: 'Λοιποί' },
                { key: 'public', cls: 'gchart-seg-active', txtCls: 'gchart-txt-active', count: r.uniquePublicForeisCount, label: 'Δημόσιος' },
                { key: 'private', cls: 'gchart-seg-private', txtCls: 'gchart-txt-private', count: r.uniquePrivateForeisCount, label: 'Ιδιωτικός' }
            ];
        }
        if (metric === 'foreas') {
            return [
                { key: 'other', cls: 'gchart-seg-other', txtCls: 'gchart-txt-other', count: r.otherForeasCount, label: 'Λοιποί' },
                { key: 'public', cls: 'gchart-seg-active', txtCls: 'gchart-txt-active', count: r.publicCount, label: 'Δημόσιος' },
                { key: 'private', cls: 'gchart-seg-private', txtCls: 'gchart-txt-private', count: r.privateCount, label: 'Ιδιωτικός' }
            ];
        }
        return [
            { key: 'free', cls: 'gchart-seg-ene', txtCls: 'gchart-txt-ene', count: r.freeCount, label: 'Ελεύθερες' },
            { key: 'reserved', cls: 'gchart-seg-reserved', txtCls: 'gchart-txt-reserved', count: r.reservedCount, label: 'Δεσμευμένες' }
        ];
    };

    let chartBodyHtml = '';
    if (rows.length === 0) {
        chartBodyHtml = '<div class="empty-msg">Δεν υπάρχουν υποομάδες για εμφάνιση γραφήματος.</div>';
    } else if (view === 'vbar') {
        const maxBarPx = 210;
        const colsHtml = rows.map(r => {
            const val = getRowVal(r);
            const totH = val > 0 ? Math.max(8, Math.round((val / maxVal) * maxBarPx)) : 2;
            const segs = getSegments(r);
            const nonZeroSegs = segs.filter(s => s.count > 0);
            const segSum = Math.max(1, nonZeroSegs.reduce((sum, s) => sum + s.count, 0));
            let remainingH = totH;
            const segHeights = nonZeroSegs.map((s, i) => {
                if (i === nonZeroSegs.length - 1) return Math.max(0, remainingH);
                const h = Math.min(remainingH, Math.max(3, Math.round((s.count / segSum) * totH)));
                remainingH -= h;
                return h;
            });
            const stackHtml = nonZeroSegs.map((s, i) => (
                segHeights[i] > 0 ? `<div class="${s.cls}" style="height:${segHeights[i]}px;"></div>` : ''
            )).join('');
            const sidePctsHtml = nonZeroSegs.map((s, i) => {
                if (segHeights[i] <= 0) return '';
                const sPct = ((s.count / segSum) * 100).toFixed(1).replace('.', ',') + '%';
                return `<span class="gchart-vseg-pct ${s.txtCls}" style="flex:${segHeights[i]} 0 auto;" title="${escapeHTML(s.label)}: ${s.count}">${sPct}</span>`;
            }).join('');

            const pct = fmtPct(val);
            const tip = isForeisCount
                ? `${r.name}\nΦορείς: ${r.uniqueForeisCount} (${pct})\nΙδιωτικός: ${r.uniquePrivateForeisCount} | Δημόσιος: ${r.uniquePublicForeisCount}${r.uniqueOtherForeisCount ? ` | Λοιποί: ${r.uniqueOtherForeisCount}` : ''}`
                : (metric === 'foreas'
                    ? `${r.name}\nΤοποθετήσεις: ${r.total} (${pct})\nΙδιωτικός: ${r.privateCount} | Δημόσιος: ${r.publicCount}${r.otherForeasCount ? ` | Λοιποί: ${r.otherForeasCount}` : ''}`
                    : `${r.name}\nΤοποθετήσεις: ${r.total} (${pct})\nΔεσμευμένες: ${r.reservedCount} | Ελεύθερες: ${r.freeCount}`);
            const shortName = toTitleCaseEl(r.name.length > 42 ? r.name.slice(0, 40) + '…' : r.name);

            return `
                <div class="gchart-vcol" title="${escapeHTML(tip)}">
                    <div class="gchart-vval">${val}</div>
                    <div class="gchart-vpct">${pct}</div>
                    <div class="gchart-vbar-pair">
                        <div class="gchart-vstack" style="height:${totH}px;">
                            ${stackHtml}
                        </div>
                        ${sidePctsHtml ? `<div class="gchart-vbar-side" style="min-height:${totH}px;">${sidePctsHtml}</div>` : ''}
                    </div>
                    <div class="gchart-vlabel"><span class="gchart-vname">${escapeHTML(shortName)}</span></div>
                </div>
            `;
        }).join('');

        chartBodyHtml = `
            <div class="gchart-vbar-scroll">
                <div class="gchart-vbar-grid">${colsHtml}</div>
            </div>
        `;
    } else {
        const barsHtml = rows.map((r, idx) => {
            const val = getRowVal(r);
            const totalWidthPct = val > 0 ? Math.max(1.5, (val / maxVal) * 100) : 0;
            const segs = getSegments(r).slice().reverse();
            const segSum = Math.max(1, segs.reduce((sum, s) => sum + s.count, 0));
            const fillHtml = segs.map(s => {
                if (s.count <= 0 || val <= 0) return '';
                const w = (s.count / segSum) * 100;
                return `<div class="${s.cls}" style="width:${w.toFixed(2)}%;"></div>`;
            }).join('');
            const pct = fmtPct(val);
            const tip = isForeisCount
                ? `${r.name} — Φορείς: ${r.uniqueForeisCount}, Ιδιωτικός: ${r.uniquePrivateForeisCount}, Δημόσιος: ${r.uniquePublicForeisCount}${r.uniqueOtherForeisCount ? `, Λοιποί: ${r.uniqueOtherForeisCount}` : ''}`
                : (metric === 'foreas'
                    ? `${r.name} — Τοποθετήσεις: ${r.total}, Ιδιωτικός: ${r.privateCount}, Δημόσιος: ${r.publicCount}${r.otherForeasCount ? `, Λοιποί: ${r.otherForeasCount}` : ''}`
                    : `${r.name} — Τοποθετήσεις: ${r.total}, Δεσμευμένες: ${r.reservedCount}, Ελεύθερες: ${r.freeCount}`);
            const detailSub = isForeisCount
                ? `<span class="gchart-row-breakdown">(Ιδ: ${r.uniquePrivateForeisCount} / Δημ: ${r.uniquePublicForeisCount})</span>`
                : (metric === 'foreas'
                    ? `<span class="gchart-row-breakdown">(Ιδ: ${r.privateCount} / Δημ: ${r.publicCount})</span>`
                    : `<span class="gchart-row-breakdown">(Δεσμ: ${r.reservedCount} / Ελ: ${r.freeCount})</span>`);

            return `
                <div class="gchart-hrow" title="${escapeHTML(tip)}">
                    <div class="gchart-hrow-top">
                        <div class="gchart-hlabel">
                            <span class="gchart-rank">${idx + 1}.</span>
                            <span class="gchart-name">${escapeHTML(r.name)}</span>
                        </div>
                        <div class="gchart-hval">
                            <strong>${val}</strong>
                            <span class="gchart-hpct">(${pct})</span>
                            ${detailSub}
                        </div>
                    </div>
                    <div class="gchart-htrack">
                        <div class="gchart-hfill" style="width:${totalWidthPct.toFixed(2)}%;">
                            ${fillHtml}
                        </div>
                    </div>
                </div>
            `;
        }).join('');

        chartBodyHtml = `<div class="gchart-hbar-list">${barsHtml}</div>`;
    }

    const legendHtml = isForeisCount
        ? `
            <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-private"></span>Ιδιωτικός Τομέας (${payload.uniquePrivateForeisCount})</span>
            <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-active"></span>Δημόσιος Τομέας (${payload.uniquePublicForeisCount})</span>
            ${payload.uniqueOtherForeisCount > 0 ? `<span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-other"></span>Λοιποί (${payload.uniqueOtherForeisCount})</span>` : ''}
        `
        : (metric === 'foreas'
            ? `
                <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-private"></span>Ιδιωτικός Τομέας (${payload.privateCount})</span>
                <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-active"></span>Δημόσιος Τομέας (${payload.publicCount})</span>
                ${payload.otherForeasCount > 0 ? `<span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-other"></span>Λοιποί (${payload.otherForeasCount})</span>` : ''}
            `
            : `
                <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-reserved"></span>Δεσμευμένες (${payload.reservedCount})</span>
                <span class="gchart-legend-item"><span class="gchart-legend-sq gchart-sq-ene"></span>Ελεύθερες (${payload.freeCount})</span>
            `);

    const footerNote = isForeisCount
        ? `Ποσοστά επί του συνόλου φορέων της ομάδας (${groupBaseTotal} μοναδικοί φορείς)`
        : `Ποσοστά επί του συνόλου της ομάδας (${groupBaseTotal} τοποθετήσεις)`;

    return `
        <div class="gchart-modal-wrap">
            <div class="gchart-summary">${summaryPills}</div>
            <div class="gchart-toolbar">
                <div class="gchart-btn-group" role="group" aria-label="Τύπος γραφήματος">
                    <button type="button" class="gchart-opt-btn ${view === 'vbar' ? 'active' : ''}" data-gchart-view="vbar">📶 Στήλες</button>
                    <button type="button" class="gchart-opt-btn ${view === 'hbar' ? 'active' : ''}" data-gchart-view="hbar">📊 Οριζόντιο</button>
                </div>
                <div class="gchart-btn-group" role="group" aria-label="Κριτήριο">
                    <button type="button" class="gchart-opt-btn ${metric === 'thesi' ? 'active' : ''}" data-gchart-metric="thesi">Θέση</button>
                    <button type="button" class="gchart-opt-btn ${metric === 'foreas' ? 'active' : ''}" data-gchart-metric="foreas">Φορέας</button>
                    <button type="button" class="gchart-opt-btn ${metric === 'foreis_count' ? 'active' : ''}" data-gchart-metric="foreis_count">Πλήθος Φορέων</button>
                </div>
                <div class="gchart-btn-group" role="group" aria-label="Ταξινόμηση">
                    <button type="button" class="gchart-opt-btn ${sort === 'desc' ? 'active' : ''}" data-gchart-sort="desc">↓ Πλήθος</button>
                    <button type="button" class="gchart-opt-btn ${sort === 'alpha' ? 'active' : ''}" data-gchart-sort="alpha">Α–Ω</button>
                </div>
            </div>
            ${chartBodyHtml}
            <div class="gchart-footer">
                <div class="gchart-legend">${legendHtml}</div>
                <div class="gchart-total-note">${footerNote}</div>
            </div>
        </div>
    `;
}

function openGroupChartModal(chartId) {
    const payload = groupChartRegistry.get(chartId);
    if (!payload) return;

    const isEmployers = payload.mode === 'employers';
    const modalState = { view: 'vbar', metric: isEmployers ? 'thesi' : 'total', sort: 'desc' };
    const entityTitle = payload.entityTitle || (isEmployers ? 'Τοποθετήσεις' : 'Μαθητευόμενοι');
    const title = `📊 ${payload.groupTitle} — ${entityTitle} ανά ${payload.subgroupLabel}`;

    const renderIntoModal = () => {
        const contentEl = document.getElementById('modalContent');
        if (!contentEl) return;
        contentEl.innerHTML = isEmployers
            ? buildEmployerGroupChartModalHtml(payload, modalState)
            : buildGroupChartModalHtml(payload, modalState);

        contentEl.querySelectorAll('[data-gchart-view]').forEach(btn => {
            btn.addEventListener('click', () => {
                modalState.view = btn.getAttribute('data-gchart-view');
                renderIntoModal();
            });
        });
        contentEl.querySelectorAll('[data-gchart-metric]').forEach(btn => {
            btn.addEventListener('click', () => {
                modalState.metric = btn.getAttribute('data-gchart-metric');
                renderIntoModal();
            });
        });
        contentEl.querySelectorAll('[data-gchart-sort]').forEach(btn => {
            btn.addEventListener('click', () => {
                modalState.sort = btn.getAttribute('data-gchart-sort');
                renderIntoModal();
            });
        });
    };

    openModal(title, '', null, { gchart: true });
    renderIntoModal();
}

// --- 7.2. Διαχείριση Modals (Άνοιγμα, Κλείσιμο & Καρτέλα Δημιουργού) ---

// Άνοιγμα του κεντρικού modal με επιλογή συμπαγούς πλάτους (compact / gchart)
function openModal(titleText, bodyHtml, tmimaId, { compact = false, gchart = false } = {}) {
    state.selectedTmimaId = tmimaId;
    document.querySelectorAll('tr.tmima-row').forEach(tr => {
        tr.classList.toggle('active-row', tr.getAttribute('data-id') === tmimaId);
    });
    const modalBox = document.querySelector('#modalOverlay .modal-box');
    modalBox?.classList.toggle('modal-compact', Boolean(compact));
    modalBox?.classList.toggle('modal-gchart', Boolean(gchart));
    document.getElementById('modalTitle').textContent = titleText;
    document.getElementById('modalContent').innerHTML = bodyHtml;
    document.getElementById('modalOverlay').style.display = 'flex';
}

// Παράθυρο στοιχείων επικοινωνίας δημιουργού (με κλικ στο badge επικεφαλίδας)
function showAuthorInfoModal() {
    const bodyHtml = `
        <div class="author-modal-list">
            <div class="author-modal-profile">
                <img src="author.jpg" alt="Ραβασόπουλος Γιώργος" class="author-modal-photo">
                <div class="detail-box author-modal-name-box">
                    <div class="detail-label">Ονοματεπώνυμο</div>
                    <div class="detail-val">Ραβασόπουλος Γιώργος</div>
                </div>
            </div>
            <div class="detail-box">
                <div class="detail-label">Ιδιότητα &amp; Φορέας</div>
                <div class="detail-val">Συντονιστής Μεταλυκειακού Έτους - Τάξη Μαθητείας - Περιφερειακή Διεύθυνση Εκπαίδευσης Δυτικής Ελλάδας</div>
            </div>
            <div class="detail-box">
                <div class="detail-label">Email</div>
                <div class="detail-val"><a href="mailto:grav@sch.gr" class="contact-link">✉️ grav@sch.gr</a></div>
            </div>
            <div class="detail-box">
                <div class="detail-label">Τηλέφωνο</div>
                <div class="detail-val"><a href="tel:2610362429" class="contact-link">📞 2610362429</a></div>
            </div>
            <div class="detail-box">
                <div class="detail-label">Κινητό</div>
                <div class="detail-val"><a href="tel:6947734815" class="contact-link">📱 6947734815</a></div>
            </div>
            <div class="detail-box">
                <div class="detail-label">Διεύθυνση</div>
                <div class="detail-val">📍 Ακτή Δυμαίων 25Α &amp; Σκαγιοπουλείου, Τ.Κ. 26222, Πάτρα</div>
            </div>
        </div>
    `;
    openModal('👤 Στοιχεία Επικοινωνίας', bodyHtml, state.selectedTmimaId, { compact: true });
}

// Κλείσιμο του ενεργού modal
function closeModal() {
    document.getElementById('modalOverlay').style.display = 'none';
}

// --- 7.3. Modals Τμήματος (Αναθέσεις Εκπαιδευτικών, Μαθητευόμενοι & Καρτέλα Μαθητή) ---

// Δημιουργία μπάρας στοιχείων τμήματος (Ημέρα, Μ.Ο. Ηλικίας, Άνδρες/Γυναίκες, Διακοπές, ΕΝΕΕΓΥΛ)
function buildSectionDayBarHtml(sec, students = []) {
    const pills = [];
    const dayLabel = sec?.day ? formatDayLabel(sec.day) : '';
    if (dayLabel) {
        pills.push(`<span class="modal-day-pill">📅 Ημέρα διδασκαλίας: <strong>${escapeHTML(dayLabel)}</strong></span>`);
    }

    if (students.length > 0) {
        let ageSum = 0, ageCount = 0;
        let menCount = 0, menAgeSum = 0, menAgeCount = 0;
        let womenCount = 0, womenAgeSum = 0, womenAgeCount = 0;
        let stoppedCount = 0, eneegylCount = 0;

        students.forEach(s => {
            if (isStudentStopped(s)) stoppedCount++;
            if (isStudentEneegyl(s)) eneegylCount++;

            const age = getStudentAge(s);
            if (age !== null) {
                ageSum += age;
                ageCount++;
            }

            const g = normalizeText(cleanKey(s['ΦΥΛΟ'] || s['Φύλο']) || getColByKeywords(s, ['φυλ']));
            if (g.startsWith('α') || g === 'm' || g === 'male') {
                menCount++;
                if (age !== null) {
                    menAgeSum += age;
                    menAgeCount++;
                }
            } else if (g.startsWith('γ') || g.startsWith('θ') || g === 'f' || g === 'female') {
                womenCount++;
                if (age !== null) {
                    womenAgeSum += age;
                    womenAgeCount++;
                }
            }
        });

        const avgAgeText = ageCount > 0 ? `${(ageSum / ageCount).toFixed(1)} έτη` : '—';
        pills.push(`<span class="modal-stat-pill modal-age-pill">🎂 Μ.Ο. Ηλικίας: <strong>${avgAgeText}</strong></span>`);

        const menSub = menAgeCount > 0 ? ` (Μ.Ο. ${(menAgeSum / menAgeCount).toFixed(1)} έτη)` : '';
        const womenSub = womenAgeCount > 0 ? ` (Μ.Ο. ${(womenAgeSum / womenAgeCount).toFixed(1)} έτη)` : '';
        pills.push(`<span class="modal-stat-pill modal-male-pill">👨 Άνδρες: <strong>${menCount}</strong>${menSub}</span>`);
        pills.push(`<span class="modal-stat-pill modal-female-pill">👩 Γυναίκες: <strong>${womenCount}</strong>${womenSub}</span>`);
        pills.push(`<span class="modal-stat-pill modal-stop-pill">⛔ Διακοπές: <strong>${stoppedCount}</strong></span>`);
        pills.push(`<span class="modal-stat-pill modal-eneegyl-pill">🟢 ΕΝΕΕΓΥΛ: <strong>${eneegylCount}</strong></span>`);
    }

    if (!pills.length) return '';
    return `<div class="section-modal-meta">${pills.join('')}</div>`;
}

// Δημιουργία πίνακα αναθέσεων εκπαιδευτικών για επιλεγμένο τμήμα
function buildSectionTeachersTableHtml(tmimaId) {
    const teachers = state.teachersBySection.get(tmimaId) || [];
    if (teachers.length === 0) {
        return '<div class="empty-msg">Δεν βρέθηκαν αναθέσεις εκπαιδευτικών για αυτό το τμήμα (ή δεν έχει φορτωθεί το 2ο αρχείο).</div>';
    }

    // Εκπαιδευτικοί που έχουν «Αποχώρηση» ή «Τροποποίηση Ανάθεσης» στο συγκεκριμένο τμήμα
    const departedTeacherKeys = new Set();
    const modifiedTeacherKeys = new Set();
    teachers.forEach(t => {
        const key = normalizeAm(cleanKey(t['ΑΜ'])) || normalizeText(cleanKey(t['Εκπαιδευτικός']));
        if (!key) return;
        if (isAssignmentDeparture(t)) departedTeacherKeys.add(key);
        else if (isAssignmentModification(t)) modifiedTeacherKeys.add(key);
    });

    return `
        <div class="table-wrap">
            <table>
                <thead>
                    <tr>
                        <th>Εκπαιδευτικός</th><th>Κλάδος</th><th>Ιδιότητα</th><th>ΑΜ</th>
                        <th>Αρ. Πρακτικού</th><th>Ημερομηνία</th><th>Ώρες</th><th>Τύπος</th><th>Έγκριση</th>
                    </tr>
                </thead>
                <tbody>
                    ${teachers.map(t => {
                        const rawAm = cleanKey(t['ΑΜ']);
                        const tName = cleanKey(t['Εκπαιδευτικός']);
                        const teacherKey = normalizeAm(rawAm) || normalizeText(tName);
                        const isDeparted = Boolean((teacherKey && departedTeacherKeys.has(teacherKey)) || isAssignmentDeparture(t));
                        const isModified = !isDeparted && Boolean((teacherKey && modifiedTeacherKeys.has(teacherKey)) || isAssignmentModification(t));
                        const rowClass = isDeparted ? ' class="row-stopped"' : (isModified ? ' class="row-eneegyl"' : '');
                        const info = state.teachersInfoByAm.get(normalizeAm(rawAm)) || state.teachersInfoByName.get(normalizeText(tName));
                        const contactParts = [];
                        if (info?.phone) {
                            const cleanTel = escapeHTML(info.phone.replace(/\s+/g, ''));
                            contactParts.push(`<a href="tel:${cleanTel}" class="contact-link">📱 ${escapeHTML(info.phone)}</a>`);
                        }
                        if (info?.email) {
                            const safeMail = escapeHTML(info.email);
                            contactParts.push(`<a href="mailto:${safeMail}" class="contact-link">✉️ ${safeMail}</a>`);
                        }
                        const contactHtml = contactParts.length ? `<div class="teacher-contact">${contactParts.join('')}</div>` : '';

                        const secEid = info?.secondEid || cleanKey(t['2η Ειδικότητα'] || t['2Η ΕΙΔΙΚΟΤΗΤΑ']);
                        const secondEidHtml = secEid
                            ? `<div class="second-eid"> ${escapeHTML(secEid)}</div>`
                            : '';
                        const eaeHtml = isTeacherEae(t)
                            ? `<div><span class="badge badge-eae" title="Εκπαιδευτικός Ειδικής Αγωγής (ΕΑΕ)">Ειδική Αγωγή (ΕΑΕ)</span></div>`
                            : '';

                        const nameHtml = teacherKey
                            ? `<button type="button" class="student-link" data-teacher-details-key="${escapeHTML(teacherKey)}" data-back-tmima="${escapeHTML(tmimaId)}">${escapeHTML(tName)}</button>`
                            : `<strong>${escapeHTML(tName)}</strong>`;

                        return `
                            <tr${rowClass}>
                                <td>${nameHtml}${contactHtml}</td>
                                <td>${escapeHTML(t['Κλάδος'])}${secondEidHtml}${eaeHtml}</td>
                                <td>${escapeHTML(t['Ιδιότητα'])}</td>
                                <td>${escapeHTML(rawAm)}</td>
                                <td>${escapeHTML(t['Αρ. Πρακτικού'])}</td>
                                <td>${escapeHTML(formatDate(t['Ημερομηνία']))}</td>
                                <td>${escapeHTML(t['Ώρες'])}</td>
                                <td>${escapeHTML(t['Τύπος'])}</td>
                                <td><span class="badge ${cleanKey(t['Έγκριση']) === 'ΝΑΙ' ? 'badge-ok' : 'badge-stop'}">${escapeHTML(t['Έγκριση'])}</span></td>
                            </tr>
                        `;
                    }).join('')}
                </tbody>
            </table>
        </div>
    `;
}

// Modal αναθέσεων εκπαιδευτικών για επιλεγμένο τμήμα
function showTeachers(tmimaId) {
    const sec = state.allSections.find(s => s.id === tmimaId);
    const subtitle = sec ? ` — ${sec.epal} (${sec.eid})` : '';
    const teachers = state.teachersBySection.get(tmimaId) || [];
    const students = state.studentsBySection.get(tmimaId) || [];
    const dayBarHtml = buildSectionDayBarHtml(sec, students);

    const bodyHtml = dayBarHtml + buildSectionTeachersTableHtml(tmimaId);
    openModal(`👨‍🏫 Αναθέσεις Εκπαιδευτικών — Τμήμα ${tmimaId} (${teachers.length})${subtitle}`, bodyHtml, tmimaId);
}

// Modal καταλόγου μαθητευομένων για επιλεγμένο τμήμα
function showStudents(tmimaId) {
    const sec = state.allSections.find(s => s.id === tmimaId);
    const subtitle = sec ? ` — ${sec.epal} (${sec.eid})` : '';
    const students = state.studentsBySection.get(tmimaId) || [];
    const dayBarHtml = buildSectionDayBarHtml(sec, students);

    const bodyHtml = dayBarHtml + (students.length > 0 ? `
        <div class="table-wrap">
            <table class="students-modal-table">
                <colgroup>
                    <col style="width:5%">
                    <col style="width:16%">
                    <col style="width:14%">
                    <col style="width:8%">
                    <col style="width:6%">
                    <col style="width:13%">
                    <col style="width:22%">
                    <col style="width:16%">
                </colgroup>
                <thead>
                    <tr>
                        <th class="col-center">Α/Α</th><th>Επώνυμο</th><th>Όνομα</th><th>Φύλο</th><th class="col-center">Ηλικία</th>
                        <th>Κινητό</th><th>Email</th><th>Ενεργός</th>
                    </tr>
                </thead>
                <tbody>
                    ${students.map((s, idx) => {
                        const rawStop = cleanKey(
                            s['ΗΜΕΡΟΜΗΝΙΑ ΔΙΑΚΟΠΗΣ'] ||
                            s['ΗΜ/ΝΙΑ ΔΙΑΚΟΠΗΣ'] ||
                            s['ΗΜ. ΔΙΑΚΟΠΗΣ'] ||
                            s['ΔΙΑΚΟΠΗ']
                        ) || getColByKeywords(s, ['διακοπ']);

                        const formattedStop = formatDate(rawStop);
                        const isActive = !formattedStop || formattedStop === '-' || formattedStop === '—';
                        const isEneegyl = cleanKey(s['ΕΝΕΕΓΥΛ']).toUpperCase() === 'ΝΑΙ';
                        const gender = cleanKey(s['ΦΥΛΟ'] || s['Φύλο']) || getColByKeywords(s, ['φυλ']) || '—';
                        const age = getStudentAge(s);
                        const ageDisplay = age !== null ? escapeHTML(String(age)) : '—';

                        const rawPhone = cleanKey(s['ΚΙΝΗΤΟ'] || s['ΤΗΛΕΦΩΝΟ']);
                        const phoneHtml = rawPhone
                            ? `<a href="tel:${escapeHTML(rawPhone.replace(/\s+/g, ''))}" class="contact-link">${escapeHTML(rawPhone)}</a>`
                            : '—';

                        const rawEmail = cleanKey(s['EMAIL']);
                        const emailHtml = rawEmail
                            ? `<a href="mailto:${escapeHTML(rawEmail)}" class="contact-link">${escapeHTML(rawEmail)}</a>`
                            : '—';

                        // Χρωματισμός γραμμής: Κόκκινο για διακοπή, Πράσινο για ΕΝΕΕΓΥΛ
                        let rowStyle = '';
                        let firstCellStyle = '';
                        if (!isActive) {
                            rowStyle = 'style="background-color: #fef2f2;"';
                            firstCellStyle = 'style="border-left: 5px solid #dc2626; font-weight: 700; color: #991b1b;"';
                        } else if (isEneegyl) {
                            rowStyle = 'style="background-color: #dcfce7;"';
                            firstCellStyle = 'style="border-left: 5px solid #16a34a; font-weight: 700; color: #166534;"';
                        }

                        const eneegylTag = isEneegyl
                            ? `<span class="badge badge-eneegyl">ΕΝΕΕΓΥΛ</span>`
                            : '';

                        return `
                            <tr ${rowStyle}>
                                <td class="col-center" ${firstCellStyle}>${idx + 1}</td>
                                <td>
                                    <button type="button" class="student-link" data-tmima="${escapeHTML(tmimaId)}" data-idx="${idx}">
                                        ${escapeHTML(s['ΕΠΩΝΥΜΟ'])}
                                    </button>
                                </td>
                                <td>
                                    <button type="button" class="student-link" data-tmima="${escapeHTML(tmimaId)}" data-idx="${idx}">
                                        ${escapeHTML(s['ΟΝΟΜΑ'])}
                                    </button>
                                </td>
                                <td>${escapeHTML(gender)}</td>
                                <td class="col-center">${ageDisplay}</td>
                                <td>${phoneHtml}</td>
                                <td>${emailHtml}</td>
                                <td>
                                    <div class="status-badges-wrap">
                                        <span class="badge ${isActive ? 'badge-ok' : 'badge-stop'}" title="${!isActive ? 'Διακοπή: ' + escapeHTML(formattedStop) : 'Ενεργός μαθητευόμενος'}">
                                            ${isActive ? 'ΝΑΙ' : 'ΟΧΙ (' + escapeHTML(formattedStop) + ')'}
                                        </span>
                                        ${eneegylTag}
                                    </div>
                                </td>
                            </tr>
                        `;
                    }).join('')}
                </tbody>
            </table>
        </div>`
        : '<div class="empty-msg">Δεν βρέθηκαν μαθητευόμενοι για αυτό το τμήμα (ή δεν έχει φορτωθεί το 3ο αρχείο).</div>');

    const teachers = state.teachersBySection.get(tmimaId) || [];
    const teachersSectionHtml = `
        <h3 class="teacher-modal-subtitle">👨‍🏫 Αναθέσεις Εκπαιδευτικών — Τμήμα ${escapeHTML(tmimaId)} (${teachers.length})</h3>
        ${buildSectionTeachersTableHtml(tmimaId)}
    `;

    openModal(`🎓 Μαθητευόμενοι — Τμήμα ${tmimaId} (${students.length})${subtitle}`, bodyHtml + teachersSectionHtml, tmimaId);
}

// Άνοιγμα αναλυτικής καρτέλας μαθητευόμενου από τη λίστα τμήματος
function showStudentDetails(tmimaId, studentIdx) {
    const students = state.studentsBySection.get(tmimaId) || [];
    const student = students[studentIdx];
    if (!student) return;
    openStudentRecordModal(student, tmimaId);
}

// Δημιουργία πλέγματος πεδίων (key-value cards) για καρτέλα μαθητή ή εκπαιδευτικού
function buildRecordDetailsGridHtml(recordObj, excludedFields = []) {
    // Κανονικοποίηση κλειδιών (μετατροπή τελικού 'ς' σε 'σ')
    const cleanFieldKey = (k) => normalizeText(k).replace(/ς/g, 'σ');

    return Object.entries(recordObj)
        .filter(([key]) => {
            const norm = cleanFieldKey(key);
            return norm !== '' && !excludedFields.some(ex => norm === ex || norm.includes(ex));
        })
        .map(([key, rawVal]) => {
            const normKey = cleanFieldKey(key);
            let val = cleanKey(rawVal);

            // 1. Το πεδίο ΑΙΤΗΣΗ μένει αυστηρά αριθμός
            if (normKey === 'αιτηση' || normKey.includes('αιτηση')) {
                val = val ? String(Number(val) || val) : '';
            }
            // 2. Μετατροπή ημερομηνιών σε ηη/μμ/εεεε
            else if (val && (/^\d{5}$/.test(val) || /^\d{4}-\d{1,2}-\d{1,2}/.test(val))) {
                val = formatDate(val);
            }

            let displayVal = val ? escapeHTML(val) : '—';

            // 3. Ενεργοί σύνδεσμοι (link, τηλέφωνο, email)
            if (val && normKey.includes('αναλυτικη εικονα')) {
                const href = /^https?:\/\//i.test(val) ? val : `https://${val}`;
                displayVal = `<a href="${escapeHTML(href)}" target="_blank" rel="noopener noreferrer" class="contact-link">🔗 Προβολή Αναλυτικής Εικόνας</a>`;
            } else if (val && (normKey.includes('τηλεφ') || normKey.includes('κινητ'))) {
                displayVal = `<a href="tel:${escapeHTML(val.replace(/\s+/g, ''))}" class="contact-link">📱 ${escapeHTML(val)}</a>`;
            } else if (val && normKey.includes('mail')) {
                displayVal = `<a href="mailto:${escapeHTML(val)}" class="contact-link">✉️ ${escapeHTML(val)}</a>`;
            } else if (val && /^https?:\/\//i.test(val)) {
                displayVal = `<a href="${escapeHTML(val)}" target="_blank" rel="noopener noreferrer" class="contact-link">🔗 ${escapeHTML(val)}</a>`;
            }

            const toGreekMatch = (str) => normalizeText(str)
                .replace(/ς/g, 'σ')
                .replace(/[\u200B-\u200D\uFEFF]/g, '')
                .replace(/[a-z]/g, ch => ({
                    a: 'α', b: 'β', e: 'ε', h: 'η', i: 'ι', k: 'κ',
                    m: 'μ', n: 'ν', o: 'ο', p: 'ρ', t: 'τ', x: 'χ', y: 'υ', z: 'ζ'
                }[ch] || ch));

            const greekKey = toGreekMatch(key);
            const compactKey = greekKey.replace(/[^α-ω0-9]/g, '');
            const greekVal = toGreekMatch(val);
            const isPositiveVal = Boolean(greekVal && greekVal !== 'οχι' && greekVal !== '0' && greekVal !== '-' && greekVal !== '—');

            let boxExtraClass = '';
            let boxInlineStyle = '';
            let labelInlineStyle = '';
            let valInlineStyle = '';

            if (
                ((compactKey.includes('ειδικησαγωγησ') || compactKey.includes('ειδικηαγωγη') || compactKey === 'εαε') && isPositiveVal) ||
                (compactKey.includes('ενεεγυλ') && isPositiveVal)
            ) {
                boxExtraClass = ' detail-box-green';
                boxInlineStyle = ' style="background: linear-gradient(180deg, #dcfce7 0%, #bbf7d0 100%); border-color: #4ade80; border-left-color: #16a34a;"';
                labelInlineStyle = ' style="color: #15803d;"';
                valInlineStyle = ' style="color: #166534; font-weight: 700;"';
            } else if (compactKey.includes('διακοπ') && isPositiveVal) {
                boxExtraClass = ' detail-box-red';
                boxInlineStyle = ' style="background: linear-gradient(180deg, #fef2f2 0%, #fee2e2 100%); border-color: #fca5a5; border-left-color: #dc2626;"';
                labelInlineStyle = ' style="color: #b91c1c;"';
                valInlineStyle = ' style="color: #991b1b; font-weight: 700;"';
            }

            return `
                <div class="detail-box${boxExtraClass}"${boxInlineStyle}>
                    <div class="detail-label"${labelInlineStyle}>${escapeHTML(key)}</div>
                    <div class="detail-val"${valInlineStyle}>${displayVal}</div>
                </div>
            `;
        }).join('');
}

// Modal αναλυτικής καρτέλας μαθητευόμενου (με φιλτράρισμα εσωτερικών/οικονομικών πεδίων)
function openStudentRecordModal(student, tmimaId = '') {
    const fullName = `${cleanKey(student['ΕΠΩΝΥΜΟ'] || student['Επώνυμο'])} ${cleanKey(student['ΟΝΟΜΑ'] || student['Όνομα'])}`.trim();
    const stopped = isStudentStopped(student);

    const excludedFields = [
        'κωδικοσ isced',
        'παρουσιεσ εργ',
        'κανονικεσ αδειεσ',
        'απουσιεσ',
        'κλειστοσ εργοδοτησ',
        'παρουσιεσ διδασκ',
        'δικαιολογημενεσ',
        'αδικαιολογητεσ',
        'ημ/νια πιθανησ ολοκληρωσησ',
        'ημ/νια ολοκληρωσησ μαθηματων',
        'mis',
        'αναρρ. σε εργασιμη',
        'αργια/μη εργασιμη',
        'τελευταια καταχωρημενη ημ/νια',
        'υπολοιπο παρουσιων',
        'πληρωτεο ποσο',
        'υπολοιπο ποσο',
        'συνολικο ποσο'
    ];

    const fieldsHtml = buildRecordDetailsGridHtml(student, excludedFields);

    const bodyHtml = `
        <div class="student-card-header">
            ${tmimaId ? `<button type="button" class="btn btn-secondary" id="backToStudentsBtn" data-tmima="${escapeHTML(tmimaId)}">
                ⬅ Πίσω στους μαθητευόμενους του τμήματος
            </button>` : '<span></span>'}
            <span class="badge ${stopped ? 'badge-stop' : 'badge-ok'}">
                ${stopped ? '⛔ Διακοπή Μαθητείας' : '✔ Ενεργός Μαθητευόμενος'}
            </span>
        </div>
        <div class="student-details-grid">
            ${fieldsHtml}
        </div>
    `;

    openModal(`👤 Καρτέλα Μαθητευόμενου — ${fullName}`, bodyHtml, tmimaId);
}


// --- 7.4. Εορταστικό Εφέ Δεκεμβρίου / Ιανουαρίου & Ρολόι Επικεφαλίδας ---

// Εμφάνιση τρέχουσας ημερομηνίας & ώρας στην επικεφαλίδα (κάτω από το badge δημιουργού)
function initHeaderLiveClock(container) {
    if (!container || container.querySelector('#headerLiveClock')) return;

    const clockEl = document.createElement('div');
    clockEl.id = 'headerLiveClock';
    clockEl.className = 'header-live-clock';

    const updateClock = () => {
        const now = new Date();
        const dateStr = now.toLocaleDateString('el-GR', {
            weekday: 'long',
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        });
        const formattedDate = dateStr.charAt(0).toLocaleUpperCase('el-GR') + dateStr.slice(1);
        const timeStr = now.toLocaleTimeString('el-GR', {
            hour: '2-digit',
            minute: '2-digit',
            second: '2-digit',
            hour12: false
        });
        clockEl.textContent = `📅 ${formattedDate} • 🕐 ${timeStr}`;
    };

    updateClock();
    setInterval(updateClock, 1000);
    container.appendChild(clockEl);
}

// Αυτόματος υπολογισμός ημερομηνίας Ορθόδοξου Πάσχα (Γρηγοριανό ημερολόγιο, 1900–2099)
function getOrthodoxEasterDate(year) {
    const a = year % 4;
    const b = year % 7;
    const c = year % 19;
    const d = (19 * c + 15) % 30;
    const e = (2 * a + 4 * b - d + 34) % 7;
    const month = Math.floor((d + e + 114) / 31);
    const day = ((d + e + 114) % 31) + 1;
    const dt = new Date(year, month - 1, day);
    dt.setDate(dt.getDate() + 13);
    return dt;
}

// Καθορισμός ενεργού εποχικού / εορταστικού θέματος (5 αυτόματες περίοδοι + προεπισκόπηση με ?theme=...)
function getActiveSeasonalTheme(now = new Date()) {
    const THEMES = {
        xmas: {
            id: 'xmas',
            label: '🎄 Καλές Γιορτές!',
            symbols: ['❄', '❅', '❆', '✦', '❄', '✧'],
            variants: ['', 'flake-gold', 'flake-ice'],
            count: 42
        },
        newyear: {
            id: 'newyear',
            label: '🎉 Καλή Χρονιά!',
            symbols: ['✦', '★', '✧', '◆', '●', '✨'],
            variants: ['flake-gold', 'flake-crimson', 'flake-emerald', 'flake-ice', 'flake-violet'],
            count: 44
        },
        easter: {
            id: 'easter',
            label: '🐣 Καλό Πάσχα!',
            symbols: ['🌸', '🌼', '✿', '❀', '✦', '✧'],
            variants: ['flake-rose', 'flake-gold', 'flake-emerald'],
            count: 36
        },
        summer: {
            id: 'summer',
            label: '☀️ Καλό Καλοκαίρι!',
            symbols: ['☀', '✦', '✧', '✺', '☀', '✧'],
            variants: ['flake-gold', 'flake-ice', 'flake-sun'],
            count: 34
        },
        school: {
            id: 'school',
            label: '🎓 Καλή Σχολική Χρονιά!',
            symbols: ['🍂', '🍁', '✦', '✧', '🍂', '★'],
            variants: ['flake-autumn', 'flake-gold', 'flake-crimson'],
            count: 36
        }
    };

    // Δυνατότητα προεπισκόπησης μέσω URL: ?theme=xmas | newyear | easter | summer | school
    try {
        const param = new URLSearchParams(window.location.search).get('theme')?.toLowerCase();
        if (param && THEMES[param]) return { ...THEMES[param], forcedPreview: true };
    } catch {}

    const y = now.getFullYear();
    const m = now.getMonth() + 1; // 1..12
    const d = now.getDate();

    // 1. Χριστούγεννα: 1 Δεκ. – 31 Δεκ.
    if (m === 12) return THEMES.xmas;

    // 2. Πρωτοχρονιά: 1 Ιαν. – 15 Ιαν.
    if (m === 1 && d <= 15) return THEMES.newyear;

    // 3. Ορθόδοξο Πάσχα: 7 ημέρες πριν – 7 ημέρες μετά την Κυριακή του Πάσχα
    const easter = getOrthodoxEasterDate(y);
    const todayMid = new Date(y, now.getMonth(), d);
    const diffDays = Math.round((todayMid - easter) / 86400000);
    if (diffDays >= -7 && diffDays <= 7) {
        return {
            ...THEMES.easter,
            label: diffDays >= 0 ? '🐣 Χριστός Ανέστη!' : '🐣 Καλό Πάσχα!'
        };
    }

    // 4. Καλοκαίρι: 21 Ιουν. – 31 Αυγ.
    if ((m === 6 && d >= 21) || m === 7 || m === 8) return THEMES.summer;

    // 5. Έναρξη Σχολικού Έτους: 1 Σεπτ. – 30 Σεπτ.
    if (m === 9) return THEMES.school;

    return null;
}

// Αρχικοποίηση εποχικών εφέ (5 περίοδοι με On/Off) & ρολογιού επικεφαλίδας
function initDecemberFestiveEffect() {
    const headerFlex = document.querySelector('.header-top-flex');
    const authorWrap = headerFlex?.querySelector('.header-author-meta') || headerFlex?.querySelector('.author-badge')?.parentElement || null;

    const activeTheme = getActiveSeasonalTheme(new Date());

    if (activeTheme) {
        document.body.classList.add('is-december', 'festive-active', `festive-theme-${activeTheme.id}`);

        let centerWrap = headerFlex?.querySelector('.header-center-meta') || null;
        if (headerFlex && authorWrap && !centerWrap) {
            centerWrap = document.createElement('div');
            centerWrap.className = 'header-center-meta';
            headerFlex.insertBefore(centerWrap, authorWrap);
        }

        // 1. Κινούμενα εποχικά στοιχεία (νιφάδες, κομφετί, άνθη, ηλιαχτίδες, φύλλα)
        if (!document.getElementById('decemberFestiveBg')) {
            const layer = document.createElement('div');
            layer.id = 'decemberFestiveBg';
            layer.className = `december-festive-bg festive-bg-${activeTheme.id}`;
            layer.setAttribute('aria-hidden', 'true');

            const { symbols, variants, count } = activeTheme;
            const frag = document.createDocumentFragment();

            for (let i = 0; i < count; i++) {
                const flake = document.createElement('span');
                const variant = variants[i % variants.length];
                flake.className = variant ? `festive-flake ${variant}` : 'festive-flake';
                flake.textContent = symbols[i % symbols.length];

                const left = ((i * 29 + 7) % 97) + 1;
                const size = 14 + ((i * 7) % 15);
                const duration = 10 + ((i * 3) % 11);
                const delay = -((i * 2.3) % duration);
                const drift = (i % 2 === 0 ? 1 : -1) * (22 + (i % 5) * 11);
                const opacity = (0.45 + (i % 4) * 0.1).toFixed(2);

                flake.style.left = `${left}%`;
                flake.style.fontSize = `${size}px`;
                flake.style.setProperty('--fall-dur', `${duration}s`);
                flake.style.setProperty('--fall-delay', `${delay.toFixed(1)}s`);
                flake.style.setProperty('--drift-x', `${drift}px`);
                flake.style.setProperty('--flake-opacity', opacity);
                frag.appendChild(flake);
            }

            layer.appendChild(frag);
            document.body.prepend(layer);
        }

        // 2. Διαδραστική εποχική ετικέτα On/Off στο header banner
        if (centerWrap && !centerWrap.querySelector('.festive-banner-pill')) {
            const storageKey = 'decemberFestiveEnabled';
            let isEnabled = Boolean(activeTheme.forcedPreview);
            if (!activeTheme.forcedPreview) {
                try {
                    const saved = localStorage.getItem(storageKey);
                    if (saved === 'true') isEnabled = true;
                } catch {}
            }

            const pill = document.createElement('button');
            pill.type = 'button';
            pill.className = 'festive-banner-pill';
            pill.innerHTML = `${activeTheme.label} <span class="festive-toggle-dot" aria-hidden="true"></span>`;

            const applyFestiveState = (enabled) => {
                document.body.classList.toggle('festive-off', !enabled);
                pill.classList.toggle('is-off', !enabled);
                pill.setAttribute('aria-pressed', String(enabled));
                pill.title = enabled
                    ? 'Εποχικό εφέ: Ενεργό (κλικ για απενεργοποίηση)'
                    : 'Εποχικό εφέ: Ανενεργό (κλικ για ενεργοποίηση)';
            };

            applyFestiveState(isEnabled);

            pill.addEventListener('click', () => {
                isEnabled = !isEnabled;
                applyFestiveState(isEnabled);
                try { localStorage.setItem(storageKey, String(isEnabled)); } catch {}
            });

            centerWrap.appendChild(pill);
        }
    }

    // 3. Τρέχουσα ημερομηνία & ώρα κάτω από το badge δημιουργού
    initHeaderLiveClock(authorWrap);
}

// ============================================================
// 8. EVENT LISTENERS (ΕΚΚΙΝΗΣΗ, ΦΟΡΤΩΣΗ, ΦΙΛΤΡΑ, ΕΚΤΥΠΩΣΗ & MODALS)
// ============================================================

// --- 8.1. Εκκίνηση εφαρμογής & φόρτωση αρχείων Excel ---
window.addEventListener('DOMContentLoaded', () => {
    _syncLayoutState();
    initDecemberFestiveEffect();
    const layoutObserver = new MutationObserver(() => _syncLayoutState());
    const bannerEl = document.querySelector('.page-header-banner');
    const aboutEl = document.querySelector('#tab-help');
    if (bannerEl) layoutObserver.observe(bannerEl, { childList: true, characterData: true, attributes: true, subtree: true });
    if (aboutEl) layoutObserver.observe(aboutEl, { childList: true, characterData: true, attributes: true, subtree: true });
    autoLoadExcelFiles();
});

// Χειροκίνητη επιλογή / ενημέρωση των αρχείων Excel από την καρτέλα Ρυθμίσεις
document.getElementById('multiFiles').addEventListener('change', async (e) => {
    const files = Array.from(e.target.files);
    if (!files.length) return;

    showLoadingOverlay(`Έναρξη φόρτωσης ${files.length} αρχείων... Παρακαλώ περιμένετε.`);
    await waitForNextPaint();

    try {
        const parsedResults = await Promise.all(files.map(async (file) => {
            try {
                const buf = await file.arrayBuffer();
                const parsed = await parseXlsxBuffer(buf);
                return { file, parsed, err: null };
            } catch (err) {
                return { file, parsed: null, err };
            }
        }));

        const nowStr = formatSavedDateTime(new Date().toISOString());
        const saveTasks = [];
        for (const { file, parsed, err } of parsedResults) {
            if (err) {
                alert(`Σφάλμα στο αρχείο ${file.name}: ${err.message}`);
                continue;
            }
            const fname = normalizeText(file.name);
            const firstRow = parsed.at(0) || {};
            const matchedCfg =
                FILE_CONFIGS.find(cfg => cfg.matchName(fname)) ||
                FILE_CONFIGS.find(cfg => cfg.matchRow(firstRow));
            if (matchedCfg) {
                state.datasets[matchedCfg.key] = parsed;
                saveTasks.push(saveDatasetToDb(matchedCfg.key, parsed, file.name));
                updateFileStatus(matchedCfg.index, matchedCfg.label, parsed.length, true, `Αποθηκευμένο τοπικά: ${file.name} (${nowStr})`);
            }
        }
        await Promise.all(saveTasks);
        await refreshSavedDataBanner();
        showLoadingOverlay('Επεξεργασία και εμφάνιση δεδομένων... Παρακαλώ περιμένετε.');
        await waitForNextPaint();
        rebuildData();
    } finally {
        e.target.value = '';
        hideLoadingOverlay();
    }
});

// Διαγραφή όλων των τοπικά αποθηκευμένων αρχείων Excel από τον browser
document.getElementById('clearSavedDataBtn')?.addEventListener('click', async () => {
    if (!confirm('Να διαγραφούν όλα τα τοπικά αποθηκευμένα αρχεία Excel από αυτόν τον browser;')) return;
    await clearAllDatasetsFromDb();
    state.datasets = { d1: [], d2: [], d3: [], d4: [], d5: [] };
    FILE_CONFIGS.forEach(cfg => updateFileStatus(cfg.index, cfg.label, 0, false));
    await refreshSavedDataBanner();
    rebuildData();
});

// --- 8.2. Αλληλεπιδράσεις & Φίλτρα Καρτέλας Τμημάτων ---

// Κλικ στον πίνακα τμημάτων (pills εκπαιδευτικών/μαθητών και ομάδες accordion)
document.getElementById('allSectionsTable').addEventListener('click', (e) => {
    if (e.target.closest('.epal-contact-info')) return;

    const teaBtn = e.target.closest('.student-link[data-teacher-details-key]');
    if (teaBtn) {
        showTeacherDetailsModal(
            teaBtn.getAttribute('data-teacher-details-key'),
            teaBtn.getAttribute('data-back-tmima') || ''
        );
        return;
    }

    const pill = e.target.closest('.click-pill');
    if (pill) {
        const id = pill.getAttribute('data-id');
        if (pill.getAttribute('data-action') === 'teachers') showTeachers(id);
        if (pill.getAttribute('data-action') === 'students') showStudents(id);
        return;
    }

    const chartBtn = e.target.closest('.group-chart-btn');
    if (chartBtn) {
        e.stopPropagation();
        openGroupChartModal(chartBtn.getAttribute('data-group-chart-id'));
        return;
    }

    const epalRow = e.target.closest('tr.group-epal');
    if (epalRow) {
        toggleEpal(epalRow.getAttribute('data-epal'), epalRow);
        return;
    }

    const ddeRow = e.target.closest('tr.group-dde');
    if (ddeRow) {
        toggleDde(ddeRow.getAttribute('data-dde'), ddeRow);
        return;
    }

    const pdeRow = e.target.closest('tr.group-pde');
    if (pdeRow) {
        togglePde(pdeRow.getAttribute('data-pde'), pdeRow);
    }
});

Object.entries(MULTI_FILTERS).forEach(([key, cfg]) => {
    const onFilterChanged = () => {
        if (cfg.group === 'tmimata') {
            if (cfg.cascades) updateDependentDropdowns();
            else renderMultiFilterOptions(key);
            applyFilter();
        } else if (cfg.group === 'teachers') {
            if (cfg.cascades) updateTeacherDependentDropdowns();
            else renderMultiFilterOptions(key);
            renderTeachersDirectory();
        } else if (cfg.group === 'students') {
            if (cfg.cascades) updateStudentDependentDropdowns();
            else renderMultiFilterOptions(key);
            renderStudentsDirectory();
        } else if (cfg.group === 'employers') {
            if (cfg.cascades) updateEmployerDependentDropdowns();
            else renderMultiFilterOptions(key);
            renderEmployersDirectory();
        } else if (cfg.group === 'stats') {
            if (cfg.cascades) updateStatsDependentDropdowns();
            else renderMultiFilterOptions(key);
            renderStatsTab();
        }
    };

    document.getElementById(cfg.btnId)?.addEventListener('click', (e) => {
        e.stopPropagation();
        const menu = document.getElementById(cfg.menuId);
        const isOpen = menu && menu.style.display !== 'none';
        setMultiFilterOpen(key, !isOpen);
    });

    document.getElementById(cfg.searchId)?.addEventListener('input', () => renderMultiFilterOptions(key));

    document.getElementById(cfg.optionsId)?.addEventListener('change', (e) => {
        const cb = e.target;
        if (!cb || cb.type !== 'checkbox') return;
        const f = state.multiFilters[key];
        if (cb.checked) {
            f.selected.add(cb.value);
            if (f.available.length > 0 && f.selected.size === f.available.length) f.allSelected = true;
        } else {
            f.allSelected = false;
            f.selected.delete(cb.value);
        }
        cb.closest('.multi-select-option')?.classList.toggle('is-checked', cb.checked);
        if (cfg.cascades) {
            onFilterChanged();
        } else {
            updateMultiFilterLabel(key);
            if (cfg.group === 'tmimata') applyFilter();
            else if (cfg.group === 'teachers') renderTeachersDirectory();
            else if (cfg.group === 'students') renderStudentsDirectory();
            else if (cfg.group === 'employers') renderEmployersDirectory();
            else if (cfg.group === 'stats') renderStatsTab();
        }
    });

    document.getElementById(cfg.selectAllId)?.addEventListener('click', () => {
        const f = state.multiFilters[key];
        const query = normalizeText(document.getElementById(cfg.searchId)?.value || '');
        if (!query) {
            f.allSelected = true;
            f.selected = new Set(f.available);
        } else {
            f.available
                .filter(val => normalizeText(val).includes(query))
                .forEach(val => f.selected.add(val));
            if (f.available.length > 0 && f.selected.size === f.available.length) f.allSelected = true;
        }
        onFilterChanged();
    });

    document.getElementById(cfg.clearId)?.addEventListener('click', () => {
        const f = state.multiFilters[key];
        f.allSelected = false;
        f.selected.clear();
        const searchEl = document.getElementById(cfg.searchId);
        if (searchEl) searchEl.value = '';
        onFilterChanged();
    });
});

document.addEventListener('click', (e) => {
    if (!e.target?.closest?.('.multi-select-dropdown')) closeAllMultiFilters();
});

document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeAllMultiFilters();
});

document.getElementById('statusFilter').addEventListener('change', applyFilter);
document.getElementById('searchInput').addEventListener('input', debounce(applyFilter, 150));

document.getElementById('resetFiltersBtn').addEventListener('click', () => {
    ['statusFilter', 'searchInput'].forEach(id => {
        document.getElementById(id).value = '';
    });
    resetMultiFilterGroup('tmimata');
    updateDependentDropdowns();
    syncActiveFilterHighlights();
    applyFilter();
});

// --- 8.3. Εκτύπωση & Έλεγχος Modals ---

document.getElementById('printBtn').addEventListener('click', () => window.print());
document.getElementById('sectionsGroupedBtn')?.addEventListener('click', () => {
    if (state.sectionsGrouped) return;
    state.sectionsGrouped = true;
    renderGroupedTable(state.currentFiltered);
});
document.getElementById('sectionsUngroupedBtn')?.addEventListener('click', () => {
    if (!state.sectionsGrouped) return;
    state.sectionsGrouped = false;
    renderGroupedTable(state.currentFiltered);
});
document.getElementById('expandAllBtn').addEventListener('click', () => toggleAllGroups(false));
document.getElementById('collapseAllBtn').addEventListener('click', () => toggleAllGroups(true));
document.getElementById('authorBadgeBtn')?.addEventListener('click', showAuthorInfoModal);
document.getElementById('modalCloseBtn').addEventListener('click', closeModal);
document.getElementById('modalOverlay').addEventListener('click', (e) => {if (e.target.id === 'modalOverlay') closeModal();});
document.getElementById('modalContent').addEventListener('click', (e) => {
    const teaBtn = e.target.closest('[data-teacher-details-key]');
    if (teaBtn) {
        showTeacherDetailsModal(
            teaBtn.getAttribute('data-teacher-details-key'),
            teaBtn.getAttribute('data-back-tmima') || ''
        );
        return;
    }

    const stuBtn = e.target.closest('.student-link[data-tmima][data-idx]');
    if (stuBtn) {
        const tmimaId = stuBtn.getAttribute('data-tmima');
        const idx = Number(stuBtn.getAttribute('data-idx'));
        showStudentDetails(tmimaId, idx);
        return;
    }

    const backStuBtn = e.target.closest('#backToStudentsBtn');
    if (backStuBtn) {
        showStudents(backStuBtn.getAttribute('data-tmima'));
        return;
    }

    const backTeaBtn = e.target.closest('#backToTeachersBtn');
    if (backTeaBtn) {
        showTeachers(backTeaBtn.getAttribute('data-tmima'));
    }
});


document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeModal();
});

// ============================================================
// 9. ΣΤΑΤΙΣΤΙΚΟ ΤΑΜΠΛΟ (ΥΠΟΛΟΓΙΣΜΟΣ, ΚΑΡΤΕΛΑ ΣΤΑΤΙΣΤΙΚΩΝ & ΕΙΚΟΝΑ .PNG)
// ============================================================

// Κοινός υπολογισμός όλων των στατιστικών δεικτών (8 KPIs, 2 μπάρες προόδου, 16 κάρτες)
function computeStatsData(list, filterSubtitle = 'Συνολική Εικόνα (Όλες οι δομές)') {
    const pdeCount = new Set(list.map(x => x.pde)).size;
    const ddeCount = new Set(list.map(x => x.dde)).size;
    const epalCount = new Set(list.map(x => `${x.dde}||${x.epal}`)).size;
    const tmimataCount = list.length;

    const uniqueTeachers = new Set();
    const teacherSectionsMap = new Map();
    let totalStudents = 0, stoppedStudents = 0, eneegylStudents = 0;
    let menCount = 0, womenCount = 0;
    let totalApprovedSeats = 0, totalHours = 0, lowSectionsCount = 0;
    let ageSum = 0, ageCount = 0;

    const ageGroups = { '18–20': 0, '21–25': 0, '26–35': 0, '35+': 0 };
    const monthNames = ['Ιαν', 'Φεβ', 'Μαρ', 'Απρ', 'Μαϊ', 'Ιουν', 'Ιουλ', 'Αυγ', 'Σεπ', 'Οκτ', 'Νοε', 'Δεκ'];
    const stopMonthMap = new Map();

    const eidMap = new Map();
    const dayMap = new Map();
    const pdeStatsMap = new Map();
    const ddeStatsMap = new Map();
    const epalStatsMap = new Map();
    const kladosMap = new Map();
    const pdeAgeMap = new Map();
    const ddeAgeMap = new Map();
    const epalAgeMap = new Map();
    const eidAgeMap = new Map();
    let noTeacherSections = 0, totalAssignments = 0, approvedAssignments = 0;

    const addAgeStat = (mapObj, key, ageVal) => {
        if (!key) return;
        const entry = mapObj.get(key) || { sum: 0, count: 0 };
        entry.sum += ageVal;
        entry.count += 1;
        mapObj.set(key, entry);
    };

    list.forEach(sec => {
        const stus = state.studentsBySection.get(sec.id) || [];
        const teachers = state.teachersBySection.get(sec.id) || [];
        const stopped = sec.stoppedCount;
        const active = stus.length - stopped;

        totalStudents += stus.length;
        stoppedStudents += stopped;
        eneegylStudents += sec.eneegylCount;
        if (active < 5) lowSectionsCount++;
        if (teachers.length === 0) noTeacherSections++;

        const approvedNum = Number(String(sec.egkrisi || '').replace(/\D+/g, ''));
        if (approvedNum > 0) totalApprovedSeats += approvedNum;

        stus.forEach(s => {
            const g = normalizeText(cleanKey(s['ΦΥΛΟ'] || s['Φύλο']) || getColByKeywords(s, ['φυλ']));
            if (g.startsWith('α') || g === 'm' || g === 'male') menCount++;
            else if (g.startsWith('γ') || g.startsWith('θ') || g === 'f' || g === 'female') womenCount++;

            // Ηλικία από ΗΜ/ΝΙΑ ΓΕΝΝΗΣΗΣ
            const age = getStudentAge(s);
            if (age !== null && age >= 16 && age <= 75) {
                ageSum += age;
                ageCount++;
                if (age <= 20) ageGroups['18–20']++;
                else if (age <= 25) ageGroups['21–25']++;
                else if (age <= 35) ageGroups['26–35']++;
                else ageGroups['35+']++;

                addAgeStat(pdeAgeMap, sec.pde, age);
                addAgeStat(ddeAgeMap, sec.dde, age);
                addAgeStat(epalAgeMap, sec.epal, age);
                addAgeStat(eidAgeMap, sec.eid, age);
            }

            // Μήνας Διακοπής
            if (isStudentStopped(s)) {
                const rawStop = cleanKey(s['ΗΜΕΡΟΜΗΝΙΑ ΔΙΑΚΟΠΗΣ'] || s['ΗΜ/ΝΙΑ ΔΙΑΚΟΠΗΣ'] || s['ΗΜ. ΔΙΑΚΟΠΗΣ'] || s['ΔΙΑΚΟΠΗ']) || getColByKeywords(s, ['διακοπ']);
                const sDate = parseYearOrDate(rawStop);
                if (sDate && !isNaN(sDate.getMonth())) {
                    const mLabel = monthNames[sDate.getMonth()];
                    stopMonthMap.set(mLabel, (stopMonthMap.get(mLabel) || 0) + 1);
                }
            }
        });

        eidMap.set(sec.eid, (eidMap.get(sec.eid) || 0) + stus.length);

        const dayName = sec.day ? sec.day.split(',').at(0).trim() : 'Χωρίς ημέρα';
        dayMap.set(dayName, (dayMap.get(dayName) || 0) + 1);

        const pdeObj = pdeStatsMap.get(sec.pde) || { active: 0, stopped: 0, total: 0 };
        pdeObj.active += active;
        pdeObj.stopped += stopped;
        pdeObj.total += stus.length;
        pdeStatsMap.set(sec.pde, pdeObj);

        const ddeObj = ddeStatsMap.get(sec.dde) || { active: 0, stopped: 0, total: 0 };
        ddeObj.active += active;
        ddeObj.stopped += stopped;
        ddeObj.total += stus.length;
        ddeStatsMap.set(sec.dde, ddeObj);

        const epalLabel = sec.epal;
        const epalObj = epalStatsMap.get(epalLabel) || { active: 0, stopped: 0, total: 0, sections: 0 };
        epalObj.active += active;
        epalObj.stopped += stopped;
        epalObj.total += stus.length;
        epalObj.sections += 1;
        epalStatsMap.set(epalLabel, epalObj);

        teachers.forEach(t => {
            totalAssignments++;
            if (normalizeText(t['Έγκριση']) === 'ναι') approvedAssignments++;

            const key = normalizeAm(t['ΑΜ']) || normalizeText(t['Εκπαιδευτικός']);
            if (key) {
                uniqueTeachers.add(key);
                if (!teacherSectionsMap.has(key)) teacherSectionsMap.set(key, new Set());
                teacherSectionsMap.get(key).add(sec.id);
            }

            const klados = cleanKey(t['Κλάδος']) || 'Λοιποί';
            kladosMap.set(klados, (kladosMap.get(klados) || 0) + 1);

            const hrs = Number(String(t['Ώρες'] || '').replace(',', '.'));
            if (!isNaN(hrs) && hrs > 0) totalHours += hrs;
        });
    });

    const activeStudents = totalStudents - stoppedStudents;
    const avgStudents = tmimataCount > 0 ? (activeStudents / tmimataCount).toFixed(1) : '0';
    const avgHours = tmimataCount > 0 ? (totalHours / tmimataCount).toFixed(1) : '0';
    const avgAge = ageCount > 0 ? (ageSum / ageCount).toFixed(1) : '—';
    const uniqueTeachersCount = uniqueTeachers.size;
    const studentsPerTeacher = uniqueTeachersCount > 0 ? (activeStudents / uniqueTeachersCount).toFixed(1) : '0';
    const multiSectionTeachers = Array.from(teacherSectionsMap.values()).filter(set => set.size > 1).length;
    const avgAssignmentsPerTeacher = uniqueTeachersCount > 0
        ? (Array.from(teacherSectionsMap.values()).reduce((s, set) => s + set.size, 0) / uniqueTeachersCount).toFixed(1)
        : '0';
    const avgHoursPerTeacher = uniqueTeachersCount > 0 ? (totalHours / uniqueTeachersCount).toFixed(1) : '0';

    const actPct = totalStudents > 0 ? Math.round((activeStudents / totalStudents) * 100) : 0;
    const stopPct = totalStudents > 0 ? (100 - actPct) : 0;
    const fillPct = totalApprovedSeats > 0 ? Math.min(100, Math.round((totalStudents / totalApprovedSeats) * 100)) : 0;
    const uniqueEidCount = eidMap.size;
    const eneegylPct = totalStudents > 0 ? ((eneegylStudents / totalStudents) * 100).toFixed(1) : '0';
    const approvedAssignPct = totalAssignments > 0 ? Math.round((approvedAssignments / totalAssignments) * 100) : 0;

    const topEids = Array.from(eidMap.entries()).sort((a, b) => b.at(1) - a.at(1)).slice(0, 5);
    const topDays = Array.from(dayMap.entries()).sort((a, b) => b.at(1) - a.at(1)).slice(0, 5);
    const topPdes = Array.from(pdeStatsMap.entries()).sort((a, b) => b.at(1).total - a.at(1).total).slice(0, 5);
    const topDdes = Array.from(ddeStatsMap.entries()).sort((a, b) => b.at(1).total - a.at(1).total).slice(0, 5);
    const topEpals = Array.from(epalStatsMap.entries()).sort((a, b) => b.at(1).total - a.at(1).total).slice(0, 5);
    const topKladoi = Array.from(kladosMap.entries()).sort((a, b) => b.at(1) - a.at(1)).slice(0, 5);
    const topStopMonths = Array.from(stopMonthMap.entries()).sort((a, b) => b.at(1) - a.at(1)).slice(0, 5);

    const getTopAvgAge = (mapObj) =>
        Array.from(mapObj.entries())
            .filter(([, v]) => v.count > 0)
            .map(([name, v]) => [name, { avg: v.sum / v.count, count: v.count }])
            .sort((a, b) => b[1].avg - a[1].avg || b[1].count - a[1].count)
            .slice(0, 5);

    const topPdeAvgAge = getTopAvgAge(pdeAgeMap);
    const topDdeAvgAge = getTopAvgAge(ddeAgeMap);
    const topEpalAvgAge = getTopAvgAge(epalAgeMap);
    const topEidAvgAge = getTopAvgAge(eidAgeMap);

    const kpis = [
        { label: 'ΠΔΕ', val: pdeCount, color: '#1e40af' },
        { label: 'ΔΔΕ', val: ddeCount, color: '#1e40af' },
        { label: 'ΕΠΑΛ', val: epalCount, color: '#1e40af' },
        { label: 'ΤΜΗΜΑΤΑ', val: tmimataCount, color: '#1e40af' },
        { label: 'ΕΚΠ/ΚΟΙ', val: uniqueTeachersCount, color: '#0284c7' },
        { label: 'ΜΑΘΗΤΕΣ', val: totalStudents, color: '#16a34a' },
        { label: 'ΕΝΕΕΓΥΛ', val: eneegylStudents, color: '#15803d' },
        { label: 'ΔΙΑΚΟΠΕΣ', val: stoppedStudents, color: '#dc2626' }
    ];

    const metrics6 = [
        { label: 'Μέσος όρος ενεργών μαθητών / τμήμα', val: avgStudents, bg: '#eff6ff', col: '#1e40af' },
        { label: 'Τμήματα με < 5 ενεργούς μαθητές', val: `${lowSectionsCount} (${tmimataCount ? Math.round((lowSectionsCount / tmimataCount) * 100) : 0}%)`, bg: '#fef2f2', col: '#dc2626' },
        { label: 'Σύνολο διδακτικών ωρών αναθέσεων', val: `${Math.round(totalHours)} ώρες`, bg: '#f0f9ff', col: '#0369a1' },
        { label: 'Μέσος όρος ωρών ανά τμήμα', val: `${avgHours} ώρες`, bg: '#f0fdf4', col: '#15803d' }
    ];

    const metrics9 = [
        { label: 'Αναλογία ενεργών μαθητών / εκπ/κό', val: `${studentsPerTeacher} μαθητές`, bg: '#eff6ff', col: '#1e40af' },
        { label: 'Εκπ/κοί με ανάθεση σε >1 τμήματα', val: `${multiSectionTeachers} (${uniqueTeachersCount ? Math.round((multiSectionTeachers / uniqueTeachersCount) * 100) : 0}%)`, bg: '#fffbeb', col: '#b45309' },
        { label: 'Μέσος όρος τμημάτων ανά εκπ/κό', val: `${avgAssignmentsPerTeacher} τμήματα`, bg: '#f0f9ff', col: '#0369a1' },
        { label: 'Μέσος όρος ωρών ανά εκπ/κό', val: `${avgHoursPerTeacher} ώρες`, bg: '#f0fdf4', col: '#15803d' }
    ];

    const metrics12 = [
        { label: 'Διαφορετικές Ειδικότητες', val: `${uniqueEidCount} ειδικότητες`, bg: '#eff6ff', col: '#1e40af' },
        { label: 'Ποσοστό Μαθητευομένων ΕΝΕΕΓΥΛ', val: `${eneegylStudents} (${eneegylPct}%)`, bg: '#f0fdf4', col: '#15803d' },
        { label: 'Τμήματα χωρίς ανάθεση εκπ/κού', val: `${noTeacherSections} (${tmimataCount ? Math.round((noTeacherSections / tmimataCount) * 100) : 0}%)`, bg: '#fef2f2', col: '#dc2626' },
        { label: 'Εγκεκριμένες αναθέσεις εκπ/κών', val: `${approvedAssignments} / ${totalAssignments} (${approvedAssignPct}%)`, bg: '#f0f9ff', col: '#0369a1' }
    ];

    return {
        filterSubtitle,
        totalStudents, activeStudents, stoppedStudents,
        menCount, womenCount, totalApprovedSeats,
        ageGroups, avgAge, actPct, stopPct, fillPct,
        topEids, topDays, topPdes, topDdes, topEpals, topKladoi, topStopMonths,
        topPdeAvgAge, topDdeAvgAge, topEpalAvgAge, topEidAvgAge,
        kpis, metrics6, metrics9, metrics12
    };
}

// Δημιουργεί υψηλής ανάλυσης <canvas> (HD 2x) από υπολογισμένα στατιστικά
function buildStatsCanvas(stats) {
    const {
        filterSubtitle, totalStudents, activeStudents, stoppedStudents,
        menCount, womenCount, totalApprovedSeats,
        ageGroups, avgAge, actPct, stopPct, fillPct,
        topEids, topDays, topPdes, topDdes, topEpals, topKladoi, topStopMonths,
        topPdeAvgAge, topDdeAvgAge, topEpalAvgAge, topEidAvgAge,
        kpis, metrics6, metrics9, metrics12
    } = stats;

    const W = 1100, H = 2271, SCALE = 2;
    const canvas = document.createElement('canvas');
    canvas.width = W * SCALE;
    canvas.height = H * SCALE;
    const ctx = canvas.getContext('2d');
    ctx.scale(SCALE, SCALE);

    ctx.fillStyle = '#f1f5f9';
    ctx.fillRect(0, 0, W, H);

    // Header
    const grad = ctx.createLinearGradient(0, 0, W, 0);
    grad.addColorStop(0, '#1e3a8a');
    grad.addColorStop(1, '#2563eb');
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, W, 86);

    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 23px Segoe UI, sans-serif';
    ctx.fillText('Αναλυτικό Ταμπλό Μαθητείας ΕΠΑΛ', 30, 38);

    ctx.fillStyle = '#dbeafe';
    ctx.font = '14px Segoe UI, sans-serif';
    ctx.fillText(filterSubtitle, 30, 64);

    ctx.textAlign = 'right';
    ctx.fillText(`Ημερομηνία: ${new Date().toLocaleDateString('el-GR')}`, W - 30, 38);
    ctx.fillStyle = '#bfdbfe';
    ctx.font = '12px Segoe UI, sans-serif';
    ctx.fillText('© 2026 Ραβασόπουλος Γιώργος - Πάτρα', W - 30, 64);
    ctx.textAlign = 'left';

    // 8 KPIs
    kpis.forEach((k, i) => {
        const x = 30 + i * 131, y = 102;
        ctx.fillStyle = '#ffffff';
        ctx.strokeStyle = '#cbd5e1';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.roundRect(x, y, 122, 68, 8);
        ctx.fill();
        ctx.stroke();

        ctx.fillStyle = k.color;
        ctx.fillRect(x, y + 64, 122, 4);

        ctx.fillStyle = '#64748b';
        ctx.font = 'bold 10px Segoe UI, sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText(k.label, x + 61, y + 23);

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 22px Segoe UI, sans-serif';
        ctx.fillText(String(k.val), x + 61, y + 51);
    });
    ctx.textAlign = 'left';

    // 2 Μπάρες Προόδου
    const halfW = (W - 76) / 2, barBoxY = 184, barBoxH = 62;
    ctx.fillStyle = '#ffffff';
    ctx.strokeStyle = '#cbd5e1';
    ctx.beginPath();
    ctx.roundRect(30, barBoxY, halfW, barBoxH, 8);
    ctx.fill();
    ctx.stroke();

    ctx.fillStyle = '#1e293b';
    ctx.font = 'bold 12px Segoe UI, sans-serif';
    ctx.fillText(`Κατάσταση:  🟢 Ενεργοί ${activeStudents} (${actPct}%)   🔴 Διακοπές ${stoppedStudents} (${stopPct}%)`, 44, barBoxY + 21);

    ctx.fillStyle = '#fca5a5';
    ctx.beginPath();
    ctx.roundRect(44, barBoxY + 32, halfW - 28, 16, 4);
    ctx.fill();
    if (totalStudents > 0 && activeStudents > 0) {
        ctx.fillStyle = '#16a34a';
        ctx.beginPath();
        ctx.roundRect(44, barBoxY + 32, (halfW - 28) * (activeStudents / totalStudents), 16, 4);
        ctx.fill();
    }

    const rightBarX = 30 + halfW + 16;
    ctx.fillStyle = '#ffffff';
    ctx.strokeStyle = '#cbd5e1';
    ctx.beginPath();
    ctx.roundRect(rightBarX, barBoxY, halfW, barBoxH, 8);
    ctx.fill();
    ctx.stroke();

    ctx.fillStyle = '#1e293b';
    ctx.font = 'bold 12px Segoe UI, sans-serif';
    const seatTxt = totalApprovedSeats > 0
        ? `Πλήρωση Εγκεκριμένων Θέσεων:  ${totalStudents} / ${totalApprovedSeats} (${fillPct}%)`
        : `Πλήρωση Θέσεων:  Δεν υπάρχουν στοιχεία έγκρισης`;
    ctx.fillText(seatTxt, rightBarX + 14, barBoxY + 21);

    ctx.fillStyle = '#e2e8f0';
    ctx.beginPath();
    ctx.roundRect(rightBarX + 14, barBoxY + 32, halfW - 28, 16, 4);
    ctx.fill();
    if (totalApprovedSeats > 0 && fillPct > 0) {
        ctx.fillStyle = '#2563eb';
        ctx.beginPath();
        ctx.roundRect(rightBarX + 14, barBoxY + 32, (halfW - 28) * (fillPct / 100), 16, 4);
        ctx.fill();
    }

    // Πλέγμα 12 Ομοιόμορφων Καρτών (4 σειρές x 3 κάρτες = 336x315)
    const cardW = 336, cardH = 315;
    const colXs = new Array(30, 382, 734);
    const rowYs = new Array(262, 595, 928, 1261);

    rowYs.forEach(ry => {
        colXs.forEach(cx => {
            ctx.fillStyle = '#ffffff';
            ctx.strokeStyle = '#cbd5e1';
            ctx.beginPath();
            ctx.roundRect(cx, ry, cardW, cardH, 10);
            ctx.fill();
            ctx.stroke();
        });
    });

    // ΚΑΡΤΑ 1: Φύλο
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('1. Κατανομή ανά Φύλο', colXs.at(0) + 16, rowYs.at(0) + 26);

    const genderTotal = menCount + womenCount;
    const cX = colXs.at(0) + cardW / 2, cY = rowYs.at(0) + 150, rad = 68;
    if (genderTotal > 0) {
        const menAng = (menCount / genderTotal) * Math.PI * 2;
        ctx.beginPath();
        ctx.arc(cX, cY, rad, -Math.PI / 2, -Math.PI / 2 + menAng);
        ctx.lineWidth = 24;
        ctx.strokeStyle = '#2563eb';
        ctx.stroke();

        ctx.beginPath();
        ctx.arc(cX, cY, rad, -Math.PI / 2 + menAng, -Math.PI / 2 + Math.PI * 2);
        ctx.lineWidth = 24;
        ctx.strokeStyle = '#0d9488';
        ctx.stroke();

        const mPct = Math.round((menCount / genderTotal) * 100);
        ctx.fillStyle = '#2563eb';
        ctx.beginPath();
        ctx.arc(colXs.at(0) + 45, rowYs.at(0) + 268, 6, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = '#1e293b';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(`Άνδρες: ${mPct}% (${menCount})`, colXs.at(0) + 57, rowYs.at(0) + 272);

        ctx.fillStyle = '#0d9488';
        ctx.beginPath();
        ctx.arc(colXs.at(0) + 190, rowYs.at(0) + 268, 6, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = '#1e293b';
        ctx.fillText(`Γυναίκες: ${100 - mPct}% (${womenCount})`, colXs.at(0) + 202, rowYs.at(0) + 272);
    }

    // ΚΑΡΤΑ 2: Ημέρα Διδασκαλίας
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('2. Τμήματα ανά Ημέρα Διδασκαλίας', colXs.at(1) + 16, rowYs.at(0) + 26);

    const maxDay = topDays.length ? topDays.at(0).at(1) : 1;
    topDays.forEach(([day, cnt], i) => {
        const y = rowYs.at(0) + 58 + i * 46;
        ctx.fillStyle = '#334155';
        ctx.font = '12px Segoe UI, sans-serif';
        ctx.fillText(day.slice(0, 12), colXs.at(1) + 16, y + 14);

        const bx = colXs.at(1) + 108, bw = 175;
        ctx.fillStyle = '#e2e8f0';
        ctx.beginPath();
        ctx.roundRect(bx, y + 2, bw, 15, 4);
        ctx.fill();

        ctx.fillStyle = '#2563eb';
        ctx.beginPath();
        ctx.roundRect(bx, y + 2, Math.max(6, (cnt / maxDay) * bw), 15, 4);
        ctx.fill();

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(String(cnt), bx + bw + 8, y + 14);
    });

    // ΚΑΡΤΑ 3: ΠΔΕ
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('3. Μαθητές & Διακοπές (Top ΠΔΕ)', colXs.at(2) + 16, rowYs.at(0) + 26);

    const maxPde = topPdes.length ? topPdes.at(0).at(1).total : 1;
    const cBottom = rowYs.at(0) + 250, cMaxH = 170;
    topPdes.forEach(([pName, st], i) => {
        const cx = colXs.at(2) + 26 + i * 58, cw = 34;
        const totH = Math.max(6, (st.total / maxPde) * cMaxH);
        const actH = st.total > 0 ? (st.active / st.total) * totH : totH;
        const stpH = totH - actH;

        ctx.fillStyle = '#2563eb';
        ctx.fillRect(cx, cBottom - actH, cw, actH);
        if (stpH > 0) {
            ctx.fillStyle = '#ef4444';
            ctx.fillRect(cx, cBottom - totH, cw, stpH);
        }

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 11px Segoe UI, sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText(String(st.total), cx + cw / 2, cBottom - totH - 5);

        ctx.fillStyle = '#1e293b';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(getPdeShortCode(pName), cx + cw / 2, cBottom + 17);
    });
    ctx.textAlign = 'left';

    ctx.fillStyle = '#2563eb';
    ctx.fillRect(colXs.at(2) + 85, rowYs.at(0) + 286, 10, 10);
    ctx.fillStyle = '#334155';
    ctx.font = '11px Segoe UI, sans-serif';
    ctx.fillText('Ενεργοί', colXs.at(2) + 100, rowYs.at(0) + 295);

    ctx.fillStyle = '#ef4444';
    ctx.fillRect(colXs.at(2) + 165, rowYs.at(0) + 286, 10, 10);
    ctx.fillStyle = '#334155';
    ctx.fillText('Διακοπές', colXs.at(2) + 180, rowYs.at(0) + 295);

    // ΚΑΡΤΑ 4: Top 5 Ειδικότητες
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('4. Top 5 Ειδικότητες (Μαθητές)', colXs.at(0) + 16, rowYs.at(1) + 26);

    const maxEid = topEids.length ? topEids.at(0).at(1) : 1;
    topEids.forEach(([name, cnt], i) => {
        const y = rowYs.at(1) + 52 + i * 50;
        ctx.fillStyle = '#334155';
        ctx.font = '11px Segoe UI, sans-serif';
        ctx.fillText(name.length > 44 ? name.slice(0, 42) + '...' : name, colXs.at(0) + 16, y + 11);

        const bx = colXs.at(0) + 16, bw = 265;
        ctx.fillStyle = '#e2e8f0';
        ctx.beginPath();
        ctx.roundRect(bx, y + 17, bw, 13, 4);
        ctx.fill();

        ctx.fillStyle = '#1d4ed8';
        ctx.beginPath();
        ctx.roundRect(bx, y + 17, Math.max(6, (cnt / maxEid) * bw), 13, 4);
        ctx.fill();

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(String(cnt), bx + bw + 8, y + 28);
    });

    // ΚΑΡΤΑ 5: Top 5 Κλάδοι Εκπαιδευτικών
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('5. Top 5 Κλάδοι Εκπ/κών (Αναθέσεις)', colXs.at(1) + 16, rowYs.at(1) + 26);

    const maxKl = topKladoi.length ? topKladoi.at(0).at(1) : 1;
    topKladoi.forEach(([kl, cnt], i) => {
        const y = rowYs.at(1) + 52 + i * 50;
        ctx.fillStyle = '#334155';
        ctx.font = '11px Segoe UI, sans-serif';
        ctx.fillText(kl.length > 44 ? kl.slice(0, 42) + '...' : kl, colXs.at(1) + 16, y + 11);

        const bx = colXs.at(1) + 16, bw = 265;
        ctx.fillStyle = '#e2e8f0';
        ctx.beginPath();
        ctx.roundRect(bx, y + 17, bw, 13, 4);
        ctx.fill();

        ctx.fillStyle = '#0284c7';
        ctx.beginPath();
        ctx.roundRect(bx, y + 17, Math.max(6, (cnt / maxKl) * bw), 13, 4);
        ctx.fill();

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(String(cnt), bx + bw + 8, y + 28);
    });

    // ΚΑΡΤΑ 6: Δείκτες Τμημάτων & Ωρών
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('6. Δείκτες Τμημάτων & Ωρών', colXs.at(2) + 16, rowYs.at(1) + 26);

    metrics6.forEach((m, i) => {
        const my = rowYs.at(1) + 52 + i * 61;
        ctx.fillStyle = m.bg;
        ctx.beginPath();
        ctx.roundRect(colXs.at(2) + 16, my, cardW - 32, 50, 7);
        ctx.fill();

        ctx.fillStyle = '#334155';
        ctx.font = '12px Segoe UI, sans-serif';
        ctx.fillText(m.label, colXs.at(2) + 28, my + 20);

        ctx.fillStyle = m.col;
        ctx.font = 'bold 16px Segoe UI, sans-serif';
        ctx.fillText(String(m.val), colXs.at(2) + 28, my + 41);
    });

    // ΚΑΡΤΑ 7: Ηλικιακό Προφίλ Μαθητευομένων
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText(`7. Ηλικιακό Προφίλ (Μ.Ο. ${avgAge} έτη)`, colXs.at(0) + 16, rowYs.at(2) + 26);

    const ageEntries = Object.entries(ageGroups);
    const maxAgeCnt = Math.max(1, ...ageEntries.map(x => x.at(1)));
    ageEntries.forEach(([grp, cnt], i) => {
        const y = rowYs.at(2) + 65 + i * 56;
        ctx.fillStyle = '#334155';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(`${grp} ετών`, colXs.at(0) + 16, y + 14);

        const bx = colXs.at(0) + 95, bw = 180;
        ctx.fillStyle = '#e2e8f0';
        ctx.beginPath();
        ctx.roundRect(bx, y + 2, bw, 16, 4);
        ctx.fill();

        ctx.fillStyle = '#0d9488';
        ctx.beginPath();
        ctx.roundRect(bx, y + 2, cnt > 0 ? Math.max(6, (cnt / maxAgeCnt) * bw) : 0, 16, 4);
        ctx.fill();

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(String(cnt), bx + bw + 8, y + 14);
    });

    // ΚΑΡΤΑ 8: Μηνιαία Εξέλιξη Διακοπών
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('8. Μηνιαία Εξέλιξη Διακοπών (Top 5)', colXs.at(1) + 16, rowYs.at(2) + 26);

    if (topStopMonths.length > 0) {
        const maxMonthCnt = topStopMonths.at(0).at(1);
        topStopMonths.forEach(([mName, cnt], i) => {
            const y = rowYs.at(2) + 58 + i * 46;
            ctx.fillStyle = '#334155';
            ctx.font = 'bold 12px Segoe UI, sans-serif';
            ctx.fillText(mName, colXs.at(1) + 16, y + 14);

            const bx = colXs.at(1) + 75, bw = 205;
            ctx.fillStyle = '#fee2e2';
            ctx.beginPath();
            ctx.roundRect(bx, y + 2, bw, 15, 4);
            ctx.fill();

            ctx.fillStyle = '#dc2626';
            ctx.beginPath();
            ctx.roundRect(bx, y + 2, Math.max(6, (cnt / maxMonthCnt) * bw), 15, 4);
            ctx.fill();

            ctx.fillStyle = '#991b1b';
            ctx.font = 'bold 12px Segoe UI, sans-serif';
            ctx.fillText(String(cnt), bx + bw + 8, y + 14);
        });
    } else {
        ctx.fillStyle = '#64748b';
        ctx.font = '13px Segoe UI, sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText('Δεν υπάρχουν καταγεγραμμένες διακοπές', colXs.at(1) + cardW / 2, rowYs.at(2) + 160);
        ctx.textAlign = 'left';
    }

    // ΚΑΡΤΑ 9: Φόρτος & Εποπτεία Εκπαιδευτικών
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('9. Φόρτος & Εποπτεία Εκπαιδευτικών', colXs.at(2) + 16, rowYs.at(2) + 26);

    metrics9.forEach((m, i) => {
        const my = rowYs.at(2) + 52 + i * 61;
        ctx.fillStyle = m.bg;
        ctx.beginPath();
        ctx.roundRect(colXs.at(2) + 16, my, cardW - 32, 50, 7);
        ctx.fill();

        ctx.fillStyle = '#334155';
        ctx.font = '12px Segoe UI, sans-serif';
        ctx.fillText(m.label, colXs.at(2) + 28, my + 20);

        ctx.fillStyle = m.col;
        ctx.font = 'bold 16px Segoe UI, sans-serif';
        ctx.fillText(String(m.val), colXs.at(2) + 28, my + 41);
    });

    // ΚΑΡΤΑ 10: Top 5 ΔΔΕ (Ενεργοί & Διακοπές)
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('10. Top 5 ΔΔΕ (Μαθητές & Διακοπές)', colXs.at(0) + 16, rowYs.at(3) + 26);

    const maxDde = topDdes.length ? Math.max(1, topDdes.at(0).at(1).total) : 1;
    topDdes.forEach(([ddeName, st], i) => {
        const y = rowYs.at(3) + 52 + i * 50;
        ctx.fillStyle = '#334155';
        ctx.font = '11px Segoe UI, sans-serif';
        ctx.fillText(ddeName.length > 40 ? ddeName.slice(0, 38) + '...' : ddeName, colXs.at(0) + 16, y + 11);

        const bx = colXs.at(0) + 16, bw = 250;
        ctx.fillStyle = '#e2e8f0';
        ctx.beginPath();
        ctx.roundRect(bx, y + 17, bw, 13, 4);
        ctx.fill();

        if (st.total > 0) {
            const totW = Math.max(6, (st.total / maxDde) * bw);
            const actW = (st.active / st.total) * totW;
            if (actW > 0) {
                ctx.fillStyle = '#2563eb';
                ctx.fillRect(bx, y + 17, actW, 13);
            }
            if (totW - actW > 0) {
                ctx.fillStyle = '#ef4444';
                ctx.fillRect(bx + actW, y + 17, totW - actW, 13);
            }
        }

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 11px Segoe UI, sans-serif';
        const valLbl = st.stopped > 0 ? `${st.total} (-${st.stopped})` : String(st.total);
        ctx.fillText(valLbl, bx + bw + 8, y + 28);
    });

    // ΚΑΡΤΑ 11: Top 5 ΕΠΑΛ (Μαθητές)
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('11. Top 5 ΕΠΑΛ (Μαθητές)', colXs.at(1) + 16, rowYs.at(3) + 26);

    const maxEpal = topEpals.length ? Math.max(1, topEpals.at(0).at(1).total) : 1;
    topEpals.forEach(([epalName, st], i) => {
        const y = rowYs.at(3) + 52 + i * 50;
        ctx.fillStyle = '#334155';
        ctx.font = '11px Segoe UI, sans-serif';
        const epalTitle = `${epalName} (${st.sections} τμ.)`;
        ctx.fillText(epalTitle.length > 44 ? epalTitle.slice(0, 42) + '...' : epalTitle, colXs.at(1) + 16, y + 11);

        const bx = colXs.at(1) + 16, bw = 265;
        ctx.fillStyle = '#e2e8f0';
        ctx.beginPath();
        ctx.roundRect(bx, y + 17, bw, 13, 4);
        ctx.fill();

        ctx.fillStyle = '#0d9488';
        ctx.beginPath();
        ctx.roundRect(bx, y + 17, st.total > 0 ? Math.max(6, (st.total / maxEpal) * bw) : 0, 13, 4);
        ctx.fill();

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 12px Segoe UI, sans-serif';
        ctx.fillText(String(st.total), bx + bw + 8, y + 28);
    });

    // ΚΑΡΤΑ 12: Ποιότητα, Εγκρίσεις & Κάλυψη
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 14px Segoe UI, sans-serif';
    ctx.fillText('12. Ποιότητα, Εγκρίσεις & Κάλυψη', colXs.at(2) + 16, rowYs.at(3) + 26);

    metrics12.forEach((m, i) => {
        const my = rowYs.at(3) + 52 + i * 61;
        ctx.fillStyle = m.bg;
        ctx.beginPath();
        ctx.roundRect(colXs.at(2) + 16, my, cardW - 32, 50, 7);
        ctx.fill();

        ctx.fillStyle = '#334155';
        ctx.font = '12px Segoe UI, sans-serif';
        ctx.fillText(m.label, colXs.at(2) + 28, my + 20);

        ctx.fillStyle = m.col;
        ctx.font = 'bold 16px Segoe UI, sans-serif';
        ctx.fillText(String(m.val), colXs.at(2) + 28, my + 41);
    });

    // 4 Νέες Κάρτες Μ.Ο. Ηλικίας (2 σειρές x 2 πλατιές κάρτες = 512x315)
    const wideCardW = halfW;
    const wideColXs = [30, rightBarX];
    const wideRowYs = [1594, 1927];

    const drawAvgAgeCard = (cx, cy, title, entries, barColor) => {
        ctx.fillStyle = '#ffffff';
        ctx.strokeStyle = '#cbd5e1';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.roundRect(cx, cy, wideCardW, cardH, 10);
        ctx.fill();
        ctx.stroke();

        ctx.fillStyle = '#0f172a';
        ctx.font = 'bold 14px Segoe UI, sans-serif';
        ctx.fillText(title, cx + 16, cy + 26);

        if (!entries.length) {
            ctx.fillStyle = '#64748b';
            ctx.font = '13px Segoe UI, sans-serif';
            ctx.textAlign = 'center';
            ctx.fillText('Δεν υπάρχουν διαθέσιμα στοιχεία ηλικίας', cx + wideCardW / 2, cy + 165);
            ctx.textAlign = 'left';
            return;
        }

        const maxAvg = Math.max(1, entries[0][1].avg);
        entries.forEach(([name, st], i) => {
            const y = cy + 52 + i * 50;
            ctx.fillStyle = '#334155';
            ctx.font = '12px Segoe UI, sans-serif';
            const lbl = name.length > 62 ? name.slice(0, 60) + '...' : name;
            ctx.fillText(lbl, cx + 16, y + 12);

            const bx = cx + 16, bw = 356;
            ctx.fillStyle = '#e2e8f0';
            ctx.beginPath();
            ctx.roundRect(bx, y + 18, bw, 14, 4);
            ctx.fill();

            ctx.fillStyle = barColor;
            ctx.beginPath();
            ctx.roundRect(bx, y + 18, Math.max(6, (st.avg / maxAvg) * bw), 14, 4);
            ctx.fill();

            ctx.fillStyle = '#0f172a';
            ctx.font = 'bold 12px Segoe UI, sans-serif';
            ctx.fillText(`${st.avg.toFixed(1)} έτη (${st.count})`, bx + bw + 10, y + 29);
        });
    };

    // ΚΑΡΤΑ 13: Μ.Ο. Ηλικίας ανά ΠΔΕ (Top 5)
    drawAvgAgeCard(wideColXs[0], wideRowYs[0], '13. Μ.Ο. Ηλικίας ανά ΠΔΕ (Top 5)', topPdeAvgAge, '#2563eb');

    // ΚΑΡΤΑ 14: Μ.Ο. Ηλικίας ανά ΔΔΕ (Top 5)
    drawAvgAgeCard(wideColXs[1], wideRowYs[0], '14. Μ.Ο. Ηλικίας ανά ΔΔΕ (Top 5)', topDdeAvgAge, '#0284c7');

    // ΚΑΡΤΑ 15: Μ.Ο. Ηλικίας ανά ΕΠΑΛ (Top 5)
    drawAvgAgeCard(wideColXs[0], wideRowYs[1], '15. Μ.Ο. Ηλικίας ανά ΕΠΑΛ (Top 5)', topEpalAvgAge, '#0d9488');

    // ΚΑΡΤΑ 16: Μ.Ο. Ηλικίας ανά Ειδικότητα (Top 5)
    drawAvgAgeCard(wideColXs[1], wideRowYs[1], '16. Μ.Ο. Ηλικίας ανά Ειδικότητα (Top 5)', topEidAvgAge, '#7c3aed');

    return canvas;
}

// --- 9.2. Καρτέλα Στατιστικών (Φίλτρα, Ζωντανό HTML/SVG Ταμπλό & Εξαγωγή PNG) ---

function populateStatsFilterDropdowns() {
    updateStatsDependentDropdowns();
}

function updateStatsDependentDropdowns() {
    const syncLevel = (key, sourceList, field) => {
        const values = Array.from(new Set(sourceList.map(s => s[field]))).sort((a, b) => a.localeCompare(b, 'el'));
        syncMultiFilterAvailable(key, values);
        return isMultiFilterActive(key)
            ? sourceList.filter(s => state.multiFilters[key].selected.has(s[field]))
            : sourceList;
    };

    const byPde = syncLevel('statsPde', state.allSections, 'pde');
    const byDde = syncLevel('statsDde', byPde, 'dde');
    const byEpal = syncLevel('statsEpal', byDde, 'epal');
    syncLevel('statsEid', byEpal, 'eid');
}

function getStatsFilteredSections() {
    const hasPde = isMultiFilterActive('statsPde');
    const hasDde = isMultiFilterActive('statsDde');
    const hasEpal = isMultiFilterActive('statsEpal');
    const hasEid = isMultiFilterActive('statsEid');

    return state.allSections.filter(s => {
        if (hasPde && !state.multiFilters.statsPde.selected.has(s.pde)) return false;
        if (hasDde && !state.multiFilters.statsDde.selected.has(s.dde)) return false;
        if (hasEpal && !state.multiFilters.statsEpal.selected.has(s.epal)) return false;
        if (hasEid && !state.multiFilters.statsEid.selected.has(s.eid)) return false;
        return true;
    });
}

function getStatsTabFilterSubtitle() {
    const labels = [
        ['statsPde', 'ΠΔΕ'],
        ['statsDde', 'ΔΔΕ'],
        ['statsEpal', 'ΕΠΑΛ'],
        ['statsEid', 'Ειδικότητες']
    ];
    const parts = [];
    labels.forEach(([key, title]) => {
        if (!isMultiFilterActive(key)) return;
        const sel = Array.from(state.multiFilters[key].selected);
        if (sel.length === 1) parts.push(sel[0]);
        else parts.push(`${title}: ${sel.length} επιλεγμ.`);
    });
    return parts.length ? parts.join('  •  ') : 'Συνολική Εικόνα (Όλες οι δομές)';
}

function buildStatsHBarCardHtml(title, rows, { barColor = '#2563eb', emptyMsg = 'Δεν υπάρχουν διαθέσιμα δεδομένα', redTrack = false } = {}) {
    if (!rows.length) {
        return `
            <div class="stats-dash-card">
                <h3 class="stats-dash-card-title">${escapeHTML(title)}</h3>
                <div class="stats-card-empty">${escapeHTML(emptyMsg)}</div>
            </div>
        `;
    }
    const maxVal = Math.max(1, ...rows.map(r => r.value));
    const itemsHtml = rows.map(r => {
        const pct = r.value > 0 ? Math.max(3, (r.value / maxVal) * 100) : 0;
        const tooltip = r.tooltip || `${r.label}: ${r.displayVal}`;
        return `
            <div class="stats-hbar-item" title="${escapeHTML(tooltip)}">
                <div class="stats-hbar-top">
                    <span class="stats-hbar-label">${escapeHTML(r.label)}</span>
                    <span class="stats-hbar-val${redTrack ? ' stats-hbar-val-red' : ''}">${escapeHTML(r.displayVal)}</span>
                </div>
                <div class="stats-hbar-track${redTrack ? ' stats-hbar-track-red' : ''}">
                    <div class="stats-hbar-fill" style="width:${pct.toFixed(1)}%; background:${barColor};${r.value === 0 ? ' min-width:0;' : ''}"></div>
                </div>
            </div>
        `;
    }).join('');

    return `
        <div class="stats-dash-card">
            <h3 class="stats-dash-card-title">${escapeHTML(title)}</h3>
            <div class="stats-hbar-list">${itemsHtml}</div>
        </div>
    `;
}

function buildStatsMetricsCardHtml(title, metrics) {
    const itemsHtml = metrics.map(m => `
        <div class="stats-metric-box" style="background:${m.bg};">
            <div class="stats-metric-label">${escapeHTML(m.label)}</div>
            <div class="stats-metric-val" style="color:${m.col};">${escapeHTML(String(m.val))}</div>
        </div>
    `).join('');

    return `
        <div class="stats-dash-card">
            <h3 class="stats-dash-card-title">${escapeHTML(title)}</h3>
            <div class="stats-metrics-list">${itemsHtml}</div>
        </div>
    `;
}

function renderStatsDashboardHtml(stats) {
    const {
        totalStudents, activeStudents, stoppedStudents,
        menCount, womenCount, totalApprovedSeats,
        ageGroups, avgAge, actPct, stopPct, fillPct,
        topEids, topDays, topPdes, topDdes, topEpals, topKladoi, topStopMonths,
        topPdeAvgAge, topDdeAvgAge, topEpalAvgAge, topEidAvgAge,
        kpis, metrics6, metrics9, metrics12
    } = stats;

    // 8 KPIs
    const kpisHtml = `
        <div class="stats-dash-kpis">
            ${kpis.map(k => `
                <div class="stats-dash-kpi" style="--kpi-color:${k.color};">
                    <div class="stats-dash-kpi-label">${escapeHTML(k.label)}</div>
                    <div class="stats-dash-kpi-val">${escapeHTML(String(k.val))}</div>
                </div>
            `).join('')}
        </div>
    `;

    // 2 Μπάρες Προόδου
    const activeBarWidth = totalStudents > 0 ? ((activeStudents / totalStudents) * 100).toFixed(1) : '0';
    const seatTitle = totalApprovedSeats > 0
        ? `Πλήρωση Εγκεκριμένων Θέσεων: ${totalStudents} / ${totalApprovedSeats} (${fillPct}%)`
        : 'Πλήρωση Θέσεων: Δεν υπάρχουν στοιχεία έγκρισης';
    const progressHtml = `
        <div class="stats-dash-progress-row">
            <div class="stats-dash-progress-card">
                <div class="stats-dash-progress-title">
                    <span>Κατάσταση:</span>
                    <span>🟢 Ενεργοί ${activeStudents} (${actPct}%)</span>
                    <span>🔴 Διακοπές ${stoppedStudents} (${stopPct}%)</span>
                </div>
                <div class="stats-dash-progress-track${totalStudents > 0 ? ' track-stopped' : ''}">
                    <div class="stats-dash-progress-fill" style="width:${activeBarWidth}%; background:#16a34a;"></div>
                </div>
            </div>
            <div class="stats-dash-progress-card">
                <div class="stats-dash-progress-title">${escapeHTML(seatTitle)}</div>
                <div class="stats-dash-progress-track">
                    <div class="stats-dash-progress-fill" style="width:${totalApprovedSeats > 0 ? fillPct : 0}%; background:#2563eb;"></div>
                </div>
            </div>
        </div>
    `;

    // Κάρτα 1: Κατανομή ανά Φύλο (SVG Donut)
    const genderTotal = menCount + womenCount;
    let card1Body = '<div class="stats-card-empty">Δεν υπάρχουν διαθέσιμα στοιχεία φύλου</div>';
    if (genderTotal > 0) {
        const mPct = Math.round((menCount / genderTotal) * 100);
        const wPct = 100 - mPct;
        const r = 62;
        const C = 2 * Math.PI * r;
        const menDash = (menCount / genderTotal) * C;
        card1Body = `
            <div class="stats-donut-wrap">
                <svg class="stats-donut-svg" viewBox="0 0 180 180" role="img" aria-label="Κατανομή ανά Φύλο">
                    <circle cx="90" cy="90" r="${r}" fill="none" stroke="#0d9488" stroke-width="24"></circle>
                    <circle cx="90" cy="90" r="${r}" fill="none" stroke="#2563eb" stroke-width="24"
                        stroke-dasharray="${menDash.toFixed(2)} ${C.toFixed(2)}"
                        transform="rotate(-90 90 90)"></circle>
                    <text x="90" y="86" text-anchor="middle" font-size="22" font-weight="800" fill="#0f172a">${genderTotal}</text>
                    <text x="90" y="106" text-anchor="middle" font-size="11" font-weight="600" fill="#64748b">Μαθητές</text>
                </svg>
                <div class="stats-donut-legend">
                    <span class="stats-legend-item"><span class="stats-legend-dot" style="background:#2563eb;"></span>Άνδρες: ${mPct}% (${menCount})</span>
                    <span class="stats-legend-item"><span class="stats-legend-dot" style="background:#0d9488;"></span>Γυναίκες: ${wPct}% (${womenCount})</span>
                </div>
            </div>
        `;
    }
    const card1 = `
        <div class="stats-dash-card">
            <h3 class="stats-dash-card-title">1. Κατανομή ανά Φύλο</h3>
            ${card1Body}
        </div>
    `;

    // Κάρτα 2: Τμήματα ανά Ημέρα Διδασκαλίας
    const card2 = buildStatsHBarCardHtml(
        '2. Τμήματα ανά Ημέρα Διδασκαλίας',
        topDays.map(([day, cnt]) => ({ label: formatDayLabel(day) || day, value: cnt, displayVal: String(cnt) })),
        { barColor: '#2563eb' }
    );

    // Κάρτα 3: Μαθητές & Διακοπές (Top ΠΔΕ)
    let card3Body = '<div class="stats-card-empty">Δεν υπάρχουν διαθέσιμα στοιχεία ΠΔΕ</div>';
    if (topPdes.length > 0) {
        const maxPde = Math.max(1, topPdes[0][1].total);
        const maxBarPx = 148;
        const colsHtml = topPdes.map(([pName, st]) => {
            const totH = Math.max(6, Math.round((st.total / maxPde) * maxBarPx));
            const actH = st.total > 0 ? Math.round((st.active / st.total) * totH) : totH;
            const stpH = Math.max(0, totH - actH);
            const tip = `${pName}: Σύνολο ${st.total} (Ενεργοί: ${st.active}, Διακοπές: ${st.stopped})`;
            return `
                <div class="stats-vchart-col" title="${escapeHTML(tip)}">
                    <div class="stats-vchart-total">${st.total}</div>
                    <div class="stats-vchart-stack" style="height:${totH}px;">
                        ${stpH > 0 ? `<div class="stats-vchart-seg-stop" style="height:${stpH}px;"></div>` : ''}
                        <div class="stats-vchart-seg-active" style="height:${actH}px;"></div>
                    </div>
                    <div class="stats-vchart-code">${escapeHTML(getPdeShortCode(pName))}</div>
                </div>
            `;
        }).join('');
        card3Body = `
            <div class="stats-vchart-wrap">
                <div class="stats-vchart-bars">${colsHtml}</div>
                <div class="stats-vchart-legend">
                    <span class="stats-legend-item"><span class="stats-legend-sq" style="background:#2563eb;"></span>Ενεργοί</span>
                    <span class="stats-legend-item"><span class="stats-legend-sq" style="background:#ef4444;"></span>Διακοπές</span>
                </div>
            </div>
        `;
    }
    const card3 = `
        <div class="stats-dash-card">
            <h3 class="stats-dash-card-title">3. Μαθητές &amp; Διακοπές (Top ΠΔΕ)</h3>
            ${card3Body}
        </div>
    `;

    // Κάρτα 4: Top 5 Ειδικότητες (Μαθητές)
    const card4 = buildStatsHBarCardHtml(
        '4. Top 5 Ειδικότητες (Μαθητές)',
        topEids.map(([name, cnt]) => ({ label: name, value: cnt, displayVal: String(cnt) })),
        { barColor: '#1d4ed8' }
    );

    // Κάρτα 5: Top 5 Κλάδοι Εκπ/κών (Αναθέσεις)
    const card5 = buildStatsHBarCardHtml(
        '5. Top 5 Κλάδοι Εκπ/κών (Αναθέσεις)',
        topKladoi.map(([kl, cnt]) => ({ label: kl, value: cnt, displayVal: String(cnt) })),
        { barColor: '#0284c7' }
    );

    // Κάρτα 6: Δείκτες Τμημάτων & Ωρών
    const card6 = buildStatsMetricsCardHtml('6. Δείκτες Τμημάτων & Ωρών', metrics6);

    // Κάρτα 7: Ηλικιακό Προφίλ
    const card7 = buildStatsHBarCardHtml(
        `7. Ηλικιακό Προφίλ (Μ.Ο. ${avgAge} έτη)`,
        Object.entries(ageGroups).map(([grp, cnt]) => ({ label: `${grp} ετών`, value: cnt, displayVal: String(cnt) })),
        { barColor: '#0d9488' }
    );

    // Κάρτα 8: Μηνιαία Εξέλιξη Διακοπών (Top 5)
    const card8 = buildStatsHBarCardHtml(
        '8. Μηνιαία Εξέλιξη Διακοπών (Top 5)',
        topStopMonths.map(([mName, cnt]) => ({ label: mName, value: cnt, displayVal: String(cnt) })),
        { barColor: '#dc2626', emptyMsg: 'Δεν υπάρχουν καταγεγραμμένες διακοπές', redTrack: true }
    );

    // Κάρτα 9: Φόρτος & Εποπτεία Εκπαιδευτικών
    const card9 = buildStatsMetricsCardHtml('9. Φόρτος & Εποπτεία Εκπαιδευτικών', metrics9);

    // Κάρτα 10: Top 5 ΔΔΕ (Μαθητές & Διακοπές - Stacked)
    let card10Body = '<div class="stats-card-empty">Δεν υπάρχουν διαθέσιμα στοιχεία ΔΔΕ</div>';
    if (topDdes.length > 0) {
        const maxDde = Math.max(1, topDdes[0][1].total);
        const ddeRowsHtml = topDdes.map(([ddeName, st]) => {
            const totPct = st.total > 0 ? Math.max(3, (st.total / maxDde) * 100) : 0;
            const actPctRow = st.total > 0 ? (st.active / st.total) * totPct : 0;
            const stpPctRow = Math.max(0, totPct - actPctRow);
            const valLbl = st.stopped > 0 ? `${st.total} (-${st.stopped})` : String(st.total);
            const tip = `${ddeName}: Σύνολο ${st.total} (Ενεργοί: ${st.active}, Διακοπές: ${st.stopped})`;
            return `
                <div class="stats-hbar-item" title="${escapeHTML(tip)}">
                    <div class="stats-hbar-top">
                        <span class="stats-hbar-label">${escapeHTML(ddeName)}</span>
                        <span class="stats-hbar-val">${escapeHTML(valLbl)}</span>
                    </div>
                    <div class="stats-hbar-track is-stacked">
                        ${actPctRow > 0 ? `<div class="stats-hbar-fill" style="width:${actPctRow.toFixed(1)}%; background:#2563eb;"></div>` : ''}
                        ${stpPctRow > 0 ? `<div class="stats-hbar-fill" style="width:${stpPctRow.toFixed(1)}%; background:#ef4444;"></div>` : ''}
                    </div>
                </div>
            `;
        }).join('');
        card10Body = `<div class="stats-hbar-list">${ddeRowsHtml}</div>`;
    }
    const card10 = `
        <div class="stats-dash-card">
            <h3 class="stats-dash-card-title">10. Top 5 ΔΔΕ (Μαθητές &amp; Διακοπές)</h3>
            ${card10Body}
        </div>
    `;

    // Κάρτα 11: Top 5 ΕΠΑΛ (Μαθητές)
    const card11 = buildStatsHBarCardHtml(
        '11. Top 5 ΕΠΑΛ (Μαθητές)',
        topEpals.map(([epalName, st]) => ({
            label: `${epalName} (${st.sections} τμ.)`,
            value: st.total,
            displayVal: String(st.total),
            tooltip: `${epalName} (${st.sections} τμήματα): ${st.total} μαθητές`
        })),
        { barColor: '#0d9488' }
    );

    // Κάρτα 12: Ποιότητα, Εγκρίσεις & Κάλυψη
    const card12 = buildStatsMetricsCardHtml('12. Ποιότητα, Εγκρίσεις & Κάλυψη', metrics12);

    // Κάρτες 13–16: Μ.Ο. Ηλικίας (2x2)
    const buildAvgAgeCardHtml = (title, entries, color) => buildStatsHBarCardHtml(
        title,
        entries.map(([name, st]) => ({
            label: name,
            value: st.avg,
            displayVal: `${st.avg.toFixed(1)} έτη (${st.count})`,
            tooltip: `${name}: Μ.Ο. ${st.avg.toFixed(1)} έτη (${st.count} μαθητές)`
        })),
        { barColor: color, emptyMsg: 'Δεν υπάρχουν διαθέσιμα στοιχεία ηλικίας' }
    );

    const card13 = buildAvgAgeCardHtml('13. Μ.Ο. Ηλικίας ανά ΠΔΕ (Top 5)', topPdeAvgAge, '#2563eb');
    const card14 = buildAvgAgeCardHtml('14. Μ.Ο. Ηλικίας ανά ΔΔΕ (Top 5)', topDdeAvgAge, '#0284c7');
    const card15 = buildAvgAgeCardHtml('15. Μ.Ο. Ηλικίας ανά ΕΠΑΛ (Top 5)', topEpalAvgAge, '#0d9488');
    const card16 = buildAvgAgeCardHtml('16. Μ.Ο. Ηλικίας ανά Ειδικότητα (Top 5)', topEidAvgAge, '#7c3aed');

    return `
        ${kpisHtml}
        ${progressHtml}
        <div class="stats-dash-grid-3">
            ${card1}${card2}${card3}
            ${card4}${card5}${card6}
            ${card7}${card8}${card9}
            ${card10}${card11}${card12}
        </div>
        <div class="stats-dash-grid-2">
            ${card13}${card14}
            ${card15}${card16}
        </div>
    `;
}

function renderStatsTab() {
    _syncLayoutState();
    const host = document.getElementById('statsDashboardContent');
    if (!host) return;

    const subtitleEl = document.getElementById('statsTabSubtitle');
    const dateEl = document.getElementById('statsTabDate');
    const filterSubtitle = getStatsTabFilterSubtitle();

    if (subtitleEl) subtitleEl.textContent = filterSubtitle;
    if (dateEl) dateEl.textContent = `📅 Ημερομηνία: ${new Date().toLocaleDateString('el-GR')}`;

    const filtered = getStatsFilteredSections();
    if (!filtered.length) {
        host.innerHTML = '<div class="empty-msg">Δεν υπάρχουν διαθέσιμα δεδομένα για εμφάνιση στατιστικών (ελέγξτε τα φίλτρα ή φορτώστε τα αρχεία Excel από τις Ρυθμίσεις).</div>';
        return;
    }

    const stats = computeStatsData(filtered, filterSubtitle);
    host.innerHTML = renderStatsDashboardHtml(stats);
}

// Event Listeners Καρτέλας Στατιστικών
document.getElementById('resetStatsFiltersBtn')?.addEventListener('click', () => {
    resetMultiFilterGroup('stats');
    updateStatsDependentDropdowns();
    syncActiveFilterHighlights();
    renderStatsTab();
});

document.getElementById('printStatsBtn')?.addEventListener('click', () => window.print());

document.getElementById('downloadStatsTabPngBtn')?.addEventListener('click', () => {
    const filtered = getStatsFilteredSections();
    if (!filtered.length) {
        alert('Δεν υπάρχουν δεδομένα για δημιουργία εικόνας.');
        return;
    }
    const stats = computeStatsData(filtered, getStatsTabFilterSubtitle());
    const canvas = buildStatsCanvas(stats);
    const link = document.createElement('a');
    link.download = `Analytiko_Tamplo_Mathiteias_${new Date().toISOString().slice(0, 10)}.png`;
    link.href = canvas.toDataURL('image/png');
    link.click();
});

// ============================================================
// 10. ΚΑΡΤΕΛΑ ΕΚΠΑΙΔΕΥΤΙΚΩΝ (ΚΑΤΑΛΟΓΟΣ, ΟΜΑΔΟΠΟΙΗΣΗ & ΚΑΡΤΕΛΑ)
// ============================================================

// --- 10.1. Δημιουργία & Ευρετηρίαση Καταλόγου Εκπαιδευτικών ---
function buildTeachersDirectory() {
    const tMap = new Map();
    const sectionMap = new Map(state.allSections.map(s => [s.id, s]));

    // Κύριος πίνακας επιλογής εκπαιδευτικών: Αναθέσεις.xlsx (d2),
    // εμπλουτισμένος με τα αναλυτικά στοιχεία από Εκπαιδευτικοί.xlsx (d4).
    (state.datasets.d2 || []).forEach(r => {
        const rawAm = cleanKey(r['ΑΜ']);
        const fullName = cleanKey(r['Εκπαιδευτικός']);
        const key = normalizeAm(rawAm) || normalizeText(fullName);
        if (!key) return;

        const secId = cleanKey(r['Αρ. Τμήματος']);
        const sec = secId ? sectionMap.get(secId) : null;
        const assignPde = normalizePdeName(cleanKey(r['Π.Δ.Ε.'] || r['ΠΔΕ']) || getColByKeywords(r, ['πδε']) || sec?.pde || '');
        const assignDde = cleanKey(r['Δ.Δ.Ε.'] || r['ΔΔΕ']) || sec?.dde || '';
        const assignEpal = cleanKey(r['ΕΠΑΛ']) || sec?.epal || '';

        const d4Info = state.teachersInfoByAm.get(normalizeAm(rawAm)) || state.teachersInfoByName.get(normalizeText(fullName)) || null;

        if (!tMap.has(key)) {
            let lastName = d4Info?.lastName || '';
            let firstName = d4Info?.firstName || '';
            if (!lastName && fullName) {
                const parts = fullName.split(/\s+/);
                lastName = parts.shift() || fullName;
                firstName = parts.join(' ');
            }

            tMap.set(key, {
                key,
                am: rawAm || d4Info?.am || '',
                pde: assignPde || d4Info?.pde || '',
                dde: assignDde || d4Info?.dde || '',
                epal: assignEpal || d4Info?.epal || '',
                lastName,
                firstName,
                phone: d4Info?.phone || '',
                email: d4Info?.email || '',
                klados: cleanKey(r['Κλάδος']) || d4Info?.klados || '',
                secondEid: d4Info?.secondEid || cleanKey(r['2η Ειδικότητα'] || r['2Η ΕΙΔΙΚΟΤΗΤΑ']) || '',
                isEae: false,
                hasInitial: false,
                hasDeparture: false,
                hasModification: false,
                rawD4: d4Info?.raw || null,
                sections: new Set(),
                assignments: []
            });
        }

        const entry = tMap.get(key);
        if (!entry.pde && assignPde) entry.pde = assignPde;
        if (!entry.dde && assignDde) entry.dde = assignDde;
        if (!entry.epal && assignEpal) entry.epal = assignEpal;
        if (!entry.klados) entry.klados = cleanKey(r['Κλάδος']);
        if (isTeacherEae(r)) entry.isEae = true;
        if (isAssignmentInitial(r)) entry.hasInitial = true;
        if (isAssignmentDeparture(r)) entry.hasDeparture = true;
        if (isAssignmentModification(r)) entry.hasModification = true;
        if (secId) entry.sections.add(secId);
        entry.assignments.push(r);
    });

    state.allTeachersList = Array.from(tMap.values()).map(t => {
        const locMap = new Map();

        const getAssignDate = (a) => formatDate(
            a['Ημερομηνία'] ||
            a['ΗΜΕΡΟΜΗΝΙΑ'] ||
            a['Ημ/νία'] ||
            a['ΗΜ/ΝΙΑ'] ||
            getColByKeywords(a, ['ημερομην', 'ημ/νια'])
        );

        if (t.assignments.length > 0) {
            t.assignments.forEach(a => {
                const secId = cleanKey(a['Αρ. Τμήματος']);
                const sec = secId ? sectionMap.get(secId) : null;
                const pde = normalizePdeName(cleanKey(a['Π.Δ.Ε.'] || a['ΠΔΕ']) || getColByKeywords(a, ['πδε']) || sec?.pde || t.pde) || 'ΧΩΡΙΣ ΠΔΕ';
                const dde = cleanKey(a['Δ.Δ.Ε.'] || a['ΔΔΕ']) || sec?.dde || t.dde || 'ΧΩΡΙΣ ΔΔΕ';
                const epal = cleanKey(a['ΕΠΑΛ']) || sec?.epal || t.epal || 'ΧΩΡΙΣ ΕΠΑΛ';
                const locKey = `${pde}||${dde}||${epal}`;
                if (!locMap.has(locKey)) {
                    locMap.set(locKey, { pde, dde, epal, assignCount: 0, types: [] });
                }
                const locEntry = locMap.get(locKey);
                locEntry.assignCount += 1;
                const assignType = cleanKey(a['Τύπος'] || a['ΤΥΠΟΣ']) || getColByKeywords(a, ['τυπο']);
                if (assignType) locEntry.types.push({ type: assignType, date: getAssignDate(a) });
            });
        } else {
            const pde = t.pde || 'ΧΩΡΙΣ ΠΔΕ';
            const dde = t.dde || 'ΧΩΡΙΣ ΔΔΕ';
            const epal = t.epal || 'ΧΩΡΙΣ ΕΠΑΛ';
            locMap.set(`${pde}||${dde}||${epal}`, { pde, dde, epal, assignCount: 0, types: [] });
        }

        const locations = Array.from(locMap.values());
        const locTokens = locations.map(l => `${l.pde} ${l.dde} ${l.epal}`).join(' ');
        const assignmentTypes = t.assignments
            .map(a => ({
                type: cleanKey(a['Τύπος'] || a['ΤΥΠΟΣ']) || getColByKeywords(a, ['τυπο']),
                date: getAssignDate(a)
            }))
            .filter(item => Boolean(item.type));

        return {
            ...t,
            pdeShort: t.pde ? getPdeShortCode(t.pde) : '—',
            sectionsCount: t.sections.size,
            locations,
            assignmentTypes,
            searchIndex: normalizeText(`${t.lastName} ${t.firstName} ${t.am} ${t.pde} ${locTokens} ${t.klados} ${t.secondEid} ${t.isEae ? 'εαε ειδικη αγωγη' : ''} ${t.hasDeparture ? 'αποχωρηση' : ''} ${t.hasModification ? 'τροποποιηση αναθεσης' : ''} ${t.phone} ${t.email}`)
        };
    }).sort((a, b) =>
        a.lastName.localeCompare(b.lastName, 'el') ||
        a.firstName.localeCompare(b.firstName, 'el')
    );
}

// Συμπλήρωση & αλληλεξαρτώμενη ενημέρωση φίλτρων ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ -> Κλάδος (Εκπαιδευτικοί)
function populateTeacherFilterDropdowns() {
    updateTeacherDependentDropdowns();
}

function updateTeacherDependentDropdowns() {
    const allLocs = state.allTeachersList.flatMap(t =>
        t.locations.map(l => ({ ...l, klados: t.klados }))
    );

    const pdes = Array.from(new Set(allLocs.map(l => l.pde).filter(v => v && v !== 'ΧΩΡΙΣ ΠΔΕ'))).sort((a, b) => a.localeCompare(b, 'el'));
    syncMultiFilterAvailable('teacherPde', pdes);
    const hasPde = isMultiFilterActive('teacherPde');
    const locsByPde = hasPde ? allLocs.filter(l => state.multiFilters.teacherPde.selected.has(l.pde)) : allLocs;

    const ddes = Array.from(new Set(locsByPde.map(l => l.dde).filter(v => v && v !== 'ΧΩΡΙΣ ΔΔΕ'))).sort((a, b) => a.localeCompare(b, 'el'));
    syncMultiFilterAvailable('teacherDde', ddes);
    const hasDde = isMultiFilterActive('teacherDde');
    const locsByDde = hasDde ? locsByPde.filter(l => state.multiFilters.teacherDde.selected.has(l.dde)) : locsByPde;

    const epals = Array.from(new Set(locsByDde.map(l => l.epal).filter(v => v && v !== 'ΧΩΡΙΣ ΕΠΑΛ'))).sort((a, b) => a.localeCompare(b, 'el'));
    syncMultiFilterAvailable('teacherEpal', epals);
    const hasEpal = isMultiFilterActive('teacherEpal');
    const locsByEpal = hasEpal ? locsByDde.filter(l => state.multiFilters.teacherEpal.selected.has(l.epal)) : locsByDde;

    const kladoi = Array.from(new Set(locsByEpal.map(l => l.klados).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'el'));
    syncMultiFilterAvailable('teacherKlados', kladoi);
}

// Επιστροφή φιλτραρισμένων εκπαιδευτικών (ΠΔΕ, ΔΔΕ, ΕΠΑΛ, Κλάδος, Φίλτρα, Αναζήτηση)
function getFilteredTeachers() {
    const hasPde = isMultiFilterActive('teacherPde');
    const hasDde = isMultiFilterActive('teacherDde');
    const hasEpal = isMultiFilterActive('teacherEpal');
    const hasKl = isMultiFilterActive('teacherKlados');
    const assignVal = document.getElementById('teacherAssignFilter')?.value || '';
    const searchVal = normalizeText(document.getElementById('teacherSearchInput')?.value || '');

    return state.allTeachersList.filter(t => {
        if (hasPde || hasDde || hasEpal) {
            const matchesLoc = t.locations.some(loc =>
                (!hasPde || state.multiFilters.teacherPde.selected.has(loc.pde)) &&
                (!hasDde || state.multiFilters.teacherDde.selected.has(loc.dde)) &&
                (!hasEpal || state.multiFilters.teacherEpal.selected.has(loc.epal))
            );
            if (!matchesLoc) return false;
        }
        if (hasKl && !state.multiFilters.teacherKlados.selected.has(t.klados)) return false;
        if (assignVal === 'has_assign' && t.sectionsCount === 0) return false;
        if (assignVal === 'multi_assign' && t.sectionsCount <= 1) return false;
        if (assignVal === 'zero_assign' && t.sectionsCount !== 0) return false;
        if (assignVal === 'is_eae' && !t.isEae) return false;
        if (assignVal === 'has_initial' && !t.hasInitial) return false;
        if (assignVal === 'has_departure' && !t.hasDeparture) return false;
        if (assignVal === 'has_modification' && !t.hasModification) return false;
        if (searchVal && !t.searchIndex.includes(searchVal)) return false;
        return true;
    });
}

// --- 10.2. Απόδοση Πίνακα Εκπαιδευτικών (Ομαδοποιημένη & Αλφαβητική Προβολή) ---

// Αλφαβητική σύγκριση ομάδων τοποθετώντας τις «ΧΩΡΙΣ ...» στο τέλος
function compareGroupLabel(a, b, emptyLabel) {
    if (a === emptyLabel && b !== emptyLabel) return 1;
    if (b === emptyLabel && a !== emptyLabel) return -1;
    return a.localeCompare(b, 'el');
}

// Δημιουργία HTML στήλης «Τύπος Ανάθεσης» (1. ⚪ Αρχική, 2. 🟢 Τροποποίηση, 3. 🔴 Αποχώρηση)
function renderTeacherTypesHtml(typesList) {
    if (!typesList || !typesList.length) return '—';

    const getTypeMeta = (lbl) => {
        const fake = { 'Τύπος': lbl };
        if (isAssignmentDeparture(fake)) {
            return { priority: 2, cls: 'badge badge-stop', text: '🔴 Αποχώρηση', title: lbl, showDate: true };
        }
        if (isAssignmentModification(fake)) {
            return { priority: 1, cls: 'badge badge-ok', text: '🟢 Τροποποίηση', title: lbl, showDate: true };
        }
        if (isAssignmentInitial(fake)) {
            return { priority: 0, cls: 'badge badge-neutral', text: '⚪ Αρχική', title: lbl, showDate: true };
        }
        return { priority: 3, cls: 'badge badge-neutral', text: lbl, title: lbl, showDate: true };
    };

    const groupedMap = new Map();
    typesList.forEach(entry => {
        const rawType = typeof entry === 'string' ? entry : entry?.type;
        const rawDate = typeof entry === 'string' ? '' : cleanKey(entry?.date);
        const cleaned = cleanKey(rawType);
        if (!cleaned) return;

        const meta = getTypeMeta(cleaned);
        if (!groupedMap.has(meta.text)) {
            groupedMap.set(meta.text, { ...meta, dates: new Set() });
        }
        if (meta.showDate && rawDate) {
            groupedMap.get(meta.text).dates.add(rawDate);
        }
    });

    const metas = Array.from(groupedMap.values()).sort((a, b) =>
        a.priority - b.priority || a.text.localeCompare(b.text, 'el')
    );
    if (!metas.length) return '—';

    const items = metas.map(m => {
        const sortedDates = m.showDate
            ? Array.from(m.dates).sort((a, b) => {
                const da = parseYearOrDate(a);
                const db = parseYearOrDate(b);
                if (da && db) return da - db;
                return a.localeCompare(b, 'el');
            })
            : [];
        const datesHtml = sortedDates
            .map(d => `<span class="teacher-type-date">${escapeHTML(d)}</span>`)
            .join('');
        const badgeHtml = `<span class="${m.cls}" title="${escapeHTML(m.title)}">${escapeHTML(m.text)}</span>`;
        return datesHtml
            ? `<div class="teacher-type-entry">${badgeHtml}${datesHtml}</div>`
            : badgeHtml;
    });

    return `<div class="teacher-types-list">${items.join('')}</div>`;
}

// Δημιουργία HTML μίας γραμμής εκπαιδευτικού
function renderTeacherRowHtml(t, idx, { grouped, extraClasses = [], types = null }) {
    const phoneHtml = t.phone
        ? `<a href="tel:${escapeHTML(t.phone.replace(/\s+/g, ''))}" class="contact-link">📱 ${escapeHTML(t.phone)}</a>`
        : '—';
    const emailHtml = t.email
        ? `<a href="mailto:${escapeHTML(t.email)}" class="contact-link">✉️ ${escapeHTML(t.email)}</a>`
        : '—';
    const secondEidHtml = t.secondEid
        ? `<br><span class="second-eid">2η Ειδ.: ${escapeHTML(t.secondEid)}</span>`
        : '';
    const eaeBadgeHtml = t.isEae
        ? `<br><span class="badge badge-eae" title="Εκπαιδευτικός Ειδικής Αγωγής (ΕΑΕ)">Ειδική Αγωγή (ΕΑΕ)</span>`
        : '';
    const pillClass = t.sectionsCount > 0 ? 'aa-pill' : 'seats-warn';
    const pdeCellHtml = grouped
        ? ''
        : `<td><span class="badge" style="background:#e0f2fe; color:#0369a1;" title="${escapeHTML(t.pde)}">${escapeHTML(t.pdeShort)}</span></td>`;
    const typesHtml = renderTeacherTypesHtml(types || t.assignmentTypes);

    return `
        <tr${extraClasses.length ? ` class="${extraClasses.join(' ')}"` : ''}>
            <td>${idx + 1}</td>
            ${pdeCellHtml}
            <td>
                <button type="button" class="student-link" data-teacher-details-key="${escapeHTML(t.key)}">
                    ${escapeHTML(t.lastName) || '—'}
                </button>
            </td>
            <td>
                <button type="button" class="student-link" data-teacher-details-key="${escapeHTML(t.key)}">
                    ${escapeHTML(t.firstName) || '—'}
                </button>
            </td>
            <td>${phoneHtml}</td>
            <td>${emailHtml}</td>
            <td>${escapeHTML(t.klados) || '—'}${secondEidHtml}${eaeBadgeHtml}</td>
            <td>
                <span class="click-pill ${pillClass}" data-teacher-key="${escapeHTML(t.key)}" title="Κλικ για προβολή των τμημάτων ανάθεσης">
                    ${t.sectionsCount}
                </span>
            </td>
            <td>${typesHtml}</td>
        </tr>
    `;
}

// Κύρια απόδοση του πίνακα εκπαιδευτικών βάσει φίλτρων και επιλογής ομαδοποίησης
function renderTeachersDirectory() {
    _syncLayoutState();
    const wrap = document.getElementById('teachersTabTable');
    const titleEl = document.getElementById('teachersListTitle');
    if (!wrap) return;

    const grouped = state.teachersGrouped;
    document.getElementById('teachersGroupedBtn')?.classList.toggle('active', grouped);
    document.getElementById('teachersUngroupedBtn')?.classList.toggle('active', !grouped);
    const expandBtn = document.getElementById('expandAllTeachersBtn');
    const collapseBtn = document.getElementById('collapseAllTeachersBtn');
    if (expandBtn) expandBtn.style.display = grouped ? '' : 'none';
    if (collapseBtn) collapseBtn.style.display = grouped ? '' : 'none';

    const hasPde = isMultiFilterActive('teacherPde');
    const hasDde = isMultiFilterActive('teacherDde');
    const hasEpal = isMultiFilterActive('teacherEpal');
    const filtered = getFilteredTeachers();

    if (titleEl) titleEl.textContent = `👨‍🏫 Κατάσταση Εκπαιδευτικών (${filtered.length})`;

    if (filtered.length === 0) {
        wrap.innerHTML = '<div class="empty-msg">Δεν βρέθηκαν εκπαιδευτικοί με αυτά τα κριτήρια (ή δεν έχουν φορτωθεί τα αρχεία).</div>';
        return;
    }

    if (!grouped) {
        const sortedFlat = [...filtered].sort((a, b) =>
            a.lastName.localeCompare(b.lastName, 'el') ||
            a.firstName.localeCompare(b.firstName, 'el')
        );

        wrap.innerHTML = `
            <table>
                <thead>
                    <tr>
                        <th>Α/Α</th>
                        <th>ΠΔΕ</th>
                        <th>Επώνυμο</th>
                        <th>Όνομα</th>
                        <th>Κινητό</th>
                        <th>Email</th>
                        <th>Κλάδος</th>
                        <th>Τμήματα</th>
                        <th>Τύπος Ανάθεσης</th>
                    </tr>
                </thead>
                <tbody>
                    ${sortedFlat.map((t, idx) => renderTeacherRowHtml(t, idx, { grouped: false })).join('')}
                </tbody>
            </table>
        `;
        return;
    }

    // Ομαδοποίηση ανά ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ
    const pdeGroups = new Map();
    filtered.forEach(t => {
        t.locations.forEach(loc => {
            if (hasPde && !state.multiFilters.teacherPde.selected.has(loc.pde)) return;
            if (hasDde && !state.multiFilters.teacherDde.selected.has(loc.dde)) return;
            if (hasEpal && !state.multiFilters.teacherEpal.selected.has(loc.epal)) return;
            if (!pdeGroups.has(loc.pde)) pdeGroups.set(loc.pde, new Map());
            const ddeMap = pdeGroups.get(loc.pde);
            if (!ddeMap.has(loc.dde)) ddeMap.set(loc.dde, new Map());
            const epalMap = ddeMap.get(loc.dde);
            if (!epalMap.has(loc.epal)) epalMap.set(loc.epal, []);
            epalMap.get(loc.epal).push({ teacher: t, localAssignCount: loc.assignCount, localTypes: loc.types });
        });
    });

    const sortedPdes = Array.from(pdeGroups.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΠΔΕ'));
    const formatGroupBadge = (teacherCount, assignCount, eaeCount) => {
        const parts = [`Εκπ/κοί: ${teacherCount}`, `Αναθέσεις: ${assignCount}`];
        if (eaeCount > 0) parts.push(`🟢 ΕΑΕ: ${eaeCount}`);
        return `<span class="group-badge">${parts.join(' | ')}</span>`;
    };

    let html = `
        <table>
            <thead>
                <tr>
                    <th>Α/Α</th>
                    <th>Επώνυμο</th>
                    <th>Όνομα</th>
                    <th>Κινητό</th>
                    <th>Email</th>
                    <th>Κλάδος</th>
                    <th>Τμήματα</th>
                    <th>Τύπος Ανάθεσης</th>
                </tr>
            </thead>
            <tbody>
    `;

    let pdeIdx = 0, ddeIdx = 0, epalIdx = 0;
    clearGroupChartsByPrefix('teachers:');

    const calcTeacherScopeStats = (entries) => {
        const byKey = new Map();
        entries.forEach(it => {
            if (!byKey.has(it.teacher.key)) byKey.set(it.teacher.key, { teacher: it.teacher, types: [] });
            byKey.get(it.teacher.key).types.push(...(it.localTypes || []));
        });
        let active = 0, stopped = 0, eae = 0;
        const isDepType = (tp) => {
            const norm = normalizeText(tp).replace(/ς/g, 'σ');
            return norm.includes('αποχωρησ') || norm.includes('αναχωρησ');
        };
        byKey.forEach(({ teacher, types }) => {
            if (teacher.isEae) eae++;
            const hasDep = types.some(x => isDepType(x.type));
            if (hasDep) {
                const depSecs = new Set();
                const allSecs = new Set();
                (teacher.assignments || []).forEach(a => {
                    const sid = cleanKey(a['Αρ. Τμήματος']);
                    if (!sid) return;
                    allSecs.add(sid);
                    if (isAssignmentDeparture(a)) depSecs.add(sid);
                });
                const hasActiveSec = Array.from(allSecs).some(sid => !depSecs.has(sid));
                if (hasActiveSec) active++;
                else stopped++;
            } else {
                active++;
            }
        });
        return { total: active + stopped, active, stopped, eae };
    };

    const teacherChartMeta = {
        entityTitle: 'Εκπαιδευτικοί',
        totalLabel: 'Σύνολο Εκπ/κών',
        activeLabel: 'Ενεργή Ανάθεση',
        stoppedLabel: 'Αποχωρήσεις',
        extraLabel: 'ΕΑΕ',
        entityLower: 'εκπαιδευτικοί',
        activeShort: 'ενεργ.'
    };

    sortedPdes.forEach(pdeName => {
        const ddeMap = pdeGroups.get(pdeName);
        pdeIdx++;
        const pdeKey = `pde-${pdeIdx}`;

        const pdeEntries = [];
        const pdeSubgroups = [];
        let pdeAssigns = 0;
        ddeMap.forEach((epalMap, dName) => {
            const ddeEntries = [];
            epalMap.forEach(items => {
                items.forEach(it => {
                    pdeEntries.push(it);
                    ddeEntries.push(it);
                    pdeAssigns += it.localAssignCount;
                });
            });
            const dStats = calcTeacherScopeStats(ddeEntries);
            pdeSubgroups.push({
                name: dName,
                total: dStats.total,
                active: dStats.active,
                stopped: dStats.stopped,
                eneegyl: dStats.eae
            });
        });

        const pdeStats = calcTeacherScopeStats(pdeEntries);
        const pdeChartId = `teachers:${pdeKey}`;
        registerGroupChart(pdeChartId, {
            ...teacherChartMeta,
            groupTitle: pdeName,
            groupIcon: '🗺️',
            levelLabel: 'ΠΔΕ',
            subgroupLabel: 'ΔΔΕ',
            totalStudents: pdeStats.total,
            activeStudents: pdeStats.active,
            stoppedStudents: pdeStats.stopped,
            eneegylStudents: pdeStats.eae,
            subgroups: pdeSubgroups
        });

        html += `
            <tr class="group-pde" data-pde="${pdeKey}" data-collapsed="false">
                <td colspan="8">
                    <span class="toggle-arrow">▼</span> 🗺️ ${escapeHTML(pdeName)}
                    <span class="group-badge-wrap">
                        ${buildGroupChartBtnHtml(pdeChartId, 'ΔΔΕ', 'εκπαιδευτικών')}
                        ${formatGroupBadge(pdeStats.total, pdeAssigns, pdeStats.eae)}
                    </span>
                </td>
            </tr>
        `;

        const sortedDdes = Array.from(ddeMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΔΔΕ'));
        sortedDdes.forEach(ddeName => {
            const epalMap = ddeMap.get(ddeName);
            ddeIdx++;
            const ddeKey = `dde-${ddeIdx}`;

            const ddeEntries = [];
            const ddeSubgroups = [];
            let ddeAssigns = 0;
            epalMap.forEach((items, eName) => {
                items.forEach(it => {
                    ddeEntries.push(it);
                    ddeAssigns += it.localAssignCount;
                });
                const eStats = calcTeacherScopeStats(items);
                ddeSubgroups.push({
                    name: eName,
                    total: eStats.total,
                    active: eStats.active,
                    stopped: eStats.stopped,
                    eneegyl: eStats.eae
                });
            });

            const ddeStats = calcTeacherScopeStats(ddeEntries);
            const ddeChartId = `teachers:${ddeKey}`;
            registerGroupChart(ddeChartId, {
                ...teacherChartMeta,
                groupTitle: ddeName,
                groupIcon: '🏛️',
                levelLabel: 'ΔΔΕ',
                subgroupLabel: 'ΕΠΑΛ',
                totalStudents: ddeStats.total,
                activeStudents: ddeStats.active,
                stoppedStudents: ddeStats.stopped,
                eneegylStudents: ddeStats.eae,
                subgroups: ddeSubgroups
            });

            html += `
                <tr class="group-dde child-of-${pdeKey}" data-dde="${ddeKey}" data-collapsed="false">
                    <td colspan="8">
                        <span class="toggle-arrow">▼</span> 🏛️ ${escapeHTML(ddeName)}
                        <span class="group-badge-wrap">
                            ${buildGroupChartBtnHtml(ddeChartId, 'ΕΠΑΛ', 'εκπαιδευτικών')}
                            ${formatGroupBadge(ddeStats.total, ddeAssigns, ddeStats.eae)}
                        </span>
                    </td>
                </tr>
            `;

            const sortedEpals = Array.from(epalMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΕΠΑΛ'));
            sortedEpals.forEach(epalName => {
                const items = epalMap.get(epalName);
                epalIdx++;
                const epalKey = `epal-${epalIdx}`;
                const epalAssigns = items.reduce((sum, it) => sum + it.localAssignCount, 0);
                const epalStats = calcTeacherScopeStats(items);

                const kladosMap = new Map();
                items.forEach(it => {
                    const kl = it.teacher.klados || 'ΧΩΡΙΣ ΚΛΑΔΟ';
                    if (!kladosMap.has(kl)) kladosMap.set(kl, []);
                    kladosMap.get(kl).push(it);
                });
                const epalSubgroups = Array.from(kladosMap.entries()).map(([klName, klItems]) => {
                    const kStats = calcTeacherScopeStats(klItems);
                    return {
                        name: klName,
                        total: kStats.total,
                        active: kStats.active,
                        stopped: kStats.stopped,
                        eneegyl: kStats.eae
                    };
                });

                const epalChartId = `teachers:${epalKey}`;
                registerGroupChart(epalChartId, {
                    ...teacherChartMeta,
                    groupTitle: epalName,
                    groupIcon: '🏫',
                    levelLabel: 'ΕΠΑΛ',
                    subgroupLabel: 'Κλάδο',
                    totalStudents: epalStats.total,
                    activeStudents: epalStats.active,
                    stoppedStudents: epalStats.stopped,
                    eneegylStudents: epalStats.eae,
                    subgroups: epalSubgroups
                });

                html += `
                    <tr class="group-epal child-of-${pdeKey} child-of-${ddeKey}" data-epal="${epalKey}" data-collapsed="false">
                        <td colspan="8">
                            <div class="epal-group-header">
                                ${buildEpalMainHtml(ddeName, epalName)}
                                <span class="group-badge-wrap">
                                    ${buildGroupChartBtnHtml(epalChartId, 'Κλάδο', 'εκπαιδευτικών')}
                                    ${formatGroupBadge(items.length, epalAssigns, epalStats.eae)}
                                </span>
                            </div>
                        </td>
                    </tr>
                `;

                items.forEach(({ teacher: t, localTypes }, idx) => {
                    html += renderTeacherRowHtml(t, idx, {
                        grouped: true,
                        types: localTypes,
                        extraClasses: ['tmima-row', `child-of-${pdeKey}`, `child-of-${ddeKey}`, `child-of-${epalKey}`]
                    });
                });
            });
        });
    });

    html += '</tbody></table>';
    wrap.innerHTML = html;
}

// --- 10.3. Modals Αναθέσεων & Πλήρους Καρτέλας Εκπαιδευτικού ---

// Δημιουργία πίνακα αναθέσεων τμημάτων ενός εκπαιδευτικού (με ημέρα διδασκαλίας)
function renderTeacherAssignmentsTableHtml(teacher) {
    if (!teacher.assignments.length) {
        return '<div class="empty-msg">Ο εκπαιδευτικός δεν έχει καταχωρημένες αναθέσεις σε τμήματα.</div>';
    }
    const sectionMap = new Map(state.allSections.map(s => [s.id, s]));

    // Τμήματα στα οποία ο εκπαιδευτικός έχει «Αποχώρηση» ή «Τροποποίηση Ανάθεσης»
    const departedSectionIds = new Set();
    const modifiedSectionIds = new Set();
    teacher.assignments.forEach(a => {
        const secId = cleanKey(a['Αρ. Τμήματος']);
        if (!secId) return;
        if (isAssignmentDeparture(a)) departedSectionIds.add(secId);
        else if (isAssignmentModification(a)) modifiedSectionIds.add(secId);
    });

    return `
        <div class="table-wrap">
            <table>
                <thead>
                    <tr>
                        <th>Αρ. Τμήματος</th><th>ΕΠΑΛ</th><th>Ειδικότητα</th>
                        <th>Ιδιότητα</th><th>Αρ. Πρακτικού</th><th>Ημερομηνία</th><th>Ώρες</th><th>Τύπος</th><th>Έγκριση</th>
                    </tr>
                </thead>
                <tbody>
                    ${teacher.assignments.map(a => {
                        const secId = cleanKey(a['Αρ. Τμήματος']);
                        const isDeparted = Boolean((secId && departedSectionIds.has(secId)) || isAssignmentDeparture(a));
                        const isModified = !isDeparted && Boolean((secId && modifiedSectionIds.has(secId)) || isAssignmentModification(a));
                        const rowClass = isDeparted ? ' class="row-stopped"' : (isModified ? ' class="row-eneegyl"' : '');
                        const sec = secId ? sectionMap.get(secId) : null;
                        const dayLabel = formatDayLabel(cleanKey(a['ΗΜΕΡΑ ΔΙΔΑΣΚΑΛΙΑΣ'] || a['Ημέρα Διδασκαλίας']) || sec?.day || '');
                        const daySubHtml = dayLabel ? `<div class="tmima-day-sub">${escapeHTML(dayLabel)}</div>` : '';
                        return `
                            <tr${rowClass}>
                                <td><strong>${escapeHTML(secId)}</strong>${daySubHtml}</td>
                                <td>${escapeHTML(a['ΕΠΑΛ'])}</td>
                                <td>${escapeHTML(a['Ειδικότητα'])}</td>
                                <td>${escapeHTML(a['Ιδιότητα'])}</td>
                                <td>${escapeHTML(a['Αρ. Πρακτικού'])}</td>
                                <td>${escapeHTML(formatDate(a['Ημερομηνία']))}</td>
                                <td>${escapeHTML(a['Ώρες'])}</td>
                                <td>${escapeHTML(a['Τύπος'])}</td>
                                <td><span class="badge ${cleanKey(a['Έγκριση']) === 'ΝΑΙ' ? 'badge-ok' : 'badge-stop'}">${escapeHTML(a['Έγκριση'])}</span></td>
                            </tr>
                        `;
                    }).join('')}
                </tbody>
            </table>
        </div>
    `;
}

// Modal προβολής αναθέσεων τμημάτων ενός εκπαιδευτικού
function showTeacherAssignmentsModal(teacherKey) {
    const teacher = state.allTeachersList.find(t => t.key === teacherKey);
    if (!teacher) return;

    const fullName = `${teacher.lastName} ${teacher.firstName}`.trim();
    const bodyHtml = renderTeacherAssignmentsTableHtml(teacher);
    openModal(`👨‍🏫 Αναθέσεις Εκπαιδευτικού — ${fullName} (${teacher.sectionsCount} τμήματα)`, bodyHtml, state.selectedTmimaId);
}

// Modal πλήρους καρτέλας εκπαιδευτικού (στοιχεία d4 + πίνακας αναθέσεων)
function showTeacherDetailsModal(teacherKey, backTmimaId = '') {
    const teacher = state.allTeachersList.find(t => t.key === teacherKey);
    if (!teacher) return;

    const fullName = `${teacher.lastName} ${teacher.firstName}`.trim();
    const recordObj = teacher.rawD4 ? { ...teacher.rawD4 } : {
        'ΕΠΩΝΥΜΟ': teacher.lastName,
        'ΟΝΟΜΑ': teacher.firstName,
        'ΑΜ': teacher.am,
        'ΠΔΕ': teacher.pde,
        'ΔΔΕ': teacher.dde,
        'ΕΠΑΛ': teacher.epal,
        'ΚΛΑΔΟΣ': teacher.klados,
        '2η ΕΙΔΙΚΟΤΗΤΑ': teacher.secondEid,
        'ΚΙΝΗΤΟ': teacher.phone,
        'EMAIL': teacher.email
    };

    const existingNormKeys = new Set(Object.keys(recordObj).map(k => normalizeText(k)));
    if (!existingNormKeys.has('αμ') && teacher.am) recordObj['ΑΜ'] = teacher.am;
    if (!existingNormKeys.has('κλαδος') && !existingNormKeys.has('κλαδοσ') && teacher.klados) recordObj['Κλάδος'] = teacher.klados;
    if (teacher.secondEid && !Array.from(existingNormKeys).some(k => k.includes('2η') || k.includes('2ος') || k.includes('δευτερ'))) {
        recordObj['2η Ειδικότητα'] = teacher.secondEid;
    }

    const fieldsHtml = buildRecordDetailsGridHtml(recordObj);
    const backBtnHtml = backTmimaId
        ? `<button type="button" class="btn btn-secondary" id="backToTeachersBtn" data-tmima="${escapeHTML(backTmimaId)}">
                ⬅ Πίσω στους εκπαιδευτικούς του τμήματος
           </button>`
        : `<span>👨‍🏫 <strong>${escapeHTML(fullName)}</strong>${teacher.am ? ` — ΑΜ: ${escapeHTML(teacher.am)}` : ''}</span>`;

    const bodyHtml = `
        <div class="student-card-header">
            ${backBtnHtml}
            <div class="status-badges-wrap">
                <span class="badge badge-ok">
                    📚 ${teacher.sectionsCount} τμήμα(τα) • ${teacher.assignments.length} ανάθεση(εις)
                </span>
                ${teacher.isEae ? '<span class="badge badge-eae">Ειδική Αγωγή (ΕΑΕ)</span>' : ''}
            </div>
        </div>
        <div class="student-details-grid">
            ${fieldsHtml}
        </div>
        <h3 class="teacher-modal-subtitle">📋 Αναθέσεις Τμημάτων (${teacher.assignments.length})</h3>
        ${renderTeacherAssignmentsTableHtml(teacher)}
    `;

    openModal(`👨‍🏫 Καρτέλα Εκπαιδευτικού — ${fullName}`, bodyHtml, backTmimaId || state.selectedTmimaId);
}

// --- 10.4. Event Listeners Καρτέλας Εκπαιδευτικών ---
document.getElementById('teacherAssignFilter')?.addEventListener('change', renderTeachersDirectory);
document.getElementById('teacherSearchInput')?.addEventListener('input', debounce(renderTeachersDirectory, 150));

document.getElementById('resetTeacherFiltersBtn')?.addEventListener('click', () => {
    ['teacherAssignFilter', 'teacherSearchInput'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
    });
    resetMultiFilterGroup('teachers');
    updateTeacherDependentDropdowns();
    syncActiveFilterHighlights();
    renderTeachersDirectory();
});

document.getElementById('teachersGroupedBtn')?.addEventListener('click', () => {
    if (state.teachersGrouped) return;
    state.teachersGrouped = true;
    renderTeachersDirectory();
});

document.getElementById('teachersUngroupedBtn')?.addEventListener('click', () => {
    if (!state.teachersGrouped) return;
    state.teachersGrouped = false;
    renderTeachersDirectory();
});

document.getElementById('expandAllTeachersBtn')?.addEventListener('click', () => toggleAllGroups(false, '#teachersTabTable'));
document.getElementById('collapseAllTeachersBtn')?.addEventListener('click', () => toggleAllGroups(true, '#teachersTabTable'));

document.getElementById('teachersTabTable')?.addEventListener('click', (e) => {
    const teaBtn = e.target.closest('.student-link[data-teacher-details-key]');
    if (teaBtn) {
        showTeacherDetailsModal(teaBtn.getAttribute('data-teacher-details-key'));
        return;
    }

    const pill = e.target.closest('.click-pill[data-teacher-key]');
    if (pill) {
        showTeacherAssignmentsModal(pill.getAttribute('data-teacher-key'));
        return;
    }
    handleGroupRowClick(e);
});

document.getElementById('printTeachersBtn')?.addEventListener('click', () => window.print());

// ============================================================
// 11. ΚΑΡΤΕΛΑ ΜΑΘΗΤΕΥΟΜΕΝΩΝ (ΚΑΤΑΛΟΓΟΣ, ΦΙΛΤΡΑ & ΟΜΑΔΟΠΟΙΗΣΗ)
// ============================================================

// --- 11.1. Μορφοποίηση Ημέρας & Δημιουργία Καταλόγου Μαθητευομένων ---

// Μετατροπή ημέρας διδασκαλίας σε ευανάγνωστη μορφή (π.χ. ΔΕΥΤΕΡΑ -> Δευτέρα)
function formatDayLabel(rawDay) {
    const s = cleanKey(rawDay);
    if (!s) return '';
    if (s !== s.toLocaleUpperCase('el-GR')) return s;
    const dayMap = {
        'ΔΕΥΤΕΡΑ': 'Δευτέρα',
        'ΤΡΙΤΗ': 'Τρίτη',
        'ΤΕΤΑΡΤΗ': 'Τετάρτη',
        'ΠΕΜΠΤΗ': 'Πέμπτη',
        'ΠΑΡΑΣΚΕΥΗ': 'Παρασκευή',
        'ΣΑΒΒΑΤΟ': 'Σάββατο',
        'ΚΥΡΙΑΚΗ': 'Κυριακή'
    };
    return s.split(/(\s*[,\/\-]\s*|\s+)/).map(part => {
        const up = part.toLocaleUpperCase('el-GR');
        if (dayMap[up]) return dayMap[up];
        return part.length > 1
            ? part.charAt(0).toLocaleUpperCase('el-GR') + part.slice(1).toLocaleLowerCase('el-GR')
            : part;
    }).join('');
}

// Κατασκευή και ευρετηρίαση του ενιαίου καταλόγου μαθητευομένων
function buildStudentsDirectory() {
    const sectionMap = new Map(state.allSections.map(s => [s.id, s]));

    state.allStudentsList = (state.datasets.d3 || []).map(r => {
        const tmimaId = cleanKey(r['Α/Α ΤΜΗΜΑΤΟΣ']);
        const sec = tmimaId ? sectionMap.get(tmimaId) : null;
        const secStudents = tmimaId ? (state.studentsBySection.get(tmimaId) || []) : [];
        const sectionIdx = secStudents.indexOf(r);

        const lastName = cleanKey(r['ΕΠΩΝΥΜΟ'] || r['Επώνυμο']);
        const firstName = cleanKey(r['ΟΝΟΜΑ'] || r['Όνομα']);
        const pde = normalizePdeName(cleanKey(r['ΠΔΕ'] || r['Π.Δ.Ε.']) || getColByKeywords(r, ['πδε', 'περιφερειακ']) || sec?.pde || '');
        const dde = cleanKey(r['ΔΔΕ'] || r['Δ.Δ.Ε.']) || sec?.dde || '';
        const epal = cleanKey(r['ΕΠΑΛ']) || sec?.epal || '';
        const eid = cleanKey(r['ΕΙΔΙΚΟΤΗΤΑ'] || r['Ειδικότητα']) || sec?.eid || '';
        const day = formatDayLabel(cleanKey(r['ΗΜΕΡΑ ΔΙΔΑΣΚΑΛΙΑΣ'] || r['Ημέρα Διδασκαλίας']) || sec?.day || '');
        const gender = cleanKey(r['ΦΥΛΟ'] || r['Φύλο']) || getColByKeywords(r, ['φυλ']);
        const age = getStudentAge(r);
        const phone = cleanKey(r['ΚΙΝΗΤΟ'] || r['Κινητό'] || r['ΤΗΛΕΦΩΝΟ'] || r['Τηλέφωνο']) || getColByKeywords(r, ['κινητ', 'τηλεφ']);
        const email = cleanKey(r['EMAIL'] || r['Email'] || r['E-MAIL'] || r['E-mail']) || getColByKeywords(r, ['mail', 'ταχυδρομ', 'ηλεκτρον']);

        const rawStop = cleanKey(
            r['ΗΜΕΡΟΜΗΝΙΑ ΔΙΑΚΟΠΗΣ'] ||
            r['ΗΜ/ΝΙΑ ΔΙΑΚΟΠΗΣ'] ||
            r['ΗΜ. ΔΙΑΚΟΠΗΣ'] ||
            r['ΔΙΑΚΟΠΗ']
        ) || getColByKeywords(r, ['διακοπ']);
        const formattedStop = formatDate(rawStop);
        const stopDate = (formattedStop && formattedStop !== '-' && formattedStop !== '—') ? formattedStop : '';
        const isStopped = Boolean(stopDate);
        const isEneegyl = isStudentEneegyl(r);

        return {
            raw: r,
            tmimaId,
            day,
            sectionIdx,
            pde,
            pdeShort: pde ? getPdeShortCode(pde) : '—',
            dde,
            epal,
            eid,
            lastName,
            firstName,
            gender,
            age,
            phone,
            email,
            stopDate,
            isStopped,
            isEneegyl,
            searchIndex: normalizeText(`${lastName} ${firstName} ${pde} ${dde} ${epal} ${eid} ${tmimaId} ${day} ${phone} ${email}`)
        };
    }).filter(s => s.lastName || s.firstName || s.tmimaId)
      .sort((a, b) =>
          a.lastName.localeCompare(b.lastName, 'el') ||
          a.firstName.localeCompare(b.firstName, 'el')
      );

    state.allStudentsList.forEach((s, i) => { s.dirIdx = i; });
}

// Συμπλήρωση & αλληλεξαρτώμενη ενημέρωση φίλτρων ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ -> Ειδικότητα (Μαθητευόμενοι)
function populateStudentFilterDropdowns() {
    updateStudentDependentDropdowns();
}

function updateStudentDependentDropdowns() {
    const syncLevel = (key, sourceList, field) => {
        const values = Array.from(new Set(sourceList.map(s => s[field]).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'el'));
        syncMultiFilterAvailable(key, values);
        return isMultiFilterActive(key)
            ? sourceList.filter(s => state.multiFilters[key].selected.has(s[field]))
            : sourceList;
    };

    const byPde = syncLevel('studentPde', state.allStudentsList, 'pde');
    const byDde = syncLevel('studentDde', byPde, 'dde');
    const byEpal = syncLevel('studentEpal', byDde, 'epal');
    syncLevel('studentEid', byEpal, 'eid');
}

// --- 11.2. Φιλτράρισμα & Απόδοση Πίνακα Μαθητευομένων ---

// Επιστροφή φιλτραρισμένων μαθητευομένων (ΠΔΕ, ΔΔΕ, ΕΠΑΛ, Ειδικότητα, Φίλτρα, Αναζήτηση)
function getFilteredStudents() {
    const hasPde = isMultiFilterActive('studentPde');
    const hasDde = isMultiFilterActive('studentDde');
    const hasEpal = isMultiFilterActive('studentEpal');
    const hasEid = isMultiFilterActive('studentEid');
    const statusVal = document.getElementById('studentStatusFilter')?.value || '';
    const searchVal = normalizeText(document.getElementById('studentSearchInput')?.value || '');

    return state.allStudentsList.filter(s => {
        if (hasPde && !state.multiFilters.studentPde.selected.has(s.pde)) return false;
        if (hasDde && !state.multiFilters.studentDde.selected.has(s.dde)) return false;
        if (hasEpal && !state.multiFilters.studentEpal.selected.has(s.epal)) return false;
        if (hasEid && !state.multiFilters.studentEid.selected.has(s.eid)) return false;
        if (statusVal === 'active' && s.isStopped) return false;
        if (statusVal === 'stopped' && !s.isStopped) return false;
        if (statusVal === 'eneegyl' && !s.isEneegyl) return false;
        if (statusVal === 'gender_male') {
            const g = normalizeText(s.gender);
            if (!(g.startsWith('α') || g === 'm' || g === 'male')) return false;
        }
        if (statusVal === 'gender_female') {
            const g = normalizeText(s.gender);
            if (!(g.startsWith('γ') || g.startsWith('θ') || g === 'f' || g === 'female')) return false;
        }
        if (statusVal === 'age_18_25' && !(s.age !== null && s.age >= 18 && s.age <= 25)) return false;
        if (statusVal === 'age_26_40' && !(s.age !== null && s.age >= 26 && s.age <= 40)) return false;
        if (statusVal === 'age_over_40' && !(s.age !== null && s.age > 40)) return false;
        if (searchVal && !s.searchIndex.includes(searchVal)) return false;
        return true;
    });
}

// Δημιουργία HTML μίας γραμμής μαθητευόμενου
function renderStudentRowHtml(s, idx, { grouped, extraClasses = [] }) {
    const phoneHtml = s.phone
        ? `<a href="tel:${escapeHTML(s.phone.replace(/\s+/g, ''))}" class="contact-link">📱 ${escapeHTML(s.phone)}</a>`
        : '—';
    const emailHtml = s.email
        ? `<a href="mailto:${escapeHTML(s.email)}" class="contact-link">✉️ ${escapeHTML(s.email)}</a>`
        : '—';

    const rowClasses = [...extraClasses];
    if (s.isStopped) rowClasses.push('row-stopped');
    else if (s.isEneegyl) rowClasses.push('row-eneegyl');

    const eneegylTag = s.isEneegyl
        ? `<span class="badge badge-eneegyl">ΕΝΕΕΓΥΛ</span>`
        : '';

    const daySubHtml = s.day
        ? `<div class="tmima-day-sub">${escapeHTML(s.day)}</div>`
        : '';

    const tmimaHtml = s.tmimaId
        ? `<span class="click-pill aa-pill" data-student-tmima="${escapeHTML(s.tmimaId)}" title="Κλικ για προβολή των μαθητευομένων του τμήματος">${escapeHTML(s.tmimaId)}</span>${daySubHtml}`
        : '—';

    const pdeCellHtml = grouped
        ? ''
        : `<td><span class="badge" style="background:#e0f2fe; color:#0369a1;" title="${escapeHTML(s.pde)}">${escapeHTML(s.pdeShort)}</span></td>`;

    const schoolEidCellHtml = grouped
        ? `<td>${escapeHTML(s.eid) || '—'}</td>`
        : `<td><strong>${escapeHTML(s.epal) || '—'}</strong>${s.eid ? `<br><span class="student-eid-sub">${escapeHTML(s.eid)}</span>` : ''}</td>`;

    return `
        <tr${rowClasses.length ? ` class="${rowClasses.join(' ')}"` : ''}>
            <td>${idx + 1}</td>
            ${pdeCellHtml}
            <td>
                <button type="button" class="student-link" data-dir-idx="${s.dirIdx}">
                    ${escapeHTML(s.lastName) || '—'}
                </button>
            </td>
            <td>
                <button type="button" class="student-link" data-dir-idx="${s.dirIdx}">
                    ${escapeHTML(s.firstName) || '—'}
                </button>
            </td>
            <td>${escapeHTML(s.gender) || '—'}</td>
            <td class="col-center">${s.age !== null ? escapeHTML(String(s.age)) : '—'}</td>
            <td class="col-phone">${phoneHtml}</td>
            <td class="col-email">${emailHtml}</td>
            ${schoolEidCellHtml}
            <td class="col-center">${tmimaHtml}</td>
            <td>
                <div class="status-badges-wrap">
                    <span class="badge ${!s.isStopped ? 'badge-ok' : 'badge-stop'}" title="${s.isStopped ? 'Διακοπή: ' + escapeHTML(s.stopDate) : 'Ενεργός μαθητευόμενος'}">
                        ${!s.isStopped ? 'Ενεργός' : 'Διακοπή (' + escapeHTML(s.stopDate) + ')'}
                    </span>
                    ${eneegylTag}
                </div>
            </td>
        </tr>
    `;
}

// Κύρια απόδοση του πίνακα μαθητευομένων (ομαδοποιημένη ή αλφαβητική προβολή)
function renderStudentsDirectory() {
    _syncLayoutState();
    const wrap = document.getElementById('studentsTabTable');
    const titleEl = document.getElementById('studentsListTitle');
    if (!wrap) return;

    const grouped = state.studentsGrouped;
    document.getElementById('studentsGroupedBtn')?.classList.toggle('active', grouped);
    document.getElementById('studentsUngroupedBtn')?.classList.toggle('active', !grouped);
    const expandBtn = document.getElementById('expandAllStudentsBtn');
    const collapseBtn = document.getElementById('collapseAllStudentsBtn');
    if (expandBtn) expandBtn.style.display = grouped ? '' : 'none';
    if (collapseBtn) collapseBtn.style.display = grouped ? '' : 'none';

    const filtered = getFilteredStudents();
    const statusSelectEl = document.getElementById('studentStatusFilter');
    const statusFilter = statusSelectEl?.value || '';
    const statusFilterLabel = statusFilter
        ? (statusSelectEl.options[statusSelectEl.selectedIndex]?.textContent?.trim() || '')
        : '';

    if (titleEl) titleEl.textContent = `🎓 Κατάσταση Μαθητευομένων (${filtered.length})`;

    if (filtered.length === 0) {
        wrap.innerHTML = '<div class="empty-msg">Δεν βρέθηκαν μαθητευόμενοι με αυτά τα κριτήρια (ή δεν έχουν φορτωθεί τα αρχεία).</div>';
        return;
    }

    if (!grouped) {
        const sortedFlat = [...filtered].sort((a, b) =>
            a.lastName.localeCompare(b.lastName, 'el') ||
            a.firstName.localeCompare(b.firstName, 'el')
        );

        wrap.innerHTML = `
            <table class="students-dir-table">
                <colgroup>
                    <col style="width:4%">
                    <col style="width:4.5%">
                    <col style="width:11.5%">
                    <col style="width:9%">
                    <col style="width:5.5%">
                    <col style="width:5%">
                    <col style="width:10%">
                    <col style="width:16%">
                    <col style="width:16.5%">
                    <col style="width:6.5%">
                    <col style="width:11.5%">
                </colgroup>
                <thead>
                    <tr>
                        <th class="col-center">Α/Α</th>
                        <th>ΠΔΕ</th>
                        <th>Επώνυμο</th>
                        <th>Όνομα</th>
                        <th>Φύλο</th>
                        <th class="col-center">Ηλικία</th>
                        <th>Κινητό</th>
                        <th>Email</th>
                        <th>ΕΠΑΛ / Ειδικότητα</th>
                        <th class="col-center">Τμήμα</th>
                        <th>Κατάσταση</th>
                    </tr>
                </thead>
                <tbody>
                    ${sortedFlat.map((s, idx) => renderStudentRowHtml(s, idx, { grouped: false })).join('')}
                </tbody>
            </table>
        `;
        return;
    }

    // Ομαδοποίηση ανά ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ
    const pdeGroups = new Map();
    filtered.forEach(s => {
        const pdeName = s.pde || 'ΧΩΡΙΣ ΠΔΕ';
        const ddeName = s.dde || 'ΧΩΡΙΣ ΔΔΕ';
        const epalName = s.epal || 'ΧΩΡΙΣ ΕΠΑΛ';

        if (!pdeGroups.has(pdeName)) pdeGroups.set(pdeName, new Map());
        const ddeMap = pdeGroups.get(pdeName);
        if (!ddeMap.has(ddeName)) ddeMap.set(ddeName, new Map());
        const epalMap = ddeMap.get(ddeName);
        if (!epalMap.has(epalName)) epalMap.set(epalName, []);
        epalMap.get(epalName).push(s);
    });

    const formatStudentGroupBadge = (total, stopped, eneegyl) => {
        const active = Math.max(0, total - stopped);
        const parts = [`Μαθητές: ${total}/${active}`];
        if (stopped > 0 && statusFilter !== 'eneegyl' && statusFilter !== 'active') parts.push(`⛔ ${stopped}`);
        if (eneegyl > 0 && statusFilter !== 'stopped') parts.push(`🟢 ${eneegyl}`);
        return `<span class="group-badge" title="Μαθητές: ${total} εγγεγραμμένοι / ${active} ενεργοί">${parts.join(' | ')}</span>`;
    };

    const buildStudentGroupRowContent = (leftHtml, total, stopped, eneegyl, { isEpal = false, chartBtnHtml = '' } = {}) => {
        const rightBadgeHtml = `
            <span class="group-badge-wrap">
                ${chartBtnHtml}
                ${formatStudentGroupBadge(total, stopped, eneegyl)}
            </span>
        `;
        if (!statusFilter || !statusFilterLabel) {
            if (isEpal) {
                return `
                    <div class="epal-group-header">
                        ${leftHtml}
                        ${rightBadgeHtml}
                    </div>
                `;
            }
            return `${leftHtml}${rightBadgeHtml}`;
        }
        return `
            <div class="group-bar-grid">
                <span class="group-bar-left">${leftHtml}</span>
                <span class="group-bar-center">
                    <span class="group-filter-badge">${escapeHTML(statusFilterLabel)}: ${total}</span>
                </span>
                <span class="group-bar-right">${rightBadgeHtml}</span>
            </div>
        `;
    };

    const sortedPdes = Array.from(pdeGroups.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΠΔΕ'));

    let html = `
        <table class="students-dir-table">
            <colgroup>
                <col style="width:4%">
                <col style="width:12.5%">
                <col style="width:9.5%">
                <col style="width:6%">
                <col style="width:5.5%">
                <col style="width:10.5%">
                <col style="width:17%">
                <col style="width:16.5%">
                <col style="width:7%">
                <col style="width:11.5%">
            </colgroup>
            <thead>
                <tr>
                    <th class="col-center">Α/Α</th>
                    <th>Επώνυμο</th>
                    <th>Όνομα</th>
                    <th>Φύλο</th>
                    <th class="col-center">Ηλικία</th>
                    <th>Κινητό</th>
                    <th>Email</th>
                    <th>Ειδικότητα</th>
                    <th class="col-center">Τμήμα</th>
                    <th>Κατάσταση</th>
                </tr>
            </thead>
            <tbody>
    `;

    let pdeIdx = 0, ddeIdx = 0, epalIdx = 0;
    clearGroupChartsByPrefix('students:');

    sortedPdes.forEach(pdeName => {
        const ddeMap = pdeGroups.get(pdeName);
        pdeIdx++;
        const pdeKey = `pde-${pdeIdx}`;

        let pdeTotal = 0, pdeStopped = 0, pdeEneegyl = 0;
        const pdeSubgroups = [];
        ddeMap.forEach((epalMap, dName) => {
            let dTot = 0, dStop = 0, dEne = 0;
            epalMap.forEach(items => {
                dTot += items.length;
                dStop += items.filter(x => x.isStopped).length;
                dEne += items.filter(x => x.isEneegyl).length;
            });
            pdeTotal += dTot;
            pdeStopped += dStop;
            pdeEneegyl += dEne;
            pdeSubgroups.push({
                name: dName,
                total: dTot,
                active: Math.max(0, dTot - dStop),
                stopped: dStop,
                eneegyl: dEne
            });
        });

        const pdeChartId = `students:${pdeKey}`;
        registerGroupChart(pdeChartId, {
            groupTitle: pdeName,
            groupIcon: '🗺️',
            levelLabel: 'ΠΔΕ',
            subgroupLabel: 'ΔΔΕ',
            totalStudents: pdeTotal,
            activeStudents: Math.max(0, pdeTotal - pdeStopped),
            stoppedStudents: pdeStopped,
            eneegylStudents: pdeEneegyl,
            subgroups: pdeSubgroups
        });

        html += `
            <tr class="group-pde" data-pde="${pdeKey}" data-collapsed="false">
                <td colspan="10">
                    ${buildStudentGroupRowContent(`<span class="toggle-arrow">▼</span> 🗺️ ${escapeHTML(pdeName)}`, pdeTotal, pdeStopped, pdeEneegyl, { chartBtnHtml: buildGroupChartBtnHtml(pdeChartId, 'ΔΔΕ') })}
                </td>
            </tr>
        `;

        const sortedDdes = Array.from(ddeMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΔΔΕ'));
        sortedDdes.forEach(ddeName => {
            const epalMap = ddeMap.get(ddeName);
            ddeIdx++;
            const ddeKey = `dde-${ddeIdx}`;

            let ddeTotal = 0, ddeStopped = 0, ddeEneegyl = 0;
            const ddeSubgroups = [];
            epalMap.forEach((items, eName) => {
                const eTot = items.length;
                const eStop = items.filter(x => x.isStopped).length;
                const eEne = items.filter(x => x.isEneegyl).length;
                ddeTotal += eTot;
                ddeStopped += eStop;
                ddeEneegyl += eEne;
                ddeSubgroups.push({
                    name: eName,
                    total: eTot,
                    active: Math.max(0, eTot - eStop),
                    stopped: eStop,
                    eneegyl: eEne
                });
            });

            const ddeChartId = `students:${ddeKey}`;
            registerGroupChart(ddeChartId, {
                groupTitle: ddeName,
                groupIcon: '🏛️',
                levelLabel: 'ΔΔΕ',
                subgroupLabel: 'ΕΠΑΛ',
                totalStudents: ddeTotal,
                activeStudents: Math.max(0, ddeTotal - ddeStopped),
                stoppedStudents: ddeStopped,
                eneegylStudents: ddeEneegyl,
                subgroups: ddeSubgroups
            });

            html += `
                <tr class="group-dde child-of-${pdeKey}" data-dde="${ddeKey}" data-collapsed="false">
                    <td colspan="10">
                        ${buildStudentGroupRowContent(`<span class="toggle-arrow">▼</span> 🏛️ ${escapeHTML(ddeName)}`, ddeTotal, ddeStopped, ddeEneegyl, { chartBtnHtml: buildGroupChartBtnHtml(ddeChartId, 'ΕΠΑΛ') })}
                    </td>
                </tr>
            `;

            const sortedEpals = Array.from(epalMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΕΠΑΛ'));
            sortedEpals.forEach(epalName => {
                const items = epalMap.get(epalName);
                epalIdx++;
                const epalKey = `epal-${epalIdx}`;
                const epalStopped = items.filter(x => x.isStopped).length;
                const epalEneegyl = items.filter(x => x.isEneegyl).length;

                const tmimaMap = new Map();
                items.forEach(s => {
                    const key = s.tmimaId || s.eid || 'ΧΩΡΙΣ ΤΜΗΜΑ';
                    if (!tmimaMap.has(key)) {
                        tmimaMap.set(key, {
                            name: s.eid || s.tmimaId || 'ΧΩΡΙΣ ΤΜΗΜΑ',
                            subtitle: s.tmimaId ? `Τμήμα ${s.tmimaId}` : '',
                            total: 0,
                            active: 0,
                            stopped: 0,
                            eneegyl: 0
                        });
                    }
                    const entry = tmimaMap.get(key);
                    entry.total++;
                    if (s.isStopped) entry.stopped++;
                    else entry.active++;
                    if (s.isEneegyl) entry.eneegyl++;
                });

                const epalChartId = `students:${epalKey}`;
                registerGroupChart(epalChartId, {
                    groupTitle: epalName,
                    groupIcon: '🏫',
                    levelLabel: 'ΕΠΑΛ',
                    subgroupLabel: 'Τμήμα / Ειδικότητα',
                    totalStudents: items.length,
                    activeStudents: Math.max(0, items.length - epalStopped),
                    stoppedStudents: epalStopped,
                    eneegylStudents: epalEneegyl,
                    subgroups: Array.from(tmimaMap.values())
                });

                html += `
                    <tr class="group-epal child-of-${pdeKey} child-of-${ddeKey}" data-epal="${epalKey}" data-collapsed="false">
                        <td colspan="10">
                            ${buildStudentGroupRowContent(buildEpalMainHtml(ddeName, epalName), items.length, epalStopped, epalEneegyl, { isEpal: true, chartBtnHtml: buildGroupChartBtnHtml(epalChartId, 'Τμήμα') })}
                        </td>
                    </tr>
                `;

                items.forEach((s, idx) => {
                    html += renderStudentRowHtml(s, idx, {
                        grouped: true,
                        extraClasses: ['tmima-row', `child-of-${pdeKey}`, `child-of-${ddeKey}`, `child-of-${epalKey}`]
                    });
                });
            });
        });
    });

    html += '</tbody></table>';
    wrap.innerHTML = html;
}

// --- 11.3. Event Listeners Καρτέλας Μαθητευομένων ---
document.getElementById('studentStatusFilter')?.addEventListener('change', renderStudentsDirectory);
document.getElementById('studentSearchInput')?.addEventListener('input', debounce(renderStudentsDirectory, 150));

document.getElementById('resetStudentFiltersBtn')?.addEventListener('click', () => {
    ['studentStatusFilter', 'studentSearchInput'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
    });
    resetMultiFilterGroup('students');
    updateStudentDependentDropdowns();
    syncActiveFilterHighlights();
    renderStudentsDirectory();
});

document.getElementById('studentsGroupedBtn')?.addEventListener('click', () => {
    if (state.studentsGrouped) return;
    state.studentsGrouped = true;
    renderStudentsDirectory();
});

document.getElementById('studentsUngroupedBtn')?.addEventListener('click', () => {
    if (!state.studentsGrouped) return;
    state.studentsGrouped = false;
    renderStudentsDirectory();
});

document.getElementById('expandAllStudentsBtn')?.addEventListener('click', () => toggleAllGroups(false, '#studentsTabTable'));
document.getElementById('collapseAllStudentsBtn')?.addEventListener('click', () => toggleAllGroups(true, '#studentsTabTable'));

document.getElementById('studentsTabTable')?.addEventListener('click', (e) => {
    const stuBtn = e.target.closest('.student-link[data-dir-idx]');
    if (stuBtn) {
        const s = state.allStudentsList[Number(stuBtn.getAttribute('data-dir-idx'))];
        if (!s) return;
        if (s.tmimaId && s.sectionIdx >= 0) {
            showStudentDetails(s.tmimaId, s.sectionIdx);
        } else {
            openStudentRecordModal(s.raw, s.tmimaId);
        }
        return;
    }

    const tmimaPill = e.target.closest('.click-pill[data-student-tmima]');
    if (tmimaPill) {
        showStudents(tmimaPill.getAttribute('data-student-tmima'));
        return;
    }

    handleGroupRowClick(e);
});

document.getElementById('printStudentsBtn')?.addEventListener('click', () => window.print());

// ============================================================
// 11Β. ΚΑΡΤΕΛΑ ΕΡΓΟΔΟΤΩΝ (ΚΑΤΑΛΟΓΟΣ ΤΟΠΟΘΕΤΗΣΕΩΝ, ΦΙΛΤΡΑ & ΟΜΑΔΟΠΟΙΗΣΗ)
// ============================================================

// Εξαγωγή τιμής στήλης με ακριβή αντιστοίχιση ονόματος ή λέξεις-κλειδιά (με εξαιρέσεις)
function getEmployerField(row, exactNames, includeKeywords = [], excludeKeywords = []) {
    if (!row) return '';
    const entries = Object.entries(row);
    const normKey = (k) => normalizeText(k).replace(/ς/g, 'σ').replace(/[.\s_-]+/g, ' ').trim();
    const compactKey = (k) => normKey(k).replace(/\s+/g, '');

    const exactNorms = exactNames.map(normKey);
    const exactCompacts = exactNames.map(compactKey);

    for (let i = 0; i < exactNorms.length; i++) {
        const targetNorm = exactNorms[i];
        const targetCompact = exactCompacts[i];
        for (const [k, v] of entries) {
            if (normKey(k) === targetNorm || compactKey(k) === targetCompact) {
                const val = cleanKey(v);
                if (val) return val;
            }
        }
    }

    if (includeKeywords.length) {
        const incNorms = includeKeywords.map(normKey);
        const excNorms = excludeKeywords.map(normKey);
        for (const [k, v] of entries) {
            const nk = normKey(k);
            const ck = compactKey(k);
            const matchesInc = incNorms.some(kw => nk.includes(kw) || ck.includes(kw.replace(/\s+/g, '')));
            const matchesExc = excNorms.some(kw => nk.includes(kw) || ck.includes(kw.replace(/\s+/g, '')));
            if (matchesInc && !matchesExc) {
                const val = cleanKey(v);
                if (val) return val;
            }
        }
    }
    return '';
}

// Κατασκευή και ευρετηρίαση του καταλόγου τοποθετήσεων από το 5ο αρχείο (d5)
function buildEmployersDirectory() {
    const studentByAppIdMap = new Map();
    const studentByNameMap = new Map();
    (state.allStudentsList || []).forEach(s => {
        const appId = cleanKey(s.raw?.['ΑΙΤΗΣΗ'] || s.raw?.['Α/Α ΑΙΤΗΣΗΣ']);
        if (appId) studentByAppIdMap.set(appId, s);
        const k1 = normalizeText(`${s.lastName} ${s.firstName}`);
        const k2 = normalizeText(`${s.firstName} ${s.lastName}`);
        if (k1) {
            if (!studentByNameMap.has(k1)) studentByNameMap.set(k1, []);
            studentByNameMap.get(k1).push(s);
        }
        if (k2 && k2 !== k1) {
            if (!studentByNameMap.has(k2)) studentByNameMap.set(k2, []);
            studentByNameMap.get(k2).push(s);
        }
    });

    const sectionsByEpalEidMap = new Map();
    (state.allSections || []).forEach(sec => {
        const key = `${normalizeText(sec.epal)}||${normalizeText(sec.eid)}`;
        if (!sectionsByEpalEidMap.has(key)) sectionsByEpalEidMap.set(key, []);
        sectionsByEpalEidMap.get(key).push(sec.id);
    });

    state.allEmployersList = (state.datasets.d5 || []).map(r => {
        const rawPde = getEmployerField(r, ['ΠΔΕ', 'Π.Δ.Ε.', 'Περιφερειακή Διεύθυνση', 'Περιφερειακή Διεύθυνση Εκπαίδευσης'], ['πδε', 'περιφερειακ']);
        const pde = normalizePdeName(rawPde);
        const dde = getEmployerField(r, ['ΔΔΕ', 'Δ.Δ.Ε.', 'Διεύθυνση Δευτεροβάθμιας', 'Διεύθυνση Εκπαίδευσης'], ['δδε']);
        const epal = getEmployerField(r, ['ΕΠΑΛ', 'Ε.Π.Α.Λ.', 'Σχολείο', 'Σχολική Μονάδα'], ['επαλ', 'σχολ']);
        const eid = getEmployerField(r, ['Ειδικότητα', 'Ειδικότητα Μαθητείας'], ['ειδικοτ']);
        const foreas = getEmployerField(
            r,
            ['Φορέας', 'Τύπος Φορέα', 'Κατηγορία Φορέα', 'Είδος Φορέα'],
            ['φορεα'],
            ['επωνυμ', 'αφμ', 'διευθυν', 'τηλεφ', 'email', 'mail', 'πολη', 'δημο', 'τκ', 'περιοχ']
        );
        const dth = getEmployerField(
            r,
            ['ΔΘ', 'Δ.Θ.', 'Διαθέσιμες Θέσεις', 'Δηλωθείσες Θέσεις', 'Διατιθέμενες Θέσεις', 'Θέσεις', 'Αριθμός Θέσεων', 'Α/Α ΔΘ', 'Κωδικός ΔΘ'],
            ['δθ', 'διαθεσιμ', 'θεσει', 'θεσεων']
        );
        const eponimia = getEmployerField(
            r,
            ['ΕΠΩΝΥΜΙΑ ΦΟΡΕΑ ΤΟΠΟΘΕΤΗΣΗΣ', 'Επωνυμία Φορέα Τοποθέτησης', 'Επωνυμία Φορέα', 'Επωνυμία Εργοδότη', 'Επωνυμία Επιχείρησης', 'Επωνυμία'],
            ['επωνυμια φορεα τοποθετηση', 'επωνυμ']
        ) || getEmployerField(r, [], ['εργοδοτ'], ['αφμ', 'τηλεφ', 'email', 'mail', 'διευθυν']);

        const studentLast = getEmployerField(
            r,
            ['ΕΠΩΝΥΜΟ ΜΑΘΗΤΕΥΟΜΕΝΟΥ', 'ΕΠΩΝΥΜΟ ΜΑΘΗΤΗ', 'ΕΠΩΝΥΜΟ', 'Επώνυμο Μαθητευόμενου', 'Επώνυμο Μαθητή', 'Επώνυμο'],
            ['επωνυμο'],
            ['επωνυμι', 'φορεα', 'εργοδοτ', 'υπευθυν', 'εκπαιδ', 'πατρ', 'μητρ']
        );
        const studentFirst = getEmployerField(
            r,
            ['ΟΝΟΜΑ ΜΑΘΗΤΕΥΟΜΕΝΟΥ', 'ΟΝΟΜΑ ΜΑΘΗΤΗ', 'ΟΝΟΜΑ', 'Όνομα Μαθητευόμενου', 'Όνομα Μαθητή', 'Όνομα'],
            ['ονομα'],
            ['ονοματεπ', 'επωνυμι', 'φορεα', 'εργοδοτ', 'υπευθυν', 'εκπαιδ', 'πατρ', 'μητρ']
        );
        const studentFullRaw = getEmployerField(
            r,
            ['ΟΝΟΜΑΤΕΠΩΝΥΜΟ ΜΑΘΗΤΕΥΟΜΕΝΟΥ', 'ΟΝΟΜΑΤΕΠΩΝΥΜΟ ΜΑΘΗΤΗ', 'ΟΝΟΜΑΤΕΠΩΝΥΜΟ', 'ΜΑΘΗΤΕΥΟΜΕΝΟΣ', 'ΜΑΘΗΤΗΣ', 'Ονοματεπώνυμο Μαθητευόμενου', 'Ονοματεπώνυμο Μαθητή', 'Ονοματεπώνυμο', 'Μαθητευόμενος', 'Μαθητής'],
            ['ονοματεπ', 'μαθητευομεν', 'μαθητη'],
            ['φορεα', 'εργοδοτ', 'υπευθυν', 'εκπαιδ', 'αριθμ', 'πληθ', 'θεσ', 'αμ', 'αφμ', 'ημερομην', 'ηλικι', 'φυλ', 'τηλεφ', 'κινητ', 'mail']
        );
        const studentName = (studentLast || studentFirst)
            ? `${studentLast} ${studentFirst}`.trim()
            : studentFullRaw;

        const appId = getEmployerField(r, ['Α/Α ΑΙΤΗΣΗΣ', 'ΑΙΤΗΣΗ', 'Αρ. Αίτησης'], ['αιτηση']);
        let matchedStudent = (appId && studentByAppIdMap.get(appId)) || null;
        if (!matchedStudent && studentName) {
            const normStu = normalizeText(studentName).replace(/\s+/g, ' ');
            const candidates = studentByNameMap.get(normStu) || [];
            if (candidates.length === 1) {
                matchedStudent = candidates[0];
            } else if (candidates.length > 1) {
                matchedStudent = candidates.find(c => normalizeText(c.epal) === normalizeText(epal)) || candidates[0];
            }
        }
        const matchedStudentDirIdx = matchedStudent ? matchedStudent.dirIdx : -1;
        const isEneegyl = Boolean(matchedStudent?.isEneegyl || isStudentEneegyl(r));
        const rawStopDate = formatDate(getEmployerField(r, ['ΗΜΕΡΟΜΗΝΙΑ ΔΙΑΚΟΠΗΣ', 'ΗΜ/ΝΙΑ ΔΙΑΚΟΠΗΣ', 'ΗΜ. ΔΙΑΚΟΠΗΣ', 'ΔΙΑΚΟΠΗ'], ['διακοπ']));
        const hasRawStop = Boolean(rawStopDate && rawStopDate !== '-' && rawStopDate !== '—');
        const isStopped = Boolean(matchedStudent?.isStopped || hasRawStop);
        const stopDate = matchedStudent?.stopDate || (hasRawStop ? rawStopDate : '');

        const rawTmimaId = getEmployerField(
            r,
            ['ΚΩΔΙΚΟΣ ΤΜΗΜΑΤΟΣ', 'Κωδικός Τμήματος', 'Α/Α ΤΜΗΜΑΤΟΣ', 'Α/Α Τμήματος', 'ΤΜΗΜΑ', 'Τμήμα'],
            ['τμημα'],
            ['ονομα', 'επωνυμ']
        );
        let tmimaId = rawTmimaId || matchedStudent?.tmimaId || '';
        if (!tmimaId && epal && eid) {
            const matchingSecs = sectionsByEpalEidMap.get(`${normalizeText(epal)}||${normalizeText(eid)}`) || [];
            if (matchingSecs.length === 1) tmimaId = matchingSecs[0];
        }

        const thesiType = dth === '0' ? 'free' : (dth === '1' ? 'reserved' : '');
        const thesiLabel = thesiType === 'free' ? 'Ελεύθερη' : (thesiType === 'reserved' ? 'Δεσμευμένη' : dth);

        return {
            raw: r,
            pde,
            pdeShort: pde ? getPdeShortCode(pde) : '—',
            dde,
            epal,
            eid,
            foreas,
            dth,
            thesiType,
            thesiLabel,
            eponimia,
            studentName,
            matchedStudentDirIdx,
            tmimaId,
            isEneegyl,
            isStopped,
            stopDate,
            searchIndex: normalizeText(`${pde} ${dde} ${epal} ${eid} ${foreas} ${dth} ${thesiLabel} ${eponimia} ${studentName} ${tmimaId} ${isEneegyl ? 'ενεεγυλ' : ''} ${isStopped ? 'διακοπη διακοπες' : ''}`)
        };
    }).filter(emp => emp.eponimia || emp.epal || emp.eid || emp.foreas || emp.dth || emp.studentName)
      .sort((a, b) =>
          a.pde.localeCompare(b.pde, 'el') ||
          a.dde.localeCompare(b.dde, 'el') ||
          a.epal.localeCompare(b.epal, 'el') ||
          a.eid.localeCompare(b.eid, 'el') ||
          a.eponimia.localeCompare(b.eponimia, 'el')
      );

    state.allEmployersList.forEach((emp, i) => { emp.dirIdx = i; });
}

// Συμπλήρωση & αλληλεξαρτώμενη ενημέρωση φίλτρων ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ -> Ειδικότητα -> Φορέας (Εργοδότες)
function populateEmployerFilterDropdowns() {
    updateEmployerDependentDropdowns();
}

function updateEmployerDependentDropdowns() {
    const syncLevel = (key, sourceList, field) => {
        const values = Array.from(new Set(sourceList.map(e => e[field]).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'el'));
        syncMultiFilterAvailable(key, values);
        return isMultiFilterActive(key)
            ? sourceList.filter(e => state.multiFilters[key].selected.has(e[field]))
            : sourceList;
    };

    const byPde = syncLevel('employerPde', state.allEmployersList, 'pde');
    const byDde = syncLevel('employerDde', byPde, 'dde');
    const byEpal = syncLevel('employerEpal', byDde, 'epal');
    const byEid = syncLevel('employerEid', byEpal, 'eid');

    const foreasSel = document.getElementById('employerForeasFilter');
    if (foreasSel) {
        const prevVal = foreasSel.value;
        const foreis = Array.from(new Set(byEid.map(e => e.foreas).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'el'));
        foreasSel.innerHTML = `
            <option value="">-- Όλες οι Τοποθετήσεις --</option>
            <optgroup label="Θέση">
                <option value="thesi_free">🟢 Ελεύθερη</option>
                <option value="thesi_reserved">🟣 Δεσμευμένη</option>
            </optgroup>
            <optgroup label="Μαθητευόμενος">
                <option value="eneegyl">🟢 ΕΝΕΕΓΥΛ</option>
                <option value="stopped">⛔ Με Διακοπή</option>
            </optgroup>
            ${foreis.length ? `<optgroup label="Φορέας">${foreis.map(f => `<option value="foreas:${escapeHTML(f)}">${escapeHTML(f)}</option>`).join('')}</optgroup>` : ''}
        `;
        if (prevVal && Array.from(foreasSel.options).some(o => o.value === prevVal)) {
            foreasSel.value = prevVal;
        }
    }
}

// Επιστροφή φιλτραρισμένων τοποθετήσεων
function getFilteredEmployers() {
    const hasPde = isMultiFilterActive('employerPde');
    const hasDde = isMultiFilterActive('employerDde');
    const hasEpal = isMultiFilterActive('employerEpal');
    const hasEid = isMultiFilterActive('employerEid');
    const filterVal = document.getElementById('employerForeasFilter')?.value || '';
    const searchVal = normalizeText(document.getElementById('employerSearchInput')?.value || '');

    return state.allEmployersList.filter(emp => {
        if (hasPde && !state.multiFilters.employerPde.selected.has(emp.pde)) return false;
        if (hasDde && !state.multiFilters.employerDde.selected.has(emp.dde)) return false;
        if (hasEpal && !state.multiFilters.employerEpal.selected.has(emp.epal)) return false;
        if (hasEid && !state.multiFilters.employerEid.selected.has(emp.eid)) return false;
        if (filterVal === 'thesi_free' && emp.thesiType !== 'free') return false;
        if (filterVal === 'thesi_reserved' && emp.thesiType !== 'reserved') return false;
        if (filterVal === 'eneegyl' && !emp.isEneegyl) return false;
        if (filterVal === 'stopped' && !emp.isStopped) return false;
        if (filterVal.startsWith('foreas:') && emp.foreas !== filterVal.slice(7)) return false;
        if (searchVal && !emp.searchIndex.includes(searchVal)) return false;
        return true;
    });
}

// Μορφοποίηση badge Φορέα
function renderEmployerForeasBadge(foreas) {
    if (!foreas) return '—';
    const norm = normalizeText(foreas);
    let cls = 'badge badge-neutral';
    if (norm.includes('δημοσ') || norm.includes('νπδδ') || norm.includes('οτα')) {
        cls = 'badge badge-foreas-public';
    } else if (norm.includes('ιδιωτ') || norm.includes('νπιδ')) {
        cls = 'badge badge-foreas-private';
    }
    return `<span class="${cls}">${escapeHTML(foreas)}</span>`;
}

// Μορφοποίηση badge Θέσης (0 -> Ελεύθερη, 1 -> Δεσμευμένη)
function renderEmployerThesiBadge(emp) {
    if (!emp || !emp.thesiLabel) return '—';
    if (emp.thesiType === 'free') {
        return `<span class="badge badge-thesi-free" title="Ελεύθερη Θέση (ΔΘ = 0)">Ελεύθερη</span>`;
    }
    if (emp.thesiType === 'reserved') {
        return `<span class="badge badge-thesi-reserved" title="Δεσμευμένη Θέση (ΔΘ = 1)">Δεσμευμένη</span>`;
    }
    return `<span class="badge badge-dth">${escapeHTML(emp.thesiLabel)}</span>`;
}

// Δημιουργία HTML μίας γραμμής τοποθέτησης
function renderEmployerRowHtml(emp, idx, { grouped, groupByForeas = false, extraClasses = [] }) {
    const foreasHtml = renderEmployerForeasBadge(emp.foreas);
    const thesiHtml = renderEmployerThesiBadge(emp);
    const eponimiaHtml = emp.eponimia
        ? `<button type="button" class="student-link" data-employer-idx="${emp.dirIdx}" title="Κλικ για προβολή όλων των στοιχείων της εγγραφής">${escapeHTML(emp.eponimia)}</button>`
        : '—';
    const eneegylTag = emp.isEneegyl
        ? `<span class="badge badge-eneegyl" title="Μαθητευόμενος ΕΝΕΕΓΥΛ">ΕΝΕΕΓΥΛ</span>`
        : '';
    const stoppedTag = emp.isStopped
        ? `<span class="badge badge-stop" title="Διακοπή${emp.stopDate ? ': ' + escapeHTML(emp.stopDate) : ''}">⛔ Διακοπή</span>`
        : '';
    const studentNameHtml = emp.studentName
        ? (emp.matchedStudentDirIdx >= 0
            ? `<button type="button" class="student-link" data-employer-student-idx="${emp.matchedStudentDirIdx}" title="Κλικ για προβολή καρτέλας μαθητευόμενου">${escapeHTML(emp.studentName)}</button>`
            : `<span>${escapeHTML(emp.studentName)}</span>`)
        : '—';
    const studentHtml = emp.studentName
        ? `<div class="employer-student-cell">${studentNameHtml}${eneegylTag}${stoppedTag}</div>`
        : '—';
    const tmimaHtml = emp.tmimaId
        ? `<span class="click-pill aa-pill" data-employer-tmima="${escapeHTML(emp.tmimaId)}" title="Κλικ για προβολή των μαθητευομένων & αναθέσεων του τμήματος">${escapeHTML(emp.tmimaId)}</span>`
        : '—';

    if (!grouped) {
        if (groupByForeas) {
            return `
                <tr${extraClasses.length ? ` class="${extraClasses.join(' ')}"` : ''}>
                    <td class="col-center">${idx + 1}</td>
                    <td class="col-center"><span class="badge" style="background:#e0f2fe; color:#0369a1;" title="${escapeHTML(emp.pde)}">${escapeHTML(emp.pdeShort)}</span></td>
                    <td>${escapeHTML(emp.dde) || '—'}</td>
                    <td><strong>${escapeHTML(emp.epal) || '—'}</strong></td>
                    <td>${foreasHtml}</td>
                    <td>${escapeHTML(emp.eid) || '—'}</td>
                    <td class="col-center">${thesiHtml}</td>
                    <td>${studentHtml}</td>
                    <td class="col-center">${tmimaHtml}</td>
                </tr>
            `;
        }
        return `
            <tr${extraClasses.length ? ` class="${extraClasses.join(' ')}"` : ''}>
                <td class="col-center">${idx + 1}</td>
                <td class="col-center"><span class="badge" style="background:#e0f2fe; color:#0369a1;" title="${escapeHTML(emp.pde)}">${escapeHTML(emp.pdeShort)}</span></td>
                <td>${escapeHTML(emp.dde) || '—'}</td>
                <td><strong>${escapeHTML(emp.epal) || '—'}</strong></td>
                <td>${eponimiaHtml}</td>
                <td>${foreasHtml}</td>
                <td>${escapeHTML(emp.eid) || '—'}</td>
                <td class="col-center">${thesiHtml}</td>
                <td>${studentHtml}</td>
                <td class="col-center">${tmimaHtml}</td>
            </tr>
        `;
    }

    if (groupByForeas) {
        return `
            <tr${extraClasses.length ? ` class="${extraClasses.join(' ')}"` : ''}>
                <td class="col-center">${idx + 1}</td>
                <td>${foreasHtml}</td>
                <td>${escapeHTML(emp.eid) || '—'}</td>
                <td class="col-center">${thesiHtml}</td>
                <td>${studentHtml}</td>
                <td class="col-center">${tmimaHtml}</td>
            </tr>
        `;
    }

    return `
        <tr${extraClasses.length ? ` class="${extraClasses.join(' ')}"` : ''}>
            <td class="col-center">${idx + 1}</td>
            <td>${eponimiaHtml}</td>
            <td>${foreasHtml}</td>
            <td>${escapeHTML(emp.eid) || '—'}</td>
            <td class="col-center">${thesiHtml}</td>
            <td>${studentHtml}</td>
            <td class="col-center">${tmimaHtml}</td>
        </tr>
    `;
}

// Άνοιγμα αναλυτικής καρτέλας τοποθέτησης
function openEmployerRecordModal(emp) {
    if (!emp) return;
    const title = `🏢 Καρτέλα Τοποθέτησης — ${emp.eponimia || emp.epal || 'Τοποθέτηση'}`;
    const bodyHtml = `
        <div class="student-card-header">
            <div>
                <strong style="font-size:1.05rem; color:var(--primary-dark);">🏢 ${escapeHTML(emp.eponimia || '—')}</strong>
                ${emp.studentName ? `<div style="font-size:0.86rem; color:var(--text); margin-top:2px;">🎓 ${escapeHTML(emp.studentName)}</div>` : ''}
                ${emp.epal ? `<div style="font-size:0.84rem; color:var(--muted); margin-top:2px;">🏫 ${escapeHTML(emp.epal)}${emp.eid ? ' — ' + escapeHTML(emp.eid) : ''}</div>` : ''}
            </div>
            <div class="status-badges-wrap">
                ${emp.foreas ? renderEmployerForeasBadge(emp.foreas) : ''}
                ${emp.thesiLabel ? renderEmployerThesiBadge(emp) : ''}
                ${emp.isEneegyl ? '<span class="badge badge-eneegyl" title="Μαθητευόμενος ΕΝΕΕΓΥΛ">ΕΝΕΕΓΥΛ</span>' : ''}
            </div>
        </div>
        <div class="details-grid">
            ${buildRecordDetailsGridHtml(emp.raw || {})}
        </div>
    `;
    openModal(title, bodyHtml);
}

// Κύρια απόδοση του πίνακα Εργοδοτών (ομαδοποιημένη ΠΔΕ -> ΔΔΕ -> ΕΠΑΛ ή επίπεδη προβολή)
function renderEmployersDirectory() {
    _syncLayoutState();
    const wrap = document.getElementById('employersTabTable');
    const titleEl = document.getElementById('employersListTitle');
    if (!wrap) return;

    const grouped = state.employersGrouped;
    const groupByForeas = state.employersGroupByForeas;
    const hasAnyGrouping = grouped || groupByForeas;
    document.getElementById('employersGroupedBtn')?.classList.toggle('active', grouped);
    document.getElementById('employersGroupByForeasBtn')?.classList.toggle('active', groupByForeas);
    document.getElementById('employersUngroupedBtn')?.classList.toggle('active', !grouped);
    const expandBtn = document.getElementById('expandAllEmployersBtn');
    const collapseBtn = document.getElementById('collapseAllEmployersBtn');
    if (expandBtn) expandBtn.style.display = hasAnyGrouping ? '' : 'none';
    if (collapseBtn) collapseBtn.style.display = hasAnyGrouping ? '' : 'none';

    const filtered = getFilteredEmployers();
    if (titleEl) titleEl.textContent = `🏢 Κατάσταση Τοποθετήσεων (${filtered.length})`;

    if (filtered.length === 0) {
        wrap.innerHTML = '<div class="empty-msg">Δεν βρέθηκαν τοποθετήσεις με αυτά τα κριτήρια (ή δεν έχει φορτωθεί το 5ο αρχείο Τοποθετήσεις).</div>';
        return;
    }

    const formatEmployerGroupBadge = (items) => {
        const uniqueEmployers = new Set(items.map(x => normalizeText(x.eponimia)).filter(Boolean)).size;
        const freeCount = items.filter(x => x.thesiType === 'free').length;
        const reservedCount = items.filter(x => x.thesiType === 'reserved').length;
        const parts = [`Τοποθετήσεις: ${items.length}`];
        if (uniqueEmployers > 0 && uniqueEmployers !== items.length) {
            parts.push(`Φορείς: ${uniqueEmployers}`);
        }
        if (freeCount > 0 || reservedCount > 0) {
            parts.push(`Ελεύθερες: ${freeCount}`);
            parts.push(`Δεσμευμένες: ${reservedCount}`);
        }
        return `<span class="group-badge">${parts.join(' | ')}</span>`;
    };

    if (!grouped) {
        if (groupByForeas) {
            const foreasMap = new Map();
            filtered.forEach(emp => {
                const fName = emp.eponimia || 'ΧΩΡΙΣ ΕΠΩΝΥΜΙΑ ΦΟΡΕΑ';
                if (!foreasMap.has(fName)) foreasMap.set(fName, []);
                foreasMap.get(fName).push(emp);
            });
            const sortedForeis = Array.from(foreasMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΕΠΩΝΥΜΙΑ ΦΟΡΕΑ'));
            let foreasIdx = 0;
            let bodyRows = '';

            sortedForeis.forEach(foreasName => {
                const foreasItems = foreasMap.get(foreasName);
                foreasIdx++;
                const foreasKey = `foreas-${foreasIdx}`;
                const firstEmp = foreasItems[0];

                bodyRows += `
                    <tr class="group-foreas group-foreas-root" data-foreas="${foreasKey}" data-collapsed="false">
                        <td colspan="9">
                            <div class="foreas-group-header">
                                <span class="foreas-group-left">
                                    <span class="toggle-arrow">▼</span> 🏢 ${escapeHTML(foreasName)}
                                    ${firstEmp?.foreas ? renderEmployerForeasBadge(firstEmp.foreas) : ''}
                                    <button type="button" class="foreas-info-btn" data-employer-idx="${firstEmp.dirIdx}" title="Προβολή στοιχείων φορέα">ℹ️ Στοιχεία</button>
                                </span>
                                ${formatEmployerGroupBadge(foreasItems)}
                            </div>
                        </td>
                    </tr>
                `;

                foreasItems.forEach((emp, idx) => {
                    bodyRows += renderEmployerRowHtml(emp, idx, {
                        grouped: false,
                        groupByForeas: true,
                        extraClasses: ['tmima-row', `child-of-${foreasKey}`]
                    });
                });
            });

            wrap.innerHTML = `
                <table class="employers-dir-table">
                    <colgroup>
                        <col style="width:4%">
                        <col style="width:5%">
                        <col style="width:10.5%">
                        <col style="width:14%">
                        <col style="width:11.5%">
                        <col style="width:20%">
                        <col style="width:9.5%">
                        <col style="width:18.5%">
                        <col style="width:7%">
                    </colgroup>
                    <thead>
                        <tr>
                            <th class="col-center">Α/Α</th>
                            <th class="col-center">ΠΔΕ</th>
                            <th>ΔΔΕ</th>
                            <th>ΕΠΑΛ</th>
                            <th>Φορέας</th>
                            <th>Ειδικότητα</th>
                            <th class="col-center">Θέση</th>
                            <th>Μαθητευόμενος</th>
                            <th class="col-center">Τμήμα</th>
                        </tr>
                    </thead>
                    <tbody>${bodyRows}</tbody>
                </table>
            `;
            return;
        }

        wrap.innerHTML = `
            <table class="employers-dir-table">
                <colgroup>
                    <col style="width:3.5%">
                    <col style="width:4.5%">
                    <col style="width:8.5%">
                    <col style="width:11.5%">
                    <col style="width:18%">
                    <col style="width:10%">
                    <col style="width:14.5%">
                    <col style="width:8.5%">
                    <col style="width:14.5%">
                    <col style="width:6.5%">
                </colgroup>
                <thead>
                    <tr>
                        <th class="col-center">Α/Α</th>
                        <th class="col-center">ΠΔΕ</th>
                        <th>ΔΔΕ</th>
                        <th>ΕΠΑΛ</th>
                        <th>Επωνυμία Φορέα</th>
                        <th>Φορέας</th>
                        <th>Ειδικότητα</th>
                        <th class="col-center">Θέση</th>
                        <th>Μαθητευόμενος</th>
                        <th class="col-center">Τμήμα</th>
                    </tr>
                </thead>
                <tbody>
                    ${filtered.map((emp, idx) => renderEmployerRowHtml(emp, idx, { grouped: false })).join('')}
                </tbody>
            </table>
        `;
        return;
    }

    const pdeGroups = new Map();
    filtered.forEach(emp => {
        const pdeName = emp.pde || 'ΧΩΡΙΣ ΠΔΕ';
        const ddeName = emp.dde || 'ΧΩΡΙΣ ΔΔΕ';
        const epalName = emp.epal || 'ΧΩΡΙΣ ΕΠΑΛ';
        if (!pdeGroups.has(pdeName)) pdeGroups.set(pdeName, new Map());
        const ddeMap = pdeGroups.get(pdeName);
        if (!ddeMap.has(ddeName)) ddeMap.set(ddeName, new Map());
        const epalMap = ddeMap.get(ddeName);
        if (!epalMap.has(epalName)) epalMap.set(epalName, []);
        epalMap.get(epalName).push(emp);
    });

    const sortedPdes = Array.from(pdeGroups.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΠΔΕ'));

    const colSpan = groupByForeas ? 6 : 7;
    const colgroupHtml = groupByForeas
        ? `
            <colgroup>
                <col style="width:5%">
                <col style="width:14%">
                <col style="width:31%">
                <col style="width:11%">
                <col style="width:30%">
                <col style="width:9%">
            </colgroup>
        `
        : `
            <colgroup>
                <col style="width:4%">
                <col style="width:25%">
                <col style="width:12%">
                <col style="width:21%">
                <col style="width:9.5%">
                <col style="width:20.5%">
                <col style="width:8%">
            </colgroup>
        `;
    const theadHtml = groupByForeas
        ? `
            <tr>
                <th class="col-center">Α/Α</th>
                <th>Φορέας</th>
                <th>Ειδικότητα</th>
                <th class="col-center">Θέση</th>
                <th>Μαθητευόμενος</th>
                <th class="col-center">Τμήμα</th>
            </tr>
        `
        : `
            <tr>
                <th class="col-center">Α/Α</th>
                <th>Επωνυμία Φορέα</th>
                <th>Φορέας</th>
                <th>Ειδικότητα</th>
                <th class="col-center">Θέση</th>
                <th>Μαθητευόμενος</th>
                <th class="col-center">Τμήμα</th>
            </tr>
        `;

    let html = `
        <table class="employers-dir-table">
            ${colgroupHtml}
            <thead>
                ${theadHtml}
            </thead>
            <tbody>
    `;

    let pdeIdx = 0, ddeIdx = 0, epalIdx = 0, foreasIdx = 0;
    clearGroupChartsByPrefix('employers:');

    const calcEmployerStats = (items) => {
        let freeCount = 0, reservedCount = 0, publicCount = 0, privateCount = 0, otherForeasCount = 0;
        const uniqueForeisType = new Map();
        items.forEach(emp => {
            if (emp.thesiType === 'free') freeCount++;
            else if (emp.thesiType === 'reserved') reservedCount++;
            const normF = normalizeText(emp.foreas || '');
            let fCat = 'other';
            if (normF.includes('δημοσ') || normF.includes('νπδδ') || normF.includes('οτα')) {
                publicCount++;
                fCat = 'public';
            } else if (normF.includes('ιδιωτ') || normF.includes('νπιδ')) {
                privateCount++;
                fCat = 'private';
            } else {
                otherForeasCount++;
            }
            const fKey = normalizeText(emp.eponimia || '');
            if (fKey && !uniqueForeisType.has(fKey)) {
                uniqueForeisType.set(fKey, fCat);
            }
        });
        let uniquePublicForeisCount = 0, uniquePrivateForeisCount = 0, uniqueOtherForeisCount = 0;
        uniqueForeisType.forEach(cat => {
            if (cat === 'public') uniquePublicForeisCount++;
            else if (cat === 'private') uniquePrivateForeisCount++;
            else uniqueOtherForeisCount++;
        });
        return {
            total: items.length,
            freeCount,
            reservedCount,
            publicCount,
            privateCount,
            otherForeasCount,
            uniqueForeisCount: uniqueForeisType.size,
            uniquePublicForeisCount,
            uniquePrivateForeisCount,
            uniqueOtherForeisCount
        };
    };

    sortedPdes.forEach(pdeName => {
        const ddeMap = pdeGroups.get(pdeName);
        pdeIdx++;
        const pdeKey = `pde-${pdeIdx}`;

        const pdeItems = [];
        const pdeSubgroups = [];
        ddeMap.forEach((epalMap, dName) => {
            const dItems = [];
            epalMap.forEach(items => {
                pdeItems.push(...items);
                dItems.push(...items);
            });
            pdeSubgroups.push({ name: dName, ...calcEmployerStats(dItems) });
        });

        const pdeStats = calcEmployerStats(pdeItems);
        const pdeChartId = `employers:${pdeKey}`;
        registerGroupChart(pdeChartId, {
            mode: 'employers',
            entityTitle: 'Τοποθετήσεις',
            groupTitle: pdeName,
            subgroupLabel: 'ΔΔΕ',
            ...pdeStats,
            subgroups: pdeSubgroups
        });

        html += `
            <tr class="group-pde" data-pde="${pdeKey}" data-collapsed="false">
                <td colspan="${colSpan}">
                    <span class="toggle-arrow">▼</span> 🗺️ ${escapeHTML(pdeName)}
                    <span class="group-badge-wrap">
                        ${buildGroupChartBtnHtml(pdeChartId, 'ΔΔΕ', 'τοποθετήσεων')}
                        ${formatEmployerGroupBadge(pdeItems)}
                    </span>
                </td>
            </tr>
        `;

        const sortedDdes = Array.from(ddeMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΔΔΕ'));
        sortedDdes.forEach(ddeName => {
            const epalMap = ddeMap.get(ddeName);
            ddeIdx++;
            const ddeKey = `dde-${ddeIdx}`;

            const ddeItems = [];
            const ddeSubgroups = [];
            epalMap.forEach((items, eName) => {
                ddeItems.push(...items);
                ddeSubgroups.push({ name: eName, ...calcEmployerStats(items) });
            });

            const ddeStats = calcEmployerStats(ddeItems);
            const ddeChartId = `employers:${ddeKey}`;
            registerGroupChart(ddeChartId, {
                mode: 'employers',
                entityTitle: 'Τοποθετήσεις',
                groupTitle: ddeName,
                subgroupLabel: 'ΕΠΑΛ',
                ...ddeStats,
                subgroups: ddeSubgroups
            });

            html += `
                <tr class="group-dde child-of-${pdeKey}" data-dde="${ddeKey}" data-collapsed="false">
                    <td colspan="${colSpan}">
                        <span class="toggle-arrow">▼</span> 🏛️ ${escapeHTML(ddeName)}
                        <span class="group-badge-wrap">
                            ${buildGroupChartBtnHtml(ddeChartId, 'ΕΠΑΛ', 'τοποθετήσεων')}
                            ${formatEmployerGroupBadge(ddeItems)}
                        </span>
                    </td>
                </tr>
            `;

            const sortedEpals = Array.from(epalMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΕΠΑΛ'));
            sortedEpals.forEach(epalName => {
                const items = epalMap.get(epalName);
                epalIdx++;
                const epalKey = `epal-${epalIdx}`;

                const eidMap = new Map();
                items.forEach(emp => {
                    const eName = emp.eid || 'ΧΩΡΙΣ ΕΙΔΙΚΟΤΗΤΑ';
                    if (!eidMap.has(eName)) eidMap.set(eName, []);
                    eidMap.get(eName).push(emp);
                });
                const epalSubgroups = Array.from(eidMap.entries()).map(([eName, eItems]) => ({
                    name: eName,
                    ...calcEmployerStats(eItems)
                }));
                const epalStats = calcEmployerStats(items);
                const epalChartId = `employers:${epalKey}`;
                registerGroupChart(epalChartId, {
                    mode: 'employers',
                    entityTitle: 'Τοποθετήσεις',
                    groupTitle: epalName,
                    subgroupLabel: 'Ειδικότητα',
                    ...epalStats,
                    subgroups: epalSubgroups
                });

                html += `
                    <tr class="group-epal child-of-${pdeKey} child-of-${ddeKey}" data-epal="${epalKey}" data-collapsed="false">
                        <td colspan="${colSpan}">
                            <div class="epal-group-header">
                                ${buildEpalMainHtml(ddeName, epalName)}
                                <span class="group-badge-wrap">
                                    ${buildGroupChartBtnHtml(epalChartId, 'Ειδικότητα', 'τοποθετήσεων')}
                                    ${formatEmployerGroupBadge(items)}
                                </span>
                            </div>
                        </td>
                    </tr>
                `;

                if (groupByForeas) {
                    const foreasMap = new Map();
                    items.forEach(emp => {
                        const fName = emp.eponimia || 'ΧΩΡΙΣ ΕΠΩΝΥΜΙΑ ΦΟΡΕΑ';
                        if (!foreasMap.has(fName)) foreasMap.set(fName, []);
                        foreasMap.get(fName).push(emp);
                    });

                    const sortedForeis = Array.from(foreasMap.keys()).sort((a, b) => compareGroupLabel(a, b, 'ΧΩΡΙΣ ΕΠΩΝΥΜΙΑ ΦΟΡΕΑ'));
                    sortedForeis.forEach(foreasName => {
                        const foreasItems = foreasMap.get(foreasName);
                        foreasIdx++;
                        const foreasKey = `foreas-${foreasIdx}`;
                        const firstEmp = foreasItems[0];

                        html += `
                            <tr class="group-foreas child-of-${pdeKey} child-of-${ddeKey} child-of-${epalKey}" data-foreas="${foreasKey}" data-collapsed="false">
                                <td colspan="${colSpan}">
                                    <div class="foreas-group-header">
                                        <span class="foreas-group-left">
                                            <span class="toggle-arrow">▼</span> 🏢 ${escapeHTML(foreasName)}
                                            ${firstEmp?.foreas ? renderEmployerForeasBadge(firstEmp.foreas) : ''}
                                            <button type="button" class="foreas-info-btn" data-employer-idx="${firstEmp.dirIdx}" title="Προβολή στοιχείων φορέα">ℹ️ Στοιχεία</button>
                                        </span>
                                        ${formatEmployerGroupBadge(foreasItems)}
                                    </div>
                                </td>
                            </tr>
                        `;

                        foreasItems.forEach((emp, idx) => {
                            html += renderEmployerRowHtml(emp, idx, {
                                grouped: true,
                                groupByForeas: true,
                                extraClasses: ['tmima-row', `child-of-${pdeKey}`, `child-of-${ddeKey}`, `child-of-${epalKey}`, `child-of-${foreasKey}`]
                            });
                        });
                    });
                } else {
                    items.forEach((emp, idx) => {
                        html += renderEmployerRowHtml(emp, idx, {
                            grouped: true,
                            extraClasses: ['tmima-row', `child-of-${pdeKey}`, `child-of-${ddeKey}`, `child-of-${epalKey}`]
                        });
                    });
                }
            });
        });
    });

    html += '</tbody></table>';
    wrap.innerHTML = html;
}

// Event Listeners Καρτέλας Εργοδοτών
document.getElementById('employerForeasFilter')?.addEventListener('change', renderEmployersDirectory);
document.getElementById('employerSearchInput')?.addEventListener('input', debounce(renderEmployersDirectory, 150));

document.getElementById('resetEmployerFiltersBtn')?.addEventListener('click', () => {
    ['employerForeasFilter', 'employerSearchInput'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
    });
    resetMultiFilterGroup('employers');
    updateEmployerDependentDropdowns();
    syncActiveFilterHighlights();
    renderEmployersDirectory();
});

document.getElementById('employersGroupedBtn')?.addEventListener('click', () => {
    if (state.employersGrouped) return;
    state.employersGrouped = true;
    renderEmployersDirectory();
});

document.getElementById('employersGroupByForeasBtn')?.addEventListener('click', () => {
    state.employersGroupByForeas = !state.employersGroupByForeas;
    renderEmployersDirectory();
});

document.getElementById('employersUngroupedBtn')?.addEventListener('click', () => {
    if (!state.employersGrouped) return;
    state.employersGrouped = false;
    renderEmployersDirectory();
});

document.getElementById('expandAllEmployersBtn')?.addEventListener('click', () => toggleAllGroups(false, '#employersTabTable'));
document.getElementById('collapseAllEmployersBtn')?.addEventListener('click', () => toggleAllGroups(true, '#employersTabTable'));

document.getElementById('employersTabTable')?.addEventListener('click', (e) => {
    const tmimaPill = e.target.closest('.click-pill[data-employer-tmima]');
    if (tmimaPill) {
        showStudents(tmimaPill.getAttribute('data-employer-tmima'));
        return;
    }

    const stuBtn = e.target.closest('.student-link[data-employer-student-idx]');
    if (stuBtn) {
        const s = state.allStudentsList[Number(stuBtn.getAttribute('data-employer-student-idx'))];
        if (!s) return;
        if (s.tmimaId && s.sectionIdx >= 0) {
            showStudentDetails(s.tmimaId, s.sectionIdx);
        } else {
            openStudentRecordModal(s.raw, s.tmimaId);
        }
        return;
    }

    const empBtn = e.target.closest('[data-employer-idx]');
    if (empBtn) {
        const emp = state.allEmployersList[Number(empBtn.getAttribute('data-employer-idx'))];
        if (emp) openEmployerRecordModal(emp);
        return;
    }
    handleGroupRowClick(e);
});

document.getElementById('printEmployersBtn')?.addEventListener('click', () => window.print());

// ============================================================
// 11Γ. ΚΑΡΤΕΛΑ ΧΡΗΣΙΜΩΝ ΕΓΓΡΑΦΩΝ (ΠΡΟΒΟΛΗ PDF)
// ============================================================
let selectedUsefulDocId = '';

function renderUsefulDocsList() {
    const listEl = document.getElementById('docsList');
    const titleEl = document.getElementById('docsListTitle');
    if (!listEl) return;

    const q = normalizeText(document.getElementById('docsSearchInput')?.value || '');
    const filteredDocs = USEFUL_DOCS.filter(d => {
        if (!q) return true;
        return normalizeText(`${d.title} ${d.category || ''} ${d.file}`).includes(q);
    });

    if (titleEl) titleEl.textContent = `📚 Χρήσιμα Έγγραφα (${USEFUL_DOCS.length})`;

    if (!filteredDocs.length) {
        listEl.innerHTML = '<div class="empty-msg" style="padding:14px; font-size:0.85rem;">Δεν βρέθηκαν έγγραφα.</div>';
        return;
    }

    listEl.innerHTML = filteredDocs.map(doc => `
        <button type="button" class="doc-link-btn ${doc.id === selectedUsefulDocId ? 'active' : ''}" data-doc-id="${escapeHTML(doc.id)}">
            <span class="doc-link-icon">📄</span>
            <span class="doc-link-meta">
                <span class="doc-link-title">${escapeHTML(doc.title)}</span>
                ${doc.category ? `<span class="doc-link-cat">${escapeHTML(doc.category)}</span>` : ''}
            </span>
        </button>
    `).join('');
}

function openUsefulDoc(docId) {
    const doc = USEFUL_DOCS.find(d => d.id === docId);
    if (!doc) return;
    selectedUsefulDocId = doc.id;
    renderUsefulDocsList();

    const safeUrl = /%[0-9A-Fa-f]{2}/.test(doc.file) ? doc.file : encodeURI(doc.file);
    const toolbar = document.getElementById('docViewerToolbar');
    const titleEl = document.getElementById('docViewerTitle');
    const openBtn = document.getElementById('docOpenNewTabBtn');
    const dlBtn = document.getElementById('docDownloadBtn');
    const placeholder = document.getElementById('docViewerPlaceholder');
    const frame = document.getElementById('docPdfFrame');

    if (titleEl) titleEl.textContent = doc.title;
    if (openBtn) openBtn.href = safeUrl;
    if (dlBtn) {
        dlBtn.href = safeUrl;
        dlBtn.setAttribute('download', `${doc.title}.pdf`);
    }
    if (toolbar) toolbar.style.display = 'flex';

    const isMobileBrowser = /Android|iPhone|iPad|iPod/i.test(navigator.userAgent);
    if (isMobileBrowser) {
        if (frame) {
            frame.style.display = 'none';
            frame.removeAttribute('src');
        }
        if (placeholder) {
            placeholder.style.display = 'flex';
            placeholder.innerHTML = `
                <div class="docs-placeholder-icon">📄</div>
                <p><strong>${escapeHTML(doc.title)}</strong></p>
                <p class="docs-placeholder-sub">Σε κινητές συσκευές πατήστε το παρακάτω κουμπί για προβολή ή λήψη του PDF.</p>
                <div style="display:flex; gap:8px; margin-top:12px; flex-wrap:wrap; justify-content:center;">
                    <a href="${escapeHTML(safeUrl)}" target="_blank" rel="noopener" class="btn btn-primary" style="text-decoration:none;">↗ Άνοιγμα PDF</a>
                    <a href="${escapeHTML(safeUrl)}" download="${escapeHTML(doc.title)}.pdf" class="btn btn-success" style="text-decoration:none;">⬇ Λήψη PDF</a>
                </div>
            `;
        }
        return;
    }

    if (placeholder) placeholder.style.display = 'none';
    if (frame) {
        frame.style.display = 'block';
        frame.src = safeUrl;
    }
}

document.getElementById('docsList')?.addEventListener('click', (e) => {
    const btn = e.target.closest('.doc-link-btn[data-doc-id]');
    if (!btn) return;
    openUsefulDoc(btn.getAttribute('data-doc-id'));
});

document.getElementById('docsSearchInput')?.addEventListener('input', debounce(renderUsefulDocsList, 120));
renderUsefulDocsList();

// ============================================================
// 12. ΕΝΑΛΛΑΓΗ ΚΑΡΤΕΛΩΝ ΠΛΟΗΓΗΣΗΣ (TABS)
// ============================================================
// Επισήμανση (χρωματισμός) κάθε πεδίου φίλτρου που έχει ενεργή τιμή σε όλες τις καρτέλες
function syncActiveFilterHighlights() {
    document.querySelectorAll('.controls select, .controls input[type="text"]:not(.multi-select-search)').forEach(el => {
        el.classList.toggle('filter-active', cleanKey(el.value) !== '');
    });
}

document.addEventListener('change', (e) => {
    if (e.target?.closest?.('.controls')) syncActiveFilterHighlights();
});
document.addEventListener('input', (e) => {
    if (e.target?.closest?.('.controls')) syncActiveFilterHighlights();
});
document.addEventListener('click', (e) => {
    if (e.target?.closest?.('.controls button')) setTimeout(syncActiveFilterHighlights, 0);
});

document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
        const tabId = btn.getAttribute('data-tab');
        document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));

        btn.classList.add('active');
        const targetPane = document.getElementById(tabId);
        if (targetPane) targetPane.classList.add('active');

        if (tabId === 'tab-docs' && !selectedUsefulDocId && USEFUL_DOCS.length > 0) {
            openUsefulDoc('kanonismos-leitourgias');
        }
        if (tabId === 'tab-settings') {
            refreshSavedDataBanner();
        }
        if (state.dirtyTabs.has(tabId)) {
            requestAnimationFrame(() => renderTabIfDirty(tabId));
        }
    });
});
