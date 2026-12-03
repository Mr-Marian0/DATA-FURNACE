/* ==========================================================================
   DataFurnace — Ore Library
   A prepared library of known data shapes ("ore types"), column roles and
   vocabulary. The analyzer compares a scanned table against this library to
   decide what kind of data it is and how each column should be cast.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});

  /* ---------- Column roles -------------------------------------------------
     Each rule is tested against the normalised (lower-case) header text.
     Order matters: the first matching rule wins, values can override later. */
  const ROLE_RULES = [
    { role: 'contact',  re: /(phone|mobile|cellphone|cell no|contact|tel\b|telephone|e-?mail)/ },
    { role: 'gender',   re: /\b(gender|sex)\b/ },
    { role: 'age',      re: /\bage\b|\bedad\b/ },
    { role: 'percent',  re: /(%|percent|\brate\b|\bratios?\b|\bshare\b|\bpct\b|utili[sz]ation)/ },
    { role: 'year',     re: /\b(year|yr|fy|fiscal year|school year|sy)\b/ },
    { role: 'date',     re: /(date|\bday\b|\bposted\b|\bposting\b|timestamp|\bdob\b|birth|created|updated|released|deadline|\bdue\b|as of|period covered|\btime\b)/ },
    { role: 'id',       re: /(^|\s)(id|i\.d\.?|no\.?|#|code|ref|reference|serial|control no\.?|control number|s\/n|sn|tin|account no\.?|or no\.?)(\s|$)|\bid$|^no$|\bzip\b|zip ?code|postal|post ?code/ },
    { role: 'currency', re: /(amount|\bamt\b|budget|cost|price|salary|wage|\bpay\b|income|revenue|sales|expense|expenditure|\bfunds?\b|allocation|allotment|disbursement|obligation|balance|\bfee|payment|grant|subsidy|\bphp\b|peso|usd|\$|₱|€|£|profit|\bloss\b|\btax\b|\bnet\b|gross|appropriation|spent|cash|assistance amount|stipend|allowance|unit cost|unit price)/ },
    { role: 'quantity', re: /(qty|quantity|count|\bunits?\b|\bpcs\b|pieces|number of|no\. of|# of|stock|volume|households?|population|members|\bhours?\b|\bdays\b|score|points|weight|height|\bkg\b|\bitems? count|enrol+ment|attendance|visits|sold|orders|\bnos\b)/ },
    { role: 'name',     re: /(\bname\b|beneficiary|employee|student|customer|client|recipient|member|patient|applicant|participant|staff|personnel|person|surname|first ?name|last ?name|middle ?name|full ?name|pupil|learner|household head|respondent|vendor|supplier|payee|teacher|author)/ },
    { role: 'location', re: /(region|province|city|municipality|\btown\b|barangay|\bbrgy|district|sitio|purok|\bzone\b|\barea\b|location|address|country|\bstate\b|county|branch|\bsite\b|\bzip\b|street|island|\bward\b|venue|place|origin|destination)/ },
    { role: 'status',   re: /(status|remarks|\bstage\b|result|outcome|condition|approval|priority|validated|eligib|compliance)/ },
    { role: 'category', re: /(type|category|class|group|program|project|department|\bdept\b|division|section|\bunit\b|sector|\bitem\b|product|description|particulars|course|grade level|position|designation|\brole\b|classification|source|channel|\bmode\b|method|kind|activity|subject|purpose|fund source|brand|model|segment|tier|level|civil status|occupation|education|religion|tribe|ethnicity|disability|team|office|agency|supplier type)/ }
  ];

  /* Words that turn a "name" header into a category (e.g. "Beneficiary Type"). */
  const CATEGORY_MODIFIERS = /(type|category|class|group|status|count|number of|no\. of|total|level|sector)/;

  /* ---------- Value vocabularies ----------------------------------------- */
  const GENDER_MAP = {
    male: 'Male', m: 'Male', man: 'Male', boy: 'Male', lalaki: 'Male', mal: 'Male', males: 'Male',
    female: 'Female', f: 'Female', woman: 'Female', girl: 'Female', babae: 'Female', fem: 'Female', females: 'Female',
    other: 'Other', others: 'Other', 'non-binary': 'Non-binary', nonbinary: 'Non-binary', lgbt: 'LGBTQIA+', 'lgbtqia+': 'LGBTQIA+',
    'prefer not to say': 'Prefer not to say'
  };

  const BOOLEAN_MAP = {
    yes: 'Yes', y: 'Yes', true: 'Yes', oo: 'Yes', check: 'Yes', '✓': 'Yes', '✔': 'Yes', x: 'Yes',
    no: 'No', n: 'No', false: 'No', hindi: 'No', none: 'No'
  };

  /* Canonical words that frequently appear as cell values. Used by the
     purifier to correct misspelled category values toward a known form. */
  const VALUE_VOCAB = [
    'Male', 'Female', 'Yes', 'No', 'Approved', 'Pending', 'Rejected', 'Denied', 'Completed', 'Complete', 'Incomplete',
    'Ongoing', 'On-going', 'Cancelled', 'Active', 'Inactive', 'Paid', 'Unpaid', 'Released', 'Unreleased', 'Received',
    'For Validation', 'Validated', 'Served', 'Unserved', 'Eligible', 'Ineligible', 'Delivered', 'In Transit', 'Returned',
    'Single', 'Married', 'Widowed', 'Separated', 'Divorced', 'Annulled', 'Live-in',
    'High', 'Medium', 'Low', 'Critical', 'Urgent', 'Normal',
    'Strongly Agree', 'Agree', 'Neutral', 'Disagree', 'Strongly Disagree', 'Very Satisfied', 'Satisfied', 'Dissatisfied',
    'Very Dissatisfied', 'Excellent', 'Very Good', 'Good', 'Fair', 'Poor', 'Outstanding', 'Satisfactory', 'Very Satisfactory',
    'Elementary', 'High School', 'Senior High School', 'Junior High School', 'College', 'Vocational', 'Post Graduate',
    'Undergraduate', 'Graduate', 'Kindergarten',
    'January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December',
    'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday',
    'Present', 'Absent', 'Late', 'Excused', 'Passed', 'Failed', 'Dropped', 'Transferred',
    'Employed', 'Unemployed', 'Self-employed', 'Student', 'Retired', 'Farmer', 'Fisherfolk', 'Vendor', 'Laborer', 'Driver',
    'Senior Citizen', 'Person with Disability', 'Solo Parent', 'Indigenous People', 'Pregnant', 'Lactating',
    'Cash', 'Check', 'Credit Card', 'Debit Card', 'Bank Transfer', 'Online',
    'Office Supplies', 'Equipment', 'Personnel Services', 'Maintenance', 'Capital Outlay', 'Travel', 'Training',
    'Utilities', 'Communication', 'Food', 'Transportation', 'Medical', 'Education', 'Financial Assistance', 'Livelihood',
    'North', 'South', 'East', 'West', 'Central', 'Urban', 'Rural', 'Poblacion'
  ];

  const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
  const MONTHS_SHORT = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const WEEKDAYS = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'];
  const ORDINAL_SETS = [
    ['very low', 'low', 'medium', 'high', 'very high'],
    ['low', 'moderate', 'high', 'critical'],
    ['poor', 'fair', 'good', 'very good', 'excellent'],
    ['strongly disagree', 'disagree', 'neutral', 'agree', 'strongly agree'],
    ['q1', 'q2', 'q3', 'q4'],
    ['1st quarter', '2nd quarter', '3rd quarter', '4th quarter'],
    ['elementary', 'junior high school', 'high school', 'senior high school', 'vocational', 'college', 'post graduate'],
    ['grade 1', 'grade 2', 'grade 3', 'grade 4', 'grade 5', 'grade 6', 'grade 7', 'grade 8', 'grade 9', 'grade 10', 'grade 11', 'grade 12']
  ];

  /* ---------- Header vocabulary (for typo correction in headers) --------- */
  const HEADER_VOCAB = [
    'amount', 'beneficiary', 'beneficiaries', 'barangay', 'municipality', 'province', 'region', 'received', 'receive',
    'address', 'gender', 'category', 'quantity', 'description', 'department', 'employee', 'employees', 'total', 'budget',
    'allocation', 'allotment', 'expenses', 'expense', 'expenditure', 'date', 'released', 'release', 'status', 'remarks',
    'program', 'programme', 'project', 'name', 'first', 'last', 'middle', 'surname', 'age', 'birthday', 'birthdate',
    'contact', 'number', 'price', 'unit', 'units', 'cost', 'salary', 'revenue', 'sales', 'product', 'products', 'customer',
    'item', 'items', 'stock', 'balance', 'payment', 'school', 'student', 'students', 'grade', 'section', 'subject',
    'score', 'attendance', 'present', 'absent', 'household', 'members', 'income', 'occupation', 'civil', 'education',
    'disability', 'senior', 'citizen', 'purpose', 'signature', 'assistance', 'financial', 'medical', 'educational',
    'burial', 'livelihood', 'quarter', 'month', 'year', 'week', 'type', 'source', 'fund', 'funds', 'obligation',
    'obligated', 'disbursement', 'disbursed', 'appropriation', 'actual', 'variance', 'target', 'accomplishment',
    'percentage', 'percent', 'rate', 'district', 'city', 'country', 'state', 'location', 'office', 'division', 'unit',
    'position', 'designation', 'supplier', 'vendor', 'invoice', 'order', 'orders', 'delivery', 'delivered', 'shipped',
    'region', 'branch', 'team', 'manager', 'reference', 'control', 'serial', 'code', 'account', 'transaction', 'value',
    'weight', 'height', 'patient', 'diagnosis', 'hospital', 'doctor', 'vaccine', 'dose', 'temperature', 'respondent',
    'response', 'rating', 'satisfaction', 'comments', 'feedback', 'course', 'level', 'teacher', 'learner', 'enrollment',
    'population', 'female', 'male', 'children', 'infant', 'pregnant', 'occupation', 'monthly', 'annual', 'daily',
    'quantity', 'sold', 'discount', 'tax', 'gross', 'net', 'profit', 'loss', 'opening', 'closing', 'beginning', 'ending',
    'inventory', 'warehouse', 'category', 'classification', 'priority', 'assigned', 'start', 'end', 'deadline', 'progress',
    'activity', 'activities', 'participant', 'participants', 'venue', 'event', 'registration', 'registered', 'approved',
    'requested', 'requisition', 'procurement', 'particulars', 'specification', 'brand', 'model', 'equipment', 'remarks',
    'cash', 'check', 'payee', 'voucher', 'purok', 'sitio', 'street', 'zone', 'religion', 'ethnicity', 'tribe', 'solo',
    'parent', 'person', 'persons', 'with', 'of', 'and', 'the', 'no', 'per', 'by', 'in', 'to', 'for', 'from', 'date',
    'hours', 'days', 'minutes', 'time', 'overtime', 'leave', 'absences', 'deductions', 'allowance', 'bonus', 'net', 'pay',
    'contribution', 'premium', 'claim', 'claims', 'policy', 'coverage', 'insurance', 'loan', 'interest', 'principal'
  ];

  /* ---------- Ore types (dataset classification library) -----------------
     keywords: header fragments → weight. values: telltale cell values. */
  const ORE_TYPES = [
    {
      id: 'beneficiary', name: 'Beneficiary / Social Program Data', icon: 'people',
      blurb: 'Lists of people receiving aid, assistance or services.',
      keywords: { beneficiar: 4, recipient: 3, assistance: 3, barangay: 2, brgy: 2, household: 3, '4ps': 4, pwd: 3, 'senior citizen': 3, 'solo parent': 3, released: 2, received: 2, program: 1.5, payout: 3, subsidy: 3, grant: 2, aics: 4, sap: 2, eligib: 2, municipality: 1, purok: 2, sitio: 2, 'civil status': 1.5, gender: 1, sex: 1, age: 1 }
    },
    {
      id: 'budget', name: 'Budget / Financial Plan', icon: 'coins',
      blurb: 'Allocations, appropriations and spending against a plan.',
      keywords: { budget: 4, allocation: 3, allotment: 3, appropriation: 4, obligation: 3, disbursement: 3, expenditure: 3, expense: 2, 'fund source': 3, fund: 1.5, variance: 2, actual: 1.5, utilization: 2, balance: 1.5, 'capital outlay': 3, mooe: 4, 'personnel services': 3, particulars: 2, 'object of expenditure': 4, amount: 1, 'fiscal': 2 }
    },
    {
      id: 'sales', name: 'Sales / Revenue Records', icon: 'cart',
      blurb: 'Transactions, orders and income from products or services.',
      keywords: { sales: 4, revenue: 3, customer: 2.5, product: 2.5, 'unit price': 3, price: 2, quantity: 1.5, qty: 1.5, sold: 3, invoice: 2.5, order: 2, discount: 2, profit: 3, region: 1, channel: 1.5, sku: 3, 'total sales': 4 }
    },
    {
      id: 'inventory', name: 'Inventory / Stock List', icon: 'box',
      blurb: 'Items on hand, stock levels, supplies and equipment.',
      keywords: { inventory: 4, stock: 3.5, 'on hand': 3, warehouse: 3, sku: 2, reorder: 3, supplier: 2, item: 1.5, 'unit cost': 2, 'qty': 1.5, quantity: 1.5, equipment: 2, supplies: 2.5, 'property no': 3, serial: 1.5, condition: 1.5, location: 1 }
    },
    {
      id: 'employee', name: 'Employee / HR Records', icon: 'badge',
      blurb: 'Staff lists, positions, salaries, payroll and attendance.',
      keywords: { employee: 4, staff: 2.5, personnel: 3, position: 2.5, designation: 2.5, department: 2, salary: 3, payroll: 4, 'date hired': 3, hired: 2, 'employment status': 3, overtime: 2.5, deduction: 2, leave: 2, allowance: 1.5, 'basic pay': 3, 'net pay': 3, sss: 2.5, philhealth: 2.5, 'pag-ibig': 2.5, tin: 1.5 }
    },
    {
      id: 'academic', name: 'Student / Academic Records', icon: 'cap',
      blurb: 'Learners, grades, sections, subjects and enrolment.',
      keywords: { student: 4, learner: 4, pupil: 4, grade: 2, section: 2, subject: 2.5, 'grade level': 3, 'final grade': 4, average: 1.5, quarter: 1, teacher: 2, enrol: 3, lrn: 4, school: 2, course: 2, gpa: 4, units: 1, 'school year': 2.5, adviser: 2.5 }
    },
    {
      id: 'survey', name: 'Survey / Feedback Responses', icon: 'chat',
      blurb: 'Questionnaire answers, ratings and satisfaction scores.',
      keywords: { respondent: 4, response: 2.5, rating: 3, satisfaction: 3.5, survey: 4, feedback: 3, agree: 3, disagree: 3, comment: 2, question: 2, 'how likely': 3, timestamp: 2, 'q1': 1.5, 'q2': 1.5, score: 1 }
    },
    {
      id: 'attendance', name: 'Attendance / Event Log', icon: 'calendar',
      blurb: 'Who showed up, when, and for which session or event.',
      keywords: { attendance: 4, present: 3, absent: 3, 'time in': 4, 'time out': 4, late: 2, participant: 2.5, event: 2, session: 2.5, venue: 2, registration: 2.5, registered: 2, signature: 1.5, activity: 1.5, training: 2 }
    },
    {
      id: 'health', name: 'Health / Medical Records', icon: 'heart',
      blurb: 'Patients, diagnoses, vaccinations and health indicators.',
      keywords: { patient: 4, diagnosis: 4, hospital: 3, clinic: 3, vaccine: 4, vaccination: 4, dose: 3, symptom: 3, 'blood pressure': 4, weight: 1.5, height: 1.5, bmi: 3.5, nutritional: 3, temperature: 2, 'date of visit': 3, medicine: 3, consultation: 3, pregnant: 2, prenatal: 3 }
    },
    {
      id: 'project', name: 'Project / Task Tracker', icon: 'flag',
      blurb: 'Projects, tasks, owners, progress and deadlines.',
      keywords: { project: 2.5, task: 4, milestone: 3.5, 'assigned to': 3.5, owner: 2, assignee: 3.5, progress: 3, 'start date': 2.5, 'end date': 2.5, deadline: 3, priority: 2.5, status: 1.5, 'target date': 3, accomplishment: 3, 'percent complete': 4, contractor: 2.5, 'contract amount': 3 }
    },
    {
      id: 'procurement', name: 'Procurement / Purchasing', icon: 'receipt',
      blurb: 'Purchase requests, suppliers, bids and delivered goods.',
      keywords: { procurement: 4, 'purchase request': 4, 'purchase order': 4, 'pr no': 3, 'po no': 3, supplier: 3, bidder: 3.5, bid: 2.5, abc: 2, 'unit cost': 2, specification: 2.5, delivery: 2, 'mode of procurement': 4, requisition: 3, payee: 2, voucher: 2.5, quotation: 3 }
    },
    {
      id: 'population', name: 'Population / Census Data', icon: 'globe',
      blurb: 'Counts of people, households or groups across places.',
      keywords: { population: 4, census: 4, households: 3, household: 2, 'male': 1, 'female': 1, 'total population': 4, density: 3, 'land area': 3, growth: 2, barangay: 1, municipality: 1.5, province: 1.5, region: 1.5, families: 2.5, voters: 3 }
    },
    {
      id: 'contacts', name: 'Contact / Directory List', icon: 'book',
      blurb: 'Names with addresses, phone numbers and emails.',
      keywords: { email: 3, phone: 3, mobile: 3, contact: 3, address: 2, 'contact person': 3.5, telephone: 3, website: 2.5, company: 1.5, organization: 1.5 }
    },
    {
      id: 'expense', name: 'Expense / Transaction Ledger', icon: 'ledger',
      blurb: 'Day-to-day spending, receipts and account movements.',
      keywords: { expense: 3, transaction: 3.5, debit: 3.5, credit: 3, receipt: 3, 'or no': 3, payee: 2.5, ledger: 4, 'running balance': 4, balance: 1.5, account: 2, reimbursement: 3, cash: 1.5, 'petty cash': 4, particulars: 1.5 }
    }
  ];

  const GENERIC_ORE = {
    id: 'generic', name: 'General Tabular Data', icon: 'table',
    blurb: 'A table we could not match to a known ore type — still fully castable.'
  };

  /* Totals / footer rows we skim off as slag (we recompute totals ourselves). */
  const TOTAL_ROW_RE = /^(grand\s*total|sub-?\s*total|total(s)?|overall(\s*total)?|sum|kabuuan)\b[:\s]*/i;
  const NOTE_ROW_RE = /^(prepared|certified|approved|noted|reviewed|submitted|checked|recommending|attested|verified|conforme)\s*(correct\s*)?(by|:)|^(note|notes|source|sources|legend|disclaimer|footnote|nb|remarks)\s*[:.]|^\*/i;

  DF.Library = {
    ROLE_RULES, CATEGORY_MODIFIERS, GENDER_MAP, BOOLEAN_MAP, VALUE_VOCAB, MONTHS, MONTHS_SHORT, WEEKDAYS,
    ORDINAL_SETS, HEADER_VOCAB, ORE_TYPES, GENERIC_ORE, TOTAL_ROW_RE, NOTE_ROW_RE,

    /** Role suggested by the header text alone (or null). */
    roleFromHeader(header, allowed) {
      const h = String(header || '').toLowerCase().replace(/\s+/g, ' ').trim();
      if (!h) return null;
      // A whole question ("How satisfied were you this year?") says nothing about the column's kind.
      if (/\?\s*$/.test(h) || h.length > 70 || h.split(' ').length > 9) return null;
      const ok = (r) => !allowed || allowed.includes(r);
      if (ok('quantity') && /(number|no\.?|#|count)\s*of\b|^total\s+(population|households?|members|count|qty|quantity|units|pieces)/.test(h)) return 'quantity';
      for (const rule of ROLE_RULES) {
        if (!ok(rule.role)) continue;
        if (rule.re.test(h)) {
          if (rule.role === 'name' && CATEGORY_MODIFIERS.test(h)) return 'category';
          return rule.role;
        }
      }
      return null;
    },

    /** True when a header looks like a known column title. */
    looksLikeHeader(text) {
      return this.roleFromHeader(text) !== null;
    },

    /**
     * Compare a scanned table with every ore type and return the best match.
     * columns: [{ header, role, topValues: [string] }]
     */
    classify(columns) {
      const headerText = ' ' + columns.map((c) => String(c.header || '').toLowerCase()).join(' | ') + ' ';
      const valueText = ' ' + columns.map((c) => (c.topValues || []).join(' ').toLowerCase()).join(' ') + ' ';
      const scored = ORE_TYPES.map((ore) => {
        let score = 0;
        const hits = [];
        for (const [kw, w] of Object.entries(ore.keywords)) {
          if (headerText.includes(kw)) { score += w; hits.push(kw); }
          else if (valueText.includes(' ' + kw)) { score += w * 0.25; }
        }
        return { ore, score, hits };
      }).sort((a, b) => b.score - a.score);

      const best = scored[0];
      const runner = scored[1];
      if (!best || best.score < 3) {
        return { ...GENERIC_ORE, confidence: 0, hits: [], alternatives: scored.slice(0, 3).filter((s) => s.score > 0).map((s) => s.ore.name) };
      }
      // Confidence grows with absolute evidence and the margin over the runner-up.
      const margin = runner ? (best.score - runner.score) / best.score : 1;
      const confidence = Math.max(0.35, Math.min(0.98, 0.35 + Math.min(best.score, 14) / 28 + margin * 0.25));
      return {
        id: best.ore.id, name: best.ore.name, icon: best.ore.icon, blurb: best.ore.blurb,
        confidence, hits: best.hits,
        alternatives: scored.slice(1, 3).filter((s) => s.score >= 3).map((s) => s.ore.name)
      };
    }
  };
})(typeof window !== 'undefined' ? window : globalThis);
