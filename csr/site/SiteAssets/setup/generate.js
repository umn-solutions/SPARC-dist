// Project-specific setup data generator.
// Re-apply this customisation if update-environment overwrites the setup files.

import { searchUsers, SystemError } from '../app/libs/nofbiz/nofbiz.base.js';
import { log } from './log.js';
import {
  MISSIONS_LIST, REGISTRATIONS_LIST, PROFILES_LIST, DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER,
} from '../app/utils/constants.js';
import { uploadFile, listFolderFiles } from '../app/utils/documents.js';
import { SITE_CONTENT_LIST, SITE_CONTENT } from '../app/utils/siteContentDefaults.js';
import { buildMissionTitle, getCreatedItemId } from '../app/utils/missions.js';
import { createRegistration, REG_STATUSES, REGISTRATION_MODES, DIETARY_OPTIONS } from '../app/utils/registrations.js';

// -- Generic helpers (preserved from framework template) ---------------------

const pick = (arr) => arr[Math.floor(Math.random() * arr.length)];
const rand = (min, max) => Math.floor(Math.random() * (max - min + 1)) + min;

function uniquePick(arr, n) {
  const copy = arr.slice();
  const result = [];
  for (let i = 0; i < n && copy.length > 0; i++) {
    const idx = Math.floor(Math.random() * copy.length);
    result.push(copy.splice(idx, 1)[0]);
  }
  return result;
}

function weightedPick(entries) {
  const total = entries.reduce((s, [, w]) => s + w, 0);
  let r = Math.random() * total;
  for (const [value, weight] of entries) {
    r -= weight;
    if (r <= 0) return value;
  }
  return entries[entries.length - 1][0];
}

function randomDateISO(minDays, maxDays) {
  const offset = rand(minDays, maxDays);
  const d = new Date();
  d.setDate(d.getDate() + offset);
  return d.toISOString().slice(0, 10);
}

// genId is kept from the framework template for future use (e.g. UUID fields).
function genId(prefix, index) {
  const seq = String(index).padStart(4, '0');
  const now = new Date();
  const dd = String(now.getDate()).padStart(2, '0');
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const yyyy = now.getFullYear();
  return `${prefix}_${seq}_${dd}${mm}${yyyy}`;
}

// addDays is used to compute EndDate and RegistrationDeadline relative to StartDate.
function addDays(isoDate, days) {
  const [y, m, day] = isoDate.split('-').map(Number);
  const d = new Date(Date.UTC(y, m - 1, day + days));
  return d.toISOString().slice(0, 10);
}

// -- Data pools (project-specific) ------------------------------------------

const FALLBACK_PEOPLE = [
  { email: 'alice.martin@example.org', displayName: 'Alice Martin' },
  { email: 'bob.chen@example.org', displayName: 'Bob Chen' },
  { email: 'carol.watts@example.org', displayName: 'Carol Watts' },
  { email: 'david.lopes@example.org', displayName: 'David Lopes' },
  { email: 'eva.silva@example.org', displayName: 'Eva Silva' },
];

const ORGS = [
  {
    name: 'Porto Solidario',
    description: 'A community network supporting local residents through neighbourhood-based programmes and practical assistance.',
    website: 'https://portosolidario.example.org',
    poc: 'Ana Costa (ana.costa@portosolidario.example.org)',
  },
  {
    name: 'Fundacion Oasis',
    description: 'A foundation focused on creating green spaces and urban gardens in city districts with limited access to nature.',
    website: 'https://fundacionoasis.example.org',
    poc: 'Carlos Mendez (carlos.mendez@fundacionoasis.example.org)',
  },
  {
    name: 'Espaco Verde',
    description: 'An environmental organisation restoring degraded land and promoting sustainable practices in urban and peri-urban areas.',
    website: 'https://espacoverde.example.org',
    poc: 'Sofia Alves (sofia.alves@espacoverde.example.org)',
  },
  {
    name: 'Red de Apoyo',
    description: 'A mutual aid network connecting volunteers with families and individuals who need short-term practical support.',
    website: 'https://reddeapoyo.example.org',
    poc: 'Miguel Torres (miguel.torres@reddeapoyo.example.org)',
  },
  {
    name: 'Centro Comunitario Norte',
    description: 'A neighbourhood centre running activities, workshops and welfare services for people of all ages.',
    website: 'https://ccnorte.example.org',
    poc: 'Laura Pereira (laura.pereira@ccnorte.example.org)',
  },
  {
    name: 'Raizes Vivas',
    description: 'A cultural and social association promoting community cohesion through arts, sports and shared activities.',
    website: 'https://raizesvivas.example.org',
    poc: 'Pedro Cardoso (pedro.cardoso@raizesvivas.example.org)',
  },
  {
    name: 'Plataforma Digital Aberta',
    description: 'A non-profit improving access to digital tools, training and connectivity for underserved populations.',
    website: 'https://platdigital.example.org',
    poc: 'Rita Ferreira (rita.ferreira@platdigital.example.org)',
  },
  {
    name: 'Grupo Natureza',
    description: 'A conservation group working on biodiversity projects, nature trails and habitat restoration programmes.',
    website: 'https://gruponatureza.example.org',
    poc: 'David Costa (david.costa@gruponatureza.example.org)',
  },
  {
    name: 'Casa da Cultura',
    description: 'A cultural centre running educational workshops, language exchange sessions and literacy programmes.',
    website: 'https://casadacultura.example.org',
    poc: 'Isabel Rodrigues (isabel.rodrigues@casadacultura.example.org)',
  },
  {
    name: 'Rede de Seniors',
    description: 'An association promoting active ageing and reducing isolation among elderly people through social programmes.',
    website: 'https://redeseniors.example.org',
    poc: 'Manuel Gomes (manuel.gomes@redeseniors.example.org)',
  },
  {
    name: 'Associacao Fauna e Flora',
    description: 'An animal welfare and wildlife group running adoption, rescue and habitat protection initiatives.',
    website: 'https://faunaflora.example.org',
    poc: 'Elena Castro (elena.castro@faunaflora.example.org)',
  },
  {
    name: 'Horizonte Educacao',
    description: 'An education support organisation offering tutoring, mentoring and career guidance to young people.',
    website: 'https://horizonteeducacao.example.org',
    poc: 'Francisco Silva (francisco.silva@horizonteeducacao.example.org)',
  },
];

// Theme templates: each theme carries a pool of SDG goals to draw from,
// a strategic priority label, and 2-3 mission templates.
const THEME_TEMPLATES = {
  environment: {
    sdgPool: ['Climate Action', 'Life on Land', 'Sustainable Cities and Communities', 'Life Below Water', 'Responsible Consumption and Production'],
    priority: 'Environmental action',
    templates: [
      {
        name: 'Urban tree planting day',
        description: 'Join this planting drive to add trees and green cover to city parks and public spaces, improving air quality and local biodiversity.',
        expectations: 'Expect physical activity including digging and carrying materials. Bring comfortable outdoor clothing and closed-toe shoes. No prior experience needed.',
        skills: ['Teamwork', 'Gardening', 'Reliability'],
        skillDev: ['Environmental awareness', 'Outdoor skills'],
      },
      {
        name: 'Coastal cleanup',
        description: 'Help remove waste from coastlines and beaches to protect marine life and restore natural habitats for wildlife.',
        expectations: 'Bring sturdy gloves and waterproof footwear. Expect three to five hours of outdoor work. Teams split across designated areas.',
        skills: ['Teamwork', 'Physical endurance'],
        skillDev: ['Environmental awareness', 'Community engagement'],
      },
      {
        name: 'Community garden setup',
        description: 'Help design and plant a shared garden area in a neighbourhood with limited green space.',
        expectations: 'Basic gardening knowledge is welcome but not required. Work involves soil preparation, planting and watering. All tools provided.',
        skills: ['Gardening', 'Teamwork', 'Organisation'],
        skillDev: ['Sustainable food growing', 'Community building'],
      },
    ],
  },
  food: {
    sdgPool: ['Zero Hunger', 'No Poverty', 'Good Health and Well-being', 'Responsible Consumption and Production'],
    priority: 'Food security',
    templates: [
      {
        name: 'Food bank sorting session',
        description: 'Sort and pack food donations at a local distribution centre to ensure efficient delivery to families.',
        expectations: 'Expect three to four hours of standing work in a warehouse environment. Comfortable footwear recommended. All materials provided.',
        skills: ['Organisation', 'Teamwork', 'Attention to detail'],
        skillDev: ['Logistics coordination', 'Inventory management'],
      },
      {
        name: 'Communal kitchen assistance',
        description: 'Help prepare and distribute meals at a neighbourhood kitchen serving people with limited food access.',
        expectations: 'Volunteers assist with food preparation, service and cleaning. Willingness to follow food safety guidelines is essential.',
        skills: ['Cooking', 'Teamwork', 'Communication'],
        skillDev: ['Food safety', 'Community service'],
      },
      {
        name: 'Surplus produce redistribution',
        description: 'Collect and package surplus produce from local markets and deliver it to community support centres.',
        expectations: 'Involves loading, transport assistance and packing. Physical fitness required. Specific arrangements shared on confirmation.',
        skills: ['Logistics', 'Physical endurance', 'Teamwork'],
        skillDev: ['Supply chain basics', 'Waste reduction practices'],
      },
    ],
  },
  education: {
    sdgPool: ['Quality Education', 'Reduced Inequalities', 'Gender Equality', 'Decent Work and Economic Growth'],
    priority: 'Education and skills',
    templates: [
      {
        name: 'After-school tutoring',
        description: 'Provide individual or small-group academic support to pupils who need extra help in core subjects.',
        expectations: 'Volunteers work in pairs or alone with groups of two to five children. Sessions last one to two hours per week.',
        skills: ['Teaching', 'Communication', 'Patience'],
        skillDev: ['Mentoring', 'Curriculum delivery'],
      },
      {
        name: 'Digital literacy workshop',
        description: 'Run short introductory sessions to help adults gain basic computer and internet skills for everyday tasks.',
        expectations: 'Bring patience and clear communication skills. No formal teaching experience needed. All materials are provided.',
        skills: ['IT skills', 'Communication', 'Teaching'],
        skillDev: ['Instructional design', 'Digital inclusion'],
      },
      {
        name: 'Career guidance fair',
        description: 'Help young people explore career options through one-to-one conversations, presentations or short workshops.',
        expectations: 'Share your professional background and answer questions from students. Sessions are informal and conversational.',
        skills: ['Communication', 'Mentoring', 'Public speaking'],
        skillDev: ['Professional development', 'Presentation skills'],
      },
    ],
  },
  health: {
    sdgPool: ['Good Health and Well-being', 'Clean Water and Sanitation', 'Zero Hunger'],
    priority: 'Health and care',
    templates: [
      {
        name: 'Health awareness stand',
        description: 'Staff an information stand at a community centre or local event, sharing materials on preventive health topics.',
        expectations: 'Volunteers greet the public and distribute leaflets. No medical expertise required. Friendly and approachable manner expected.',
        skills: ['Communication', 'Teamwork'],
        skillDev: ['Health literacy', 'Public engagement'],
      },
      {
        name: 'First aid awareness session',
        description: 'Help run basic first aid awareness workshops for community groups and neighbourhood associations.',
        expectations: 'Volunteers with first aid certification take the lead. Others assist with logistics, sign-in and materials.',
        skills: ['First aid', 'Communication', 'Organisation'],
        skillDev: ['Emergency preparedness', 'Community health'],
      },
      {
        name: 'Peer support circle',
        description: 'Facilitate informal peer support sessions for adults seeking low-barrier emotional support in a group setting.',
        expectations: 'Training in active listening is provided before the first session. Volunteers commit to confidentiality and regular attendance.',
        skills: ['Active listening', 'Empathy', 'Communication'],
        skillDev: ['Group facilitation', 'Communication skills'],
      },
    ],
  },
  community: {
    sdgPool: ['Sustainable Cities and Communities', 'Reduced Inequalities', 'No Poverty', 'Partnerships for the Goals'],
    priority: 'Social cohesion',
    templates: [
      {
        name: 'Neighbourhood clean-up',
        description: 'Improve the appearance and safety of public spaces by joining a coordinated litter pick and tidy-up.',
        expectations: 'Bring comfortable outdoor clothing. Equipment and bags are provided on the day. Suitable for all fitness levels.',
        skills: ['Teamwork', 'Physical endurance'],
        skillDev: ['Community leadership', 'Environmental responsibility'],
      },
      {
        name: 'Community centre renovation',
        description: 'Help repaint and repair a local community centre that serves neighbourhood groups and families throughout the year.',
        expectations: 'Basic DIY skills are welcome. All materials and safety equipment provided. Work is split into manageable tasks.',
        skills: ['Construction', 'Teamwork', 'Organisation'],
        skillDev: ['Project management', 'Manual skills'],
      },
      {
        name: 'Welcome support for new arrivals',
        description: 'Help recently arrived families navigate local services, housing paperwork and integration into the neighbourhood.',
        expectations: 'Language skills are valuable but not required. Volunteers are matched based on availability and local knowledge.',
        skills: ['Communication', 'Languages', 'Cultural awareness'],
        skillDev: ['Intercultural competence', 'Community advocacy'],
      },
    ],
  },
  digital_skills: {
    sdgPool: ['Quality Education', 'Decent Work and Economic Growth', 'Industry, Innovation and Infrastructure', 'Reduced Inequalities'],
    priority: 'Digital inclusion',
    templates: [
      {
        name: 'Coding for beginners',
        description: 'Lead or assist short coding workshops designed for teenagers or adult learners with no prior programming experience.',
        expectations: 'Volunteers with coding skills are paired with participants. Sessions last two hours and use pre-designed exercises.',
        skills: ['IT skills', 'Teaching', 'Communication'],
        skillDev: ['Instructional design', 'Technical communication'],
      },
      {
        name: 'Online safety awareness session',
        description: 'Help educate community members and small businesses about basic online safety and common threats.',
        expectations: 'Volunteers with an IT background take the lead. All session materials are prepared in advance by the organiser.',
        skills: ['IT skills', 'Communication', 'Research'],
        skillDev: ['Security literacy', 'Public speaking'],
      },
      {
        name: 'Smartphone skills for seniors',
        description: 'Provide patient one-to-one guidance to older adults learning to use smartphones, apps and video calling.',
        expectations: 'Volunteers adapt to the pace of each participant. Expect repeated questions. Small wins matter here.',
        skills: ['IT skills', 'Communication', 'Patience'],
        skillDev: ['Adult learning facilitation', 'Digital accessibility'],
      },
    ],
  },
  elderly_support: {
    sdgPool: ['Good Health and Well-being', 'Sustainable Cities and Communities', 'No Poverty', 'Reduced Inequalities'],
    priority: 'Health and care',
    templates: [
      {
        name: 'Companionship visits',
        description: 'Visit elderly residents in care homes or their own homes to offer conversation, company and social connection.',
        expectations: 'Weekly visits of one to two hours. Volunteers are matched with participants who share interests or languages.',
        skills: ['Communication', 'Empathy', 'Patience'],
        skillDev: ['Interpersonal skills', 'Elder care awareness'],
      },
      {
        name: 'Meal delivery for seniors',
        description: 'Deliver hot meals and check in with isolated elderly residents living alone in the neighbourhood.',
        expectations: 'Volunteers join a shared delivery route. Involves brief door-to-door contact. Full briefing provided before the first shift.',
        skills: ['Logistics', 'Communication', 'Reliability'],
        skillDev: ['Community care', 'Time management'],
      },
      {
        name: 'Activities afternoon at care home',
        description: 'Organise and lead a recreational afternoon for care home residents featuring games, music or crafts.',
        expectations: 'Bring an idea for an activity or choose from a menu provided by the organiser. Arrive 20 minutes early for briefing.',
        skills: ['Communication', 'Creativity', 'Teamwork'],
        skillDev: ['Activities facilitation', 'Empathetic engagement'],
      },
    ],
  },
  animals: {
    sdgPool: ['Life on Land', 'Life Below Water', 'Responsible Consumption and Production'],
    priority: 'Animal welfare',
    templates: [
      {
        name: 'Animal shelter support',
        description: 'Help at a local animal shelter by walking dogs, cleaning enclosures and helping with basic care routines.',
        expectations: 'Expect physical activity and direct contact with animals. Comfortable clothes and closed-toe shoes are essential.',
        skills: ['Animal care', 'Physical endurance', 'Teamwork'],
        skillDev: ['Animal behaviour basics', 'Welfare practices'],
      },
      {
        name: 'Wildlife habitat restoration',
        description: 'Help restore natural habitats by removing invasive species, planting native vegetation and improving hedgerows.',
        expectations: 'Outdoor work in various weather conditions. Gloves and appropriate footwear required. No specialist knowledge needed.',
        skills: ['Gardening', 'Teamwork', 'Physical endurance'],
        skillDev: ['Ecology awareness', 'Conservation methods'],
      },
      {
        name: 'Stray animal census',
        description: 'Help map and record the population of stray animals in an urban area to support targeted welfare programmes.',
        expectations: 'Volunteers work in pairs and cover assigned street sections. Photography and note-taking are the main tasks.',
        skills: ['Research', 'Photography', 'Organisation'],
        skillDev: ['Data collection', 'Animal welfare advocacy'],
      },
    ],
  },
};

const SKILLS_POOL = [
  'Communication', 'Teamwork', 'Organisation', 'Problem solving',
  'Teaching', 'Gardening', 'Construction', 'IT skills', 'Photography',
  'Languages', 'Cooking', 'Logistics', 'Research', 'First aid',
  'Design', 'Active listening', 'Creativity', 'Reliability',
];

const LANG_OPTIONS = [
  'No requirement', 'Portuguese', 'Spanish', 'English', 'Portuguese and Spanish',
];

const LOCATIONS = [
  'Rua de Santa Catarina 94, Porto, Portugal',
  'Avenida da Republica 12, Lisbon, Portugal',
  'Calle Mayor 8, Madrid, Spain',
  'Rambla de Catalunya 55, Barcelona, Spain',
  'Praca do Comercio, Lisbon, Portugal',
  'Parque Eduardo VII, Lisbon, Portugal',
  'Parque del Retiro, Madrid, Spain',
  'Rua do Almada 42, Porto, Portugal',
  'Gran Via 15, Barcelona, Spain',
  'Rua Augusta 200, Lisbon, Portugal',
  'Online',
  'Paseo de la Castellana 100, Madrid, Spain',
];

const DURATION_OPTIONS = ['Half day', 'Full day', 'Multi-day', 'Recurring'];

const TIME_OPTIONS = ['09:00', '09:30', '10:00', '14:00', '14:30', '15:00'];

// -- People pool (preserved from framework template) -------------------------

async function fetchPeoplePool() {
  const letters = ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'j', 'm', 's'];
  const seen = new Set();
  const pool = [];

  for (const letter of letters) {
    try {
      const results = await searchUsers(letter);
      for (const user of results) {
        const email = user.email || user.Email || '';
        if (email && !seen.has(email)) {
          seen.add(email);
          pool.push({
            email,
            displayName: user.displayName || user.DisplayName || email,
          });
        }
      }
    } catch (e) {
      console.warn('[generate] searchUsers failed for a letter, continuing', e);
    }
  }

  if (pool.length === 0) {
    log('No AD users found, using fallback people pool', 'info');
    return FALLBACK_PEOPLE;
  }

  return pool;
}

// -- Mission creation with Id capture (shared by generateData and loadSampleData)

/**
 * Creates missions in parallel batches of 5 and returns one entry per input
 * mission: { mission, id } where id is null when the create failed.
 */
async function createMissionsCollectIds(missionsApi, missions) {
  const MISSION_BATCH = 5;
  const results = [];
  for (let i = 0; i < missions.length; i += MISSION_BATCH) {
    const batch = missions.slice(i, i + MISSION_BATCH);
    const settled = await Promise.allSettled(batch.map(m => missionsApi.createItem(m)));
    settled.forEach((r, j) => {
      const mission = batch[j];
      if (r.status === 'fulfilled') {
        results.push({ mission, id: getCreatedItemId(r.value) });
      } else {
        console.error('[generate] createItem (mission) failed', { title: mission.Title, reason: r.reason });
        log(`Mission ${i + j + 1}/${missions.length} failed: ${r.reason?.message ?? r.reason}`, 'error');
        results.push({ mission, id: null });
      }
    });
    log(`Missions: ${Math.min(i + MISSION_BATCH, missions.length)}/${missions.length} processed`, 'info');
  }
  return results;
}

// -- Batch runner (preserved from framework template) ------------------------

async function runBatch(items, createFn, batchSize, label) {
  let created = 0;
  for (let i = 0; i < items.length; i += batchSize) {
    const batch = items.slice(i, i + batchSize);
    const results = await Promise.allSettled(batch.map(createFn));
    results.forEach((r, j) => {
      if (r.status === 'fulfilled') {
        created++;
      } else {
        log(`${label} item ${i + j + 1} failed: ${r.reason?.message ?? r.reason}`, 'error');
      }
    });
    log(`${label}: ${Math.min(i + batchSize, items.length)}/${items.length} processed`, 'info');
  }
  return created;
}

// -- Registration items builder ----------------------------------------------

function buildRegistrationItems(missionId, mission, pool) {
  const cap = parseInt(mission.VolunteersNeeded, 10);
  const hasCap = Number.isFinite(cap) && cap > 0;
  const isAuto = mission.RegistrationMode === REGISTRATION_MODES.AUTO;

  // Choose number of accepted and pending registrations.
  // Auto: accepted only (up to cap). Validation: accepted + some pending.
  const maxAccepted = hasCap ? Math.min(cap, pool.length) : Math.min(rand(1, 5), pool.length);
  const acceptedCount = rand(Math.max(0, Math.floor(maxAccepted * 0.4)), maxAccepted);
  const pendingCount = isAuto ? 0 : rand(0, Math.min(2, pool.length - acceptedCount));

  const totalVols = Math.min(acceptedCount + pendingCount, pool.length);
  if (totalVols === 0) return [];

  const volunteers = uniquePick(pool, totalVols);
  const items = [];

  volunteers.slice(0, acceptedCount).forEach((v) => {
    items.push({
      missionId,
      missionTitle: mission.Title,
      email: v.email,
      name: v.displayName,
      transportNeeded: Math.random() < 0.3,
      dietaryPreferences: Math.random() < 0.4 ? [pick(DIETARY_OPTIONS)] : null,
      notes: '',
      status: REG_STATUSES.ACCEPTED,
    });
  });

  volunteers.slice(acceptedCount).forEach((v) => {
    items.push({
      missionId,
      missionTitle: mission.Title,
      email: v.email,
      name: v.displayName,
      transportNeeded: Math.random() < 0.3,
      dietaryPreferences: Math.random() < 0.4 ? [pick(DIETARY_OPTIONS)] : null,
      notes: '',
      status: REG_STATUSES.PENDING,
    });
  });

  return items;
}

// -- Exports -----------------------------------------------------------------

export const GENERATE_CONFIG = {
  requires: [MISSIONS_LIST, REGISTRATIONS_LIST],
  label: 'Generate mock missions',
  countOptions: [
    { value: 5,  label: '5 missions'  },
    { value: 10, label: '10 missions' },
    { value: 25, label: '25 missions' },
    { value: 50, label: '50 missions' },
  ],
};

export const SEED_CONFIG = {
  list: SITE_CONTENT_LIST,
  label: 'Seed Site Content',
};

// -- Mock mission generator --------------------------------------------------

export async function generateData(siteApi, count) {
  log('--- Generate mock missions ---', 'info');

  const pool = await fetchPeoplePool();
  log(`People pool: ${pool.length} users`, 'info');

  const missionsApi = siteApi.list(MISSIONS_LIST);
  const regsApi = siteApi.list(REGISTRATIONS_LIST);

  // Fetch existing missions for title dedup and HighlightOrder continuation.
  const existingTitles = new Set();
  let maxHighlightOrder = 0;
  let existingHighlighted = 0;
  try {
    const existing = await missionsApi.getItems(undefined, {
      viewFields: ['Title', 'Highlighted', 'HighlightOrder'],
    });
    for (const m of existing) {
      if (m.Title) existingTitles.add(String(m.Title));
      const isHighlighted = m.Highlighted === true || String(m.Highlighted).toLowerCase() === 'true';
      if (isHighlighted) {
        existingHighlighted++;
        const ord = parseInt(String(m.HighlightOrder || '0'), 10);
        if (!Number.isNaN(ord) && ord > maxHighlightOrder) maxHighlightOrder = ord;
      }
    }
    log(`Existing missions: ${existingTitles.size}, max HighlightOrder: ${maxHighlightOrder}`, 'info');
  } catch (e) {
    console.warn('[generate] could not read existing missions, using defaults', e);
    log('Could not read existing missions, using defaults: ' + e.message, 'info');
  }

  // Build mission records.
  const themeKeys = Object.keys(THEME_TEMPLATES);
  const highlightCandidateIndexes = []; // indexes of upcoming visible missions eligible for highlighting
  const missions = [];

  for (let i = 0; i < count; i++) {
    const themeKey = pick(themeKeys);
    const theme = THEME_TEMPLATES[themeKey];
    const template = pick(theme.templates);
    const org = pick(ORGS);

    // Status group distribution: 20% finished, 25% ongoing, 55% not started.
    const statusGroup = weightedPick([
      ['finished',    20],
      ['ongoing',     25],
      ['not_started', 55],
    ]);

    let startDate, endDate, regDeadline;
    if (statusGroup === 'finished') {
      const startOffset = -rand(100, 200);
      startDate = randomDateISO(startOffset, startOffset);
      endDate = addDays(startDate, rand(1, 30));
      regDeadline = addDays(startDate, -rand(2, 7));
    } else if (statusGroup === 'ongoing') {
      const startOffset = -rand(1, 20);
      startDate = randomDateISO(startOffset, startOffset);
      endDate = randomDateISO(1, 20);
      regDeadline = addDays(startDate, -rand(2, 7));
    } else {
      const startOffset = rand(7, 120);
      startDate = randomDateISO(startOffset, startOffset);
      const hasEndDate = Math.random() > 0.3;
      endDate = hasEndDate ? addDays(startDate, rand(1, 30)) : startDate;
      regDeadline = addDays(startDate, -rand(2, 7));
    }

    // StatusOverride: mostly empty, occasional Paused or Cancelled.
    const overrideRoll = Math.random();
    const statusOverride = overrideRoll < 0.05 ? 'Paused' : overrideRoll < 0.10 ? 'Cancelled' : '';

    // Hidden: ~5% hidden.
    const hidden = Math.random() < 0.05 ? 'true' : 'false';

    // Capacity: sometimes no cap (~15%).
    const hasCap = Math.random() > 0.15;
    const volunteersNeeded = hasCap ? String(rand(5, 40)) : '';

    // SDGs: pick 1-3 from the theme's pool, ensuring no duplicate slots.
    const sdgCount = rand(1, Math.min(3, theme.sdgPool.length));
    const sdgPicked = uniquePick(theme.sdgPool, sdgCount);

    // Skills: use template skills first, fill remaining from pool.
    const templateSkills = template.skills || [];
    const extraSkills = uniquePick(
      SKILLS_POOL.filter(s => !templateSkills.includes(s)),
      Math.max(0, 3 - templateSkills.length),
    );
    const skills = [...templateSkills, ...extraSkills].slice(0, 3);

    // Build title with duplicate guard.
    const baseTitle = buildMissionTitle(org.name, template.name);
    let title = baseTitle;
    let suffix = 2;
    while (existingTitles.has(title)) {
      title = `${baseTitle} (${suffix++})`;
    }
    existingTitles.add(title);

    const regMode = Math.random() < 0.70 ? REGISTRATION_MODES.AUTO : REGISTRATION_MODES.VALIDATION;

    const mission = {
      Title: title,
      OrganizationName: org.name,
      OrganizationDescription: org.description,
      OrganizationWebsite: org.website,
      PointOfContact: org.poc,
      MissionName: template.name,
      MissionDescription: template.description,
      VolunteerExpectations: template.expectations,
      SDG1: sdgPicked[0] || '',
      SDG2: sdgPicked[1] || '',
      SDG3: sdgPicked[2] || '',
      StrategicPriority: theme.priority,
      MissionLocation: pick(LOCATIONS),
      TransportationIncluded: Math.random() < 0.4 ? 'Yes' : 'No',
      PhysicalVolunteering: Math.random() < 0.6 ? 'Yes' : 'No',
      Skill1: skills[0] || '',
      Skill2: skills[1] || '',
      Skill3: skills[2] || '',
      LanguageRequirements: pick(LANG_OPTIONS),
      SkillDev1: (template.skillDev || [])[0] || '',
      SkillDev2: (template.skillDev || [])[1] || '',
      MissionDuration: pick(DURATION_OPTIONS),
      StartingTime: pick(TIME_OPTIONS),
      EndingTime: pick(TIME_OPTIONS),
      VolunteersNeeded: volunteersNeeded,
      HoursPerVolunteer: String(rand(2, 8)),
      StartDate: startDate,
      EndDate: endDate,
      RegistrationDeadline: regDeadline,
      RegistrationMode: regMode,
      StatusOverride: statusOverride,
      Hidden: hidden,
      Highlighted: 'false',
      HighlightOrder: '',
      ImageFile: '',
    };

    // Track upcoming visible missions for highlighting.
    if (statusGroup === 'not_started' && hidden === 'false' && statusOverride === '') {
      highlightCandidateIndexes.push(missions.length);
    }

    missions.push(mission);
  }

  // Fill only the free carousel slots: the homepage shows at most
  // MAX_CAROUSEL_HIGHLIGHTS highlighted missions in total, so repeated runs
  // do not keep growing the carousel.
  const MAX_CAROUSEL_HIGHLIGHTS = 5;
  const freeSlots = Math.max(0, MAX_CAROUSEL_HIGHLIGHTS - existingHighlighted);
  const toHighlight = uniquePick(highlightCandidateIndexes, Math.min(freeSlots, highlightCandidateIndexes.length));
  let nextHighlightOrder = maxHighlightOrder;
  for (const idx of toHighlight) {
    missions[idx].Highlighted = 'true';
    missions[idx].HighlightOrder = String(++nextHighlightOrder);
  }

  // Create missions in parallel batches and collect IDs for registration generation.
  const missionResults = await createMissionsCollectIds(missionsApi, missions);

  const missionCreated = missionResults.filter(r => r.id !== null).length;

  // Build registration items for each successfully created mission.
  const regItems = [];
  for (const { id, mission } of missionResults) {
    if (!id || mission.StatusOverride === 'Cancelled') continue;
    regItems.push(...buildRegistrationItems(id, mission, pool));
  }

  // Create registrations using the batch runner.
  const regCreated = await runBatch(
    regItems,
    item => createRegistration(regsApi, item),
    10,
    'Registrations',
  );

  const failures = (missions.length - missionCreated) + (regItems.length - regCreated);
  const level = failures > 0 ? 'error' : 'success';
  log(
    `Done. Missions: ${missionCreated}/${missions.length} created, registrations: ${regCreated}/${regItems.length} created, failures: ${failures}.`,
    level,
  );
}

// -- Seed Site Content -------------------------------------------------------

export async function seedSiteContent(siteApi) {
  log('--- Seed Site Content ---', 'info');

  const listApi = siteApi.list(SITE_CONTENT_LIST);

  let existingTitles;
  try {
    const existing = await listApi.getItems(undefined, { viewFields: ['Title'] });
    existingTitles = new Set(existing.map(item => item.Title));
  } catch (err) {
    console.error('[generate.seedSiteContent] failed to read existing SiteContent rows', err);
    log('Could not read existing rows -- aborting to avoid duplicates.', 'error');
    return;
  }

  let created = 0;
  let skipped = 0;
  let failed = 0;

  for (const [key, { text, placement }] of Object.entries(SITE_CONTENT)) {
    if (existingTitles.has(key)) {
      log(`Skip: "${key}" already exists`, 'info');
      skipped++;
      continue;
    }

    try {
      await listApi.createItem({ Title: key, Content: text, Placement: placement });
      log(`Created: "${key}"`, 'success');
      created++;
    } catch (err) {
      console.error('[generate.seedSiteContent] createItem failed', { key, err });
      log(`Failed to create "${key}": ${err.message || err}`, 'error');
      failed++;
    }
  }

  const level = failed > 0 ? 'error' : 'success';
  log(`Done. Created ${created}, skipped ${skipped}, failed ${failed}.`, level);
}

// -- Load sample data (the local mock dataset) -------------------------------
// Writes the dataset from ./mockData.js (window.SPARC_MOCK_LISTS, the same data
// the local mock uses) into the real lists. Idempotent: existing profiles
// (by email), missions (by Title) and registrations (by email + mission) are
// skipped. Project-specific customization -- re-apply after update-environment.

export const SAMPLE_DATA_CONFIG = {
  requires: [MISSIONS_LIST, REGISTRATIONS_LIST, PROFILES_LIST],
  label: 'Load sample data',
};

// Item keys that are identity or system metadata and must never be written.
const NON_WRITABLE_KEYS = new Set(['Id', 'ID', 'odata.etag', '__metadata', 'Created', 'Modified', 'Author', 'Editor']);

function writableFields(item) {
  return Object.fromEntries(Object.entries(item).filter(([key]) => !NON_WRITABLE_KEYS.has(key)));
}

function loadDataset() {
  if (window.SPARC_MOCK_LISTS) return Promise.resolve(window.SPARC_MOCK_LISTS);
  return new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = new URL('./mockData.js', import.meta.url).href;
    script.onload = () => {
      if (window.SPARC_MOCK_LISTS) resolve(window.SPARC_MOCK_LISTS);
      else reject(new SystemError('SampleDataError', 'mockData.js loaded but defined no dataset', { breaksFlow: false }));
    };
    script.onerror = (e) => reject(new SystemError('SampleDataError', 'Could not load mockData.js', { breaksFlow: false, cause: e }));
    document.head.appendChild(script);
  });
}

async function uploadSampleImages(names) {
  const tally = { created: 0, skipped: 0, failed: 0 };
  let existing = new Set();
  try {
    const files = await listFolderFiles(DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER);
    existing = new Set(files.map(f => f.name.toLowerCase()));
  } catch (e) {
    console.warn('[generate.uploadSampleImages] could not list existing images, uploading all', e);
    log('Could not list existing images (folder may not exist yet); uploading all.', 'info');
  }
  for (const name of names) {
    if (existing.has(name.toLowerCase())) { tally.skipped++; continue; }
    try {
      const res = await fetch(new URL(`./mock-library/media/missions/${name}`, import.meta.url));
      if (!res.ok) throw new SystemError('SampleDataError', `HTTP ${res.status} reading ${name}`, { breaksFlow: false });
      const blob = await res.blob();
      const file = new File([blob], name, { type: blob.type || 'image/svg+xml' });
      await uploadFile(DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER, file, { fileName: name });
      tally.created++;
      log(`Image uploaded: ${name}`, 'success');
    } catch (e) {
      console.error('[generate.uploadSampleImages] upload failed', { name, e });
      log(`Image failed: ${name} -- ${e.message || e}`, 'error');
      tally.failed++;
    }
  }
  return tally;
}

export async function loadSampleData(siteApi) {
  log('--- Load sample data ---', 'info');

  let dataset;
  try {
    dataset = await loadDataset();
  } catch (e) {
    console.error('[generate.loadSampleData] dataset unavailable', e);
    log('Sample dataset unavailable: ' + (e.message || e), 'error');
    return;
  }
  const profiles = dataset.UserProfiles?.items ?? [];
  const missions = dataset.Missions?.items ?? [];
  const registrations = dataset.Registrations?.items ?? [];
  log(`Dataset: ${profiles.length} profiles, ${missions.length} missions, ${registrations.length} registrations`, 'info');

  const profilesApi = siteApi.list(PROFILES_LIST);
  const missionsApi = siteApi.list(MISSIONS_LIST);
  const regsApi = siteApi.list(REGISTRATIONS_LIST);

  // Existing data (abort on read failure to avoid duplicates).
  let existingProfiles, existingMissions, existingRegs;
  try {
    [existingProfiles, existingMissions, existingRegs] = await Promise.all([
      profilesApi.getItems(undefined, { viewFields: ['Title'] }),
      missionsApi.getItems(undefined, { viewFields: ['Id', 'Title'] }),
      regsApi.getItems(undefined, { viewFields: ['UserEmail', 'MissionId'] }),
    ]);
  } catch (e) {
    console.error('[generate.loadSampleData] could not read existing items', e);
    log('Could not read existing items -- aborting to avoid duplicates.', 'error');
    return;
  }

  // 1) Images referenced by the dataset missions.
  const imageNames = [...new Set(missions.map(m => String(m.ImageFile || '').trim()).filter(Boolean))];
  const images = await uploadSampleImages(imageNames);

  // 2) Profiles (Title = email).
  const profileTitles = new Set(existingProfiles.map(p => String(p.Title || '').toLowerCase()));
  const newProfiles = profiles.filter(p => !profileTitles.has(String(p.Title || '').toLowerCase()));
  const profilesCreated = await runBatch(newProfiles, p => profilesApi.createItem(writableFields(p)), 5, 'Profiles');

  // 3) Missions (Title is the natural key); map dataset Id -> real Id.
  const idByTitle = new Map(existingMissions.map(m => [String(m.Title || ''), m.Id ?? m.ID]));
  const realId = new Map();
  const toCreate = [];
  for (const m of missions) {
    const existingId = idByTitle.get(String(m.Title || ''));
    if (existingId) realId.set(String(m.Id), existingId);
    else toCreate.push(m);
  }
  const created = await createMissionsCollectIds(missionsApi, toCreate.map(writableFields));
  created.forEach(({ id }, i) => { if (id) realId.set(String(toCreate[i].Id), id); });
  const missionsCreated = created.filter(r => r.id).length;

  // 4) Registrations remapped to the real missions; skip duplicates.
  const regKeys = new Set(existingRegs.map(r => `${String(r.UserEmail || '').toLowerCase()}|${String(r.MissionId)}`));
  const missionTitleById = new Map(missions.map(m => [String(m.Id), m.Title]));
  const regItems = [];
  let regsSkipped = 0;
  for (const r of registrations) {
    const missionId = realId.get(String(r.MissionId));
    const key = `${String(r.UserEmail || '').toLowerCase()}|${String(missionId)}`;
    if (!missionId || regKeys.has(key)) { regsSkipped++; continue; }
    regKeys.add(key);
    regItems.push({
      missionId,
      missionTitle: missionTitleById.get(String(r.MissionId)) || r.MissionTitle,
      email: r.UserEmail,
      name: r.UserName,
      transportNeeded: String(r.TransportNeeded) === 'true',
      dietaryPreferences: r.DietaryPreferences,
      notes: r.Notes,
      status: r.Status,
    });
  }
  const regsCreated = await runBatch(regItems, item => createRegistration(regsApi, item), 10, 'Registrations');

  const failures = images.failed + (newProfiles.length - profilesCreated)
    + (toCreate.length - missionsCreated) + (regItems.length - regsCreated);
  log(
    `Done. Images ${images.created} uploaded / ${images.skipped} skipped; profiles ${profilesCreated} created / ${profiles.length - newProfiles.length} skipped; `
    + `missions ${missionsCreated} created / ${missions.length - toCreate.length} skipped; registrations ${regsCreated} created / ${regsSkipped} skipped; failures: ${failures}.`,
    failures > 0 ? 'error' : 'success',
  );
}
