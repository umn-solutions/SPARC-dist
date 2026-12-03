/**
 * Mock SharePoint context for local development.
 * Provides the minimum _spPageContextInfo fields required by the SPARC framework.
 */
var _spPageContextInfo = {
  webAbsoluteUrl: `${location.origin}/site`,
  webTitle: 'SPARC Application',
  formDigestValue: '0x1234MOCK_DIGEST_VALUE_FOR_SANDBOX',
  formDigestTimeoutSeconds: 1800,
  userLoginName: 'i:0#.w|SANDBOX\\john.doe',
};

/**
 * Additional local-dev mock handlers for endpoints not covered by spInterceptor.js:
 *   - Document library root resolution (lists/getbytitle('.../RootFolder')
 *   - File listings (GetFolderByServerRelativeUrl)
 * These are registered in site/spMockHandlers.js, which is loaded after spInterceptor.js.
 * This file (sharepointContext.js) cannot reference SPInterceptor because it loads before it.
 */

/**
 * Mock data for SPInterceptor.
 * Define seed data here -- spInterceptor reads this on initialization.
 * This file is project-specific and NOT overwritten by update-environment.
 */
var _spMockData = {
  // Override default mock user identity (partial -- only specified fields are merged).
  // NOTE: this patches store.user only; CurrentUser's displayName/email come from the
  // profile properties (John Doe / john.doe@example.com), so seed data below is keyed
  // to that identity rather than overriding it here.
  // user: {
  //   Title: 'John Doe',
  //   Email: 'john.doe@example.com',
  // },

  // Override default mock user profile (partial -- deep merge)
  // profile: {
  //   Title: 'Software Developer',
  // },

  // Groups override -- gives john.doe admin access in local dev.
  groups: [
    { Id: 1, Title: 'App Members',           Description: 'Members group',  OwnerTitle: 'Admin' },
    { Id: 2, Title: 'App Owners',            Description: 'Owners group',   OwnerTitle: 'Admin' },
    { Id: 3, Title: 'Events Portal Admins',  Description: 'Admin group',    OwnerTitle: 'Admin' },
  ],

  // Pre-populate SharePoint lists with seed data
  lists: {
    'UserProfiles': {
      items: [
        // Company volunteer profiles referenced by the generated Registrations seed data.
        { Id: 2, Title: 'alex.adams@company.com',  Name: 'Alex Adams',  UID: 'alex.adams',  Entity: 'Operations',         WorkLocation: 'Lisbon',   FullRemote: 'false', SDGs: '["Climate Action"]',               Languages: '["English","Portuguese"]' },
        { Id: 3, Title: 'blake.davis@company.com', Name: 'Blake Davis', UID: 'blake.davis', Entity: 'Digital & Technology', WorkLocation: 'Porto',    FullRemote: 'false', SDGs: '["Quality Education","No Poverty"]', Languages: '["English"]' },
        { Id: 4, Title: 'casey.green@company.com', Name: 'Casey Green', UID: 'casey.green', Entity: 'Finance',             WorkLocation: 'Madrid',   FullRemote: 'false', SDGs: '["Life Below Water"]',              Languages: '["Spanish","English"]' },
        { Id: 5, Title: 'dana.jones@company.com',  Name: 'Dana Jones',  UID: 'dana.jones',  Entity: 'HR',                  WorkLocation: 'Barcelona', FullRemote: 'true',  SDGs: '["Zero Hunger","No Poverty"]',      Languages: '["Catalan","Spanish"]' },
        { Id: 6, Title: 'drew.moore@company.com',  Name: 'Drew Moore',  UID: 'drew.moore',  Entity: 'Legal',               WorkLocation: 'Lisbon',   FullRemote: 'false', SDGs: '["Decent Work and Economic Growth"]', Languages: '["Portuguese"]' },
        { Id: 7, Title: 'ellis.park@company.com',  Name: 'Ellis Park',  UID: 'ellis.park',  Entity: 'Digital & Technology', WorkLocation: 'Remote',   FullRemote: 'true',  SDGs: '["Climate Action","Life on Land"]',  Languages: '["English","Korean"]' },
        {
          Id: 1,
          Title: 'john.doe@example.com',
          Name: 'John Doe',
          UID: 'john.doe',
          // Work preferences
          WorkLocation: 'Lisbon',
          Entity: 'Digital & Technology',
          FullRemote: 'false',
          SkillsToDevelop: 'Public speaking, project management',
          PreferredArea: 'Lisbon',
          // Volunteering preferences
          VolunteeringExperience: '3 years',
          PreferredMissionType: 'One-Time Project',
          Availability: 'Weekend',
          AreaOfImpact: 'Improving local communities where we are located',
          CSRPillar: 'Environment',
          // Skills and interests (arrays stored as JSON strings)
          SDGs: '["Climate Action","Quality Education","Life on Land"]',
          Languages: '["English","Portuguese","Spanish"]',
          Hobbies: '["Hiking","Photography","Cooking"]',
          Certifications: '["First Aid","Scrum Master"]',
          Skills: '["Web development","Mentoring","Public speaking"]',
          Interests: 'Environmental sustainability and digital education for young people.',
          // Dietary preferences
          DietRequirements: 'Vegetarian, no nuts',
          MealsNeeded: 'Lunch on event days',
        },
      ],
      fields: [],
      nextId: 8,
    },

    'Missions': (function () {
      // Date helper: returns ISO YYYY-MM-DD for today + n days.
      // Using a fixed base date so the seed is reproducible; adjust to
      // today's date to keep relative states correct during development.
      var daysFromNow = function (n) {
        var d = new Date();
        d.setDate(d.getDate() + n);
        return d.toISOString().slice(0, 10);
      };

      // Status mapping for reference:
      //   NOT_STARTED : StatusOverride='', StartDate in future
      //   ONGOING     : StatusOverride='', StartDate <= today, EndDate >= today
      //   FINISHED    : StatusOverride='', EndDate in past (or only StartDate in past)
      //   PAUSED      : StatusOverride='Paused'
      //   CANCELLED   : StatusOverride='Cancelled'
      //   HIDDEN      : Hidden='true' (any status)

      return {
        items: [
          // --- NOT STARTED ---
          {
            Id: 1,
            Title: 'Green Roots Collective - Urban Tree Planting',
            OrganizationName: 'Green Roots Collective',
            OrganizationDescription: 'A community group restoring green spaces in urban neighbourhoods.',
            OrganizationWebsite: 'https://greenroots.example.org',
            PointOfContact: 'Maria Santos (maria.santos@greenroots.example.org)',
            MissionName: 'Urban Tree Planting',
            MissionDescription: 'Help plant native trees along city streets and small parks to expand shade and improve air quality. Volunteers dig, plant, mulch and water under guidance from local horticulturalists.',
            SDG1: 'Climate Action',
            SDG2: 'Life on Land',
            SDG3: '',
            SDGOther: '',
            StrategicPriority: 'Environment',
            MissionLocation: 'Parque das Nacoes, Lisbon',
            TransportationIncluded: 'No',
            VolunteerExpectations: 'Comfortable working outdoors for several hours. Closed shoes and weather-appropriate clothing required.',
            PhysicalVolunteering: 'Yes',
            Skill1: '', Skill2: '', Skill3: '',
            LanguageRequirements: 'Portuguese or English',
            SkillDev1: 'Basic horticulture', SkillDev2: 'Teamwork', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Half day',
            DurationNotes: '',
            PlannedDays: daysFromNow(32),
            StartingTime: '09:00',
            EndingTime: '13:00',
            VolunteersNeeded: '30',
            HoursPerVolunteer: '4',
            RegistrationDeadline: daysFromNow(25),
            StatusOverride: '',
            StartDate: daysFromNow(32),
            EndDate: daysFromNow(32),
            Hidden: 'false',
            Highlighted: 'true',
            HighlightOrder: '1',
            ImageFile: 'sample-1.svg',
            RegistrationMode: 'Auto',
          },
          {
            Id: 2,
            Title: 'City Food Bank - Weekend Meal Packing',
            OrganizationName: 'City Food Bank',
            OrganizationDescription: 'Collecting and distributing food to families facing hardship.',
            OrganizationWebsite: 'https://cityfoodbank.example.org',
            PointOfContact: 'Tiago Pereira (tiago@cityfoodbank.example.org)',
            MissionName: 'Weekend Meal Packing',
            MissionDescription: 'Sort donated goods and assemble balanced food parcels for distribution to local families. Fast-paced and rewarding work in a warehouse setting.',
            SDG1: 'Zero Hunger',
            SDG2: 'No Poverty',
            SDG3: 'Partnerships for the Goals',
            SDGOther: '',
            StrategicPriority: 'Community',
            MissionLocation: 'Rua do Bolhao 25, Porto',
            TransportationIncluded: 'Yes',
            VolunteerExpectations: 'Able to stand and lift parcels up to 10 kg. Hairnets and gloves provided.',
            PhysicalVolunteering: 'Yes',
            Skill1: '', Skill2: '', Skill3: '',
            LanguageRequirements: 'Portuguese',
            SkillDev1: 'Logistics', SkillDev2: 'Food safety basics', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Half day',
            DurationNotes: '',
            PlannedDays: daysFromNow(10),
            StartingTime: '10:00',
            EndingTime: '14:00',
            VolunteersNeeded: '20',
            HoursPerVolunteer: '4',
            RegistrationDeadline: daysFromNow(5),
            StatusOverride: '',
            StartDate: daysFromNow(45),
            EndDate: daysFromNow(135),
            Hidden: 'false',
            Highlighted: 'true',
            HighlightOrder: '2',
            ImageFile: 'sample-2.svg',
            RegistrationMode: 'Validation',
          },
          // --- ONGOING ---
          {
            Id: 3,
            Title: 'Code Forward - Digital Skills Workshop',
            OrganizationName: 'Code Forward',
            OrganizationDescription: 'Teaching digital and coding skills to underserved young people.',
            OrganizationWebsite: 'https://codeforward.example.org',
            PointOfContact: 'Ana Reis (ana.reis@codeforward.example.org)',
            MissionName: 'Digital Skills Workshop',
            MissionDescription: 'Lead small groups of teenagers through an introductory web development session. You will guide exercises, answer questions and share your professional experience.',
            SDG1: 'Quality Education',
            SDG2: 'Decent Work and Economic Growth',
            SDG3: '',
            SDGOther: '',
            StrategicPriority: 'Education',
            MissionLocation: 'Calle Gran Via 40, Madrid',
            TransportationIncluded: 'No',
            VolunteerExpectations: 'Patience working with beginners and clear communication.',
            PhysicalVolunteering: 'No',
            Skill1: 'Web development', Skill2: 'Teaching', Skill3: 'Public speaking',
            LanguageRequirements: 'Spanish or English',
            SkillDev1: 'Mentoring', SkillDev2: 'Facilitation', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Full day',
            DurationNotes: '',
            PlannedDays: daysFromNow(-14),
            StartingTime: '09:30',
            EndingTime: '17:00',
            VolunteersNeeded: '25',
            HoursPerVolunteer: '7',
            RegistrationDeadline: daysFromNow(-21),
            StatusOverride: '',
            StartDate: daysFromNow(-30),
            EndDate: daysFromNow(60),
            Hidden: 'false',
            Highlighted: 'true',
            HighlightOrder: '3',
            ImageFile: 'sample-3.svg',
            RegistrationMode: 'Auto',
          },
          {
            Id: 4,
            Title: 'Coastline Care - Beach Cleanup',
            OrganizationName: 'Coastline Care',
            OrganizationDescription: 'Protecting coastal ecosystems through cleanups and awareness.',
            OrganizationWebsite: 'https://coastlinecare.example.org',
            PointOfContact: 'Rui Costa (rui@coastlinecare.example.org)',
            MissionName: 'Beach Cleanup',
            MissionDescription: 'Join a team removing litter and plastics from the shoreline, sorting waste for recycling and recording data on what is collected.',
            SDG1: 'Life Below Water',
            SDG2: 'Climate Action',
            SDG3: 'Responsible Consumption and Production',
            SDGOther: '',
            StrategicPriority: 'Environment',
            MissionLocation: 'Praia do Guincho, Cascais',
            TransportationIncluded: 'Yes',
            VolunteerExpectations: 'Outdoor activity on sand; sun protection recommended.',
            PhysicalVolunteering: 'Yes',
            Skill1: '', Skill2: '', Skill3: '',
            LanguageRequirements: 'Portuguese or English',
            SkillDev1: 'Environmental monitoring basics', SkillDev2: '', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Half day',
            DurationNotes: '',
            PlannedDays: daysFromNow(-7),
            StartingTime: '08:30',
            EndingTime: '12:30',
            VolunteersNeeded: '30',
            HoursPerVolunteer: '4',
            RegistrationDeadline: daysFromNow(-14),
            StatusOverride: '',
            StartDate: daysFromNow(-45),
            EndDate: daysFromNow(30),
            Hidden: 'false',
            Highlighted: 'false',
            HighlightOrder: '',
            ImageFile: 'sample-4.svg',
            RegistrationMode: 'Validation',
          },
          // --- FINISHED ---
          {
            Id: 5,
            Title: 'Bright Minds Mentoring - Student Mentoring',
            OrganizationName: 'Bright Minds Mentoring',
            OrganizationDescription: 'Pairing professionals with students to support their studies and careers.',
            OrganizationWebsite: 'https://brightminds.example.org',
            PointOfContact: 'Sofia Marques (sofia@brightminds.example.org)',
            MissionName: 'Student Mentoring',
            MissionDescription: 'Mentor a final-year student over several online sessions, offering guidance on study habits, career choices and confidence building.',
            SDG1: 'Quality Education',
            SDG2: 'Reduced Inequalities',
            SDG3: '',
            SDGOther: '',
            StrategicPriority: 'Education',
            MissionLocation: 'Online',
            TransportationIncluded: 'No',
            VolunteerExpectations: 'Commit to scheduled video calls and prepare lightly between sessions.',
            PhysicalVolunteering: 'No',
            Skill1: 'Mentoring', Skill2: 'Active listening', Skill3: '',
            LanguageRequirements: 'English',
            SkillDev1: 'Coaching', SkillDev2: 'Empathy', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Ongoing',
            DurationNotes: '',
            PlannedDays: daysFromNow(-90),
            StartingTime: '18:00',
            EndingTime: '19:00',
            VolunteersNeeded: '25',
            HoursPerVolunteer: '8',
            RegistrationDeadline: daysFromNow(-120),
            StatusOverride: '',
            StartDate: daysFromNow(-150),
            EndDate: daysFromNow(-30),
            Hidden: 'false',
            Highlighted: 'true',
            HighlightOrder: '4',
            ImageFile: 'sample-5.svg',
            RegistrationMode: 'Auto',
          },
          {
            Id: 6,
            Title: 'Shelter Hands - Shelter Renovation Day',
            OrganizationName: 'Shelter Hands',
            OrganizationDescription: 'Improving living conditions in shelters and transitional housing.',
            OrganizationWebsite: 'https://shelterhands.example.org',
            PointOfContact: 'Pedro Alves (pedro@shelterhands.example.org)',
            MissionName: 'Shelter Renovation Day',
            MissionDescription: 'Repaint rooms, assemble furniture and carry out small repairs to refresh a shelter for families in transition.',
            SDG1: 'Sustainable Cities and Communities',
            SDG2: 'No Poverty',
            SDG3: '',
            SDGOther: '',
            StrategicPriority: 'Community',
            MissionLocation: 'Carrer de Sants 120, Barcelona',
            TransportationIncluded: 'No',
            VolunteerExpectations: 'Light manual work; tools and materials provided.',
            PhysicalVolunteering: 'Yes',
            Skill1: 'Painting', Skill2: 'DIY', Skill3: '',
            LanguageRequirements: 'Spanish or Catalan',
            SkillDev1: 'Basic renovation skills', SkillDev2: '', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Full day',
            DurationNotes: '',
            PlannedDays: daysFromNow(-200),
            StartingTime: '09:00',
            EndingTime: '17:00',
            VolunteersNeeded: '15',
            HoursPerVolunteer: '7',
            RegistrationDeadline: daysFromNow(-210),
            StatusOverride: '',
            StartDate: daysFromNow(-220),
            EndDate: daysFromNow(-180),
            Hidden: 'false',
            Highlighted: 'false',
            HighlightOrder: '',
            ImageFile: 'sample-6.svg',
            RegistrationMode: 'Validation',
          },
          // --- PAUSED ---
          {
            Id: 7,
            Title: 'Silver Companions - Companionship Visits',
            OrganizationName: 'Silver Companions',
            OrganizationDescription: 'Reducing isolation among older people through regular visits.',
            OrganizationWebsite: 'https://silvercompanions.example.org',
            PointOfContact: 'Ines Lopes (ines@silvercompanions.example.org)',
            MissionName: 'Companionship Visits',
            MissionDescription: 'Spend time with residents at a care home, sharing conversation, games and a friendly presence.',
            SDG1: 'Good Health and Well-being',
            SDG2: 'Reduced Inequalities',
            SDG3: '',
            SDGOther: '',
            StrategicPriority: 'Community',
            MissionLocation: 'Avenida da Liberdade 200, Braga',
            TransportationIncluded: 'No',
            VolunteerExpectations: 'Warm, patient and respectful manner with older adults.',
            PhysicalVolunteering: 'Yes',
            Skill1: '', Skill2: '', Skill3: '',
            LanguageRequirements: 'Portuguese',
            SkillDev1: 'Interpersonal skills', SkillDev2: 'Care awareness', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Half day',
            DurationNotes: '',
            PlannedDays: daysFromNow(14),
            StartingTime: '14:00',
            EndingTime: '17:00',
            VolunteersNeeded: '25',
            HoursPerVolunteer: '3',
            RegistrationDeadline: daysFromNow(7),
            StatusOverride: 'Paused',
            StartDate: daysFromNow(-20),
            EndDate: daysFromNow(60),
            Hidden: 'false',
            Highlighted: 'false',
            HighlightOrder: '',
            ImageFile: 'sample-7.svg',
            RegistrationMode: 'Auto',
          },
          // --- CANCELLED ---
          {
            Id: 8,
            Title: 'River Guardians - River Cleanup and Monitoring',
            OrganizationName: 'River Guardians',
            OrganizationDescription: 'Protecting rivers through cleanups and water quality monitoring.',
            OrganizationWebsite: 'https://riverguardians.example.org',
            PointOfContact: 'Carla Nunes (carla@riverguardians.example.org)',
            MissionName: 'River Cleanup and Monitoring',
            MissionDescription: 'Remove waste from riverbanks and help take simple water quality measurements that feed into a regional monitoring programme.',
            SDG1: 'Clean Water and Sanitation',
            SDG2: 'Climate Action',
            SDG3: 'Life Below Water',
            SDGOther: '',
            StrategicPriority: 'Environment',
            MissionLocation: 'Paseo de Guadalquivir, Seville',
            TransportationIncluded: 'Yes',
            VolunteerExpectations: 'Outdoor work near water; waders and gloves provided.',
            PhysicalVolunteering: 'No',
            Skill1: 'Data collection', Skill2: 'Environmental science', Skill3: '',
            LanguageRequirements: 'Spanish or English',
            SkillDev1: 'Field sampling techniques', SkillDev2: '', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Full day',
            DurationNotes: '',
            PlannedDays: daysFromNow(-10),
            StartingTime: '09:00',
            EndingTime: '16:00',
            VolunteersNeeded: '18',
            HoursPerVolunteer: '6',
            RegistrationDeadline: daysFromNow(-17),
            StatusOverride: 'Cancelled',
            StartDate: daysFromNow(-45),
            EndDate: daysFromNow(10),
            Hidden: 'false',
            Highlighted: 'false',
            HighlightOrder: '',
            ImageFile: 'sample-8.svg',
            RegistrationMode: 'Validation',
          },
          // --- HIDDEN / ONGOING ---
          {
            Id: 9,
            Title: 'SustainApp Lab - App Development Sprint',
            OrganizationName: 'SustainApp Lab',
            OrganizationDescription: 'An innovation lab building open-source tools for environmental monitoring.',
            OrganizationWebsite: 'https://sustainapplab.example.org',
            PointOfContact: 'Hugo Cardoso (hugo@sustainapplab.example.org)',
            MissionName: 'App Development Sprint',
            MissionDescription: 'Join a focused sprint to build a mobile-friendly data entry tool for field surveyors. Work covers UI design, API integration and testing.',
            SDG1: 'Climate Action',
            SDG2: 'Life on Land',
            SDG3: '',
            SDGOther: '',
            StrategicPriority: 'Environment',
            MissionLocation: 'Online',
            TransportationIncluded: 'No',
            VolunteerExpectations: 'Some experience with web or mobile development preferred.',
            PhysicalVolunteering: 'No',
            Skill1: 'Web development', Skill2: 'UX design', Skill3: '',
            LanguageRequirements: 'English',
            SkillDev1: 'Mobile development', SkillDev2: 'Agile practices', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Two weeks',
            DurationNotes: 'Flexible remote hours',
            PlannedDays: daysFromNow(-5),
            StartingTime: 'Flexible',
            EndingTime: 'Flexible',
            VolunteersNeeded: '10',
            HoursPerVolunteer: '20',
            RegistrationDeadline: daysFromNow(-10),
            StatusOverride: '',
            StartDate: daysFromNow(-14),
            EndDate: daysFromNow(14),
            Hidden: 'true',
            Highlighted: 'false',
            HighlightOrder: '',
            ImageFile: '',
            RegistrationMode: 'Auto',
          },
          // --- ONGOING (5th carousel highlight) ---
          {
            Id: 10,
            Title: 'Open Shelves Library - Community Reading Hour',
            OrganizationName: 'Open Shelves Library',
            OrganizationDescription: 'A neighbourhood library network promoting reading and literacy for all ages.',
            OrganizationWebsite: 'https://openshelves.example.org',
            PointOfContact: 'Ines Rocha (ines@openshelves.example.org)',
            MissionName: 'Community Reading Hour',
            MissionDescription: 'Read aloud to children and help adult learners practise their reading in weekly small-group sessions. Volunteers also help sort and shelve donated books.',
            SDG1: 'Quality Education',
            SDG2: 'Reduced Inequalities',
            SDG3: '',
            SDGOther: '',
            StrategicPriority: 'Education',
            MissionLocation: 'Biblioteca de Alcantara, Lisbon',
            TransportationIncluded: 'No',
            VolunteerExpectations: 'Patient, clear reader. Commit to at least four weekly sessions.',
            PhysicalVolunteering: 'No',
            Skill1: 'Public speaking', Skill2: '', Skill3: '',
            LanguageRequirements: 'Portuguese',
            SkillDev1: 'Facilitation', SkillDev2: 'Coaching', SkillDev3: '', SkillDev4: '',
            MissionDuration: 'Weekly, 2 hours',
            DurationNotes: 'Saturday mornings',
            PlannedDays: daysFromNow(-7),
            StartingTime: '10:00',
            EndingTime: '12:00',
            VolunteersNeeded: '15',
            HoursPerVolunteer: '8',
            RegistrationDeadline: daysFromNow(30),
            StatusOverride: '',
            StartDate: daysFromNow(-7),
            EndDate: daysFromNow(60),
            Hidden: 'false',
            Highlighted: 'true',
            HighlightOrder: '5',
            ImageFile: 'sample-9.svg',
            RegistrationMode: 'Auto',
          },
        ],
        fields: [],
        nextId: 11,
      };
    })(),

    'Registrations': (function () {
      // -----------------------------------------------------------------------
      // Deterministic registration generator.
      //
      // Name pool: 30 first names x 30 last names (900 combinations).
      // For mission index i, volunteer index j:
      //   firstName = firstNames[(i * 10 + j) % 30]   -- unique within 30 slots
      //   lastName  = lastNames[(i * 7 + j * 3) % 30]
      // Within a single mission (j < 30), firstName is always unique, so
      // emails are unique per mission. Across missions the same email
      // may appear, meaning the same volunteer joined multiple events.
      // -----------------------------------------------------------------------
      var firstNames = [
        'Alex', 'Blake', 'Casey', 'Dana', 'Drew',
        'Ellis', 'Fiona', 'Graham', 'Harper', 'Isla',
        'Jordan', 'Kelly', 'Liam', 'Morgan', 'Nadia',
        'Owen', 'Parker', 'Quinn', 'Riley', 'Sam',
        'Taylor', 'Uma', 'Victor', 'Wade', 'Xena',
        'Yara', 'Zach', 'Avery', 'Brooke', 'Chris',
      ];
      var lastNames = [
        'Adams', 'Baker', 'Clark', 'Davis', 'Evans',
        'Foster', 'Green', 'Harris', 'Inge', 'Jones',
        'King', 'Lewis', 'Moore', 'Nash', 'Owen',
        'Park', 'Quinn', 'Reed', 'Smith', 'Turner',
        'Upton', 'Vega', 'Ward', 'Xiao', 'York',
        'Zhao', 'Allen', 'Brown', 'Cole', 'Dean',
      ];
      // Dietary cycle: mostly empty, with occasional preferences (period 20).
      var dietaryCycle = [
        [], [], [], ['Vegetarian'], [], ['Vegan'], [], [], ['Gluten-free'], [],
        [], ['Halal'], [], [], [], ['Lactose-free'], [], [], ['Nut allergy'], [],
      ];
      // Notes cycle: mostly empty (period 10).
      var notesCycle = [
        '', '', '', '', '', '', '', '', '', '',
        'Looking forward to it', '', '', '', '', '', '', '', '', '',
      ];
      // Transport cycle: roughly 30% yes (period 10).
      var transportCycle = [
        'false', 'true', 'false', 'false', 'true',
        'false', 'false', 'true', 'false', 'false',
      ];

      // Date helper: returns ISO 8601 datetime for today offset by nDays plus an
      // optional hour offset (0-23) to give natural variation across registrations.
      var isoDateTimeFromNow = function (nDays, hOffset) {
        var d = new Date();
        d.setDate(d.getDate() + nDays);
        d.setHours((hOffset || 0) % 24, 0, 0, 0);
        return d.toISOString();
      };

      // Mission definitions.
      // Auto: all rows Accepted. Validation: accepted rows <= VolunteersNeeded, rest Pending.
      // Missions 5 and 6 are FINISHED -- seeding them with ACCEPTED regs ensures Hours KPI is non-zero.
      // createdBase: days-from-now for the Created timestamp base; must be before the mission's StartDate.
      var missions = [
        { id: 1, title: 'Green Roots Collective - Urban Tree Planting',   mode: 'Auto',       total: 25, accepted: 25, createdBase: 15  },
        { id: 2, title: 'City Food Bank - Weekend Meal Packing',          mode: 'Validation', total: 22, accepted: 15, createdBase: 25  },
        { id: 3, title: 'Code Forward - Digital Skills Workshop',         mode: 'Auto',       total: 22, accepted: 22, createdBase: -50 },
        { id: 4, title: 'Coastline Care - Beach Cleanup',                 mode: 'Validation', total: 28, accepted: 22, createdBase: -65 },
        { id: 5, title: 'Bright Minds Mentoring - Student Mentoring',     mode: 'Auto',       total: 20, accepted: 20, createdBase: -175},
        { id: 6, title: 'Shelter Hands - Shelter Renovation Day',         mode: 'Validation', total: 21, accepted: 13, createdBase: -245},
        { id: 7, title: 'Silver Companions - Companionship Visits',       mode: 'Auto',       total: 24, accepted: 24, createdBase: -38 },
        { id: 8, title: 'River Guardians - River Cleanup and Monitoring', mode: 'Validation', total: 23, accepted: 16, createdBase: -65 },
        { id: 10, title: 'Open Shelves Library - Community Reading Hour', mode: 'Auto',      total: 12, accepted: 12, createdBase: -12 },
      ];

      var items = [];
      var nextId = 1;

      // John Doe is always the first Accepted registration for mission 2 (City Food Bank).
      // The profile page depends on this email being registered and Accepted for an ongoing mission.
      // Mission 2 createdBase = 25 (days from now before StartDate=45).
      items.push({
        Id: nextId++,
        Title: 'John Doe - City Food Bank - Weekend Meal Packing',
        MissionId: '2',
        MissionTitle: 'City Food Bank - Weekend Meal Packing',
        UserEmail: 'john.doe@example.com',
        UserName: 'John Doe',
        TransportNeeded: 'false',
        DietaryPreferences: ['Vegetarian', 'Nut allergy'],
        Notes: '',
        Status: 'Accepted',
        Created: isoDateTimeFromNow(25, 9),
      });

      for (var i = 0; i < missions.length; i++) {
        var mis = missions[i];
        // For mission id=2 (i=1), John Doe occupies slot j=0 -- start from j=1.
        var startJ = (mis.id === 2) ? 1 : 0;

        for (var j = startJ; j < mis.total; j++) {
          var fnIdx = (i * 10 + j) % firstNames.length;
          var lnIdx = (i * 7 + j * 3) % lastNames.length;
          var fn = firstNames[fnIdx];
          var ln = lastNames[lnIdx];
          var email = fn.toLowerCase() + '.' + ln.toLowerCase() + '@company.com';
          // Auto: all Accepted. Validation: first `accepted` slots are Accepted, rest Pending.
          var status = (mis.mode === 'Auto' || j < mis.accepted) ? 'Accepted' : 'Pending';

          items.push({
            Id: nextId++,
            Title: fn + ' ' + ln + ' - ' + mis.title,
            MissionId: String(mis.id),
            MissionTitle: mis.title,
            UserEmail: email,
            UserName: fn + ' ' + ln,
            TransportNeeded: transportCycle[j % transportCycle.length],
            DietaryPreferences: dietaryCycle[j % dietaryCycle.length],
            Notes: notesCycle[j % notesCycle.length],
            Status: status,
            // Spread registrations over a ~10-day window ending at createdBase, with
            // natural hour variation so they don't all appear at the same second.
            Created: isoDateTimeFromNow(mis.createdBase - (j % 10), 8 + (j % 10)),
          });
        }
      }

      return { items: items, fields: [], nextId: nextId };
    })(),

    // SiteContent is intentionally empty -- local dev shows defaults.
    // To test an override, run: SPInterceptor.store.lists.SiteContent.items.push({ Id: 1, Title: 'home.hero.title', Content: 'Your custom headline', Placement: '' })
    'SiteContent': { items: [], fields: [], nextId: 1 },

    // VolunteerHours: empty until hours are imported via the Hours import tool.
    // Populate manually via the console to test KPI fallback:
    //   SPInterceptor.store.lists.VolunteerHours.items.push({ Id: 1, Title: 'h1', MissionId: '5', UserEmail: 'alex.adams@company.com', Hours: '8', ActivityDate: '2026-02-01', ImportBatch: 'batch-1', Notes: '' })
    'VolunteerHours': { items: [], fields: [], nextId: 1 },
  },
};
