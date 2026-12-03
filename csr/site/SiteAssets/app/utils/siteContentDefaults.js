// Single source of truth for site content defaults and placements.
// No imports -- must be loadable by Node without external dependencies.
//
// Each entry carries:
//   text      - default value used when the SP list row is absent or blank
//   placement - human-readable location shown in the Homepage editor
//   label     - short editor-facing label for the field
//   kind      - 'text' | 'multiline' | 'image' | 'email' | 'url'
//   group     - logical section in the Homepage editor UI
//
// The seed generator (scripts/build-site-content-seed.mjs) only reads
// `text` and `placement`; the extra fields are ignored there.
// The runtime loader (utils/siteContent.js) only reads `text` for fallbacks
// and uses the key to validate lookups; it also ignores the extra fields.

export const SITE_CONTENT_LIST = 'SiteContent';

export const SITE_CONTENT = {
  // -------------------------------------------------------------------------
  // Banner band (full-width image under the navbar, before the hero)
  // -------------------------------------------------------------------------
  'home.banner.image': {
    text: '',
    placement: 'Home page > Top banner > Image file name in Team Documents/media (leaving blank hides the banner)',
    label: 'Banner image file',
    kind: 'image',
    group: 'Banner',
  },
  'home.banner.alt': {
    text: '',
    placement: 'Home page > Top banner > Image alt text (for accessibility)',
    label: 'Banner alt text',
    kind: 'text',
    group: 'Banner',
  },
  'home.banner.link': {
    text: '',
    placement: 'Home page > Top banner > Destination URL when the banner is clicked (leaving blank makes it non-clickable)',
    label: 'Banner link URL',
    kind: 'url',
    group: 'Banner',
  },
  // -------------------------------------------------------------------------
  // Hero band
  // -------------------------------------------------------------------------
  'home.hero.title': {
    text: 'Our people give their time to causes that matter',
    placement: 'Home page > Hero > Headline',
    label: 'Hero headline',
    kind: 'text',
    group: 'Hero',
  },
  'home.hero.subtitle': {
    text: 'Explore our volunteering program and join missions that create real change in communities.',
    placement: 'Home page > Hero > Text under the headline',
    label: 'Hero subtext',
    kind: 'multiline',
    group: 'Hero',
  },
  'home.hero.image': {
    text: '',
    placement: 'Home page > Hero > Image file name in Team Documents/media (leaving blank shows the default placeholder)',
    label: 'Hero image file',
    kind: 'image',
    group: 'Hero',
  },
  // -------------------------------------------------------------------------
  // About box (intro band) -- two title + body blocks
  // -------------------------------------------------------------------------
  'home.about.title1': {
    text: 'Give your time where it matters',
    placement: 'Home page > About the platform > Block 1 heading',
    label: 'About block 1 heading',
    kind: 'text',
    group: 'About box',
  },
  'home.about.body1': {
    text: 'This platform brings our people together with volunteering missions run by partner organisations across the communities we serve. Browse open missions, find a cause that matches your skills and your schedule, and lend your time where it makes a real difference.\n\nEvery mission explains what you will do, the skills involved, the time commitment, and how to take part. New opportunities are added regularly, so check back often or use the catalog to find the ones that fit you.',
    placement: 'Home page > About the platform > Block 1 body text (leave a blank line between paragraphs)',
    label: 'About block 1 body',
    kind: 'multiline',
    group: 'About box',
  },
  'home.about.title2': {
    text: 'How it works',
    placement: 'Home page > About the platform > Block 2 heading',
    label: 'About block 2 heading',
    kind: 'text',
    group: 'About box',
  },
  'home.about.body2': {
    text: 'Browse the missions catalog and find an opportunity that fits your interests and availability.\n\nRegister for a mission. Depending on the mission settings, your place may be confirmed immediately or subject to organiser approval.\n\nOnce confirmed, follow the mission details to get in touch with the organiser and prepare for the day.',
    placement: 'Home page > About the platform > Block 2 body text (leave a blank line between paragraphs)',
    label: 'About block 2 body',
    kind: 'multiline',
    group: 'About box',
  },
  'home.about.image': {
    text: '',
    placement: 'Home page > About the platform > Image file name in Team Documents/media (leaving blank shows the default placeholder)',
    label: 'About image file',
    kind: 'image',
    group: 'About box',
  },
  // -------------------------------------------------------------------------
  // Impact figures band
  // -------------------------------------------------------------------------
  'home.figures.title': {
    text: 'Volunteering at a glance',
    placement: 'Home page > Impact in figures > Heading',
    label: 'Figures heading',
    kind: 'text',
    group: 'Impact figures',
  },
  'home.figures.lead': {
    text: 'These numbers reflect the collective effort of our people and the organisations we partner with. They grow as new missions open and more colleagues choose to take part.',
    placement: 'Home page > Impact in figures > Text under the heading',
    label: 'Figures lead text',
    kind: 'multiline',
    group: 'Impact figures',
  },
  // -------------------------------------------------------------------------
  // Footer -- contact box
  // -------------------------------------------------------------------------
  'footer.contact.title': {
    text: 'Have questions?',
    placement: 'Footer > Contact box > Title',
    label: 'Contact box title',
    kind: 'text',
    group: 'Footer contact',
  },
  'footer.contact.text': {
    text: 'Our team is happy to help. Contact us:',
    placement: 'Footer > Contact box > Body text shown above the contact email link',
    label: 'Contact box body',
    kind: 'multiline',
    group: 'Footer contact',
  },
  'footer.contact.email': {
    text: 'volunteering@example.com',
    placement: 'Footer > Contact box > Contact email address (shown as a mailto link; leave blank to hide the link)',
    label: 'Contact email',
    kind: 'email',
    group: 'Footer contact',
  },
  // -------------------------------------------------------------------------
  // Footer -- program sign-off
  // -------------------------------------------------------------------------
  'footer.program.image': {
    text: '',
    placement: 'Footer > Program sign-off > Image file name inside Team Documents/media (upload the image first; leaving blank shows the program text instead)',
    label: 'Program image file',
    kind: 'image',
    group: 'Footer program',
  },
  'footer.program.text': {
    text: 'Volunteering Portal',
    placement: 'Footer > Program sign-off > Text shown when no program image is uploaded',
    label: 'Program text',
    kind: 'text',
    group: 'Footer program',
  },
};
