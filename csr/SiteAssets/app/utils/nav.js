import { Container, Image, LinkButton, Text, resolvePath } from '../libs/nofbiz/nofbiz.base.js';
import { isAdmin } from './auth.js';

/**
 * Returns the page-level sticky navbar.
 *
 * Structure: a floating card (max-width --content-maxw) with two rows:
 *   Row 1 (60px, --surface-card, top corners): logo + divider + wordmark (left),
 *                                               user initials chip (right).
 *   Row 2 (52px, slightly darker, bottom corners): page links centered.
 *
 * Nav link order: Volunteering Portal (home), My Profile, Missions, Admin (admins only).
 *
 * @param {object} user - Initialized CurrentUser instance.
 * @param {string} activePath - Active route key: '' | 'profile' | 'missions' | 'admin'.
 * @returns {Container}
 */
export function buildNavbar(user, activePath) {
  const displayName = user.get('displayName') || '';

  // Build initials from the display name (up to two words).
  const rawParts = displayName.trim().split(/\s+/).filter(Boolean);
  let initials = '?';
  if (rawParts.length === 1) {
    initials = rawParts[0].charAt(0).toUpperCase();
  } else if (rawParts.length >= 2) {
    initials = (rawParts[0].charAt(0) + rawParts[rawParts.length - 1].charAt(0)).toUpperCase();
  }

  // --- Row 1: brand + user chip ---

  const logo = new Image(resolvePath('@/media/logo.svg'), {
    class: 'app-nav__logo',
    alt: 'Volunteering Portal logo',
  });

  const divider = new Container([], { class: 'app-nav__brand-divider' });

  const wordmark = new Text('Volunteering Portal', {
    type: 'span',
    class: 'app-nav__wordmark',
  });

  const brand = new Container([logo, divider, wordmark], { class: 'app-nav__brand' });

  const initialsCircle = new Container(
    [new Text(initials, { type: 'span', class: 'app-nav__user-initials' })],
    { class: 'app-nav__user-circle' },
  );

  const userNameText = new Text(displayName, {
    type: 'span',
    class: 'app-nav__user-name',
  });

  const userChip = new LinkButton(
    [initialsCircle, userNameText],
    'profile',
    { class: 'app-nav__user-chip' },
  );

  const row1 = new Container([brand, userChip], { class: 'app-nav__row1' });

  // --- Row 2: centered nav links ---

  const navLink = (label, path, activeKey = path) =>
    new LinkButton(label, path, {
      class: `app-nav__link${activePath === activeKey ? ' app-nav__link--active' : ''}`,
    });

  const navLinks = [
    navLink('Volunteering Portal', '/', ''),
    navLink('My Profile', 'profile'),
    navLink('Missions', 'missions'),
  ];

  if (isAdmin(user)) {
    navLinks.push(navLink('Admin', 'admin'));
  }

  const links = new Container(navLinks, { class: 'app-nav__links' });
  const row2 = new Container([links], { class: 'app-nav__row2' });

  // --- Assemble ---

  const card = new Container([row1, row2], { class: 'app-nav__card' });

  return new Container([card], { as: 'nav', class: 'app-nav' });
}
