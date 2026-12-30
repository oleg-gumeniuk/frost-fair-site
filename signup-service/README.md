# The Steam sign-up

The form on frostfair.olmibytes.se posts to `frost-fair-signup.netlify.app`, a small Netlify site that only keeps the addresses. This folder is its source.

- Read or download the list: Netlify, project `frost-fair-signup`, Forms, `steam-news`. Look in the spam list too.
- The form in `site/index.html` is what Netlify reads when the site is published. The field names must be the same there and in the website's `index.html`.
- `site/_headers` lets the website read the answer, so a visitor sees whether it worked. If the website moves to another address, change it there.
- Publishing this folder is done by hand, and only when it changes. Merging to main does not publish it.
