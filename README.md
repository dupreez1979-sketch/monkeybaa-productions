# Monkey Baa productions timeline

Embedded on the Monkey Baa SharePoint home page (Work areas, Our productions, Handy links). Hosted on Netlify from the `site` folder.

## How the timeline updates
Every hour, `.github/workflows/sync.yml` runs `scripts/sync.mjs`. It reads folders under `Documents/Productions` whose **Folder type** is Production or Creative development, using their **Production**, **Production year** and **Production status** tags, and rewrites `site/data.js`. Netlify redeploys when it changes.

To add a production: create its folder in SharePoint and fill in those four fields in the folder's details pane. Untagged folders (workshops, seminars, presented work) never appear.

The sync uses the Entra app "Monkey Baa productions timeline sync" (read-only, this site only). Its client secret is the repository secret `MB_CLIENT_SECRET`. When the secret expires, create a new one in Entra and update that repository secret.

## Handy links
Edited in the SharePoint list **Handy links** (Title, Link, Category, Order, Show). The same hourly sync writes `site/links.js`. Categories set the colour: Room bookings (teal), Child safety (pink), Systems (yellow), Other (neutral).
