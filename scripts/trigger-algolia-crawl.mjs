// Triggers the hosted Algolia DocSearch crawler after the docs are deployed,
// but only if the latest release is not in the search index yet.
import { execFileSync } from 'node:child_process';
import { setTimeout } from 'node:timers/promises';

const apiUrl = 'https://crawler.algolia.com/api/1';
// GitHub Pages can keep serving the previous docs for a moment after a deployment
const pagesDelayInSeconds = 60;

const {
  ALGOLIA_CRAWLER_USER_ID: userId,
  ALGOLIA_CRAWLER_API_KEY: apiKey,
  ALGOLIA_CRAWLER_ID: crawlerId
} = process.env;
const force = process.env.FORCE === 'true';

function git(...args) {
  return execFileSync('git', args, { encoding: 'utf-8' }).trim();
}

async function callCrawlerApi(method, path = '') {
  const response = await fetch(`${apiUrl}/crawlers/${encodeURIComponent(crawlerId)}${path}`, {
    method,
    headers: {
      authorization: `Basic ${Buffer.from(`${userId}:${apiKey}`).toString('base64')}`
    },
    signal: AbortSignal.timeout(30_000)
  });

  if (!response.ok) {
    throw new Error(`${method} /crawlers/{id}${path} failed with HTTP ${response.status}: ${await response.text()}`);
  }

  return response.json();
}

// Release tags point to a commit that can be days older than the release itself,
// so prefer the date on which the version was published to npm
async function getReleaseDate(tag) {
  const response = await fetch('https://registry.npmjs.org/@pnp/cli-microsoft365', { signal: AbortSignal.timeout(30_000) });

  if (!response.ok) {
    throw new Error(`Retrieving release dates from npm failed with HTTP ${response.status}`);
  }

  const { time } = await response.json();
  return time[tag.replace(/^v/, '')] ?? git('log', '-1', '--format=%cI', tag);
}

async function getSkipReason() {
  const crawler = await callCrawlerApi('GET');

  // Not to be confused with 'running', which tells if the crawler is active (not paused)
  if (crawler.reindexing) {
    return 'a crawl is already in progress.';
  }

  if (force) {
    console.log('Force is enabled, skipping the date check.');
    return;
  }

  const tag = git('describe', '--tags', '--abbrev=0');
  const releaseDate = await getReleaseDate(tag);
  const lastCrawlDate = crawler.lastReindexEndedAt;
  console.log(`Latest release: ${tag} (${releaseDate}). Last finished crawl: ${lastCrawlDate ?? 'never'}.`);

  if (lastCrawlDate && new Date(releaseDate) <= new Date(lastCrawlDate)) {
    return `the last crawl finished after ${tag} was released.`;
  }
}

const missing = Object.entries({
  ALGOLIA_CRAWLER_USER_ID: userId,
  ALGOLIA_CRAWLER_API_KEY: apiKey,
  ALGOLIA_CRAWLER_ID: crawlerId
}).filter(([, value]) => !value).map(([name]) => name);

if (missing.length > 0) {
  console.log(`::warning::Search crawl skipped: ${missing.join(', ')} not set.`);
  process.exit(0);
}

const skipReason = await getSkipReason();

if (skipReason) {
  console.log(`Search crawl skipped: ${skipReason}`);
}
else {
  console.log(`Waiting ${pagesDelayInSeconds} seconds for GitHub Pages to serve the new docs...`);
  await setTimeout(pagesDelayInSeconds * 1000);

  const { taskId } = await callCrawlerApi('POST', '/reindex');
  console.log(`Search crawl triggered. Task ID: ${taskId}`);
}
