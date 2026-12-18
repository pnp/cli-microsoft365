// Triggers the hosted Algolia DocSearch crawler after the docs are deployed,
// but only if the search index has no records for the latest release yet.
import { execFileSync } from 'node:child_process';
import { setTimeout } from 'node:timers/promises';

const crawlerApiUrl = 'https://crawler.algolia.com/api/1';
// Public search-only settings, the same as in docs/docusaurus.config.ts
const search = {
  appId: 'YIG8WGD5U1',
  apiKey: '018d6fd75ad721a096ca38a1599d43a7',
  indexName: 'cli-microsoft365'
};
// GitHub Pages can keep serving the previous docs for a moment after a deployment
const pagesDelayInSeconds = 60;

const {
  ALGOLIA_CRAWLER_USER_ID: userId,
  ALGOLIA_CRAWLER_API_KEY: apiKey,
  ALGOLIA_CRAWLER_ID: crawlerId
} = process.env;
const force = process.env.FORCE === 'true';

async function fetchJson(url, options, description) {
  const response = await fetch(url, { ...options, signal: AbortSignal.timeout(30_000) });

  if (!response.ok) {
    throw new Error(`${description} failed with HTTP ${response.status}: ${await response.text()}`);
  }

  return response.json();
}

function callCrawlerApi(method, path = '') {
  return fetchJson(`${crawlerApiUrl}/crawlers/${encodeURIComponent(crawlerId)}${path}`, {
    method,
    headers: {
      authorization: `Basic ${Buffer.from(`${userId}:${apiKey}`).toString('base64')}`
    }
  }, `${method} /crawlers/{id}${path}`);
}

// Docusaurus tags each page with the docs version, which search filters on
async function countIndexedRecords(version) {
  const { nbHits } = await fetchJson(`https://${search.appId}-dsn.algolia.net/1/indexes/${search.indexName}/query`, {
    method: 'POST',
    headers: {
      'x-algolia-application-id': search.appId,
      'x-algolia-api-key': search.apiKey
    },
    body: JSON.stringify({ query: '', hitsPerPage: 0, facetFilters: [`docusaurus_tag:docs-default-${version}`] })
  }, 'Searching the index');

  return nbHits;
}

async function getSkipReason() {
  const crawler = await callCrawlerApi('GET');

  // Not to be confused with 'running', which tells if the crawler is active (not paused)
  if (crawler.reindexing) {
    return 'a crawl is already in progress.';
  }

  if (force) {
    console.log('Force is enabled, skipping the index check.');
    return;
  }

  // The stable docs are a snapshot of the latest tag
  const tag = execFileSync('git', ['describe', '--tags', '--abbrev=0'], { encoding: 'utf-8' }).trim();
  const records = await countIndexedRecords(tag);
  console.log(`Search index has ${records} records for ${tag}.`);

  if (records > 0) {
    return `${tag} is already in the search index.`;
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
