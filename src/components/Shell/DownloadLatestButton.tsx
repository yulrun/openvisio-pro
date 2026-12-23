import { useEffect, useState } from 'react';
import { Download } from 'lucide-react';

const DOWNLOAD_URL = 'https://github.com/yulrun/openvisio-pro/archive/refs/heads/main.zip';
const LATEST_COMMIT_API = 'https://api.github.com/repos/yulrun/openvisio-pro/commits/main';

interface CommitInfo {
  sha: string;
  date: string;
}

function launcherForPlatform(): string {
  const ua = typeof navigator === 'undefined' ? '' : navigator.userAgent;
  return /Windows/i.test(ua) ? 'visio.bat' : 'visio.sh';
}

export function DownloadLatestButton() {
  const [commit, setCommit] = useState<CommitInfo | null>(null);

  useEffect(() => {
    const controller = new AbortController();
    fetch(LATEST_COMMIT_API, { signal: controller.signal })
      .then((r) => (r.ok ? r.json() : null))
      .then((data: { sha?: string; commit?: { committer?: { date?: string } } } | null) => {
        const sha = data?.sha;
        const date = data?.commit?.committer?.date;
        if (sha && date) setCommit({ sha: sha.slice(0, 7), date });
      })
      .catch(() => {
        /* offline or rate-limited: tooltip falls back to static text */
      });
    return () => controller.abort();
  }, []);

  const launcher = launcherForPlatform();
  const version = commit
    ? ` Latest: ${commit.sha} (committed ${new Date(commit.date).toLocaleString()}).`
    : '';
  const title = `Download the latest main version (zip). Extract it and run ${launcher}.${version}`;

  return (
    <a
      href={DOWNLOAD_URL}
      title={title}
      aria-label="Download latest OpenVisio Pro"
      className="mb-0.5 flex h-5 items-center gap-1 rounded bg-white/15 px-2 text-[11px] font-medium text-white no-underline transition-colors hover:bg-white/25"
    >
      <Download className="h-3 w-3 shrink-0" />
      <span>Download</span>
      {commit && <span className="text-[10px] font-normal text-white/75">{commit.sha}</span>}
    </a>
  );
}
