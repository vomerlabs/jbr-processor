# Deploying with Dokploy and Traefik

This is the operator guide for deploying JBR Workbook Processor through Dokploy.
Traefik terminates TLS and routes the public domain to a single internal gateway;
the backend and frontend are never exposed directly.

For a generic Docker Compose host, see the **Deployment** section in
[README.md](../README.md). For the feature test checklist, see
[UAT.md](UAT.md).

## Architecture and ports

```text
Internet
  └─ Dokploy Traefik (TLS / Let's Encrypt)
       └─ gateway :8527
            ├─ /api/*  → backend :8528
            └─ /*      → frontend :8529
```

| Component | Port | Exposure |
|---|---|---|
| `gateway` (nginx) | `8527` | Dokploy domain target; the only service Traefik routes to |
| `backend` (FastAPI) | `8528` | App-private Docker network only |
| `frontend` (Astro) | `8529` | App-private Docker network only |

The base `docker-compose.yml` publishes no host ports. Dokploy attaches the
`gateway` service to `dokploy-network` and adds Traefik labels when a domain is
configured. `docker-compose.local.yml` exists only for local/CI testing and is
not used by Dokploy.

## Prerequisites

- Dokploy installed, with Traefik enabled and HTTPS certificates working.
- DNS control for the deployment domain, for example `jbr.example.com`.
- A server with at least 2 vCPU, 8 GB RAM, and 20 GB free disk. The first image
  build installs LibreOffice and can take several minutes.
- Outbound network access during the build (Debian packages, PyPI, npm, Docker
  Hub). Runtime containers do not need external network access.
- No Python, Node.js, or LibreOffice installation is needed on the Dokploy
  host. The images pin Python 3.13, Node.js 24, LibreOffice 25.2, and the report
  fonts.
- The repository is pushed to GitHub (`vomerlabs/jbr-processor` or your fork)
  and the branch you intend to deploy is current.

Do not commit `.env`, reference workbooks, or generated job files. They are
already ignored by `.gitignore`.

## 1. Point DNS at the Dokploy server

Create an `A` record for the domain pointing to the Dokploy server's IPv4
address. Add an `AAAA` record only if the server has working IPv6. Wait for DNS
to resolve before requesting the certificate.

```bash
dig +short jbr.example.com
```

## 2. Create the Dokploy service

1. Create/open a project and an environment (for example `production`).
2. Add a **Docker Compose** service.
3. Configure the source:
   - Provider: GitHub.
   - Repository: this repository.
   - Branch: `main` (or your deployment branch).
   - Compose path: `docker-compose.yml`.
4. Choose **Docker Compose**, not **Stack**. Stack does not support the
   `build:` directives this repository needs.
5. Leave auto-deploy off for the first deployment, or enable it after the
   staging deployment is verified. Every redeploy restarts containers and
   invalidates in-flight jobs.

## 3. Add environment variables

Open the service's **Environment** tab and add the values from
[.env.compose.example](../.env.compose.example). At minimum:

```dotenv
JBR_FRONTEND_ORIGIN=https://jbr.example.com
JBR_REQUIRE_LIBREOFFICE=true
JBR_MAX_CONCURRENT_JOBS=1
```

The other limits can stay at the Compose defaults. See the table below.

Dokploy writes these values to `.env` in the Compose project directory. The
Compose file reads them through `${VAR:-default}` substitution. They are not
injected into containers automatically, which is why the Compose file lists
each variable explicitly.

| Variable | Production value | Notes |
|---|---|---|
| `JBR_FRONTEND_ORIGIN` | `https://jbr.example.com` | Public origin; same-origin routing is used, but set this correctly. |
| `JBR_REQUIRE_LIBREOFFICE` | `true` | Fail startup if `soffice` is missing. |
| `JBR_MAX_CONCURRENT_JOBS` | `1` | Serializes heavy work; raise only with enough RAM. |
| `JBR_JOB_TTL_HOURS` | `4` | Temporary file retention. |
| `JBR_MAX_UPLOAD_MB` | `25` | Per-file upload limit. |
| `JBR_MAX_TOTAL_UPLOAD_MB` | `100` | Combined upload limit. |
| `JBR_MAX_MERGE_FILES` | `6` | Files per merged upload. |
| `JBR_LO_TIMEOUT_SECONDS` | `300` | LibreOffice timeout. |
| `JBR_LOG_LEVEL` | `INFO` | JSON logs to stdout. |
| `BACKEND_MEMORY` | `4g` | Compose memory limit for the backend. |
| `BACKEND_CPUS` | `2` | Compose CPU limit for the backend. |

Do **not** set `JBR_TEMP_ROOT`; Compose fixes it to `/data/jobs`, the
`jbr-data` volume.

## 4. Add the domain

In the service's **Domains** tab, add:

| Field | Value |
|---|---|
| Service | `gateway` |
| Host | `jbr.example.com` |
| Path | `/` |
| Internal Path | leave empty |
| Strip Path | off |
| Container Port | `8527` |
| HTTPS | on |
| Certificate Provider | Let's Encrypt (or your Dokploy default) |

Use the `gateway` service, not `backend` or `frontend`. Only `gateway` listens
on the domain-facing port.

Dokploy supports domains for Docker Compose by injecting Traefik labels and the
`dokploy-network` at deploy time. Domain changes on Compose services require a
redeploy; they are not hot-reloaded. See
[Dokploy Compose domains](https://docs.dokploy.com/docs/core/docker-compose/domains)
and [Dokploy domains](https://docs.dokploy.com/docs/core/domains).

If you use Dokploy's Isolated Deployments feature, verify in **Preview Compose**
that `gateway` is attached to the same network as Traefik and to `internal`.
The standard (non-isolated) deployment is recommended for this stack.

## 5. Preview and deploy

1. Click **Preview Compose**.
2. Confirm:
   - Traefik labels are attached to `gateway`.
   - `dokploy-network` is attached to `gateway`.
   - The load-balancer port is `8527`.
   - `backend` and `frontend` remain on the app-private `internal` network.
3. Click **Deploy**.
4. Watch the build logs. The first backend build installs LibreOffice and is
   the slowest step.

If the build fails from memory pressure, add swap or use a Dokploy build server,
then redeploy.

## 6. Verify

From a machine that can reach the domain:

```bash
curl -fsS https://jbr.example.com/api/v1/health
```

The JSON must report:

- `"status": "ok"`
- `"libreoffice_available": true`
- `"temp_root_writable": true`

Then open `https://jbr.example.com/` and confirm the upload page loads.

Run the end-to-end smoke test with a non-production test workbook:

```bash
scripts/smoke_api.sh https://jbr.example.com /path/to/test-workbook.xlsx
```

The script uploads, inspects, previews, processes, and downloads a filtered
workbook. It prints the job ID and download path. For a real acceptance run,
use the checklist in [UAT.md](UAT.md).

In Dokploy, check each service's status and logs. The backend healthcheck
requires LibreOffice and a writable `/data/jobs` volume; the gateway waits for
the backend and frontend to become healthy.

## 7. Operations

### Logs

Use the Dokploy service log viewer, or the Docker dashboard. The backend writes
structured JSON logs with `timestamp`, `event`, `job_id`, `phase`,
`duration_ms`, and memory fields. Cell values and filesystem paths are not
logged.

### Update

1. Merge or push to the deployment branch.
2. Click **Deploy** in Dokploy (or let auto-deploy run).
3. Wait for health.
4. Re-run the health check and a smoke test.

Every redeploy restarts the backend. In-memory job metadata is lost, so existing
job URLs return 404. The `jbr-data` volume survives, and the backend sweeps
orphaned job directories at startup.

### Roll back

Redeploy the previous commit/branch through Dokploy. The volume persists, but
jobs from the newer deployment are invalid. Do not expect in-flight work to
survive a rollback.

### Volume and disk

The `jbr-data` volume stores temporary uploads, merged sources, and outputs.
Jobs expire after `JBR_JOB_TTL_HOURS` (4 hours by default). There is no database
and no backup requirement; download any output you need before expiry.

Check disk usage on the Dokploy host:

```bash
docker system df
```

Do not delete the service or its volume while a job is running. Deleting the
volume is safe only when no jobs are needed.

### Restart behavior

- Restarting or redeploying the backend invalidates all jobs.
- The startup sweep removes stale job directories and stale LibreOffice profiles.
- Clients should upload again after a restart.
- Do not run multiple backend replicas. The job store and orphan sweep assume a
  single process.

## 8. Troubleshooting

| Symptom | Check |
|---|---|
| Traefik returns 404 | Domain added to the wrong service; Container Port not `8527`; domain added but not redeployed. Check Preview Compose and Traefik logs. |
| Preview Compose shows labels on `backend`/`frontend` | Delete the domain and re-add it with `gateway` selected. Dokploy must attach the Traefik router to the gateway container. |
| 502 Bad Gateway | `gateway` cannot reach `backend`/`frontend`. Check service health and the shared `internal` network. |
| Certificate stays pending | DNS does not point at the server; ports 80/443 are blocked; Cloudflare proxy interferes with HTTP-01. Use DNS-only during issuance or DNS-01. |
| Build fails or is killed | The LibreOffice image build needs memory/disk. Add swap or use a build server. |
| Container unhealthy | `docker compose logs backend`; check `soffice --version` inside the container and `/data/jobs` permissions. |
| Volume permission denied | `/data/jobs` must be writable by uid `10001`. Recreate the volume, or fix ownership from a one-off container. |
| Upload returns 413 | A proxy or Cloudflare body limit is below the configured upload total. Raise it above `JBR_MAX_TOTAL_UPLOAD_MB`; the internal gateway already allows 128 MB. |
| Upload/process times out | A Dokploy/Traefik or Cloudflare timeout is too short. The internal gateway uses 600-second read/send timeouts. |
| Job not found | The backend restarted or the job expired. Upload again. |
| Processing fails at LibreOffice | Check the backend log for `LibreOffice recalculation` and the container's `soffice` installation. Retry once; if it persists, treat it as a release blocker. |
| Out of memory | Increase `BACKEND_MEMORY` and host RAM, keep `JBR_MAX_CONCURRENT_JOBS=1`, and avoid concurrent uploads. |

## 9. Security checklist

- Traefik/Dokploy handles TLS. Do not expose `8527` directly to the internet
  except through the configured domain.
- Never publish `8528` or `8529`.
- The app has no built-in authentication. Protect the domain with VPN/SSO or a
  Traefik authentication middleware before production use.
- Backend and frontend containers run as non-root with dropped capabilities and
  `no-new-privileges`; the app network is private and blocks egress.
- Uploaded workbooks are sensitive. They live only in the `jbr-data` volume and
  expire with the job. Do not enable debug logging that includes cell values.
- Do not commit `.env`, reference workbooks, or downloaded outputs.
- Keep Dokploy, Traefik, and the base images updated. Rebuild after dependency
  updates.

## 10. Local preflight before deploying

The same Compose stack can be built locally. This catches Dockerfile, Compose,
and environment mistakes before a Dokploy deployment.

```bash
cp .env.compose.example .env
# For local use, set JBR_FRONTEND_ORIGIN=http://localhost:8527
docker compose -f docker-compose.yml -f docker-compose.local.yml up -d --build
curl -fsS http://127.0.0.1:8527/api/v1/health
scripts/smoke_api.sh http://127.0.0.1:8527 /path/to/test-workbook.xlsx
```

The local override publishes the gateway on `127.0.0.1:8527`; Dokploy does not
use that override.

## References

- [Dokploy: Docker Compose](https://docs.dokploy.com/docs/core/docker-compose)
- [Dokploy: Docker Compose domains](https://docs.dokploy.com/docs/core/docker-compose/domains)
- [Dokploy: Domains](https://docs.dokploy.com/docs/core/domains)
- [Dokploy: Environment variables](https://docs.dokploy.com/docs/core/variables)
