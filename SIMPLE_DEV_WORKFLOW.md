# Simple Dev Workflow (/dev URL)

## Airport registration

The Dispatch airport form records official runway information, not measured
conditions or operational approval. Choose a land surface category explicitly:
firm, smooth gravel can be Firm Turf; irregular gravel can be Rough. Water
runways do not require a land category. The runway survey and supervisor
workflow remain responsible for actual conditions and approval. Coordinates
can be entered as decimal latitude/longitude, DDM or DMS with hemispheres, or
as a supported Google Maps link; review the interpreted coordinates before saving.

Run the local registration tests with `node --test scripts/test-airport-registration.js`.
The optional mocked Edge browser test is `python scripts/test-airport-registration-browser.py`.
These tests do not access the live spreadsheet.

Use this for normal development.

1. Open your Apps Script web app **/dev** URL in the browser.
2. Make code changes locally.
3. Push changes:

```bash
npm run dev:push
```

4. Hard refresh browser:

```text
Cmd+Shift+R
```

The `npm run dev:webapp` helper opens the current `@HEAD` deployment with the supported clasp command.

5. Test. Repeat.

## Helpful Commands

- Push + reminder message:

```bash
npm run dev:loop
```

- Open web app page from terminal:

```bash
npm run dev:webapp
```

## Release Commands (only when publishing /exec)

- List deployments:

```bash
npm run release:list
```

- Create a new version:

```bash
npm run release:version
```

Legacy release script is still available:

```bash
npm run release:deploy:legacy
```

## Offline sync development spreadsheet

### Reference-data review build

The prepared reference-data builds are `flightdeck-2027.01.01.2`,
`flightdeck-shell-v29` and `offline-api-2027.01.01.2`. A verified package can
contain no scheduled missions; reference completeness and mission-specific
checks remain separate. The export reads aircraft and crew references without
filtering them by scheduled missions. It includes aircraft records, stations,
CG envelopes, airport records, performance tables and pilot authorizations.
Missing required references are reported rather than silently treated as
ready. A reference-only refresh reconciles confirmed scheduled cancellations
without removing or rebinding unrelated queued operations.

Offline Flight retains the existing pilot acknowledgements. The previous creation
endpoint is retired and does not create new Dispatch records; uncommitted legacy
creation requests require manual review, while matching committed receipts remain
verifiable. The PWA stores newly created Offline Flight operations locally
and submits one immutable completed-flight operation after debrief, only to a
backend advertising the required capability. Do not use this review build for
operational Offline Flights: downstream effects remain pending and historical
W&B/performance are not independently recalculated at submission. Scheduled-flight approval
and aircraft checks are unchanged. A new local flight initializes W&B and
performance from cached aircraft, station, envelope, airport and performance
references. W&B is blocked if required aircraft or crew data is missing or
if saved flight configuration differs from the current references; no estimated
station arms or aircraft weights are substituted. The online W&B initializer
uses the aircraft's `BURN_LPH` when `FUEL_BURN_PER_HOUR` is absent.
If no separate copilot station is defined, the explicitly recorded front-seat
station is shared with the copilot seat, as in the online initializer; a
present but invalid separate copilot station is not silently replaced.

### Completed offline flight submission (review only)

`pwaOfflineSyncAPI('submitCompletedOfflineFlight', [operation])` and the HTTP
sync action of the same name accept the operation below. Synchronization must
be enabled, and `actorKey` must bind the active staff account to the configured
development spreadsheet. The actor must be registered and named in the crew.
The OFL ID may have a lowercase 32-hex UUID suffix or a legacy five-digit
suffix; its date must match the mission date. Submit only after debrief.

```js
{
  id: 'outbox_<uuid>',
  method: 'submitCompletedOfflineFlight',
  actorKey: '<actorKey from the downloaded package or flightSyncReady>',
  flightLegId: 'OFL261220-<32 lowercase hex digits>-01',
  queuedAt: '2026-12-20T14:00:00.000Z',
  args: [{
    mission: {
      date: '2026-12-20', acft: 'PT-TEST', pilot: 'Pilot Name',
      copilot: '', route: ['SBGR', 'SBRJ']
      // Include the remaining original mission and training metadata here.
    },
    acknowledgements: { license: true, duty: true, runwayAuthorization: true },
    briefing: {
      flightLegId: '<same flightLegId>', date: '2026-12-20', acft: 'PT-TEST',
      pilot: 'Pilot Name', from: 'SBGR', to: 'SBRJ', startTach: 410,
      fuelTotal: 118, actualLoadJSON: '<original briefing JSON>'
    },
    wb: {
      flightId: '<same flightLegId>', isSafe: true, grossWeight: 950,
      cgPosition: 2.2, items: [],
      crew: { pic: 'Pilot Name', copilot: '', members: [
        { name: 'Pilot Name', role: 'PIC' }
      ] },
      seats: { pilot: { status: 'installed', passenger: {
        name: 'Pilot Name', actualWeight: 82, verified: true
      } } }
    },
    performance: {
      flightId: '<same flightLegId>',
      lastPerformanceResult: { success: true, blocking: false,
        takeoffRollM: 420, landingRollM: 350 }
    },
    release: {
      flightLegId: '<same flightLegId>', riskTotal: 7,
      runwaySnapshot: { runwayIdent: '09', takeoffRollM: 420 },
      wbSnapshot: { weightKg: 950, cgIn: 2.2 }
    },
    takeoffRoll: { capturedAt: '2026-12-20T12:05:00.000Z', distanceAtVrM: 390 },
    events: {
      brakesRelease: '12:00', airborne: '12:05', landed: '12:55',
      brakesApplied: '13:00', debriefAt: '2026-12-20T13:30:00.000Z'
    },
    arrival: { flightLegId: '<same flightLegId>', riskTotal: 9,
      arrivalJson: { savedAt: '2026-12-20T13:00:00.000Z', runwayIdent: '27' } },
    debrief: {
      flightLegId: '<same flightLegId>', endTach: 411, fuelEnd: 78,
      fuelUsed: 40, numLdgs: 1,
      landingLog: [{ timeZ: '12:55', icao: 'SBRJ', type: 'FULL' }]
      // Include the original discrepancies and training debrief if applicable.
    }
  }]
}
```

Send the full original briefing, W&B, performance, arrival, and debrief
objects, including fields omitted from the example. Recorded event values may
instead all be full UTC ISO timestamps; do not mix the formats. Existing
`HH:mm` values remain unchanged and no dates or seconds are invented for them.
The debrief timestamp must always be UTC ISO. Aircraft must be uniquely
registered, the crew and recorded verified seating must match, and recorded
W&B/performance must be nonblocking. This checks submitted evidence but does
not independently recalculate historical W&B or performance from an immutable
reference snapshot; that validation remains unimplemented.

Release and arrival risk totals populate their respective log columns. Release
runway and W&B snapshots populate the report-compatible load fields; the
original snapshots and arrival JSON are also retained. The optional takeoff
roll is the recorded Tab 6 measurement, not the calculated Tab 4 roll; when
absent the actual-roll column remains empty. The OAuth `flightSyncReady`
response advertises `capabilities.completedOfflineFlight: 1`; callers must
require this capability before submitting.

The endpoint atomically appends one `LOG_Flights` row and a receipt; it never
reads or modifies Dispatch. The original submitted fields and event evidence
are retained in `Actual_Load_JSON`. An identical retry (or
`reconcileFlightSyncOperation`) verifies the receipt and flight row and returns
`persisted` with `duplicate: true`. `retry` means the outcome is uncertain:
resend the **identical** operation. A changed operation or an already-used
flight identity returns `conflict`; invalid evidence returns `rejected`.

All downstream effects remain explicitly `pending` in a `NEEDS_REVIEW` receipt.
No tach, duty, maintenance, fuel, training, financial, reporting or
notification effects are performed, and the existing effect-reconciliation
endpoint does not process these submissions. Preserve them for future review.
Legacy OFL creation and flight operations are not automatically converted.
The PWA retains the verified submission receipt and local source operations.
The backend rejects a submission or resulting load JSON over 49,000 characters;
the PWA preserves rejected submissions and their original local evidence for
review. Retained source operations also consume device storage.

### Independent data-entry tool synchronization

The review backend exposes `applyToolSyncOperation` and
`reconcileToolSyncOperation` through the existing authenticated Execution API.
Set the script property `ENABLE_OFFLINE_TOOL_SYNC` to `1` only when tool writes
are explicitly approved. The property is disabled by default and independent of
`ENABLE_OFFLINE_FLIGHT_SYNC`. The configured development spreadsheet must have
the existing `OFFLINE_SYNC_REVIEW` receipt ledger and Sheets API access.

Waypoint, water-runway and passenger operations are stored in the separate
`mba_tool_sync_v1` local queue, bound to the authenticated spreadsheet and
account. The PWA sends the original operation automatically after authentication
when the backend advertises the tool capability and enables its switch. It
retains a verified receipt after an atomic spreadsheet batch. Conflicts and
uncertain outcomes remain on the device; old entries in the flight outbox are
not converted or replayed. The tool queue and receipt history consume local
storage and must not be cleared while records need review.
Use one PWA tab at a time for tool entry and synchronization: the localStorage
queue does not coordinate concurrent read-modify-write operations across tabs.
The older `build_offline.py` generator does not include the current PWA OAuth
and tool-queue architecture; use the reviewed PWA repository, not that legacy
output, for this functionality.

The Tab 1 reference package includes the complete passenger spreadsheet,
including identification numbers, contact details and other personal data,
even when no missions are scheduled. This is intentionally broader than the
flight dropdown. The package and queued registrations remain on the device;
account binding prevents normal cross-account replay and selection but does not
encrypt local storage or protect against someone with access to the browser
profile. Use an appropriately managed device and comply with applicable LGPD
retention, access and removal requirements. A passenger registration is
available locally while pending, failed or under review, and is marked
accordingly. Completed offline flights referencing it wait for its verified
receipt. Legacy outbox entries are not converted. Existing flight manifests
identify passengers by name and cannot accommodate two passengers with the
same name on one flight; matching names alone are not considered duplicate
registrations. Missing or invalid weights are not replaced with estimates,
and W&B weight verification remains required.

When no ICAO is supplied for a water runway, the existing `W-` name convention
is also used as its internal airport lookup code. A code collision with a
different recorded location is rejected for review. Runway designators are
explicit; no reciprocal direction is inferred by this tool.
The water survey's registration panel uses this same queue and stores the
registration operation ID in its local draft. Pending, verified, and
conflicted registrations are distinguished locally; none implies operational
approval. Local registration and its survey draft are separate writes, so
after a storage failure select the preserved registration again before
continuing.

#### Runway survey synchronization API

The backend advertises `capabilities.toolRunwaySurvey: 1` from
`flightSyncReady`. This is a backend contract only: the current reviewed PWA
does not yet enqueue survey submissions through this API. With
`ENABLE_OFFLINE_TOOL_SYNC=1`, call `pwaOfflineSyncAPI` with action
`applyToolSyncOperation` and a one-element arguments array containing a
`submitRunwaySurvey` operation. The actor key comes from the authenticated
`flightSyncReady` response, not from a different account or spreadsheet. The
staff name and email in the staging row are resolved from that account; a
missing or ambiguous staff identity is rejected. No mission or Dispatch
record is required.

Example (placeholders must be replaced with actual values; `registrationOperation`
is omitted here because the example is an existing unmarked reference):

```json
{
  "action": "applyToolSyncOperation",
  "args": [{
    "id": "tool_survey_example_0001",
    "method": "submitRunwaySurvey",
    "args": [{
      "icao": "SBXX",
      "rwyIdent": "09",
      "features": [],
      "survey": {
        "mode": "WATER_STRAIGHT",
        "perimeterTrace": [{"lat": -3.1, "lon": -60.1, "ts": 1798804800000}]
      },
      "official": {},
      "captureSummary": {},
      "deviceInfo": {"submittedAt": "2027-01-01T12:00:00.000Z"}
    }],
    "flightLegId": "",
    "actorKey": "<actorKey from flightSyncReady>",
    "queuedAt": "2027-01-01T12:00:00.000Z"
  }]
}
```

An accepted operation returns, for example,
`{"status":"persisted","operationId":"tool_survey_example_0001","revision":"tool:<digest>","duplicate":false,"submissionDisposition":"submitted-for-supervisor-review"}`.
The disposition describes the submission, not the current review state.
The row is initially `PENDING`; supervisor review and publication remain
separate. Neither the survey nor its receipt updates runway performance data.
Use `reconcileToolSyncOperation` with the identical operation to verify a
receipt after a lost response. An identical retry is safe and returns
`duplicate: true`; changing the request under the same ID is a `conflict`.
Creating a second operation ID creates a separate survey: clients must retain
and reuse the original operation until its receipt has been verified.

For water runway rows created by synchronized registration, each newly created
direction records the registration operation ID in `KNOWN_FEATURES`. A
survey based on a pending local registration must include the **entire original**
`addWaterRunwayToDatabase` operation as `args[0].registrationOperation`. Its
committed receipt, submitting account, spreadsheet, location and selected
direction must match. The client must retain this dependency until the
registration is verified; supplying an invalid or mismatched operation is a
conflict, even when a server runway already exists.

An authorized pilot surveying a committed server runway need not possess the
registering pilot's private operation. Without an explicit dependency the
backend checks the unique canonical airport row and, when marked, its stored
water-runway provenance, direction and unique registration receipt in the same
spreadsheet. The receipt and runway rows were created in the same atomic batch;
this relies on the integrity of the server spreadsheet and ledger, not on a
client claim. The receipt fingerprint alone does not reconstruct the original
registration payload. Missing server rows or receipts return
`waiting-for-registration`; malformed, ambiguous or inconsistent evidence
returns `conflict`. Existing unmarked runway rows do not require a receipt.
Historical test rows are not migrated. Do not remove provenance markers from
registered rows. A survey registration does not imply operational approval.

The configured spreadsheet must have `DB_Airports` with ICAO, runway,
infrastructure and `KNOWN_FEATURES` columns, a provisioned
`RUNWAY_WALKTHROUGH_LOG` with all existing survey columns, and the
`OFFLINE_SYNC_REVIEW` ledger. The survey row and receipt are appended in one
Sheets batch. The complete payload is retained as `_originalSubmission` in
`SURVEY_JSON`, including original capture timestamps; oversized spreadsheet
cells are rejected. A populated photo-related field is rejected, not stripped:
retain those drafts until photo synchronization is implemented. `retry` means
the batch outcome is uncertain; preserve the operation and reconcile or retry
identically. `rejected` indicates invalid input, disabled writes, unavailable
schema, unsupported photos, or an unresolvable staff identity. `not-found`
from reconciliation means there is no committed receipt.

### Internal survey photo Drive primitive

`Backend_SurveyPhotos.js` supplies an internal, unconnected Drive primitive; it
does not add an endpoint, receipt, authorization policy or automatic upload.
The future caller must validate the photo and association, authenticate the
account, resolve and authorize the destination folder, and durably reserve the
returned Drive ID **and immutable expected metadata** before attempting create.
Never allocate another ID for the same operation. Allocation alone is not a
durable reservation, and this module does not write spreadsheet receipts.

- `_surveyPhotoAllocateDriveId_()` returns `{status:'allocated', fileId}` or
  `{status:'unavailable', error}` using Drive v3 `files.generateIds`.
- `_surveyPhotoLookupDriveFile_(expected)` accepts `{fileId, folderId, mimeType,
  size, sha256}`, where size is a positive integer in bytes and sha256 is
  lowercase hexadecimal. It returns `verified` with the same metadata and
  optional `url` only if Drive reports the exact ID, single parent, MIME type,
  size and SHA-256, and the file is not trashed. Mismatches return `conflict`;
  a missing Drive checksum returns `retry`; invalid metadata returns `invalid`.
- `_surveyPhotoCreateDriveFile_(expected, fileName, bytes)` accepts a validated
  image MIME type, filename and byte array. It checks size and checksum, looks
  up the reserved ID, then performs a multipart creation with that same ID.
  An existing matching file returns `verified` without another create. After a
  successful or uncertain create, the reserved ID must be verified;
  `retry` means preserve the operation and reconcile the same ID. It never
  allocates an ID. A deterministic create rejection returns `unavailable`;
  a mismatched existing file returns `conflict` and must be reviewed.

`not-found` means Drive returned HTTP 404, **not proof of absence**: Drive can
also hide an inaccessible file with 404. Other service, authorization, network,
or malformed-response failures return `unavailable`. The caller must not treat a
404 as permission to allocate a replacement or to declare a prior receipt
invalid. A retry of create uses only the same reserved ID; Drive rejects
duplicate creation of that ID. A `verified` result is a verified Drive file,
not a committed upload receipt or a submitted or approved survey.

The primitive uses `ScriptApp.getOAuthToken()` and `UrlFetchApp` with Drive v3
REST directly; it does not require the Apps Script advanced Drive service.
Before a future deployment, verify the linked Google Cloud project has the Drive
API enabled, the executing identity has access to the destination and file, and
the actual authorized script scopes include Drive access sufficient for the
existing folders (normally `https://www.googleapis.com/auth/drive`) and
`https://www.googleapis.com/auth/script.external_request`. Existing `DriveApp`
and `UrlFetchApp` usage may already imply these scopes, but the deployed
project's scopes and consent have not been checked here. Enabling the API,
granting scopes, consent or changing deployment configuration requires separate
review and approval; no manifest or permissions were changed. Verify Drive
checksum availability for the supported binary formats in a separately
authorized environment. Local tests use mocked services only.

### Offline inclinometer and manuals

The PWA includes the standalone inclinometer in its application shell; it does
not require a mission, Google sign-in, or a previous online opening. Camera and
motion access still require device support, HTTPS, permission and a user tap.
Runway slopes are returned as percentages; angle fields receive degrees. Test
actual camera, motion permission, calibration and readings on the target iPad.

Manuals use the existing Google authorization and the authenticated
`getOfflineManualsMetadata` read, independently of mission packages and both
write queues. The metadata is read from the bound spreadsheet without changing
its schema. Files are fetched directly from Drive with the signed-in user's
existing access; files are not made public. Google Docs, Sheets and Slides are
exported as PDFs. Other Google-native formats and active HTML/SVG are rejected.
Metadata, binary file size, file version, content type, PDF markers and
available Drive SHA-256 checksums are checked before an IndexedDB transaction
replaces a previous download. A local SHA-256 is rechecked before opening a PDF
or saving another file type; non-PDF binaries require a Drive SHA-256 checksum.
Failed refreshes leave previous files intact; changed sheet metadata or the
latest observed Drive version marks them outdated. Refresh to discover changes or revoked
Drive access; access cannot be revalidated while offline.

The cache is partitioned by authenticated account/spreadsheet binding. After an
offline restart it uses the last authenticated account on the device, as
approved for this workflow; anyone with access to that browser profile can
read those cached PDFs. Protect the device and browser profile accordingly.
Browser storage is not a backup and can be evicted, especially on iPad Safari;
the PWA requests persistent storage and warns if it cannot be confirmed.
Application updates do not clear this separate IndexedDB database.

`build_offline.py` is a legacy generator, not the current authenticated PWA
build. It is restricted to its own backend directory and rejects redirected
output or an existing PWA/Git worktree; never publish its output over the PWA
review repository.

### Retired offline flight creation API

`pwaOfflineSyncAPI('createOfflineFlight', [operation])` no longer creates a
Dispatch row. An identical previously committed request can still return its
verified receipt; a request without a receipt returns `review_required` and must
be preserved. The historical operation format is:

```js
{
  id: 'outbox_<uuid>',
  method: 'createOfflineFlight',
  actorKey: '<actorKey from the downloaded package or flightSyncReady>',
  flightLegId: 'OFL261220-<32 hex UUID digits>-01',
  queuedAt: '2026-12-20T14:00:00.000Z',
  args: [{
    acknowledgements: { license: true, duty: true, runwayAuthorization: true },
    mission: {
      date: '2026-12-20', time: '08:00', acft: 'PT-TEST',
      pilot: 'Pilot Name', copilot: '', type: 'Offline Flight',
      notes: '[OFFLINE FLIGHT]',
      legs: [{ flightLegId: 'OFL261220-<32 hex UUID digits>-01',
        from: 'SBGR', to: 'SBRJ', time: 1, route: 'SBGR,SBRJ',
        waypoints: ['SBGR', 'SBRJ'], pax: [] }]
    }
  }]
}
```

The existing five-digit OFL suffix is also accepted, but new PWA flights use a
UUID. The mission and leg IDs remain unchanged. The configured development
spreadsheet and authenticated staff account must match `actorKey`; the
authenticated staff member must be assigned, and the existing pilot-aircraft
authorization and CVA scheduling policy applied to the historical creation path.
The three acknowledgements are the existing Offline Flight acknowledgements,
captured at creation. Historical Dispatch append and receipt commits were atomic.

Success returns `{status:'persisted', operationId, missionId, flightLegId,
missionCreationId, revision, duplicate}`. This revision identifies the
creation receipt; it is **not** a flight-log synchronization baseline.
`retry` means the outcome is uncertain: resend the identical operation or use
`pwaOfflineSyncAPI('reconcileFlightSyncOperation', [operation])`. Reconciliation
returns the same successful receipt or `not-found`/`conflict`; never substitute
a new operation ID after an uncertain result. Invalid data is `rejected` and
identity/binding mismatches are `conflict`. Disabled writes fail before receipt
verification. Existing queued `saveMission` and `createOfflineFlight` operations
must not be automatically converted or discarded.

### Phase 4B: offline communications (review build)

The review builds are `flightdeck-2026.12.31.1`, `flightdeck-shell-v21`
and `offline-api-2026.12.31.1`. They are not deployed by local tests.
No notification is sent unless flight synchronization is enabled and both
`ENABLE_OFFLINE_NOTIFICATIONS=1` and `OFFLINE_NOTIFICATION_START_AT` are
configured in the target script. The latter must be an explicit UTC ISO
timestamp such as `2026-12-31T12:00:00Z`. Set it only after deployment
approval; do not backdate it to send historical messages.

Audit of the original online paths:

- Dispatch release email uses `sendDispatchEmail` and the existing release
  recipients; release Chat uses `_sendDispatchPreviewToChat`.
- Flight-follow email uses `sendFlightFollowMessage` and the configured
  recipients; station-passage email and enroute Chat reuse their existing
  messages and functions.
- Post-flight email uses `_sendPostFlightReportToStudent_`, including assigned
  instructor/student and configured additional recipients. Maintenance
  discrepancy email uses the original maintenance template after verifying
  the committed discrepancy IDs.
- `submitRunwayApprovalRequest` creates a pending supervisor-review request;
  that path does not itself send an email. No new notification is invented.

Each notification has its own ledger status and original event time. The PWA
checks pending items after synchronization or when the pilot selects **Check
notification delivery**. A pending airborne/waypoint or station-passage
notification expires after 24 hours; other notifications expire after 72
hours. Future timestamps, pre-activation events, redacted request evidence,
and older Phase 4A deferred entries require review and are not automatically
sent. Delayed messages identify the recorded event time. A device clock that
was incorrect at the event can require manual review; do not treat an old
position as a current position.

`accepted` means only that the external service accepted the request; it is
not proof that recipients received it. A lost acknowledgement or interrupted
attempt stays `uncertain` or `sending` and is never automatically resent.
Independently verify the exact attempt with the service or recipient before
using **Verified delivered** or **Verified not delivered — retry**. A
`sending` attempt cannot be resolved for 35 minutes. An authorized retry is
still subject to the freshness limit. External email and Chat services do not
provide an end-to-end exactly-once delivery guarantee.

The receipt, its digest, and the committed flight are not altered by delivery
or notification failure. Tests use mock email, Chat and spreadsheet services;
they do not enable these properties or send messages. Browser testing and
deployment must use an isolated development account, spreadsheet and
explicitly approved test recipients.

### Development flight replay (approval required before publishing)

#### Phase 4A: database effects

The prepared builds are `flightdeck-2026.12.30.2`, `flightdeck-shell-v20`
and `offline-api-2026.12.30.2`. They are not published by local tests.
The existing development write flag and spreadsheet ID remain unchanged.

Debrief replay reuses the online tach, inspection, discrepancy/audit, onboard
student duty, training checkout and lesson-result functions. Runway requests
enter the existing supervisor queue as PENDING; they do not approve airports.
Fuel cache adjustments and their fuel logs commit atomically, including
standalone transactions without a flight leg. Ordinary pilot hours continue
to derive from LOG_Flights; no redundant pilot duty row is created.
The old online fuel endpoint also uses an atomic inventory/log batch.

Database mutations and their effect outcomes commit in the existing Sheets
batch with the original operation receipt. An interrupted or duplicate request
cannot apply a second quantity adjustment. Failed effects roll back their staged
writes and remain recoverable in the existing ledger, not silently discarded.
`Deferred_Effects` now contains versioned per-effect statuses: `completed`,
`not_applicable`, `pending`, `failed`, or `review_required`. Legacy string lists
are displayed as pending verification without rewriting their receipts.

Aircraft tach never decreases through flight replay. A demonstrably older
flight cannot overwrite a later flight's tach. A lower latest reading or
unprovable ordering remains review-required: resolve legitimate corrections
through maintenance review, not by resubmitting the flight or clearing its receipt.
Student auto-duty summaries aggregate all completed legs of the original date,
while manually authored duty entries and existing lesson scores/notes are retained.
Newer lesson results are not overwritten by older offline results.

Phase 4A independent-review corrections:

- Blank or unusable `NEXT_DUE_TACH` does not interrupt online or offline
  debrief: actual tach is recorded, a warning is logged and existing inspection
  information is retained. No due value is invented.
- Dispatch PIC/COPILOT assignments and registered DB_Pilots identities define
  crew on every leg, including STUDENT/ALUNO aboard ordinary missions. Crew
  are not charged or counted again as passengers. Missing body weights are
  explicit and prevent saving a new crew assignment; registered weights are
  planned, not verified actual weights.
- The shared frontend crew resolver is included by Dispatch and PilotApp.
  Briefing persists the same crew identities in Actual_Load_JSON; W&B
  preserves them separately from physical seats. Students default left and
  PIC/instructors right; qualified copilots default right. These are initial
  defaults only. Move/swap occupants among installed aircraft seats using the
  existing Tab 3 controls, including a rear seat for a student or copilot.
  Physical seating changes CG, never PIC authority or crew classification.
  Verify/correct crew weights using the existing W&B controls before saving.
  Drafts preserve seat swaps across refresh/restart and fresh default downloads.
- Gross weight already includes both crew and installed seat structure once.
  W&B corrections rebuild occupant items and invalidate stale takeoff results.
  Landing continues to use the existing gross-weight/fuel-burn calculation.
- Duty and report/email resolution use explicit crew and verified matching
  Dispatch evidence, supporting nested `wb.seats`, legacy seats, copilotName
  and crew fields. A registered-pilot passenger is not automatically crew.
  All completed legs contribute once; manual duty times remain untouched.
  Automatic flight intervals are labeled separately from recorded duty time.
- Receipt-verified, explicitly authorized reconciliation can reassess a
  previously `not_applicable` student-duty effect. Original receipt fingerprint,
  committed flight revision, mission identity and event timestamp checks still
  apply; completed flights and notifications are never replayed.
- An acknowledged debrief persistently requests an authoritative aircraft
  refresh using the existing integrity-verified package download. Failure
  retains the refresh obligation and reports it; authenticated reconnect can
  retry even after the flight outbox empties. Downloads preserve active drafts,
  maps and pending operations; no active-flight application reload is forced.
  New preflight is blocked while an acknowledged aircraft refresh remains
  unresolved; active-flight recovery is not blocked. Verified historical
  aircraft-effect reconciliation requests the same refresh. An older queued
  tach reading cannot replace a newer downloaded reading.
  Online PIC/copilot email recipients are deduplicated with configured extras;
  missing addresses are warned without invalidating the completed flight.

Final crew validation corrections:

- Crew matching uses exact whitespace-normalized identities, not the legacy
  substring duty helper. Similarly named passengers retain their own weights.
- New crew-schema briefings verify PIC, copilot, leg assignment and immutable
  mission creation identity on initial save and update, online and offline.
  Previously queued legacy operations retain their protocol and fingerprints.
- Saved W&B retains every occupant at the actual seat arm. All assigned crew
  must be seated once; every occupant needs a verified actual weight. Required
  aircraft seats must remain installed, and unknown/altered seat arms fail.
  Crew in rear seats remain crew for charges, duty and report eligibility.
- TBD remains valid for Dispatch planning with the existing provisional 90 kg
  planning weight clearly labeled; W&B retains its existing average-pilot
  provisional calculation. Neither can satisfy operational release or
  mission approval requirements.
- Duty summaries report malformed historical flight/Dispatch evidence per
  flight, retaining verified registered PIC evidence and continuing valid
  same-day flights. No historical copilot is guessed; strict synchronization
  and receipt reconciliation still reject corrupted new-schema evidence.
- Offline seat-reference reads use the configured development spreadsheet
  through a read-only facade; notification deferral remains unchanged.

After review and deployment approval:

1. Review the intended diffs, run the tests below, and upload the backend to the
   **existing** Apps Script project. Create a version and manually update the
   **existing API executable deployment**. Preserve its ID, OAuth configuration,
   `OFFLINE_SYNC_DEV_SPREADSHEET_ID` and `ENABLE_OFFLINE_FLIGHT_SYNC=1`.
2. Verify the existing DB_Aircraft tach/inspection columns, LOG_Audit, LOG_Duty,
   DB_Fuel_Caches, DB_Fuel_Logs and RUNWAY_WALKTHROUGH_LOG schemas in development.
   The existing schema helpers can create DB_Checks and DB_Flight_Lesson_Evals
   inside the atomic batch when needed. No new ledger or sheet schema is required.
3. Publish the PWA through its existing hosting workflow, check the visible
   versions, then close/reopen all PWA windows after the flight. Do not clear
   website data or force an active-flight update.
4. Sign in as the receipt's original staff actor. Select **Reconcile database
   effects** and explicitly authorize verification/reconciliation. Each eligible
   entry is verified, then revalidated before committing database effects only.
   Repeat safely after any interruption; never replay completed flight operations.
   Original receipt IDs, fingerprints, revisions, timestamps and payloads remain
   unchanged. Only review status/effect outcomes are updated.
5. Inspect every effect outcome. A zero outbox does not mean all database effects
   completed. The 26 existing live entries have not been accessed by these tests.
   Missing original timestamps, changed flight/assignment revisions, missing
   immutable identity, unverifiable legacy fingerprints or schema problems require
   review. Historical fuel/runway entries lacking an original event timestamp
   cannot be automatically executed. Do not substitute their sync/receipt time.

No PWA replay or reconciliation sends emails, Google Chat or flight-following
notifications. These remain explicitly review-required, including maintenance
notification delivery. Normal online notification behavior is unchanged.

Local regression commands:

```powershell
node --test scripts\test-offline-package.js scripts\test-airport-registration.js scripts\test-offline-effects.js
# In the PWA checkout:
node --test tests\*.test.cjs
# With a local PWA server at localhost:8000:
python tests\sync-recovery-browser.py
python tests\offline-workflow-browser.py
$env:FLIGHT_CREW_SCENARIO='student'
python tests\offline-workflow-browser.py
Remove-Item Env:\FLIGHT_CREW_SCENARIO
python tests\aircraft-refresh-browser.py
python tests\enroute-recovery-browser.py
```

#### Receipt recovery update

#### Targeted ADS26-003-2 legacy briefing recovery

The development-only **Recover ADS26-003-2 briefing** action applies only to
`outbox_e3dffe7a-a525-48bd-9c9c-f84a687cc6b5` / `saveMissionToLog`.
Authenticate with synchronization enabled, then select this action. The server
requires a unique legacy receipt for the authenticated actor, matching mission
creation identity, an existing flight row, matching briefing fields and all
provided Actual_Load_JSON values. Additional persisted flight sections are
preserved. After verification, explicitly confirm the recovery; the server
rechecks its evidence and current revision before acknowledging. No spreadsheet
write or briefing replay occurs, and the original receipt/digest is unchanged.
The matching local queue head is removed only after acknowledgement persistence;
later same-leg operations advance to the verified current revision. They are
not replayed by this button. Use normal synchronization afterward. Any mismatch
retains the queue for investigation. This exception does not affect ordinary
fingerprint validation.

The local update uses canonical, recursively key-sorted request fingerprints
(`c1:` SHA-256, base64url without padding); array order is significant. Actor
keys and baseline revisions are unchanged. Existing receipts still verify
against their original legacy fingerprint. A differently ordered legacy request
can also be verified if its complete original arguments exist in the ledger's
review payload and reproduce the original fingerprint. If neither proof is
available, it remains a conflict; do not delete, rebind, or force replay.

After review and separate deployment approval, publish the matching backend
and PWA together using the existing project and hosting workflow below. Back
up the spreadsheet and ledger first. Preserve the iPad's website data; do not
reinstall the PWA or clear storage. Check the pending count and export the
diagnostic report before authorizing: authorization may start replay
automatically. The report contains operational identifiers and error details;
handle it as flight data and share it only with authorized personnel.

After the update has activated, the application label is
`flightdeck-2026.12.30.2`, the backend reports `offline-api-2026.12.30.2`,
and the shell cache is `flightdeck-shell-v20`. The update waits until all app
windows are closed; do not force activation during a flight.
Use **Export sync diagnostics** for the local queue report. With the correct
account authenticated, **Verify committed receipts** checks successive queued
operations in each mission against the ledger without applying a new write;
only an exact verified receipt advances that local queue. A conflict or failed
operation blocks later work for that mission, not other missions. Unknown or
unsupported actions remain queued. Unverifiable legacy conflicts require
manual investigation; keep the original iPad data and spreadsheet receipt.
Do not assume that the 55 existing entries are all recoverable until their
individual identity, receipt and fingerprint evidence has been checked.

The PWA enables authenticated replay; the backend still requires
`ENABLE_OFFLINE_FLIGHT_SYNC=1`. No local test enables this property or writes
to the development spreadsheet. The existing development environment is already
enabled; do not change its properties during implementation/testing.

After approval, in the existing development environment:

1. Back up the test spreadsheet and preserve the iPad's local data. Record the
   pending count; do not clear website data or reinstall the PWA.
2. In the existing Apps Script project, enable the advanced Google Sheets
   service and its corresponding Google Cloud API. Verify access for the
   authenticated staff account and that it is assigned to the test mission.
3. In the configured development spreadsheet, create or verify the
   `OFFLINE_SYNC_REVIEW` sheet with these exact headers in row 1, in order:
   `Operation_ID`, `Flight_Leg_ID`, `Actor`, `Request_Digest`, `Revision`,
   `Committed_At`, `Method`, `Review_Status`, `Deferred_Effects`,
   `Review_Payload`. Do not change the existing flight or dispatch schemas.
4. Set Script Property `OFFLINE_SYNC_DEV_SPREADSHEET_ID` to the bare test
   spreadsheet ID. Leave `ENABLE_OFFLINE_FLIGHT_SYNC` disabled initially.
   Upload the reviewed backend source to the existing Apps Script project and
   update the **existing API executable deployment** to a new version.
5. Publish the reviewed PWA files to the existing PWA hosting location.
   On the iPad, check for updates after the flight, close every PWA/browser
   window and reopen. Do not clear storage; the waiting service worker is
   deliberately not forced to activate during a flight.
6. Verify backend version and read-only authenticated readiness on the iPad.
   Confirm the mission, account, pending queue and test spreadsheet. Then set
   `ENABLE_OFFLINE_FLIGHT_SYNC` to `1` in Script Properties. Recheck readiness
   or reauthorize. An unexpired authorization can reconnect automatically;
   after expiry or app restart, the pilot must authorize again.
7. Monitor the queue, matching receipts and `OFFLINE_SYNC_REVIEW`. Supported
   flight operations replay in order and stop at a conflict or failure.
   Unsupported operations remain on the device as manual review; database
   effects have individual outcomes as described in Phase 4A above. Missing actor,
   revision or mission-creation bindings must be reviewed, not guessed. The
   current local entries have not been inspected and may include such entries.
   To pause further replay, disable the backend property and recheck readiness.

Notifications remain deferred. Do not assume an empty eligible queue means all
database effects completed; inspect the per-effect outcomes.

The offline sync API uses the `OFFLINE_SYNC_DEV_SPREADSHEET_ID` Script Property.
Set it in the existing development Flight App project, to the bare ID of the
existing Flight App spreadsheet with its test records.
If it is absent or the spreadsheet cannot
be opened, the API does not fall back to the bound spreadsheet. Normal online
GAS calls still use their bound spreadsheet.

Setting the spreadsheet ID does not enable writes. Leave
`ENABLE_OFFLINE_FLIGHT_SYNC` unset or disabled for read-only connectivity testing.

### Interactive read-only Execution API spreadsheet probe

The existing PWA OAuth test page supports `?spreadsheet=1`. It requests the
existing identity scopes plus the complete Project OAuth Scopes you paste into
the page for the existing Flight App project,
and calls only `pwaOfflineSyncSpreadsheetTest(nonce, flightLegId)` through
`scripts.run`. Sign-in does not automatically send the probe. Tokens stay in
memory. A successful result requires `validated: true`, `writesEnabled: false`,
and all five checks true; HTTP 200 alone is not sufficient.

Use the existing Flight App script, spreadsheet, and Google Cloud project. No
separate bundle, project, or spreadsheet is needed. The optional local bundle
builder is excluded from clasp uploads and is not used by this workflow.
The probe does not need `OFFLINE_SYNC_REVIEW`.

An API Executable can invoke the project's other functions. The sync write flag
does not disable legacy online save functions. Therefore restrict API Executable
access to **Only myself** for this single-user development test, and call only
`pwaOfflineSyncSpreadsheetTest`. The page does not install the Pilot App bridge.

The following steps change development configuration and upload code; perform
them only after explicit approval:

1. Open the **existing Flight App Apps Script project**. Confirm its Project
   Settings Cloud project number matches the **existing standard Cloud project**
   owning the OAuth client ID in the page. Confirm the Apps Script API is enabled,
   the test account is allowed by the OAuth consent policy, and
   `http://localhost:8000` is an authorized JavaScript origin. Reuse these settings
   where compatible. If the project/client pairing differs, stop for approval
   before changing the existing linkage; do not create another Cloud project.
2. In this script's Project Settings, set
   `OFFLINE_SYNC_DEV_SPREADSHEET_ID` to the bare ID of the existing Flight App spreadsheet.
   Leave `ENABLE_OFFLINE_FLIGHT_SYNC` absent, or set it to `0`. Do not enable it.
   No change to spreadsheet permissions is required for your existing account.
   The probe only reads; the full project's OAuth scope list may include write,
   Gmail, Drive, or Calendar scopes. Do not replace or narrow its manifest scopes.
3. Verify that `DB_Pilots` contains exactly one active row matching that account's
   email; `DB_Dispatch` has exactly one existing `FLIGHT_ID` assigned to that
   staff email or unique staff name; all rows of its mission have an allowed
   approved/started/completed status; `LOG_Flights` has exactly one matching
   activated row and the existing expected positional headers. Choose the actual
   `FLIGHT_ID`, not the mission ID. Do not activate or repair records with this
   probe. Do not invent a leg ID or initialize missing sheets.
4. Use the existing integration checkout and its existing clasp configuration:

   ```powershell
   Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_Offline_Integration'
   git branch --show-current
   git status --short
   (Get-Content .clasp.json -Raw | ConvertFrom-Json).scriptId
   clasp status
   ```

   Confirm branch `offline-pwa-integration` and that the Script ID matches the
   existing Flight App project. Review the complete upload list: it must include
   `Backend_OfflineSync.js`, `Backend_OfflineSyncProbe.js`, existing reader files,
   `Backend_API.js`, `appsscript.json`, and repaired
   `Tab6_Enroute.html`. It must exclude `iframe-test.html` and
   `scripts/build-offline-sync-probe.js`. This uploads all tracked local app
   changes, not only the probe. After explicit approval of that list:

   ```powershell
   npm run dev:push
   ```

5. In the existing project's **Deploy > Manage deployments**, use an existing
   owner-only API Executable for this project if available. Update only that API
   deployment to a new version containing the probe after approval. Otherwise,
   use **Deploy > New deployment > API Executable > Only myself** in the same
   existing project. Do not select a web-app deployment or change its access.
   Use `devMode: false` (the page already does). Copy this **API Executable
   deployment ID**, not the Script ID or a `/dev` web-app ID. This creates/updates
   an API deployment only; leave the pinned web-app deployment unchanged.
   After upload, copy the complete list from **Overview > Project OAuth Scopes**.
6. Open the PWA checkout's local test page in your normal signed-in browser:
   `http://localhost:8000/pwa-api-connection-test.html?spreadsheet=1`.
   Enter the existing project's API deployment ID, existing test `flightLegId`,
   and complete Project OAuth Scopes list. Click
   **Sign in with Google / Authorize**, finish Google's consent flow, then click
   **Test GAS Connection**. No sign-in timer or disposable profile is used.

If the local server is not already running:

```powershell
Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_PWA'
python -m http.server 8000 --bind localhost
```

Report HTTP status, `stage`, `validated`, and the probe's `checks`/`error`.
Never share tokens, Authorization headers, cookies, or an unredacted HAR.
`api-authorization` is an API/OAuth permission failure; `apps-script-execution`
is a script error; `spreadsheet-or-staff` or `leg-or-flight-log` is a failed
read-only prerequisite. False checks mean not validated, not repaired.
If no HTTP status is readable, inspect Console/Network for CSP, CORS/preflight,
or network failure. A missing active-user identity remains denied; there is no
owner/effective-user fallback.

To stop testing, disable/remove only an API deployment created for this test (or
restore the previous API deployment version if an existing one was updated), and remove the
browser-local override if one was used. Do not delete or alter the spreadsheet.
No operational baseline, flight values, outbox entries, or review records are
written by this probe. A pass proves read access and assignment validation,
not permission or readiness for synchronization writes.

## Read-only offline mission export

### Phase 2F: Main PWA OAuth synchronization adapter (local, read-only)

The following phase-specific instructions describe a read-only test with the
backend flag disabled. For current replay behavior and deployment prerequisites,
use the Development flight replay section above.

The main PWA at `http://localhost:8000/index.html` uses the existing OAuth client,
the confirmed full project scopes, and API deployment
`AKfycbwtCZ-J53L9e2254n_KknyocSVwejSU86kfAMOm03lDkPzriojq1k2U6xhIp0Yjjo-Gag`.
The adapter runs on localhost and the existing
`https://superops-cyber.github.io/Flight_App_PWA/` site. The native
online GAS workflow is not switched. `?sync-fixture=1` continues to use the
isolated mock replay tests, never Google.

The new `pwaOfflineSyncAPI(action, args)` wrapper must be uploaded and included
in the existing API Executable version before live main-PWA testing can succeed.
The already verified spreadsheet probe does not imply this new wrapper is
deployed. No upload or configuration change is part of local Phase 2F.
After separately approving a complete `clasp status` list, use the existing
`npm run dev:push` workflow and update only the existing owner-only API Executable
to the approved version. Do not create another project/client/spreadsheet or
change the web-app deployment. Keep `ENABLE_OFFLINE_FLIGHT_SYNC=0`.

The wrapper exposes only the synchronization handshake, authorized baseline,
review read, read-only package export (Phase 3A), and flag-protected operation handler. Readiness/baseline reads do
not require writes enabled. The main PWA does not install a generic
`google.script.run` facade for OAuth; it cannot route legacy save methods through
this adapter. Package-backed flight operations use the existing local activation
architecture. An incomplete downloaded package remains blocked; synchronization
metadata is not flight-release approval.

Interactive test after the approved API update:

1. Open `http://localhost:8000/index.html` in the same normal browser profile
   used for the successful probe. Do not clear local storage or the outbox.
2. On Tab 1, use **Development Google connection** with the backend flag disabled.
   Click **Authorize with Google** to load Google Identity Services, then click
   it again to open the popup. This second user gesture avoids popup blocking.
   Complete authorization; tokens stay only in memory and expire normally.
3. Expect **Authenticated read-only connection. Synchronization writes are
   disabled.** No pending operations should be uploaded. An error stating that
   `pwaOfflineSyncAPI` is missing means the API deployment version needs the
   approved wrapper, not that the previously verified OAuth transport failed.
4. Download a complete, authorized mission package. Synchronization revisions
   and account/spreadsheet binding are included automatically when available;
   there is no manual baseline action in the pilot workflow.
5. Disconnect completely. On an operationally ready leg, use Briefing's
   **Load Aircraft** action and existing offline draft saves, close and reopen
   the PWA, and verify the exact leg/tab/values and unchanged pending queue.
   The offline shell must have installed online.
6. Reconnect, click **Check backend readiness**, or authorize again if the token
   expired or the app restarted. The queue must remain pending. No popup is
   automatically opened on reconnect. Broad OAuth scope consent does not imply
   write replay is enabled.

The current local OAuth transport permits replay when the authenticated backend
reports its write flag enabled. Authentication expiry/401
pauses the queue without consuming retry attempts. HTTP/execution errors retain
all queued operations. New baselines/entries bind to an opaque actor/spreadsheet
key; legacy entries lacking that binding require review before a later API replay.

Before the first controlled live write-back, separately approve the upload/API
version and enabling the backend write gate; verify the assignment, complete
operational references, the pre-edit absent or existing-row revision and
matching actor binding, and the exact `OFFLINE_SYNC_REVIEW`
headers. Back up test rows and record the initial outbox/ledger. Contain concurrent
Sheet edits/legacy writers and cross-tab outbox access, and resolve broader
Dispatch revision coverage before relying on conflict safety. Test one operation
first, then ordered updates and lost-response retry, verifying the same
LOG_FLIGHTS row, no duplicates, empty pending queue only after matching receipts,
and deferred effects still marked for review. Do not execute deferred effects
as part of replay.

Local validation (no live Google authorization or Sheet writes):

```powershell
Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_PWA'
node --test
python tests\oauth-main-browser.py
python tests\offline-sync-browser.py
python tests\offline-restart-browser.py
```

### Phase 3A: Main PWA mission package download

Tab 1 **Refresh** now calls `pwaOfflineSyncAPI('exportOfflineMissionPackage', [7 or 14])`
using the same OAuth bearer token, API Executable, and `devMode: false`.
The original JSON package schema is unchanged. Since Phase 3A.1 the response
contains `json` (the exact backend-serialized string), UTF-8 byte count,
SHA-256 and actor binding, rather than a parsed `package` object. The PWA verifies
the received string before parsing; it never reserializes the transport object
to verify a new-format transfer. It validates these and the existing package
contract before atomically replacing `flightapp-transfer-test/packages/latest`.
It does not replace legacy caches, drafts, baselines, or the pending queue.
Failed or interrupted transfers and aborted storage transactions retain the
previous package. Offline Refresh reads the stored package without OAuth.

The backend uses `OFFLINE_SYNC_DEV_SPREADSHEET_ID` throughout the exporter reader
chain, including startup, maintenance forecasts, mission details, fuel logs,
W&B, envelopes and performance table reads. Public online entry points still use
their bound spreadsheet. Performance formulas/tables/inputs and package
completeness rules are unchanged. Existing incomplete reports remain visible.
Package-only missions still cannot progress through operational safety gates.

**Publication checklist - commands below are for separately approved execution,
not part of the local implementation/test. No new infrastructure is needed.**

1. Keep `ENABLE_OFFLINE_FLIGHT_SYNC=0`; retain the configured spreadsheet ID,
   OAuth client/scopes and owner-only API access. The current frontend permits
   replay when the backend flag is enabled. Review all backend worktree changes first:

   ```powershell
   Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_Offline_Integration'
   git status --short
   git diff --stat
   clasp status
   ```

   Confirm the existing project ID in `.clasp.json`, and ensure the approved
   upload includes `Backend_OfflineSyncAPI.js`, `Backend_OfflinePackage.js` and
   the updated Dispatch, Dropdowns, Maintenance, Other, Pilot and Utils readers.
   `npm run dev:push` uploads the entire clasp-visible checkout, including prior
   local changes, not just Phase 3A. Stop if that full list is not approved.
2. After upload/deployment approval only:

   ```powershell
   npm run dev:push
   clasp version "Phase 3A read-only OAuth package download"
   $version = Read-Host 'Enter the version number just created'
   clasp deploy -i AKfycbwtCZ-J53L9e2254n_KknyocSVwejSU86kfAMOm03lDkPzriojq1k2U6xhIp0Yjjo-Gag -V $version -d "Phase 3A read-only package download"
   ```

   Alternatively edit that exact existing API Executable in **Manage
   deployments**, selecting the new version. Do not create a deployment or
   update the pinned web-app deployment. Record the previous API version for
   rollback; restore it using the same command with its version number.
3. Publish the PWA through the existing approved GitHub Pages workflow from
   `C:\Users\Windows\OneDrive\Desktop\Flight_App_PWA`. Include `index.html`,
   `flight-oauth-transport.js`, `flight-oauth-development.js`,
   `flight-package-storage.js` and `service-worker.js` in the same release;
   include the changed/new tests in the reviewed source changes. The worker's
   shell is now `flightdeck-shell-v10`. Include `material-icons.css`,
   `material-icons.ttf` and `material-icons-LICENSE` together. The site serves these files directly;
   there is no new package format. Do not regenerate this PWA with the older
   integration-worktree `build_offline.py`: it does not contain the later PWA
   persistence, OAuth, or workflow changes and would overwrite them with an
   obsolete shell. Wait for the existing Pages
   deployment to succeed. Publishing/committing/pushing requires separate approval.
4. On iPad, online, open the existing
   `https://superops-cyber.github.io/Flight_App_PWA/`. Allow the updated worker to
   install, then close/reopen the PWA to load the new shell. If **Package window**
   is absent, refresh online and reopen again.
   Do not clear website data or uninstall the PWA: that can delete drafts/outbox.
5. On Tab 1 authorize Google (first click loads sign-in; second opens popup),
   complete consent, and wait for **Authenticated read-only connection**.
   Select 7 or 14 days and tap **Refresh**. Expect downloading, verifying, saving,
   then **Package downloaded and saved on this device**, the mission count and
   exact incomplete-reference errors. Mission rows, selected aircraft information
   and CG/package coverage refresh. Incomplete or unauthorized packages remain
   blocked; a complete authorized package supports the existing offline workflow
   as described under Phase 3B below. Authentication alone does not release a flight.
6. Select an authorized leg, e.g. `ADS26-011-1`. Synchronization metadata is
   acquired automatically with the package; it does not replace operational
   readiness. Do not clear or rebase pending entries to force a refresh.
   If an API request failed, **Check backend readiness** or reauthorize before
   another download.
7. Enable airplane mode, fully close/reopen the PWA, and tap **Refresh**.
   Expect **Stored package loaded**, the same missions/CG coverage, and unchanged
   drafts/queue. No token is required offline. Reconnect and authorize again
   after a process restart or expiry. Test a failed refresh and confirm the old
   package remains available.

Report the exact inline download error and Console/Network HTTP status
if available, never tokens/cookies/Authorization headers. An unavailable API
action requires the approved API version update, not a new `/dev` transport.
No live iPad/API download or Sheet mutation is performed by local mocked tests.
Safari storage eviction, device quota and very large package/runtime limits
remain browser/deployment considerations; progress is staged, not byte-streamed.

Additional local validation:

```powershell
Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_PWA'
node --test
python tests\oauth-package-browser.py
python tests\package-database-browser.py
python tests\oauth-main-browser.py
Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_Offline_Integration'
node --test scripts\test-offline-package.js
```

The three older policy/completeness fixture expectations (assignment filtering,
empty-collection wording and shared global factor rows) were corrected during
Phase 3B to match the existing exporter policy and actual reference schema.
The new Execution API test verifies identical export data with active-container
access forbidden, explicit spreadsheet access only, valid integrity metadata,
authorized staff, and no writes. The browser package test verifies aborted saves,
auth/integrity/network failures, prior-record and draft/queue preservation, and
offline recovery in a new browser process.

#### Phase 3A.1: Serialization and package-store recovery

The old transport hashed server `JSON.stringify(package)` but verified browser
`JSON.stringify(receivedObject)`. Reordering object properties changes the hash
even when UTF-8 byte counts match. Isolated tests reproduce this; the exact live
iPad expected/received values were not supplied or fetched during local work.
New mismatch messages report expected/received UTF-8 bytes and full SHA-256
values only, never package contents. Successful Refresh also retains these
diagnostics in its inline message.

New records retain `package`, `bytes`, `digest` and `savedAt`, and additionally
store the verified original `json`. Readers verify/parse that string as the
authoritative payload. Existing object-only laptop records remain readable
using their original byte/hash checks and are not rewritten. Old-format API
responses are still checked, never trusted without integrity verification; if
they mismatch, the diagnostic asks for the approved API version update.
Publish the new frontend and update the same existing API Executable after
separate approval; no deployment/configuration change is performed locally.

Both the main package reader and writer now share database initialization with
the original transfer and inventory pages. A fresh database creates `packages`;
an existing database with that store retains its version and every record.
If the store is missing, initialization upgrades only to the current version
plus one (version 1 becomes 2) and adds the store, without deleting anything.
Later database versions are handled without downgrade. Helper-owned connections
close on `versionchange`; a blocked upgrade reports an actionable error and
requires closing other Flight App tabs/windows and retrying. A rejected blocked
request does not silently complete a later migration. No databases, other stores,
maps, caches, drafts, pending operations or existing valid packages are deleted.

Regression coverage includes reordered properties, UTF-8/escaped/whitespace
content, corrupt transfers, legacy records, fresh initialization, missing-store
version-1 repair, future-version repair, valid version-1 preservation, blocked
reader/writer upgrades, versionchange connection release, and offline restart.
The standalone readers must be published with the shared storage script too;
their former fixed-version opens would otherwise fail after a repaired database
was upgraded. Actual Safari/iPad verification is still required after approval.
Do not clear website data or uninstall the PWA as a recovery step.

The authenticated GAS Tools panel has **Offline Download**. Choose 7 or 14 days,
prepare the package, review every mission's dependency report, then use the
download link to save JSON. The window includes today in the spreadsheet's time
zone and excludes the displayed upper-bound date. There is no 15-mission cap.

An active staff account is required. The current development exporter enumerates
recognized unfinished missions for active staff without filtering assignments;
this existing development policy is unchanged by Phase 3A and must be reviewed
before multi-user rollout. Only approved/already-started missions (including their
completed legs) are included, never pending or cancelled missions. Export does
not approve missions or assert current airworthiness/fitness to fly.

The collection has `kind: flightapp.offline-package`, `schemaVersion: 1`,
`missions[]`, shared `references`, a source revision, and per-mission
`completeness.missionResults`. A package is ready only when it is nonempty and
every included mission has its required data. Incomplete packages can be
downloaded for diagnosis and remain explicitly not ready.

Each mission includes the existing summary/detail contracts and a `legs` map.
Each leg contains its W&B state, normalized route, nullable flight-log baseline,
and shared-reference keys. Reconstruct W&B by combining
`references.wbConfigurations[leg.wbConfigurationRef]`, `leg.wb`, and
`envelopeData: references.envelopes[leg.envelopeRef]`. Performance setups point
to `references.performanceReferences.global` rather than duplicating calculation
tables. A null log baseline is valid before Briefing creates a flight-log row.
The source revision detects changed input data, not cryptographic authenticity.

### Phase 3B: Package-backed pilot workflow

The existing eight tabs now use downloaded startup, aircraft, W&B, CG,
route, flight-log and performance references. Local drafts and pending operations
retain priority over downloaded baseline values. Required fuel, passenger-weight
verification, W&B, performance and release-risk checks are not removed.
The calculation details windows remain available offline.

Package readiness now accepts the actual `Less than 80%` / `More than 80%`
humidity categories and requires their positive factors. The existing takeoff,
arrival and backend lookup helpers use those supplied factors (1 and 1.1 in the
confirmed table), rather than silently ignoring textual categories. Numeric
interpolation and the performance formulas are unchanged. Exactly 80% uses the
existing UI's high-humidity selection. Pilot weather/flaps/wet-dry inputs are
not prefilled by this change. Asfalto and other existing paved aliases resolve
to the actual Asphalt or Paved table option; no surface factor is invented.

Approval applies to the whole mission and all legs. APPROVED and IN-FLIGHT
pass the existing mission gate; unapproved missions do not. Local mission
summaries remain APPROVED through brakes release, become IN-FLIGHT after
airborne is recorded, stay IN-FLIGHT while legs remain, and become COMPLETE
only when all legs have landed/completed. Completed missions are hidden by the
existing active-dashboard filter. Summary updates do not advance the active
leg out of Arrival/Flight Log before its existing completion workflow.

An IN-FLIGHT Dispatch status does not mean every leg has been activated.
Future PENDING legs without a source log row no longer fail package completeness.
Missing required existing/completed logs, duplicate log rows, invalid source
JSON and independent reference errors still fail completeness. The exporter
never creates logs. Briefing's existing **Load Aircraft** action creates the
local flight record for an unstarted leg, using its existing flightLegId. No
online activation or new download is required between legs.

Each exported leg now has `authorizedFor`, bound to the exporting active staff
email only when the Dispatch pilot/copilot matches that email or a unique active
staff name. Package-backed progression requires this authorization for the whole
mission plus completeness and serviceability. Previously downloaded packages
remain readable and are not deleted, but lack this new operational authorization:
they must be downloaded again after the approved backend update. The existing
broad development mission enumeration is unchanged; unassigned missions cannot
be unlocked by merely being visible in a package.

No synchronization flag is changed. Pending actions remain local; no automatic
replay is enabled. For authorized legs the package includes an actor-bound
revision of either the existing log or its absence, when available. Queued
operations retain their original bindings across package refreshes; missing or
older unbound metadata does not block flight, but requires review before eventual
replay. Acknowledged updates advance the revision for subsequent queued work.
Do not delete or silently rebase pending entries to force a baseline.
The sync lock does not serialize arbitrary legacy writers or human Sheet edits:
the revision check and Sheets batch are not a universal atomic compare-and-swap.

After separate upload/version/publication approval, use the existing project and
the same API Executable update procedure above, labelled Phase 3C. Review the
entire dirty integration checkout before any upload. Include the package exporter,
surface-setup reader, Utils humidity helper and matching Tab 4/7 source helpers;
publish the PWA index, worker and all three icon assets together. Keep
`ENABLE_OFFLINE_FLIGHT_SYNC=0` until replay is separately approved. No new project,
deployment, spreadsheet, OAuth client or package format is required.

For the iPad acceptance test, online, install shell v10 without clearing website
data, authorize Google and Refresh to obtain a newly exported package. Record
any remaining exact completeness errors; do not override them. Select
ADS26-011, confirm its authorized activated leg ADS26-011-1, then enable airplane
mode. Use the existing Briefing fuel/load action, verify passenger weights in
W&B, enter the same pilot performance inputs used online, and compare the
results and calculation details. Complete the five Release risk choices,
continue through Enroute, Arrival and Flight Log, then close/reopen before final
submission. Confirm exact leg/tab/form restoration, unchanged pending operations
and readable toolbar icons. A real iPad/GPS flight-event and live-sheet package
re-export test still needs the user's approved publication and interactive test.

### Phase 3D: Mission cancellation, authoritative refresh and ID allocation

`getNextMissionId` now considers mission IDs in both DB_DISPATCH and LOG_FLIGHTS
(deriving the parent mission from each `flightLegId`), counts only the current
year's sequence, and restarts at 001 after a year rollover. A cancelled mission
that left no Dispatch or LOG_FLIGHTS records frees its number for reuse.
`saveMission` runs under a script lock; the Dispatch finalize path marks new
missions with `isNew`, and a collision with a concurrently saved mission is
reallocated to the next free ID (leg IDs included) instead of silently
overwriting the first save. Edits are never remapped. Cancellation uses the same
script lock so cleanup cannot interleave with allocating a replacement mission.

New missions receive a server-generated `missionCreationId` UUID in every leg's
existing RAW_DATA JSON. The save reads and preserves the stored UUID, ignoring
client-supplied replacements; approvals/status updates do not replace RAW_DATA,
and training updates retain its other properties. Existing legacy missions stay
unmarked across edits: assigning a UUID on a legacy edit would falsely imply
replacement. Their eventual cancellation/recreation produces a new UUID.
No spreadsheet column or creation-time migration is required.

`cancelMissionFromDatabase` additionally deletes the mission's preliminary
LOG_FLIGHTS rows. A row with any actual flight evidence (brakes release,
airborne, landed, on blocks, end tach, actual roll or landing counts) is always
preserved, as are verified fuel rows and the existing calendar/finance cleanup.

Each exported package carries `dispatchMissionIds`: the authoritative list
of every mission currently in DB_DISPATCH regardless of window or eligibility.
After a verified authenticated download, the PWA reconciles local state against
it. A mission absent from that inventory is confirmed cancelled: its pending
preflight operations, per-leg drafts, synchronization baselines, mission cache
and active selection are removed, and the removal is reported in the refresh
status. `dispatchMissionIdentities` includes creation identifiers even for
window/filter-excluded missions. A different creation UUID confirms replacement
without requiring an intermediate cancellation refresh. A changed
`sourceRevision` alone never discards pilot data. Exports whose source changes
during download mark the inventory non-authoritative; they cannot confirm deletion.

Missions excluded by window, filtering, authorization or incomplete references
do not block downloads. Their original operations, raw local drafts/caches,
active selection, mission details and operational references are retained in
`recovery:` records in the existing IndexedDB `flightapp-transfer-test/packages`
store, separately from current assignments and the active outbox. The same
authorized mission creation returning in a complete package restores these
records automatically, without rebasing operation IDs or revisions. Actual flight,
fuel, landing-log and training records for cancelled/replaced missions remain in
recovery storage for review, never attached to a replacement or automatically
replayed against it. Confirmed cancelled, unflown recovery records are purged.
If an unflown mission has independent fuel or training records, only those
operational records survive; its preliminary caches, drafts and preflight
operations are still deleted, including from earlier recovery snapshots.
An unreadable queue is preserved byte-for-byte in recovery storage with an
explicit refresh warning instead of preventing new assignments.

Recovery records, the new verified package and a cleanup journal commit in one
IndexedDB transaction before any localStorage cleanup. An interrupted cleanup
retries before package loading on restart; a storage failure is reported rather
than claiming success. Do not clear site data to resolve a recovery warning.
Legacy packages without inventory cannot confirm cancellation. A cancellation
and reuse entirely predating UUID-capable backend code cannot be distinguished
retrospectively from an edit; deploy compatible backend/PWA changes together
only after approval.

Synchronization operations and baselines carry the creation UUID. Backend
replay checks it before both a write and a duplicate acknowledgement, and binds
it into revision/request digests. UUID mismatch requires review even with an
otherwise current revision. The current local frontend enables replay when the
backend write flag is enabled; earlier shell-version references are historical.

Phase 3D regression coverage: `scripts/test-offline-package.js` (year-filtered
allocation across both sheets, cancelled-number reuse, rollover, collision
reallocation, preliminary-log deletion preserving flown rows, authoritative
inventory) and `tests/mission-cancellation-browser.py` in the PWA worktree
(nonblocking excluded-mission downloads, restore-on-return, ordinary edits,
immediate ID reuse, cancellation, preserved actual-flight records, failed saves
and interrupted-cleanup recovery). The isolated lifecycle audit also verifies
creation-bound replay and duplicate retries after ID reuse.

Local regression commands:

```powershell
Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_Offline_Integration'
node --test scripts\test-offline-package.js
Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App_PWA'
node --test
python tests\offline-workflow-browser.py
python tests\mission-cancellation-browser.py
```

The workflow browser test uses the real exporter with isolated test tables,
blocks GAS network requests, compares backend/local W&B and performance outputs,
exercises all eight tabs, checks future-leg and release-risk gates, and restarts
an offline persistent browser profile without altering its pending queue.

Read-only chain:

- Export-specific Dispatch query, staff/assignment checks and schema checks.
- `_getPilotStartupDataReadOnly_` -> `_getDropdownData_(true)` ->
  `_mxReadDispatchMaintenanceStatus_(..., true)` ->
  `_mxReadScheduleData_(..., true)`. This path validates existing schema and
  never calls `_mxEnsureFrameworkSheets_`.
- Existing `getMissionById`, `initializeWB`, `getWbEnvelopeByAircraft`,
  `getFlightRouteData`, `getFlightLogData`, `getPerformanceSetup`, and
  `_toolsDutyReadConfigMap_` only read Sheets or compute values in this path.
- Normal public startup/dropdown/maintenance readers retain schema
  initialization. No save functions, HTTP allowlist additions, notifications,
  inventory changes, triggers, or file creation in Drive are used.

Local validation (does not contact GAS):

```powershell
node --test scripts\test-offline-package.js
git diff --check
```

Tests execute the actual backend readers against write-rejecting mock Sheets,
including multiple aircraft, all legs, more than 15 missions, missing references,
normal-reader compatibility, JSON safety and the download UI. Node tests are
excluded from clasp uploads.

After an explicitly approved future push, manually verify organizational sign-in,
assignment filtering, real sheet headers, both windows, dependency reports, and
JSON saving to Files on the issued iPad. No production push/deploy is necessary
for local tests. PWA import/storage and upload synchronization are not implemented
by this exporter. Remote charts/photos/maps and PWA assets are not embedded.

Predeployment checks also validate the fixed column positions still used by the
existing flight-log/fuel-log readers. Reordered columns are reported as incomplete,
never repaired. Runway dependency checks use the existing performance setup's
surface translator (for example, ASFALTO to Paved).

For development testing, after explicit approval:

```powershell
Set-Location 'C:\Users\Windows\OneDrive\Desktop\Flight_App'
git branch --show-current
git status --short
node --test scripts\test-offline-package.js
git diff --check
clasp status
npm run dev:push
npm run dev:webapp
```

Confirm the branch is `agents/offline-package-exporter` and review the complete
clasp upload list first: pushing uploads all clasp-selected local files, including
pre-existing API/Enroute changes and the local iframe test HTML, not just the
exporter. The `/dev` URL runs current saved code and requires script-editor access;
it does not update an existing versioned `/exec` deployment. Do not create a new
version or change domain access settings for this development check.

Measure both elapsed execution time and downloaded JSON size with real Sheets,
especially the 14-day window. Existing readers reread entire sheets per mission
and per leg; mock tests cannot establish real Apps Script latency or response-size
capacity. A timeout/transport failure must produce no ready/downloadable package.
Large airport/reference collections and remote asset URLs also require testing on
the issued iPad. Treat exported files as sensitive organizational data.
