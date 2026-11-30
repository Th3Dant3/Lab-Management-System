INVESTIGATION OPERATIONS CENTER — V2.0
Release candidate / November 30, 2026

Baseline: V1.8, user-reported functional approval. V1.9 did not produce a separate code build. V2.0 changes release branding and CSS/JS cache-busting references only; calculations, API and styles remain byte-for-byte unchanged from V1.8.

Features: Overview, Case Center, Root Causes, Shift Performance, Trends & History, Job Journey, Management Reports, Recovery Simulator. Executive Blue default, six themes, reduced-motion support, browser-local layout and appearance settings, mobile navigation.

Deployment: Back up current files. Replace page3.html, page3.js and style-page3.css in the existing site directory. Retain existing authGuard.js, index.html and other portal dependencies. Commit the three files to your deployment branch, then verify on a staging or restricted-access URL before wider release. Hard-refresh the browser. Rollback: restore the prior three files together.

Release gates: verify authorized and unauthorized access to the API itself (including direct requests without the frontend), compare daily/weekly and aging results to source records, verify all eight workspaces, exports, mobile layouts, themes, reduced motion, failed requests and recovery. Do not publish internal RX data through an unrestricted endpoint. Frontend authGuard alone is not a backend access-control boundary. A full independent V1.9 audit was not completed. No deployment performed.
