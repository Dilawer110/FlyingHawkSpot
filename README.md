# FlyingHawkSpot

A HawkSpot field-tracking application for recording retail execution and photo evidence.

## What is in the project

- Supabase-based sign-in and profile handling
- Create, review, filter and manage field submissions
- Shop, area, city, distributor and channel details
- Five photo-evidence slots per submission
- Report/export dependencies and a configuration-check screen
- React, TypeScript and Vite front end, with a small TypeScript server entry point

## Current progress

The submission form, dashboard and photo-evidence workflow are present in the source. The app requires valid Supabase configuration for authentication and shared records. Verify the deployment, storage policies and export path before production use.

## Run locally

```sh
npm install
npm run dev
```

Set the Supabase settings expected by `src/supabase.ts` before signing in.
