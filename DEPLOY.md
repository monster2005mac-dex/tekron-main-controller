# Deploy `tekron-main-controller` to Vercel

1. Push this repository to its own GitHub repository.
2. In Vercel, click **Add New → Project** and import this repo.
3. Keep **Root Directory** as `/`.
4. Add Environment Variables from `.env.example` (never commit `.env`).
5. Click **Deploy**.
6. *(Optional)* Add custom domain `admin.tekron.college.edu` and restrict `NEXT_PUBLIC_GOOGLE_MAPS_API_KEY` to that referrer.

## Verify After Deploy
- Visiting `/` prompts for the 6-digit Admin PIN (`site_pins` where `site_slug = 'main'`).
- Test dry-run Excel/CSV import.
- Create & revoke a test Tag-Feeder holder PIN.
- Download a JSON backup snapshot.
