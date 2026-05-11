# CareerMap Early Validation Landing Page

This project is the pre-launch landing page for CareerMap, a career platform for international students who want to work in Korea.

This is only a static website for early validation. It does not include a backend, login system, database, or custom form. Early user responses are collected through Tally.

## Project files

- `index.html` - the public landing page
- `vercel.json` - minimal Vercel static-site configuration
- `README.md` - setup, deployment, and testing instructions

## Open the website locally

The easiest option:

1. Open this folder on your computer.
2. Double-click `index.html`.
3. The page should open in your browser.

Optional local preview with a simple web server:

1. Open a terminal in this folder.
2. Run:

   ```bash
   npx serve .
   ```

3. Open the local URL shown in the terminal, usually `http://localhost:3000`.

You do not need any API keys or secrets to run this site.

## Update the Tally form links

The current Tally links are:

- English form: `https://tally.so/r/2EOOE9`
- Korean form: `https://tally.so/r/jaGN24`

To update them:

1. Open `index.html`.
2. Find these two lines near the bottom of the file:

   ```js
   const ENGLISH_TALLY_LINK = "https://tally.so/r/2EOOE9";
   const KOREAN_TALLY_LINK = "https://tally.so/r/jaGN24";
   ```

3. Replace the URL inside the quotes.
4. Save the file.
5. Open `index.html` again and click every CTA button to confirm the links still work.

## Deploy to Vercel

### Option A: Deploy with the Vercel dashboard

1. Create a GitHub repository for this folder.
2. Upload or push these project files to the repository.
3. Go to `https://vercel.com`.
4. Sign in and choose **Add New... > Project**.
5. Import the GitHub repository.
6. Keep the default framework setting. Vercel should treat this as a static site.
7. Leave build command, output directory, and install command empty unless Vercel fills them automatically.
8. Click **Deploy**.
9. When the deploy finishes, open the Vercel URL.

### Option B: Deploy with the Vercel CLI

1. Install Node.js if it is not already installed.
2. Open a terminal in this folder.
3. Run:

   ```bash
   npx vercel
   ```

4. Follow the login and project setup prompts.
5. To publish to production after checking the preview URL, run:

   ```bash
   npx vercel --prod
   ```

No environment variables are required for this site.

## Test after deployment

After Vercel gives you a public URL:

1. Open the deployed URL on desktop.
2. Open the deployed URL on mobile, or use your browser's mobile preview mode.
3. Confirm the page loads at the root URL, for example `https://your-project.vercel.app/`.
4. Click the `EN` and `KR` language buttons.
5. Confirm English text appears in English mode.
6. Confirm Korean text appears in Korean mode.
7. Click every English CTA and confirm it opens `https://tally.so/r/2EOOE9`.
8. Click every Korean CTA and confirm it opens `https://tally.so/r/jaGN24`.
9. Submit one test response in each Tally form if you are comfortable deleting those test responses later.
10. Confirm the test responses appear in Tally.

## Checklist before sharing with early users

- The deployed page opens without errors.
- The page looks acceptable on desktop.
- The page looks acceptable on mobile.
- The English/Korean language toggle works.
- Every English CTA opens the English Tally form.
- Every Korean CTA opens the Korean Tally form.
- The Tally forms ask the questions you want to ask early users.
- You know where Tally responses will be collected.
- No secrets or API keys are included in the code.
- The website code does not store user data.
- The PPTX report template is ready to fill manually after responses arrive.
