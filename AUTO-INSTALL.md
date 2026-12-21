# RepLog auto-install: one-time setup (about 15 minutes)

After this, Claude puts each new RepLog build on GitHub and it installs itself:
`index.html` goes live through GitHub Pages, and a GitHub Action pushes `Code.gs` into Apps Script
and publishes a new version of the same deployment (your web address stays the same).
All you do afterwards is check the version in RepLog > Settings.

## 1. Give Claude access to the repo
Done.

## 2. Turn on the Apps Script API (once per Google account)
Open https://script.google.com/home/usersettings and switch **Google Apps Script API** to **On**.

## 3. Make the Google sign-in token
You need to run one command once. The easiest place is GitHub's own online terminal, nothing to install:
1. On github.com, open your RepLog repository, press the green **Code** button > **Codespaces** > **Create codespace on main**.
2. In the terminal at the bottom, run:
   `npx -y @google/clasp@2.4.2 login --no-localhost`
3. Open the link it prints, sign in with the Google account that owns the RepLog Sheet and allow access.
   The browser then lands on a page that "can't be reached" (that is expected): copy the whole address
   from the address bar (it starts with `http://localhost`), paste it into the terminal, press Enter.
   (If Google shows a code instead, paste the code.)
4. Run `cat ~/.clasprc.json` and copy everything it prints (starts with `{"token":`).
5. Close the codespace and delete it (github.com/codespaces > ... > Delete), so the token is not left there.

## 4. Add the secrets and variables to the repo
Repository > **Settings > Secrets and variables > Actions**.
- **Secrets** tab > New repository secret:
  - `CLASPRC_JSON` = what you copied in step 3.4
  - `INVITE_CODE` = your RepLog invite code (the one new users type; it is kept out of the public repo)
- **Variables** tab > New repository variable:
  - `SCRIPT_ID` = Apps Script editor > Project Settings (gear) > **Script ID**
  - `DEPLOYMENT_ID` = the part of your RepLog web address between `/s/` and `/exec`
    (Claude already knows it: it is in SCRIPT_URL in index.html)

## 5. First run
Repo > **Actions** > **Deploy RepLog script** > **Run workflow**. Green tick = installed.
Then open RepLog > Settings: it shows the app version and the script version.
After that, every new Code.gs that Claude puts in `apps-script/` installs itself.

## Good to know
- The repo is public if it serves GitHub Pages. That is why the invite code comes from a secret.
  Your API keys and the Claude food key are never in the code (they live in Script Properties).
- If the Google token ever stops working (for example you changed your Google password),
  repeat step 3 and replace the `CLASPRC_JSON` secret.
- You can still install by hand any time (replace Code.gs, Deploy > Manage deployments > New version).
