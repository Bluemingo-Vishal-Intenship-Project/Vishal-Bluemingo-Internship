# How to Push to GitHub - Simple Steps

## Step 1: Get Your Personal Access Token

1. **Go to GitHub Settings:**
   - Open: https://github.com/settings/tokens
   - Or: Click your profile picture → Settings → Developer settings → Personal access tokens → Tokens (classic)

2. **Create New Token:**
   - Click **"Generate new token"** → **"Generate new token (classic)"**
   - **Note:** Give it a name like "Email Automation Project"
   - **Expiration:** Choose "No expiration" or "90 days"
   - **Select scopes:** Check the box for **"repo"** (this gives full repository access)
   - Scroll down and click **"Generate token"**

3. **Copy the Token:**
   - ⚠️ **IMPORTANT:** Copy the token immediately! You won't see it again.
   - It will look like: `ghp_xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx`

## Step 2: Push Your Code

### Method 1: Using Command Line (Recommended)

1. Open PowerShell or Command Prompt
2. Navigate to your project:
   ```bash
   cd "e:\email system\email automation system"
   ```

3. Push to GitHub:
   ```bash
   git push -u origin main
   ```

4. When prompted:
   - **Username:** Enter your GitHub username
   - **Password:** Paste your Personal Access Token (NOT your GitHub password!)

### Method 2: Using the Batch File

1. Double-click `push_to_github.bat`
2. When prompted, enter:
   - **Username:** Your GitHub username
   - **Password:** Your Personal Access Token

## Step 3: Verify

After pushing, check your repository:
https://github.com/Bluemingo-Vishal-Intenship-Project/Vishal-Bluemingo-Internship

You should see all your files there!

## Troubleshooting

### "Permission denied" error?
- Make sure you're using a Personal Access Token, not your GitHub password
- Make sure the token has "repo" scope selected

### "Repository not found" error?
- Make sure you have write access to the repository
- Check the repository URL is correct

### Can't find the token page?
- Direct link: https://github.com/settings/tokens
- Or: GitHub → Your Profile → Settings → Developer settings → Personal access tokens → Tokens (classic)

## What Gets Pushed?

✅ All source code files
✅ README.md
✅ config.example.py (template)
✅ Requirements.txt
✅ All documentation

❌ config.py (excluded - contains your credentials)
❌ build/ folder (excluded)
❌ dist/ folder (excluded)

## After Pushing

Your repository will be public and others can:
1. Clone it: `git clone https://github.com/Bluemingo-Vishal-Intenship-Project/Vishal-Bluemingo-Internship.git`
2. Install dependencies: `pip install -r requirements.txt`
3. Copy `config.example.py` to `config.py` and add their credentials
4. Run: `python desktop_app.py`

