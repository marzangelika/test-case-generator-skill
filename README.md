# 🧪 Test Case Generator — Claude Skill

A Claude AI skill that automatically generates professional QA test cases in Excel (`.xlsx`) from user stories written in the **"As a... I want... So that..."** format.

## ✨ What it does

Paste a user story → get a ready-to-use Excel file with full test case documentation.

**Generated Excel columns:**
| Column | Description |
|--------|-------------|
| TC-ID | Unique test case identifier (TC-001, TC-002...) |
| Test Title | Short, descriptive test name |
| Preconditions | Required setup before test execution |
| Test Steps | Numbered, actionable steps |
| Test Data | Concrete input values |
| Expected Result | Specific, verifiable outcome |
| Status | Left empty for tester to fill (Pass/Fail/Blocked/Not Run) |
| Priority | High / Medium / Low |
| Test Type | Positive / Negative / Edge Case |

**Coverage per user story:**
- ✅ Minimum 3 Positive tests (happy path)
- ❌ Minimum 3 Negative tests (invalid inputs, error states)
- ⚠️ Minimum 2 Edge Case tests (boundary values, special characters)

## 🚀 How to install

### In Claude.ai (browser)
1. Go to [claude.ai](https://claude.ai) in your browser
2. **Settings → Capabilities** → enable **"Code execution and file creation"**
3. **Customize → Skills** → click **"Add skill"**
4. Upload the `test-case-generator` folder
5. Done! 🎉

### In Claude Code (terminal)
```bash
# Clone this repo
git clone https://github.com/YOUR_USERNAME/test-case-generator
# Copy to your Claude skills folder
cp -r test-case-generator ~/.claude/skills/
```

## 💬 How to use

Once installed, simply paste your user story in the chat:

```
As a registered user
I want to log in with my email and password
So that I can access my account dashboard

Generate test cases.
```

Claude will automatically generate and download an Excel file with all test cases.

## 📋 Example output

![Example Excel output](example.png)

| TC-ID | Test Title | Preconditions | Test Steps | Test Data | Expected Result | Status | Priority | Test Type |
|-------|-----------|---------------|------------|-----------|-----------------|--------|----------|-----------|
| TC-001 | Login with valid credentials | User has an active account | 1. Open login page... | email: user@test.com | User redirected to dashboard | | High | Positive |
| TC-004 | Login with incorrect password | User has an active account | 1. Open login page... | password: WrongPass1 | Error: 'Invalid email or password' | | High | Negative |
| TC-007 | Account locked after too many attempts | User has an active account | 1. Enter wrong password 5 times... | password: WrongPass (x5) | Account locked or CAPTCHA shown | | High | Edge Case |

## 🛠️ Built with

- [Claude AI](https://claude.ai) — Anthropic's AI assistant
- [Claude Skills](https://support.claude.com/en/articles/12512198-how-to-create-custom-skills) — reusable AI workflows
- Python `openpyxl` — Excel file generation

## 📄 License

MIT — free to use and modify.
