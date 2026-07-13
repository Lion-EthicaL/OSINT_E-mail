
# Email OSINT Crawler 🕷️

An advanced Python tool to crawl domains, extract emails, and perform OSINT analysis using Serpstack and MailboxValidator APIs.

## 🚀 Features
- Fast Website Crawling & Link Discovery.
- E-mail Extraction using Optimized Regex.
- E-mail Verification (Free/Disposable check via MailboxValidator).
- Automated Google OSINT Search via Serpstack.
- Beautiful Excel Report Generation (`.xlsx`).

## 🛠️ Installation

```bash
git clone https://github.com/Lion-EthicaL/OSINT_E-mail.git
cd YOUR_REPO_NAME
pip install -r requirements.txt --break-system-packages
```

## 🔑 API Configuration
Create a `key.txt` file in the root directory with your API keys structured exactly like this:
```text
SERPSTACK_API_KEY:your_serpstack_key_here
MAILBOXVALIDATOR_API_KEY:your_mailboxvalidator_key_here
```

## 📖 Usage
```bash
# Crawl a domain without verification
python3 E-mail.py -d example.com -vs no-verification

# Crawl a domain with full verification
python3 E-mail.py -d example.com -vs mailbox

# Run OSINT on a single email
python3 E-mail.py -sm target@example.com -vs no-verification
```

![Tool Screenshot](Screenshot_E-mail.jpg)
