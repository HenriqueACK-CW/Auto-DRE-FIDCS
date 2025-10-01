# 🌟 Quick Start Guide - Apps Script with Context7

## 🚀 Get Started in 5 Minutes

### Option 1: Direct in Browser (Easiest)

1. **Open Google Apps Script**
   ```
   🌐 Go to: https://script.google.com
   ```

2. **Create New Project**
   - Click **New Project** button
   - Name it: "Context7 Integration"

3. **Copy Project Files**
   - Copy content from `Code.js` → paste into `Code.gs`
   - File > New > Script file > name it `Utils` → paste `Utils.js` content
   - File > New > HTML file > name it `Index` → paste `Index.html` content
   - File > New > HTML file > name it `Settings` → paste `Settings.html` content

4. **Update Manifest**
   - View > Show manifest file
   - Replace content with `appsscript.json`

5. **Deploy**
   - Deploy > New Deployment
   - Type: Web app
   - Execute as: Me
   - Access: Anyone
   - Click **Deploy**
   - Copy the Web App URL 🎉

### Option 2: Using Command Line (For Developers)

```bash
# 1. Install Clasp
npm install -g @google/clasp

# 2. Login
clasp login

# 3. Navigate to project
cd appscript-context7-project

# 4. Create Apps Script project
clasp create --type webapp --title "Context7 Apps Script"

# 5. Push files
clasp push

# 6. Open in browser
clasp open
```

## 🎯 First Steps After Setup

### 1. Test in Google Sheets

1. Open any Google Spreadsheet
2. Refresh the page
3. Look for menu: **Context7 Integration**
4. Try: **Context7 Integration > Import Data**

### 2. Access Web Interface

1. Go to your Web App URL
2. Try the different tabs:
   - **Data Form**: Submit test data
   - **API Test**: Test API calls
   - **Features**: Try various integrations

### 3. Configure Settings

1. In Sheets: **Context7 Integration > Settings**
2. Or in Code.js, update:
   ```javascript
   const CONFIG = {
     SPREADSHEET_ID: 'your-id-here'
   };
   ```

## 🎆 Cool Features to Try

### 📊 Process Spreadsheet Data
```javascript
// In any cell, use custom menu:
// Context7 Integration > Run Analysis
```

### 📧 Send Automated Emails
```javascript
// Modify the processForm function to send emails
MailApp.sendEmail(email, subject, body);
```

### 📁 Export to Google Drive
```javascript
// Use the Export Data menu option
// Files are saved as CSV in your Drive
```

### 🌐 Fetch External Data
```javascript
// The Import Data function fetches from APIs
// Modify the URL in importData() function
```

## 🤔 Common Questions

**Q: How do I find my Spreadsheet ID?**
A: Open your spreadsheet → Look at URL: `https://docs.google.com/spreadsheets/d/[THIS_IS_YOUR_ID]/edit`

**Q: Web app shows "Authorization required"?**
A: Click the link → Review permissions → Allow access

**Q: How to see logs?**
A: View > Logs (or press Ctrl+Enter)

**Q: How to schedule automatic runs?**
A: Triggers > Add Trigger > Choose function and schedule

## 🌈 Next Steps

1. **Customize Functions**: Modify `Code.js` for your needs
2. **Style the UI**: Edit `Index.html` CSS
3. **Add Libraries**: Services > Add a service
4. **Create Triggers**: Automate with time-based triggers
5. **Share**: Deploy > Manage Deployments > Share URL

## 🎉 Success Checklist

- [ ] Project created in Apps Script
- [ ] Files copied successfully
- [ ] Web app deployed
- [ ] Menu appears in Google Sheets
- [ ] Web interface loads
- [ ] Test form submission works
- [ ] Data saves to spreadsheet

## 🆘 Need Help?

- 📖 Check the full [README.md](README.md)
- 🔍 Use Context7 documentation in the project
- 👥 Ask the community
- 🛫 Explore [Google Apps Script Docs](https://developers.google.com/apps-script)

---

**You're all set! Start building amazing automations!** 🚀
