# 🔧 Troubleshooting Guide

## Common Issues and Solutions

### ❌ "Utils is not defined" Error

**Problem:** You're getting "Utils is not defined" when running the system test.

**Solution:**
1. **Make sure all files are properly added to your Apps Script project:**
   ```
   ✅ Code.js → Code.gs
   ✅ Utils.js → Utils.gs  
   ✅ HelperFunctions.js → HelperFunctions.gs
   ✅ EmailProcessors.js → EmailProcessors.gs
   ✅ Consolidation.js → Consolidation.gs
   ✅ Index.html → Index.html
   ✅ Settings.html → Settings.html
   ```

2. **Verify file loading order:**
   - Run `Context7 Integration > Verify Setup` from the menu
   - This will tell you which files are missing

3. **Check the manifest:**
   - Go to `View > Show manifest file`
   - Copy content from `appsscript.json` into the manifest

### 🔍 Quick Diagnosis Steps

1. **First, run Setup Verification:**
   ```
   Context7 Integration > Verify Setup
   ```

2. **If that passes, run the System Test:**
   ```
   Context7 Integration > Run System Test
   ```

3. **Check the execution log:**
   - Press `Ctrl+Enter` or go to `View > Logs`
   - Look for error messages

### 📋 Setup Checklist

- [ ] All 5 `.js` files copied as `.gs` files
- [ ] All 2 `.html` files copied as HTML files  
- [ ] `appsscript.json` content copied to manifest
- [ ] Project saved and refreshed
- [ ] Menu appears in Google Sheets
- [ ] Setup verification passes

### 🚨 Common File Issues

**Issue:** Functions not found
**Fix:** Make sure file names match exactly:
- `Code.gs` (not `Code.js`)
- `Utils.gs` (not `Utils.js`)

**Issue:** Permissions error
**Fix:** Copy the entire `appsscript.json` content to your manifest

**Issue:** Menu doesn't appear
**Fix:** Refresh the Google Sheets page after saving your Apps Script project

### 💡 Pro Tips

1. **Always run "Verify Setup" first** - it will catch most issues
2. **Check the logs** - Press Ctrl+Enter to see detailed error messages
3. **Save and refresh** - After making changes, save the Apps Script project and refresh your Google Sheets

### 🆘 Still Having Issues?

1. **Double-check file structure** in your Apps Script project
2. **Run the verification function** from the script editor directly
3. **Check the console logs** for detailed error messages
4. **Make sure you're using a Google Spreadsheet** (not Excel or other formats)

---

## Quick Fix Commands

Run these in the Apps Script editor to diagnose:

```javascript
// Test 1: Check if Utils is available
console.log('Utils available:', typeof Utils !== 'undefined');
console.log('Logger available:', typeof Logger !== 'undefined');

// Test 2: List all available functions
console.log('Available functions:', Object.getOwnPropertyNames(this).filter(name => typeof this[name] === 'function'));

// Test 3: Run setup verification
verifySetup();
```
