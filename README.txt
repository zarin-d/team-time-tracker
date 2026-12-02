TEAM TIME TRACKER - SETUP (no admin rights needed)

STEP 1 - Put the files online (free, about 10 minutes)
  1. Make a free account at github.com
  2. Click "+" (top right) > New repository
     Name: team-time-tracker    Public    > Create repository
  3. Click "uploading an existing file" and drag in EVERYTHING from this folder
     (including the "assets" folder). Click "Commit changes".
  4. Settings > Pages > Branch: main, folder: / (root) > Save
     Wait 1-2 minutes. Your address will be:
     https://zarin-d.github.io/team-time-tracker/

STEP 2 - Fix the manifest
  Open manifest.xml in Notepad > Edit > Replace
  Replace  zarin-d  with your real GitHub user name > Replace All > Save

STEP 3 - Add it to Excel Online (test on the EXPERIMENT copy first)
  1. Open the experiment workbook in Excel Online
  2. Home > Add-ins > More Add-ins > My Add-ins
  3. Click "Upload My Add-in" > choose manifest.xml > Upload
     (If there is no "Upload My Add-in" option, your company has blocked it
      and an admin will need to install it instead.)
  4. Click "Time Tracker" on the Home tab, type your name, click Start.

Each team member does Step 3 once (they can use the same manifest.xml file).

WHERE THE DATA GOES
  Hidden sheets inside the workbook: TT_Log_<name> and TT_Items_<name>.
  Nothing leaves the workbook. Only File IDs and times are saved.
  Report tab > "Full report to a sheet" creates a TT_Report sheet.

CHANGING ACTIVITIES OR COUNTS
  Edit config.js (column letters), then upload it to GitHub again.
