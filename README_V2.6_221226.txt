WeatherScope V2.6  (221226)  -  BETA
Analysis of a home weather station's daily records
Andrew Thornett - astronomy.me.uk
Copyright (c) 2026 Andrew Thornett. Free software under the GNU Affero General Public License
version 3 (AGPL-3.0), with NO WARRANTY - see LICENSE.txt.

Written for a home weather station. Reads the monthly Excel workbooks
exactly as they are kept (they are never changed) and gives: quality checks, monthly / seasonal /
annual summaries, records, 43 analyses with keys, a chart builder for overlays, statistics and
trend tests, simple forecasting tools, comparison with reference and Met Office data, the built-in
Satellite Weather Viewer, neutron-monitor data, and draft reports, papers and presentations.

WeatherScope_V2.6_Standalone\
    WeatherScope_V2.6_221226.py                      the program (no GNU Radio needed)
    Install_WeatherScope.bat      FIRST TIME: installs the Python packages
    Run_WeatherScope_V2.6_221226.bat                 starts the program
    Make_offline_install_archive.bat   for a computer with no internet
    Build_EXE.bat                 makes a single .exe with PyInstaller
WeatherScope_V2.6_GRC\
    WeatherScope_V2.6_221226.grc                     GNU Radio edition:  Start Trigger ==> Throttle ==> WeatherScope ==> Tag Debug
WeatherScope_V2.6_GRC_small_blocks\
    WeatherScope_V2.6_221226_small_blocks.grc        31 single-job blocks joined by bold stream lines, for seeing how it works
Manuals\
    One Word manual (and web-page copy) per edition - each is also built into its program (Manual tab).

QUICK START (stand-alone)
  1. Double-click Install_WeatherScope.bat (once).
  2. Double-click Run_WeatherScope_V2.6_221226.bat.
  3. Data tab: Browse to the folder of monthly files. It loads and is remembered.
  4. Analysis tab: click any analysis. Reports tab: Make the document.

QUICK START (GNU Radio 3.10, radioconda)
  Open the .grc in GNU Radio Companion and press Execute (F6). On the Data tab press
  "Install missing packages" once (adds xlrd for .xls files), then Browse to the data folder.

Needs Python 3.8+ with numpy, pandas, scipy, matplotlib, pyqt5 (all in radioconda) and xlrd;
optional python-docx, python-pptx, openpyxl, pillow. Designed for Windows 10 and 11.
Suggested location: D:\WeatherScope by A Thornett      Output: D:\WeatherScope_Output

DISCLAIMER - BETA SOFTWARE
WeatherScope is amateur-produced software and is kept permanently in BETA. It is provided as it
is, with no guarantees of any kind - no guarantee that it works correctly, that its results are
right, or that it is secure. The author accepts no liability for any loss or damage, however
caused, arising from its use. Use it entirely at your own risk. The forecasting tools are for
interest and education only and must not be used for any decision that affects safety. Please
report any problems via astronomy.me.uk so that they can be fixed.
