# WeatherScope

**Analysis software for a home weather station's daily records.**

Part of the [Lichfield Radio Observatory](https://github.com/Lichfield-Radio-Observatory) software collection.
Author: Andrew Thornett · Website: [astronomy.me.uk](https://astronomy.me.uk) · Contact: **contact@astronomy.me.uk**

Current version: **V2.6 BETA (22 December 2026)** · Platform: **Windows 10 and Windows 11**

---

## ⚠️ BETA software – disclaimer

WeatherScope is amateur-produced software and is kept permanently in beta. It comes with **no guarantees of any kind**: no guarantee that it works correctly or that its results are right, and no guarantee of security. The author accepts **no liability for any damage or loss**, however caused, from using it. **Use it at your own risk.** The forecasting tools are for interest and education only and must not be used for any decision that affects safety.

Please report any problems you find to **contact@astronomy.me.uk**.

## Licence

Copyright © 2026 Andrew Thornett.

WeatherScope is free software: you can redistribute it and/or modify it under the terms of the **GNU Affero General Public License, version 3 (AGPL-3.0)**, as published by the Free Software Foundation. It is distributed in the hope that it will be useful, but WITHOUT ANY WARRANTY; without even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. The full licence is in [LICENSE.txt](LICENSE.txt); licences of the libraries it uses are in [THIRD_PARTY_LICENCES.txt](THIRD_PARTY_LICENCES.txt).

## What it does

WeatherScope reads a station's monthly Excel workbooks (.xls, .xlsx) or CSV files exactly as they are kept – the files are never changed – and turns the daily observations into checks, summaries, charts, statistics and draft documents.

| Area | Features |
| --- | --- |
| Data and checks | Reads monthly register workbooks; quality checks with a check list of doubtful readings for the observers to confirm; checked data saved as Excel or CSV |
| Summaries | Monthly, seasonal and annual summaries; records, top ten, "on this day" |
| Analysis | 43 analyses with keys: temperature, rainfall, wet and dry spells, drought index, pressure, wind rose, cloud, sun and more |
| Chart builder | Overlay any elements on one chart, with separate scales, running means and year-on-year comparison |
| Statistics | Trend tests, return periods, comparison with reference weather and Met Office station data |
| Forecasting | Simple forecasting tools (analogue, climatology, regression) with fair hindcast scores – for interest only |
| Downloads | Reference weather, forecasts, neutron-monitor data |
| Satellite images | Built-in Satellite Weather Viewer V1.3 with an illustrated satellite and product guide |
| Output | Draft reports, papers and presentations (Word, PowerPoint, HTML) |

Details are in the user manuals (Word and web-page copies in `Manuals`), which also open from the Manual tab of each edition.

## Download and install (Windows 10 / 11)

Download this repository (green **Code** button > **Download ZIP**) and unzip it anywhere.

**Standalone edition** (no GNU Radio needed)

1. Install Python 3.8 or later from [python.org](https://www.python.org) and tick "Add Python to PATH".
2. Double-click `WeatherScope_V2.6_Standalone\Install_WeatherScope.bat` (once) to install the Python packages.
3. Double-click `WeatherScope_V2.6_Standalone\Run_WeatherScope_V2.6_221226.bat`.
4. On the Data tab, Browse to the folder of monthly files.

`Make_offline_install_archive.bat` prepares an install for a computer with no internet; `Build_EXE.bat` makes a single .exe with PyInstaller.

**GNU Radio Companion editions**

1. Install GNU Radio 3.10 for Windows with radioconda.
2. Open `WeatherScope_V2.6_GRC\WeatherScope_V2.6_221226.grc` in GNU Radio Companion and press Execute (F6). On the Data tab press "Install missing packages" once.
3. `WeatherScope_V2.6_GRC_small_blocks\WeatherScope_V2.6_221226_small_blocks.grc` is the same program split into 31 single-job blocks, for seeing how it works.

Needs numpy, pandas, scipy, matplotlib and PyQt5 (all in radioconda) and xlrd; optional python-docx, python-pptx, openpyxl and pillow. See `README_V2.6_221226.txt` for more.

## Contents

| Folder or file | What it is |
| --- | --- |
| `WeatherScope_V2.6_Standalone` | Standalone edition (Python program, install and start-up batch files, manual) |
| `WeatherScope_V2.6_GRC` | GNU Radio Companion edition (the whole program is stored inside the flowgraph), with manual |
| `WeatherScope_V2.6_GRC_small_blocks` | GNU Radio Companion edition in 31 labelled blocks, with manual |
| `Manuals` | All manuals (Word and web page), the Satellite Weather Viewer manual and the Satellite & Product Guide |
| `README_V2.6_221226.txt` | Installation notes |
| `CHANGELOG.txt` | Version history |
| `LICENSE.txt` | GNU AGPL-3.0 |
| `THIRD_PARTY_LICENCES.txt` | Licences of the libraries used |

## No weather data included

This repository holds the software only. No station's observations are included; the screenshots in the manuals were made with made-up example data.
