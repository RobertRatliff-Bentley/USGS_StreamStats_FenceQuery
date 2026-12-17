# USGS StreamStats & VDOT Hydrology - Fence Query

Created by Robert Ratliff.

**Website:** https://robertratliff-bentley.github.io/USGS_StreamStats_FenceQuery/ (screenshots, features, install and web services).

This MicroStation 2026 tool delineates USGS StreamStats watersheds for culvert locations, clips NHDPlus streams, and computes VDOT hydrology (Rational and other methods). It draws the basins, markers, flowpaths, raindrop paths and tables in the active DGN.

The tool comes in two versions with the same features and layout:

| Edition | Version | File |
|---|---|---|
| Python (MSPy / Tkinter) | v2.2.0 | `python/USGS_StreamStats_FenceQuery.py` |
| VBA | v1.0.1 | `vba/USGS_StreamStats_VDOT.mvba` (source in `vba/src/`) |

## Install
The easiest way:

1. Download `USGS_StreamStats_FenceQuery_Setup_v2.2.0.zip` from Releases and unzip it.
2. Close MicroStation.
3. Double-click `Install.bat`.

It installs the Python libraries offline and copies both tools to your Macros folder. The installer source is in `installer/`.

Manual install:
Copy the files to your MicroStation macros folder, for example `...\WorkSets\<WorkSet>\Standards\Macros\`.

- **Python:** key in `python load "<path>\USGS_StreamStats_FenceQuery.py"`. These packages are optional: `pyproj`, `shapely`, `openpyxl` (Excel export).
- **VBA:** key in `vba load USGS_StreamStats_VDOT`, then `vba run StreamStatsShow`. The `.bas`/`.cls`/`.frm`/`.frx` files in `vba/src/` are the project's source, exported from the `.mvba`.

## Drawing levels
Everything the tool draws goes on these levels:

- `USGS_NHD_Streams_Clipped`
- `USGS_NHD_Streams_Labels`
- `USGS_NHD_Flow_Arrows`
- `USGS_StreamStats_Basin`
- `USGS_StreamStats_Point`
- `USGS_Culvert_Inlet`
- `USGS_Longest_Flowpath`
- `USGS_Raindrop_Path`
- `USGS_StreamStats_Table`
- `USGS_Fence_Boundary`

The header's **Delete All** button deletes everything on these levels and clears the fence, after asking you to confirm. MicroStation Undo restores the deleted elements.

## Data sources
The tool pulls data from the web services below. The same table is in [docs/WEB_SERVICES.md](docs/WEB_SERVICES.md). If your network uses a firewall or proxy allow-list, allow the hosts in rows 1–13.

| # | Website / endpoint | Owner | Data or service | How the script uses it | Role |
|---|---|---|---|---|---|
| 1 | `streamstats.usgs.gov/pourpoint/v2/snap/streamgrid/` | USGS | Snaps a point to the stream grid | Moves each culvert point onto the nearest StreamStats stream cell so the delineation starts on the stream | Required |
| 2 | `streamstats.usgs.gov/ss-delineate/v1/delineate/sshydro/` | USGS | Watershed delineation | Returns the drainage area boundary, which is drawn as a shape in the DGN | Required |
| 3 | `streamstats.usgs.gov/ss-hydro/v1/basin-characteristics/calculate` | USGS | Basin characteristics | Gets drainage area, slope, land use and other values for the summary tables | Required |
| 4 | `streamstats.usgs.gov/ss-hydro/v1/additional-features/calculate` | USGS | Extra features | Gets the longest flowpath, used for length and time of concentration | Required |
| 5 | `streamstats.usgs.gov/nssservices` (`/regions`, `/regressionregions/bylocation`) | USGS | National Streamflow Statistics (NSS) | Finds the regression region and calculates peak flows (Q2–Q500) | Required for peak flows |
| 6 | `api.water.usgs.gov/nldi` (`/linked-data`, `/comid/position`, `nldi-flowtrace`) | USGS | Hydrologic network linking (NLDI) | Finds the NHDPlus reach ID (COMID) and traces the stream line through the culvert | Supporting |
| 7 | `hydro.nationalmap.gov/arcgis/rest/services/nhd` and `/NHDPlus_HR` | USGS | NHD and NHDPlus HR stream lines | Draws streams and flow-direction arrows near each culvert | Supporting |
| 8 | `elevation.nationalmap.gov/.../3DEPElevation/ImageServer/getSamples` | USGS | 3DEP elevation | Samples ground elevations along the flowpath to calculate channel slope | Supporting |
| 9 | `hdsc.nws.noaa.gov/cgi-bin/hdsc/new/cgi_readH5.py` | NOAA | Atlas 14 rainfall frequency | Gets rainfall intensities for the Rational Method (Q = CiA) | Required for the Rational Method |
| 10 | `www.mrlc.gov/geoserver/ows` | MRLC | NLCD 2021 land cover | Gets land cover percentages, used to calculate the runoff coefficient C | Primary |
| 11 | `api.epa.gov/StreamCat/streams/metrics` | EPA | StreamCat watershed metrics | Backup land cover source if NLCD fails | Fallback |
| 12 | `sdmdataaccess.sc.egov.usda.gov/Tabular/post.rest` | USDA NRCS | SSURGO soils database | Gets hydrologic soil groups (A–D), used for C values and curve numbers | Primary |
| 13 | `casoilresource.lawr.ucdavis.edu` | UC Davis | SoilWeb soil data | Backup soil group source if SSURGO fails | Fallback |
| 14 | `pubs.usgs.gov/publication/...` | USGS | Reports SIR 2014-5090 and WSP 01C | Cited in the table notes only | Not called |
| 15 | `www.vdot.virginia.gov` | VDOT | Drainage Manual | Cited in the table notes only | Not called |
| 16 | `maps.google.com/mapfiles/kml/...` | Google | Map icons | Icon links written into KML exports; Google Earth loads them when the file is opened | Not called |
| 17 | `www.opengis.net/kml/2.2`, `/EPSG/0/4326` | OGC | Standards labels | KML format and coordinate system (WGS84) labels in export files | Not called |

**Column meanings**
- **Website / endpoint:** the web address the script sends requests to.
- **Owner:** the agency or organization that runs the service.
- **Data or service:** what the service provides.
- **How the script uses it:** where the result shows up in the script.
- **Role:**
  - *Required:* the related calculation fails without this service.
  - *Supporting:* adds extra detail.
  - *Primary* and *Fallback:* the fallback is used only when the primary source fails.
  - *Not called:* only text written into tables or export files.
