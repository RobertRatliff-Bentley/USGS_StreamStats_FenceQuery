# Web services used by USGS StreamStats Fence Query

These are the websites the tool contacts and what each one does. The tool needs internet access to these hosts; if your network uses a firewall or proxy allow-list, add the hosts in rows 1–13.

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
