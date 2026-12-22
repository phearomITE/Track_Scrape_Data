# Cambodia commune boundary source

`CambodiaCommuneBoundaries.geojson` is the Cambodia ADM3 commune boundary
dataset published by the Ministry of Economy and Finance Open Data Portal.
The portal states that the WGS84 boundaries were provided by the Department of
Geography of the Ministry of Land Management, Urbanization and published by
OCHA.

Source page:
https://data.mef.gov.kh/datasets/pd_66c2f89949eb6c00013c1385

Downloaded file endpoint:
https://data.mef.gov.kh/api/v1/public-datasets/pd_66c2f89949eb6c00013c1385/file

The exporter uses `ADM3_PCODE` as the unique commune key. Two or more map pins
inside the same polygon therefore count as one commune for the same Telegram
user.
