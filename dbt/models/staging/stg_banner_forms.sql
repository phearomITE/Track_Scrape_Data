select group_id, message_id, submitted_at,
       upper(trim(region)) as region, upper(trim(dealer)) as dealer,
       sender_id, nullif(trim(sender_name),'') as sender_name,
       nullif(trim(outlet_name),'') as outlet_name, phone, outlet_type,
       latitude, longitude, gps_status, parse_status, product_display, remark_issues
from {{ source('silver','banner_form') }}
