select group_id,message_id,upper(trim(banner_name)) banner_name,
       greatest(quantity,0) quantity,status
from {{ source('silver','banner_detail') }}
