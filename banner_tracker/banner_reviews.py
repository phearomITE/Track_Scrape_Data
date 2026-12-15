"""Audited per-message Banner reviews; raw Telegram records stay unchanged."""
from functools import lru_cache
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
import json

@lru_cache(maxsize=1)
def reviewed_messages():
    path=Path(__file__).resolve().parents[1]/'config/banner_message_reviews.json'
    if not path.is_file():return {}
    records=json.loads(path.read_text(encoding='utf-8')).get('reviews',[])
    result={}
    for record in records:
        key=(int(record['group_id']),int(record['message_id']))
        if key in result:raise ValueError(f'Duplicate Banner review: {key}')
        if record['action'] not in {'QUANTITIES','EXCLUDE'}:raise ValueError('Unknown Banner review action')
        if record['action']=='QUANTITIES' and any(not isinstance(v,int) or v<=0 for v in record['items'].values()):raise ValueError('Reviewed Banner quantities must be positive integers')
        result[key]=record
    return result

def review_for_form(form):
    form=dict(form)
    review=reviewed_messages().get((int(form['group_id']),int(form['message_id'])))
    if review is None:return None
    value=form.get('submitted_at')
    try:
        stamp=value if isinstance(value,datetime) else datetime.fromisoformat(str(value))
        if stamp.tzinfo:stamp=stamp.astimezone(ZoneInfo('Asia/Phnom_Penh'))
    except (ValueError,TypeError):return None
    banner=form.get('original_banner_text',form.get('banner','')) or ''
    if (stamp.date().isoformat()!=review['date'] or str(form.get('dealer','')).strip().upper()!=review['dealer'] or str(banner).strip()!=review['original_banner_text'].strip()):return None
    return review

def reviewed_items(form, items):
    review=review_for_form(form)
    if review is None or review['action']!='QUANTITIES':return items
    from .parser import BannerItem
    return [BannerItem(name,qty,review['original_banner_text']) for name,qty in review['items'].items()]

def reviewed_detail_rows(forms,details):
    approved={}
    for form in forms:
        review=review_for_form(form)
        if review and review['action']=='QUANTITIES':approved[(int(form['group_id']),int(form['message_id']))]=review
    if not approved:return list(details)
    result=[dict(d) for d in details if (int(d['group_id']),int(d['message_id'])) not in approved]
    for (gid,mid),review in approved.items():
        for brand,qty in review['items'].items():result.append(dict(group_id=gid,message_id=mid,banner_name=brand,quantity=qty,status='OK',original_token=review['original_banner_text']))
    return result
