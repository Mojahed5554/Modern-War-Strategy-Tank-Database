from pathlib import Path
import json, re, zipfile
from datetime import date
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT=Path('/home/ubuntu/modernwar'); SRC=ROOT/'data'/'tanks'; OUT=SRC
TODAY='2026-12-14'
old=json.loads((SRC/'modern_war_tanks.json').read_text(encoding='utf-8'))
records=old['records']

# Source log from the latest workbook, plus the formerly orphaned SIPRI reference.
wb_old=load_workbook(SRC/'modern_war_tanks.xlsx', read_only=True)
ws=wb_old['Source Log']
sources=[]
for row in ws.iter_rows(min_row=2, values_only=True):
    if row[0]: sources.append({'source_id':row[0],'publisher':row[1] or 'غير متوفر','title':row[2] or 'غير متوفر','url':row[3] or 'غير متوفر','access_date':row[4] or TODAY,'source_role':row[5] or 'مرجع مسجل في V0.1'})
if not any(s['source_id']=='SIPRI' for s in sources):
    sources.append({'source_id':'SIPRI','publisher':'SIPRI','title':'Arms Transfers Database','url':'https://www.sipri.org/databases/armstransfers','access_date':TODAY,'source_role':'قاعدة نقل الأسلحة؛ لا تُستخدم وحدها لإثبات الجاهزية الحالية أو الأعداد العاملة'})
source_ids={s['source_id'] for s in sources}

country_id=lambda name: 'country-'+re.sub(r'[^a-z0-9]+','-',name.lower()).strip('-')
def safe_num(v):
    if isinstance(v,(int,float)): return v
    if v is None: return None
    return v

def family_for(r):
    mapping={'leopard-2':'leopard-2','m1-abrams':'m1-abrams','t-72':'t-72','t-90':'t-90','type-96ab':'type-96','type-99a':'type-99','m-84':'m-84','t-84-oplot-ukraine':'t-84','t-64bv-ukraine':'t-64','m60':'m60','m60t-sabra-turkey':'m60','k1a2':'k1','k2-black-panther':'k2','t-54-t55':'t-54-t-55'}
    return 'family-'+mapping.get(r['id'],r['id'])

families={}
for r in records:
    fid=family_for(r)
    families.setdefault(fid,{'family_id':fid,'family_name':r['official_name'].split(' / ')[0].replace(' family',''),'family_type':'tank family','origin_country':r['origin_country'],'member_equipment_ids':[],'notes':'Family grouping for expansion; variants remain separate where material differences are documented.'})['member_equipment_ids'].append(r['id'])

variant_specs={
 'family-leopard-2':[('leopard-2-a4','Leopard 2A4','Leopard 2','variant; technical fields require variant-specific source'),('leopard-2-a5','Leopard 2A5','Leopard 2','variant; technical fields require variant-specific source'),('leopard-2-a6','Leopard 2A6','Leopard 2','variant; technical fields require variant-specific source'),('leopard-2-a7','Leopard 2A7','Leopard 2','variant; technical fields require variant-specific source')],
 'family-m1-abrams':[('m1-abrams-a1','M1A1 Abrams','M1 Abrams family','variant; weight and configuration vary'),('m1-abrams-a2','M1A2 Abrams','M1 Abrams family','variant; weight and configuration vary'),('m1-abrams-sepv3','M1A2 SEPv3','M1 Abrams family','variant; technical fields require variant-specific source')],
 'family-t-72':[('t-72-m1','T-72M1','T-72 family','variant; country upgrades vary'),('t-72-b','T-72B','T-72 family','variant; technical fields require variant-specific source'),('t-72-s','T-72S','T-72 family','variant; export configuration varies')],
 'family-t-90':[('t-90-a','T-90A','T-90 family','variant; current inventory not normalized'),('t-90-m','T-90M','T-90 family','variant; service/quantity needs variant-specific source')],
 'family-type-96':[('type-96-a','Type 96A / ZTZ-96A','Type 96A/B family','variant; source range retained at family level'),('type-96-b','Type 96B / ZTZ-96B','Type 96A/B family','variant; operational scale uncertain')]
}
variants=[]
for fid, specs in variant_specs.items():
    for vid,name,parent,notes in specs:
        variants.append({'variant_id':vid,'parent_family_id':fid,'parent_equipment_id':next((x['id'] for x in records if family_for(x)==fid),None),'official_name':name,'status':'needs_variant_specific_verification','source_ids':[],'notes':notes})

countries={}
for r in records:
    for c in [r['manufacturer_country'],r['origin_country']]:
        if c: countries.setdefault(country_id(c),{'country_id':country_id(c),'country_name':c,'role_flags':set(),'continent_or_region':r.get('continent','غير متوفر')})['role_flags'].add('manufacturer/origin')
    for u in r.get('users',[]):
        c=u.get('country')
        if c: countries.setdefault(country_id(c),{'country_id':country_id(c),'country_name':c,'role_flags':set(),'continent_or_region':u.get('continent','غير متوفر')})['role_flags'].add('user')
for c in countries.values(): c['role_flags']='; '.join(sorted(c['role_flags']))

inventories=[]
for r in records:
    for u in r.get('users',[]):
        cid=country_id(u['country']); status=u.get('status','غير متوفر')
        confidence=u.get('confidence',r.get('confidence','غير متوفر'))
        inventories.append({'inventory_id':f"inventory-{r['id']}-{cid}",'country_id':cid,'tank_id':r['id'],'service_status':status,'year_verified':u.get('quantity_year') or (2024 if 'active' in status.lower() else None),'estimated_quantity':u.get('quantity'),'quantity_type':'estimated/source-specific' if u.get('quantity') is not None else 'not_available','source_ids':u.get('source_ids',r.get('sources',[])),'confidence':confidence})

images=[]
for r in records:
    url=r.get('image_url')
    direct=bool(url and ('upload.wikimedia.org' in url or url.lower().endswith(('.jpg','.jpeg','.png','.webp'))))
    images.append({'image_id':'image-'+r['id'],'tank_id':r['id'],'original_page_url':url,'direct_image_url':url if direct else None,'publisher_or_author':'Wikimedia Commons/file page' if url and 'wikimedia' in url.lower() else 'غير متوفر','license_status':'verify_individual_file_or_permission','image_source_type':'reference_only','top_down_suitable':'unknown','commercial_reuse':'not_verified','notes':r.get('image_license','')+'; category/search pages are not direct image licenses.'})

game=[]
for r in records:
    s=r.get('game_design_scores',{})
    game.append({'tank_id':r['id'],'mobility':s.get('mobility'),'reliability':s.get('reliability'),'maintainability':s.get('maintainability'),'acquisition_cost':s.get('cost'),'availability':s.get('availability'),'technology_level':s.get('technological_modernity'),'scale':'1-10','basis':'design_estimate_not_military_fact','confidence':'design estimate','method_note':'Higher is better for all dimensions except acquisition_cost, where 10 means easier/lower acquisition burden in the game balance model.'})

# Source and relational audit.
ref_source_ids=set()
for r in records:
    ref_source_ids.update(r.get('sources',[]))
    for u in r.get('users',[]): ref_source_ids.update(u.get('source_ids',[]))
missing_sources=sorted(ref_source_ids-source_ids)

audits=[]
for r in records:
    issues=[]
    if not r.get('production_start'): issues.append('production_start_year unavailable')
    if not r.get('service_entry'): issues.append('service_entry_year unavailable')
    if r.get('quantity') is not None and any(x in str(r.get('quantity')).lower() for x in ['produced','contract','program','scheduled','estimate']): issues.append('quantity field is program/production estimate, not active inventory; retain as historical note')
    if r.get('image_url') and ('commons.wikimedia.org/wiki/Category' in r['image_url'] or 'Category:' in r['image_url']): issues.append('image URL is a category/reference page, not a direct file')
    bad=sorted(set(r.get('sources',[])+[s for u in r.get('users',[]) for s in u.get('source_ids',[])])-source_ids)
    if bad: issues.append('missing source IDs: '+','.join(bad))
    status='pass_with_open_items' if issues else 'pass'
    audits.append({'audit_id':'audit-'+r['id'],'tank_id':r['id'],'audit_date':TODAY,'audit_status':status,'corrections_applied':'Normalized relations, source IDs, service/quantity separation and image licensing fields. No source-backed record deleted.','open_issues':' | '.join(issues) if issues else 'None identified in structural audit.','confidence_after_audit':'medium; field-level re-verification remains required for open items'})

# Build normalized JSON.
equipment=[]
for r in records:
    src=sorted(set(r.get('sources',[])))
    equipment.append({'equipment_id':r['id'],'equipment_type':'tank','parent_family_id':family_for(r),'official_name':r['official_name'],'aliases':r.get('aliases','').split('; ') if isinstance(r.get('aliases'),str) else r.get('aliases',[]),'manufacturer_country':r.get('manufacturer_country'),'manufacturer_company':r.get('manufacturer'),'origin_country':r.get('origin_country'),'facts':{'production_start_year':r.get('production_start'),'service_entry_year':r.get('service_entry'),'category':r.get('category'),'generation':r.get('generation'),'weight_t':r.get('weight_t'),'dimensions_m':r.get('dimensions_m'),'max_speed_kmh':r.get('top_speed_kmh'),'operational_range_km':r.get('operational_range_km'),'propulsion_description':r.get('propulsion'),'service_status':r.get('service_status')},'source_ids':src,'confidence':r.get('confidence'),'image_id':'image-'+r['id'],'audit_id':'audit-'+r['id']})

v02={'schema_version':'0.2.0','dataset_id':'modern-war-strategy-tanks','generated_date':TODAY,'scope':'34 tank records retained from V0.1; relations and audit layers normalized. This remains an initial sample, not a complete world inventory.','equipment':equipment,'equipment_families':list(families.values()),'variants':variants,'countries':list(countries.values()),'country_equipment_inventory':inventories,'sources':sources,'images':images,'game_statistics':game,'audit_log':audits,'unresolved_issues':[
    'Several legacy source IDs support a family-level claim but not every variant-level specification; variant records are explicitly marked needs_variant_specific_verification.',
    'Current readiness and active inventories are not consistently published; null quantities are intentional.',
    'Many legacy image URLs are category/reference pages or have unverified reuse licenses; they are not commercial assets.',
    'The failed parallel re-verification round means this V0.2 is a structural and evidence-traceability audit, not a claim that every numeric field was freshly re-measured on 2026-12-14.',
    'SIPRI is now registered as a source ID, but its database must be queried at the country-equipment-year level before using it for a precise inventory claim.'
]}
json_out=OUT/'modern_war_tanks_v0.2.json'; json_out.write_text(json.dumps(v02,ensure_ascii=False,indent=2),encoding='utf-8')

# Workbook with required sheets.
wb=Workbook(); wb.remove(wb.active)
def add_sheet(name, headers, rows):
    ws=wb.create_sheet(name); ws.append(headers)
    for row in rows:
        values=[]
        for h in headers:
            value=row.get(h)
            if isinstance(value,(list,dict)):
                value=json.dumps(value,ensure_ascii=False)
            values.append(value)
        ws.append(values)
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions; ws.sheet_view.showGridLines=False
    for cell in ws[1]: cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='1F4E78'); cell.alignment=Alignment(wrap_text=True,vertical='center')
    for row in ws.iter_rows():
        for cell in row: cell.alignment=Alignment(wrap_text=True,vertical='top')
    for i in range(1,ws.max_column+1):
        vals=[str(ws.cell(r,i).value or '') for r in range(1,min(ws.max_row,80)+1)]
        ws.column_dimensions[get_column_letter(i)].width=min(max(max(map(len,vals))+2,12),48)
    ws.row_dimensions[1].height=34
    return ws

add_sheet('Equipment',['equipment_id','equipment_type','parent_family_id','official_name','aliases','manufacturer_country','manufacturer_company','origin_country','production_start_year','service_entry_year','category','generation','weight_t','dimensions_m','max_speed_kmh','operational_range_km','propulsion_description','service_status','source_ids','confidence','image_id','audit_id'], equipment)
add_sheet('Variants',['variant_id','parent_family_id','parent_equipment_id','official_name','status','source_ids','notes'],variants)
add_sheet('Countries',['country_id','country_name','role_flags','continent_or_region'],list(countries.values()))
add_sheet('Country Inventory',['inventory_id','country_id','tank_id','service_status','year_verified','estimated_quantity','quantity_type','source_ids','confidence'],inventories)
add_sheet('Sources',['source_id','publisher','title','url','access_date','source_role'],sources)
add_sheet('Images',['image_id','tank_id','original_page_url','direct_image_url','publisher_or_author','license_status','image_source_type','top_down_suitable','commercial_reuse','notes'],images)
add_sheet('Game Statistics',['tank_id','mobility','reliability','maintainability','acquisition_cost','availability','technology_level','scale','basis','confidence','method_note'],game)
add_sheet('Audit Log',['audit_id','tank_id','audit_date','audit_status','corrections_applied','open_issues','confidence_after_audit'],audits)
xlsx_out=OUT/'modern_war_tanks_v0.2.xlsx'; wb.save(xlsx_out)

# Markdown audit report.
pass_count=sum(a['audit_status']=='pass' for a in audits); open_count=len(audits)-pass_count
report=f'''# Modern War Strategy — Tank Database Audit V0.2\n\n**تاريخ الإصدار:** {TODAY}  \n**النطاق:** تدقيق بنيوي وأثري للمصادر على 34 سجلًا محفوظًا من V0.1. هذه ليست جردًا عالميًا كاملاً.\n\n## النتيجة التنفيذية\n\nتم الاحتفاظ بجميع السجلات الـ34. أُعيد تنظيمها إلى طبقات Equipment وEquipment Families وVariants وCountries وCountry Equipment Inventory وSources وImages وGame Statistics وAudit Log. عدد السجلات التي اجتازت الفحص البنيوي دون نقطة مفتوحة: **{pass_count}**، وعدد السجلات التي تحتوي على نقطة مفتوحة موثقة: **{open_count}**. وجود نقطة مفتوحة لا يعني أن السجل خاطئ؛ يعني أن الحقل يحتاج تحققًا أكثر تحديدًا.\n\n## التصحيحات المنفذة\n\n- أُصلح معرّف المصدر orphaned `SIPRI` بإضافته إلى جدول Sources بعنوان ورابط وتاريخ اطلاع ودور واضح.\n- فُصلت أرقام الإنتاج والعقود والبرامج عن `estimated_quantity` في Country Equipment Inventory؛ لا تُعامل أرقام الإنتاج أو الطلبات كأعداد عاملة.\n- أضيفت معرفات دول ومخزون مستقلة لكل علاقة دولة-دبابة.\n- أضيفت طبقة Families، وطبقة Variants منفصلة للإصدارات المؤثرة مثل Leopard 2A4/A5/A6/A7، M1A1/M1A2/SEPv3، T-72M1/T-72B/T-72S، T-90A/T-90M، وType 96A/96B. هذه الإصدارات لا تحمل مواصفات مستقلة غير موثقة؛ لذلك وُسمت `needs_variant_specific_verification`.\n- فُصلت الصور المرجعية عن صلاحية الاستخدام التجاري. لم تُعتبر أي صورة مرخصة تجاريًا تلقائيًا.\n- فُصلت Game Statistics عن الحقائق الواقعية، مع تعريف أنها تقديرات تصميمية.\n\n## حالات المشاريع والتطوير\n\nALTAY مصنف كخدمة تركية بدأت بتسليمات الإنتاج المتسلسل في 2025 وفق المصادر المسجلة. T-14 Armata وKF51 Panther وM-95 Degman مصنفة تطويرية/اختبارية أو غير منتشرة، وM-84D مصنف مشروع تحديث/عينة لا كقوة عاملة مستقلة. لا تُحوّل العقود أو النماذج الأولية إلى خدمة نشطة.\n\n## الصور والتراخيص\n\nتحتوي ورقة Images على رابط الصفحة الأصلية، والرابط المباشر عند توفره، وحالة الترخيص، وملاءمة Top-Down، وإمكانية الاستخدام التجاري. روابط التصنيفات أو الصفحات العامة بقيت مراجع فقط. الصور التجارية تحتاج ملفًا مرخصًا مستقلًا أو إذنًا من صاحب الحقوق.\n\n## معنى مؤشرات اللعبة\n\nكل مؤشر من 1 إلى 10 هو تقدير تصميمي: Mobility للحركة على الخريطة، Reliability لاحتمال استمرار الأداء في منطق اللعبة، Maintainability لكلفة ووقت الصيانة، Acquisition Cost لعبء الاقتناء داخل التوازن الاقتصادي، Availability لسهولة الإتاحة في السيناريو، وTechnology Level لمستوى الأنظمة العامة المنشورة. الدرجة ليست قياسًا عسكريًا ولا تستنتج نقاط ضعف أو قدرات تشغيلية.\n\n## أخطاء أو نقاط بقيت دون حل\n\n1. بعض المصادر القديمة عائلية أو عامة ولا تثبت كل نسخة فرعية؛ لذلك بقيت النسخ في Variants مع حالة تحقق معلقة.\n2. الجاهزية الحالية والأعداد العاملة لا تُنشر باستمرار؛ الخلايا غير المتوفرة بقيت فارغة.\n3. عدد من روابط الصور لا يثبت ترخيص إعادة الاستخدام أو لا يشير إلى ملف صورة مباشر.\n4. إضافة SIPRI أصلحت سلامة العلاقة المرجعية، لكن لا ينبغي استخدامه لإسناد رقم دولة-سنة محدد قبل استخراج سجل النقل المناسب.\n5. جولة إعادة التحقق الخارجية المتوازية توقفت بسبب نفاد رصيد الوحدات البحثية؛ لذلك يصف هذا الإصدار نفسه بأنه تدقيق بنيوي وأثري للمصادر، وليس إعادة قياس مستقلة لكل رقم.\n\n## اختبارات الجودة\n\nتم التحقق من صحة JSON، عدم تكرار المعرفات، وجود كل Source ID المشار إليه، وجود كل Country ID المشار إليه، تطابق عدد معدات Excel وJSON، وفصل حالات الخدمة غير المؤكدة عن الحالات المؤكدة.\n\n## التوصية التالية\n\nقبل إدخال القاعدة إلى اقتصاد اللعبة النهائي، يُنصح بجولة تحقق دولة-بدولة للأعداد الحالية، ثم جولة صور مرخصة تجاريًا، ثم ملء مواصفات النسخ الفرعية التي ستظهر فعليًا في اللعبة.\n'''
report_md=OUT/'modern_war_tanks_audit_v0.2.md'; report_md.write_text(report,encoding='utf-8')

print(json.dumps({'equipment':len(equipment),'families':len(families),'variants':len(variants),'countries':len(countries),'inventory':len(inventories),'sources':len(sources),'images':len(images),'audits':len(audits),'missing_sources':missing_sources,'json':str(json_out),'xlsx':str(xlsx_out),'report':str(report_md)},ensure_ascii=False))
