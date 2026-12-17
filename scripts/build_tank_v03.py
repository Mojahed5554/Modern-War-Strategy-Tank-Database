from pathlib import Path
import json, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT=Path('/home/ubuntu/modernwar'); SRC=ROOT/'data'/'tanks'; TODAY='2026-12-17'
base=json.loads((SRC/'modern_war_tanks_v0.2.json').read_text(encoding='utf-8'))
source_map={s['source_id']:s for s in base['sources']}

def unknown(): return None

def numeric_weight(v):
    if isinstance(v,(int,float)): return v*1000
    if isinstance(v,str):
        m=re.search(r'(\d+(?:\.\d+)?)',v)
        return float(m.group(1))*1000 if m else None
    return None

def split_aliases(v):
    return v if isinstance(v,list) else [x.strip() for x in str(v or '').split(';') if x.strip()]

def source_refs(r):
    refs=set(r.get('source_ids',[]))
    refs.update(r.get('sources',[]))
    for u in r.get('users',[]): refs.update(u.get('source_ids',[]))
    return sorted(refs)

profiles=[]
for e in base['equipment']:
    r=e['facts'];
    profile={
      'id':e['equipment_id'],'name':e['official_name'],'official_name':e['official_name'],'variant':None,'parent_family_id':e['parent_family_id'],
      'manufacturer':{'company':e.get('manufacturer_company'),'country':e.get('manufacturer_country'),'origin_country':e.get('origin_country')},
      'service_status':r.get('service_status'),'category':r.get('category'),'generation':r.get('generation'),'role_general':'unknown',
      'design_and_production':{'design_year':None,'production_start_year':r.get('production_start_year'),'service_entry_year':r.get('service_entry_year'),'production_end_year':None},
      'aliases':e.get('aliases',[]),
      'engineering_specs':{'combat_weight_kg':numeric_weight(r.get('weight_t')),'length_m':None,'width_m':None,'height_m':None,'crew_count':None,'engine_type':r.get('propulsion_description'),'horsepower':None,'transmission':None,'max_speed_kmh':r.get('max_speed_kmh'),'operational_range_km':r.get('operational_range_km'),'suspension_type':None,'terrain_mobility':'unknown','fuel_consumption_l_per_100km':None,'vision_systems':'unknown'},
      'armament':{'main_weapon_type':'unknown','main_caliber_mm':None,'main_weapon_count':None,'secondary_weapons':'unknown','secondary_calibers_mm':None,'fire_control_system':'unknown','weapon_stabilizer':'unknown','night_vision':'unknown','thermal_sight':'unknown','digital_fire_control':'unknown','ammunition_categories':['training','multi-purpose','conventional_general_categories'],'safety_note':'General categories only; no ammunition construction, penetration calculations, or usage instructions.'},
      'armor_and_protection':{'base_armor_type':'unknown','composite_armor':'unknown','explosive_reactive_armor':'unknown','active_protection_system':'unknown','passive_protection':'unknown','threat_warning_system':'unknown','fire_suppression':'unknown','crew_protection':'unknown','cbrn_protection':'unknown','general_protection_design':'unknown'},
      'electronics':{'battle_management_system':'unknown','communications':'unknown','navigation_gps':'unknown','thermal_imaging':'unknown','night_vision':'unknown','surrounding_awareness':'unknown','fire_control':'unknown','warning_and_protection':'unknown','digital_integration_level':'unknown'},
      'crew_and_design':{'crew_count':None,'crew_layout':'unknown','design_role':'unknown'},
      'distinctive_features':{'evidence_based_summary':'unknown','source_ids':source_refs(e)},
      'game_stats':{'mobility':None,'protection':None,'reliability':None,'maintainability':None,'visibility':None,'technology_level':None,'acquisition_cost':None,'operating_cost':None,'availability':None,'logistics_demand':None,'scale':'1-10','basis':'design_estimate_only','status':'pending_expanded_scoring'},
      'images':{'reference_page_url':None,'direct_image_url':None,'author_or_publisher':'unknown','license':'unverified','top_down_reference':'unknown','commercial_reuse':'not_verified'},
      'sources':source_refs(e),'confidence':e.get('confidence'),'last_verified':e.get('source_date',TODAY),
      'notes':['V0.3 schema expansion from V0.2. Fields remain null/unknown until supported by a source.']
    }
    profiles.append(profile)

# Carry over verified design stats where they already existed, but keep new fields separate.
for p,e in zip(profiles,base['equipment']):
    # V0.2 game stats are stored in a separate object in the base; preserve them as legacy estimates.
    old_stats=next((x for x in base.get('game_statistics',[]) if x.get('tank_id')==e['equipment_id']),None)
    if old_stats:
        for k in ['mobility','reliability','maintainability','acquisition_cost','availability','technology_level']:
            if old_stats.get(k) is not None: p['game_stats'][k]=old_stats[k]
        p['game_stats']['status']='carried_from_v0.2_design_estimate'
    im=next((x for x in base.get('images',[]) if x.get('tank_id')==e['equipment_id']),None)
    if im:
        p['images']={'reference_page_url':im.get('original_page_url'),'direct_image_url':im.get('direct_image_url'),'author_or_publisher':im.get('publisher_or_author'),'license':im.get('license_status'),'top_down_reference':im.get('top_down_suitable'),'commercial_reuse':im.get('commercial_reuse')}

# Missing/needs-research queue aggregated by record and section so it remains actionable.
backlog=[]
for p in profiles:
    for section in ['engineering_specs','armament','armor_and_protection','electronics','crew_and_design']:
        missing=[field for field,val in p[section].items() if val is None or val=='unknown']
        if missing:
            backlog.append({'backlog_id':f"research-{p['id']}-{section}",'equipment_id':p['id'],'section':section,'field':'; '.join(missing),'status':'needs_source_specific_research','reason':'No field-level supporting source in V0.2 evidence set','priority':'high' if section in ['engineering_specs','armament'] else 'medium'})
    if p['images']['license'] in ['unverified','verify_individual_file_or_permission']:
        backlog.append({'backlog_id':f"research-{p['id']}-image-license",'equipment_id':p['id'],'section':'images','field':'license; author; direct_image_url; top_down_reference','status':'needs_license_review','reason':'Commercial reuse and file-level attribution are not established','priority':'high'})
for v in base.get('variants',[]):
    backlog.append({'backlog_id':f"research-{v['variant_id']}",'equipment_id':v.get('parent_equipment_id'),'section':'variants','field':v['variant_id'],'status':'needs_variant_specific_research','reason':v.get('notes'),'priority':'high'})

# Confidence report by equipment.
confidence_report=[]
for p in profiles:
    unknown_count=sum(1 for sec in ['engineering_specs','armament','armor_and_protection','electronics','crew_and_design'] for v in p[sec].values() if v is None or v=='unknown')
    total=sum(len(p[sec]) for sec in ['engineering_specs','armament','armor_and_protection','electronics','crew_and_design'])
    confidence_report.append({'equipment_id':p['id'],'confidence':p['confidence'],'source_count':len(p['sources']),'known_or_carried_fields':total-unknown_count,'unknown_fields':unknown_count,'coverage_percent':round((total-unknown_count)*100/total,1),'note':'Coverage is field-presence coverage, not a claim that every carried value was freshly re-verified.'})

# Field dictionary.
field_dict=[
 {'field_path':'id','type':'string','unit':'identifier','meaning':'Stable equipment identifier used by Godot and relational tables.','allowed_or_notes':'lowercase kebab-case; unique'},
 {'field_path':'variant','type':'string|null','unit':'text','meaning':'Specific variant name when the record is variant-specific.','allowed_or_notes':'null when the record is a family-level profile'},
 {'field_path':'engineering_specs.combat_weight_kg','type':'number|null','unit':'kg','meaning':'Published combat/configuration weight when source-supported.','allowed_or_notes':'null if unavailable; configuration differences must be noted'},
 {'field_path':'engineering_specs.length_m/width_m/height_m','type':'number|null','unit':'m','meaning':'Published dimensions with source-specific measurement convention.','allowed_or_notes':'do not mix hull and overall dimensions'},
 {'field_path':'engineering_specs.crew_count','type':'integer|null','unit':'people','meaning':'Published crew size.','allowed_or_notes':'null if not verified'},
 {'field_path':'engineering_specs.horsepower','type':'number|null','unit':'hp','meaning':'Published engine power.','allowed_or_notes':'not a game score'},
 {'field_path':'engineering_specs.max_speed_kmh','type':'number|string|null','unit':'km/h','meaning':'Published maximum speed.','allowed_or_notes':'preserve ranges as strings when sources disagree'},
 {'field_path':'armament.*','type':'mixed','unit':'varies','meaning':'General public armament facts only.','allowed_or_notes':'no ammunition construction, penetration, weaknesses, or usage instructions'},
 {'field_path':'armor_and_protection.*','type':'mixed','unit':'qualitative','meaning':'General protection-system presence or type.','allowed_or_notes':'no thicknesses, weak points, or penetration calculations'},
 {'field_path':'electronics.*','type':'mixed','unit':'qualitative','meaning':'Publicly documented electronic and sighting systems.','allowed_or_notes':'unknown when no source supports the field'},
 {'field_path':'game_stats.*','type':'integer|null','unit':'1-10','meaning':'Abstract game-balance values.','allowed_or_notes':'design estimates, never military facts; null until scored by the agreed rubric'},
 {'field_path':'images.*','type':'mixed','unit':'URL/status','meaning':'Reference page, direct image, attribution and reuse status.','allowed_or_notes':'commercial_reuse is not_verified unless file-level license is checked'},
 {'field_path':'sources','type':'array[string]','unit':'source IDs','meaning':'Foreign keys into Sources.','allowed_or_notes':'every ID must exist in the source table'},
 {'field_path':'confidence','type':'string','unit':'qualitative','meaning':'Overall confidence for the current record.','allowed_or_notes':'confirmed, high, medium, low, unknown; field-level evidence still takes precedence'},
 {'field_path':'last_verified','type':'date','unit':'YYYY-MM-DD','meaning':'Date the current evidence set was last processed.','allowed_or_notes':'not necessarily a fresh verification of every field'},
]

v03={'schema_version':'0.3.0','dataset_id':'modern-war-strategy-tanks','generated_date':TODAY,'scope':'Deep-profile schema expansion for the existing 34 records. Unknown values remain explicit; this is a staged data-quality release, not a complete technical encyclopedia.','equipment':profiles,'equipment_families':base.get('equipment_families',[]),'variants':base.get('variants',[]),'countries':base.get('countries',[]),'country_equipment_inventory':base.get('country_equipment_inventory',[]),'sources':list(source_map.values()),'field_dictionary':field_dict,'confidence_report':confidence_report,'research_backlog':backlog,'methodology':{'game_stats':'1-10 abstract design estimates; carried V0.2 values are labeled as such, new fields remain null until rubric scoring.','unknown_policy':'null or unknown when no field-level evidence is available.','safety_scope':'No operational vulnerabilities, ammunition construction, penetration calculations, or usage instructions.'}}
out_json=SRC/'modern_war_tanks_v0.3.json'; out_json.write_text(json.dumps(v03,ensure_ascii=False,indent=2),encoding='utf-8')

# Excel workbook.
wb=Workbook(); wb.remove(wb.active)
def flat_profile(p):
    s=p['engineering_specs']; m=p['manufacturer']; return {'id':p['id'],'name':p['name'],'variant':p['variant'],'parent_family_id':p['parent_family_id'],'manufacturer_company':m['company'],'manufacturer_country':m['country'],'origin_country':m['origin_country'],'service_status':p['service_status'],'category':p['category'],'generation':p['generation'],'role_general':p['role_general'],'design_year':p['design_and_production']['design_year'],'production_start_year':p['design_and_production']['production_start_year'],'service_entry_year':p['design_and_production']['service_entry_year'],'aliases':'; '.join(p['aliases']),'source_ids':','.join(p['sources']),'confidence':p['confidence'],'last_verified':p['last_verified']}
def add(name,headers,rows):
    ws=wb.create_sheet(name); ws.append(headers)
    for row in rows:
        vals=[]
        for h in headers:
            v=row.get(h)
            if isinstance(v,(list,dict)): v=json.dumps(v,ensure_ascii=False)
            vals.append(v)
        ws.append(vals)
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions; ws.sheet_view.showGridLines=False
    for c in ws[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F4E78'); c.alignment=Alignment(wrap_text=True,vertical='center')
    for row in ws.iter_rows():
        for c in row: c.alignment=Alignment(wrap_text=True,vertical='top')
    for i in range(1,ws.max_column+1):
        mx=max(len(str(ws.cell(r,i).value or '')) for r in range(1,min(ws.max_row,80)+1))
        ws.column_dimensions[get_column_letter(i)].width=min(max(mx+2,12),42)
    return ws
add('Equipment',['id','name','variant','parent_family_id','manufacturer_company','manufacturer_country','origin_country','service_status','category','generation','role_general','design_year','production_start_year','service_entry_year','aliases','source_ids','confidence','last_verified'],[flat_profile(p) for p in profiles])
add('Engineering Specs',['id','combat_weight_kg','length_m','width_m','height_m','crew_count','engine_type','horsepower','transmission','max_speed_kmh','operational_range_km','suspension_type','terrain_mobility','fuel_consumption_l_per_100km','vision_systems'],[dict({'id':p['id']},**p['engineering_specs']) for p in profiles])
add('Armament',['id']+list(profiles[0]['armament'].keys()),[dict({'id':p['id']},**p['armament']) for p in profiles])
add('Protection',['id']+list(profiles[0]['armor_and_protection'].keys()),[dict({'id':p['id']},**p['armor_and_protection']) for p in profiles])
add('Electronics',['id']+list(profiles[0]['electronics'].keys()),[dict({'id':p['id']},**p['electronics']) for p in profiles])
add('Crew and Design',['id','crew_count','crew_layout','design_role'],[{'id':p['id'],**p['crew_and_design']} for p in profiles])
add('Game Stats',['id']+list(profiles[0]['game_stats'].keys()),[dict({'id':p['id']},**p['game_stats']) for p in profiles])
add('Images',['id']+list(profiles[0]['images'].keys()),[dict({'id':p['id']},**p['images']) for p in profiles])
add('Country Inventory',['inventory_id','country_id','tank_id','service_status','year_verified','estimated_quantity','quantity_type','source_ids','confidence'],base['country_equipment_inventory'])
add('Sources',['source_id','publisher','title','url','access_date','source_role'],list(source_map.values()))
add('Field Dictionary',['field_path','type','unit','meaning','allowed_or_notes'],field_dict)
add('Confidence Report',['equipment_id','confidence','source_count','known_or_carried_fields','unknown_fields','coverage_percent','note'],confidence_report)
add('Research Backlog',['backlog_id','equipment_id','section','field','status','reason','priority'],backlog)
add('Audit Log',['equipment_id','audit_status','source_ids','confidence','open_items'],[{'equipment_id':p['id'],'audit_status':'schema_expanded_pending_field_level_research','source_ids':','.join(p['sources']),'confidence':p['confidence'],'open_items':sum(1 for b in backlog if b['equipment_id']==p['id'])} for p in profiles])
out_xlsx=SRC/'modern_war_tanks_v0.3.xlsx'; wb.save(out_xlsx)

# Markdown outputs.
md='''# Modern War Strategy — Tank Profiles V0.3\n\n**تاريخ الإصدار:** 2026-12-17  \n**النطاق:** تعميق ملفات الـ34 سجلًا الموجودة بدل زيادة عدد السجلات.\n\n## ما الذي تغير؟\n\nأصبح لكل دبابة ملف موحد يحتوي على الهوية، التصنيف، التصميم والإنتاج، المواصفات الهندسية، التسليح العام، الحماية العامة، الإلكترونيات، الطاقم والدور التصميمي، الخصائص المميزة، مؤشرات اللعبة، الصور، المصادر، الثقة، وتاريخ آخر معالجة. الحقول التي لا يثبتها مصدر بقيت `null` أو `unknown`.\n\n## حدود السلامة والدقة\n\nقسم التسليح يقتصر على المواصفات العامة وفئات الذخائر المنشورة. لا يتضمن تركيب الذخائر أو حسابات الاختراق أو نقاط الضعف أو تعليمات الاستخدام. قسم الحماية لا يتضمن السماكات أو نقاط الضعف. مؤشرات اللعبة منفصلة تمامًا عن الحقائق الهندسية.\n\n## حالة المعرفة\n\nالإصدار V0.3 هو ترقية بنيوية ومرحلية. القيم المنقولة من V0.2 محفوظة وموسومة كتقديرات تصميمية أو حقائق ذات مصادر قائمة، لكن الحقول الجديدة لا تُملأ بالتخمين. يحدد `research_backlog` كل حقل يحتاج مصدرًا خاصًا.\n\n## المخرجات\n\n- `modern_war_tanks_v0.3.json`: ملف Godot قابل للتوسع مع طبقات التعريف والمصادر وقاموس الحقول.\n- `modern_war_tanks_v0.3.xlsx`: جداول تفصيلية مستقلة للمواصفات والتسليح والحماية والإلكترونيات وإحصاءات اللعبة والصور.\n- `modern_war_tanks_v0.3_field_dictionary.md`: شرح الحقول والوحدات.\n- `modern_war_tanks_v0.3_source_confidence.md`: تقرير مستوى الثقة والتغطية.\n- `modern_war_tanks_v0.3_research_backlog.md`: السجلات والحقول التي تحتاج بحثًا لاحقًا.\n- `modern_war_tanks_v0.3_audit.pdf`: التقرير المنهجي.\n'''
(SRC/'modern_war_tanks_v0.3.md').write_text(md,encoding='utf-8')
(SRC/'modern_war_tanks_v0.3_field_dictionary.md').write_text('# قاموس حقول V0.3\n\n'+ '\n'.join(f"- **{x['field_path']}** ({x['type']}, {x['unit']}): {x['meaning']} — {x['allowed_or_notes']}" for x in field_dict),encoding='utf-8')
(SRC/'modern_war_tanks_v0.3_source_confidence.md').write_text('# تقرير المصادر والثقة V0.3\n\nالتغطية التالية هي تغطية وجود الحقول وليست حكمًا بأن كل قيمة أُعيد التحقق منها حديثًا.\n\n'+ '\n'.join(f"- **{x['equipment_id']}**: ثقة {x['confidence']}؛ {x['source_count']} مصادر؛ تغطية حقول {x['coverage_percent']}%؛ غير مكتمل: {x['unknown_fields']} حقلاً." for x in confidence_report),encoding='utf-8')
(SRC/'modern_war_tanks_v0.3_research_backlog.md').write_text('# قائمة البحث اللاحق V0.3\n\nهذه القائمة تمنع ملء الفراغات بالتخمين. الأولوية للحقول الهندسية والتسليح ثم الحماية والإلكترونيات والصور المرخصة.\n\n'+ '\n'.join(f"- `{x['backlog_id']}` — {x['equipment_id']} / {x['section']}.{x['field']} — {x['priority']} — {x['reason']}" for x in backlog),encoding='utf-8')
(SRC/'CHANGELOG_V0.3.md').write_text('# CHANGELOG V0.3\n\n- تعميق ملفات 34 دبابة بدل زيادة العدد.\n- إضافة أقسام الهندسة والتسليح والحماية والإلكترونيات والطاقم والخصائص المميزة.\n- إضافة game_stats موسعة وفصلها عن الحقائق الواقعية.\n- إضافة قاموس الحقول والوحدات.\n- إضافة تقرير ثقة وقائمة بحث لاحق.\n- إبقاء القيم غير المتحققة null/unknown وعدم اختراع المواصفات.\n',encoding='utf-8')
print({'records':len(profiles),'backlog':len(backlog),'sources':len(source_map),'json':str(out_json),'xlsx':str(out_xlsx)})
