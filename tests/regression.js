// Browser integration tests. Exercise the public converter with real, in-memory DOCX packages.
async function runRegression(app, report = console.log, capture = () => {}) {
  const {JSZip, Converter, XDP, Flow} = app;
  const {w,w14,w15,r,mc,ct,rel} = XDP.NS;
  const ns = `xmlns:w="${w}" xmlns:w14="${w14}" xmlns:w15="${w15}" xmlns:r="${r}" xmlns:mc="${mc}" mc:Ignorable="w14 w15"`;
  const xfa = 'http://www.xfa.org/schema/xfa-template/3.3/';
  const all = (parent, tag) => Array.from(parent.getElementsByTagNameNS(xfa, tag));
  const parse = result => XDP.xml(result.xml, 'Export');
  const eq = (got, want) => {
    if(JSON.stringify(got)!==JSON.stringify(want))throw Error('Expected '+JSON.stringify(want)+', got '+JSON.stringify(got));
  };
  const run = t => '<w:r><w:t xml:space="preserve">'+t+'</w:t></w:r>';
  const para = t => '<w:p>'+t+'</w:p>';
  const sdt = (tag, spec, body) => `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/>${spec}</w:sdtPr><w:sdtContent>${body}</w:sdtContent></w:sdt>`;
  async function make(name, body, stories={}) {
    const zip=new JSZip();
    const types={document:'document.main',settings:'settings',header1:'header',footer1:'footer'};
    const parts={document:`<w:document ${ns}><w:body>${body}</w:body></w:document>`,...stories};
    const keys=Object.keys(parts);
    zip.file('[Content_Types].xml',`<Types xmlns="${ct}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${keys.map(k=>`<Override PartName="/word/${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${types[k]}+xml"/>`).join('')}</Types>`);
    zip.file('_rels/.rels',`<Relationships xmlns="${rel}"><Relationship Id="doc" Type="${r}/officeDocument" Target="word/document.xml"/></Relationships>`);
    zip.file('word/_rels/document.xml.rels',`<Relationships xmlns="${rel}">${keys.slice(1).map(k=>`<Relationship Id="${k}" Type="${r}/${types[k]}" Target="${k}.xml"/>`).join('')}</Relationships>`);
    for(const [k,v] of Object.entries(parts))zip.file('word/'+k+'.xml',v);
    return new File([await zip.generateAsync({type:'uint8array'})],name+'.docx');
  }
  async function blocked(file, code){
    try{await Converter.convert(file);}
    catch(e){if(e.evidence?.sourceInterpretation?.blockers?.includes(code))return;throw e;}
    throw Error('Strict export should block '+code);
  }
  const fields=await make('fields',
    para(run('Name ')+sdt('Customer','<w:text/>',run('A &amp; B'))+run(' end'))+
    para(sdt('Agreed','<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>',run('☒')))+
    para(sdt('Plan','<w:dropDownList><w:listItem w:displayText="Basic" w:value="B"/><w:listItem w:displayText="Plus" w:value="P"/></w:dropDownList>',run('Plus')))+
    sdt('Start','<w:date w:fullDate="2026-01-15T00:00:00Z"/>',para(run('15 Jan 2026')))+
    para(sdt('Blank','<w:text/><w:showingPlcHdr/>',run('Click here')))+
    para(sdt('Notes','<w:lock w:val="contentLocked"/><w:text w:multiLine="1"/>',run('Locked'))));
  const out=await Converter.convert(fields);
  const f=all(parse(out),'field');
  eq(f.map(n=>n.getAttribute('name')),['Customer','Agreed','Plan','Start','Blank','Notes']);
  eq(f.map(n=>all(n,'ui')[0].firstElementChild.localName),['textEdit','checkButton','choiceList','dateTimeEdit','textEdit','textEdit']);
  eq(f.map(n=>all(n,'value')[0].textContent),['A & B','1','P','2026-01-15','','Locked']);
  eq(f.map(n=>all(n,'bind')[0].getAttribute('ref')),f.map(n=>'$record.'+n.getAttribute('name')));
  eq(all(f[2],'items').map(i=>all(i,'text').map(t=>t.textContent)),[['Basic','Plus'],['B','P']]);
  eq(f[5].getAttribute('access'),'readOnly');
  eq(all(parse(out),'draw').map(n=>all(n,'value')[0].textContent),['Name ',' end']);
  let rejected=false;
  try{Flow.validate(out.xml.replace('$record.Customer','$record.Wrong'),out.flow);}catch(e){rejected=e.message.includes('interactiveFieldsPreserved');}
  eq(rejected,true);
  eq(f[0].parentElement.getAttribute('layout'),'lr-tb');
  const profile=app.Maintain.profile(out.flow,out.model);
  profile.names[out.flow.inputs[0].key]='EditedName';
  const renamed=await Converter.convert(fields,{profile});
  const edited=all(parse(renamed),'field')[0];
  eq(edited.getAttribute('name'),'EditedName');
  eq(all(edited,'bind')[0].getAttribute('ref'),'$record.Customer');
  await capture(fields,out.xml);
  report('Bound fields, selection values, locking, placeholders and tamper detection');
  const item=sdt('Row','<w15:repeatingSectionItem/>',para(sdt('SKU','<w:text/>',run('ABC'))));
  const repeat=await make('repeat',sdt('Lines','<w15:repeatingSection/>',item));
  const repeated=await Converter.convert(repeat,{grouping:false});
  const group=all(parse(repeated),'subform').find(n=>n.getAttribute('name')==='Lines');
  eq(all(group,'occur')[0].getAttribute('max'),'-1');
  eq(all(group,'bind')[0].getAttribute('ref'),'$record.Lines[*]');
  eq(all(all(group,'field')[0],'bind')[0].getAttribute('ref'),'SKU');
  await capture(repeat,repeated.xml);
  await blocked(await make('multiple',sdt('Lines','<w15:repeatingSection/>',item+item)),'REPEAT_STRUCTURE');
  report('Repeat template, relative binding and unsupported populated repetitions');
  const dupe=para(sdt('Same','<w:text/>',run('X'))+sdt('Same','<w:text/>',run('Y')));
  await blocked(await make('duplicate',dupe),'DUPLICATE_BINDING');
  report('Duplicate data bindings');
  const combo=sdt('Special / options','<w:comboBox><w:listItem w:value="Apple"/></w:comboBox>',run('Orange'));
  const tick='<w:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr><w:t>&#xF0FC;</w:t></w:r>';
  const mixed=await make('mixed',para(tick)+'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>'+para(combo)+'</w:tc></w:tr></w:tbl>'+
    para('<w:fldSimple w:instr="PAGE">'+run('1')+'</w:fldSimple>'));
  const combined=await Converter.convert(mixed);
  const comboXML=parse(combined);
  const entry=all(comboXML,'field').find(n=>all(n,'choiceList').length);
  eq(all(entry,'bind')[0].getAttribute('ref'),'$record.Field_SpecialOptions');
  eq(all(entry,'value')[0].textContent,'Orange');
  eq(all(entry,'choiceList')[0].getAttribute('textEntry'),'1');
  eq(all(comboXML,'script').length,1);
  eq(combined.flow.objects[0].text,'✓');
  eq(combined.flow.objects[0].tokens[0].style.family,'Segoe UI Symbol');
  await capture(mixed,combined.xml);
  report('Table combo, tag normalization, symbol fonts and live page counters');
  const spacing=await make('spacing',para('<w:pPr><w:spacing w:after="120"/></w:pPr>'+run('Top'))+
    para('<w:pPr><w:spacing w:before="200"/></w:pPr><w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>'));
  const spaced=await Converter.convert(spacing);
  eq(spaced.flow.objects.map(n=>n.text),['Top','✓']);
  eq(spaced.flow.objects[0].metrics.after+spaced.flow.objects[1].metrics.before,10);
  await capture(spacing,spaced.xml);
  report('Paragraph spacing and Wingdings tick');
  const row=(start,text)=>`<w:tr><w:tc><w:tcPr><w:vMerge w:val="${start?'restart':'continue'}"/></w:tcPr>${para(run(text))}</w:tc><w:tc>${para(run('Other'))}</w:tc></w:tr>`;
  const table=t=>'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'+row(true,'First')+row(false,t)+'</w:tbl>';
  await Converter.convert(await make('normal',table('')));
  const merge=await make('merge',table('Preserve me'));
  await blocked(merge,'MERGE_CONTINUATION_CONTENT');
  const merged=await Converter.convert(merge,{strict:false});
  eq(all(parse(merged),'draw').some(n=>all(n,'value')[0].textContent==='Preserve me'),true);
  await capture(merge,merged.xml);
  report('Ordinary merges and strict/draft handling of continuation content');
  const sect='<w:sectPr><w:headerReference w:type="even" r:id="header1"/><w:footerReference w:type="even" r:id="footer1"/></w:sectPr>';
  const stories={settings:`<w:settings ${ns}><w:evenAndOddHeaders/></w:settings>`,header1:`<w:hdr ${ns}>${para(run('Even header'))}</w:hdr>`,footer1:`<w:ftr ${ns}>${para(run('Even footer'))}</w:ftr>`};
  const facing=await make('facing',para('<w:pPr>'+sect+'</w:pPr>'+run('One'))+para(run('Two'))+sect,stories);
  await blocked(facing,'FLOW_FACING_SECTIONS');
  const draft=await Converter.convert(facing,{strict:false});
  const even=all(parse(draft),'pageArea').filter(p=>p.getAttribute('oddOrEven')==='even');
  eq(even.length,2);
  for(const page of even)eq(all(page,'draw').map(d=>all(d,'value')[0].textContent),['Even header','Even footer']);
  await capture(facing,draft.xml);
  report('Multi-section facing masters and strict parity guard');
}
