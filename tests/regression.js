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
  async function make(name, body, stories={}, picture=null) {
    const zip=new JSZip();
    const types={document:'document.main',settings:'settings',header1:'header',footer1:'footer',numbering:'numbering'};
    const parts={document:`<w:document ${ns}><w:body>${body}</w:body></w:document>`,...stories};
    const keys=Object.keys(parts);
    zip.file('[Content_Types].xml',`<Types xmlns="${ct}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/>${keys.map(k=>`<Override PartName="/word/${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${types[k]}+xml"/>`).join('')}</Types>`);
    zip.file('_rels/.rels',`<Relationships xmlns="${rel}"><Relationship Id="doc" Type="${r}/officeDocument" Target="word/document.xml"/></Relationships>`);
    zip.file('word/_rels/document.xml.rels',`<Relationships xmlns="${rel}">${keys.slice(1).map(k=>`<Relationship Id="${k}" Type="${r}/${types[k]}" Target="${k}.xml"/>`).join('')}${picture?`<Relationship Id="picture" Type="${r}/image" Target="media/picture.png"/>`:''}</Relationships>`);
    if(picture)zip.file('word/media/picture.png',picture,{base64:true});
    for(const [k,v] of Object.entries(parts))zip.file('word/'+k+'.xml',v);
    return new app.File([await zip.generateAsync({type:'uint8array'})],name+'.docx');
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
  eq(f.map(n=>n.getAttribute('name')),['fldCustomer','chkAgreed','ddlPlan','dtStart','fldBlank','fldNotes']);
  eq(f.map(n=>all(n,'ui')[0].firstElementChild.localName),['textEdit','checkButton','choiceList','dateTimeEdit','textEdit','textEdit']);
  eq(f.map(n=>all(n,'value')[0].textContent),['A & B','1','P','2026-01-15','','Locked']);
  eq(f.map(n=>all(n,'bind')[0].getAttribute('ref')),['Customer','Agreed','Plan','Start','Blank','Notes'].map(tag=>'$record.'+tag));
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
  const group=all(parse(repeated),'subform').find(n=>n.getAttribute('name')==='sfLines');
  eq(all(group,'occur')[0].getAttribute('max'),'-1');
  eq(all(group,'field')[0].getAttribute('name'),'fldSKU');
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
  // Both source paragraphs share the starting cell's object, each as its own paragraph.
  eq(all(parse(merged),'draw').map(n=>Array.from(n.getElementsByTagNameNS('http://www.w3.org/1999/xhtml','p')).map(p=>p.textContent)).find(t=>t.length),['First','Preserve me']);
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
  even.forEach((page,i)=>{
    eq(page.getAttribute('name'),'mpEvenSection'+(i+1));
    eq(all(page,'subform').map(n=>n.getAttribute('name')),['sfHeaderEvenSection'+(i+1),'sfFooterEvenSection'+(i+1)]);
    eq(all(page,'draw').map(n=>n.getAttribute('name')),['txtEvenHeader','txtEvenFooter']);
  });
  await capture(facing,draft.xml);
  report('Multi-section facing masters and strict parity guard');
  {
    const labelled=await make('caption',
      para(run('First name: ')+sdt('FirstName','<w:text/>',run('Jane')))+
      para(sdt('Agreement','<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>',run('☒'))+run(' I agree'))+
      para(run('Start date: ')+sdt('','<w:date w:fullDate="2026-08-10"/>',run('10 Aug')))+
      para(sdt('Only','<w:text/>',run('No label'))));
    const labelledOut=await Converter.convert(labelled);
    const doc=parse(labelledOut), labels=all(doc,'caption');
    eq(labels.map(c=>all(c,'value')[0].textContent),['First name: ',' I agree','Start date: ']);
    eq(labels.map(c=>c.getAttribute('placement')),['left','right','left']);
    eq(all(doc,'draw').length,0);
    eq(all(doc,'field').map(c=>c.getAttribute('name')),['fldFirstName','chkAgreement','dtStartDate','fldOnly']);
    eq(all(doc,'subform').filter(n=>n.getAttribute('layout')==='lr-tb').length,0);
    let editedTextRejected=false;
    try{Flow.validate(labelledOut.xml.replace('>First name: </text>', '>Different: </text>'), labelledOut.flow);}catch(e){editedTextRejected=e.message.includes('interactiveFieldsPreserved');}
    eq(editedTextRejected,true);
    await capture(labelled,labelledOut.xml);
    report('Native captions, untagged object names, no field wrappers and source label integrity');
  }
  {
    const rich=await make('rich',para(run('First ')+ '<w:r><w:rPr><w:b/></w:rPr><w:t>Name:</w:t></w:r>'+sdt('PersonName','<w:text/>',run('G'))));
    const richXML=parse(await Converter.convert(rich));
    eq(all(richXML,'caption').length,0);
    eq(all(richXML,'field').length,1);
    eq(all(richXML,'draw').length,1);
    eq(all(richXML,'field')[0].parentElement.getAttribute('name'),'sfPersonNameRow');
    const multi=await make('multi',Array.from({length:20},(_,i)=>para(run('Question '+i+': ')+sdt('Question'+i,'<w:text/>',run('answer')))).join(''));
    const multiXML=parse(await Converter.convert(multi));
    const previous=parse(await Converter.convert(multi,{workbench:false}));
    eq(['subform','draw','field'].reduce((sum,key)=>sum+all(previous,key).length,0),62);
    eq(all(multiXML,'caption').length,20);
    eq(all(multiXML,'field').length,20);
    eq(all(multiXML,'draw').length,0);
    eq(all(multiXML,'subform').length,2);
    const fieldMixed=await make('spacingtest',para('<w:pPr><w:spacing w:after="160"/></w:pPr>'+run('A'))+para('<w:pPr><w:pageBreakBefore/><w:spacing w:before="280"/><w:keepNext/></w:pPr>'+run('First &amp; Last Name: ')+sdt('Test','<w:text/>',run('')))+para(run('Body')));
    const mixedXML=parse(await Converter.convert(fieldMixed));
    eq(all(mixedXML,'field').length,1);
    eq(all(mixedXML,'caption').length,1);
    // One 11pt Times line (12.649pt) plus 14pt space before. Fields are as tall as Word's line.
    eq(all(mixedXML,'field')[0].getAttribute('minH'),'26.6489pt');
    eq(Array.from(all(mixedXML,'field')[0].children).find(n=>n.localName==='margin').getAttribute('topInset'),'14pt');
    eq(all(all(mixedXML,'field')[0],'keep')[0].getAttribute('next'),'contentArea');
    report('Mixed-format labels, a 20-field questionnaire and field spacing');
  }
  {
    const heading = (label, newPage=false) => para(
      '<w:pPr><w:keepNext/>'+(newPage?'<w:pageBreakBefore/>':'')+
      '<w:outlineLvl w:val="0"/></w:pPr>'+run(label));
    const input = (tag,label,value) => para(run(label+' ')+sdt(tag,'<w:text/>',run(value)));
    const instructions = [
      'Enter your name as it appears on your passport.',
      'Use an address where you can receive updates.',
      'We will send your application receipt by email.'
    ];
    const rows = [['Year','Job title'],['2025','Analyst'],['2026','Senior analyst']];
    const history = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="4500"/></w:tblGrid>'+
      rows.map(cells=>'<w:tr>'+cells.map(t=>'<w:tc>'+para(run(t))+'</w:tc>').join('')+'</w:tr>').join('')+'</w:tbl>';
    const form = await make('application',
      heading('Personal details')+instructions.map(t=>para(run(t))).join('')+
      input('FullName','Full name','Alex Smith')+input('Email','Email','alex@example.org')+
      heading('Employment history',true)+input('Employer','Employer','Example Ltd')+history+
      heading('Declaration')+para(run('I confirm that the information supplied is accurate.')));
    const revised = await Converter.convert(form);
    const documentXML = parse(revised), originalXML = parse(await Converter.convert(form,{workbench:false}));
    const count = doc => ['draw','field','subform'].reduce((total,kind)=>total+all(doc,kind).length,0);
    const before = count(originalXML), after = count(documentXML);
    eq(after<before,true);
    eq(after,23);
    eq(revised.flow.maintenance.totalNamedObjects,after);
    const direct = (parent,kind) => Array.from(parent.children).filter(c=>c.namespaceURI===xfa&&c.localName===kind);
    const value = node => direct(node,'value')[0].textContent;
    const personal = all(documentXML,'subform').find(n=>n.getAttribute('name')==='sfPersonalDetails');
    eq(!!personal,true);
    const headings = direct(personal.parentElement,'subform').flatMap(s=>direct(s,'draw').slice(0,1).map(value));
    eq(headings,['Personal details','Employment history','Declaration']);
    const mergedText = all(personal,'draw').filter(d=>value(d).includes(instructions[0]));
    eq(mergedText.length,1);
    eq(Array.from(mergedText[0].getElementsByTagNameNS('http://www.w3.org/1999/xhtml','p')).map(p=>p.textContent),instructions);
    const inputs = all(documentXML,'field');
    eq(inputs.map(n=>n.getAttribute('name')),['fldFullName','fldEmail','fldEmployer']);
    eq(inputs.map(n=>direct(n,'bind')[0].getAttribute('ref')),['$record.FullName','$record.Email','$record.Employer']);
    eq(inputs.map(value),['Alex Smith','alex@example.org','Example Ltd']);
    eq(inputs.map(n=>value(direct(n,'caption')[0]).trim()),['Full name','Email','Employer']);
    eq(all(personal,'field').length,2);
    const tables = all(documentXML,'subform').filter(n=>n.getAttribute('layout')==='table');
    eq(tables.length,1);
    eq(tables[0].getAttribute('name'),'tblEmploymentHistory');
    const outputRows = direct(tables[0],'subform').filter(n=>n.getAttribute('layout')==='row');
    eq(outputRows.map(r=>direct(r,'draw').map(value)),rows);
    eq(outputRows.map(r=>r.getAttribute('name')),['rowEmploymentHeader','rowEmploymentRecord','rowEmploymentRecord_2']);
    for(const row of outputRows)eq(direct(row,'draw').map(c=>c.getAttribute('name')),['cellYear','cellJobTitle']);
    eq(direct(personal,'draw').map(n=>n.getAttribute('name')),['txtPersonalDetailsHeading','txtPersonalDetailsInstructions']);
    for(const doc of [documentXML,originalXML]){
      eq(all(doc,'pageArea')[0].getAttribute('name'),'mpDefault');
      eq(all(doc,'contentArea')[0].getAttribute('name'),'caBodyDefault');
      eq(all(doc,'subform')[0].getAttribute('name'),'sfApplication');
      eq(all(doc,'subform').every(n=>/^(?:sf|tbl|row|cell)[A-Z]/.test(n.getAttribute('name'))),true);
      eq(all(doc,'draw').every(n=>/^(?:txt|cell)[A-Z]/.test(n.getAttribute('name'))),true);
    }
    eq(outputRows.every(r=>direct(r,'subform').length===0),true);
    const breaks = doc => ['breakBefore','breakAfter'].flatMap(k=>all(doc,k))
      .filter(n=>n.getAttribute('startNew')==='1').map(n=>n.getAttribute('targetType'));
    eq(breaks(documentXML),['pageArea']);
    eq(breaks(documentXML),breaks(originalXML));
    eq(all(documentXML,'pageArea').length,1);
    await capture(form,revised.xml);
    report(`Application form with named sections, captions, prose, native rows and a hard page break (${before} to ${after} objects)`);
  }
  {
    const normal=t=>para(run(t));
    const ordered=Array.from({length:300},(_,i)=>'Paragraph '+(i+1));
    const longFile=await make('long',ordered.map(normal).join(''));
    const long=await Converter.convert(longFile);
    const output=parse(long);
    const draws=all(output,'draw');
    eq(draws.length,60);
    eq(draws[0].getAttribute('name'),'txtBodyParagraphs1To5');
    eq(draws.at(-1).getAttribute('name'),'txtBodyParagraphs296To300');
    const paragraphs=draws.map(d=>Array.from(d.getElementsByTagNameNS('http://www.w3.org/1999/xhtml','p')).map(n=>n.textContent));
    eq(paragraphs.every(block=>block.length===5),true);
    eq(paragraphs.flat(),ordered);
    eq(draws.every(d=>!d.hasAttribute('h')&&!d.hasAttribute('maxH')),true);
    eq(long.flow.maintenance.largestBlockParagraphs,5);
    eq(all(output,'pageArea').length,1);
    const names=app.Maintain.profile(long.flow,long.model);
    names.names[long.flow.objects[1].key]='TermsAndConditions';
    const again=await Converter.convert(longFile,{profile:names,sharedStyles:true});
    const renamed=all(parse(again),'draw');
    eq(renamed.length,60);
    eq(renamed[1].getAttribute('name'),'TermsAndConditions');
    eq(renamed[1].getElementsByTagNameNS('http://www.w3.org/1999/xhtml','p')[0].textContent,'Paragraph 6');
    eq(again.flow.maintenance.profileUnmatched.length,0);
    const separated=await make('boundaries',normal('One')+normal('Two')+para('')+normal('Three')+normal('Four')+
      para('<w:bookmarkStart w:id="1" w:name="EffectiveDate"/>'+run('Date')+'<w:bookmarkEnd w:id="1"/>')+
      normal('Five')+para(run('Six ')+'<w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>'));
    const blocks=await Converter.convert(separated);
    eq(blocks.flow.objects.map(n=>n.text),['One\nTwo','Three\nFour','Date','Five\nSix bold']);
    eq(blocks.flow.maintenance.emptyParagraphsRepresentedAsSpacing,1);
    eq(blocks.xml.includes('font-weight:bold'),true);
    await capture(longFile,long.xml);
    report('300 paragraphs in 60 small text objects, saved names, bookmarks and styled runs');
    const sizes=result=>result.flow.objects.map(n=>n.paragraphs?.length||1);
    const short=await make('short',ordered.slice(0,11).map(normal).join(''));
    const standard=await Converter.convert(short);
    eq(sizes(standard),[5,5,1]);
    const profile=app.Maintain.profile(standard.flow,standard.model);
    const original=standard.flow.objects[0].key;
    profile.names[original]='EntireFirstBlock';
    const smaller=await Converter.convert(short,{maxParagraphsPerBlock:3,profile});
    eq(sizes(smaller),[3,2,3,2,1]); // Existing named starts remain boundaries.
    eq(smaller.flow.maintenance.profileUnmatched.includes(original),true);
    eq(smaller.flow.objects.some(o=>o.name==='EntireFirstBlock'),false);
    eq(sizes(await Converter.convert(short,{maxParagraphsPerBlock:3})),[3,3,3,2]);
    const single=await Converter.convert(await make('single',normal('First')+normal('Second')+
      para(run('Name: ')+sdt('FullName','<w:text/>',run('Jo')))),{maxParagraphsPerBlock:1});
    eq(sizes(single),[1,1]);
    eq(all(parse(single),'caption').length,1);
    for(const invalid of [0,6,1.5]){
      let stopped=false;
      try{await Converter.convert(short,{maxParagraphsPerBlock:invalid});}
      catch(error){stopped=error.message.includes('maxParagraphsPerBlock');}
      eq(stopped,true);
    }
    const sizeCase=async body=>sizes(await Converter.convert(await make('limit',body)));
    eq(await sizeCase(normal('x'.repeat(1500))+normal('y'.repeat(1499))),[2]);
    eq(await sizeCase(normal('x'.repeat(1500))+normal('y'.repeat(1500))),[1,1]);
    const longText='z'.repeat(3001);
    const intact=await Converter.convert(await make('intact',normal(longText)+normal('Alpha')+normal('Beta')));
    eq(sizes(intact),[1,2]);
    eq(intact.flow.objects[0].text,longText);
    eq(intact.flow.maintenance.oversizedSingleParagraphs,1);
    const styled=count=>para(Array.from({length:count},(_,i)=>i%2?
      '<w:r><w:rPr><w:b/></w:rPr><w:t>B</w:t></w:r>':run('A')).join(''));
    eq(await sizeCase(styled(24)+styled(24)),[2]);
    eq(await sizeCase(styled(24)+styled(25)),[1,1]);
    report('Configurable block size, saved-name boundaries, character budget and formatting budget');
    const repeatDoc=parse(await Converter.convert(repeat));
    eq(all(repeatDoc,'field')[0].parentElement.getAttribute('name'),'sfLines');
    const br=type=>'<w:r><w:br w:type="'+type+'"/></w:r>';
    const breakFile=await make('breaks',para(run('One')+br('page')+br('column')+run('Two'))+
      para(br('page'))+para('<w:pPr><w:outlineLvl w:val="0"/></w:pPr>'+run('Review'))+
      normal('After')+para(br('page')));
    const saved=await Converter.convert(breakFile);
    const manual=all(parse(saved),'breakBefore').filter(b=>!b.hasAttribute('target'));
    eq(manual.map(b=>b.getAttribute('targetType')),['pageArea','contentArea','pageArea','pageArea']);
    eq(manual[2].parentElement.getAttribute('name'),'sfReview');
    let missingBreak=false;
    try{Flow.validate(saved.xml.replace(/<breakBefore targetType="contentArea" startNew="1"\s*\/>/,''),saved.flow);}
    catch(e){missingBreak=e.message.includes('manualBreaksPreserved');}
    eq(missingBreak,true);
    report('Repeat-item hierarchy, consecutive page and column breaks, trailing breaks and break integrity');
  }
  {
    const proseLine=t=>para('<w:pPr><w:spacing w:after="180"/></w:pPr>'+run(t));
    const proseFile=await make('prose',['Alpha','Beta','Gamma'].map(proseLine).join(''));
    const prose=await Converter.convert(proseFile);
    eq(all(parse(prose),'draw').length,1);
    const paras=Array.from(parse(prose).getElementsByTagNameNS('http://www.w3.org/1999/xhtml','p'));
    eq(paras.map(p=>p.textContent),['Alpha','Beta','Gamma']);
    eq(paras.map(p=>p.getAttribute('style').includes('margin-bottom:9pt')),[true,true,false]);
    eq(prose.flow.objects[0].paragraphSources.length,3);
    eq(prose.flow.paragraphIntegrity.drawsSavedByConsolidation,2);
    let boundaryRejected=false;
    try{
      // Leave the concatenated string unchanged while moving a character to the next paragraph.
      Flow.validate(prose.xml.replace('>Alpha</p>','>Alph</p>').replace('>Beta</p>','>aBeta</p>'),prose.flow);
    }catch(e){boundaryRejected=e.evidence?.textIntegrity?.status==='failed';}
    eq(boundaryRejected,true);
    const separate=await Converter.convert(proseFile,{workbench:false});
    eq(all(parse(separate),'draw').length,3);
    eq(all(parse(await Converter.convert(proseFile,{textEncoding:'native-only'})),'draw').length,3);
    const edits=app.Regeneration.overrideTemplate(separate.flow);
    edits.entries.find(e=>e.key===separate.flow.objects[1].key).patch={name:'EditedMiddle'};
    const editedProse=await Converter.convert(proseFile,{overrides:edits});
    eq(all(parse(editedProse),'draw')[1].getAttribute('name'),'EditedMiddle');
    const boundaries=await make('boundaries',proseLine('Before')+para('<w:pPr><w:keepNext/></w:pPr>'+run('Keep'))+
      proseLine('Middle')+para('<w:pPr><w:pageBreakBefore/></w:pPr>'+run('Break'))+proseLine('End'));
    eq(all(parse(await Converter.convert(boundaries)),'draw').length,5);
    await capture(proseFile,prose.xml);
    report('Editable prose, paragraph boundaries, spacing and individual overrides');
  }
  {
    const declaration='<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>';
    const choices='<w:dropDownList><w:listItem w:value="Employed"/></w:dropDownList>';
    const file=await make('registration',
      para(run('Eligibility requirements: applicants must provide proof of residence.'))+
      para(sdt('fldFullName','<w:text/>',run('Jane Smith')))+
      para(sdt('AcceptDeclaration',declaration,run('☒'))+run(' I accept'))+
      para(sdt('EMPLOYMENT_STATUS',choices,run('Employed')))+
      para(run('Date of birth: ')+sdt('','<w:date w:fullDate="2000-02-01"/>',run('1 February')))+
      para(sdt('Text1','<w:alias w:val="Postal code"/><w:text/>',run('AB12')))+
      para(sdt('postalCode','<w:text/>',run('CD34')))+
      para(sdt('','<w:text/>',run('SensitiveValue'))));
    const first=await Converter.convert(file), doc=parse(first);
    eq(all(doc,'draw').map(n=>n.getAttribute('name')),['txtEligibilityRequirements']);
    eq(first.flow.inputs.map(n=>n.name),['fldFullName','chkAcceptDeclaration','ddlEmploymentStatus','dtDateOfBirth','fldPostalCode','fldPostalCode_2','fldTextEntry']);
    const refs=first.flow.inputs.map(n=>n.binding);
    eq(refs.slice(0,3),['$record.fldFullName','$record.AcceptDeclaration','$record.EMPLOYMENT_STATUS']);
    eq(refs.slice(4,6),['$record.Text1','$record.postalCode']);
    eq(first.flow.treeNodes.every(n=>app.Maintain.validName(n.name)&&!/(Field_B_|SensitiveValue|JaneSmith)/i.test(n.name)),true);
    const profile=app.Maintain.profile(first.flow,first.model);
    // Simulate a new sibling that would otherwise take the later field's saved name.
    delete profile.names[first.flow.inputs[4].key];
    profile.names[first.flow.inputs[5].key]='fldPostalCode';
    profile.names[first.flow.inputs[3].key]='BirthDateOverride';
    const second=await Converter.convert(file,{profile});
    eq(second.flow.inputs.slice(3,6).map(n=>n.name),['BirthDateOverride','fldPostalCode_2','fldPostalCode']);
    eq(second.flow.inputs.map(n=>n.binding),refs);
    await capture(file,first.xml);
    report('Field prefixes, aliases, captions, collisions, saved names and stable bindings');
  }
  {
    const cell=body=>'<w:tc>'+para(body)+'</w:tc>';
    const file=await make('jobs','<w:tbl><w:tblPr><w:tblCaption w:val="Employment history"/></w:tblPr>'+
      '<w:tblGrid><w:gridCol w:w="2700"/><w:gridCol w:w="2700"/></w:tblGrid>'+
      '<w:tr><w:trPr><w:tblHeader/></w:trPr>'+cell(run('Employer name'))+cell(run('Start date'))+'</w:tr>'+
      '<w:tr>'+cell(sdt('','<w:text/>',run('Example Ltd')))+cell(run('2026'))+'</w:tr></w:tbl>');
    const jobs=await Converter.convert(file);
    eq(jobs.flow.treeNodes.filter(n=>['table','row','cell','input'].includes(n.kind)||n.cellParagraph).map(n=>n.name),
      ['tblEmploymentHistory','rowEmploymentHeader','cellEmployerName','cellStartDate','rowEmploymentRecord','fldEmployerName','cellStartDate']);
    const leader=out=>all(parse(out),'overflow').find(n=>n.hasAttribute('leader')).getAttribute('leader');
    eq(leader(jobs),'rowEmploymentHeader[0]');
    const profile=app.Maintain.profile(jobs.flow,jobs.model);
    profile.names[jobs.flow.treeNodes.find(n=>n.kind==='row').key]='SavedHeader';
    eq(leader(await Converter.convert(file,{profile})),'SavedHeader[0]');
    await capture(file,jobs.xml);
    report('Table captions, repeating header references and untagged inputs in named columns');
  }
  {
    const profile=app.Maintain.profile(combined.flow,combined.model);
    profile.names[combined.flow.root.key]='EditedRoot';
    profile.names[combined.flow.sections[0].key]='EditedSection';
    profile.names[combined.flow.treeNodes.find(n=>n.name==='txtPageNumber').key]='EditedPageNumber';
    const updated=await Converter.convert(mixed,{profile});
    const script=all(parse(updated),'script')[0].textContent;
    // An ordinary counter refers to no object by name, so renaming cannot stop it.
    eq(script,'this.rawValue = xfa.layout.absPage(this.parent) + 1;');
    eq(updated.flow.treeNodes.some(n=>n.name==='EditedPageNumber'),true);
    eq(updated.flow.treeNodes.find(n=>n.kind==='counter').name,'fldCurrentPage');
    report('Live page counters survive renaming');
  }
  {
    const source=await make('columns',para(run('Column one'))+
      '<w:sectPr><w:pgBorders><w:top w:val="single" w:sz="8" w:space="8"/></w:pgBorders>'+
      '<w:cols w:num="2" w:space="360"/><w:titlePg/></w:sectPr>');
    const result=await Converter.convert(source),xml=parse(result);
    const masters=all(xml,'pageArea');
    eq(masters.map(m=>m.getAttribute('name')),['mpFirst','mpDefault']);
    eq(all(xml,'contentArea').map(m=>m.getAttribute('name')),['caBodyFirstColumn1','caBodyFirstColumn2','caBodyDefaultColumn1','caBodyDefaultColumn2']);
    eq(masters.map(m=>all(m,'draw')[0].getAttribute('name')),['drawPageBorder','drawPageBorder']);
    eq(all(xml,'breakBefore')[0].getAttribute('target'),'#'+masters[0].getAttribute('id'));
    // The first-page master is used once. The page set then continues with the default one.
    eq(masters.map(m=>all(m,'occur')[0].getAttribute('max')),['1','-1']);
    eq(all(xml,'overflow').length,0);
    report('Master pages, columns and borders use readable names with stable page targets');
  }
  {
    // Exercise Word picture metadata without needing a browser image decoder.
    const pictures=[
      {kind:'image',source:'logo',picture:{title:'Company Logo',name:'Picture 2'}},
      {kind:'image',source:'signature',picture:{name:'Picture 1',alt:'Customer signature'}}
    ];
    const flow={objects:pictures,sections:[{index:1,bodyWidth:468,body:pictures,masters:[]}]};
    app.Maintain.prepare(flow,{title:'Application',sourceMap:{}});
    eq(pictures.map(n=>n.name),['imgCompanyLogo','imgCustomerSignature']);
    report('Image objects use Word titles and descriptive alt text ahead of generic picture names');
  }
  const settings=(mode,extra='')=>({settings:`<w:settings ${ns}><w:compat>${extra}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`});
  const child=(n,tag)=>Array.from(n.children).find(c=>c.localName===tag);
  const points=(n,key)=>parseFloat(n?.getAttribute(key)||'0');
  const near=(got,want,slack=0.6)=>{if(!(Math.abs(got-want)<=slack))throw Error(`Expected about ${want}, got ${got}`);};
  const named=(doc,tag,name)=>{const n=all(doc,tag).find(e=>e.getAttribute('name')===name);if(!n)throw Error('Missing '+name);return n;};
  const xhtml='http://www.w3.org/1999/xhtml', embedNS='http://www.xfa.org/schema/xfa-data/1.0/';
  const arial='<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>';
  const text=t=>`<w:r>${arial}<w:t xml:space="preserve">${t}</w:t></w:r>`;
  {
    // One Word line stays one line: measured labels, a tab stop and controls of one text line.
    const doc=parse(await Converter.convert(await make('row',para('<w:pPr><w:tabs><w:tab w:val="left" w:pos="4000"/></w:tabs></w:pPr>'+text('Name ')+
      sdt('PersonName','<w:text/>',text('Jo'))+`<w:r>${arial}<w:tab/></w:r>`+text('Date ')+sdt('SignedOn','<w:text/>',text('1 May'))),settings(15))));
    const row=named(doc,'subform','sfPersonNameAndSignedOnRow');
    eq(row.getAttribute('layout'),'lr-tb');
    eq(Array.from(row.children).filter(n=>['draw','field'].includes(n.localName)).map(n=>n.getAttribute('name')),['txtNameLabel','fldPersonName','txtDateLabel','fldSignedOn']);
    const parts=Array.from(row.children).filter(n=>n.hasAttribute('w')).map(n=>points(n,'w'));
    near(parts.reduce((a,b)=>a+b,0),468,0.1);
    near(parts[0]+parts[1],200,3); // The second label starts at the tab stop.
    near(points(named(doc,'field','fldPersonName'),'minH'),12.65,0.05); // The 11pt paragraph mark sets the line.
    report('Labels, tab stops and controls of one Word line share one row of Word height');
  }
  {
    const sentence=para(text('I, ')+sdt('Declarant','<w:text/>',text('Alex Smith'))+text(', of ')+sdt('Home','<w:text/><w:showingPlcHdr/>',text('your address'))+
      text(', declare that the information given on this form is correct and complete, and that I will report every change without delay.'));
    const file=await make('sentence',sentence,settings(15)),doc=parse(await Converter.convert(file));
    eq(all(doc,'draw').length,1);
    const fields=all(doc,'field'),spans=Array.from(doc.getElementsByTagNameNS(xhtml,'span')).filter(n=>n.hasAttributeNS(embedNS,'embed'));
    eq(fields.map(f=>[f.getAttribute('name'),f.getAttribute('presence')]),[['fldDeclarant','hidden'],['fldHome','hidden']]);
    eq(spans.map(n=>[n.getAttributeNS(embedNS,'embed'),n.getAttributeNS(embedNS,'embedMode')]),fields.map(f=>['#'+f.getAttribute('id'),'formatted']));
    eq(all(fields[1],'picture')[0].textContent,"null{'your address'}");
    const separate=parse(await Converter.convert(file,{inlineFields:'fillable'}));
    eq(all(separate,'field').some(f=>f.hasAttribute('presence')),false);
    report('A wrapped sentence with controls stays one text object, or gives fillable fields on request');
  }
  {
    const begin=(name,inner)=>`<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="${name}"/><w:enabled/>${inner}</w:ffData></w:fldChar></w:r>`;
    const code=t=>`<w:r><w:instrText xml:space="preserve"> ${t} </w:instrText></w:r>`,mark=t=>`<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
    const doc=parse(await Converter.convert(await make('legacy',
      para(run('Name: ')+begin('StaffName','<w:textInput><w:maxLength w:val="30"/></w:textInput>')+code('FORMTEXT')+mark('separate')+run('\u2002\u2002\u2002\u2002\u2002')+mark('end'))+
      para(begin('Approved','<w:checkBox><w:sizeAuto/><w:checked/></w:checkBox>')+code('FORMCHECKBOX')+mark('end')+run(' Approved'))+
      para(run('Country: ')+begin('Country','<w:ddList><w:result w:val="1"/><w:listEntry w:val="France"/><w:listEntry w:val="Germany"/></w:ddList>')+code('FORMDROPDOWN')+mark('end')))));
    const fields=all(doc,'field');
    eq(fields.map(f=>f.getAttribute('name')),['fldStaffName','chkApproved','ddlCountry']);
    eq(fields.map(f=>child(f,'value').textContent),['','1','Germany']);
    eq(all(fields[0],'text').some(t=>t.getAttribute('maxChars')==='30'),true);
    report('Legacy Word form fields become native fields');
  }
  {
    const box=on=>`<w14:checkbox><w14:checked w14:val="${on}"/></w14:checkbox>`;
    const choice=para(run('Are you a resident? ')+sdt('ResidentYes',box(1),run('☒'))+run(' Yes  ')+sdt('ResidentNo',box(0),run('☐'))+run(' No'));
    const cell=(body,w,jc='')=>`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${para((jc?`<w:pPr><w:jc w:val="${jc}"/></w:pPr>`:'')+body)}</w:tc>`;
    const edge=k=>`<w:${k} w:val="single" w:sz="8" w:color="000000"/>`;
    const table='<w:tbl><w:tblPr><w:tblBorders>'+['top','left','bottom','right','insideH','insideV'].map(edge).join('')+'</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid>'+
      '<w:tr>'+cell(text('Monthly rent'),3000)+cell(sdt('Rent','<w:text/>',text('1,250.00')),2000,'right')+'</w:tr></w:tbl>';
    const doc=parse(await Converter.convert(await make('cells',choice+table,settings(15))));
    eq(all(doc,'caption').map(c=>c.textContent.trim()),['Yes','No']);
    eq(all(doc,'checkButton').map(c=>c.getAttribute('mark')),['cross','cross']);
    const rent=named(doc,'field','fldRent');
    eq(rent.parentElement.getAttribute('layout'),'row');
    eq(rent.parentElement.getAttribute('name'),'rowMonthlyRent');
    eq(child(rent,'para').getAttribute('hAlign'),'right');
    eq(all(child(rent,'border'),'edge').map(e=>e.getAttribute('thickness')),['1pt','1pt','1pt','1pt']);
    near(points(rent,'minH'),13.65,0.05); // One 12.65pt line plus one 1pt rule.
    report('Tick box captions, fields as table cells, alignment and row height');
  }
  {
    const doc=parse(await Converter.convert(await make('date',para(run('Start: ')+sdt('Start','<w:date w:fullDate="2026-01-15T00:00:00Z"><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-GB"/></w:date>',run('15 January 2026'))))));
    const field=all(doc,'field')[0];
    eq([field.getAttribute('locale'),all(field,'picture')[0].textContent,child(field,'value').textContent],['en_GB','date{D MMMM YYYY}','2026-01-15']);
    report('Date fields keep the display format and language of Word');
  }
  {
    const canvas=document.createElement('canvas');canvas.width=canvas.height=4;
    const png=canvas.toDataURL('image/png').split(',')[1],wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',a='http://schemas.openxmlformats.org/drawingml/2006/main';
    const picture=(id,title)=>`<w:r><w:drawing><wp:inline xmlns:wp="${wp}"><wp:extent cx="1270000" cy="635000"/><wp:docPr id="${id}" name="Picture ${id}" title="${title}"/><a:graphic xmlns:a="${a}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="picture"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const doc=parse(await Converter.convert(await make('pictures',
      para('<w:pPr><w:jc w:val="right"/></w:pPr>'+picture(1,'Company logo'))+
      para('<w:pPr><w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr>'+picture(2,'Letterhead')+'<w:r><w:tab/></w:r>'+run('Form 12')),settings(15),png)));
    const logo=named(doc,'draw','imgCompanyLogo');
    near(points(child(logo,'margin'),'leftInset'),368,0.1);near(points(logo,'w'),468,0.1);
    const line=named(doc,'subform','sfLetterheadLine');
    eq(Array.from(line.children).filter(n=>n.localName==='draw').map(n=>n.getAttribute('name')),['imgLetterhead','txtForm']);
    near(points(child(named(doc,'draw','txtForm'),'margin'),'topInset'),50+2.38-12.65,0.3); // The baselines meet.
    report('Aligned pictures and a letterhead line keep their position without wrappers');
  }
  {
    // A logo that Word anchors to the page, above the text, has page coordinates on the first master.
    const canvas=document.createElement('canvas');canvas.width=canvas.height=4;
    const wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',a='http://schemas.openxmlformats.org/drawingml/2006/main';
    const logo=`<w:r><w:drawing><wp:anchor xmlns:wp="${wp}" behindDoc="0"><wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>190500</wp:posOffset></wp:positionV><wp:extent cx="1905000" cy="635000"/><wp:wrapNone/><wp:docPr id="3" name="Picture 3" title="Council crest"/><a:graphic xmlns:a="${a}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="picture"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    const doc=parse(await Converter.convert(await make('crest',para(logo+run('Dear resident'))+para('<w:pPr><w:tabs><w:tab w:val="left" w:leader="underscore" w:pos="4000"/></w:tabs></w:pPr>'+run('Signed')+'<w:r><w:tab/></w:r>'),settings(15),canvas.toDataURL('image/png').split(',')[1])));
    const crest=named(doc,'draw','imgCouncilCrest');
    eq(crest.parentElement.getAttribute('name'),'mpFirst');
    eq(['x','y','w','h'].map(k=>points(crest,k)),[231,15,150,50]);
    eq(all(doc,'pageArea').map(p=>all(p,'draw').length),[1,0]);
    // Adobe's documented form has a space between the keyword and the pattern.
    eq(child(named(doc,'draw','txtSigned'),'para').getAttribute('tabStops'),'left leader (rule) 200pt');
    report('A logo in the page margin sits on the first master, and tab leaders use the documented syntax');
  }
  {
    const border=k=>`<w:${k} w:val="single" w:sz="8" w:space="4" w:color="C00000"/>`;
    const doc=parse(await Converter.convert(await make('frame',para('<w:pPr><w:pBdr>'+['top','left','bottom','right'].map(border).join('')+'</w:pBdr><w:shd w:val="clear" w:fill="FFEEDD"/></w:pPr>'+run('Call us first'))+para(run('Next')),settings(15))));
    const draw=named(doc,'draw','txtCallUsFirst');
    eq(all(doc,'draw').length,2);eq(all(doc,'subform').length,2);
    near(points(child(child(draw,'border'),'margin'),'leftInset'),-4.5,0.01);
    near(points(child(draw,'margin'),'leftInset'),0,0.01);
    report('A framed paragraph is one object with its border outside the text');
  }
  {
    const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>'+para(run('A'))+'</w:tc><w:tc>'+para(run('B'))+'</w:tc></w:tr></w:tbl>';
    const body=para(run('One'))+table+para('<w:pPr><w:pageBreakBefore/><w:spacing w:before="400"/></w:pPr>'+run('Two'));
    const widths=async mode=>{
      const doc=parse(await Converter.convert(await make('mode'+mode,body,settings(mode))));
      return [all(doc,'subform').find(n=>n.getAttribute('layout')==='table').getAttribute('columnWidths').split(' ').map(parseFloat),points(child(named(doc,'draw','txtTwo'),'margin'),'topInset')];
    };
    // Word 2010 and earlier hang the table edge into the margin and keep space at a page top.
    const [[old],oldSpace]=await widths(14),[[current],space]=await widths(15);
    near(old,94.6,0.05);near(current,100,0.05);near(oldSpace,20,0.01);near(space,0,0.01);
    const gap=async extra=>points(child(all(parse(await Converter.convert(await make('gap',para('<w:pPr><w:spacing w:after="200"/><w:jc w:val="center"/></w:pPr>'+run('One'))+para('<w:pPr><w:spacing w:before="300"/></w:pPr>'+run('Two')),settings(15,extra)))),'draw')[0],'margin'),'bottomInset');
    near(await gap(''),15,0.01);near(await gap('<w:doNotUseHTMLParagraphAutoSpacing/>'),25,0.01);
    report('Table edge, page-top spacing and paragraph gaps follow the Word compatibility settings');
  }
  {
    // Arial 10pt has a natural line of 11.499pt. The mark uses the same font here.
    const line=async (spacing,inner=text('Same size'))=>{
      const doc=parse(await Converter.convert(await make('line',para(`<w:pPr><w:spacing ${spacing}/>${arial}</w:pPr>`+inner),settings(15)))),draw=all(doc,'draw')[0];
      return [points(child(draw,'para'),'lineHeight'),points(child(draw,'margin'),'bottomInset')];
    };
    eq(await line('w:line="240" w:lineRule="auto"'),[11.499,0]);
    eq(await line('w:line="360" w:lineRule="auto"'),[17.2485,0]);
    eq(await line('w:line="400" w:lineRule="exact"'),[20,0]);
    eq(await line('w:line="100" w:lineRule="atLeast"'),[11.499,0]);
    // One large word in a wrapped paragraph raises one line, not all of them.
    const [height,excess]=await line('w:line="240" w:lineRule="auto"','<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="48"/></w:rPr><w:t xml:space="preserve">Big </w:t></w:r>'+text('and ordinary words that go on for several lines. '.repeat(8)));
    near(height,11.499,0.01);near(excess,27.6-11.5,0.1);
    report('Line heights follow single, multiple, exact and minimum spacing');
  }
  {
    // A one-line header with a blank line below it fits above the 1in margin. A tall one pushes the body down.
    const top=async lines=>{
      const sect='<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/></w:sectPr>';
      const doc=parse(await Converter.convert(await make('header',para(run('Body'))+sect,{...settings(15),header1:`<w:hdr ${ns}>${para(run('Head')).repeat(lines)}${para('')}</w:hdr>`})));
      return points(all(doc,'contentArea')[0],'y');
    };
    near(await top(1),72,0.01);near(await top(4),36+5*12.6489,0.1);
    report('Only a header taller than the top margin moves the body');
    const brk=para('<w:r><w:br w:type="page"/></w:r>'),blank=parse(await Converter.convert(await make('blank',para(run('One'))+brk+brk+para(run('Three')))));
    eq(all(blank,'breakBefore').filter(b=>b.getAttribute('startNew')==='1').length,2);
    eq(all(blank,'draw').map(d=>d.getAttribute('name')).includes('txtBlankPage'),true);
    report('Two page breaks in a row keep the blank page');
  }
  {
    const numbering=`<w:numbering ${ns}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>`+
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>';
    const item=(num,t,mark='')=>para(`<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${num}"/></w:numPr>${mark}</w:pPr>`+run(t));
    const out=await Converter.convert(await make('lists',item(1,'Apples')+item(2,'Pears')+para('<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr><w:del w:id="2" w:author="A"><w:r><w:delText>Gone</w:delText></w:r></w:del>')+item(1,'Plums')+item(3,'Restart'),{...settings(15),numbering}));
    // The items of one list share a text object, with one XHTML paragraph each.
    eq(out.flow.objects.map(o=>(o.paragraphs||[o]).map(p=>p.text.replace('\t',' '))),[['1. Apples','2. Pears','3. Plums'],['1. Restart']]);
    eq(out.flow.objects[0].name,'txtApplesNumberedList');
    // Real lists are optional. They hold no typed numbers, and a list that Word continues later stays typed.
    const automatic=async(name,body)=>parse(await Converter.convert(await make(name,body,{...settings(15),numbering}),{automaticLists:true}));
    const real=await automatic('native',item(1,'Apples')+item(1,'Pears'));
    const ol=real.getElementsByTagNameNS('http://www.w3.org/1999/xhtml','ol')[0];
    eq(ol.getAttribute('style'),'list-style-type:decimal');
    eq([...ol.children].map(li=>li.localName+':'+li.textContent),['li:Apples','li:Pears']);
    const continued=await automatic('continued',item(1,'Apples')+item(1,'Pears')+para(run('Text between'))+item(1,'Plums'));
    eq(continued.getElementsByTagNameNS('http://www.w3.org/1999/xhtml','ol').length,0);
    eq(all(continued,'draw').at(-1).textContent.trim(),'3.Plums');
    report('List numbers continue across instances, restart on request and skip deleted items');
  }
  {
    // Rotated cells: one rotated text whose line length is the row height.
    const cell=(t,direction='',extra='')=>`<w:tc><w:tcPr>${extra}${direction?`<w:textDirection w:val="${direction}"/>`:''}</w:tcPr>${para(run(t))}</w:tc>`;
    const table=(grid,rows)=>`<w:tbl><w:tblPr><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid.map(g=>`<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>${rows.map(([h,cells])=>`<w:tr>${h?`<w:trPr><w:trHeight w:val="${h}"/></w:trPr>`:''}${cells}</w:tr>`).join('')}</w:tbl>`;
    const out=await Converter.convert(await make('rotated',table([1000,1000,3000],[[1800,cell('Upwards','btLr')+cell('Downwards','tbRl')+cell('Plain')]])+para('')+
      table([800,3000],[[600,cell('Income','btLr','<w:vMerge w:val="restart"/>')+cell('First')],[600,cell('','btLr','<w:vMerge/>')+cell('Second')],[600,cell('','btLr','<w:vMerge/>')+cell('Third')]]),settings(15)));
    const doc=parse(out),turned=all(doc,'draw').filter(d=>d.hasAttribute('rotate'));
    eq(turned.map(d=>[d.textContent.trim(),d.getAttribute('rotate'),points(d,'x'),points(d,'y'),points(d,'w')]),
      [['Upwards','90',5,90,90],['Downwards','270',45,0,90],['Income','90',5,90,90]]);
    eq(turned.map(d=>points(d.parentElement,'h')),[90,90,90]);
    eq([...out.model.warnings.keys()].filter(c=>c.startsWith('CELL_')),[]);
    // The set height of a row is also on its first cell, so every renderer draws the cells that tall.
    const rows=all(doc,'subform').filter(r=>r.getAttribute('layout')==='row'&&points(r,'minH')===30);
    eq(rows.map(r=>points([...r.children].find(c=>c.localName==='draw'),'minH')),[30,30,30]);
    report('Rotated cells keep their direction, and cells are as tall as their row');
  }
  {
    // Repeating sections inside tables: one repeat, with the data path of its own scope.
    const cell=b=>`<w:tc><w:tcPr/>${b}</w:tc>`,table=rows=>`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
    const lines=b=>sdt('Lines','<w15:repeatingSection/>',sdt('Line','<w15:repeatingSectionItem/>',b)),sku=sdt('SKU','<w:text/>',run('ABC'));
    const shape=async(name,body)=>{const doc=parse(await Converter.convert(await make(name,body,settings(15))));
      return [all(doc,'subform').filter(n=>child(n,'occur')).map(n=>[n.getAttribute('layout'),child(n,'bind').getAttribute('ref')]),all(doc,'field').map(n=>child(n,'bind').getAttribute('ref'))];};
    eq(await shape('cellrepeat',table('<w:tr>'+cell(para(run('Label')))+cell(lines(para(sku)))+'</w:tr>')),[[['tb','$record.Lines[*]']],['SKU']]);
    eq(await shape('rowrepeat',table('<w:tr>'+cell(para(run('Head')))+cell(para(run('Value')))+'</w:tr>'+lines('<w:tr>'+cell(para(run('Code'))+para(sku))+cell(para(sdt('Qty','<w:text/>',run('2'))))+'</w:tr>'))),[[['row','$record.Lines[*]']],['SKU','Qty']]);
    // Different tags never share a value, and two tick boxes never do.
    const box=tag=>sdt(tag,'<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>',run('☐'));
    await blocked(await make('collide',para(box('Option-A'))+para(box('Option A'))),'DUPLICATE_BINDING');
    await blocked(await make('texts',para(sdt('Ref-A','<w:text/>',run('X')))+para(sdt('Ref A','<w:text/>',run('X')))),'DUPLICATE_BINDING');
    await blocked(await make('boxes',para(box('Agree'))+para(box('Agree'))),'DUPLICATE_BINDING');
    report('Repeats inside tables keep one scope, and different answers never share a value');
  }
  {
    // The source inventory: lost numbers count, content that Word does not show does not.
    const lost=t=>para(run('Before'))+para('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r>'+run(t));
    await blocked(await make('number',lost('12345')),'SOURCE_TEXT_MISSING');
    const status=async(name,body,stories={})=>(await Converter.convert(await make(name,body,{...settings(15),...stories}))).evidence.sourceInventory.status;
    const page=`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('7')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    eq(await status('counter',para(run('Page ')+page)),'passed');
    const mark=type=>`<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`,code=t=>`<w:r><w:instrText xml:space="preserve">${t}</w:instrText></w:r>`;
    eq(await status('condition',para(run('Total ')+mark('begin')+code(' IF ')+page+code(' &gt; 2 "more" "less" ')+mark('separate')+run('less')+mark('end'))),'passed');
    for(const type of ['first','even'])eq(await status('inactive',para(run('Body'))+`<w:sectPr><w:headerReference w:type="${type}" r:id="header1"/></w:sectPr>`,{header1:`<w:hdr ${ns}>${para(run('Switched off'))}</w:hdr>`}),'passed');
    for(const hyphen of ['noBreakHyphen','softHyphen'])eq(await status('hyphen',para(`<w:r><w:t>non</w:t><w:${hyphen}/><w:t>profit</w:t></w:r>`)),'passed');
    eq(await status('symbol',para('<w:r><w:t>angle</w:t><w:sym w:font="Symbol" w:char="F061"/><w:t>10</w:t></w:r>')),'passed');
    eq(await status('branch',para(run('Start ')+`<mc:AlternateContent><mc:Choice xmlns:zz="urn:unsupported" Requires="zz">${run('Futuristic')}</mc:Choice><mc:Fallback>${run('Ordinary')}</mc:Fallback></mc:AlternateContent>`)),'passed');
    report('Lost numbers block strict export, and content that Word does not show never does');
  }
  {
    // Word counts all instances of one abstract list together, also when one of them restarts.
    const numbering=`<w:numbering ${ns}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>${[[1,1],[2,10]].map(([id,start])=>`<w:num w:numId="${id}"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="${start}"/></w:lvlOverride></w:num>`).join('')}</w:numbering>`;
    const li=(id,t)=>para(`<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr></w:pPr>`+run(t));
    const out=await Converter.convert(await make('interleaved',li(1,'A')+li(2,'B')+li(1,'A')+li(2,'B'),{...settings(15),numbering}));
    eq(out.flow.objects.flatMap(o=>(o.paragraphs||[o]).map(p=>p.text.split('\t')[0])),['1.','10.','11.','12.']);
    // A saved block name survives one edited paragraph, not a block with mostly new content.
    const p=(id,t)=>`<w:p w14:paraId="0000000${id}">${run(t)}</w:p>`,block=list=>make('block',list.map((t,i)=>p(i+1,t)).join(''),settings(15));
    const first=await Converter.convert(await block(['One','Two','Three'])),saved=app.Maintain.profile(first.flow,first.model);
    saved.names[first.flow.objects[0].key]='txtTerms';
    const named_=async list=>(await Converter.convert(await block(list),{profile:saved})).flow.objects[0].name==='txtTerms';
    eq([await named_(['One','Two edited','Three']),await named_(['One','Other','Different'])],[true,false]);
    report('Restarted lists share one counter, and block names follow their content');
  }
  {
    // Headers: a table of fields has its real height, and anchored shapes have page coordinates.
    const wps='http://schemas.microsoft.com/office/word/2010/wordprocessingShape',wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',a='http://schemas.openxmlformats.org/drawingml/2006/main';
    const head=b=>({...settings(15),header1:`<w:hdr ${ns}>${b}</w:hdr>`}),sect='<w:sectPr><w:headerReference w:type="default" r:id="header1"/></w:sectPr>';
    const top=async(name,content)=>points(all(parse(await Converter.convert(await make(name,para(run('Body'))+sect,head('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>'+Array.from({length:8},(_,i)=>`<w:tr><w:tc><w:tcPr/>${para(content(i))}</w:tc></w:tr>`).join('')+'</w:tbl>'+para(''))))),'contentArea')[0],'y');
    near(await top('fieldhead',i=>sdt('F'+i,'<w:text/>',run('Value'))),await top('texthead',()=>run('Value')),0.5);
    const page=`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('1')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const box=`<w:r><w:drawing><wp:anchor xmlns:wp="${wp}" behindDoc="0"><wp:positionH relativeFrom="page"><wp:posOffset>2540000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV><wp:extent cx="1905000" cy="635000"/><wp:wrapNone/><wp:docPr id="3" name="Box"/><a:graphic xmlns:a="${a}"><a:graphicData uri="${wps}"><wps:wsp xmlns:wps="${wps}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${para(run('Boxed ')+page)}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    const doc=parse(await Converter.convert(await make('headbox',para(run('Body'))+sect,head(para(box+run('Head'))))));
    let shape=all(doc,'draw').find(d=>d.textContent.includes('Boxed'));while(!shape.hasAttribute('x'))shape=shape.parentElement;
    eq([shape.parentElement.localName,points(shape,'x'),points(shape,'y')],['pageArea',200,100]);
    report('Header tables of fields have a height, and header shapes keep their page position');
  }
  {
    // Data description: names and repeats of the XML that the form reads.
    const row=sdt('Line','<w15:repeatingSectionItem/>',para(sdt('SKU','<w:text/>',run('ABC'))));
    const file=await make('data',para(run('Name ')+sdt('Customer','<w:text/>',run('Ann')))+sdt('Lines','<w15:repeatingSection/>',row)+para(sdt('Notes','<w:text/>',run('None'))));
    const out=await Converter.convert(file),doc=parse(out),dd='http://ns.adobe.com/data-description/';
    const description=doc.getElementsByTagNameNS(dd,'dataDescription')[0],record=description.firstElementChild;
    eq([description.getAttributeNS(dd,'name'),record.localName],['sfData','sfData']);
    eq([...record.children].map(e=>[e.localName,e.getAttributeNS(dd,'maxOccur'),[...e.children].map(c=>c.localName)]),[['Customer',null,[]],['Lines','-1',['SKU']],['Notes',null,[]]]);
    eq(app.PreviewProfile.eligibility(out.xml).eligible,true);
    eq(app.PreviewProfile.eligibility(out.xml.replace('<Notes/>','<Notes>private</Notes>')).eligible,false);
    eq(app.Validation.xfa(out.xml.replace('<Notes/>','')).findings.map(f=>f.code),['DATA_DESCRIPTION']);
    eq(parse(await Converter.convert(await make('nodata',para(run('Text only'))))).getElementsByTagNameNS(dd,'dataDescription').length,0);
    report('The XDP describes the data that its fields read');
  }
  {
    // Shared styles: one definition per look. The leading is not repeated in the text.
    const bold='<w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>';
    const file=await make('shared',para(run('First '))+para('<w:pPr><w:jc w:val="center"/></w:pPr>'+run('Second ')+bold)+para('<w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:br w:type="page"/></w:r>')+para('<w:pPr><w:jc w:val="center"/></w:pPr>'+run('Third ')+bold),settings(15));
    const doc=parse(await Converter.convert(file,{sharedStyles:true})),proto=all(doc,'proto')[0];
    const body=all(doc,'draw').filter(d=>d.textContent.trim());
    eq(new Set(body.map(d=>child(d,'font').getAttribute('use'))).size,1);
    eq([...proto.children].every(p=>/^(?:font|para)_[A-Za-z]+(?:_\d+)?$/.test(p.getAttribute('id'))),true);
    eq(/line-height/.test(all(doc,'exData').map(e=>e.innerHTML).join('')),false);
    eq(all(parse(await Converter.convert(file)),'proto').length,0);
    report('Shared styles define each font and paragraph format once');
  }
  {
    // The checker rejects values that Adobe would ignore or misread.
    const sample=await Converter.convert(await make('checker',para('<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="6000"/></w:tabs></w:pPr>'+run('Total')+'<w:r><w:tab/></w:r>'+run('5'))+
      para(sdt('Agree','<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>',run('☒')))+'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>'+para(run('A'))+'</w:tc><w:tc>'+para(run('B'))+'</w:tc></w:tr></w:tbl>',settings(15)));
    eq(app.Validation.xfa(sample.xml).findings,[]);
    const found=(from,to)=>{const xml=sample.xml.replace(from,to);if(xml===sample.xml)throw Error('Nothing replaced: '+from);return [...new Set(app.Validation.xfa(xml).findings.map(f=>f.code))];};
    eq(found(/tabStops="[^"]*"/,'tabStops="banana 12"'),['TAB_STOPS']);
    eq(found('shape="square"','shape="hexagon"'),['ENUM']);
    eq(found('multiLine="1"','multiLine="yes"'),['ENUM']);
    eq(found('widows="2"','widows="abc"'),['INTEGER']);
    eq(found('<occur min="1" max="-1"/>','<occur min="5" max="2"/>'),['OCCUR']);
    eq(found(/<contentArea[^>]*\/>/,''),['CONTENT_AREA']);
    eq(found(/ colSpan="1"/,' colSpan="2"'),['TABLE_SPANS']);
    eq(found(/w="100pt" colSpan="1"/,'w="99pt" colSpan="1"'),['CELL_WIDTH']);
    eq(found('layout="table"','layout="tb"').includes('ROW_PARENT'),true);
    eq(found(/locale="[^"]*"/,'locale="English"'),['LOCALE']);
    eq(found('style="line-height:','style="text-align:banana;line-height:'),['RICH_CSS_VALUE']);
    report('The structure check rejects invalid values, spans, widths and occurrence limits');
  }
  {
    // A part larger than the ZIP directory says is not unpacked. Browser errors get a readable text.
    const file=await make('understated',para(run('word '.repeat(60000)))),bytes=new Uint8Array(await file.arrayBuffer()),view=new DataView(bytes.buffer);
    for(let p=0;p<bytes.length-46;p++)if(view.getUint32(p,true)===0x02014b50&&new TextDecoder().decode(bytes.subarray(p+46,p+46+view.getUint16(p+28,true)))==='word/document.xml')view.setUint32(p+24,1000,true);
    const failure=async f=>{try{await Converter.convert(f);}catch(e){return e.message;}return null;};
    eq((await failure(new app.File([bytes],'understated.docx'))).startsWith('A part of this DOCX is larger than the file declares'),true);
    eq(XDP.explain(new RangeError('Maximum call stack size exceeded')).message.startsWith('This document is nested too deeply'),true);
    eq(XDP.explain(new Error('Choose a .docx file.')).message,'Choose a .docx file.');
    report('Understated ZIP sizes and browser errors give a clear message');
  }
  {
    // The page: state of the checks, keyboard focus, and names saved from another document.
    const {Workbench,document:page}=app,$=id=>page.getElementById(id);
    const plain=await make('plain',para(run('Only text')),settings(15)),note=await make('note',para('<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>'+'marked words '.repeat(30)+'</w:t></w:r>'),settings(15));
    await Workbench.loadFile(plain);await Workbench.build();
    eq($('checksState').textContent,'Complete');eq(page.activeElement.id,'downloadXdp');
    const names=app.Maintain.profile(Workbench.state.output.flow,Workbench.state.model);
    const text=Workbench.state.output.flow.objects[0];Workbench.state.selectedKey=text.key;$('objectInspector').hidden=false;
    $('objectNameInput').value='txtIntro';$('detailsPanel').open=$('objectsPanel').open=true;$('applyObjectName').focus();
    await Workbench.renameObject();
    eq(Workbench.state.output.flow.objects[0].name,'txtIntro');eq(page.activeElement.id,'objectNameInput');
    await Workbench.loadFile(note);await Workbench.build();
    eq($('checksState').textContent,'Complete, layout differs');
    eq(Workbench.state.model.warnings.get('FLOW_RUN_SHADING').level,'layout');
    const asked=[],original=app.confirm;app.confirm=question=>{asked.push(question);return false;};
    try{await Workbench.importNames(new app.File([JSON.stringify(names)],'plain.names.json'));}finally{app.confirm=original;}
    eq([asked.length,asked[0].includes('plain.docx'),Workbench.state.nameProfile],[1,true,null]);
    // Every build starts from the document: stable data names, and no notes of other options.
    const wrapped=para(run('I, ')+sdt('Declarant','<w:text/>',run('Alex Smith'))+run(', declare that the information on this form is correct and complete, and that I will report every change without delay to the office named above.'));
    const model=await app.DocxModel.load(await make('twice',wrapped,settings(15))),codes=async inlineFields=>[...(await Converter.assemble(model,{inlineFields})).model.warnings.keys()].filter(c=>/FLOATING_FIELD|INLINE_CONTROL/.test(c));
    eq([await codes('floating'),await codes('fillable')],[['FLOW_FLOATING_FIELD'],['INLINE_CONTROL']]);
    const legacy='<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="StaffName"/><w:enabled/><w:textInput/></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'+run('Jo')+'<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    await Workbench.loadFile(await make('again',para(run('Name: ')+legacy)+wrapped,settings(15)));
    const build=async()=>{await Workbench.build();return [Workbench.state.output.flow.inputs.map(i=>i.binding),Workbench.state.model.warnings.has('FLOW_FLOATING_FIELD')];};
    eq(await build(),[['$record.StaffName','$record.Declarant'],true]);
    const option=$('inlineFields');option.focus();option.checked=false;option.dispatchEvent(new app.Event('change'));
    eq([Workbench.state.model.warnings.has('FLOW_FLOATING_FIELD'),page.activeElement.id],[false,'inlineFields']);
    eq(await build(),[['$record.StaffName','$record.Declarant'],false]);
    option.checked=true;option.dispatchEvent(new app.Event('change'));
    report('The page reports layout differences, keeps keyboard focus and asks before using names of another document');
  }
  {
    const tc=(merge,t,align='')=>`<w:tc><w:tcPr>${merge?`<w:vMerge w:val="${merge}"/>`:''}${align?`<w:vAlign w:val="${align}"/>`:''}</w:tcPr>${para(t?run(t):'')}</w:tc>`;
    const doc=parse(await Converter.convert(await make('span','<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid>'+
      ['restart','continue','continue'].map((m,i)=>'<w:tr>'+tc(m,i?'':'Contact','center')+tc('','Line '+(i+1))+'</w:tr>').join('')+'</w:tbl>',settings(15))));
    const contact=named(doc,'draw','cellContact');
    eq(child(contact,'para').getAttribute('vAlign'),'middle');
    eq(all(doc,'subform').filter(n=>n.getAttribute('layout')==='table').length,2);
    eq(all(all(doc,'subform').filter(n=>n.getAttribute('layout')==='table')[1],'text').map(n=>n.textContent),['Line 1','Line 2','Line 3']);
    report('A centred merged cell sits beside the rows it spans');
  }
  {
    let nested=para(run('Core'));
    for(let i=0;i<7;i++)nested='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>'+nested+para('')+'</w:tc></w:tr></w:tbl>';
    const started=performance.now(),deep=await Converter.convert(await make('deep',nested+para(run('End')),settings(15)));
    eq(deep.xml.includes('>Core<'),true);
    if(performance.now()-started>5000)throw Error('Nested tables take too long.');
    // A comment changes nothing on the page. A field that never ends hides text.
    await Converter.convert(await make('comment',para('<w:commentRangeStart w:id="1"/>'+run('Reviewed')+'<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>')));
    await blocked(await make('unclosed',para(run('Before'))+para('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r>'+run('Swallowed words'))),'SOURCE_TEXT_MISSING');
    report('Deep nesting converts quickly, comments are harmless and lost text blocks strict export');
  }
  {
    // The acceptance document: a five-page form that mixes the features above.
    const response=await fetch('fixtures/complex.docx');if(!response.ok)throw Error('Missing tests/fixtures/complex.docx');
    const file=new app.File([await response.arrayBuffer()],'complex.docx'),out=await Converter.convert(file),doc=parse(out);
    const drawn=all(doc,'draw').filter(n=>['text','exData'].includes(child(n,'value')?.firstElementChild?.localName)&&child(n,'value').textContent.trim());
    // No Word paragraph is spread over several text objects.
    const owners=new Map();for(const o of out.flow.objects)if(o.kind==='text')owners.set(o.paragraphId,(owners.get(o.paragraphId)||0)+1);
    eq([...owners.values()].every(count=>count===1),true);
    const source=await JSZip.loadAsync(new app.Uint8Array(await file.arrayBuffer()));
    const paragraphs=Array.from(XDP.xml(await source.file('word/document.xml').async('string'),'Source').getElementsByTagNameNS(w,'p')).filter(p=>p.textContent.trim()).length;
    if(drawn.length>paragraphs+12)throw Error(`${drawn.length} text objects for ${paragraphs} paragraphs`);
    const names=out.flow.treeNodes.map(n=>n.name),generic=names.filter(n=>/BodyBlock|Column\d|TextEntry|Illustration/.test(n));
    if(generic.length>names.length*0.02)throw Error('Too many generic names: '+generic.slice(0,8));
    for(const name of ['sfAboutYou','tblIncomeAndCosts','rowStateBenefits','fldHomeAddress','txtDeclarationStatement','imgServiceArea','rowAssessmentHeader'])eq(names.includes(name),true);
    eq(all(doc,'pageArea').length,4);
    eq(out.evidence.sourceInventory.missingWords,0);
    // Tracing data stays out of the template unless requested.
    eq(all(doc,'extras').length,1);
    eq(all(parse(await Converter.convert(file,{embedSourceInfo:true})),'extras').length>100,true);
    await capture(file,out.xml);
    report(`Five-page acceptance form: ${paragraphs} paragraphs, ${drawn.length} text objects, ${out.flow.inputs.length} fields`);
  }
}
