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
}
