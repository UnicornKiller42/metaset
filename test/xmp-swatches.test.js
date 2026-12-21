// Illustrator writes its swatches into XMP (xmpTPg:SwatchGroups, with xmpG:
// colour fields and stDim: page sizes). Their numbers, such as 255 or 100,
// are in every PDF's page operators and offsets, so the read-back check must
// not look for them, or it reports them as still there.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp } from '../src/pdf.js';
import { oldValuesToCheck } from '../src/ui-model.js';

const PACKET = `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmpTPg="http://ns.adobe.com/xap/1.0/t/pg/" xmlns:stDim="http://ns.adobe.com/xap/1.0/sType/Dimensions#" xmlns:xmpG="http://ns.adobe.com/xap/1.0/g/">
<dc:creator><rdf:Seq><rdf:li>Swatch Person</rdf:li></rdf:Seq></dc:creator>
<xmpTPg:MaxPageSize rdf:parseType="Resource"><stDim:w>595.275591</stDim:w><stDim:h>841.889764</stDim:h><stDim:unit>Points</stDim:unit></xmpTPg:MaxPageSize>
<xmpTPg:SwatchGroups><rdf:Seq><rdf:li rdf:parseType="Resource"><xmpG:groupName>Default Swatch Group</xmpG:groupName><xmpG:groupType>0</xmpG:groupType><xmpG:Colorants><rdf:Seq>
<rdf:li xmpG:swatchName="R=255 G=100 B=0" xmpG:mode="RGB" xmpG:type="PROCESS" xmpG:red="255" xmpG:green="100" xmpG:blue="0"/>
<rdf:li xmpG:swatchName="C=0 M=0 Y=0 K=100" xmpG:mode="CMYK" xmpG:type="PROCESS" xmpG:cyan="0.000000" xmpG:magenta="0.000000" xmpG:yellow="0.000000" xmpG:black="100.000000"/>
</rdf:Seq></xmpG:Colorants></rdf:li></rdf:Seq></xmpTPg:SwatchGroups>
</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

test('Illustrator swatch and page-size fields are named by prefix', () => {
  const f = parseXmp(PACKET);
  assert.ok('xmpTPg:SwatchGroups' in f);
  assert.ok('xmpTPg:MaxPageSize' in f);
  assert.ok(!Object.keys(f).some((k) => k.startsWith('http://ns.adobe.com/xap/1.0/')));
});

test('swatch colour numbers are not searched as old values', () => {
  const extra = Object.entries(parseXmp(PACKET));
  const items = oldValuesToCheck({}, {}, {}, extra);
  const terms = items.flatMap((i) => i.terms);
  for (const n of ['255', '100', '100.000000', '595.275591']) assert.ok(!terms.includes(n), `${n} is searched`);
  assert.ok(!items.some((i) => /xmpTPg|xmpG|stDim|ns\.adobe\.com\/xap\/1\.0\/(t|g)\//.test(i.label)));
  assert.ok(terms.includes('Swatch Person'));
});
