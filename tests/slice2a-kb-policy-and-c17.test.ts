import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { randomUUID } from 'node:crypto';
import sharp from 'sharp';
import { matchesVerbatimTemplateUnit } from '../src/core/docx/compare.js';
import { finalizeDocument } from '../src/core/docx/finalize-document.js';
import { validatePackageStructure } from '../src/core/docx/package-structure.js';
import { sealCopyRanges } from '../src/core/docx/seal-ranges.js';
import { sha256Hex, writeZip } from '../src/core/docx/zip.js';
import {
  entryPolicy,
  kbEntryContentDigest,
  KnowledgeBase,
} from '../src/core/kb/index.js';
import {
  confirmOutline,
  excludeMandatoryKbEntry,
  restoreMandatoryKbEntry,
  type OutlineDocument,
} from '../src/core/bid/outline.js';
import { sealLedger } from '../src/core/bid/ledger-integrity.js';
import { NodeHostPort } from '../src/shells/node-host.js';
import { runKnowledgeBase } from '../src/shells/cli/kb.js';
import { readProjectSnapshot, runProject } from '../src/shells/cli/project-v2.js';
import { knowledgeBasesRoot } from '../src/shells/knowledge-base-service.js';

const encode = (value: string) => new TextEncoder().encode(value);

async function buildDocxWithStyles(bodyXml: string): Promise<Uint8Array> {
  return writeZip(new Map([
    [
      '[Content_Types].xml',
      encode(
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
        '</Types>',
      ),
    ],
    [
      '_rels/.rels',
      encode(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
        '</Relationships>',
      ),
    ],
    [
      'word/_rels/document.xml.rels',
      encode(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '</Relationships>',
      ),
    ],
    [
      'word/styles.xml',
      encode(
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>' +
        '</w:styles>',
      ),
    ],
    [
      'word/document.xml',
      encode(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`),
    ],
  ]));
}

async function setupSandbox(t: test.TestContext, prefix: string) {
  const home = path.resolve('.tmp', `${prefix}-${randomUUID()}`);
  await fs.mkdir(home, { recursive: true });
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });
  return { home, host: new NodeHostPort() };
}

test('slice2a unit: matchesVerbatimTemplateUnit fills blanks/brackets strictly while blocking static prose rewrites', () => {
  assert.equal(
    matchesVerbatimTemplateUnit(
      '公司名称：【公司名称】，联系人：____，日期：    年  月  日，同意：□',
      '公司名称：示例科技，联系人：张三，日期：2026年12月02日，同意：☑',
    ),
    true,
  );
  assert.equal(
    matchesVerbatimTemplateUnit(
      '生效日期：2024年  月  日',
      '生效日期：2024年05月01日',
    ),
    true,
  );
  assert.equal(
    matchesVerbatimTemplateUnit(
      '生效日期：2024年  月  日',
      '生效日期：2025年05月01日',
    ),
    false,
  );
  // Complete historical date digits are fixed literals
  assert.equal(
    matchesVerbatimTemplateUnit('签约日：2023年01月15日', '签约日：2024年01月15日'),
    false,
  );
  // Single space in English prose is NOT an expandable blank
  assert.equal(
    matchesVerbatimTemplateUnit('Comply with ISO 9001 standard.', 'Comply with ISO 27001 standard.'),
    false,
  );
  // Rewriting static clause alongside blank fill is rejected
  assert.equal(
    matchesVerbatimTemplateUnit(
      '甲方保证设备____年内免费上门维修。',
      '甲方保证设备3年内按成本收取维修费。',
    ),
    false,
  );
});

test('slice2a kb: setPolicy preserves verified HMAC, blocks agent tampering, filters search, and flags invalid policies', async t => {
  const { host } = await setupSandbox(t, 'slice2a-kb-policy');
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: 'policy-vault', name: '策略测试库' });
  await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'subject',
    fields: { legalName: '示例工程有限公司' },
  }, 'human');

  const pngBytes = new Uint8Array(
    await sharp({ create: { width: 320, height: 200, channels: 3, background: '#1f6feb' } }).png().toBuffer(),
  );

  const rec = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: {
      type: '资质证书',
      title: '特种设备许可证',
      holder: '示例工程有限公司',
      number: 'TS-001',
      validUntil: '2029-12-31',
    },
    body: '许可正文。',
  });
  const verifiedBefore = await kb.verify(vault.vaultId, 'record', rec.id);
  assert.equal(verifiedBefore.verified, true);

  // Human toggles policy -> MUST NOT invalidate record verified HMAC!
  const withPolicy = await kb.setPolicy(vault.vaultId, 'record', rec.id, {
    inclusion: 'always',
    reuseMode: 'verbatim',
    applyWhen: '涉及特种设备供货时必须附带',
  });
  assert.equal(withPolicy.verified, true);
  assert.deepEqual(withPolicy.issues, []);
  assert.deepEqual(entryPolicy(withPolicy.fields), {
    inclusion: 'always',
    reuseMode: 'verbatim',
    applyWhen: '涉及特种设备供货时必须附带',
  });

  const healthAfterToggle = await kb.health(vault.vaultId, '2027-01-01', { checkImages: 'none' });
  assert.equal(healthAfterToggle.issues.filter(i => i.id === rec.id).length, 0);

  // Create a normal material, then mark verbatim
  const mat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '技术偏离承诺模板', tags: ['技术'] },
    body: '本设备严格响应【型号】技术规格，质保____年。',
  });
  await kb.setPolicy(vault.vaultId, 'material', mat.id, {
    inclusion: 'always',
    reuseMode: 'verbatim',
  });

  // Agent cannot change policy on existing entries or subject
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'update',
      kind: 'subject',
      fields: { legalName: '非法', inclusion: 'always' },
    }),
    /主体档案不支持知识库策略字段/,
  );
  await assert.rejects(
    runKnowledgeBase(host, [
      'save',
      '--vault', vault.vaultId,
      '--data', JSON.stringify({
        action: 'update',
        kind: 'material',
        id: mat.id,
        fields: { reuseMode: 'adapt' },
      }),
    ]),
    /策略字段|原文照搬/,
  );

  // Agent cannot update, attach_file, or delete verbatim/always entries
  await assert.rejects(
    kb.save(vault.vaultId, { action: 'update', kind: 'material', id: mat.id, body: '被篡改的正文' }),
    /原文照搬/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'attach_file',
      kind: 'material',
      id: mat.id,
      file: { fileName: 'extra.png', bytes: pngBytes },
    }),
    /原文照搬/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, { action: 'delete', kind: 'material', id: mat.id }),
    /必须放入|原文照搬/,
  );
  await assert.rejects(
    kb.deleteEntry(vault.vaultId, 'record', rec.id, 'agent'),
    /必须放入|原文照搬/,
  );

  // Human save/update & adapt toggle work
  await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'material',
    id: mat.id,
    body: '本设备严格响应【型号】技术规格，质保____年。',
  }, 'human');
  await kb.setPolicy(vault.vaultId, 'material', mat.id, { inclusion: 'always', reuseMode: 'adapt' });
  await assert.rejects(kb.deleteEntry(vault.vaultId, 'material', mat.id, 'agent'), /必须放入/);

  // Search filters via service and CLI
  const alwaysHits = await runKnowledgeBase(host, [
    'search',
    '--vault', vault.vaultId,
    '--inclusion', 'always',
  ]) as Array<{ id: string; policy: { inclusion: string; reuseMode: string } }>;
  assert.deepEqual(alwaysHits.map(item => item.id).sort(), [mat.id, rec.id].sort());
  const verbatimHits = await kb.search(vault.vaultId, { reuseMode: 'verbatim' });
  assert.deepEqual(verbatimHits.map(item => item.id), [rec.id]);
  const onDemandHits = await kb.search(vault.vaultId, { inclusion: 'on_demand' });
  assert.equal(onDemandHits.length, 0);

  // Malformed frontmatter policy value surfaces policy_invalid in health
  const corruptMatPath = path.join(kb.vaultRoot(vault.vaultId), 'materials', `${mat.id}.md`);
  const rawMd = await fs.readFile(corruptMatPath, 'utf8');
  await fs.writeFile(corruptMatPath, rawMd.replace('inclusion: "always"', 'inclusion: "invalid_mode"'));
  const badHealth = await kb.health(vault.vaultId, '2027-01-01', { checkImages: 'none' });
  assert.ok(badHealth.issues.some(issue => issue.code === 'policy_invalid' && issue.id === mat.id));

  // Human can delete protected entries
  await kb.deleteEntry(vault.vaultId, 'material', mat.id, 'human');
});

test('slice2a kb: agent can set initial policy on create (normalized, tamper-proof on update)', async t => {
  const { host } = await setupSandbox(t, 'slice2a-ai-create-policy');
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: 'ai-policy-vault', name: 'AI初始策略库' });

  const aiMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: 'AI识别模板',
      inclusion: 'always',
      reuseMode: 'verbatim',
      applyWhen: '防爆供货必放',
    },
    body: '原样内容',
  });
  assert.deepEqual(entryPolicy(aiMat.fields), {
    inclusion: 'always',
    reuseMode: 'verbatim',
    applyWhen: '防爆供货必放',
  });
  assert.equal(aiMat.verified, false);

  const aiRec = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: { title: 'AI识别必放证书', type: '资质证书', inclusion: 'always', applyWhen: '每次投标必附' },
    body: '',
  });
  assert.deepEqual(entryPolicy(aiRec.fields), {
    inclusion: 'always',
    reuseMode: 'adapt',
    applyWhen: '每次投标必附',
  });
  assert.equal(aiRec.verified, false);

  const aiNormalized = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '默认归一化', inclusion: 'on_demand', reuseMode: 'adapt', applyWhen: '  ' },
    body: '普通按需',
  });
  assert.equal(aiNormalized.fields.inclusion, undefined);
  assert.equal(aiNormalized.fields.reuseMode, undefined);
  assert.equal(aiNormalized.fields.applyWhen, undefined);

  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'create',
      kind: 'record',
      fields: { title: '非法证照照搬', reuseMode: 'verbatim' },
      body: '',
    }),
    /证据记录不支持/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'create',
      kind: 'material',
      fields: { title: '非法值', inclusion: 'bad_value' as any },
      body: 'text',
    }),
    /inclusion 必须为 always 或 on_demand/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'create',
      kind: 'material',
      fields: { title: '超长条件', applyWhen: '超'.repeat(201) },
      body: 'text',
    }),
    /applyWhen 长度不能超过 200 字/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'update',
      kind: 'record',
      id: aiRec.id,
      fields: { inclusion: 'on_demand' },
    }),
    /策略字段/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'update',
      kind: 'material',
      id: aiMat.id,
      fields: { reuseMode: 'adapt' },
    }),
    /策略字段|原文照搬/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'delete',
      kind: 'record',
      id: aiRec.id,
    }),
    /必须放入/,
  );
});

test('slice2a C17: enforces always entries across outline_first and direct mode, supports signed kb_exclude, and validates copy_from_kb verbatim rules', async t => {
  const { home, host } = await setupSandbox(t, 'slice2a-c17-e2e');
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: 'bid-policy-vault', name: '投标策略库' });
  await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'subject',
    fields: { legalName: '宏远制造股份有限公司' },
  }, 'human');

  const pngBytes = new Uint8Array(
    await sharp({ create: { width: 400, height: 240, channels: 3, background: '#0969da' } }).png().toBuffer(),
  );

  // 1) Mandatory record with image
  const cert = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: {
      type: '营业执照',
      title: '企业营业执照',
      holder: '宏远制造股份有限公司',
      number: 'REG-9988',
      validUntil: '2030-01-01',
    },
    body: '',
  }, 'human');
  await kb.save(vault.vaultId, {
    action: 'attach_file',
    kind: 'record',
    id: cert.id,
    file: { fileName: 'license.png', bytes: pngBytes },
  }, 'human');
  await kb.verify(vault.vaultId, 'record', cert.id);
  const alwaysCert = await kb.setPolicy(vault.vaultId, 'record', cert.id, {
    inclusion: 'always',
    reuseMode: 'adapt',
  });

  // 2) Mandatory verbatim material containing <br> table, placeholders, and vault image
  const matImg = new Uint8Array(
    await sharp({ create: { width: 420, height: 260, channels: 3, background: '#2da44e' } }).png().toBuffer(),
  );
  const specMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '产品核心响应母本',
      tags: ['技术母本'],
    },
    body: [
      '设备完全遵守 ISO 9001 standard，交付主体为【交付主体】，联系人：____。',
      '',
      '| 项目 | 标准配置 |',
      '| --- | --- |',
      '| 质保条款 | 免费维保【年限】年<br>7x24小时响应 |',
      '',
      `![系统示意图](files/__PLACEHOLDER__/diagram.png)`,
    ].join('\n'),
  }, 'human');
  await kb.save(vault.vaultId, {
    action: 'attach_file',
    kind: 'material',
    id: specMat.id,
    file: { fileName: 'diagram.png', bytes: matImg },
  }, 'human');
  await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'material',
    id: specMat.id,
    body: [
      '设备完全遵守 ISO 9001 standard，交付主体为【交付主体】，联系人：____。',
      '',
      '| 项目 | 标准配置 |',
      '| --- | --- |',
      '| 质保条款 | 免费维保【年限】年<br>7x24小时响应 |',
      '',
      `![系统示意图](../../files/${specMat.id}/diagram.png)`,
    ].join('\n'),
  }, 'human');
  await kb.setPolicy(vault.vaultId, 'material', specMat.id, {
    inclusion: 'always',
    reuseMode: 'verbatim',
    applyWhen: '所有技术投标必须原样附带',
  });

  // 3) Mandatory adapt prose-only material
  const adaptProseMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '质量保障说明' },
    body: '我方建立完善的三级质量检验体系，确保出厂产品一次交验合格。',
  }, 'human');
  await kb.setPolicy(vault.vaultId, 'material', adaptProseMat.id, {
    inclusion: 'always',
    reuseMode: 'adapt',
  });

  // Build tender docx
  const tenderDoc = await buildDocxWithStyles(
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>一、资格证明文件</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>二、技术响应文件</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>（一）空子节</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>三、质量保障方案</w:t></w:r></w:p>',
  );
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, tenderDoc);

  const projectRoot = path.join(home, 'project-outline');
  await runProject(host, [
    'init',
    '--root', projectRoot,
    '--name', '必放策略项目',
    '--deadline', '2027-08-01',
    '--vault', vault.vaultId,
    '--workflow-mode', 'outline_first',
    '--tender', tenderPath,
  ]);

  // Save outline initially missing all 3 mandatory KB entries (put cert only on excluded node to test included:false leak guard!)
  const partialOutline: OutlineDocument = {
    format: 'seal-outline-1',
    volumes: [{ name: 'main', tender: 'tender/1.docx', ranges: [{ from: 'p:0', to: 'p:3' }] }],
    nodes: [
      { id: 'n-qual', volume: 'main', parentId: null, level: 1, title: '一、资格证明文件', kind: 'attachment', included: false, evidence: [{ source: 'kb', ref: cert.id }] },
      { id: 'n-tech', volume: 'main', parentId: null, level: 1, title: '二、技术响应文件', kind: 'authored', included: true },
      { id: 'n-sub', volume: 'main', parentId: 'n-tech', level: 2, title: '（一）空子节', kind: 'authored', included: true },
      { id: 'n-qa', volume: 'main', parentId: null, level: 1, title: '三、质量保障方案', kind: 'authored', included: true },
    ],
  };
  await runProject(host, [
    'outline',
    '--project', projectRoot,
    '--action', 'save',
    '--volumes', JSON.stringify(partialOutline.volumes),
    '--nodes', JSON.stringify(partialOutline.nodes),
  ]);

  const outlineGetMissing = await runProject(host, ['outline', '--project', projectRoot, '--action', 'get']) as {
    mandatoryKb: Array<{ id: string; bound: boolean; excluded: boolean; eligible: boolean }>;
  };
  assert.equal(outlineGetMissing.mandatoryKb.length, 3);
  assert.ok(outlineGetMissing.mandatoryKb.every(item => item.bound === false && item.excluded === false && item.eligible === true));

  const missingCheck = await runProject(host, ['check', '--project', projectRoot]) as {
    outline?: Array<{ kind: string; ref?: string }>;
    projectCounts: Record<string, number>;
  };
  const missingRefs = (missingCheck.outline ?? []).filter(i => i.kind === 'missing_mandatory_kb').map(i => i.ref).sort();
  assert.deepEqual(missingRefs, [adaptProseMat.id, specMat.id, cert.id].sort());

  // Bind all 3 mandatory entries onto enabled nodes & confirm outline cleanly
  const fullOutline: OutlineDocument = {
    format: 'seal-outline-1',
    volumes: [{ name: 'main', tender: 'tender/1.docx', ranges: [{ from: 'p:0', to: 'p:3' }] }],
    nodes: [
      { id: 'n-qual', volume: 'main', parentId: null, level: 1, title: '一、资格证明文件', kind: 'attachment', included: true, evidence: [{ source: 'kb', ref: cert.id }] },
      { id: 'n-tech', volume: 'main', parentId: null, level: 1, title: '二、技术响应文件', kind: 'authored', included: true, evidence: [{ source: 'kb', ref: specMat.id }] },
      { id: 'n-sub', volume: 'main', parentId: 'n-tech', level: 2, title: '（一）空子节', kind: 'authored', included: true },
      { id: 'n-qa', volume: 'main', parentId: null, level: 1, title: '三、质量保障方案', kind: 'authored', included: true, evidence: [{ source: 'kb', ref: adaptProseMat.id }] },
    ],
  };
  await runProject(host, [
    'outline',
    '--project', projectRoot,
    '--action', 'save',
    '--volumes', JSON.stringify(fullOutline.volumes),
    '--nodes', JSON.stringify(fullOutline.nodes),
  ]);

  // Confirm outline via core + ledger seal + anchor
  let snap = await readProjectSnapshot(host, projectRoot);
  const confirmKey = await host.authorizationKey!(true);
  const ledgerToConfirm = structuredClone(snap.ledger);
  await confirmOutline(
    ledgerToConfirm,
    fullOutline,
    {
      root: projectRoot,
      vaultId: snap.project.vaultId,
      deadline: snap.project.deadline,
      mandatoryKbDigest: snap.mandatoryKbDigest,
    },
    confirmKey!,
    new Date().toISOString(),
  );
  await sealLedger(ledgerToConfirm, projectRoot, confirmKey!);
  await fs.writeFile(path.join(projectRoot, 'ledger.json'), JSON.stringify(ledgerToConfirm, null, 2));
  await fs.writeFile(snap.anchor.path, JSON.stringify(ledgerToConfirm.integrity));

  snap = await readProjectSnapshot(host, projectRoot);
  assert.equal(snap.outlineConfirmation.status, 'confirmed');

  // Toggle policy on another material -> confirmation MUST become stale!
  const tempMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '临时条目' },
    body: '临时正文',
  }, 'human');
  await kb.setPolicy(vault.vaultId, 'material', tempMat.id, { inclusion: 'always' });
  const staleSnap = await readProjectSnapshot(host, projectRoot);
  assert.equal(staleSnap.outlineConfirmation.status, 'stale');
  // Revert tempMat back -> confirmation returns to confirmed cleanly!
  await kb.deleteEntry(vault.vaultId, 'material', tempMat.id, 'human');
  const restoredConfirmSnap = await readProjectSnapshot(host, projectRoot);
  assert.equal(restoredConfirmSnap.outlineConfirmation.status, 'confirmed');

  // Extract draft
  await runProject(host, [
    'extract',
    '--project', projectRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:3' }]),
  ]);

  // Initially: cert missing media, specMat verbatim_mismatch (not copied), adaptProseMat missing_evidence (empty body!)
  const beforeFillCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  const beforeC17 = beforeFillCheck.volumes[0].results.C17;
  assert.ok(beforeC17.some(i => i.kind === 'missing_evidence' && i.ref === cert.id));
  assert.ok(beforeC17.some(i => i.kind === 'verbatim_mismatch' && i.ref === specMat.id));
  assert.ok(beforeC17.some(i => i.kind === 'missing_evidence' && i.ref === adaptProseMat.id));

  // Negative copy_from_kb guards: record id, thirdPartyHolder
  await assert.rejects(
    runProject(host, [
      'edit',
      '--project', projectRoot,
      '--draft', 'main',
      '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:1', position: 'after', kbId: cert.id }]),
    ]),
    /证据记录（record）/,
  );
  await assert.rejects(
    runProject(host, [
      'edit',
      '--project', projectRoot,
      '--draft', 'main',
      '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:1', position: 'after', kbId: specMat.id, thirdPartyHolder: '第三方' }]),
    ]),
    /thirdPartyHolder/,
  );

  // Positive edit: mount cert image, copy_from_kb specMat (with <br> table + image), and insert adaptProseMat prose
  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'insert_image', at: 'p:0', image: `kb:${cert.id}/files/${cert.id}/license.png` },
      { op: 'copy_from_kb', at: 'p:1', position: 'after', kbId: specMat.id },
      { op: 'insert', at: 'p:3', position: 'after', markdown: '我方建立完善的三级质量检验体系，并在本项目配备专职质量工程师全程跟进。' },
    ]),
  ]);

  // Verify C17 passes right after copy_from_kb (before filling blanks)
  const midCheck = await runProject(host, ['check', '--project', projectRoot]) as { projectCounts: Record<string, number> };
  assert.equal(midCheck.projectCounts.C17, 0, `Expected C17=0 after copy_from_kb, got: ${JSON.stringify(midCheck)}`);
  assert.equal(midCheck.projectCounts.C01, 0);
  assert.equal(midCheck.projectCounts.C05, 0);
  assert.equal(midCheck.projectCounts.C16, 0);

  // Fill blanks & bracket slot and mark sensitive years pending yellow on copied paragraphs/cells!
  // Let's inspect blocks first by finding addresses via read
  const readAfterCopy = await runProject(host, [
    'read',
    '--project', projectRoot,
    '--file', 'main',
    '--mode', 'blocks',
  ]) as { items: Array<{ address: string | null; text: string }> };
  const bodyPara = readAfterCopy.items.find(b => b.address && b.text.includes('【交付主体】'));
  assert.ok(bodyPara?.address, 'Copied verbatim body paragraph should exist in draft');
  const copiedCellPara = readAfterCopy.items.find(b => b.address?.startsWith('t:') && b.text.includes('【年限】'));
  assert.ok(copiedCellPara?.address, 'Copied verbatim table cell should exist in draft');

  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'replace', at: bodyPara.address, find: '【交付主体】', value: '宏远制造股份有限公司' },
      { op: 'replace', at: bodyPara.address, find: '____', value: '李经理' },
      {
        op: 'replace',
        at: copiedCellPara.address,
        find: '【年限】',
        value: '3',
        pending: { category: '质保', note: '需确认最终免费质保年限' },
      },
    ]),
  ]);

  const filledCheck = await runProject(host, ['check', '--project', projectRoot]) as { projectCounts: Record<string, number> };
  assert.equal(filledCheck.projectCounts.C17, 0, 'Filling blanks/brackets and pending highlights must STILL pass verbatim C17');

  // Rewriting static English/Chinese clause inside copied verbatim block MUST trigger verbatim_mismatch!
  const saveOkDraft = await fs.readFile(path.join(projectRoot, 'draft', 'main.docx'));
  const saveOkLedger = await fs.readFile(path.join(projectRoot, 'ledger.json'), 'utf8');
  const saveOkAnchor = await fs.readFile(snap.anchor.path, 'utf8');

  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'replace', at: bodyPara.address, find: 'ISO 9001 standard', value: 'ISO 27001 standard' },
    ]),
  ]);
  const rewrittenCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    rewrittenCheck.volumes[0].results.C17.some(i => i.kind === 'verbatim_mismatch' && i.ref === specMat.id),
    `Rewriting static prose must fail C17 with verbatim_mismatch: ${JSON.stringify(rewrittenCheck)}`,
  );

  // Deleting a copied paragraph inside copied verbatim block MUST trigger verbatim_mismatch!
  await fs.writeFile(path.join(projectRoot, 'draft', 'main.docx'), saveOkDraft);
  await fs.writeFile(path.join(projectRoot, 'ledger.json'), saveOkLedger);
  await fs.writeFile(snap.anchor.path, saveOkAnchor);
  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'delete', at: bodyPara.address }]),
  ]);
  const deletedParaCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    deletedParaCheck.volumes[0].results.C17.some(i => i.kind === 'verbatim_mismatch' && i.ref === specMat.id),
    `Deleting copied verbatim paragraph must fail C17 with verbatim_mismatch: ${JSON.stringify(deletedParaCheck)}`,
  );

  // Restore clean draft+ledger state before testing exclusion & staleness
  await fs.writeFile(path.join(projectRoot, 'draft', 'main.docx'), saveOkDraft);
  await fs.writeFile(path.join(projectRoot, 'ledger.json'), saveOkLedger);
  await fs.writeFile(snap.anchor.path, saveOkAnchor);

  // If KB verbatim material is edited after copy, stale receipt fails C17
  await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'material',
    id: specMat.id,
    body: '新版强制条款【交付主体】，联系人：____。',
  }, 'human');
  const kbChangedCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(kbChangedCheck.volumes[0].results.C17.some(i => i.kind === 'outline_unconfirmed'));
  assert.ok(kbChangedCheck.volumes[0].results.C17.some(i => i.kind === 'verbatim_mismatch' && i.ref === specMat.id));

  // Signed per-project exclusion for an expired always record & forgery C15 test
  const expiredRec = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: {
      type: '资质证书',
      title: '专项老旧资质',
      holder: '宏远制造股份有限公司',
      number: 'OLD-1',
      validUntil: '2025-01-01',
    },
    body: '',
  }, 'human');
  await kb.verify(vault.vaultId, 'record', expiredRec.id);
  const expiredMandatory = await kb.setPolicy(vault.vaultId, 'record', expiredRec.id, { inclusion: 'always' });

  const withExpiredCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string; reason: string }> } }>;
  };
  assert.ok(
    withExpiredCheck.volumes[0].results.C17.some(
      i => i.kind === 'missing_mandatory_kb' && i.ref === expiredRec.id && i.reason.includes('已过期'),
    ),
  );

  // Human excludes expiredRec for this project -> missing_mandatory_kb for expiredRec disappears
  let curSnap = await readProjectSnapshot(host, projectRoot);
  const exLedger = structuredClone(curSnap.ledger);
  await excludeMandatoryKbEntry(
    exLedger,
    {
      kbId: expiredRec.id,
      kind: 'record',
      reason: '本项目无需该历史资质',
      entryDigest: kbEntryContentDigest(expiredMandatory),
    },
    { root: projectRoot, vaultId: curSnap.project.vaultId, deadline: curSnap.project.deadline },
    confirmKey!,
    new Date().toISOString(),
  );
  await sealLedger(exLedger, projectRoot, confirmKey!);
  await fs.writeFile(path.join(projectRoot, 'ledger.json'), JSON.stringify(exLedger, null, 2));
  await fs.writeFile(curSnap.anchor.path, JSON.stringify(exLedger.integrity));

  const afterExcludeCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.equal(
    afterExcludeCheck.volumes[0].results.C17.some(i => i.ref === expiredRec.id),
    false,
    'Excluded expired mandatory entry must clear C17',
  );

  // Mutating excluded KB entry invalidates exclusion (stale), restoring C17 obligation!
  await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'record',
    id: expiredRec.id,
    fields: { number: 'OLD-2' },
  }, 'human');
  const staleExSnap = await readProjectSnapshot(host, projectRoot);
  assert.ok(staleExSnap.kbExclusions.staleIds.has(expiredRec.id));
  assert.ok(staleExSnap.outlineResults.some(i => i.kind === 'missing_mandatory_kb' && i.ref === expiredRec.id));

  // Changing project deadline ALSO makes valid exclusion stale!
  const prevMetaRaw = await fs.readFile(path.join(projectRoot, 'seal-project.json'), 'utf8');
  const freshMeta = JSON.parse(prevMetaRaw) as Record<string, unknown>;
  await fs.writeFile(path.join(projectRoot, 'seal-project.json'), JSON.stringify({ ...freshMeta, deadline: '2027-09-01' }, null, 2));
  await fs.writeFile(path.join(projectRoot, 'ledger.json'), JSON.stringify(exLedger, null, 2));
  await fs.writeFile(curSnap.anchor.path, JSON.stringify(exLedger.integrity));
  const deadlineStaleSnap = await readProjectSnapshot(host, projectRoot);
  assert.ok(deadlineStaleSnap.kbExclusions.staleIds.has(expiredRec.id));
  await fs.writeFile(path.join(projectRoot, 'seal-project.json'), prevMetaRaw);

  // Forged kbExclusion signature sealed into anchor must report C15 and NOT excuse C17
  const forgedLedger = structuredClone(exLedger);
  forgedLedger.kbExclusions![0].authorization.signature = '0'.repeat(64);
  await sealLedger(forgedLedger, projectRoot, confirmKey!);
  await fs.writeFile(path.join(projectRoot, 'ledger.json'), JSON.stringify(forgedLedger, null, 2));
  await fs.writeFile(curSnap.anchor.path, JSON.stringify(forgedLedger.integrity));
  const forgedCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C15']) as {
    volumes: Array<{ results: { C15: Array<{ item?: string; reason: string }> } }>;
  };
  assert.ok(
    forgedCheck.volumes[0].results.C15.some(i => i.item === expiredRec.id && i.reason.includes('签名无效')),
    `Forged kb exclusion must report C15: ${JSON.stringify(forgedCheck)}`,
  );

  // Restore helper clears exclusion cleanly
  assert.equal(restoreMandatoryKbEntry(forgedLedger, expiredRec.id), true);
  assert.equal(restoreMandatoryKbEntry(forgedLedger, expiredRec.id), false);

  // Test direct mode (no outline.json!) independently enforces always records & verbatim materials
  const directVault = await kb.createVault({ vaultId: 'direct-policy-vault', name: '直接模式库' });
  await kb.save(directVault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '直编企业' } }, 'human');
  const dMat = await kb.save(directVault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '直编必放模板' },
    body: '直编核心响应声明，授权代表：____。',
  }, 'human');
  await kb.setPolicy(directVault.vaultId, 'material', dMat.id, { inclusion: 'always', reuseMode: 'verbatim' });

  const directRoot = path.join(home, 'project-direct');
  await runProject(host, [
    'init',
    '--root', directRoot,
    '--name', '直编必放测试',
    '--deadline', '2027-08-01',
    '--vault', directVault.vaultId,
    '--workflow-mode', 'direct',
    '--tender', tenderPath,
  ]);
  await runProject(host, [
    'extract',
    '--project', directRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:1' }]),
  ]);

  const directBefore = await runProject(host, ['check', '--project', directRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
    projectCounts: Record<string, number>;
  };
  assert.ok(
    directBefore.volumes[0].results.C17.some(i => i.kind === 'missing_mandatory_kb' && i.ref === dMat.id),
    'Direct mode without outline.json must still enforce always KB entries in C17',
  );

  // Skipping copy_from_kb (using regular insert with identical text) MUST NOT pass verbatim check!
  const directSavedDraft = await fs.readFile(path.join(directRoot, 'draft', 'main.docx'));
  const directSavedLedger = await fs.readFile(path.join(directRoot, 'ledger.json'), 'utf8');
  const directSnapBefore = await readProjectSnapshot(host, directRoot);
  const directSavedAnchor = await fs.readFile(directSnapBefore.anchor.path, 'utf8');
  await runProject(host, [
    'edit',
    '--project', directRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'insert', at: 'p:0', position: 'after', markdown: '直编核心响应声明，授权代表：____。' }]),
  ]);
  const directFakeInsertCheck = await runProject(host, ['check', '--project', directRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    directFakeInsertCheck.volumes[0].results.C17.some(i => i.kind === 'missing_mandatory_kb' && i.ref === dMat.id),
    'Using insert instead of copy_from_kb must NOT satisfy direct-mode verbatim material',
  );
  await fs.writeFile(path.join(directRoot, 'draft', 'main.docx'), directSavedDraft);
  await fs.writeFile(path.join(directRoot, 'ledger.json'), directSavedLedger);
  await fs.writeFile(directSnapBefore.anchor.path, directSavedAnchor);

  await runProject(host, [
    'edit',
    '--project', directRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: dMat.id }]),
  ]);
  const directAfter = await runProject(host, ['check', '--project', directRoot]) as { projectCounts: Record<string, number> };
  assert.equal(directAfter.projectCounts.C17, 0);

  // Sanity verify alwaysCert variable used
  assert.equal(alwaysCert.id, cert.id);
});

test('slice2a copy_from_kb fails closed on unregistered external image links', async t => {
  const { home, host } = await setupSandbox(t, 'slice2a-copy-guard');
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: 'guard-vault', name: '安全测试库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '安全企业' } }, 'human');
  const badMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '含外链图片素材' },
    body: '![外链](https://example.com/a.png)',
  }, 'human');
  const tenderDoc = await buildDocxWithStyles('<w:p><w:r><w:t>一、章节</w:t></w:r></w:p>');
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, tenderDoc);
  const projectRoot = path.join(home, 'project');
  await runProject(host, [
    'init',
    '--root', projectRoot,
    '--name', '外链阻断',
    '--deadline', '2027-08-01',
    '--vault', vault.vaultId,
    '--tender', tenderPath,
  ]);
  await runProject(host, [
    'extract',
    '--project', projectRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);
  await assert.rejects(
    runProject(host, [
      'edit',
      '--project', projectRoot,
      '--draft', 'main',
      '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: badMat.id }]),
    ]),
    /外部|绝对路径/,
  );
});

test('slice2a P1-1: policy_invalid frontmatter and deleted linked vault fail closed in C17', async t => {
  const { home, host } = await setupSandbox(t, 'slice2a-p1-1');
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: 'p1-vault', name: '策略防呆库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '测试企业' } }, 'human');
  const mat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '普通素材' },
    body: '普通素材文本。',
  }, 'human');

  const tenderDoc = await buildDocxWithStyles('<w:p><w:r><w:t>一、声明</w:t></w:r></w:p>');
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, tenderDoc);
  const projectRoot = path.join(home, 'project-p1-1');
  await runProject(host, [
    'init',
    '--root', projectRoot,
    '--name', '策略坏文件测试',
    '--deadline', '2027-08-01',
    '--vault', vault.vaultId,
    '--workflow-mode', 'direct',
    '--tender', tenderPath,
  ]);
  await runProject(host, [
    'extract',
    '--project', projectRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);

  // Initially passes C17
  const cleanCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    projectCounts: Record<string, number>;
  };
  assert.equal(cleanCheck.projectCounts.C17, 0);

  // Corrupt material frontmatter policy -> MUST fail closed in C17
  const matPath = path.join(kb.vaultRoot(vault.vaultId), 'materials', `${mat.id}.md`);
  const origMd = await fs.readFile(matPath, 'utf8');
  await fs.writeFile(matPath, origMd.replace('---', '---\ninclusion: "broken_policy"').replace(/\r?\n---\r?\n/, '\n---\n'));
  const badPolicyCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string; reason: string }> } }>;
  };
  assert.ok(
    badPolicyCheck.volumes[0].results.C17.some(i => i.kind === 'missing_mandatory_kb' && i.ref === mat.id),
    `policy_invalid must block C17: ${JSON.stringify(badPolicyCheck)}`,
  );

  // Delete entire linked vault -> MUST also fail closed in C17
  await fs.rm(kb.vaultRoot(vault.vaultId), { recursive: true, force: true });
  const missingVaultCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; reason: string }> } }>;
  };
  assert.ok(
    missingVaultCheck.volumes[0].results.C17.some(i => i.kind === 'missing_mandatory_kb' && i.reason.includes('无法读取')),
    `Missing linked vault must block C17: ${JSON.stringify(missingVaultCheck)}`,
  );
});

test('slice2a P1-2: verifies on_demand + verbatim copy receipts in direct and outline_first modes, and clears on removal', async t => {
  const { home, host } = await setupSandbox(t, 'slice2a-p1-2');
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: 'ondemand-verbatim-vault', name: '按需原文库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '按需企业' } }, 'human');
  const odMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '按需原文条款' },
    body: '本条款在按需选用时必须原样保留 ISO 14001 标准，授权代表：____。',
  }, 'human');
  await kb.setPolicy(vault.vaultId, 'material', odMat.id, { inclusion: 'on_demand', reuseMode: 'verbatim' });

  const tenderDoc = await buildDocxWithStyles(
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>一、服务说明</w:t></w:r></w:p>',
  );
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, tenderDoc);

  // Case A: direct mode
  const directRoot = path.join(home, 'direct-proj');
  await runProject(host, [
    'init',
    '--root', directRoot,
    '--name', '直编按需原文测试',
    '--deadline', '2027-08-01',
    '--vault', vault.vaultId,
    '--workflow-mode', 'direct',
    '--tender', tenderPath,
  ]);
  await runProject(host, [
    'extract',
    '--project', directRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);

  // Initially unused -> on_demand passes
  let directCheck = await runProject(host, ['check', '--project', directRoot, '--group', 'C17']) as {
    projectCounts: Record<string, number>;
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.equal(directCheck.projectCounts.C17, 0);

  // Copy via copy_from_kb -> fill blank -> passes
  await runProject(host, [
    'edit',
    '--project', directRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: odMat.id }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', directRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'replace', at: 'p:1', find: '____', value: '王经理' }]),
  ]);
  directCheck = await runProject(host, ['check', '--project', directRoot, '--group', 'C17']) as typeof directCheck;
  assert.equal(directCheck.projectCounts.C17, 0);

  // Rewrite static prose on copied on_demand + verbatim -> MUST fail C17 with verbatim_mismatch!
  const cleanDraft = await fs.readFile(path.join(directRoot, 'draft', 'main.docx'));
  const cleanLedger = await fs.readFile(path.join(directRoot, 'ledger.json'), 'utf8');
  const cleanAnchorPath = (await readProjectSnapshot(host, directRoot)).anchor.path;
  const cleanAnchor = await fs.readFile(cleanAnchorPath, 'utf8');

  await runProject(host, [
    'edit',
    '--project', directRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'replace', at: 'p:1', find: 'ISO 14001', value: 'ISO 45001' }]),
  ]);
  directCheck = await runProject(host, ['check', '--project', directRoot, '--group', 'C17']) as typeof directCheck;
  assert.ok(
    directCheck.volumes[0].results.C17.some(i => i.kind === 'verbatim_mismatch' && i.ref === odMat.id),
    `Tampered on_demand + verbatim in direct mode must fail C17: ${JSON.stringify(directCheck)}`,
  );

  // Restore clean copy then delete copied block completely -> receipt marked removed -> C17=0 again
  await fs.writeFile(path.join(directRoot, 'draft', 'main.docx'), cleanDraft);
  await fs.writeFile(path.join(directRoot, 'ledger.json'), cleanLedger);
  await fs.writeFile(cleanAnchorPath, cleanAnchor);
  await runProject(host, [
    'edit',
    '--project', directRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'delete', at: 'p:1' }]),
  ]);
  const snapAfterDel = await readProjectSnapshot(host, directRoot);
  assert.equal(snapAfterDel.ledger.kbCopies?.every(r => r.status === 'removed'), true);
  assert.equal(snapAfterDel.outlineResults.filter(i => i.kind === 'verbatim_mismatch').length, 0);

  // Case B: outline_first mode where on_demand + verbatim is NOT bound in outline.json
  const outlineRoot = path.join(home, 'outline-proj');
  await runProject(host, [
    'init',
    '--root', outlineRoot,
    '--name', '大纲未绑定按需原文测试',
    '--deadline', '2027-08-01',
    '--vault', vault.vaultId,
    '--workflow-mode', 'outline_first',
    '--tender', tenderPath,
  ]);
  const olDoc: OutlineDocument = {
    format: 'seal-outline-1',
    volumes: [{ name: 'main', tender: 'tender/1.docx', ranges: [{ from: 'p:0', to: 'p:0' }] }],
    nodes: [{ id: 'n-1', volume: 'main', parentId: null, level: 1, title: '一、服务说明', kind: 'authored', included: true }],
  };
  await runProject(host, [
    'outline',
    '--project', outlineRoot,
    '--action', 'save',
    '--volumes', JSON.stringify(olDoc.volumes),
    '--nodes', JSON.stringify(olDoc.nodes),
  ]);
  const olSnap = await readProjectSnapshot(host, outlineRoot);
  const olLedger = structuredClone(olSnap.ledger);
  await confirmOutline(olLedger, olDoc, {
    root: outlineRoot,
    vaultId: olSnap.project.vaultId,
    deadline: olSnap.project.deadline,
    mandatoryKbDigest: olSnap.mandatoryKbDigest,
  }, olSnap.secret!, new Date().toISOString());
  await sealLedger(olLedger, outlineRoot, olSnap.secret!);
  await fs.writeFile(path.join(outlineRoot, 'ledger.json'), JSON.stringify(olLedger, null, 2));
  await fs.writeFile(olSnap.anchor.path, JSON.stringify(olLedger.integrity));
  await runProject(host, [
    'extract',
    '--project', outlineRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', outlineRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: odMat.id }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', outlineRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'replace', at: 'p:1', find: 'ISO 14001', value: 'ISO 9001' }]),
  ]);
  const outlineCheck = await runProject(host, ['check', '--project', outlineRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    outlineCheck.volumes[0].results.C17.some(i => i.kind === 'verbatim_mismatch' && i.ref === odMat.id),
    `Unbound on_demand + verbatim rewrite in outline_first must fail C17: ${JSON.stringify(outlineCheck)}`,
  );
});

test('slice2a P1-3: _Seal_C_ copy bookmarks prevent decoy bypass for verbatim & adapt, block nesting, and strip on finalize', async t => {
  const { home, host } = await setupSandbox(t, 'slice2a-p1-3');
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: 'copy-range-vault', name: '复制范围锁库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '范围锁企业' } }, 'human');

  const vMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '多段原文' },
    body: '第一条核心条款：不得转包。\n\n第二条核心条款：质保____年。',
  }, 'human');
  await kb.setPolicy(vault.vaultId, 'material', vMat.id, { inclusion: 'always', reuseMode: 'verbatim' });

  const aMat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '必放适应性说明' },
    body: '适应性承诺正文段落。',
  }, 'human');
  await kb.setPolicy(vault.vaultId, 'material', aMat.id, { inclusion: 'always', reuseMode: 'adapt' });

  const tenderDoc = await buildDocxWithStyles('<w:p><w:r><w:t>一、响应正文</w:t></w:r></w:p>');
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, tenderDoc);

  const projectRoot = path.join(home, 'proj-range');
  await runProject(host, [
    'init',
    '--root', projectRoot,
    '--name', '复制范围校验',
    '--deadline', '2027-08-01',
    '--vault', vault.vaultId,
    '--workflow-mode', 'direct',
    '--tender', tenderPath,
  ]);
  await runProject(host, [
    'extract',
    '--project', projectRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);

  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: vMat.id },
    ]),
  ]);
  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'copy_from_kb', at: 'p:0', position: 'before', kbId: aMat.id },
    ]),
  ]);

  // Verify both _Seal_C_ bookmarks exist and C17 passes right now (p:0=aMat, p:1=一、响应正文, p:2=vMat1, p:3=vMat2)
  const midSnap = await readProjectSnapshot(host, projectRoot);
  assert.equal(midSnap.outlineResults.length, 0);
  const midDocXml = new TextDecoder('utf-8', { fatal: true }).decode(
    (await validatePackageStructure(midSnap.volumes[0].draft)).get('word/document.xml')!,
  );
  assert.equal(sealCopyRanges(midDocXml).length, 2);

  // Nested copy_from_kb inside existing copy range is blocked
  await assert.rejects(
    runProject(host, [
      'edit',
      '--project', projectRoot,
      '--draft', 'main',
      '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:2', position: 'after', kbId: aMat.id }]),
    ]),
    /复制范围/,
  );

  // Finalize strips all _Seal_C_* bookmarks cleanly
  const finalized = await finalizeDocument(
    midSnap.volumes[0].draft,
    midSnap.volumes[0].base,
    {
      draftSha256: sha256Hex(midSnap.volumes[0].draft),
      baseSha256: sha256Hex(midSnap.volumes[0].base),
      marks: [],
    },
    host,
  );
  const finalXml = new TextDecoder('utf-8', { fatal: true }).decode(
    (await validatePackageStructure(finalized)).get('word/document.xml')!,
  );
  assert.equal(sealCopyRanges(finalXml).length, 0, 'finalizeDocument must remove all _Seal_C_ bookmarks');

  // 1) Decoy bypass test for verbatim: delete p:2 (vMat para 1) AND paste identical decoy text at p:1 (outside _Seal_C_!) -> MUST fail C17 verbatim_mismatch!
  const blocksBefore = await runProject(host, ['read', '--project', projectRoot, '--file', 'main', '--mode', 'blocks']) as {
    items: Array<{ address: string | null; text: string }>;
  };
  const vPara1 = blocksBefore.items.find(b => b.text.includes('第一条核心条款'))!;
  const headerPara = blocksBefore.items.find(b => b.text.includes('一、响应正文'))!;
  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'insert', at: headerPara.address, position: 'after', markdown: '第一条核心条款：不得转包。' },
      { op: 'delete', at: vPara1.address },
    ]),
  ]);
  const decoyCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    decoyCheck.volumes[0].results.C17.some(i => i.kind === 'verbatim_mismatch' && i.ref === vMat.id),
    `Decoy prose outside _Seal_C_ must NOT satisfy deleted verbatim paragraph: ${JSON.stringify(decoyCheck)}`,
  );

  // 2) Direct-mode always+adapt delete test: delete copied aMat block while other prose remains -> receipt removed -> missing_mandatory_kb!
  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'delete', at: 'p:0' }]),
  ]);
  const delAdaptCheck = await runProject(host, ['check', '--project', projectRoot, '--group', 'C17']) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    delAdaptCheck.volumes[0].results.C17.some(i => i.kind === 'missing_mandatory_kb' && i.ref === aMat.id),
    `Deleting direct-mode always+adapt copy block must fail C17 missing_mandatory_kb: ${JSON.stringify(delAdaptCheck)}`,
  );
});
