#!/usr/bin/env node
import fs from 'node:fs';
import {planCuratorRoster,planLegacyScores} from '../curation_import.mjs';
// Read-only snapshots in, private receipt out. This command has no network,
// credential, email, pipeline or write-to-database path.
const [kind,inputPath,outputPath,...extra]=process.argv.slice(2);
if(!['roster','scores'].includes(kind)||!inputPath||!outputPath||extra.length)throw Error('Usage: node scripts/curation-import-dry-run.mjs roster|scores INPUT.json PRIVATE_RECEIPT.json');
const input=JSON.parse(fs.readFileSync(inputPath,'utf8'));
if(!Array.isArray(input.sourceReceipts)||!input.sourceReceipts.length)throw Error('Source receipts with exact source IDs/date/hash are required');
for(const source of input.sourceReceipts)if(!source.id||!source.checkedAt||!/^[a-f0-9]{64}$/.test(source.sha256||''))throw Error('Incomplete source receipt');
const plan=kind==='roster'?planCuratorRoster(input):planLegacyScores(input);
const result={...plan,checkedAt:new Date().toISOString(),sourceReceipts:input.sourceReceipts};
fs.writeFileSync(outputPath,JSON.stringify(result,null,2),{mode:0o600});
console.log(JSON.stringify({dryRun:true,kind,counts:plan.counts,votes:plan.rows.length,held:plan.held.length,matchedVideos:plan.matchedVideos,passesScoreAndReviewerRule:plan.passesScoreAndReviewerRule,unchanged:plan.unchanged,protectedCurrent:plan.protectedCurrent,pipelineEnqueued:false}));
