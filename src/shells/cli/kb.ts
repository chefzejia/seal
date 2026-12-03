import type { HostPort } from '../../core/host.js';
import type { SaveInput } from '../../core/kb/index.js';
import { executeKbCommand, type KbCommand } from '../kb-command-service.js';

function option(args: string[], name: string): string | undefined {
  const at = args.indexOf(`--${name}`);
  return at < 0 ? undefined : args[at + 1];
}

function required(args: string[], name: string): string {
  const value = option(args, name);
  if (value === undefined || value.startsWith('--')) throw new Error(`缺少 --${name}`);
  return value;
}

const KB_HELP_FLAGS = new Set(['--help', '-h', 'help']);
const KB_COMMANDS = new Set(['init', 'search', 'get', 'save', 'ingest', 'health']);

export function kbHelpText(): string {
  return [
    'Seal 知识库命令行用法:',
    '  seal kb init --name <名称> [--vault <知识库ID>]',
    '  seal kb search (--vault <ID> | --project <目录>) [--query <关键词>] [--type <类型>] [--tags <JSON数组>] [--validity <状态>] [--inclusion <always|on_demand>] [--reuse-mode <verbatim|adapt>] [--reference-date <YYYY-MM-DD>] [--limit <N>] [--batch <批次ID> --after <游标>]',
    '  seal kb get (--vault <ID> | --project <目录>) (--subject | --id <ID> [--kind <subject|record|material>]) [--offset <N>] [--reference-date <YYYY-MM-DD>]',
    '  seal kb save (--vault <ID> | --project <目录>) --data <JSON>',
    '  seal kb ingest (--vault <ID> | --project <目录>) --files <JSON文件或目录路径数组> [--limit <1..100>]',
    '  seal kb health (--vault <ID> | --project <目录>) [--reference-date <YYYY-MM-DD>]',
    '  seal kb --help | -h | help',
  ].join('\n');
}

export async function runKnowledgeBase(host: HostPort, args: string[]): Promise<unknown> {
  const [command, ...rest] = args;
  if (command && (KB_HELP_FLAGS.has(command) || (KB_COMMANDS.has(command) && (rest.includes('--help') || rest.includes('-h'))))) {
    return { help: kbHelpText() };
  }
  const common = {
    ...(option(rest, 'project') === undefined ? {} : { project: option(rest, 'project') }),
    ...(option(rest, 'vault') === undefined ? {} : { vaultId: option(rest, 'vault') }),
    ...(option(rest, 'reference-date') === undefined ? {} : { referenceDate: option(rest, 'reference-date') }),
  };
  let parsed: KbCommand;
  if (command === 'init') {
    parsed = {
      command: 'init',
      name: required(rest, 'name'),
      ...(option(rest, 'vault') ? { vaultId: option(rest, 'vault') } : {}),
    };
  } else if (command === 'search') {
    const tagsValue = option(rest, 'tags');
    const limitValue = option(rest, 'limit');
    parsed = {
      command: 'search',
      ...common,
      ...(option(rest, 'batch') === undefined ? {} : { batch: option(rest, 'batch') }),
      ...(option(rest, 'after') === undefined ? {} : { after: option(rest, 'after') }),
      ...(option(rest, 'query') === undefined ? {} : { query: option(rest, 'query') }),
      ...(option(rest, 'type') === undefined ? {} : { type: option(rest, 'type') }),
      ...(tagsValue === undefined ? {} : { tags: JSON.parse(tagsValue) as string[] }),
      ...(option(rest, 'validity') === undefined ? {} : { validity: option(rest, 'validity') }),
      ...(option(rest, 'inclusion') === undefined ? {} : { inclusion: option(rest, 'inclusion') }),
      ...(option(rest, 'reuse-mode') === undefined ? {} : { reuseMode: option(rest, 'reuse-mode') }),
      ...(limitValue === undefined ? {} : { limit: Number(limitValue) }),
    };
  } else if (command === 'get') {
    const offsetValue = option(rest, 'offset');
    const subject = rest.includes('--subject');
    parsed = {
      command: 'get',
      ...common,
      ...(subject ? { subject: true } : { id: required(rest, 'id') }),
      ...(option(rest, 'kind') === undefined ? {} : { kind: option(rest, 'kind') }),
      ...(offsetValue === undefined ? {} : { offset: Number(offsetValue) }),
    };
  } else if (command === 'save') {
    parsed = {
      command: 'save',
      ...common,
      data: JSON.parse(required(rest, 'data')) as SaveInput & { filePath?: string },
    };
  } else if (command === 'ingest') {
    const limitValue = option(rest, 'limit');
    parsed = {
      command: 'ingest',
      ...common,
      files: JSON.parse(required(rest, 'files')) as unknown,
      ...(limitValue === undefined ? {} : { limit: Number(limitValue) }),
    };
  } else if (command === 'health') {
    parsed = {
      command: 'health',
      ...common,
    };
  } else {
    throw new Error('支持的知识库命令：kb init、search、get、save、ingest');
  }
  return executeKbCommand(host, parsed);
}
