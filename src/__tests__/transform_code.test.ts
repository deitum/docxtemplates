/**
 * `transformCode`, the hook that rewrites a command's JavaScript before it runs.
 *
 * What is pinned down here: which code it sees (every snippet, after the
 * aliases), that the rewrite reaches every sandbox, that it is not redone on
 * each iteration of a loop, and that errors still point at the template.
 */
import fs from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { createReport, listCommands } from '../index';
import { CommandExecutionError, NullishCommandResultError } from '../errors';
import { type SandBox } from '../types';
import { fixturePath, getError, makeDocx, reportText } from './helpers';

const render = async (
  body: string[],
  options: Record<string, unknown> = {}
): Promise<string> => {
  const template = await makeDocx({ body });
  return reportText(await createReport({ template, ...options }, 'JS'));
};

const unchanged = (code: string) => code;

for (const noSandbox of [false, true]) {
  describe(noSandbox ? 'noSandbox' : 'sandbox', () => {
    it('evaluates the code the transform returns', async () => {
      expect(
        await render(['+++greeting+++'], {
          noSandbox,
          data: { greeting: 'hello', farewell: 'goodbye' },
          transformCode: (code: string) => code.replace('greeting', 'farewell'),
        })
      ).toEqual('goodbye');
    });

    it('rewrites the code of every command that runs JavaScript', async () => {
      const transformCode = vi.fn(unchanged);
      await render(
        [
          '+++EXEC total = 0+++',
          '+++FOR item IN items+++',
          '+++IF $item > 1+++',
          '+++$item+++',
          '+++END-IF+++',
          '+++END-FOR item+++',
        ],
        { noSandbox, data: { items: [1, 2] }, transformCode }
      );
      expect(new Set(transformCode.mock.calls.map(([code]) => code))).toEqual(
        new Set(['total = 0', 'items', '$item > 1', '$item'])
      );
    });

    it('sees the code once operatorAliases have been applied', async () => {
      const transformCode = vi.fn(unchanged);
      expect(
        await render(['+++IF value больше 1+++big+++END-IF+++'], {
          noSandbox,
          data: { value: 2 },
          operatorAliases: { больше: '>' },
          transformCode,
        })
      ).toEqual('big');
      expect(transformCode).toHaveBeenCalledWith('value > 1');
    });

    it('rewrites a snippet once, however many times a loop runs it', async () => {
      const transformCode = vi.fn(unchanged);
      expect(
        await render(
          ['+++FOR item IN items+++', '+++$item+++', '+++END-FOR item+++'],
          { noSandbox, data: { items: [1, 2, 3] }, transformCode }
        )
      ).toEqual('1\n2\n3');
      expect(
        transformCode.mock.calls.filter(([code]) => code === '$item')
      ).toHaveLength(1);
    });

    it('lets the rewritten code call helpers from additionalJsContext', async () => {
      // The motivating case: comparing `dd.mm.yyyy` strings as dates.
      const toKey = (date: string) => date.split('.').reverse().join('');
      expect(
        await render(["+++start > end ? 'later' : 'earlier'+++"], {
          noSandbox,
          data: { start: '01.02.2024', end: '15.01.2024' },
          additionalJsContext: {
            isAfter: (a: string, b: string) => toKey(a) > toKey(b),
          },
          transformCode: (code: string) =>
            code.replace('start > end', 'isAfter(start, end)'),
        })
      ).toEqual('later');
    });

    it('quotes the code as the template has it when the snippet throws', async () => {
      const template = await makeDocx({ body: ['+++value+++'] });
      const err = await getError<CommandExecutionError>(() =>
        createReport({
          template,
          noSandbox,
          data: { value: 1 },
          transformCode: code => `missing.${code}`,
        })
      );
      expect(err).toBeInstanceOf(CommandExecutionError);
      expect(err.command).toEqual('value');
      expect(err.err.name).toEqual('ReferenceError');
    });

    it('hands errorHandler the code as the template has it', async () => {
      const errorHandler = vi.fn(() => 'fallback');
      expect(
        await render(['+++value+++'], {
          noSandbox,
          data: { value: 1 },
          transformCode: (code: string) => `missing.${code}`,
          errorHandler,
        })
      ).toEqual('fallback');
      // By name: the `vm` sandbox throws errors of its own realm.
      expect(errorHandler).toHaveBeenCalledWith(
        expect.objectContaining({ name: 'ReferenceError' }),
        'value'
      );
    });

    it('fails the command when the transform throws', async () => {
      const template = await makeDocx({ body: ['+++value+++'] });
      const err = await getError<CommandExecutionError>(() =>
        createReport({
          template,
          noSandbox,
          data: { value: 1 },
          transformCode: () => {
            throw new Error('cannot rewrite');
          },
        })
      );
      expect(err).toBeInstanceOf(CommandExecutionError);
      expect(err.command).toEqual('value');
      expect(err.err.message).toEqual('cannot rewrite');
    });

    it('fails the command when the transform does not return a string', async () => {
      const template = await makeDocx({ body: ['+++value+++'] });
      const err = await getError<CommandExecutionError>(() =>
        createReport({
          template,
          noSandbox,
          data: { value: 1 },
          transformCode: (() => undefined) as never,
        })
      );
      expect(err).toBeInstanceOf(CommandExecutionError);
      expect(err.err).toBeInstanceOf(TypeError);
      expect(err.err.message).toEqual(
        'transformCode must return a string, but returned undefined'
      );
    });
  });
}

describe('runJs', () => {
  it('receives the rewritten code', async () => {
    const runJs = ({ sandbox }: { sandbox: SandBox }) => ({
      modifiedSandbox: sandbox,
      result: sandbox.__code__,
    });
    expect(
      await render(['+++value+++'], {
        data: {},
        runJs,
        transformCode: (code: string) => `${code}!`,
      })
    ).toEqual('value!');
  });
});

// ==========================================
// The rest of the contract
// ==========================================

const PNG = fs.readFileSync(fixturePath('sample.png'));

for (const noSandbox of [false, true]) {
  describe(`${noSandbox ? 'noSandbox' : 'sandbox'}: where the rewrite applies`, () => {
    it('rewrites the expressions of ELSE-IF, IMAGE, LINK and HTML', async () => {
      const transformCode = vi.fn(unchanged);
      const template = await makeDocx({
        body: [
          '+++IF first+++a+++ELSE-IF second+++b+++END-IF+++',
          '+++IMAGE img()+++',
          "+++LINK ({ url: 'https://example.test/', label: 'L' })+++",
          "+++HTML '<p>hi</p>'+++",
        ],
      });
      await createReport({
        template,
        noSandbox,
        data: { first: false, second: true },
        additionalJsContext: {
          img: () => ({ width: 1, height: 1, data: PNG, extension: '.png' }),
        },
        transformCode,
      });
      const codes = new Set(transformCode.mock.calls.map(([code]) => code));
      for (const code of [
        'first',
        'second',
        'img()',
        "({ url: 'https://example.test/', label: 'L' })",
        "'<p>hi</p>'",
      ])
        expect(codes).toContain(code);
    });

    it('sees the code once fixSmartQuotes has been applied', async () => {
      const transformCode = vi.fn(unchanged);
      expect(
        await render(['+++IF value === ‘a’+++yes+++END-IF+++'], {
          noSandbox,
          data: { value: 'a' },
          fixSmartQuotes: true,
          transformCode,
        })
      ).toEqual('yes');
      expect(transformCode).toHaveBeenCalledWith("value === 'a'");
    });

    it('rewrites a snippet once per document part', async () => {
      const transformCode = vi.fn(unchanged);
      const template = await makeDocx({
        body: ['+++value+++', '+++value+++'],
        header: ['+++value+++'],
        footer: ['+++value+++'],
      });
      await createReport({
        template,
        noSandbox,
        data: { value: 1 },
        transformCode,
      });
      expect(
        transformCode.mock.calls.filter(([code]) => code === 'value')
      ).toHaveLength(3);
    });

    it('remembers a rewrite to the empty string too', async () => {
      const transformCode = vi.fn(() => '');
      expect(
        await render(
          ['+++FOR item IN items+++', '+++$item+++', '+++END-FOR item+++'],
          {
            noSandbox,
            data: { items: [1, 2, 3] },
            transformCode: (code: string) =>
              code === '$item' ? transformCode() : code,
          }
        )
      ).toEqual('');
      expect(transformCode).toHaveBeenCalledTimes(1);
    });

    it('does not rewrite the code of a command that does not run', async () => {
      const transformCode = vi.fn(unchanged);
      await render(['+++IF false+++', '+++skipped+++', '+++END-IF+++'], {
        noSandbox,
        data: {},
        transformCode,
      });
      expect(transformCode).not.toHaveBeenCalledWith('skipped');
    });

    it('hands errorHandler the error of a transform that throws', async () => {
      const errorHandler = vi.fn(() => 'fallback');
      expect(
        await render(['+++value+++'], {
          noSandbox,
          data: { value: 1 },
          transformCode: () => {
            throw new Error('cannot rewrite');
          },
          errorHandler,
        })
      ).toEqual('fallback');
      expect(errorHandler).toHaveBeenCalledWith(
        expect.objectContaining({ message: 'cannot rewrite' }),
        'value'
      );
    });

    it('quotes the code as the template has it when rejectNullish trips', async () => {
      const template = await makeDocx({ body: ['+++value+++'] });
      const err = await getError<NullishCommandResultError>(() =>
        createReport({
          template,
          noSandbox,
          data: { value: 1 },
          rejectNullish: true,
          transformCode: () => 'null',
        })
      );
      expect(err).toBeInstanceOf(NullishCommandResultError);
      expect(err.command).toEqual('value');
    });

    it('quotes the code as the template has it in every error of the report', async () => {
      const template = await makeDocx({ body: ['+++one+++', '+++two+++'] });
      const errors = await getError<CommandExecutionError[]>(() =>
        createReport({
          template,
          noSandbox,
          data: {},
          failFast: false,
          transformCode: code => `missing.${code}`,
        })
      );
      expect(errors.map(e => e.command)).toEqual(['one', 'two']);
    });
  });
}

describe('listCommands', () => {
  it('lists the code as the template has it, ignoring transformCode', async () => {
    const transformCode = vi.fn(() => 'rewritten');
    const template = await makeDocx({ body: ['+++value+++'] });
    const commands = await listCommands(template, undefined, {
      transformCode,
    } as never);
    expect(commands.map(c => c.code)).toEqual(['value']);
    expect(transformCode).not.toHaveBeenCalled();
  });
});
