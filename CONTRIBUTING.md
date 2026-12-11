# Contributing to SheetMerge

Thanks for helping. Bug reports, test workbooks that merge badly, and pull
requests are all welcome.

## Before you start

- Look through the [open issues](https://github.com/Junaid-Kn/SheetMerge/issues).
  Comment on one before starting big work, so effort isn't duplicated.
- Read the design rules in the [README](README.md#design-rules). Changes that
  break them (for example, rebuilding a workbook instead of editing it) won't be merged.

## Making a change

1. Use Node.js 22.12 or newer, plus Python with `openpyxl` for the tests.
2. `npm install`, then `npm test`. All tests must pass.
3. Add a test that fails without your change. For merge bugs, a small workbook
   built in the test (see `test/cells.test.js`) is best.
4. For anything that touches how files are written, open the merged result in
   Microsoft Excel and check that it opens without a repair message.
5. For engine changes, run the benchmark before and after
   (`python bench/make_big.py <dir> 20000 && node bench/run.js <dir>`) and put
   both timings in the pull request.

## Licensing of contributions

SheetMerge is free for individuals and small businesses, and sold under a
commercial license to larger companies (see [LICENSE.md](LICENSE.md)). For that
to keep working, the maintainer must be able to license your contribution on
the same terms.

By submitting a contribution, you agree that:

- you wrote it, or otherwise have the right to submit it, and
- you grant Junaid-Kn (the licensor) a perpetual, worldwide, non-exclusive,
  royalty-free, irrevocable license to use, copy, change, distribute and
  sublicense your contribution, including under commercial licenses, and
- your contribution is also available to everyone else under the licenses in
  [LICENSE.md](LICENSE.md).

You keep the copyright in your contribution.
