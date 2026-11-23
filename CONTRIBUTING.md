# Contributing to formulon-homepage

Corrections are welcome, including a single fixed typo. A maintainer reviews every pull request, finishes what is missing, and merges it, so you do not need to get everything in this document right, or even read all of it.

## What a pull request needs

- A description of what the change does and why. If the intent is clear, the maintainer can check the rest.
- If you can, a local run of `yarn lint` and `yarn test`.

That is all. Typo and correction pull requests need nothing but the change. A red check or a missing Japanese page is fine. Target `main`.

English under `src/` is the source of truth. The Japanese mirror lives under `src/ja/`; if you only change the English page, the maintainer adds the Japanese one. A page that states something wrong about how a product behaves can also be reported as an issue with the page URL, with no fix needed.

## What you are contributing to

The documentation site for three products, each with its own repository and issue tracker:

- [formulon](https://github.com/libraz/formulon), the calculation engine ([issues](https://github.com/libraz/formulon/issues))
- [formulon-cell](https://github.com/libraz/formulon-cell), the browser spreadsheet component ([issues](https://github.com/libraz/formulon-cell/issues))
- [formulon-mcp](https://github.com/libraz/formulon-mcp), the MCP server ([issues](https://github.com/libraz/formulon-mcp/issues))

A bug in a product goes to that product's tracker. This repository holds only the site: pages under `src/`, the theme under `.vitepress/`, and the scripts under `scripts/`. The API reference, cell options and limits pages are generated from the products' published packages; change them with `yarn gen:api`, `yarn gen:cell-options` and `yarn gen:limits` rather than by hand.

## Development setup

Node and Yarn are pinned in `mise.toml` and `package.json`. Use Yarn.

```sh
yarn install
yarn dev            # local preview
yarn lint           # Biome; yarn lint:fix applies fixes
yarn test           # vitest
yarn check:docs     # page mirror, descriptions, links (needs a built site)
```

The site consumes the engine and the UI packages from npm, so a normal install needs no sibling repositories. Previewing unreleased product source is described in the [README](README.md).

## Deployment

The site is deployed to Cloudflare Pages on every push to `main`. This repository has no GitHub Actions workflows, so nothing runs on a pull request; the maintainer runs the checks before merging.

## Checklist

What a merged change looks like. The maintainer fills in whatever is missing.

- Keep each page in both `src/` and `src/ja/`; a missing file is a 404, not a fallback.
- Give every page a `description` that says what the page answers in its first 110 characters.
- Write the documented Formulon version as `{{ DOCS_VERSION }}`, not a literal number.
- Check a claim about product behaviour against the product's source, not against the previous wording.

## Licence

By contributing, you agree that your contributions are licensed under the Apache License 2.0.
