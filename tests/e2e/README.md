# End-to-end tests

These tests smoke-test the published artifact rather than individual modules:

- `smoke.spec.ts` imports the built entries under `lib/` and validates their default config.
- It then boots the real DSH launcher against a temporary `DSH_HOME` and a throwaway `headless` profile that links this checkout as an out-of-tree bundle, and asserts that `--dump-config` composes the plugin's rows. No model API call is made.

`lib/` must be built first (`pnpm run build`); CI builds before running `pnpm run test:e2e`.
