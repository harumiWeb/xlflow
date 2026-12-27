# Registered owned-query fixture

`owned-query-p01` is a repository-authored synthetic form pair for the developer-only positive catalog query path. It is not an extracted Office project and is not evidence of real-project accuracy or VBE behavior.

The code and designer files are literal expansions of the existing `ownedQueryFixture` in `scripts/dev/catalogmetrics/owned_form_query_test.go` at source revision `c22c4d2f8fac924e74739fbc7e99b57471e92cee`. The selected expression is the existing P01 `Me.txtName.Text` case; no additional binding facts are asserted.

The files are distributed under the repository MIT license in `LICENSE`. The registered fixture is disabled in ordinary corpus evaluation and is selected only through the exact `--fixture-project owned-query-p01` developer opt-in.
