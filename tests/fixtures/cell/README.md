# HanCell fixtures

These project-authored fixtures come from [Untack v0.1.8](https://github.com/LimePencil/untack/tree/v0.1.8/fixtures) under its [MIT license](../../../THIRD_PARTY/untack/LICENSE).
`ledger-native.cell` exercises saved values, hidden data, a merge, a comment, and a hyperlink.
`drawings-native.cell` contains text in saved drawing objects.
`protected-native.cell` is password-protected.
`partial-native.cell` is the compact synthetic `legacy/cell8.cell` fixture and has partial extraction status without a warning diagnostic.

`chart-native.cell` wraps the authored `chart_payload` from
[Untack's Cell8 chart tests](https://github.com/LimePencil/untack/blob/v0.1.8/crates/untack-core/src/legacy/chart_content.rs)
in a one-sheet Cell8 workbook. Its saved chart has three categories, with
values `4.5` and `8.5` on the outer categories and no value for the middle one.
