# LTIA ICT Dashboard with Analytics

## Files
- `index.html`: Existing document dashboard with an Analysis navigation button. The existing table, filters, row numbering, and two-column freeze behavior are preserved.
- `analysis.html`: New responsive analytics page.
- `excel-data-loader.js`: Existing Excel loader with `package` and `package_holder` added to each parsed record.
- `dashboard-config.js`: Existing GitHub data-source configuration.

## Deploy
Place all four files in the same GitHub Pages directory as the existing workbook data setup. Keep the existing Excel file on the configured `dashboard-data` branch. Open `index.html`, then use the `Analysis` button.

## Holder interpretation
- Package `5.10` -> `Vietur`
- Package `5.11` -> `ETC`
- `Resubmission` is a separate queue/overlay and can overlap either package.
- Workflow stage (`JCJV`, `Employer`, `Closed`, `Withdrawn / Changed`) is shown separately so package ownership is not confused with the current review stage.

The analytics page reads the same published Excel source as the main dashboard. It does not use a paid API or a separate data store.
