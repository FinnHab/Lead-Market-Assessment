# Replication Package — The EU agri-food sector as a lead market for green hydrogen

Finn Haberkost, Sibusisiwe Khuzwayo, Adela Marian, Rainer Quitzow

Research Institute for Sustainability (RIFS) at GFZ, Potsdam, Germany.

Package version: 1.2 (2026-12-18, revision).

This package contains the scripts and result spreadsheets underlying the lead-market assessment along three dimensions (scale, affordability, domestic market autonomy) presented in the manuscript, together with the enterprise-structure data used for the implementation indicators. The scripts are the authoritative source of all numerical values; the spreadsheets in `outputs/` are snapshots produced by these scripts.

---

## Repository structure

```
Replication_Package/
├── README.md
├── Figures/                                (figures as used in the manuscript, see below)
├── inputs/                                 (12 files, see Inputs table below)
├── scripts/
│   ├── _styling.py                         shared visual styling module
│   ├── 01_scale_results.py
│   ├── 02_scale_index.py
│   ├── 03_affordability_results.py
│   ├── 04_affordability_index.py
│   ├── 05_price_transmission.py
│   ├── 06_ipr_export_intensity.py
│   ├── 07_dma_index.py
│   ├── 08_admin_feasibility_results.py
│   ├── 09_ext_fig1_gas_price_sensitivity.py
│   ├── 10_fig6_integrated_comparison.py
│   └── 11_scenario_sensitivity.py
└── outputs/
    ├── 01_scale_results.xlsx
    ├── 02_scale_index.xlsx
    ├── 03_affordability_results.xlsx
    ├── 04_affordability_index.xlsx
    ├── 05_price_transmission.xlsx
    ├── 06a_ipr_export_intensity_2023.xlsx  reference year used in manuscript
    ├── 06b_ipr_export_intensity_2024.xlsx  robustness, follow-up year
    ├── 07_dma_index.xlsx
    ├── 08_admin_feasibility_results.xlsx
    ├── ext_fig1_gas_price_sensitivity.pdf/.svg/.png
    ├── fig6_integrated_comparison.pdf/.svg/.png
    └── 11_scenario_sensitivity.xlsx
```

---

## File-to-figure mapping

| Script | Output | Manuscript reference |
|---|---|---|
| 01_scale_results.py | 01_scale_results.xlsx | Figure 1 (Sankey + regulatory reach); Methods, Scale |
| 02_scale_index.py | 02_scale_index.xlsx | Figure 5 (scale scores); Methods, Scale |
| 03_affordability_results.py | 03_affordability_results.xlsx | Figure 2 (green premium cascade); Methods, Affordability |
| 04_affordability_index.py | 04_affordability_index.xlsx | Figure 5 (affordability scores; linear min-max, log-transformed min-max for comparison); Methods, Affordability |
| 05_price_transmission.py | 05_price_transmission.xlsx | Figure 4 (price transmission); Methods, DMA |
| 06_ipr_export_intensity.py | 06a_ipr_export_intensity_2023.xlsx, 06b_ipr_export_intensity_2024.xlsx | Figure 3 (trade intensity bubble); Methods, DMA |
| 07_dma_index.py | 07_dma_index.xlsx | Figure 5 (DMA scores); Methods, DMA |
| 08_admin_feasibility_results.py | 08_admin_feasibility_results.xlsx | Enterprise structure (Eurostat SBS); implementation indicators, Figure S2; not part of the index |
| 09_ext_fig1_gas_price_sensitivity.py | ext_fig1_gas_price_sensitivity.pdf/.svg/.png | Figure S1 (gas price sensitivity of the N-fertiliser cost increase); Results, Affordability |
| 10_fig6_integrated_comparison.py | fig6_integrated_comparison.pdf/.svg/.png | Figure 5 (integrated comparison of scale, affordability and DMA scores) |
| 11_scenario_sensitivity.py | 11_scenario_sensitivity.xlsx | Table S2 (sensitivity of regulatory reach to changes in fertilizer use and production structures); Results, Scale; Methods, Scale |

---

## Figures folder

| File | Manuscript |
|---|---|
| Fig1a_Sankey.jpg, Fig1b_BubbleChart.jpg | Figure 1 |
| Fig2a_GreenPremium_PlantBased.jpg, Fig2b_GreenPremium_AnimalProducts.jpg | Figure 2 |
| Fig3_TradeExposure.jpg | Figure 3 |
| Fig4_PriceTransmission.jpg | Figure 4 |
| Fig5_IntegratedComparison.png | Figure 5 (output of script 10) |
| FigS1_GasPrice_Sensitivity.png | Figure S1 (output of script 09) |
| FigS2_EnterpriseStructure.jpg | Figure S2 (based on 08_admin_feasibility_results.xlsx) |

---

## Pipeline structure

The pipeline consists of three independent dimension stacks (Scale, Affordability, DMA) plus the enterprise-structure data (08) used for the implementation indicators. Within each stack the upstream "results" script reads raw inputs and produces a sector-level results workbook; the downstream "index" script consumes those results as a small set of hard-coded sector arrays and produces the normalised index.

```
Scale stack:        01_scale_results.py        ->  01_scale_results.xlsx
                                                       |
                                                       v
                    02_scale_index.py          ->  02_scale_index.xlsx

Affordability stack: 03_affordability_results.py  ->  03_affordability_results.xlsx
                                                       |
                                                       v
                    04_affordability_index.py  ->  04_affordability_index.xlsx

DMA stack:           05_price_transmission.py   ->  05_price_transmission.xlsx
                    06_ipr_export_intensity.py  ->  06a_/06b_*.xlsx
                                                       |
                                                       v
                    07_dma_index.py            ->  07_dma_index.xlsx

Enterprise data:     08_admin_feasibility_results.py  ->  08_admin_feasibility_results.xlsx

Figure S1:           09_ext_fig1_gas_price_sensitivity.py  (reads constants from 03)
                                                       ->  ext_fig1_gas_price_sensitivity.pdf/.svg/.png

Figure 5:            10_fig6_integrated_comparison.py  (imports 02, 04, 07)
                                                       ->  fig6_integrated_comparison.pdf/.svg/.png

Table S2:            11_scenario_sensitivity.py  (imports 01, recomputes the scale model under two scenarios)
                                                       ->  11_scenario_sensitivity.xlsx
```

**Downstream scripts.** Script 04 reads all green premiums and the central N-fertiliser premium from `outputs/03_affordability_results.xlsx` at run-time, so 03 must be run before 04; only the compound-feed recipe value used in the PRODCOM validation is rescaled linearly to the current central premium (see comment in the script). Scripts 02 and 07 are self-contained: they hold the per-sector inputs as hard-coded constants synchronised manually from the corresponding upstream results workbook and do not read the upstream `.xlsx` at run-time. If you change an upstream parameter and re-run 01/05/06/08, you must re-derive the constants in 02 and 07 by hand for the change to propagate to the index workbooks. Script 10 imports 02, 04 and 07 at run-time and plots their min-max scores, so Figure 5 always matches the index workbooks. Scripts 03 and 08 are similarly self-contained at the input level: their numerical inputs are hard-coded from external sources cited in the script header and in the `Sources & Methods` sheet of the corresponding output workbook where present.

---

## Inputs

All files in `inputs/` are redistributable under their respective open licences. Eurostat data are covered by the Commission Reuse Decision (2011/833/EU); the EU-27 nitrogen-application file is the Dryad-published dataset (CC-By); DG AGRI Crop Market Observatory data are public DG AGRI publications; FAOSTAT is CC-By; UN Comtrade is public.

| File | Used by | Type | Description | Primary source |
|---|---|---|---|---|
| eurostat_apro_crop_areas_2023.xlsx | 01 | raw | EU-27 crop areas, production and yields by crop, 2023 | Eurostat apro_cpsh1 |
| ifa_nitrogen_application_by_crop.xlsx | 01 | raw | Nitrogen application rates and planted area by country and crop | Dryad CC-By |
| dg_agri_crop_balance_sheets.xlsx | 01 | raw | DG AGRI commodity balance sheets, EU-27, 2023/24 | DG AGRI Crop Market Observatory |
| comext_imports_eu27_2023.xlsx | 01 | pre-aggregated | Extra-EU import volumes by product, sector-aggregated, 2023 | Eurostat COMEXT |
| faostat_exporter_yields.xlsx | 01 | pre-aggregated | Crop yields for major EU import-origin countries, 2021-2023 average | FAOSTAT QCL |
| price_transmission_panel.xlsx | 05 | pre-aggregated | Monthly EU vs world unit-value panel, Jan 2010 - Dec 2023 | UN Comtrade + Eurostat APRO/APRI |
| cn4_nace_template.xlsx | 06 | concordance | CN4 to NACE sector concordance with per-CN4 basis flags | Eurostat correspondence tables |
| PRODCOM_CN_correspondance_table_2024_EN.xlsx | manual verification | reference | Official PRODCOM to CN8 correspondence, 2024 | Eurostat RAMON |
| apri_eu_prices_components.csv | 06 | raw | Eurostat APRI producer-price index, EU-27 components | Eurostat apri_pi23_outm |
| estat_apro_cpsh1.tsv.gz | 06 | raw | Eurostat APRO crop production bulk, gzipped | Eurostat apro_cpsh1 bulk |
| prodcom_overlap_resolution_tables_2024.xlsx | 06 | concordance | PRODCOM overlap resolution for codes mapped to multiple CN4 | DG GROW PRODCOM |
| sbs_market_concentration_raw.xlsx | manual verification | reference | Eurostat SBS market-concentration raw extraction | Eurostat SBS |

`eurostat_apro_crop_areas_2023.xlsx` and `estat_apro_cpsh1.tsv.gz` are the same underlying dataset (Eurostat APRO) at two granularities: the xlsx is the pre-aggregated EU-27 summary used by 01, the gzipped TSV is the country-level bulk dump used by 06.

The hard-coded constants in 01_scale_results.py (Scale chain 1, animal-feed allocation) come from published sources cited in-script: FEFAC 2024 yearbook (compound feed volumes), IFA/IFDC Global Fertilizer Use by Crop 2017/18, FAO LEAP / GLEAM 2017 (on-farm vs ICF shares), and IEAGHG 2023 / EC DG ECFIN / CBAM Regulation 2023/956 (referenced from 03).

### External raw data not included in this package

Two raw Eurostat dumps are required to re-run script 06 end-to-end but are too large to bundle with the replication package. They are not redistributed here. Reviewers can download them directly from Eurostat at no cost; the dataset codes the script expects are listed below.

| File expected by script 06 | Dataset code | Eurostat download page |
|---|---|---|
| `full_2023*.dat` and `full_2024*.dat` (~4 GB per year, 12 monthly files each) | COMEXT extra-EU-27 monthly trade | https://ec.europa.eu/eurostat/databrowser/bulk?lang=en&selectedTab=fileComext&breadcrumbFilter=COMEXT_DATA%2FPRODUCTS&searchFilter=full_partxixu_v2_2023 |
| `estat_ds-059358.tsv` (~290 MB) | PRODCOM annual production statistics (`DS-059358`) | https://ec.europa.eu/eurostat/databrowser/bulk?lang=en&searchFilter=ds-059358 |

To re-run 06 end-to-end, download these two datasets from Eurostat, place the monthly COMEXT `full_<YYYYMM>.dat` files and the PRODCOM TSV directly under `inputs/`, then run 06 from the `scripts/` directory. Without these files, 06 will not run; the result workbooks `06a_ipr_export_intensity_2023.xlsx` and `06b_ipr_export_intensity_2024.xlsx` in `outputs/` still allow full inspection of the computed values.

---

## Contact

Finn Haberkost — finn.haberkost@rifs-potsdam.de

Research Institute for Sustainability (RIFS) at GFZ, Potsdam.
