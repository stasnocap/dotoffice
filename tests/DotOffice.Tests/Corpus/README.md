# Corpus

Real-world documents used by `CorpusSnapshotTests`. Each file keeps the licence of the project it was taken from:

| Prefix | Project | Licence |
|---|---|---|
| `lo_` | LibreOffice core (https://git.libreoffice.org/core), test documents | MPL-2.0 |
| `poi_` | Apache POI (https://github.com/apache/poi), test-data | Apache-2.0 |
| `python-pptx_` | python-pptx (https://github.com/scanny/python-pptx), test files | MIT |

The files are unmodified. MPL-2.0 files stay under the MPL-2.0 (https://mozilla.org/MPL/2.0/); the Apache License 2.0 is at https://www.apache.org/licenses/LICENSE-2.0; the python-pptx MIT licence is in its repository.

`Snapshots/<file>.txt` holds the expected layout of each file. After an intended layout change, run the tests with `DOTOFFICE_UPDATE_SNAPSHOTS=1` and review the snapshot diff before committing it.

| File | Source | Original path |
|---|---|---|
| `lo_sw_qa_extras_ooxmlexport_data_fdo106029.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_fdo106029.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_tdf66401.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_tdf66401.docx` |
| `poi_test-data_document_bookmarks.docx` | poi | `docx/poi/test-data_document_bookmarks.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_tdf112103_tablebgnofill.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_tdf112103_tablebgnofill.docx` |
| `lo_sw_qa_extras_ooxmlimport_data_n779627.docx` | lo | `docx/lo/sw_qa_extras_ooxmlimport_data_n779627.docx` |
| `lo_sw_qa_extras_ooxmlimport_data_tdf121804.docx` | lo | `docx/lo/sw_qa_extras_ooxmlimport_data_tdf121804.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_floating-tables-anchor.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_floating-tables-anchor.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_tdf164500_framePrBeforeTable.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_tdf164500_framePrBeforeTable.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_EquationAsScientificNumbering.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_EquationAsScientificNumbering.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_tdf170119_bottomSpacing.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_tdf170119_bottomSpacing.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_cjklist30.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_cjklist30.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_tblr-height.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_tblr-height.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_tdf95033.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_tdf95033.docx` |
| `lo_sw_qa_extras_ooxmlexport_data_tdf142693_hugePaperSize.docx` | lo | `docx/lo/sw_qa_extras_ooxmlexport_data_tdf142693_hugePaperSize.docx` |
| `lo_sc_qa_unit_data_xlsx_tdf139934.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_tdf139934.xlsx` |
| `lo_sc_qa_unit_data_xlsx_tdf138601.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_tdf138601.xlsx` |
| `poi_test-data_spreadsheet_60512.xlsm` | poi | `xlsx/poi/test-data_spreadsheet_60512.xlsm` |
| `poi_test-data_spreadsheet_61605.xlsx` | poi | `xlsx/poi/test-data_spreadsheet_61605.xlsx` |
| `poi_test-data_spreadsheet_0-www-crossref-org.lib.rivier.edu_education-files_suffix-generator.xlsm` | poi | `xlsx/poi/test-data_spreadsheet_0-www-crossref-org.lib.rivier.edu_education-files_suffix-generator.xlsm` |
| `lo_sc_qa_unit_data_xlsx_tdf113013.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_tdf113013.xlsx` |
| `poi_test-data_spreadsheet_53282b.xlsx` | poi | `xlsx/poi/test-data_spreadsheet_53282b.xlsx` |
| `poi_test-data_spreadsheet_WithDrawing.xlsx` | poi | `xlsx/poi/test-data_spreadsheet_WithDrawing.xlsx` |
| `lo_sc_qa_unit_data_xlsx_Book1_custom.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_Book1_custom.xlsx` |
| `lo_sc_qa_unit_data_xlsx_pivot_Pivot3_Column_Grand_Subtotals.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_pivot_Pivot3_Column_Grand_Subtotals.xlsx` |
| `lo_sc_qa_unit_data_xlsx_page_scale.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_page_scale.xlsx` |
| `poi_test-data_spreadsheet_chartTitle_withTitle.xlsx` | poi | `xlsx/poi/test-data_spreadsheet_chartTitle_withTitle.xlsx` |
| `lo_sc_qa_unit_data_xlsx_tdf113621.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_tdf113621.xlsx` |
| `lo_sc_qa_unit_data_xlsx_tdf41722.xlsx` | lo | `xlsx/lo/sc_qa_unit_data_xlsx_tdf41722.xlsx` |
| `lo_sw_qa_extras_ww8import_data_tdf125281.doc` | lo | `doc/lo_sw_qa_extras_ww8import_data_tdf125281.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf94326_notOutlineNumbering.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf94326_notOutlineNumbering.doc` |
| `poi_test-data_document_Bug45877.doc` | poi | `doc/poi_test-data_document_Bug45877.doc` |
| `poi_test-data_document_two_images.doc` | poi | `doc/poi_test-data_document_two_images.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf112535.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf112535.doc` |
| `poi_test-data_document_Lists.doc` | poi | `doc/poi_test-data_document_Lists.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf37778_readonlySection.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf37778_readonlySection.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf101826_xattrTextBoxFill.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf101826_xattrTextBoxFill.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf112517_maxSprms.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf112517_maxSprms.doc` |
| `poi_test-data_document_Bug49908.doc` | poi | `doc/poi_test-data_document_Bug49908.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf128608_tableParaBackColor.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf128608_tableParaBackColor.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf75539_relativeWidth.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf75539_relativeWidth.doc` |
| `lo_sw_qa_extras_ww8export_data_tdf89377_tableWithBreakBeforeParaStyle.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_tdf89377_tableWithBreakBeforeParaStyle.doc` |
| `lo_sw_qa_extras_ww8export_data_gutter-top.doc` | lo | `doc/lo_sw_qa_extras_ww8export_data_gutter-top.doc` |
| `poi_test-data_spreadsheet_54500.xls` | poi | `xls/poi_test-data_spreadsheet_54500.xls` |
| `poi_test-data_spreadsheet_SimpleWithStyling.xls` | poi | `xls/poi_test-data_spreadsheet_SimpleWithStyling.xls` |
| `lo_sc_qa_unit_data_xls_opencl_financial_PriceDisc.xls` | lo | `xls/lo_sc_qa_unit_data_xls_opencl_financial_PriceDisc.xls` |
| `poi_test-data_spreadsheet_ReptFunctionTestCaseData.xls` | poi | `xls/poi_test-data_spreadsheet_ReptFunctionTestCaseData.xls` |
| `lo_sc_qa_unit_data_xls_opencl_math_NegSub.xls` | lo | `xls/lo_sc_qa_unit_data_xls_opencl_math_NegSub.xls` |
| `poi_test-data_spreadsheet_UnionPtg.xls` | poi | `xls/poi_test-data_spreadsheet_UnionPtg.xls` |
| `poi_test-data_spreadsheet_unicodeNameRecord.xls` | poi | `xls/poi_test-data_spreadsheet_unicodeNameRecord.xls` |
| `lo_sc_qa_unit_data_xls_opencl_logical_or.xls` | lo | `xls/lo_sc_qa_unit_data_xls_opencl_logical_or.xls` |
| `lo_sc_qa_unit_data_xls_opencl_math_isodd.xls` | lo | `xls/lo_sc_qa_unit_data_xls_opencl_math_isodd.xls` |
| `lo_sc_qa_unit_data_xls_opencl_financial_Price.xls` | lo | `xls/lo_sc_qa_unit_data_xls_opencl_financial_Price.xls` |
| `poi_test-data_spreadsheet_60405.xls` | poi | `xls/poi_test-data_spreadsheet_60405.xls` |
| `poi_test-data_spreadsheet_sumifformula.xls` | poi | `xls/poi_test-data_spreadsheet_sumifformula.xls` |
| `lo_sc_qa_unit_data_xls_opencl_statistical_Poisson.xls` | lo | `xls/lo_sc_qa_unit_data_xls_opencl_statistical_Poisson.xls` |
| `poi_test-data_spreadsheet_48325.xls` | poi | `xls/poi_test-data_spreadsheet_48325.xls` |
| `lo_sc_qa_unit_data_ods_tdf132105.ods` | lo | `ods/lo_sc_qa_unit_data_ods_tdf132105.ods` |
| `lo_sc_qa_unit_data_ods_SolverModel.ods` | lo | `ods/lo_sc_qa_unit_data_ods_SolverModel.ods` |
| `lo_sc_qa_unit_data_ods_border.ods` | lo | `ods/lo_sc_qa_unit_data_ods_border.ods` |
| `lo_sc_qa_unit_data_ods_header-footer-content.ods` | lo | `ods/lo_sc_qa_unit_data_ods_header-footer-content.ods` |
| `lo_sc_qa_unit_data_ods_comment.ods` | lo | `ods/lo_sc_qa_unit_data_ods_comment.ods` |
| `lo_sc_qa_unit_data_ods_tdf123225_pivotTable_no_col_items.ods` | lo | `ods/lo_sc_qa_unit_data_ods_tdf123225_pivotTable_no_col_items.ods` |
| `lo_sc_qa_unit_data_ods_named-ranges-global.ods` | lo | `ods/lo_sc_qa_unit_data_ods_named-ranges-global.ods` |
| `lo_sc_qa_unit_data_ods_tdf112567.ods` | lo | `ods/lo_sc_qa_unit_data_ods_tdf112567.ods` |
| `lo_sc_qa_unit_data_ods_tdf153924.ods` | lo | `ods/lo_sc_qa_unit_data_ods_tdf153924.ods` |
| `lo_sc_qa_unit_data_ods_row-height-import.ods` | lo | `ods/lo_sc_qa_unit_data_ods_row-height-import.ods` |
| `lo_sc_qa_unit_data_ods_external_hyperlink.ods` | lo | `ods/lo_sc_qa_unit_data_ods_external_hyperlink.ods` |
| `lo_sc_qa_unit_data_ods_validation-copypaste.ods` | lo | `ods/lo_sc_qa_unit_data_ods_validation-copypaste.ods` |
| `lo_sc_qa_unit_data_ods_move-cell-anchored-shapes.ods` | lo | `ods/lo_sc_qa_unit_data_ods_move-cell-anchored-shapes.ods` |
| `lo_sc_qa_unit_data_ods_tdf140098.ods` | lo | `ods/lo_sc_qa_unit_data_ods_tdf140098.ods` |
| `lo_sw_qa_extras_odfexport_data_tdf57317_autoListName.odt` | lo | `odt/lo_sw_qa_extras_odfexport_data_tdf57317_autoListName.odt` |
| `lo_sw_qa_extras_ww8export_data_tdf46441-2.odt` | lo | `odt/lo_sw_qa_extras_ww8export_data_tdf46441-2.odt` |
| `lo_sw_qa_extras_odfexport_data_user-field-decl.odt` | lo | `odt/lo_sw_qa_extras_odfexport_data_user-field-decl.odt` |
| `lo_sw_qa_extras_odfexport_data_border_types.odt` | lo | `odt/lo_sw_qa_extras_odfexport_data_border_types.odt` |
| `lo_sw_qa_extras_odfimport_data_tdf138879.odt` | lo | `odt/lo_sw_qa_extras_odfimport_data_tdf138879.odt` |
| `lo_sw_qa_extras_rtfexport_data_btlr-frame.odt` | lo | `odt/lo_sw_qa_extras_rtfexport_data_btlr-frame.odt` |
| `lo_sw_qa_extras_odfimport_data_fdo79269.odt` | lo | `odt/lo_sw_qa_extras_odfimport_data_fdo79269.odt` |
| `lo_sw_qa_extras_odfexport_data_shapes-hyperlink.odt` | lo | `odt/lo_sw_qa_extras_odfexport_data_shapes-hyperlink.odt` |
| `lo_sw_qa_extras_rtfexport_data_tdf108949_footnoteCharFormat.odt` | lo | `odt/lo_sw_qa_extras_rtfexport_data_tdf108949_footnoteCharFormat.odt` |
| `lo_sw_qa_extras_odfimport_data_feature_text.odt` | lo | `odt/lo_sw_qa_extras_odfimport_data_feature_text.odt` |
| `lo_sw_qa_extras_rtfexport_data_tdf160976_headerFooter2.odt` | lo | `odt/lo_sw_qa_extras_rtfexport_data_tdf160976_headerFooter2.odt` |
| `lo_sw_qa_extras_odfexport_data_page-content-top.odt` | lo | `odt/lo_sw_qa_extras_odfexport_data_page-content-top.odt` |
| `lo_sw_qa_core_data_odt_tdf151846.odt` | lo | `odt/lo_sw_qa_core_data_odt_tdf151846.odt` |
| `lo_sw_qa_extras_odfimport_data_annotation-formatting.odt` | lo | `odt/lo_sw_qa_extras_odfimport_data_annotation-formatting.odt` |
| `lo_smartart-accent-process.pptx` | lo | `lo/sd/qa/unit/data/pptx/smartart-accent-process.pptx` |
| `lo_tdf141058-1.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf141058-1.pptx` |
| `lo_tdf169496_hidden_graphic.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf169496_hidden_graphic.pptx` |
| `lo_tdf124457.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf124457.pptx` |
| `lo_smartart-composite-infer-right.pptx` | lo | `lo/sd/qa/unit/data/pptx/smartart-composite-infer-right.pptx` |
| `lo_tdf135843.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf135843.pptx` |
| `lo_tdf152186.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf152186.pptx` |
| `python-pptx_prs-properties.pptx` | python-pptx | `pp/features/steps/test_files/prs-properties.pptx` |
| `lo_presetDashDot.pptx` | lo | `lo/sd/qa/unit/data/pptx/presetDashDot.pptx` |
| `lo_tdf164622.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf164622.pptx` |
| `lo_tdf148921.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf148921.pptx` |
| `poi_EmbeddedAudio.pptx` | poi | `poi/test-data/slideshow/EmbeddedAudio.pptx` |
| `lo_tdf111786.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf111786.pptx` |
| `lo_tdf90626.pptx` | lo | `lo/sd/qa/unit/data/pptx/tdf90626.pptx` |
| `lo_tdf127267DashOnHairline.odp` | lo | `lo/sd/qa/unit/data/odp/tdf127267DashOnHairline.odp` |
| `lo_tdf169706_invalid_audio_link.odp` | lo | `lo/sd/qa/unit/data/odp/tdf169706_invalid_audio_link.odp` |
| `lo_canvas-slide.odp` | lo | `lo/sd/qa/unit/data/odp/canvas-slide.odp` |
| `lo_duplicate-undo.odp` | lo | `lo/sd/qa/unit/tiledrendering/data/duplicate-undo.odp` |
| `lo_tdf48735.odp` | lo | `lo/sd/qa/unit/data/odp/tdf48735.odp` |
| `lo_tdf164775.odp` | lo | `lo/sd/qa/unit/data/odp/tdf164775.odp` |
| `lo_tdf53970.odp` | lo | `lo/sd/qa/unit/data/odp/tdf53970.odp` |
| `lo_tdf123658_SearchAfterSlideChange.odp` | lo | `lo/sd/qa/unit/data/odp/tdf123658_SearchAfterSlideChange.odp` |
| `lo_tdf149311.odp` | lo | `lo/sd/qa/unit/data/odp/tdf149311.odp` |
| `lo_tdf118806.odp` | lo | `lo/sd/qa/unit/data/odp/tdf118806.odp` |
| `lo_tdf90626.odp` | lo | `lo/sd/qa/unit/data/odp/tdf90626.odp` |
| `lo_LostPlaceholder.odp` | lo | `lo/sd/qa/unit/data/pptx/LostPlaceholder.odp` |
| `lo_tdf128985.odp` | lo | `lo/sd/qa/unit/data/odp/tdf128985.odp` |
