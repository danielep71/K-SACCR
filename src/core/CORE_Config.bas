Attribute VB_Name = "CORE_Config"
'==============================================================================
' MODULE: CORE_Config
'------------------------------------------------------------------------------
' PURPOSE
'   Hold every layout constant the SA-CCR engine depends on: sheet names,
'   header and first data rows, the column of each input field, the width of
'   each output table, parameter codes, regime and asset-class codes, the
'   severity labels and origins written to the Checks sheet, the expected
'   column headers, the file names and header lines of the blank CSV templates,
'   the names and statuses of the CSV staging sheets, the counterparty layout
'   (#831), the bank-figure and reconciliation layout, the names of the hidden fingerprints, the regulatory
'   reference parameter set, the FX quote order, the error numbers raised by
'   the workbook macros and the stable diagnostic codes of the Checks lines
'   (#81, docs/DIAGNOSTICS.md). When a sheet layout changes, it changes here
'   and nowhere else.
'
' PUBLIC SURFACE
'   None outside this VBA project. The constants are Public for in-project use
'   by CORE_Util, CORE_Engine, CORE_Reconcile, CORE_CsvReader (ERR_CSV_READ,
'   the RG_ regime codes and the CSV_ diagnostic codes), M_Main, M_Ribbon
'   (sheet, status-cell and staging names and statuses) and the test
'   modules; Option Private Module keeps them off the supported external
'   surface.
'
' DEPENDENCIES
'   None. Every value is a literal.
'
' STATE OWNERSHIP
'   Constants only; no state.
'
' ERROR POLICY
'   Not applicable.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' UPDATED
'   2026-12-30
'
' AUTHOR
'   Daniele Penza
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    'Require explicit declarations; keep the constants inside this project.
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' SHEET NAMES
'------------------------------------------------------------------------------
    'Worksheet tab names, as the engine looks them up in ThisWorkbook.
        Public Const SH_COVER       As String = "Cover"          'The front page, first sheet (#1038)
        Public Const SH_HOME        As String = "Home"           'The start page; its column A tells the bar's state
        Public Const SH_PARAMS      As String = "Params"         'Parameters, factor and FX tables
        Public Const SH_NS          As String = "NettingSets"    'Netting-set inputs
        Public Const SH_TRADES      As String = "Trades"         'Trade inputs
        Public Const SH_CPTY        As String = "Counterparties" 'Counterparty input (#831)
        Public Const SH_RESULTS     As String = "Results"        'One row per netting set, and a total
        Public Const SH_HEDGING     As String = "HedgingSets"    'One row per hedging set
        Public Const SH_BUCKETS     As String = "Buckets"        'One row per bucket
        Public Const SH_DASHBOARD   As String = "Dashboard"      'The last run in one page (#675)
        Public Const SH_TRADECALC   As String = "TradeCalc"      'One row per trade
        Public Const SH_CHECKS      As String = "Checks"         'Errors, warnings, information
        Public Const SH_BANK_NS     As String = "BankNettingSets"    'Bank figures per netting set (#45)
        Public Const SH_RECON       As String = "Reconciliation"     'Bank figures against Results (#45)
        Public Const SH_BANK_TR     As String = "BankTrades"             'Bank figures per trade leg (#45)
        Public Const SH_TRADE_RECON As String = "TradeReconciliation"    'Bank figures against TradeCalc (#45)
        Public Const SH_RECON_SUMMARY As String = "ReconSummary"         'Both reconciliations per measure, following their filters (#720)
        Public Const SH_IMPORT_NS   As String = "Import_NettingSets"     'Staged NettingSets CSV records (#208)
        Public Const SH_IMPORT_TR   As String = "Import_Trades"          'Staged Trades CSV records (#208)
        Public Const SH_RUN_HISTORY As String = "RunHistory"             'Totals of the recorded runs (#832)
        Public Const SH_REPORTS     As String = "Reports"                'Five report views of the last run (#833)
        Public Const SH_RESULTS_HISTORY As String = "ResultsHistory"    'Netting-set detail of the recorded runs (#1011)
        Public Const SH_LIMITS      As String = "Limits"                'Each counterparty's EAD against its internal limit (#837)
        Public Const SH_LISTS       As String = "Lists"                 'Hidden: the drop-down lists and the helper of the Netting set view (#838)

'------------------------------------------------------------------------------
' PROTECTION
'------------------------------------------------------------------------------
    'Every worksheet is protected without a password, for the user
    'interface only, so that the macros write while the user changes only
    'the unlocked cells that docs/workbook/protection.json lists (#420,
    'M_Main.ProtectWorkbook, #421). The sheets named below, between bars,
    'also let the user sort, filter, insert rows or open and close row
    'groups; filtering uses the AutoFilter the template gives the sheet, as
    'a protected sheet cannot get a new one. The sheets of PROTECT_NONE are
    'never protected: the user works on them (#720). check_workbook_protection
    'compares these lists with the matrix and the template.
        Public Const PROTECT_SORTING        As String = "|NettingSets|Counterparties|Trades|BankNettingSets|BankTrades|"    'Sorting allowed
        Public Const PROTECT_FILTERING      As String = _
            "|Trades|Basel_vs_CRR|Results|Limits|HedgingSets|Buckets|TradeCalc|Checks|RunHistory|ResultsHistory|"    'Filtering of the sheet's AutoFilter allowed (#754)
        Public Const PROTECT_INSERTING_ROWS As String = _
            "|NettingSets|Counterparties|Trades|Import_NettingSets|Import_Trades|BankNettingSets|BankTrades|"    'Inserting rows allowed
        Public Const PROTECT_OUTLINING      As String = "|README|"                                          'Row groups open and close
        Public Const PROTECT_NONE           As String = "|Reconciliation|TradeReconciliation|"               'Never protected (#720)
    'The output sheets whose header row carries the filter buttons (#754): an operation keeps them
    'and applies again the filter the user set. The template's filter runs to the last row of the
    'sheet, so that a run of any size, 500,000 legs included, is inside it.
        Public Const OUTPUT_FILTER_SHEETS   As String = "Results|Limits|HedgingSets|Buckets|TradeCalc|Checks|RunHistory|ResultsHistory"

'------------------------------------------------------------------------------
' COMMON LAYOUT
'------------------------------------------------------------------------------
    'Every sheet has two narrow margin columns (A:B); rows 1:2 hold the
    'title (K-SACCR in C1, the sheet title in C2; #777). Every table starts in
    'column C. The tables are located through
    'workbook names, so their rows can move: each input and output table
    'through the name of its first header cell, in column C, with data from
    'the next row (CORE_Util.TableHeaderRow, TableFirstRow and, for the
    'output tables, OutputFirstRow), and Params as described under PARAMS
    'SHEET. Column numbers in this module (NS_, TR_, RS_ and the others)
    'count from the first table column; CORE_Util.TableCell and TableRange
    'add COL_OFFSET. The run summary is written to cell C4 of the Results
    'sheet.
        Public Const COL_OFFSET       As Long = 2         'Margin columns left of every table
        Public Const RUNINFO_CELL     As String = "C4"    'Cell receiving the run summary line
        Public Const NM_NS_HEADER     As String = "NettingSets_Header"    'NettingSets header cell "NettingSetID"
        Public Const NM_TR_HEADER     As String = "Trades_Header"         'Trades header cell "TradeID"
        Public Const NM_RS_HEADER     As String = "Results_Header"        'Results header cell "NettingSetID"
        Public Const NM_HS_HEADER     As String = "HedgingSets_Header"    'HedgingSets header cell "NettingSetID"
        Public Const NM_BK_HEADER     As String = "Buckets_Header"        'Buckets header cell "NettingSetID"
        Public Const NM_TC_HEADER     As String = "TradeCalc_Header"      'TradeCalc header cell "TradeID"
        Public Const NM_CK_HEADER     As String = "Checks_Header"         'Checks header cell "Severity"
        Public Const NM_RECON_HEADER  As String = "Reconciliation_Header"         'Reconciliation header cell "NettingSetID"
        Public Const NM_TRECON_HEADER As String = "TradeReconciliation_Header"    'TradeReconciliation header cell "TradeID"

'------------------------------------------------------------------------------
' PARAMS SHEET
'------------------------------------------------------------------------------
    'The Params sheet is located through workbook names, not fixed rows
    'and columns, so its layout can change: NM_PRM_CODE and NM_PRM_VALUE
    'name the "Code" and "Value" header cells of the parameter rows, and
    'the top-left cells of NM_SF_TABLE and NM_FX_TABLE are the header cells
    'of the two lookup tables (CORE_Util.ParamsCodeCol and the related
    'functions). Each parameter is a row with its code under "Code" and its
    'value under "Value", read through the workbook name equal to its code
    '(CORE_Util.GetParam). BD = business days; SD = supervisory duration;
    'SF = supervisory factor; CO = commodity.
        Public Const NM_PRM_CODE      As String = "Params_Code"            'Header cell "Code"
        Public Const NM_PRM_VALUE     As String = "Params_Value"           'Header cell "Value"
        Public Const NM_SF_TABLE      As String = "SF_Table"               'Factor table, from its header
        Public Const NM_FX_TABLE      As String = "FX_Table"               'FX table, from its header
        Public Const NM_FX_PRICE_DATE As String = "FX_PriceDate"           'Hidden cell: the date of the closing prices (#721)
        Public Const NM_FX_PRICE_SRC  As String = "FX_PriceSource"         'Hidden cell: the source of the rates downloaded (#745)
        Public Const NM_FX_PRICE_FP   As String = "FX_PriceFingerprint"    'Hidden cell: the FX table as downloaded (#745)
        Public Const NM_FX_SOURCE     As String = "FX_Source"              'The source Download prices uses (#745)
        Public Const PRM_ASOF         As String = "AsOfDate"               'Reporting date
        Public Const PRM_REPCCY       As String = "ReportingCcy"           'Reporting currency
        Public Const PRM_ALPHA        As String = "Alpha"                  'Alpha
        Public Const PRM_FLOOR        As String = "MultiplierFloor"        'Multiplier floor
        Public Const PRM_BDYEAR       As String = "BusinessDaysPerYear"    'Business days per year
        Public Const PRM_MINMAT       As String = "MinMaturityBD"          'Floor on M, BD
        Public Const PRM_SDFLOOR      As String = "SDFloorBD"              'Floor on SD, BD
        Public Const PRM_MPOR_BIL     As String = "MPORFloorBilateral"     'MPOR floor, bilateral
        Public Const PRM_MPOR_CLR     As String = "MPORFloorCleared"       'MPOR floor, cleared
        Public Const PRM_MPOR_LARGE   As String = "MPORFloorLarge"         'MPOR floor, large/illiquid
        Public Const PRM_BASIS        As String = "BasisFactor"            'SF multiplier, basis
        Public Const PRM_VOLF         As String = "VolatilityFactor"       'SF multiplier, volatility
        Public Const PRM_RHO12        As String = "IRCorrBucket12"         'IR correlation, buckets 1-2
        Public Const PRM_RHO23        As String = "IRCorrBucket23"         'IR correlation, buckets 2-3
        Public Const PRM_RHO13        As String = "IRCorrBucket13"         'IR correlation, buckets 1-3
        Public Const PRM_IRFULL       As String = "IRBucketOffset"         'True: bucket formula
        Public Const PRM_REGIME       As String = "Regime"                 'Default regime
        Public Const PRM_LAMIR        As String = "LambdaThresholdIR"      'CRR lambda threshold, IR
        Public Const PRM_LAMCO        As String = "LambdaThresholdCO"      'CRR lambda threshold, CO
        Public Const PRM_DAYNUM       As String = "DaycountConvention"     'ACTUAL, the only numerator for the moment (#721)
        Public Const PRM_DAYCOUNT     As String = "YearConvention"         'Days of the conventional year, the denominator (#721)
        Public Const PRM_CALENDAR     As String = "Calendar"               'NONE, TABLE, TARGET, WEEKENDS, +TABLE (#721, #884)
        Public Const PRM_WEEKEND      As String = "WeekendMask"            'Days of the weekend, Monday 1 to Sunday 64 (#892)
        Public Const PRM_LIM_EARLY    As String = "LimitEarlyWarning"      'Utilisation from which a counterparty is EARLY WARNING (#837)
        Public Const PRM_LIM_BREACH   As String = "LimitBreach"            'Utilisation above which a counterparty is in BREACH (#837)
        Public Const PRM_LIM_ESCAL    As String = "LimitEscalation"        'Utilisation above which a counterparty is in ESCALATION (#837)
        Public Const NM_HOLIDAY_TABLE As String = "Holiday_Table"          'Closing days of the calendar, from its header (#721)

'------------------------------------------------------------------------------
' RUN FINGERPRINT
'------------------------------------------------------------------------------
    'Hidden workbook name holding the input fingerprint of the last
    'completed run, so that results can be recognised as out of date (#36).
    'It always exists and is empty when no results exist, so that the
    'status formula on Results, which refers to it, recalculates when a run
    'changes it.
        Public Const RUN_INPUTS_NAME       As String = "SACCR_RunInputs"    'Empty when no results exist
        Public Const RESULTS_STATUS_CELL   As String = "C5"                 'Results: status formula

'------------------------------------------------------------------------------
' NAVIGATION BAR
'------------------------------------------------------------------------------
    'The two shape groups of the navigation bar every sheet carries in
    'column A (#615), drawn into the template by tools/navigation_bar.py:
    'the block in the frozen rows and the block below them. The Ribbon's
    'Navigation bar toggle shows and hides them (#620).
        Public Const NAV_GROUP_TOP   As String = "NavBarTop"    'Home, the inputs and what fits, frozen
        Public Const NAV_GROUP_REST  As String = "NavBar"       'Block below the frozen rows
    'The two triangles at the far left of B1 of every sheet that hide and
    'show the bar (#777), drawn with it: one is shown at a time, the one
    'that hides the bar while it is shown and the one that shows it while
    'it is hidden.
        Public Const NAV_TOGGLE_HIDE As String = "NavBarHide"   'Pointing left
        Public Const NAV_TOGGLE_SHOW As String = "NavBarShow"   'Pointing right

'------------------------------------------------------------------------------
' COVER
'------------------------------------------------------------------------------
    'The front page (#1038), written into the template by
    'tools/cover_sheet.py: it carries no navigation bar and the workbook
    'opens on it. The row of the workbook name below says that macros are
    'disabled: it is hidden while they are enabled and shown in every saved
    'file (M_Main.OpenOnCover, CoverNoticeBeforeSave, CoverNoticeAfterSave).
        Public Const NM_COVER_NOTICE As String = "Cover_Notice"    'The macro notice, in row 2

'------------------------------------------------------------------------------
' REPORT VIEWS
'------------------------------------------------------------------------------
    'The views of the Reports sheet (#833), in the order of its bar. Each
    'view has a block of columns, the workbook name REPORT_BLOCK_PREFIX &
    'view over its area, a bar tab named REPORT_TAB_PREFIX & view in the
    'group REPORT_BAR, and its charts and shapes named REPORT_SHAPE_PREFIX &
    'view & "_". M_Main.ApplyReportView shows one block at a time.
        Public Const REPORT_VIEWS        As String = "Overview|CounterpartyType|Top10|Limits|NettingSet"    'Bar order
        Public Const REPORT_BLOCK_PREFIX As String = "Reports_"     'Workbook name of a block's area
        Public Const REPORT_BAR          As String = "rptBar"       'Shape group of the bar
        Public Const REPORT_TAB_PREFIX   As String = "rptBar_"      'Tab of a view in the bar
        Public Const REPORT_SHAPE_PREFIX As String = "rpt"          'Charts and shapes of a block: rpt<View>_
    'The column widths of each block, left to right, which a view restores
    'when it is shown; each view's issue sets its own (#834 to #838).
        Public Const REPORT_WIDTHS_OVERVIEW         As String = "11|11|11|11|11|11|11|11|11|11|11|11"    'Overview (#834)
        Public Const REPORT_WIDTHS_COUNTERPARTYTYPE As String = "20|13|13|13|9|13|13|9|7|7|7|8"         'Counterparty type (#835)
        Public Const REPORT_WIDTHS_TOP10            As String = "6|24|12|13|16|9|11|13|9|12|4|3"         'Top 10 (#836)
        Public Const REPORT_WIDTHS_LIMITS           As String = "6|24|12|13|14|14|12|14|15|4|3|3"        'Limits (#837)
        Public Const REPORT_WIDTHS_NETTINGSET       As String = "11|11|11|11|11|11|11|11|11|11|11|11"    'Netting set (#838)
    'The tab colours: the active view's tab is teal with white text, the
    'others light grey with navy text (owner's reference, 2026-12-14).
        Public Const REPORT_TAB_ACTIVE_FILL   As Long = &H8F9D2A    'RGB(42, 157, 143), teal
        Public Const REPORT_TAB_ACTIVE_TEXT   As Long = &HFFFFFF    'White
        Public Const REPORT_TAB_FILL          As Long = &HE8E2DD    'RGB(221, 226, 232), light grey
        Public Const REPORT_TAB_TEXT          As Long = &H64381F    'RGB(31, 56, 100), navy
    'The Overview (#834): the cells a run writes, each a workbook name on
    'the sheet, the chart of the trend, the rows of its history table, and
    'the hidden name that keeps the regime and reference date of the run
    'the figures are of, so that RunHistory changes refresh the change and
    'the trend without reading Results again. docs/workbook/REPORTS.md
    'defines every figure.
        Public Const NM_OV_INFO        As String = "Reports_OverviewInfo"       'The line under the title
        Public Const NM_OV_DATES       As String = "Reports_OverviewDates"      'Headers: current and previous date
        Public Const NM_OV_FIGURES     As String = "Reports_OverviewFigures"    'EAD, RC, PFE x current, previous, change, %
        Public Const NM_OV_NOTE        As String = "Reports_OverviewNote"       'What the change compares
        Public Const NM_OV_HISTORY     As String = "Reports_OverviewHistory"    'Date, EAD, RC, PFE, source
        Public Const NM_OV_RUN         As String = "Reports_OverviewRun"        'Hidden: regime|reference date of the figures
        Public Const OV_CHART          As String = "rptOverview_Trend"          'The chart of the trend
        Public Const OV_STATUS_CELL    As String = "D8"                         'The status formula, as on the Dashboard
        Public Const OV_NO_RESULTS     As String = "No results yet: press Run SA-CCR."
    'The positions of the result of CORE_Engine.ReportOverview.
        Public Const OV_PREVIOUS_DATE  As Long = 0          'Reference date of the previous period; Empty for none
        Public Const OV_FIGURES        As Long = 1          'EAD, RC, PFE x current, previous, change, change %
        Public Const OV_POINTS         As Long = 2          'The history: date, EAD, RC, PFE, source
        Public Const OV_POINT_COUNT    As Long = 3          'Rows of the history filled, from the first
        Public Const OV_NOTE           As Long = 4          'The line under the change table
        Public Const OV_EARLIER        As Long = 5          'Earlier recorded periods of the regime
        Public Const OV_THIS_RUN       As String = "THIS RUN"    'Source of the run's own point
    'The Counterparty type view (#835): the cells a run writes, each a
    'workbook name on the sheet, and its chart. It shows the regime and
    'reference date of the Overview (NM_OV_RUN); the rows of its table are
    'the CT_ROW_ positions, and the Overview's chart EAD by counterparty
    'type reads the same table. docs/workbook/REPORTS.md defines every
    'figure.
        Public Const NM_CT_INFO        As String = "Reports_CounterpartyTypeInfo"        'The line under the title
        Public Const NM_CT_PREVIOUS    As String = "Reports_CounterpartyTypePrevious"    'Header: previous date
        Public Const NM_CT_FIGURES     As String = "Reports_CounterpartyTypeFigures"     'CT_ROWS x RC, PFE, EAD, share, previous EAD, change, change %
        Public Const NM_CT_NOTE        As String = "Reports_CounterpartyTypeNote"        'What the change compares
        Public Const NM_CT_COVERAGE    As String = "Reports_CounterpartyTypeCoverage"    'The netting sets not classified
        Public Const CT_CHART          As String = "rptCounterpartyType_Share"           'The chart Share of EAD
        Public Const OV_TYPE_CHART     As String = "rptOverview_CounterpartyType"        'The Overview's chart EAD by counterparty type
        Public Const CT_STATUS_CELL    As String = "P8"                                  'The status formula, as on the Dashboard
        Public Const CT_PREVIOUS_LABEL As String = "Previous EAD"                        'Header without a previous period
    'The rows of the table, top to bottom.
        Public Const CT_ROW_BANK         As Long = 1        'Banks (BANK)
        Public Const CT_ROW_INTRAGROUP   As Long = 2        'Of which intragroup: part of the banks row
        Public Const CT_ROW_NBFI         As Long = 3        'NBFI
        Public Const CT_ROW_CORPORATE    As Long = 4        'CORPORATE
        Public Const CT_ROW_CCP          As Long = 5        'CCP
        Public Const CT_ROW_BROKER       As Long = 6        'CLEARING_BROKER
        Public Const CT_ROW_UNCLASSIFIED As Long = 7        'No counterparty, an unknown one, or no category
        Public Const CT_ROW_TOTAL        As Long = 8        'Every netting set: the banks row and those below it
        Public Const CT_ROWS             As Long = 8        'Rows of the table
    'The positions of the results of CORE_Engine.ReportCounterpartyType and
    'CORE_Engine.ReportCounterpartyTypeChange.
        Public Const CT_FIGURES        As Long = 0          'CT_ROWS x RC, PFE, EAD, share of the total EAD
        Public Const CT_COVERAGE       As Long = 1          'The closing line: the netting sets not classified
        Public Const CT_SETS           As Long = 2          'The netting sets counted
        Public Const CT_PREVIOUS_DATE  As Long = 0          'Reference date of the previous period; Empty for none
        Public Const CT_CHANGES        As Long = 1          'CT_ROWS x previous EAD, change, change %; Empty without one
        Public Const CT_NOTE           As Long = 2          'The line under the table
    'The Top 10 view (#836): the cells a run writes, each a workbook name on
    'the sheet, and its chart. It ranks the counterparties of the netting
    'sets of the Overview's regime and reference date (NM_OV_RUN) by EAD,
    'and fills the Overview's table Exposure concentration from the same
    'ranking. docs/workbook/REPORTS.md defines every figure.
        Public Const NM_T10_INFO         As String = "Reports_Top10Info"               'The line under the title
        Public Const NM_T10_RANKING      As String = "Reports_Top10Ranking"            'T10_ROWS x T10_COLUMNS
        Public Const NM_T10_PREVIOUS     As String = "Reports_Top10Previous"           'Header: previous date
        Public Const NM_T10_CHANGES      As String = "Reports_Top10Changes"            'T10_ROWS x previous EAD, previous rank, change
        Public Const NM_T10_SUMMARY      As String = "Reports_Top10Summary"            'T10_SUMMARY_ROWS x EAD, share
        Public Const NM_T10_NOTE         As String = "Reports_Top10Note"               'What the previous figures compare
        Public Const NM_T10_COVERAGE     As String = "Reports_Top10Coverage"           'The counterparties and the netting sets not ranked
        Public Const NM_OV_CONCENTRATION As String = "Reports_OverviewConcentration"   'T10_LEVELS x counterparties, EAD, share
        Public Const T10_CHART           As String = "rptTop10_Share"                  'The chart of the share and the cumulative share
        Public Const T10_STATUS_CELL     As String = "AB8"                             'The status formula, as on the Dashboard
        Public Const T10_PREVIOUS_LABEL  As String = "Previous EAD"                    'Header without a previous period
        Public Const T10_LEVELS          As String = "1|3|5|10"                        'The rows of the table Exposure concentration
        Public Const T10_ROWS            As Long = 10       'Counterparties ranked
        Public Const T10_COLUMNS         As Long = 7        'Rank, name, ID, category, EAD, share, cumulative share
    'The rows of the summary under the ranking, top to bottom.
        Public Const T10_SUM_TOP         As Long = 1        'The counterparties ranked
        Public Const T10_SUM_OTHERS      As Long = 2        'The counterparties after the tenth
        Public Const T10_SUM_UNRANKED    As Long = 3        'Netting sets without a counterparty on Counterparties
        Public Const T10_SUM_TOTAL       As Long = 4        'Every netting set: the three rows above
        Public Const T10_SUMMARY_ROWS    As Long = 4        'Rows of the summary
    'The positions of the results of CORE_Engine.ReportTop10 and
    'CORE_Engine.ReportTop10Change.
        Public Const T10_RANKING         As Long = 0        'T10_ROWS x T10_COLUMNS; the rows after T10_RANKED Empty
        Public Const T10_SUMMARY         As Long = 1        'T10_SUMMARY_ROWS x EAD, share of the total EAD
        Public Const T10_CONCENTRATION   As Long = 2        'A row per T10_LEVELS x counterparties, EAD, share
        Public Const T10_COVERAGE        As Long = 3        'The closing line
        Public Const T10_RANKED          As Long = 4        'Rows of T10_RANKING filled
        Public Const T10_PARTIES         As Long = 5        'Counterparties of the run
        Public Const T10_SETS            As Long = 6        'Netting sets counted
        Public Const T10_PREVIOUS_DATE   As Long = 0        'Reference date of the previous period; Empty for none
        Public Const T10_CHANGES         As Long = 1        'T10_ROWS x previous EAD, previous rank, change; Empty without one
        Public Const T10_NOTE            As Long = 2        'The line under the table

'------------------------------------------------------------------------------
' INPUT ROWS
'------------------------------------------------------------------------------
    'The height of every data row of the input and bank sheets, in points,
    'as the template saves it: Commit import and the Clear commands give it
    'back to the rows they write or clear, so that no row keeps a height
    'Excel gave it for a wrapped value (#905).
        Public Const INPUT_ROW_HEIGHT As Double = 20.1          'Points

'------------------------------------------------------------------------------
' REGIMES
'------------------------------------------------------------------------------
    'Regime codes accepted on Params and as a netting-set override.
        Public Const RG_BCBS   As String = "BCBS"    'Basel framework, CRE52
        Public Const RG_CRR    As String = "CRR"     'EU Capital Requirements Regulation

'------------------------------------------------------------------------------
' REGULATORY PARAMETER SET
'------------------------------------------------------------------------------
    'The values a regulatory run uses (#41), as listed in the methodology:
    'CRE52 with CRE52.72, and the consolidated CRR of 26.06.2026 with
    'Delegated Regulation (EU) 2021/931 as amended by 2025/855, checked on
    '2026-10-09. A run whose parameters, factor table and alpha overrides
    'all equal this set is REGULATORY and names REF_SET_ID; any difference
    'makes it WHAT-IF (CORE_Engine.ClassifyRun). DaycountConvention, YearConvention,
    'Calendar and IRBucketOffset are conventions and do not change the class.
        Public Const REF_SET_ID       As String = "CRE52-CRR-2026-10-09"    'Identity of the set
        Public Const RUN_REGULATORY   As String = "REGULATORY"              'Every parameter as the set
        Public Const RUN_WHATIF       As String = "WHAT-IF"                 'Some parameter differs
        Public Const REF_ALPHA        As Double = 1.4       'CRE52.1; CRR Art. 274(2)
        Public Const REF_FLOOR        As Double = 0.05      'CRE52.23; CRR Art. 278(3)
        Public Const REF_BDYEAR       As Double = 250       'CRE52.49, 52.53; CRR Art. 279c(1)
    'The day count of Params (#721): years = ACTUAL days between the reporting
    'date and the date, counted on the Calendar, over the days of the
    'conventional year of YearConvention. None of the three cells changes
    'the class of a run; YearConvention and Calendar are run settings, as
    'Regime is, and DaycountConvention is a convention that Restore parameters
    'puts back.
        Public Const DAYNUM_ACTUAL    As String = "ACTUAL"          'The only numerator for the moment
        Public Const DAYCOUNT_DEFAULT As Double = 365               'Days of the year by default
        Public Const DAYCOUNT_ACTUAL  As String = "ACTUAL"          'Each calendar year by its own counted days (#885)
        Public Const DAYCOUNT_LIST    As String = "366, 365, 364, 360, 252, 250 or ACTUAL"
        Public Const WEEKEND_DEFAULT  As Long = 96                  'Saturday 32 and Sunday 64 (#892)
        Public Const CALENDAR_DEFAULT As String = "TABLE"           'Calendar days while the table is empty
        Public Const CALENDAR_TARGET  As String = "TARGET"          'The EUR TARGET rule
        Public Const CALENDAR_BOTH    As String = "TARGET+TABLE"    'The rule and the table of closing days
        Public Const CALENDAR_TABLE   As String = "TABLE"           'The table of closing days alone
        Public Const CALENDAR_NONE    As String = "NONE"            'No closing day: every calendar day (#884)
        Public Const CALENDAR_WEEKENDS As String = "WEEKENDS"       'Saturday and Sunday closed, no holiday (#884)
        Public Const CALENDAR_WEEKENDS_TABLE As String = "WEEKENDS+TABLE"    'Weekends and the table of closing days (#884)
        Public Const CALENDAR_LIST    As String = "NONE, TABLE, TARGET, TARGET+TABLE, WEEKENDS or WEEKENDS+TABLE"
        Public Const HOLIDAY_ROWS     As Long = 100                 'Rows of the table of closing days below its header
        Public Const REF_MINMAT       As Double = 10        'CRE52.48; CRR Art. 279c(1)(a)
        Public Const REF_SDFLOOR      As Double = 10        'CRE52.34; CRR Art. 279b(1)(a)
        Public Const REF_MPOR_BIL     As Double = 10        'CRE52.50; CRR Art. 285(2)(b)
        Public Const REF_MPOR_CLR     As Double = 5         'CRE54.12; CRR Art. 279c(1)(b)
        Public Const REF_MPOR_LARGE   As Double = 20        'CRE52.51(1)-(2); CRR Art. 285(3)
        Public Const REF_BASIS        As Double = 0.5       'CRE52.46; CRR Art. 280
        Public Const REF_VOLF         As Double = 5         'CRE52.47; CRR Art. 280
        Public Const REF_RHO12        As Double = 0.7       'CRE52.57; CRR Art. 280a(3)
        Public Const REF_RHO23        As Double = 0.7       'CRE52.57; CRR Art. 280a(3)
        Public Const REF_RHO13        As Double = 0.3       'CRE52.57; CRR Art. 280a(3)
        Public Const REF_LAMIR        As Double = 0.001     'CRR-RTS Art. 5(2)
        Public Const REF_LAMCO        As Double = 0.1       'CRR-RTS Art. 5(2)
    'The conventions of Params, outside the comparison: Restore
    'regulatory parameters (M_Main, #357) writes them back with the set, so
    'that a restored workbook calculates as the template does.
        Public Const REF_IRFULL       As Boolean = True     'CRE52.57(5); the CRR allows TRUE only

'------------------------------------------------------------------------------
' NETTING-SET CODES
'------------------------------------------------------------------------------
    'Client-clearing role of the bank; blank is N.
        Public Const CL_NONE     As String = "N"         'Not a client-clearing netting set
        Public Const CL_CM       As String = "CM"        'Clearing member facing its client
        Public Const CL_CLIENT   As String = "CLIENT"    'Client facing its clearing member
        Public Const CL_CCP      As String = "CCP"       'Clearing member's trade exposure to a CCP (#112)
        Public Const CL_MULTI    As String = "MULTI"     'Multi-level client structure: declared so it is rejected (#359)
    'Margin-agreement structure; blank is one agreement, or none, covering
    'this netting set only. Both codes are declared so that the netting set
    'is rejected: the engine does not model them.
        Public Const MS_MIXED    As String = "MIXED"     'Several agreements, or margined and unmargined trades
        Public Const MS_SHARED   As String = "SHARED"    'One agreement over several netting sets
    'Counterparty sectors of a netting set, the FINREP counterparty sectors
    '(#674): central banks, general governments, credit institutions, other
    'financial corporations, non-financial corporations and households. A
    'blank sector is not classified. No SA-CCR rule reads it.
        Public Const SECTOR_CODES As String = "CB|GG|CI|OFC|NFC|HH"    'Allowed counterparty sectors
    'Report categories of a counterparty on the Counterparties sheet (#831),
    'as the CSV contract lists them; blank is not classified.
        Public Const CP_CATEGORY_CODES As String = "BANK|NBFI|CORPORATE|CCP|CLEARING_BROKER"    'Allowed report categories
        Public Const CP_CATEGORY_BANK  As String = "BANK"    'Institutions: COREP C 34.06 needs their LEI (#903)
    'Counterparties that COREP C 34.06 reports, the largest by exposure
    'value (#903).
        Public Const C34_TOP_COUNTERPARTIES As Long = 20
    'Cell of each COREP C 34 sheet that shows which netting sets a run
    'read and withheld (#903, decision 16), written with the sheet (#666).
        Public Const COREP_STATUS_CELL As String = "C8"
    'Cell of each COREP C 34 sheet whose formula shows the status of the
    'results (ResultsStatusText).
        Public Const COREP_RESULTS_STATUS_CELL As String = "C5"
    'Trades in a netting set above which the 20-day MPOR floor applies in the
    'following quarter [CRE52.51(1); CRR Art. 285(3)(a)].
        Public Const LARGE_NS_TRADES As Long = 5000
    'MPOR floor of a clearing member's trade exposure to a CCP, business
    'days [CRE54.8(2); CRR Art. 304(3)(b)].
        Public Const MPOR_CCP_BD     As Long = 10

'------------------------------------------------------------------------------
' TRADE CODES
'------------------------------------------------------------------------------
    'Settlement type of a trade; blank is N (#360).
        Public Const ST_NONE     As String = "N"         'Ordinary treatment
        Public Const ST_STM      As String = "STM"       'Settled-to-market: M is the time to the next reset date

'------------------------------------------------------------------------------
' PARAMS TABLE HEADERS
'------------------------------------------------------------------------------
    'Header text of the first column of each lookup table, at the top-left
    'cell of its workbook name. The table runs down to the first blank key.
        Public Const HDR_SF   As String = "SF_Key"           'Supervisory-factor table
        Public Const HDR_FX   As String = "Currency Code"    'FX-rate table

'------------------------------------------------------------------------------
' NETTINGSETS INPUT COLUMNS
'------------------------------------------------------------------------------
    'Column number of each field on the NettingSets sheet.
        Public Const NS_ID         As Long = 1     'Netting-set ID
        Public Const NS_CPTY       As Long = 2     'Counterparty
        Public Const NS_MARGINED   As Long = 3     'Margined (Y/N)
        Public Const NS_CLEARED    As Long = 4     'Client-clearing role: N, CM, CLIENT, CCP or MULTI
        Public Const NS_FREQ       As Long = 5     'Remargining frequency, business days
        Public Const NS_LARGE      As Long = 6     'Over 5,000 trades or illiquid collateral (Y/N)
        Public Const NS_DISPUTE    As Long = 7     'Margin disputes (Y/N)
        Public Const NS_MPOR       As Long = 8     'MPOR override, business days
        Public Const NS_VM         As Long = 9     'Net variation margin held (+) or posted (-)
        Public Const NS_NICA       As Long = 10    'Net independent collateral amount
        Public Const NS_TH         As Long = 11    'Threshold
        Public Const NS_MTA        As Long = 12    'Minimum transfer amount
        Public Const NS_ALPHA      As Long = 13    'Alpha override
        Public Const NS_REGIME     As Long = 14    'Regime override; blank uses Params
        Public Const NS_STRUCT     As Long = 15    'Margin-agreement structure: blank, MIXED or SHARED
        Public Const NS_QCCP       As Long = 16    'QCCP (Y/N): role CCP only (#112)
        Public Const NS_RETAINVM   As Long = 17    'CCP retains VM, collateral not protected (Y/N): role CCP only
        Public Const NS_SECTOR     As Long = 18    'Counterparty sector: blank, CB, GG, CI, OFC, NFC or HH (#674)
        Public Const NS_CPTY_ID    As Long = 19    'Counterparty ID on the Counterparties sheet; blank = not linked (#831)
        Public Const NS_NCOLS      As Long = 19    'Number of input columns

'------------------------------------------------------------------------------
' TRADES INPUT COLUMNS
'------------------------------------------------------------------------------
    'Column number of each field on the Trades sheet. Each row is a leg; its
    'Trade ID is unique. Legs sharing an Economic trade ID form one economic
    'trade whose MtM is carried by exactly one leg, the MtM leg; a blank
    'Economic trade ID makes the row a whole trade on its own (#38). A
    'settled-to-market leg (STM) gives its next reset date, which replaces
    'the maturity in the unmargined maturity factor (#360).
        Public Const TR_ID         As Long = 1     'Trade ID: the leg, unique
        Public Const TR_NS         As Long = 2     'Netting-set ID
        Public Const TR_AC         As Long = 3     'Asset class: IR, FX, CR, EQ, CO or OT
        Public Const TR_SUB        As Long = 4     'Sub-class, for example AAA or SINGLE
        Public Const TR_RF         As Long = 5     'Risk factor or reference
        Public Const TR_INSTR      As Long = 6     'Instrument: Linear, Option or CDO
        Public Const TR_DIR        As Long = 7     'Direction: Long or Short
        Public Const TR_OPT        As Long = 8     'Option type: Call or Put
        Public Const TR_NATURE     As Long = 9     'Nature: Standard, Basis or Volatility
        Public Const TR_LABEL      As Long = 10    'Basis or volatility hedging-set label
        Public Const TR_NOTIONAL   As Long = 11    'Notional, in the notional currency
        Public Const TR_NCCY       As Long = 12    'Notional currency
        Public Const TR_MTM        As Long = 13    'Mark-to-market value, in the MtM currency
        Public Const TR_MCCY       As Long = 14    'MtM currency; blank uses the notional currency
        Public Const TR_START      As Long = 15    'Start date (S)
        Public Const TR_END        As Long = 16    'End date (E)
        Public Const TR_MAT        As Long = 17    'Maturity date (M)
        Public Const TR_EXPIRY     As Long = 18    'Option expiry date (T)
        Public Const TR_PRICE      As Long = 19    'Underlying price P
        Public Const TR_STRIKE     As Long = 20    'Strike K
        Public Const TR_LAMBDA     As Long = 21    'Lambda shift
        Public Const TR_ATTACH     As Long = 22    'CDO attachment point A
        Public Const TR_DETACH     As Long = 23    'CDO detachment point D
        Public Const TR_ECON       As Long = 24    'Economic trade ID; blank: the row is a whole trade
        Public Const TR_MTMLEG     As Long = 25    'MtM leg: Y on the one leg carrying the MtM, else N
        Public Const TR_SETTLE     As Long = 26    'Settlement type: blank or N ordinary, STM settled-to-market
        Public Const TR_RESET      As Long = 27    'Next reset date: STM only, blank otherwise
        Public Const TR_COMMENT    As Long = 28    'Free-text comment, not read
        Public Const TR_NCOLS      As Long = 28    'Number of input columns

'------------------------------------------------------------------------------
' EXPECTED HEADERS
'------------------------------------------------------------------------------
    'Header text of every column the engine reads, in column order and
    'separated by "|"; an empty entry is a column the engine does not read.
    'The engine reads by column number, so a header that differs (ignoring
    'case, spaces, tabs and line breaks) means a column was inserted,
    'deleted or moved, and the run stops (#35). The headers of NettingSets,
    'Trades, BankNettingSets and BankTrades are NS_HEADERS, TR_HEADERS,
    'BN_HEADERS and BT_HEADERS in CORE_CsvSchema, generated from the
    'sheet_header of each column of docs/csv/contract.json (#756): a rename
    'is an edit to the contract and the template, then
    'python tools/generate_csv_vba.py. Every header row is found from its
    'workbook name, never from a row number. The Params, factor and FX
    'headers are checked from the cells that their workbook names locate.
        Public Const PRM_CODE_HEADER As String = "Code"
        Public Const PRM_VALUE_HEADER As String = "Value"
        Public Const SF_HEADERS As String = "SF_Key|Asset class|Category|Supervisory factor|" & _
            "Correlation|Supervisory option vol|Commodity hedging set|Regimes"
        Public Const FX_HEADERS As String = "Currency Code||Units of ccy per 1 unit of reporting ccy"
        Public Const HOLIDAY_HEADERS As String = "Bank Holiday|Description"
    'Where the rate and the hidden scratch column of Download prices are, in columns from the key
    '(#721): the rate; and column AR, where the price formulas of a lookup live until it empties them.
        Public Const FX_COL_RATE  As Long = 2     'Units of ccy per 1 unit of reporting ccy
        Public Const FX_COL_PRICE As Long = 41    'Hidden scratch column AR: the closing price of the pair, a number or not
    'Seconds Download prices waits for the data of STOCKHISTORY (#721), or for the answer of the ECB (#745).
        Public Const PRICE_WAIT_SECONDS As Long = 30
    'The sources of the rates Download prices writes, as the list of FX_Source holds them (#745): the
    'closing price of the pair (STOCKHISTORY), or the euro foreign exchange reference rate of the ECB,
    'asked of its data portal over HTTPS for the currencies of the FX table and the days before the
    'reporting date (ECB_EXR_URL, then the currencies, ".EUR.SP00.A" and the query).
        Public Const FX_SOURCE_CLOSING  As String = "Closing price"
        Public Const FX_SOURCE_ECB      As String = "ECB reference rate"
        Public Const FX_SOURCE_MANUAL   As String = "Manual"    'Rates not downloaded, or edited after (#745)
        Public Const ECB_EXR_URL        As String = "https://data-api.ecb.europa.eu/service/data/EXR/D."
        Public Const ECB_LOOKBACK_DAYS  As Long = 7
    'The rate column's header before #725, when rates were units of the reporting currency per
    'unit of the currency: a workbook that still has it is refused with a message that says so.
        Public Const FX_HEADER_BEFORE_725 As String = "Units of reporting ccy per 1 unit"

'------------------------------------------------------------------------------
' CSV TEMPLATES
'------------------------------------------------------------------------------
    'File name and header line of each blank CSV template of the input
    'contract (docs/csv/contract.json, #206): the column names in contract
    'order, separated by semicolons. M_Main writes the header line with a line
    'feed, which makes the file the template in docs/csv/templates byte for
    'byte; tools/check_csv_contract.py checks these constants against the
    'contract.
        Public Const CSV_NS_FILE As String = "K-SACCR_NettingSets_v3.csv"
        Public Const CSV_NS_HEADER As String = "netting_set_id;counterparty;margined;clearing_role;" & _
            "remargin_period_business_days;large_or_illiquid;margin_disputes;" & _
            "mpor_override_business_days;variation_margin_net_amount;" & _
            "independent_collateral_net_amount;threshold_amount;minimum_transfer_amount;" & _
            "alpha_factor;regime_override;margin_agreements;qccp;ccp_retains_variation_margin;" & _
            "counterparty_sector;counterparty_id"
        Public Const CSV_TR_FILE As String = "K-SACCR_Trades_v1.csv"
        Public Const CSV_TR_HEADER As String = "trade_id;netting_set_id;asset_class;sub_class;" & _
            "risk_factor;instrument;direction;option_type;nature;hedging_set_label;" & _
            "notional_amount;notional_currency;market_value_amount;market_value_currency;" & _
            "start_date;end_date;maturity_date;option_expiry_date;underlying_price;" & _
            "strike_price;lambda_price;attachment_rate;detachment_rate;economic_trade_id;" & _
            "mtm_leg;settlement_type;next_reset_date;comment"
        Public Const CSV_CP_FILE As String = "K-SACCR_Counterparties_v2.csv"
        Public Const CSV_CP_HEADER As String = "counterparty_id;counterparty_name;report_category;" & _
            "intragroup;investment_firm;internal_ead_limit;lei;national_code;country;comment"
        Public Const CSV_BN_FILE As String = "K-SACCR_BankNettingSets_v1.csv"
        Public Const CSV_BN_HEADER As String = "netting_set_id;regime;ead;rc;pfe;addon_aggregate;addon_ir;" & _
            "addon_fx;addon_cr;addon_eq;addon_co;addon_ot;multiplier;comment"
        Public Const CSV_BT_FILE As String = "K-SACCR_BankTrades_v1.csv"
        Public Const CSV_BT_HEADER As String = "trade_id;notional;mtm;maturity;supervisory_duration;" & _
            "adjusted_notional;supervisory_delta;mf_unmargined;mf_margined;" & _
            "effective_notional_unmargined;effective_notional_margined;standalone_addon;comment"
        Public Const CSV_RH_FILE As String = "K-SACCR_RunHistory_v1.csv"
        Public Const CSV_RH_HEADER As String = "reference_date;regime;ead;rc;pfe;netting_sets;trade_legs;" & _
            "input_fingerprint;recorded_at"
        Public Const CSV_HD_FILE As String = "K-SACCR_ResultsHistory_v1.csv"
        Public Const CSV_HD_HEADER As String = "reference_date;regime;netting_set;counterparty;report_category;" & _
            "intragroup;margined;rc;pfe;ead;addon_ir;addon_fx;addon_cr;addon_eq;addon_co;addon_ot;" & _
            "input_fingerprint"

'------------------------------------------------------------------------------
' CSV STAGING
'------------------------------------------------------------------------------
    'Each staging sheet (#208) has a header-row name on its CSV line cell,
    'the first column of the block, followed by the contract's columns, and
    'four metadata cells named <prefix>_File, _LoadedAt, _Records and
    '_Status; tools/check_csv_contract.py checks the header row against the
    'contract. The hidden name STAGED_*_NAME holds the fingerprint of the
    'block as the last load wrote it, or "" before any load, so that an
    'edit since is found even when events were off. STAGING_VALIDATED_NAME
    'holds that of the inputs of the last VALID staging validation, or ""
    '(#209); STAGING_CHECKED_NAME that of the last staging validation,
    'whatever its result, for the OUT OF DATE status (#210).
        Public Const IMPORT_NS_HEADER_NAME  As String = "ImportNettingSets_Header"    'Import_NettingSets: CSV line header cell
        Public Const IMPORT_TR_HEADER_NAME  As String = "ImportTrades_Header"         'Import_Trades: CSV line header cell
        Public Const IMPORT_NS_PREFIX       As String = "ImportNS"                    'Prefix of the Import_NettingSets metadata names
        Public Const IMPORT_TR_PREFIX       As String = "ImportTR"                    'Prefix of the Import_Trades metadata names
        Public Const STAGED_NS_NAME         As String = "SACCR_ImportNSStaged"        'Fingerprint of the last NettingSets load
        Public Const STAGED_TR_NAME         As String = "SACCR_ImportTRStaged"        'Fingerprint of the last Trades load
        Public Const STAGING_VALIDATED_NAME As String = "SACCR_StagingValidated"      'Fingerprint of the last VALID staging validation (#209)
        Public Const STAGING_CHECKED_NAME   As String = "SACCR_StagingChecked"        'Fingerprint of the last staging validation, any result (#210)
    'Status of a staging sheet, in its _Status cell; the template's EMPTY
    'means that nothing was loaded.
        Public Const STAGING_EMPTY          As String = "EMPTY"       'Nothing loaded, as the template ships (#216)
        Public Const STAGING_LOADED         As String = "LOADED"      'As the last load wrote it
        Public Const STAGING_EDITED         As String = "EDITED"      'Changed since
        Public Const STAGING_VALID          As String = "VALID"       'Validated without an error (#209)
        Public Const STAGING_INVALID        As String = "INVALID"     'Validated with an error, listed on Checks
        Public Const STAGING_OUT_OF_DATE    As String = "OUT OF DATE" 'Was VALID; what it judged has changed since (#210)
        Public Const STAGING_COMMITTED      As String = "COMMITTED"   'Written to its input sheet by a commit (#211)

'------------------------------------------------------------------------------
' OUTPUT TABLE WIDTHS
'------------------------------------------------------------------------------
    'Number of columns the engine clears and writes on each output sheet.
        Public Const TC_NCOLS   As Long = 25    'TradeCalc
        Public Const BK_NCOLS   As Long = 11    'Buckets
        Public Const HS_NCOLS   As Long = 14    'HedgingSets
        Public Const RS_NCOLS   As Long = 29    'Results
        Public Const CK_NCOLS   As Long = 8     'Checks
        Public Const CK_ORIGIN_COL  As Long = 6     'Checks: ORIGIN_RUN or ORIGIN_IMPORT (#209)
        Public Const CK_CODE_COL    As Long = 7     'Checks: stable diagnostic code
        Public Const CK_FIELD_COL   As Long = 8     'Checks: field context
        Public Const RS_STATUS_COL  As Long = 29    'Results: VALID, INVALID, INCOMPLETE or NO TRADES

'------------------------------------------------------------------------------
' RESULTS COLUMNS READ BY THE RECONCILIATION
'------------------------------------------------------------------------------
    'Column of each Results figure that bank figures are compared with
    '(#45). Columns 10 to 15 are the asset-class add-ons in AC_ order, so
    'the add-on of asset class a is in column RS_ADDON_IR + a - 1. A
    'margined netting set shows its margined RC, add-ons, multiplier and
    'PFE, and the EAD after the cap.
        Public Const RS_ID          As Long = 1     'NettingSetID, or TOTAL CRR / TOTAL BCBS
        Public Const RS_CPTY        As Long = 2     'Counterparty (#675)
        Public Const RS_REGIME      As Long = 3     'BCBS or CRR
        Public Const RS_MARGINED    As Long = 4     'Margined: Y or N (#675)
        Public Const RS_V           As Long = 7     'V, the sum of the trades' MtM (#675)
        Public Const RS_RC          As Long = 9     'Replacement cost
        Public Const RS_ADDON_IR    As Long = 10    'Interest-rate add-on; FX to OT follow
        Public Const RS_ADDON       As Long = 16    'Aggregate add-on
        Public Const RS_MULT        As Long = 17    'Multiplier
        Public Const RS_PFE         As Long = 18    'PFE
        Public Const RS_EAD         As Long = 22    'EAD reported
        Public Const RS_CAP         As Long = 23    'Cap applied: Y, N or n/a (#675)
        Public Const RS_EAD_PRE_CRM As Long = 28    'EAD pre-CRM: unmargined, no collateral (#903)

'------------------------------------------------------------------------------
' TRADECALC COLUMNS READ BY THE RECONCILIATION
'------------------------------------------------------------------------------
    'Column of each TradeCalc figure that bank trade figures are compared
    'with (#45). A column that does not apply to a trade is blank: T for a
    'non-option, SD outside interest rate and credit, the margined MF and
    'effective notional in an unmargined netting set; an EXCLUDED trade
    'has only its reasons.
        Public Const TC_ID          As Long = 1     'TradeID: the leg
        Public Const TC_NS          As Long = 2     'NettingSetID
        Public Const TC_AC          As Long = 3     'Asset class
        Public Const TC_STATUS      As Long = 4     'OK or EXCLUDED
        Public Const TC_NOTIONAL    As Long = 8     'Notional, reporting currency
        Public Const TC_MTM         As Long = 9     'MtM, reporting currency
        Public Const TC_M           As Long = 12    'Maturity M, years
        Public Const TC_SD          As Long = 14    'Supervisory duration
        Public Const TC_ADJN        As Long = 15    'Adjusted notional d
        Public Const TC_DELTA       As Long = 16    'Supervisory delta
        Public Const TC_MFU         As Long = 17    'Maturity factor, unmargined
        Public Const TC_MFM         As Long = 18    'Maturity factor, margined
        Public Const TC_ENU         As Long = 19    'Effective notional, unmargined
        Public Const TC_ENM         As Long = 20    'Effective notional, margined
        Public Const TC_ADDON       As Long = 22    'Stand-alone add-on
        Public Const TC_LAMBDA      As Long = 23    'Lambda shift: a rate for IR, a price for CO
        Public Const TC_REGIME      As Long = 24    'Regime of the leg's netting set (#675)
        Public Const TC_MESSAGES    As Long = 25    'Warnings, or the reasons a trade was excluded

'------------------------------------------------------------------------------
' COUNTERPARTIES
'------------------------------------------------------------------------------
    'The Counterparties sheet holds the counterparty input (#831): one row
    'per counterparty, which a netting set names in NettingSets column
    'NS_CPTY_ID. Its table is located through the workbook name of its
    'first header cell, with data from the next row. No SA-CCR rule reads it.
        Public Const NM_CP_HEADER   As String = "Counterparties_Header"    'Header cell "CounterpartyID"
        Public Const CP_ID          As Long = 1     'Counterparty ID
        Public Const CP_NAME        As Long = 2     'Counterparty name
        Public Const CP_CATEGORY    As Long = 3     'Report category: blank, BANK, NBFI, CORPORATE, CCP or CLEARING_BROKER
        Public Const CP_INTRAGROUP  As Long = 4     'Intragroup (Y/N); blank = not provided
        Public Const CP_INV_FIRM    As Long = 5     'Investment firm (Y/N): the detailed OFC sector of C 34.06 (#873)
        Public Const CP_LIMIT       As Long = 6     'Internal EAD limit; blank = no limit, 0 = a limit of zero
        Public Const CP_LEI         As Long = 7     'LEI (ISO 17442)
        Public Const CP_NATIONAL    As Long = 8     'National code, used when there is no LEI (COREP C 34.06)
        Public Const CP_COUNTRY     As Long = 9     'Country, ISO 3166-1 alpha-2
        Public Const CP_COMMENT     As Long = 10    'Free-text comment, not read
        Public Const CP_NCOLS       As Long = 10    'Number of columns

'------------------------------------------------------------------------------
' BANK FIGURES
'------------------------------------------------------------------------------
    'The BankNettingSets sheet holds a bank's own figures per netting set,
    'to be compared with Results (#45). Its table is located through the
    'workbook name of its first header cell, with data from the next row;
    'three named cells set the amount scale and the tolerances. A blank
    'figure is not compared.
        Public Const NM_BN_HEADER   As String = "BankNettingSets_Header"    'Header cell "NettingSetID"
        Public Const NM_BN_SCALE    As String = "BankNS_Scale"              'Units per bank amount: 1, 1000, ...
        Public Const NM_BN_ABSTOL   As String = "BankNS_AbsTol"             'Absolute tolerance, reporting ccy
        Public Const NM_BN_RELTOL   As String = "BankNS_RelTol"             'Relative tolerance
        Public Const BN_ID          As Long = 1     'Netting-set ID
        Public Const BN_REGIME      As Long = 2     'BCBS or CRR
        Public Const BN_EAD         As Long = 3     'EAD; the figures follow in the order of the measures
        Public Const BN_MULT        As Long = 13    'Multiplier: the one figure not scaled
        Public Const BN_COMMENT     As Long = 14    'Free-text comment, not read
        Public Const BN_NCOLS       As Long = 14    'Number of columns
    'The BankTrades sheet holds a bank's own figures per trade leg, to be
    'compared with TradeCalc, in the same way. Amounts are scaled; M, the
    'supervisory duration, the delta and the maturity factors are not.
        Public Const NM_BT_HEADER   As String = "BankTrades_Header"    'Header cell "TradeID"
        Public Const NM_BT_SCALE    As String = "BankTR_Scale"         'Units per bank amount: 1, 1000, ...
        Public Const NM_BT_ABSTOL   As String = "BankTR_AbsTol"        'Absolute tolerance, reporting ccy
        Public Const NM_BT_RELTOL   As String = "BankTR_RelTol"        'Relative tolerance
        Public Const BT_ID          As Long = 1     'TradeID: the leg
        Public Const BT_NOTIONAL    As Long = 2     'Notional; the figures follow in the order of the measures
        Public Const BT_COMMENT     As Long = 13    'Free-text comment, not read
        Public Const BT_NCOLS       As Long = 13    'Number of columns

'------------------------------------------------------------------------------
' RUN HISTORY
'------------------------------------------------------------------------------
    'The RunHistory sheet holds the totals of the recorded runs (#832): one
    'row per reference date and regime, written by Record run or by the
    'import of a RunHistory file, never typed. Its table is located through
    'the workbook name of its first header cell, with data from the next
    'row. The file carries columns 1 to RH_NCOLS; the sheet adds the source
    'of the row and the file it was imported from.
        Public Const NM_RH_HEADER   As String = "RunHistory_Header"    'Header cell "Reference date"
        Public Const RH_DATE        As Long = 1     'Reference date: Params AsOfDate of the run
        Public Const RH_REGIME      As Long = 2     'BCBS or CRR
        Public Const RH_EAD         As Long = 3     'EAD of the regime's TOTAL row
        Public Const RH_RC          As Long = 4     'RC of the regime's TOTAL row
        Public Const RH_PFE         As Long = 5     'PFE of the regime's TOTAL row
        Public Const RH_SETS        As Long = 6     'VALID netting sets of the regime
        Public Const RH_LEGS        As Long = 7     'OK trade legs in those netting sets
        Public Const RH_FINGERPRINT As Long = 8     'Input fingerprint of the run
        Public Const RH_RECORDED    As Long = 9     'Date and time the run was recorded
        Public Const RH_NCOLS       As Long = 9     'Columns of the file
        Public Const RH_SOURCE      As Long = 10    'RECORDED or IMPORTED
        Public Const RH_SOURCE_FILE As Long = 11    'Name of the imported file; blank for a recorded row
        Public Const RH_SHEET_COLS  As Long = 11    'Columns of the sheet
    'The Source of a row says where it came from.
        Public Const RH_RECORDED_SOURCE As String = "RECORDED"    'Source of a row of Record run
        Public Const RH_IMPORTED_SOURCE As String = "IMPORTED"    'Source of a row of an imported file

'------------------------------------------------------------------------------
' RESULTS HISTORY
'------------------------------------------------------------------------------
    'The ResultsHistory sheet holds the netting-set detail of the recorded
    'runs (#1011): one row per reference date, regime and VALID netting set,
    'written by Record run in the same operation as RunHistory, or by the
    'import of a ResultsHistory file, never typed. Its table is located
    'through the workbook name of its first header cell. The file carries
    'columns 1 to HD_NCOLS; the sheet adds the source of the row and the file
    'it was imported from. The add-on columns follow the order of AC_.
        Public Const NM_HD_HEADER   As String = "ResultsHistory_Header"    'Header cell "Reference date"
        Public Const HD_DATE        As Long = 1     'Reference date: Params AsOfDate of the run
        Public Const HD_REGIME      As Long = 2     'BCBS or CRR
        Public Const HD_SET         As Long = 3     'Netting set ID
        Public Const HD_CPTY        As Long = 4     'Counterparty name, as on Counterparties when recorded
        Public Const HD_CATEGORY    As Long = 5     'Report category of the counterparty; blank when not classified
        Public Const HD_INTRAGROUP  As Long = 6     'Intragroup flag of the counterparty
        Public Const HD_MARGINED    As Long = 7     'Margined flag of the netting set
        Public Const HD_RC          As Long = 8     'RC of the netting set
        Public Const HD_PFE         As Long = 9     'PFE of the netting set
        Public Const HD_EAD         As Long = 10    'EAD of the netting set
        Public Const HD_ADDON_IR    As Long = 11    'First add-on column (interest rate); six follow in AC_ order
        Public Const HD_FINGERPRINT As Long = 17    'Input fingerprint of the run
        Public Const HD_NCOLS       As Long = 17    'Columns of the file
        Public Const HD_SOURCE      As Long = 18    'RECORDED or IMPORTED
        Public Const HD_SOURCE_FILE As Long = 19    'Name of the imported file; blank for a recorded row
        Public Const HD_SHEET_COLS  As Long = 19    'Columns of the sheet
    'Rows from which Record run and the import warn that the sheet is long.
    'The hard limit is the 50,000 records of the contract.
        Public Const HD_WARN_ROWS   As Long = 40000    'Row count that triggers the warning

'------------------------------------------------------------------------------
' LIMITS
'------------------------------------------------------------------------------
    'The Limits sheet holds, for each counterparty of Counterparties, its EAD
    'in the regime of the Overview against its internal limit (#837): written
    'by every run that completes, never typed. Its table is located through
    'the workbook name of its first header cell. A summary above it counts the
    'counterparties per status (NM_LM_COUNTS, the numbers) and adds their EAD
    '(NM_LM_AMOUNTS); the two last items are netting sets, not counterparties.
        Public Const NM_LM_HEADER   As String = "Limits_Header"     'Header cell "Counterparty ID"
        Public Const NM_LM_COUNTS   As String = "Limits_Counts"     'LM_SUMMARY_ITEMS numbers: counterparties per status, then netting sets
        Public Const NM_LM_AMOUNTS  As String = "Limits_Amounts"    'LM_SUMMARY_ITEMS amounts: their EAD
        Public Const LM_ID          As Long = 1     'Counterparty ID
        Public Const LM_NAME        As Long = 2     'Counterparty name
        Public Const LM_CATEGORY    As Long = 3     'Report category; blank when not classified
        Public Const LM_INTRAGROUP  As Long = 4     'Intragroup flag, Y, N or blank
        Public Const LM_SETS        As Long = 5     'Netting sets of the counterparty, in the regime shown
        Public Const LM_VALID       As Long = 6     'Of which VALID
        Public Const LM_EAD         As Long = 7     'EAD of its VALID netting sets
        Public Const LM_LIMIT       As Long = 8     'Internal EAD limit; blank for none
        Public Const LM_UTILISATION As Long = 9     'EAD / limit; blank without a limit or with a limit of zero
        Public Const LM_HEADROOM    As Long = 10    'Limit - EAD; blank without a limit
        Public Const LM_STATUS      As Long = 11    'One of the LS_ statuses; blank when the levels are invalid
        Public Const LM_NOTE        As Long = 12    'Why the status reads as it does, when it needs saying
        Public Const LM_NCOLS       As Long = 12    'Columns of the sheet
        Public Const LS_OK          As String = "OK"               'Below the early-warning level
        Public Const LS_EARLY       As String = "EARLY WARNING"    'From the early-warning level, up to the breach level
        Public Const LS_BREACH      As String = "BREACH"           'Above the breach level, up to the escalation level
        Public Const LS_ESCALATION  As String = "ESCALATION"       'Above the escalation level
        Public Const LS_NO_LIMIT    As String = "NO LIMIT"         'The counterparty has no limit
        Public Const LS_INCOMPLETE  As String = "INCOMPLETE"       'Below the early-warning level, with netting sets not VALID
        Public Const LM_SUM_OK      As Long = 1     'Summary item: OK
        Public Const LM_SUM_EARLY   As Long = 2     'Summary item: EARLY WARNING
        Public Const LM_SUM_BREACH  As Long = 3     'Summary item: BREACH
        Public Const LM_SUM_ESCAL   As Long = 4     'Summary item: ESCALATION
        Public Const LM_SUM_NO_LIMIT As Long = 5    'Summary item: NO LIMIT
        Public Const LM_SUM_INCOMPLETE As Long = 6  'Summary item: INCOMPLETE
        Public Const LM_SUM_NO_ID   As Long = 7     'Summary item: netting sets with no counterparty ID
        Public Const LM_SUM_UNKNOWN As Long = 8     'Summary item: netting sets naming an ID that is not on Counterparties
        Public Const LM_SUMMARY_ITEMS As Long = 8   'Items of the summary
        Public Const LM_STATUS_CELL As String = "C5"    'The status formula, as on Results
        Public Const LM_INFO_CELL   As String = "C4"    'The line under the title: the regime and the levels
        Public Const NM_LMR_INFO    As String = "Reports_LimitsInfo"       'The line under the title of the view
        Public Const NM_LMR_RANKING As String = "Reports_LimitsRanking"    'LMR_ROWS x LMR_COLUMNS
        Public Const NM_LMR_SUMMARY As String = "Reports_LimitsSummary"    'LM_SUMMARY_ITEMS x numbers, EAD
        Public Const LMR_STATUS_CELL As String = "AN8"                     'The status formula, as on the Top 10 view
        Public Const LMR_ROWS       As Long = 10    'Counterparties shown, the most critical with a limit
        Public Const LMR_SUMMARY_ROWS As Long = 6   'Rows of the summary: the six statuses
        Public Const LMR_COLUMNS    As Long = 9     'Rank, name, ID, category, EAD, limit, utilisation, headroom, status
    'The Netting set view of the Reports sheet (#838): the cells a run
    'writes (the line under the title and the regime and reference date of
    'the Overview's figures) and the two cells a user fills (the
    'counterparty and the netting set). Every other figure is a formula that
    'reads the netting set's row of Results (NV_STATUS_CELL excepted), by
    'way of the hidden helper on Lists. docs/workbook/REPORTS.md defines
    'every cell.
        Public Const NM_NV_INFO         As String = "Reports_NettingSetInfo"            'The line under the title
        Public Const NM_NV_RUN          As String = "Reports_NettingSetRun"             'Regime and reference date of the run
        Public Const NM_NV_COUNTERPARTY As String = "Reports_NettingSetCounterparty"    'The counterparty chosen (unlocked)
        Public Const NM_NV_ID           As String = "Reports_NettingSetId"              'The netting set chosen (unlocked)
        Public Const NM_NV_MARGIN       As String = "Reports_NettingSetMargin"          'Margined or unmargined, and the MPOR
        Public Const NM_NV_MESSAGE      As String = "Reports_NettingSetMessage"         'What the view shows, or why it shows nothing
        Public Const NM_NV_ADDON        As String = "Reports_NettingSetAddOn"           'NV_CLASSES x add-on, share
        Public Const NM_NV_CAP          As String = "Reports_NettingSetCap"             'NV_CAP_ROWS x amount
        Public Const NM_NV_PREVIOUS     As String = "Reports_NettingSetPrevious"        'NV_PERIODS x date, EAD, RC, PFE
        Public Const NM_NV_PREVIOUS_NOTE As String = "Reports_NettingSetPreviousNote"   'Source, or no earlier period
        Public Const NM_NV_CALCULATION  As String = "Reports_NettingSetCalculation"     'NV_STEPS x amount, engine, difference
        Public Const NM_NV_BAND         As String = "Reports_NettingSetBand"            'The difference from the engine's output
        Public Const NM_NV_COUNTERPARTIES As String = "Lists_NSCounterparties"          'The drop-down of the counterparty
        Public Const NM_NV_NETTINGSETS  As String = "Lists_NSNettingSets"               'The drop-down of the netting set
        Public Const NV_STATUS_CELL     As String = "AZ8"                               'The status formula, as on the Limits view
        Public Const NV_CLASSES         As Long = 6         'Asset classes of the add-on table: IR, FX, CR, EQ, CO, OT
        Public Const NV_CAP_ROWS        As Long = 6         'Rows of the margin and cap table
        Public Const NV_PERIODS         As Long = 5         'Earlier periods listed, the latest first
        Public Const NV_STEPS           As Long = 6         'Steps of the exposure calculation: RC, add-on, multiplier, PFE, alpha, EAD
        Public Const NV_RESULTS_ROWS    As Long = 10010     'Rows of Results the helper on Lists covers, from the first row
        Public Const NV_HISTORY_ROWS    As Long = 50000     'Rows of ResultsHistory the view reads
        Public Const NV_NO_COUNTERPARTY As String = "(no counterparty)"    'The counterparty of a netting set that has none
        Public Const LIMIT_NONE     As Long = 0     'A counterparty's limit: blank, there is none
        Public Const LIMIT_VALID    As Long = 1     'A number from 0 up
        Public Const LIMIT_BAD      As Long = 2     'Entered, but not a number from 0 up: CP-LIMIT on Checks
        Public Const LM_FIG_ROWS    As Long = 0     'LimitsFigures: the rows of Limits, LM_NCOLS wide
        Public Const LM_FIG_COUNTS  As Long = 1     'The numbers of the summary, LM_SUMMARY_ITEMS
        Public Const LM_FIG_AMOUNTS As Long = 2     'The amounts of the summary, LM_SUMMARY_ITEMS
        Public Const LM_FIG_ROWCOUNT As Long = 3    'Rows of LM_FIG_ROWS filled
        Public Const LM_FIG_SETS    As Long = 4     'Netting sets counted

'------------------------------------------------------------------------------
' RECONCILIATION
'------------------------------------------------------------------------------
    'The Reconciliation sheet has one row per netting set and measure, in
    'the layout of the other output sheets (headers at NM_RECON_HEADER), its
    'summary in RECON_INFO_CELL and a status formula in RECON_STATUS_CELL.
    'The hidden name RECON_INPUTS_NAME holds the fingerprint of the bank
    'figures and inputs it was made from; it is empty when there is none.
        Public Const RECON_INPUTS_NAME   As String = "SACCR_ReconInputs"    'Empty when no reconciliation exists
        Public Const RECON_FILTER_LAST_ROW As Long = 100000   'Last row of the AutoFilter the template gives a reconciliation sheet (#720)
        Public Const RECON_INFO_CELL     As String = "C4"                   'Reconciliation: summary line
        Public Const RECON_STATUS_CELL   As String = "C5"                   'Reconciliation: status formula
    'Above the table, the summary tiles: shapes linked to helper formulas in
    'hidden columns, the cells of a workbook name per sheet (#720). The
    'helpers read the table and RECON_INFO_CELL, not the status formula.
        Public Const NM_RECON_TILES      As String = "Reconciliation_Tiles"         'Reconciliation: tile helper cells
        Public Const NM_TRECON_TILES     As String = "TradeReconciliation_Tiles"    'TradeReconciliation: tile helper cells
    'SH_RECON_SUMMARY sums up both sheets per measure: its formulas, in
    'RECON_SUMMARY_FIGURES, read their tables and the tile helper R1 of each.
        Public Const RECON_SUMMARY_FIGURES As String = "D8:L32"             'ReconSummary: the formulas of both blocks
    'TradeReconciliation has the same layout, with its own hidden name,
    'and holds the trade's netting set and asset class in the two regime
    'columns (TRC_NS, TRC_AC); trades carry the regime of their netting set.
        Public Const TRADE_RECON_INPUTS_NAME As String = "SACCR_TradeReconInputs"    'Empty when none exists
    'The hidden name RUN_OUTPUTS_NAME holds the fingerprint of what the
    'evidence report exports from the output sheets, taken when a run
    'completes; an output cell edited after the run no longer matches it.
        Public Const RUN_OUTPUTS_NAME As String = "SACCR_RunOutputs"    'Empty when no run completed
    'RUN_DASHBOARD_NAME holds the fingerprint of the Dashboard's data table,
    'taken with it; the formatted report refuses a Dashboard changed after
    'the run (#259).
        Public Const RUN_DASHBOARD_NAME As String = "SACCR_RunDashboard"    'Empty when no run completed
        Public Const TRC_NS         As Long = 3     'TradeReconciliation: NettingSetID on TradeCalc
        Public Const TRC_AC         As Long = 4     'TradeReconciliation: asset class on TradeCalc
    'TradeReconciliation has one column more, after the Note: the leg's
    'Economic trade ID on Trades, blank for a whole trade, so that legs
    'can be grouped as the bank groups its trades.
        Public Const TRC_ECON       As Long = 13    'TradeReconciliation: Economic trade ID on Trades
        Public Const TRC_NCOLS      As Long = 13    'TradeReconciliation: number of columns
        Public Const RC_ID          As Long = 1     'NettingSetID
        Public Const RC_BANKROW     As Long = 2     'Row on BankNettingSets; blank when not in the bank file
        Public Const RC_BANKREGIME  As Long = 3     'Regime given by the bank
        Public Const RC_CALCREGIME  As Long = 4     'Regime on Results
        Public Const RC_CALCSTATUS  As Long = 5     'Status on Results
        Public Const RC_MEASURE     As Long = 6     'EAD, RC, PFE, ...
        Public Const RC_BANK        As Long = 7     'Bank figure, scaled to units
        Public Const RC_CALC        As Long = 8     'Results figure
        Public Const RC_DIFF        As Long = 9     'Calculator minus bank
        Public Const RC_REL         As Long = 10    'Difference over the absolute bank figure
        Public Const RC_RESULT      As Long = 11    'One of the RES_ labels
        Public Const RC_NOTE        As Long = 12    'Why, for every result other than MATCH and DIFFERENCE
        Public Const RC_NCOLS       As Long = 12    'Number of columns
    'Result of each Reconciliation row.
        Public Const RES_MATCH      As String = "MATCH"                    'Within a tolerance
        Public Const RES_DIFF       As String = "DIFFERENCE"               'Outside both tolerances
        Public Const RES_MISSING    As String = "MISSING IN CALCULATOR"    'Bank ID not on Results or TradeCalc
        Public Const RES_NOTINBANK  As String = "NOT IN BANK FILE"         'Results netting set or TradeCalc leg not in the bank file
        Public Const RES_DUPLICATE  As String = "DUPLICATE"                'Bank ID, or Trade ID on TradeCalc, listed more than once
        Public Const RES_REGIME     As String = "REGIME MISMATCH"          'Bank and Results regimes differ
        Public Const RES_WITHHELD   As String = "WITHHELD"                 'Results status is not VALID
        Public Const RES_INVALID    As String = "INVALID INPUT"            'Bank row or figure not usable
        Public Const RES_EXCLUDED   As String = "EXCLUDED"                 'Trade excluded by the calculator
        Public Const RES_NA         As String = "NOT APPLICABLE"           'No calculator figure for this trade

'------------------------------------------------------------------------------
' ASSET CLASSES
'------------------------------------------------------------------------------
    'Internal asset-class numbers, used as array indexes. OT (other risks)
    'exists only under CRR Art. 277(1)(f) and Art. 280f.
        Public Const AC_IR      As Long = 1    'Interest rate
        Public Const AC_FX      As Long = 2    'Foreign exchange
        Public Const AC_CR      As Long = 3    'Credit
        Public Const AC_EQ      As Long = 4    'Equity
        Public Const AC_CO      As Long = 5    'Commodity
        Public Const AC_OT      As Long = 6    'Other risks, CRR only
        Public Const AC_COUNT   As Long = 6    'Number of asset classes

'------------------------------------------------------------------------------
' FX QUOTE ORDER
'------------------------------------------------------------------------------
    'Market quote order of currency pairs (#40). Of two currencies, the one
    'listed earlier is the base: EUR/USD, GBP/USD, USD/JPY, EUR/CHF. A
    'currency not listed comes after every listed one (USD/SEK), and of two
    'unlisted currencies the first in alphabetical order is the base
    '(NOK/SEK). An FX option must be entered in this order, so its price
    'and strike are always quoted the same way (CRE52.59 FAQ1).
        Public Const FX_QUOTE_ORDER   As String = "EUR GBP AUD NZD USD CAD CHF JPY"

'------------------------------------------------------------------------------
' ERROR NUMBERS
'------------------------------------------------------------------------------
    'Errors raised by the workbook macros, in the project range
    'vbObjectError + 2048 to + 4095. The regression harness uses its own
    'numbers + 2060 and + 2061.
        Public Const ERR_RUN_ACTIVE       As Long = vbObjectError + 2049    'An operation is already running
        Public Const ERR_CLEANUP_FAILED   As Long = vbObjectError + 2050    'Excel settings were not restored
        Public Const ERR_INJECTED_FAULT   As Long = vbObjectError + 2051    'Test seam: injected failure
        Public Const ERR_TEST_SETUP       As Long = vbObjectError + 2052    'Test runner: workbook not set up
        Public Const ERR_CHECKS_WRITE     As Long = vbObjectError + 2053    'Checks sheet could not be written
        Public Const ERR_PARAMS_LAYOUT    As Long = vbObjectError + 2054    'A Params, BankNettingSets or BankTrades name missing or broken
        Public Const ERR_FORMULA_DOMAIN   As Long = vbObjectError + 2055    'SACCR_* function rejected engine inputs
        Public Const ERR_RECALC_PENDING   As Long = vbObjectError + 2056    'Inputs not recalculated before a run
        Public Const ERR_EXPORT_WRITE     As Long = vbObjectError + 2057    'Export file read-only or not written whole
        Public Const ERR_OUTPUT_LAYOUT    As Long = vbObjectError + 2058    'Output, NettingSets or Trades table header name missing
        Public Const ERR_CSV_READ         As Long = vbObjectError + 2059    'CSV file missing or unreadable, or kind, file or column not in the contract
        Public Const ERR_STAGING_WRITE    As Long = vbObjectError + 2062    'Staging sheet missing or not written as read
        Public Const ERR_PARAMS_WRITE     As Long = vbObjectError + 2063    'Params not written as read (#357)
        Public Const ERR_REPORT_VALUE     As Long = vbObjectError + 2064    'A value the run report cannot show (#259)

'------------------------------------------------------------------------------
' SEVERITY LABELS
'------------------------------------------------------------------------------
    'Severity written in the first column of the Checks sheet.
        Public Const SEV_ERROR   As String = "ERROR"      'Input rejected or run stopped
        Public Const SEV_WARN    As String = "WARNING"    'Input accepted with an assumption
        Public Const SEV_INFO    As String = "INFO"       'Information only

'------------------------------------------------------------------------------
' CHECKS ORIGINS
'------------------------------------------------------------------------------
    'What wrote a line of the Checks sheet, in its Origin column (#209).
        Public Const ORIGIN_RUN      As String = "RUN"       'A run or a validation of the inputs
        Public Const ORIGIN_IMPORT   As String = "IMPORT"    'A validation of the staging sheets

' Stable diagnostics (#81). Never reuse retired values. See docs/DIAGNOSTICS.md.
        Public Const CSV_ALLOWED As String = "CSV-ALLOWED"    'active
        Public Const CSV_BLANK_RECORD As String = "CSV-BLANK-RECORD"    'active
        Public Const CSV_CONTEXT_CURRENCY As String = "CSV-CONTEXT-CURRENCY"    'active
        Public Const CSV_CONTEXT_EXPIRED As String = "CSV-CONTEXT-EXPIRED"    'active
        Public Const CSV_CONTEXT_FACTOR As String = "CSV-CONTEXT-FACTOR"    'active
        Public Const CSV_CONTEXT_FX_NOTIONAL As String = "CSV-CONTEXT-FX-NOTIONAL"    'active
        Public Const CSV_CONTEXT_MATURED As String = "CSV-CONTEXT-MATURED"    'active
        Public Const CSV_CONTEXT_PAIR As String = "CSV-CONTEXT-PAIR"    'active
        Public Const STAGING_PARAMS_CODE As String = "CSV-CONTEXT-PARAMS"    'active
        Public Const CSV_CONTEXT_REGIME As String = "CSV-CONTEXT-REGIME"    'active
        Public Const CSV_CONTEXT_RESET As String = "CSV-CONTEXT-RESET"    'active
        Public Const CSV_OTHER_DELIMITER As String = "CSV-DELIMITER"    'active
        Public Const CSV_DUPLICATE_KEY As String = "CSV-DUPLICATE-KEY"    'active
        Public Const CSV_ECON_ASSET_CLASS As String = "CSV-ECON-ASSET-CLASS"    'active
        Public Const CSV_ECON_MTM_LEG As String = "CSV-ECON-MTM-LEG"    'active
        Public Const CSV_ECON_MTM_VALUE As String = "CSV-ECON-MTM-VALUE"    'active
        Public Const CSV_ECON_NS As String = "CSV-ECON-NETTING-SET"    'active
        Public Const CSV_ECON_SETTLEMENT As String = "CSV-ECON-SETTLEMENT"    'active
        Public Const CSV_EMPTY As String = "CSV-EMPTY"    'active
        Public Const CSV_ENCODING As String = "CSV-ENCODING"    'active
        Public Const CSV_FIELD_COUNT As String = "CSV-FIELD-COUNT"    'active
        Public Const CSV_FORMULA As String = "CSV-FORMULA"    'active
        Public Const CSV_HEADER_DUPLICATE As String = "CSV-HEADER-DUPLICATE"    'active
        Public Const CSV_HEADER_MISSING As String = "CSV-HEADER-MISSING"    'active
        Public Const CSV_HEADER_UNKNOWN As String = "CSV-HEADER-UNKNOWN"    'active
        Public Const CSV_LENGTH As String = "CSV-LENGTH"    'active
        Public Const CSV_NS_UNKNOWN As String = "CSV-NETTING-SET-UNKNOWN"    'active
        Public Const CSV_RANGE As String = "CSV-RANGE"    'active
        Public Const CSV_REQUIRED As String = "CSV-REQUIRED"    'active
        Public Const CSV_RESERVED_KEY As String = "CSV-RESERVED-KEY"    'active
        Public Const CSV_ROW_RULE As String = "CSV-ROW-RULE"    'active
        Public Const CSV_SYNTAX As String = "CSV-SYNTAX"    'active
        Public Const CSV_TOO_LARGE As String = "CSV-TOO-LARGE"    'active
        Public Const CSV_TOO_MANY_RECORDS As String = "CSV-TOO-MANY-RECORDS"    'active
        Public Const CSV_TYPE As String = "CSV-TYPE"    'active
        Public Const DIAG_C34_CODE_MISSING As String = "C34-CODE-MISSING"    'active
        Public Const DIAG_C34_INV_FIRM As String = "C34-INVESTMENT-FIRM"    'active
        Public Const DIAG_C34_SECTOR As String = "C34-SECTOR"    'active
        Public Const DIAG_C34_UNRANKED As String = "C34-UNRANKED"    'active
        Public Const DIAG_CP_CATEGORY As String = "CP-CATEGORY"    'active
        Public Const DIAG_CP_COUNTRY As String = "CP-COUNTRY"    'active
        Public Const DIAG_CP_DUP_ID As String = "CP-ID-DUPLICATE"    'active
        Public Const DIAG_CP_ID As String = "CP-ID"    'active
        Public Const DIAG_CP_INTRAGROUP As String = "CP-INTRAGROUP"    'active
        Public Const DIAG_CP_INV_FIRM As String = "CP-INVESTMENT-FIRM"    'active
        Public Const DIAG_CP_LEI As String = "CP-LEI"    'active
        Public Const DIAG_CP_LEI_REQUIRED As String = "CP-LEI-REQUIRED"    'active
        Public Const DIAG_CP_LIMIT As String = "CP-LIMIT"    'active
        Public Const DIAG_CP_NAME As String = "CP-NAME"    'active
        Public Const DIAG_CP_NO_NS As String = "CP-NO-NETTING-SET"    'active
        Public Const DIAG_LIMIT_BREACH As String = "LIMIT-BREACH"    'active
        Public Const DIAG_LIMIT_EARLY As String = "LIMIT-EARLY-WARNING"    'active
        Public Const DIAG_LIMIT_ESCALATION As String = "LIMIT-ESCALATION"    'active
        Public Const DIAG_LIMIT_ZERO As String = "LIMIT-ZERO"    'active
        Public Const DIAG_ECON_ASSET_CLASS As String = "ECON-ASSET-CLASS"    'active
        Public Const DIAG_ECON_ID As String = "ECON-ID"    'active
        Public Const DIAG_ECON_MTM_COUNT As String = "ECON-MTM-COUNT"    'active
        Public Const DIAG_ECON_MTM_FLAG As String = "ECON-MTM-FLAG"    'active
        Public Const DIAG_ECON_MTM_VALUE As String = "ECON-MTM-VALUE"    'active
        Public Const DIAG_ECON_NETTING_SET As String = "ECON-NETTING-SET"    'active
        Public Const DIAG_ECON_RESET As String = "ECON-RESET"    'active
        Public Const DIAG_ECON_SETTLEMENT As String = "ECON-SETTLEMENT"    'active
        Public Const DIAG_ECON_WHOLE_MTM As String = "ECON-WHOLE-MTM"    'active
        Public Const DIAG_FX_DUP As String = "FX-DUP"    'active
        Public Const DIAG_FX_DUP_SAME As String = "FX-DUP-SAME"    'active
        Public Const DIAG_FX_RATE As String = "FX-RATE"    'active
        Public Const DIAG_FX_REPORTING_RATE As String = "FX-REPORTING-RATE"    'active
        Public Const DIAG_FX_TABLE As String = "FX-TABLE"    'active
        Public Const DIAG_IMPORT_SUMMARY As String = "IMPORT-SUMMARY"    'active
        Public Const DIAG_LAYOUT_DATE_SYSTEM As String = "LAYOUT-DATE-SYSTEM"    'active
        Public Const DIAG_LAYOUT_HEADER As String = "LAYOUT-HEADER"    'active
        Public Const DIAG_LAYOUT_HEADER_NAME As String = "LAYOUT-HEADER-NAME"    'active
        Public Const DIAG_LAYOUT_PARAM_NAME As String = "LAYOUT-PARAM-NAME"    'active
        Public Const DIAG_LAYOUT_PARAM_POSITION As String = "LAYOUT-PARAM-POSITION"    'active
        Public Const DIAG_LAYOUT_PARAM_ROW As String = "LAYOUT-PARAM-ROW"    'active
        Public Const DIAG_LAYOUT_SHEET As String = "LAYOUT-SHEET"    'active
        Public Const DIAG_NS_ALPHA As String = "NS-ALPHA"    'active
        Public Const DIAG_NS_CCP_FLAG_REQUIRED As String = "NS-CCP-FLAG-REQUIRED"    'active
        Public Const DIAG_NS_CCP_UNMARGINED As String = "NS-CCP-UNMARGINED"    'active
        Public Const DIAG_NS_CLEARING_UNMARGINED As String = "NS-CLEARING-UNMARGINED"    'active
        Public Const DIAG_NS_CODE As String = "NS-CODE"    'active
        Public Const DIAG_NS_CPTY_UNKNOWN As String = "NS-COUNTERPARTY-UNKNOWN"    'active
        Public Const DIAG_NS_DUP_ID As String = "NS-DUP-ID"    'active
        Public Const DIAG_NS_EMPTY As String = "NS-EMPTY"    'active
        Public Const DIAG_NS_FLAG As String = "NS-FLAG"    'active
        Public Const DIAG_NS_ID_MISSING As String = "NS-ID-MISSING"    'active
        Public Const DIAG_NS_ID_RESERVED As String = "NS-ID-RESERVED"    'active
        Public Const DIAG_NS_INPUT_INCOMPLETE As String = "NS-INPUT-INCOMPLETE"    'active
        Public Const DIAG_NS_IR_OFFSET As String = "NS-IR-OFFSET"    'active
        Public Const DIAG_NS_LARGE As String = "NS-LARGE"    'active
        Public Const DIAG_NS_MARGIN_MULTIPLE As String = "NS-MARGIN-MULTIPLE"    'active
        Public Const DIAG_NS_MARGIN_SHARED As String = "NS-MARGIN-SHARED"    'active
        Public Const DIAG_NS_MPOR As String = "NS-MPOR"    'active
        Public Const DIAG_NS_MPOR_FLOOR As String = "NS-MPOR-FLOOR"    'active
        Public Const DIAG_NS_MPOR_INFO As String = "NS-MPOR-INFO"    'active
        Public Const DIAG_NS_MTA As String = "NS-MTA"    'active
        Public Const DIAG_NS_MULTILEVEL As String = "NS-MULTILEVEL"    'active
        Public Const DIAG_NS_NO_TRADES As String = "NS-NO-TRADES"    'active
        Public Const DIAG_NS_NONE_VALID As String = "NS-NONE-VALID"    'active
        Public Const DIAG_NS_NUMBER As String = "NS-NUMBER"    'active
        Public Const DIAG_NS_ONEWAY As String = "NS-ONEWAY"    'active
        Public Const DIAG_NS_QCCP_ROLE As String = "NS-QCCP-ROLE"    'active
        Public Const DIAG_NS_REGIME As String = "NS-REGIME"    'active
        Public Const DIAG_NS_REMARGIN As String = "NS-REMARGIN"    'active
        Public Const DIAG_NS_REMARGIN_FLOOR As String = "NS-REMARGIN-FLOOR"    'active
        Public Const DIAG_NS_RETAINS_ROLE As String = "NS-RETAINS-ROLE"    'active
        Public Const DIAG_NS_RETAINS_UNMARGINED As String = "NS-RETAINS-UNMARGINED"    'active
        Public Const DIAG_NS_STM_MARGINED As String = "NS-STM-MARGINED"    'active
        Public Const DIAG_NS_TH As String = "NS-TH"    'active
        Public Const DIAG_NS_TRADE_INCOMPLETE As String = "NS-TRADE-INCOMPLETE"    'active
        Public Const DIAG_NS_VM_POSTED As String = "NS-VM-POSTED"    'active
        Public Const DIAG_NS_VM_RECEIVED As String = "NS-VM-RECEIVED"    'active
        Public Const DIAG_PRM_ALPHA As String = "PRM-ALPHA"    'active
        Public Const DIAG_PRM_ASOF As String = "PRM-ASOF"    'active
        Public Const DIAG_PRM_BOOLEAN As String = "PRM-BOOLEAN"    'active
        Public Const DIAG_PRM_CALENDAR As String = "PRM-CALENDAR"    'active
        Public Const DIAG_PRM_CURRENCY As String = "PRM-CURRENCY"    'active
        Public Const DIAG_PRM_CURRENCY_MISSING As String = "PRM-CURRENCY-MISSING"    'active
        Public Const DIAG_PRM_DAYCOUNT As String = "PRM-DAYCOUNT"    'active
        Public Const DIAG_PRM_DEFAULT As String = "PRM-DEFAULT"    'active
        Public Const DIAG_PRM_DUP As String = "PRM-DUP"    'active
        Public Const DIAG_PRM_DUP_SAME As String = "PRM-DUP-SAME"    'active
        Public Const DIAG_PRM_HOLIDAY As String = "PRM-HOLIDAY"    'active
        Public Const DIAG_PRM_IR_CORRELATION As String = "PRM-IR-CORRELATION"    'active
        Public Const DIAG_PRM_LIMITS As String = "PRM-LIMITS"    'active
        Public Const DIAG_PRM_WEEKEND As String = "PRM-WEEKEND"    'active
        Public Const DIAG_PRM_NAME As String = "PRM-NAME"    'active
        Public Const DIAG_PRM_NUMBER As String = "PRM-NUMBER"    'active
        Public Const DIAG_PRM_RANGE As String = "PRM-RANGE"    'active
        Public Const DIAG_PRM_READ As String = "PRM-READ"    'active
        Public Const DIAG_PRM_REGIME As String = "PRM-REGIME"    'active
        Public Const DIAG_PRM_REGIME_DEFAULT As String = "PRM-REGIME-DEFAULT"    'active
        Public Const DIAG_REF_SUMMARY As String = "REF-SUMMARY"    'active
        Public Const DIAG_RUN_CLEAN As String = "RUN-CLEAN"    'active
        Public Const DIAG_RUN_ERROR As String = "RUN-ERROR"    'active
        Public Const DIAG_RUN_TOTAL As String = "RUN-TOTAL"    'active
        Public Const DIAG_RUN_WHATIF As String = "RUN-WHATIF"    'active
        Public Const DIAG_SF_DUP As String = "SF-DUP"    'active
        Public Const DIAG_SF_DUP_SAME As String = "SF-DUP-SAME"    'active
        Public Const DIAG_SF_EMPTY As String = "SF-EMPTY"    'active
        Public Const DIAG_SF_NUMBER As String = "SF-NUMBER"    'active
        Public Const DIAG_SF_RANGE As String = "SF-RANGE"    'active
        Public Const DIAG_SF_TABLE As String = "SF-TABLE"    'active
        Public Const DIAG_TABLE_GAP As String = "TABLE-GAP"    'active
        Public Const DIAG_TABLE_KEY As String = "TABLE-KEY"    'active
        Public Const DIAG_TR_ASSET_CLASS As String = "TR-ASSET-CLASS"    'active
        Public Const DIAG_TR_BASIS_LABEL As String = "TR-BASIS-LABEL"    'active
        Public Const DIAG_TR_CDO_CLASS As String = "TR-CDO-CLASS"    'active
        Public Const DIAG_TR_CDO_POINTS As String = "TR-CDO-POINTS"    'active
        Public Const DIAG_TR_CDO_RANGE As String = "TR-CDO-RANGE"    'active
        Public Const DIAG_TR_COMMODITY_GROUP As String = "TR-COMMODITY-GROUP"    'active
        Public Const DIAG_TR_DATE As String = "TR-DATE"    'active
        Public Const DIAG_TR_DATE_ORDER As String = "TR-DATE-ORDER"    'active
        Public Const DIAG_TR_DIRECTION As String = "TR-DIRECTION"    'active
        Public Const DIAG_TR_DUP_ID As String = "TR-DUP-ID"    'active
        Public Const DIAG_TR_EMPTY As String = "TR-EMPTY"    'active
        Public Const DIAG_TR_EXPIRED As String = "TR-EXPIRED"    'active
        Public Const DIAG_TR_EXPIRY_MATURITY As String = "TR-EXPIRY-MATURITY"    'active
        Public Const DIAG_TR_EXPIRY_MISSING As String = "TR-EXPIRY-MISSING"    'active
        Public Const DIAG_TR_FACTOR As String = "TR-FACTOR"    'active
        Public Const DIAG_TR_FACTOR_REGIME As String = "TR-FACTOR-REGIME"    'active
        Public Const DIAG_TR_FX_NOTIONAL As String = "TR-FX-NOTIONAL"    'active
        Public Const DIAG_TR_FX_PAIR As String = "TR-FX-PAIR"    'active
        Public Const DIAG_TR_FX_PAIR_RATE As String = "TR-FX-PAIR-RATE"    'active
        Public Const DIAG_TR_FX_QUOTE As String = "TR-FX-QUOTE"    'active
        Public Const DIAG_TR_ID_MISSING As String = "TR-ID-MISSING"    'active
        Public Const DIAG_TR_INSTRUMENT As String = "TR-INSTRUMENT"    'active
        Public Const DIAG_TR_IR_CURRENCY As String = "TR-IR-CURRENCY"    'active
        Public Const DIAG_TR_LABEL_CHAR As String = "TR-LABEL-CHAR"    'active
        Public Const DIAG_TR_LAMBDA_IGNORED As String = "TR-LAMBDA-IGNORED"    'active
        Public Const DIAG_TR_LAMBDA_NUMBER As String = "TR-LAMBDA-NUMBER"    'active
        Public Const DIAG_TR_MATURED As String = "TR-MATURED"    'active
        Public Const DIAG_TR_MATURITY_MISSING As String = "TR-MATURITY-MISSING"    'active
        Public Const DIAG_TR_MTM_CURRENCY As String = "TR-MTM-CURRENCY"    'active
        Public Const DIAG_TR_MTM_MISSING As String = "TR-MTM-MISSING"    'active
        Public Const DIAG_TR_MTM_NUMBER As String = "TR-MTM-NUMBER"    'active
        Public Const DIAG_TR_NATURE As String = "TR-NATURE"    'active
        Public Const DIAG_TR_NETTING_SET As String = "TR-NETTING-SET"    'active
        Public Const DIAG_TR_NOTIONAL_CURRENCY As String = "TR-NOTIONAL-CURRENCY"    'active
        Public Const DIAG_TR_NOTIONAL_MISSING As String = "TR-NOTIONAL-MISSING"    'active
        Public Const DIAG_TR_NOTIONAL_NEGATIVE As String = "TR-NOTIONAL-NEGATIVE"    'active
        Public Const DIAG_TR_NOTIONAL_NUMBER As String = "TR-NOTIONAL-NUMBER"    'active
        Public Const DIAG_TR_OPTION_INPUTS As String = "TR-OPTION-INPUTS"    'active
        Public Const DIAG_TR_OPTION_TYPE As String = "TR-OPTION-TYPE"    'active
        Public Const DIAG_TR_OTHER_REGIME As String = "TR-OTHER-REGIME"    'active
        Public Const DIAG_TR_REFERENCE_CHAR As String = "TR-REFERENCE-CHAR"    'active
        Public Const DIAG_TR_REFERENCE_CONFLICT As String = "TR-REFERENCE-CONFLICT"    'active
        Public Const DIAG_TR_REFERENCE_MISSING As String = "TR-REFERENCE-MISSING"    'active
        Public Const DIAG_TR_RESET_MATURITY As String = "TR-RESET-MATURITY"    'active
        Public Const DIAG_TR_RESET_MISSING As String = "TR-RESET-MISSING"    'active
        Public Const DIAG_TR_RESET_NONSTM As String = "TR-RESET-NONSTM"    'active
        Public Const DIAG_TR_RESET_PAST As String = "TR-RESET-PAST"    'active
        Public Const DIAG_TR_SETTLEMENT As String = "TR-SETTLEMENT"    'active
        Public Const DIAG_TR_SHIFTED_PRICE As String = "TR-SHIFTED-PRICE"    'active
        Public Const DIAG_TR_START_REQUIRED As String = "TR-START-REQUIRED"    'active
        Public Const DIAG_TR_TEXT As String = "TR-TEXT"    'active
        Public Const DIAG_TR_VOL_LABEL As String = "TR-VOL-LABEL"    'active
        Public Const DIAG_TR_VOLATILITY As String = "TR-VOLATILITY"    'active
