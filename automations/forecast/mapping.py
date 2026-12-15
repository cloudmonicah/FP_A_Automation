"""
Monthly Forecast routing configuration.

The baseline workbook names intentionally use "_Aug Forecast.xlsx".
The forecast service resolves the baseline name to the selected forecast month.

Each route links:
1. Consolidated FY27 Tableau worksheet
2. Forecast Excel workbook/sheet
3. Individual Tableau workbook/worksheet used for validation

Routes with validation_status="needs_filter" have a confirmed individual Tableau
workbook/worksheet, but require a department/subdepartment filter in addition to
the company filter. The validation service should not mark these PASS until that
filter is implemented.

Routes with validation_status="pending" remain valid population routes but the
individual Tableau validation target still needs to be confirmed.
"""

from shared.settings import workbook_path

FORECAST_ROUTES = [
    # ---------------- OPEX ----------------
    {
        "tableau_worksheet": "CBL Service Delivery",
        "workbook": "FY27 OPEX Service Delivery_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Service Delivery.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Legal",
        "workbook": "FY27 OPEX Legal_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Legal.twb",
        "individual_tableau_worksheet": "ALIV Monthly Forecast ",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Legal",
        "workbook": "FY27 OPEX Legal_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Legal.twb",
        "individual_tableau_worksheet": "CBL Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Board Expenses",
        "workbook": "FY27 Legal BOARD EXPENSES_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "OPEX _Board Expenses.twb",
        "individual_tableau_worksheet": "CBL & ALIV Board Expenses - Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Board Expenses",
        "workbook": "FY27 Legal BOARD EXPENSES_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "OPEX _Board Expenses.twb",
        "individual_tableau_worksheet": "CBL & ALIV Board Expenses - Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Information Technology",
        "workbook": "FY27 OPEX Information Technology_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Information Technology.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Information Technology",
        "workbook": "FY27 OPEX Information Technology_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Information Technology.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Human Resources",
        "workbook": "FY27 OPEX Human Resources_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Human Resources.twb",
        "individual_tableau_worksheet": "ALIV Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Human Resources",
        "workbook": "FY27 OPEX Human Resources_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Human Resources.twb",
        "individual_tableau_worksheet": "CBL Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Tech Ops - Engineering",
        "workbook": "FY27 OPEX Engineering & Technology_Aug Forecast.xlsx",
        "excel_sheet": "Tech Ops - ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Engineering.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast by Sup Department",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Technical Operations subdepartment",
    },
    {
        "tableau_worksheet": "CBL Tech Ops - Engineering",
        "workbook": "FY27 OPEX Engineering & Technology_Aug Forecast.xlsx",
        "excel_sheet": "Tech Ops - CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Engineering.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast by Sup Department",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Technical Operations subdepartment",
    },
    {
        "tableau_worksheet": "ALIV Facilities - Engineering",
        "workbook": "FY27 OPEX Engineering & Technology_Aug Forecast.xlsx",
        "excel_sheet": "Facilities - ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Group Premises & Facilities_ALL Departments.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Facilities - Engineering",
        "workbook": "FY27 OPEX Engineering & Technology_Aug Forecast.xlsx",
        "excel_sheet": "Facilities- CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Group Premises & Facilities_ALL Departments.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Customer Experience & Contact Center",
        "workbook": "FY27 OPEX Customer Experience & Contact Center_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Customer Experience & Contact Center.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Customer Experience & Contact Center",
        "workbook": "FY27 OPEX Customer Experience & Contact Center_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Customer Experience & Contact Center.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Consumer Sales",
        "workbook": "FY27 OPEX Consumer Sales_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Consumer Sales.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Consumer Sales",
        "workbook": "FY27 OPEX Consumer Sales_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Consumer Sales.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    # Consumer Marketing & Product Development shares one group forecast sheet.
    {
        "tableau_worksheet": "CBL COMM & PROD.",
        "workbook": "FY27 OPEX Consumer Marketing & Product Development_Aug Forecast.xlsx",
        "excel_sheet": "COMM & PROD - CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Consumer Marketing & Product Development.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast by Subdepartment",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Product Development / COMM & PROD subdepartment",
    },
    {
        "tableau_worksheet": "ALIV COMM & PROD",
        "workbook": "FY27 OPEX Consumer Marketing & Product Development_Aug Forecast.xlsx",
        "excel_sheet": "COMM & PROD - ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Consumer Marketing & Product Development.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast by Subdepartment",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Product Development / COMM & PROD subdepartment",
    },
    {
        "tableau_worksheet": "CBL MARKETING",
        "workbook": "FY27 OPEX Consumer Marketing & Product Development_Aug Forecast.xlsx",
        "excel_sheet": "Marketing - CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Consumer Marketing & Product Development.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast by Subdepartment",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Marketing subdepartment",
    },
    # Same sheet as the "MEDIA (MARKETING)" route below (FY27 OPEX Media (MARKETING)),
    # which already fills it. This one looks for "OPEX Media (MARKETING)_<Mon> Forecast.xlsx" (no FY27).
    # {
    #     "tableau_worksheet": "Media (MARKETING)",
    #     "workbook": "OPEX Media (MARKETING)_Sep Forecast.xlsx",
    #     "excel_sheet": "Media (MARKETING)",
    #     "individual_tableau_folder": workbook_path("OPEX"),
    #     "category": "OPEX",
    #     "individual_tableau_workbook": "Consumer Marketing & Product Development.twb",
    #     "individual_tableau_worksheet": "",
    #     "company_filter": "CBL",
    #     "validation_status": "needs_filter",
    #     "validation_filter_note": "",
    # },
    {
        "tableau_worksheet": "ALIV MARKETING",
        "workbook": "FY27 OPEX Consumer Marketing & Product Development_Aug Forecast.xlsx",
        "excel_sheet": "Marketing - ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Consumer Marketing & Product Development.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast by Subdepartment",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Marketing subdepartment",
    },
    {
        "tableau_worksheet": "ROAMING",
        "workbook": "FY27 OPEX Consumer Marketing & Product Development_Aug Forecast.xlsx",
        "excel_sheet": "ROAMING",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Consumer Marketing & Product Development.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast by Subdepartment",
        "validation_status": "needs_filter",
        "validation_filter_note": "ROAMING subdepartment; company filter must be confirmed",
    },
    {
        "tableau_worksheet": "ALIV ALIV Business (MARKETING)",
        "workbook": "FY27 OPEX Consumer Marketing & Product Development_Aug Forecast.xlsx",
        "excel_sheet": "Marketing - B2B (ALIV)",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Group Marketing & Sponsorships_ALL Departments.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL ALIV Business (MARKETING)",
        "workbook": "FY27 OPEX Consumer Marketing & Product Development_Aug Forecast.xlsx",
        "excel_sheet": "Marketing - B2B (CBL)",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Group Marketing & Sponsorships_ALL Departments.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Head Office",
        "workbook": "FY27 OPEX CBL Head Office_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "CBL Head Office.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Head Office_John Gomez",
        "workbook": "FY27 OPEX ALIV Head Office_Aug Forecast.xlsx",
        "excel_sheet": "Aliv Head Office",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "ALIV Head Office.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL ALIV Business",
        "workbook": "FY27 OPEX ALIV Business_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "ALIV Business.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV ALIV Business",
        "workbook": "FY27 OPEX ALIV Business_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "ALIV Business.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Financial Services (Excluding Internal Audit)",
        "workbook": "FY27 CBL OPEX Finance_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Finance.twb",
        "individual_tableau_worksheet": "Monthly Forecast Details",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Gen & Admin_Finance",
        "workbook": "FY27 CBL Gen & Admin Finance Opex_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "CBL Gen & Admin_Finance.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Gen & Admin_Finance",
        "workbook": "FY27 Aliv Gen & Admin Finance Opex_Aug Forecast.xlsx",
        "excel_sheet": "ALIV Gen & Admin_Finance",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "ALIV Gen & Admin_Finance.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV INTERNAL AUDIT",
        "workbook": "FY27 OPEX INTERNAL AUDIT_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Finance.twb",
        "individual_tableau_worksheet": "Monthly Forecast Details",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Internal Audit department",
    },
    {
        "tableau_worksheet": "CBL INTERNAL AUDIT",
        "workbook": "FY27 OPEX INTERNAL AUDIT_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Finance.twb",
        "individual_tableau_worksheet": "Monthly Forecast Details",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Internal Audit department",
    },
    {
        "tableau_worksheet": "MEDIA (ALIV BUSINESS)",
        "workbook": "FY27 OPEX Media (ALIV BUSINESS)_Aug Forecast.xlsx",
        "excel_sheet": "FY27 MEDIA OPEX (ALIV BUSINESS)",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Media.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "ALIV BUSINESS / Media",
    },
    {
        "tableau_worksheet": "MEDIA (MARKETING)",
        "workbook": "FY27 OPEX Media (MARKETING)_Aug Forecast.xlsx",
        "excel_sheet": "Media (MARKETING)",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Media.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast",
        "validation_status": "needs_filter",
        "validation_filter_note": "MARKETING / Media; company filter must be confirmed",
    },
    {
        "tableau_worksheet": "ALIV OPERATIONS",
        "workbook": "FY27 OPEX Operations_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Operations.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL OPERATIONS",
        "workbook": "FY27 OPEX Operations_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Operations.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL OUTSIDE PLANT",
        "workbook": "FY27 OPEX OSP Outside Plant_Aug Forecast.xlsx",
        "excel_sheet": "OSP Outside Plant- CBL",
        "individual_tableau_folder": workbook_path("OPEX"),
        "category": "OPEX",
        "individual_tableau_workbook": "Outside Plant.twb",
        "individual_tableau_worksheet": "GROUP Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    # ---------------- SAC ----------------
    {
        "tableau_worksheet": "ALIV MOBILE SAC _FINANCE Monthly Forecast",
        "workbook": "FY27 MOBILE SAC_FINANCE_Aug Forecast.xlsx",
        "excel_sheet": "Mobile SAC_Finance",
        "individual_tableau_folder": workbook_path("SAC"),
        "category": "Other",
        "individual_tableau_workbook": "ALIV SAC_Finance.twb",
        "individual_tableau_worksheet": "ALIV SAC Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
        # The tab shows all ALIV SAC. Finance SAC is the same lines the
        # consolidated "ALIV MOBILE SAC _FINANCE" tab keeps: everything except
        # these Consumer/Corporate handset sub-accounts.
        "individual_exclude": {
            "GL Sub Account Description": [
                "CONSUMER POSTPAID IFRS H/SET DEF AMORT COSTS",
                "CORPORATE POSTPAID ACQUISITION",
                "CORPORATE POSTPAID IFRS H/SET DEF AMORT COSTS",
                "DEVICE REVENUE-CORPORATE POSTPAID ACQUISITION",
                "DEVICE REVENUE-PREPAID ACQUISITION",
                "HANDSET LANDED COST-PRE ACQ",
                "HANDSET PROMOTIONS & DISCOUNTS",
                "HANDSET STAFF COMMISSIONS CONSUMER",
                "HANDSET STAFF COMMISSIONS CORPORATE",
                "IFRS 15-EQUIPMENT REVENUE-CONSUMER",
                "IFRS 15-EQUIPMENT REVENUE-CORPORATE",
                "PREPAID ACQUISITION",
            ]
        },
    },
    {
        "tableau_worksheet": "ALIV CORPORATE SAC Monthly Forecast",
        "workbook": "FY27 MOBILE CORPORATE SAC_Aug Forecast.xlsx",
        "excel_sheet": "Mobile Corporate SAC",
        "individual_tableau_folder": workbook_path("SAC"),
        "category": "Other",
        "individual_tableau_workbook": "ALIV Corporate SAC.twb",
        "individual_tableau_worksheet": "SAC Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV CONSUMER SAC Monthly Forecast",
        "workbook": "FY27 MOBILE CONSUMER SAC_Aug Forecast.xlsx",
        "excel_sheet": "Mobile Consumer SAC",
        "individual_tableau_folder": workbook_path("SAC"),
        "category": "Other",
        "individual_tableau_workbook": "ALIV Consumer SAC.twb",
        "individual_tableau_worksheet": "ALIV SAC Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV  SAC (CONSUMER) COMMISSIONS Monthly Forecast ",
        "workbook": "FY27 MOBILE SAC COMMISSIONS_Aug Forecast.xlsx",
        "excel_sheet": "Aliv SAC Commissions",
        "individual_tableau_folder": workbook_path("SAC"),
        "category": "Other",
        "individual_tableau_workbook": "Cable Bahamas Group_SAC.twb",
        "individual_tableau_worksheet": "ALIV SAC Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
        # The tab shows all ALIV SAC. Commissions is only GL 500105
        # (GL Account Mapping: DEVICE COMMISSIONS).
        "individual_include": {
            "GL Account Mapping": ["DEVICE COMMISSIONS"],
            "GL Sub Account Description": ["HANDSET STAFF COMMISSIONS CONSUMER"],
        },
    },
    # ---------------- REVENUE ----------------
    {
        "tableau_worksheet": "CBL MEDIA REVENUE DETAILS - Monthly Forecast",
        "workbook": "FY27 MEDIA REVENUE_Aug Forecast.xlsx",
        "excel_sheet": "Media Revenue",
        "individual_tableau_folder": workbook_path("Revenue"),
        "category": "Revenue",
        "individual_tableau_workbook": "Cable Bahamas Group_MEDIA REVENUE.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL INTERCOMPANY REVENUE (FINANCE)- Monthly Forecast",
        "workbook": "FY27 INTERCOMPANY REVENUE_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("Revenue"),
        "category": "Revenue",
        "individual_tableau_workbook": "CBL Group Revenue.twb",
        "individual_tableau_worksheet": "CBL MEDIA + INTERCOMPANY Monthly Revenue Forecast_Summary",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Intercompany revenue only",
    },
    {
        "tableau_worksheet": "ALIV Commercial Revenue Details - Monthly Forecast",
        "workbook": "FY27 CORPORATE REVENUE_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("Revenue"),
        "category": "Revenue",
        "individual_tableau_workbook": "Cable Bahamas Group_CORPORATE REVENUE.twb",
        "individual_tableau_worksheet": "ALIV COMMERCIAL REVENUE DETAILS - Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL COMMERCIAL REVENUE DETAILS - Monthly Forecast",
        "workbook": "FY27 CORPORATE REVENUE_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("Revenue"),
        "category": "Revenue",
        "individual_tableau_workbook": "Cable Bahamas Group_CORPORATE REVENUE.twb",
        "individual_tableau_worksheet": "CBL COMMERCIAL REVENUE DETAILS - Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL RESIDENTIAL REVENUE DETAILS - Monthly Forecast Details",
        "workbook": "FY27 CONSUMER REVENUE_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("Revenue"),
        "category": "Revenue",
        "individual_tableau_workbook": "Cable Bahamas Group_CONSUMER REVENUE.twb",
        "individual_tableau_worksheet": "CBL RESIDENTIAL REVENUE DETAILS - Monthly Forecast Details",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV RESIDENTIAL REVENUE DETAILS - Monthly Forecast",
        "workbook": "FY27 CONSUMER REVENUE_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("Revenue"),
        "category": "Revenue",
        "individual_tableau_workbook": "Cable Bahamas Group_CONSUMER REVENUE.twb",
        "individual_tableau_worksheet": "ALIV RESIDENTIAL REVENUE DETAILS - Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
    },
    # Removed Oct 2026: the ALIV Other Revenue tab no longer exists in the
    # consolidated FY Forecast workbook, so this line is not forecast here.
    # {
    #     "tableau_worksheet": "ALIV OTHER REVENUE DETAILS (FINANCE) - Monthly Forecast",
    #     "workbook": "FY27 OTHER REVENUE_Aug Forecast.xlsx",
    #     "excel_sheet": "ALIV",
    #     "individual_tableau_folder": workbook_path("Revenue"),
    #     "category": "Revenue",
    #     "individual_tableau_workbook": "CBL Group Revenue_Finance View.twb",
    #     "individual_tableau_worksheet": "ALIV Monthly Revenue Forecast",
    #     "company_filter": "ALIV",
    #     "validation_status": "needs_filter",
    #     "validation_filter_note": "Other Revenue only",
    # },
    # ---------------- BELOW THE LINE ----------------
    {
        "tableau_worksheet": "CBL Below the Line Details_ Monthly",
        "workbook": "FY27 CBL BELOW THE LINE_Aug Forecast.xlsx",
        "excel_sheet": "Finance - CBL",
        "individual_tableau_folder": workbook_path("Below the Line"),
        "category": "Other",
        "individual_tableau_workbook": "Cable Bahamas Group_Below the Line.twb",
        "individual_tableau_worksheet": "Group Below the Line Details_ Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
        # The tab is one company at a time (saved as CBL): set its Company
        # filter to this sheet's company before reading it.
        "individual_filter_company": True,
    },
    {
        "tableau_worksheet": "ALIV Below the Line Details_ Monthly",
        "workbook": "FY27 ALIV BELOW THE LINE_Aug Forecast.xlsx",
        "excel_sheet": "Finance - ALIV",
        "individual_tableau_folder": workbook_path("Below the Line"),
        "category": "Other",
        "individual_tableau_workbook": "Cable Bahamas Group_Below the Line.twb",
        "individual_tableau_worksheet": "Group Below the Line Details_ Monthly Forecast",
        "company_filter": "ALIV",
        "validation_status": "confirmed",
        # The tab is one company at a time (saved as CBL): set its Company
        # filter to this sheet's company before reading it.
        "individual_filter_company": True,
    },
    # ---------------- DIRECT COST ----------------
    # "FY27 ALIV DIRECT COSTS COMMISSIONS SERVICE FEES" was removed (December
    # 2026): it was a copy of "FY27 ALIV DIRECT COSTS (FINANCE) COMMISSIONS
    # SERVICE FEES" under an older name, and the department deleted that file.
    {
        "tableau_worksheet": "ALIV Direct Cost (CONSUMER SALES) - COMMISSIONS Forecast",
        "workbook": "FY27 ALIV DIRECT COSTS (CONSUMER SALES) COMMISSIONS_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Group Direct Costs_Consumer Product Development.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast ",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Consumer Sales commissions",
    },
    {
        "tableau_worksheet": "ALIV Direct Cost (FINANCE) - COMMISSIONS_SERVICE FEES Forecast",
        "workbook": "FY27 ALIV DIRECT COSTS (FINANCE) COMMISSIONS SERVICE FEES_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Cable Bahamas Group Direct Costs_Finance.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast ",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Finance commissions/service fees; duplicate consolidated source requires workbook-specific handling",
    },
    {
        "tableau_worksheet": "CBL Direct Cost (CORPORATE) - CLOUD_PBX Forecast",
        "workbook": "FY27 CBL DIRECT COSTS PBX SERVICE FEES_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Group_Direct Costs_Aliv Business.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "CLOUD/PBX",
    },
    {
        "tableau_worksheet": "CBL MEDIA CONTENT FEES",
        "workbook": "FY27 CBL DIRECT COSTS MEDIA CONTENT FEES_Aug Forecast.xlsx",
        "excel_sheet": "CBL Media",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "CBL Content Fees_Media.twb",
        "individual_tableau_worksheet": "Monthly Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "CBL Direct Cost - INTERNET BANDWIDTH (ENGINEERING) Forecast",
        "workbook": "FY27 CBL DIRECT COSTS INTERNET BANDWIDTH (ENGINEERING)_Aug Forecast.xlsx",
        "excel_sheet": "CBL BANDWIDTH",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Cable Bahamas Group Direct Costs_Engineering.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast ",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Internet Bandwidth / Engineering",
    },
    {
        "tableau_worksheet": "CBL Direct Cost - INTERNET BANDWIDTH (ALIV BUSINESS) Forecast",
        "workbook": "FY27 CBL DIRECT COSTS INTERNET BANDWIDTH (ALIV BUSINESS)_Aug Forecast.xlsx",
        "excel_sheet": "CBL BANDWIDTH",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Group_Direct Costs_Aliv Business.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Internet Bandwidth / ALIV Business",
    },
    {
        "tableau_worksheet": "CBL Content Forecast Excl Media",
        "workbook": "FY27 CBL DIRECT COSTS CONTENT FEES_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "CBL Content Fees.twb",
        "individual_tableau_worksheet": "CBL Content Fees - Forecast",
        "company_filter": "CBL",
        "validation_status": "confirmed",
    },
    {
        "tableau_worksheet": "ALIV Direct Cost (CONSUMER SOLUTIONS) - ROAMING_INTERCONNECT_OTHER Forecast",
        "workbook": "FY27 CBL & ALIV DIRECT COSTS ROAMING INTERCONNECT OTHER_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Group Direct Costs_Consumer Product Development.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast ",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Roaming / Interconnect / Other",
    },
    {
        "tableau_worksheet": "CBL Direct Cost (CONSUMER SOLUTIONS) - ROAMING_INTERCONNECT_OTHER Forecast",
        "workbook": "FY27 CBL & ALIV DIRECT COSTS ROAMING INTERCONNECT OTHER_Aug Forecast.xlsx",
        "excel_sheet": "CBL",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Group Direct Costs_Consumer Product Development.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast ",
        "company_filter": "CBL",
        "validation_status": "needs_filter",
        "validation_filter_note": "Roaming / Interconnect / Other",
    },
    {
        "tableau_worksheet": "ALIV Direct Cost (CORPORATE) - PUSH TO TALK Forecast",
        "workbook": "FY27 ALIV DIRECT COSTS PUSH TO TALK_Aug Forecast.xlsx",
        "excel_sheet": "ALIV",
        "individual_tableau_folder": workbook_path("Direct Cost"),
        "category": "Direct Cost",
        "individual_tableau_workbook": "Group_Direct Costs_Aliv Business.twb",
        "individual_tableau_worksheet": "Group Direct Cost Forecast",
        "company_filter": "ALIV",
        "validation_status": "needs_filter",
        "validation_filter_note": "Push to Talk",
    },
]


WORKBOOK_MAPPING = {
    route["tableau_worksheet"]: route["workbook"] for route in FORECAST_ROUTES
}


def get_routes_for_workbook(workbook_name):
    """Return all routes for a baseline or month-resolved forecast workbook."""
    name = str(workbook_name).lower()
    return [
        route
        for route in FORECAST_ROUTES
        if _workbook_stem(route["workbook"]) in _workbook_stem(name)
    ]


def get_validation_routes():
    """Return routes that have an individual Tableau target."""
    return [
        route
        for route in FORECAST_ROUTES
        if route.get("individual_tableau_workbook")
        and route.get("individual_tableau_worksheet")
    ]


def get_confirmed_validation_routes():
    """Return routes that can be validated without an additional filter."""
    return [
        route
        for route in get_validation_routes()
        if route.get("validation_status") == "confirmed"
    ]


def _workbook_stem(value):
    value = str(value).lower().replace(".xlsx", "")
    for month in (
        "jan",
        "feb",
        "mar",
        "apr",
        "may",
        "jun",
        "jul",
        "aug",
        "sep",
        "oct",
        "nov",
        "dec",
    ):
        value = value.replace(f"_{month} forecast", "")
    return value.strip()


from . import individual_selections as _individual_selections  # noqa: E402

_individual_selections.apply(FORECAST_ROUTES)

# Step 2 runs one category at a time. "Other" holds SAC and Below the Line.
FORECAST_CATEGORIES = ("OPEX", "Direct Cost", "Revenue", "Other")


def routes_for(categories=None, workbooks=None) -> list[dict]:
    """Routes in the given categories (all routes when None or empty).

    ``workbooks`` (mapping names such as "FY27 OPEX Legal_Aug Forecast.xlsx")
    narrows them to those Excel workbooks."""
    routes = list(FORECAST_ROUTES)
    if categories:
        wanted = set(categories)
        unknown = wanted.difference(FORECAST_CATEGORIES)
        if unknown:
            raise ValueError(f"Unknown forecast category: {', '.join(sorted(unknown))}")
        routes = [route for route in routes if route["category"] in wanted]
    if workbooks:
        names = set(workbooks)
        unknown = names.difference(route["workbook"] for route in FORECAST_ROUTES)
        if unknown:
            raise ValueError(f"Unknown forecast workbook: {', '.join(sorted(unknown))}")
        routes = [route for route in routes if route["workbook"] in names]
    return routes


def forecast_workbooks(category: str) -> list[str]:
    """The category's Excel workbooks (mapping names), in mapping order."""
    names: list[str] = []
    for route in routes_for([category]):
        if route["workbook"] not in names:
            names.append(route["workbook"])
    return names
