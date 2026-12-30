#!/usr/bin/env python3
"""ESEF tag map for Solvay SA/NV (IFRS, EUR, consolidated statements).

Tags as observed in the 2025, 2024, 2023 and 2022 packages (probe + tag dump).
Solvay presents the income statement with three revenue lines (total sales, of
which non-core activities, of which net sales), costs by function, and four
lines between "other operating gains and losses" and EBIT (associates,
portfolio management, legacy remediation). Custom tags carry the Solvay-specific
lines and the two adjusted results.
"""
SPEC = {
    # ---- income statement ----
    "revenue": ("ifrs-full:Revenue", "income_statement", True),
    "revenue_noncore": ("SOL:RevenueFromNonCoreActivities", "income_statement", True),
    "net_sales": ("SOL:NetRevenue", "income_statement", True),
    "cost_of_sales": ("ifrs-full:CostOfSales", "income_statement", True),
    "gross_profit": ("ifrs-full:GrossProfit", "income_statement", True),
    "commercial_costs": ("ifrs-full:SalesAndMarketingExpense", "income_statement", True),
    "general_admin": ("ifrs-full:AdministrativeExpense", "income_statement", True),
    "research_development": ("ifrs-full:ResearchAndDevelopmentExpense", "income_statement", True),
    "other_op_income": ("ifrs-full:OtherGainsLosses", "income_statement", True),
    "earnings_associates": (
        "ifrs-full:ShareOfProfitLossOfAssociatesAndJointVenturesAccountedForUsingEquityMethod",
        "income_statement", True),
    "portfolio_restructuring": (
        "SOL:GainsLossesFromPortfolioManagementAndMajorRestructuring", "income_statement", True),
    "legacy_litigation": (
        "SOL:GainsLossesFromLegacyRemediationAndMajorLitigations", "income_statement", True),
    "operating_profit": ("ifrs-full:ProfitLossFromOperatingActivities", "income_statement", True),
    "cost_of_borrowings": ("ifrs-full:InterestExpense", "income_statement", True),
    "interest_income": ("ifrs-full:RevenueFromInterest", "income_statement", True),
    "other_finance": ("ifrs-full:OtherFinanceIncomeCost", "income_statement", True),
    "discounting_provisions": ("ifrs-full:ExpenseDueToUnwindingOfDiscountOnProvisions",
                               "income_statement", True),
    "equity_instruments_fv_result": (
        "ifrs-full:GainsLossesOnFinancialAssetsAtFairValueThroughProfitOrLoss",
        "income_statement", True),
    "profit_before_tax": ("ifrs-full:ProfitLossBeforeTax", "income_statement", True),
    "income_tax": ("ifrs-full:IncomeTaxExpenseContinuingOperations", "income_statement", True),
    "profit_continuing": ("ifrs-full:ProfitLossFromContinuingOperations", "income_statement", True),
    "profit_discontinued": ("ifrs-full:ProfitLossFromDiscontinuedOperations",
                            "income_statement", True),
    "net_income": ("ifrs-full:ProfitLoss", "income_statement", True),
    "eps_basic": ("ifrs-full:BasicEarningsLossPerShare", "income_statement", True),
    "eps_diluted": ("ifrs-full:DilutedEarningsLossPerShare", "income_statement", True),
    "dps": ("ifrs-full:DividendsProposedOrDeclaredBeforeFinancialStatementsAuthorisedForIssue"
            "ButNotRecognisedAsDistributionToOwnersPerShare", "income_statement", True),
    # ---- balance sheet ----
    "cash": ("ifrs-full:CashAndCashEquivalents", "balance_sheet", False),
    "receivables": ("ifrs-full:CurrentTradeReceivables", "balance_sheet", False),
    "inventories": ("ifrs-full:Inventories", "balance_sheet", False),
    "current_tax_assets": ("ifrs-full:CurrentTaxAssetsCurrent", "balance_sheet", False),
    "other_current_fin_assets": ("ifrs-full:OtherCurrentFinancialAssets", "balance_sheet", False),
    "other_current_receivables": ("ifrs-full:OtherCurrentReceivables", "balance_sheet", False),
    "assets_held_for_sale": (
        "ifrs-full:NoncurrentAssetsOrDisposalGroupsClassifiedAsHeldForSale",
        "balance_sheet", False),
    "current_assets": ("ifrs-full:CurrentAssets", "balance_sheet", False),
    "ppe": ("ifrs-full:PropertyPlantAndEquipment", "balance_sheet", False),
    "right_of_use": ("ifrs-full:RightofuseAssets", "balance_sheet", False),
    "intangibles": ("ifrs-full:IntangibleAssetsOtherThanGoodwill", "balance_sheet", False),
    "goodwill": ("ifrs-full:Goodwill", "balance_sheet", False),
    "equity_instruments_fv": ("ifrs-full:EquityInstrumentsHeld", "balance_sheet", False),
    "investments_associates": ("ifrs-full:InvestmentAccountedForUsingEquityMethod",
                               "balance_sheet", False),
    "other_investments": (
        "ifrs-full:NoncurrentInvestmentsOtherThanInvestmentsAccountedForUsingEquityMethod",
        "balance_sheet", False),
    "deferred_tax_assets": ("ifrs-full:DeferredTaxAssets", "balance_sheet", False),
    "other_noncurrent_assets": (
        "SOL:NonCurrentLoansAndReceivablesAndOtherNonCurrentAssets", "balance_sheet", False),
    "noncurrent_assets": ("ifrs-full:NoncurrentAssets", "balance_sheet", False),
    "total_assets": ("ifrs-full:Assets", "balance_sheet", False),
    "issued_capital": ("ifrs-full:IssuedCapital", "balance_sheet", False),
    "share_premium": ("ifrs-full:SharePremium", "balance_sheet", False),
    "other_reserves": ("SOL:RetainedEarningsTreasurySharesAndOtherReserves",
                       "balance_sheet", False),
    "noncontrolling_interests": ("ifrs-full:NoncontrollingInterests", "balance_sheet", False),
    "equity": ("ifrs-full:Equity", "balance_sheet", False),
    "employee_benefits": ("ifrs-full:NoncurrentProvisionsForEmployeeBenefits",
                          "balance_sheet", False),
    "provisions_noncurrent": ("ifrs-full:OtherLongtermProvisions", "balance_sheet", False),
    "deferred_tax_liabilities": ("ifrs-full:DeferredTaxLiabilities", "balance_sheet", False),
    "financial_debt_noncurrent": ("ifrs-full:LongtermBorrowings", "balance_sheet", False),
    "other_noncurrent_liabilities": ("ifrs-full:OtherNoncurrentLiabilities",
                                     "balance_sheet", False),
    "noncurrent_liabilities": ("ifrs-full:NoncurrentLiabilities", "balance_sheet", False),
    "provisions_current": ("ifrs-full:OtherShorttermProvisions", "balance_sheet", False),
    "financial_debt_current": (
        "ifrs-full:CurrentBorrowingsAndCurrentPortionOfNoncurrentBorrowings",
        "balance_sheet", False),
    "trade_payables": ("ifrs-full:TradeAndOtherCurrentPayablesToTradeSuppliers",
                       "balance_sheet", False),
    "tax_payables_current": ("ifrs-full:CurrentTaxLiabilitiesCurrent", "balance_sheet", False),
    "dividends_payables": ("ifrs-full:CurrentDividendPayables", "balance_sheet", False),
    "other_current_liabilities": ("ifrs-full:OtherCurrentLiabilities", "balance_sheet", False),
    "current_liabilities": ("ifrs-full:CurrentLiabilities", "balance_sheet", False),
    "liabilities": ("ifrs-full:Liabilities", "balance_sheet", False),
    "equity_and_liabilities": ("ifrs-full:EquityAndLiabilities", "balance_sheet", False),
    # ---- cash flow ----
    "cfo": ("ifrs-full:CashFlowsFromUsedInOperatingActivities", "cash_flow", True),
    "dna_and_impairment": (
        "ifrs-full:AdjustmentsForDepreciationAndAmortisationExpenseAndImpairmentLoss"
        "ReversalOfImpairmentLossRecognisedInProfitOrLoss", "cash_flow", True),
    "tax_paid": ("ifrs-full:IncomeTaxesPaidRefundClassifiedAsOperatingActivities",
                 "cash_flow", True),
    "capex_ppe": ("ifrs-full:PurchaseOfPropertyPlantAndEquipmentClassifiedAsInvestingActivities",
                  "cash_flow", True),
    "capex_intangibles": (
        "ifrs-full:PurchaseOfIntangibleAssetsClassifiedAsInvestingActivities",
        "cash_flow", True),
    "cfi": ("ifrs-full:CashFlowsFromUsedInInvestingActivities", "cash_flow", True),
    "cff": ("ifrs-full:CashFlowsFromUsedInFinancingActivities", "cash_flow", True),
    "dividends_paid": ("ifrs-full:DividendsPaidClassifiedAsFinancingActivities",
                       "cash_flow", True),
    "interest_paid": ("ifrs-full:InterestPaidClassifiedAsFinancingActivities",
                      "cash_flow", True),
    "lease_payments": ("ifrs-full:PaymentsOfLeaseLiabilitiesClassifiedAsFinancingActivities",
                       "cash_flow", True),
    "net_change_cash": (
        "ifrs-full:IncreaseDecreaseInCashAndCashEquivalentsBeforeEffectOfExchangeRateChanges",
        "cash_flow", True),
    "fx_effect_cash": ("ifrs-full:EffectOfExchangeRateChangesOnCashAndCashEquivalents",
                       "cash_flow", True),
}

# tags observed in older packages (post-demerger restatement does not change tags)
TAG_ALIASES = {}
