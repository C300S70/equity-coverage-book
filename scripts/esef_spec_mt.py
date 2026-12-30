#!/usr/bin/env python3
"""ESEF tag map for ArcelorMittal (IFRS, USD, consolidated statements, 20-F filer).

Tags observed in the 2025, 2024, 2023 and 2022 packages. ArcelorMittal tags
property, plant and equipment together with right-of-use assets, tags no gross
profit line in older packages (computed), and puts the 2025 bargain purchase
gain on its own line inside operating profit. Capex is a single custom tag
covering property, plant and equipment and intangibles.
"""
SPEC = {
    # ---- income statement ----
    "revenue": ("ifrs-full:RevenueFromContractsWithCustomers", "income_statement", True),
    "cost_of_sales": ("ifrs-full:CostOfSales", "income_statement", True),
    "gross_profit": ("ifrs-full:GrossProfit", "income_statement", True),
    "sga": ("ifrs-full:SellingGeneralAndAdministrativeExpense", "income_statement", True),
    "other_op_income": ("ifrs-full:GainRecognisedInBargainPurchaseTransaction",
                        "income_statement", True),
    "operating_profit": ("ifrs-full:ProfitLossFromOperatingActivities", "income_statement", True),
    "income_associates": ("mt:IncomeOfAssociatesJointVenturesAndOtherInvestments",
                          "income_statement", True),
    "impairment_associates": ("mt:ImpairmentLossGainOnInvestmentsInAssociatesJointVentures"
                              "AndOtherInvestments", "income_statement", True),
    "finance_income_cost": ("ifrs-full:FinanceIncomeCost", "income_statement", True),
    "profit_before_tax": ("ifrs-full:ProfitLossBeforeTax", "income_statement", True),
    "income_tax": ("ifrs-full:IncomeTaxExpenseContinuingOperations", "income_statement", True),
    "net_income": ("ifrs-full:ProfitLoss", "income_statement", True),
    "nci_share": ("ifrs-full:ProfitLossAttributableToNoncontrollingInterests",
                  "income_statement", True),
    "owners_share": ("ifrs-full:ProfitLossAttributableToOwnersOfParent",
                     "income_statement", True),
    "eps_basic": ("ifrs-full:BasicEarningsLossPerShare", "income_statement", True),
    "eps_diluted": ("ifrs-full:DilutedEarningsLossPerShare", "income_statement", True),
    "dps": ("ifrs-full:DividendsRecognisedAsDistributionsToOwnersPerShare",
            "income_statement", True),
    # ---- balance sheet ----
    "cash": ("ifrs-full:CashAndCashEquivalents", "balance_sheet", False),
    "restricted_cash": ("ifrs-full:CurrentRestrictedCashAndCashEquivalents",
                        "balance_sheet", False),
    "receivables": ("ifrs-full:TradeAndOtherCurrentReceivables", "balance_sheet", False),
    "inventories": ("ifrs-full:Inventories", "balance_sheet", False),
    "prepayments": ("ifrs-full:CurrentPrepaymentsAndOtherCurrentAssets",
                    "balance_sheet", False),
    "assets_held_for_sale": (
        "ifrs-full:NoncurrentAssetsOrDisposalGroupsClassifiedAsHeldForSaleOrAsHeldFor"
        "DistributionToOwners", "balance_sheet", False),
    "current_assets": ("ifrs-full:CurrentAssets", "balance_sheet", False),
    "ppe": ("ifrs-full:PropertyPlantAndEquipmentIncludingRightofuseAssets",
            "balance_sheet", False),
    "intangibles_goodwill": ("ifrs-full:IntangibleAssetsAndGoodwill", "balance_sheet", False),
    "investments_associates": ("ifrs-full:InvestmentAccountedForUsingEquityMethod",
                               "balance_sheet", False),
    "deferred_tax_assets": ("ifrs-full:DeferredTaxAssets", "balance_sheet", False),
    "other_noncurrent_assets": ("ifrs-full:OtherNoncurrentAssets", "balance_sheet", False),
    "equity_instruments_fv": (
        "ifrs-full:NoncurrentInvestmentsInEquityInstrumentsDesignatedAtFairValueThrough"
        "OtherComprehensiveIncome", "balance_sheet", False),
    "noncurrent_assets": ("ifrs-full:NoncurrentAssets", "balance_sheet", False),
    "total_assets": ("ifrs-full:Assets", "balance_sheet", False),
    "issued_capital": ("ifrs-full:IssuedCapital", "balance_sheet", False),
    "additional_paid_in": ("ifrs-full:AdditionalPaidinCapital", "balance_sheet", False),
    "other_reserves": ("ifrs-full:OtherReserves", "balance_sheet", False),
    "retained_earnings": ("ifrs-full:RetainedEarnings", "balance_sheet", False),
    "treasury_shares": ("ifrs-full:TreasuryShares", "balance_sheet", False),
    "equity_parent": ("ifrs-full:EquityAttributableToOwnersOfParent", "balance_sheet", False),
    "noncontrolling_interests": ("ifrs-full:NoncontrollingInterests", "balance_sheet", False),
    "equity": ("ifrs-full:Equity", "balance_sheet", False),
    "employee_benefits": ("ifrs-full:NoncurrentProvisionsForEmployeeBenefits",
                          "balance_sheet", False),
    "provisions_noncurrent": ("ifrs-full:OtherLongtermProvisions", "balance_sheet", False),
    "deferred_tax_liabilities": ("ifrs-full:DeferredTaxLiabilities", "balance_sheet", False),
    "debt_noncurrent": ("ifrs-full:LongtermBorrowings", "balance_sheet", False),
    "other_noncurrent_liabilities": ("ifrs-full:OtherNoncurrentLiabilities",
                                     "balance_sheet", False),
    "noncurrent_liabilities": ("ifrs-full:NoncurrentLiabilities", "balance_sheet", False),
    "debt_current": ("ifrs-full:CurrentBorrowingsAndCurrentPortionOfNoncurrentBorrowings",
                     "balance_sheet", False),
    "trade_payables": ("ifrs-full:TradeAndOtherCurrentPayables", "balance_sheet", False),
    "accrued_and_other_current": ("ifrs-full:CurrentAccruedExpensesAndOtherCurrentLiabilities",
                                  "balance_sheet", False),
    "provisions_current": ("ifrs-full:CurrentProvisions", "balance_sheet", False),
    "tax_payables_current": ("ifrs-full:CurrentTaxLiabilitiesCurrent", "balance_sheet", False),
    "liabilities_held_for_sale": (
        "ifrs-full:LiabilitiesIncludedInDisposalGroupsClassifiedAsHeldForSale",
        "balance_sheet", False),
    "current_liabilities": ("ifrs-full:CurrentLiabilities", "balance_sheet", False),
    "liabilities": ("ifrs-full:Liabilities", "balance_sheet", False),
    "equity_and_liabilities": ("ifrs-full:EquityAndLiabilities", "balance_sheet", False),
    "shares_outstanding": ("ifrs-full:NumberOfSharesOutstanding", "balance_sheet", False),
    "shares_issued": ("ifrs-full:NumberOfSharesIssued", "balance_sheet", False),
    # ---- cash flow ----
    "dna": ("ifrs-full:AdjustmentsForDepreciationAndAmortisationExpense", "cash_flow", True),
    "cfo": ("ifrs-full:CashFlowsFromUsedInOperatingActivities", "cash_flow", True),
    "tax_paid": ("ifrs-full:IncomeTaxesPaidRefundClassifiedAsOperatingActivities",
                 "cash_flow", True),
    "interest_paid": ("ifrs-full:InterestPaidClassifiedAsOperatingActivities",
                      "cash_flow", True),
    "interest_received": ("ifrs-full:InterestReceivedClassifiedAsOperatingActivities",
                          "cash_flow", True),
    "capex": ("mt:PaymentsForPurchaseOfPropertyPlantAndEquipmentAndIntangibleAssets",
              "cash_flow", True),
    "disposals": ("mt:ProceedsFromDisposalsOfPropertyPlantAndEquipmentAndIntangibleAssets",
                  "cash_flow", True),
    "cfi": ("ifrs-full:CashFlowsFromUsedInInvestingActivities", "cash_flow", True),
    "cff": ("ifrs-full:CashFlowsFromUsedInFinancingActivities", "cash_flow", True),
    "dividends_paid": ("ifrs-full:DividendsPaidClassifiedAsFinancingActivities",
                       "cash_flow", True),
    "lease_payments": ("ifrs-full:PaymentsOfLeaseLiabilitiesClassifiedAsFinancingActivities",
                       "cash_flow", True),
    "share_buyback": ("ifrs-full:PaymentsToAcquireOrRedeemEntitysShares", "cash_flow", True),
    "net_change_cash": (
        "ifrs-full:IncreaseDecreaseInCashAndCashEquivalentsBeforeEffectOfExchangeRateChanges",
        "cash_flow", True),
    "fx_effect_cash": ("ifrs-full:EffectOfExchangeRateChangesOnCashAndCashEquivalents",
                       "cash_flow", True),
}

TAG_ALIASES = {
    # older packages (FY2021-FY2023) used other tags for the same two lines
    "mt:PropertyPlantAndEquipmentAndBiologicalAssets": "ppe",
    "ifrs-full:PurchaseOfPropertyPlantAndEquipmentIntangibleAssetsOtherThanGoodwill"
    "InvestmentPropertyAndOtherNoncurrentAssets": "capex",
}

