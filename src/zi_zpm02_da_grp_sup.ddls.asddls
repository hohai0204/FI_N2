@AbapCatalog.viewEnhancementCategory: [#NONE]
@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'Grouping Amount by Supplier'
@Metadata.ignorePropagatedAnnotations: true
define view entity ZI_ZPM02_DA_GRP_SUP
  as select from I_JournalEntryItem as _JournalEntryItem
  association [0..1] to ZI_ZPM02_DA_ISCLEAR as _MapGLCustomer on  _MapGLCustomer.CompanyCode        = $projection.CompanyCode
                                                              and _MapGLCustomer.FiscalYear         = $projection.FiscalYear
                                                              and _MapGLCustomer.AccountingDocument = $projection.AccountingDocument
{
  key _JournalEntryItem.CompanyCode,
  key _JournalEntryItem.FiscalYear,
  key _JournalEntryItem.AccountingDocument,

      //      _JournalEntryItem.GLAccount,
      _JournalEntryItem.Supplier                            as Customer,

      @Semantics.amount.currencyCode: 'BalanceTransactionCurrency'
      sum(_JournalEntryItem.DebitAmountInBalanceTransCrcy +
          _JournalEntryItem.CreditAmountInBalanceTransCrcy) as TotalAmntInBl,
      _JournalEntryItem.BalanceTransactionCurrency
}
where
      _JournalEntryItem.Ledger                 =  '0L'
  and _MapGLCustomer.IsClear                   =  'X'
  and _JournalEntryItem.GLAccount              <> '9999999998'
  and _JournalEntryItem.AccountingDocumentType =  'CL'
group by
  CompanyCode,
  FiscalYear,
  AccountingDocument,

  //  GLAccount,
  Supplier,
  BalanceTransactionCurrency
