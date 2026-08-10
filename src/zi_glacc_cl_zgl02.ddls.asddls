@AbapCatalog.viewEnhancementCategory: [#NONE]
@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'View gl accoutn type CL for ZGL02'
@Metadata.ignorePropagatedAnnotations: true
define view entity ZI_GLACC_CL_ZGL02
  //as select from I_JournalEntryItem as s
  //
  //    inner join   I_JournalEntryItem as h
  //      on  h.CompanyCode        = s.CompanyCode
  //      and h.FiscalYear         = s.FiscalYear
  //      and h.AccountingDocument = s.AccountingDocument
  //      and h.Ledger             = s.Ledger
  //
  //{
  //  key s.CompanyCode,
  //  key s.AccountingDocument,
  //  key s.FiscalYear,
  //  key s.LedgerGLLineItem       as DebitLineItem,
  //  key h.LedgerGLLineItem       as CreditLineItem,
  //
  //      s.AccountingDocumentType,
  //      s.PostingDate,
  //
  //      s.GLAccount              as GLAccountDebit,
  //      h.GLAccount              as GLAccountCredit,
  //      s.Customer,
  //      s.Supplier,
  //
  //      // Phân loại 4 case của đề bài
  //      case when s.GLAccount = h.GLAccount
  //           then 'SAME_GL'
  //           else 'DIFF_GL'
  //      end                      as GLMatch,
  //
  //      case when s.Customer <> '' and s.Customer = h.Customer
  //           then 'CUSTOMER'
  //           else 'SUPPLIER'
  //      end                      as PartnerMatch
  //}
  //where s.Ledger                 = '0L'
  //  and s.AccountingDocumentType = 'CL'
  //  and s.DebitCreditCode        = 'S'   // dòng Nợ
  //  and h.DebitCreditCode        = 'H'   // dòng Có
  //
  //  and (   ltrim(s.GLAccount, '0') like '131%'
  //       or ltrim(s.GLAccount, '0') like '141%'
  //       or ltrim(s.GLAccount, '0') like '331%' )
  //  and (   ltrim(h.GLAccount, '0') like '131%'
  //       or ltrim(h.GLAccount, '0') like '141%'
  //       or ltrim(h.GLAccount, '0') like '331%' )
  //
  //  and (    ( s.Customer <> '' and s.Customer = h.Customer )   // cùng Customer
  //        or ( s.Supplier <> '' and s.Supplier = h.Supplier ) ) // cùng Supplier


  as select distinct from I_JournalEntryItem as s

    inner join            I_JournalEntryItem as h on  h.CompanyCode        = s.CompanyCode
                                                  and h.FiscalYear         = s.FiscalYear
                                                  and h.AccountingDocument = s.AccountingDocument
                                                  and h.Ledger             = s.Ledger

{
  key s.CompanyCode,
  key s.AccountingDocument,
  key s.FiscalYear
}
where
          s.Ledger                 =    '0L'
  and     s.AccountingDocumentType =    'CL'
  and     s.DebitCreditCode        =    'S' // dòng Nợ
  and     h.DebitCreditCode        =    'H' // dòng Có

  and(
          s.GLAccount              like '131%'
    or    s.GLAccount              like '141%'
    or    s.GLAccount              like '331%'
  )
  and(
          h.GLAccount              like '131%'
    or    h.GLAccount              like '141%'
    or    h.GLAccount              like '331%'
  )

  and(
    (
          s.Customer               <>   ''
      and h.Customer               <>   ''
      and s.Customer               =    h.Customer
    ) // cùng Customer
    or(
          s.Supplier               <>   ''
      and h.Supplier               <>   ''
      and s.Supplier               =    h.Supplier
    )
  ) // cùng Supplier
