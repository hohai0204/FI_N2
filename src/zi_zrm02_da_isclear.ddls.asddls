@AbapCatalog.viewEnhancementCategory: [#NONE]
@AccessControl.authorizationCheck: #NOT_REQUIRED
@EndUserText.label: 'View Entity for Clearing Doc'
@Metadata.ignorePropagatedAnnotations: true
define view entity ZI_ZRM02_DA_ISCLEAR
  as select from I_JournalEntryItem
{
  key CompanyCode,
  key AccountingDocument,
  key FiscalYear,

      // Logic: Đếm số lượng GL và Supplier duy nhất trong cùng mã chứng từ
      case when count( distinct Customer ) = 1
           then 'X'
           else ' '
      end as IsClear
}
where
      AccountingDocumentType =  'CL'
  and GLAccount              <> '9999999998'
  and Ledger                 =  '0L'
//  and Customer is not initial
group by
  CompanyCode,
  AccountingDocument,
  FiscalYear
