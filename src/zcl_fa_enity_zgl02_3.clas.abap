CLASS zcl_fa_enity_zgl02_3 DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC .

  PUBLIC SECTION.
    TYPES: ty_curr TYPE p LENGTH 13 DECIMALS 2.
    CLASS-METHODS format_amount
      IMPORTING
        i_amount        TYPE ty_curr
        i_currency      TYPE waers
      RETURNING
        VALUE(r_amount) TYPE string.

    TYPES: gtt_item TYPE STANDARD TABLE OF zfa_r_zgl02 WITH EMPTY KEY.
    TYPES: BEGIN OF gty_excel,
             h_company_name       TYPE string,
             h_company_add        TYPE string,
             h_company_mst        TYPE string,
             h_title_vn           TYPE string,
             h_title_subtitle     TYPE string,
             h_donvitinh          TYPE string,
             i_title_taikhoan     TYPE string,
             i_title_tentaikhoan  TYPE string,
             i_title_dk_no        TYPE string,
             i_title_dk_co        TYPE string,
             i_title_ps_no        TYPE string,
             i_title_ps_co        TYPE string,
             i_title_ck_no        TYPE string,
             i_title_ck_co        TYPE string,
             i_title_dk           TYPE string,
             i_title_ps           TYPE string,
             i_title_ck           TYPE string,
             item                 TYPE gtt_item,
             f_title_total        TYPE string,
             f_total_dk_no        TYPE p LENGTH 16 DECIMALS 2,
             f_total_dk_co        TYPE p LENGTH 16 DECIMALS 2,
             f_total_ps_no        TYPE p LENGTH 16 DECIMALS 2,
             f_total_ps_co        TYPE p LENGTH 16 DECIMALS 2,
             f_total_ck_no        TYPE p LENGTH 16 DECIMALS 2,
             f_total_ck_co        TYPE p LENGTH 16 DECIMALS 2,
             f_ngaythangnam       TYPE string,
             f_title_nguoilap     TYPE string,
             f_title_ketoantruong TYPE string,
             f_title_tonggiamdoc  TYPE string,
             f_nguoilap           TYPE string,
             f_ketoantruong       TYPE string,
             f_tonggiamdoc        TYPE string,
           END OF gty_excel,
           gtt_excel TYPE STANDARD TABLE OF gty_excel WITH EMPTY KEY.
    "-- structure header PDF
    TYPES: BEGIN OF ty_data_zpm02,
             companycode          TYPE string,
             fiscalyear           TYPE string,
             postingdate_fromto   TYPE string,
             glaccount_1line      TYPE string,
             currentdate          TYPE string,

             "-- about company
             compname             TYPE string,
             compadd              TYPE string,
             compmst              TYPE string,

             nguoilap             TYPE string,
             ketoan               TYPE string,
             giamdoc              TYPE string,
             object_id            TYPE uuid,

*             "-- items
*             items                TYPE tt_zpm02_lines,
             "-- sum total
             total_dauki_no_nt    TYPE p LENGTH 13 DECIMALS 2,
             total_dauki_no_vn    TYPE p LENGTH 13 DECIMALS 2,
             total_dauki_co_nt    TYPE p LENGTH 13 DECIMALS 2,
             total_dauki_co_vn    TYPE p LENGTH 13 DECIMALS 2,

             total_phatsinh_no_nt TYPE p LENGTH 13 DECIMALS 2,
             total_phatsinh_no_vn TYPE p LENGTH 13 DECIMALS 2,
             total_phatsinh_co_nt TYPE p LENGTH 13 DECIMALS 2,
             total_phatsinh_co_vn TYPE p LENGTH 13 DECIMALS 2,

             total_cuoiki_no_nt   TYPE p LENGTH 13 DECIMALS 2,
             total_cuoiki_no_vn   TYPE p LENGTH 13 DECIMALS 2,
             total_cuoiki_co_nt   TYPE p LENGTH 13 DECIMALS 2,
             total_cuoiki_co_vn   TYPE p LENGTH 13 DECIMALS 2,
           END OF ty_data_zpm02,
           tt_data_zpm02 TYPE STANDARD TABLE OF ty_data_zpm02 WITH EMPTY KEY.
    TYPES: BEGIN OF lty_check,
             accountingdocument TYPE string,
             glaccount          TYPE string,
           END OF lty_check,
           tt_check TYPE STANDARD TABLE OF lty_check WITH EMPTY KEY.

    TYPES: BEGIN OF gty_gl_amount,
             glaccount TYPE zfa_r_zgl02-glaccount,
             amount    TYPE zde_amount23,
           END OF gty_gl_amount,
           gtt_gl_amount TYPE SORTED TABLE OF gty_gl_amount WITH UNIQUE KEY glaccount.
    TYPES: tt_et_data_zpm02 TYPE STANDARD TABLE OF zfa_i_zpm02n.

    CONSTANTS gc_acc_grp_152 TYPE string VALUE '152' ##NO_TEXT.
    CONSTANTS gc_acc_grp_153 TYPE string VALUE '153' ##NO_TEXT.
    CONSTANTS gc_report_id_pdf TYPE ztb_zgl02_pdf-report_id VALUE 'ZFA_ZAA02' ##NO_TEXT.

    INTERFACES if_rap_query_provider .

    METHODS authorization
      IMPORTING i_company TYPE c
      EXPORTING e_allow   TYPE abap_boolean.

    METHODS create_excel
      IMPORTING i_data     TYPE gtt_excel
      EXPORTING e_excel    TYPE zde_attachment_tmpl
                e_filename TYPE string
                e_mimetype TYPE string.

    METHODS get_acc_doc_wa
      IMPORTING iv_condition TYPE string
                iv_com_code  TYPE string
      EXPORTING e_table      TYPE tt_check.

    METHODS get_gl_acc_cl
      IMPORTING i_com   TYPE string
                i_year  TYPE string
      EXPORTING e_table TYPE tt_check.

    METHODS get_re_152_153
      IMPORTING it_companycode TYPE if_rap_query_filter=>tt_range_option
                it_glaccount   TYPE if_rap_query_filter=>tt_range_option
                it_period      TYPE if_rap_query_filter=>tt_range_option
                iv_fiscalyear  TYPE string
      EXPORTING et_amount      TYPE gtt_gl_amount.
    METHODS get_data_zpm02_da
      IMPORTING io_request TYPE REF TO if_rap_query_request
                i_gl_acc   TYPE string
      EXPORTING et_table   TYPE tt_data_zpm02
      .
    METHODS get_data_zrm02_da
      IMPORTING io_request TYPE REF TO if_rap_query_request
                i_gl_acc   TYPE string
      EXPORTING et_table   TYPE tt_data_zpm02
      .


  PROTECTED SECTION.
  PRIVATE SECTION.
ENDCLASS.



CLASS zcl_fa_enity_zgl02_3 IMPLEMENTATION.


  METHOD if_rap_query_provider~select.

    DATA: lt_data TYPE TABLE OF zfa_r_zgl02,
          ls_data TYPE zfa_r_zgl02.
    DATA: lt_header TYPE TABLE OF zfa_r_zgl02,
          ls_header TYPE zfa_r_zgl02.
    DATA lr_compnaycode      TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_glaccount        TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_report_year      TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_report_period    TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_display_subtotal TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_uuid             TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_nguoi_lap        TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_ke_toan          TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_giam_doc         TYPE if_rap_query_filter=>tt_range_option.
    DATA lr_incl_wa          TYPE if_rap_query_filter=>tt_range_option.
    DATA lv_dauky_no         TYPE zde_amount23.
    DATA lv_dauky_co         TYPE zde_amount23.
    DATA lv_trongky_no       TYPE zde_amount23.
    DATA lv_trongky_co       TYPE zde_amount23.
    DATA lv_cuoiky           TYPE zde_amount23.
    DATA lv_total_dauky_no   TYPE zde_amount23.
    DATA lv_total_dauky_co   TYPE zde_amount23.
    DATA lv_total_trongky_no TYPE zde_amount23.
    DATA lv_total_trongky_co TYPE zde_amount23.
    DATA lv_total_cuoiky_co  TYPE zde_amount23.
    DATA lv_total_cuoiky_no  TYPE zde_amount23.
    DATA lv_dauky            TYPE zde_amount23.
    DATA lv_xml              TYPE string.
    DATA lv_uuid_fi          TYPE uuid.
    DATA lv_re_152_153       TYPE zde_amount23.

    TRY.
        DATA(lo_filter) = io_request->get_filter( )->get_as_ranges( ).
      CATCH cx_rap_query_filter_no_range INTO DATA(lx_error).
        DATA(lv_err) = lx_error->get_text( ).
    ENDTRY.

    DATA(top)              = io_request->get_paging( )->get_page_size( ).
    DATA(skip)             = io_request->get_paging( )->get_offset( ).
    DATA(requested_fields) = io_request->get_requested_elements( ).

    DATA lw_companycode   TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_glaccount     TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_report_period TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_report_year   TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_uuid          TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_nguoi_lap     TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_ke_toan       TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_giam_doc      TYPE if_rap_query_filter=>ty_range_option.
    DATA lw_incl_wa       TYPE if_rap_query_filter=>ty_range_option.

    IF lo_filter IS NOT INITIAL.
      LOOP AT lo_filter INTO DATA(lw_filter).
        CASE lw_filter-name.
          WHEN 'COMPANYCODE'.
            lr_compnaycode = lw_filter-range.
            lw_companycode = VALUE #( lr_compnaycode[ 1 ] OPTIONAL ).
          WHEN 'GLACCOUNT'.
            lr_glaccount = lw_filter-range.
            lw_glaccount = VALUE #( lr_glaccount[ 1 ] OPTIONAL ).
          WHEN 'FISCALPERIOD'.
            lr_report_period = lw_filter-range.
            lw_report_period = VALUE #( lr_report_period[ 1 ] OPTIONAL ).
          WHEN 'FISCALYEAR'.
            lr_report_year = lw_filter-range.
            lw_report_year = VALUE #( lr_report_year[ 1 ] OPTIONAL ).
          WHEN 'DISPLAY_SUBTOTAL'.
            lr_display_subtotal = lw_filter-range.
          WHEN 'UUID'.
            lr_uuid = lw_filter-range.
            lw_uuid = VALUE #( lr_uuid[ 1 ] OPTIONAL ).
          WHEN 'NGUOI_LAP'.
            lr_nguoi_lap = lw_filter-range.
            lw_nguoi_lap = VALUE #( lr_nguoi_lap[ 1 ] OPTIONAL ).
          WHEN 'KE_TOAN'.
            lr_ke_toan = lw_filter-range.
            lw_ke_toan = VALUE #( lr_ke_toan[ 1 ] OPTIONAL ).
          WHEN 'GIAM_DOC'.
            lr_giam_doc = lw_filter-range.
            lw_giam_doc = VALUE #( lr_giam_doc[ 1 ] OPTIONAL ).
          WHEN 'INCL_WA'.
            lr_incl_wa = lw_filter-range.
            lw_incl_wa = VALUE #( lr_incl_wa[ 1 ] OPTIONAL ).
        ENDCASE.
      ENDLOOP.
    ENDIF.

    DATA lv_allow   TYPE abap_boolean.
    DATA lv_company TYPE c LENGTH 4.
    lv_company = lw_companycode-low.
    me->authorization(
      EXPORTING i_company = lv_company
      IMPORTING e_allow   = lv_allow ).

    IF lv_allow IS NOT INITIAL.
      DATA lw_pdf TYPE ztb_zgl02_pdf.
      IF lr_uuid IS NOT INITIAL.
        SELECT SINGLE *
          FROM ztb_zgl02_pdf AS pdf
          WHERE pdf~object_id = @lw_uuid-low
          INTO @lw_pdf.
      ENDIF.

      IF lw_pdf IS INITIAL.

        TRY.
            lv_uuid_fi = cl_system_uuid=>if_system_uuid_rfc4122_static~create_uuid_c36_by_version( version = 4 ).
          CATCH cx_uuid_error INTO DATA(lw_err).
            DATA(lv_err_text) = lw_err->get_text( ).
        ENDTRY.

        SELECT SINGLE
               tencty_vn,
               diachi_vn23 AS diachi_vn,
               concat_with_space( 'Mã số thuế:', concat_with_space( ' ', mst , 1 ) , 1 ) AS mst
          FROM zcds_company AS compnay
          WHERE companycode IN @lr_compnaycode
          INTO @DATA(ls_compnay).

        DATA(lv_display_subtotal) = COND string(
            WHEN lr_display_subtotal IS NOT INITIAL
            THEN lr_display_subtotal[ 1 ]-low
            ELSE 'DETAIL' ).

        TYPES: BEGIN OF lt_gl_data_type,
                 keysubtotal  TYPE string,
                 glaccount    TYPE zfa_r_zgl02-glaccount,
                 account_text TYPE string,
                 group_lv_1   TYPE string,
                 group_lv_2   TYPE string,
                 zlevel       TYPE string,
               END OF lt_gl_data_type.
        DATA lt_glaccount        TYPE TABLE OF lt_gl_data_type WITH EMPTY KEY.
        DATA lt_glaccount_level1 TYPE TABLE OF lt_gl_data_type WITH EMPTY KEY.
        DATA lt_glaccount_level2 TYPE TABLE OF lt_gl_data_type WITH EMPTY KEY.

*        CASE lv_display_subtotal.
*          WHEN 'LEVEL1'.
*            SELECT left( gl_acc~glaccount , 3 )   AS keysubtotal,
*                   gl_acc~glaccount,
*                   text_key~hierarchynodetext     AS account_text
*              FROM i_glaccount AS gl_acc
*              INNER JOIN i_hierruntimerprstnnodetext AS text_key
*                      ON  ltrim( text_key~hierarchynode , '0' ) = left( gl_acc~glaccount , 3 )
*                      AND text_key~language      = 'E'
*                      AND text_key~hierarchytype = 'GL05'
*              WHERE gl_acc~chartofaccounts = 'YCOA'
*                AND gl_acc~companycode     IN @lr_compnaycode
*                AND gl_acc~glaccount       IN @lr_glaccount
*                AND gl_acc~glaccount       NOT LIKE '00%'
*              ORDER BY keysubtotal, glaccount
*              INTO TABLE @lt_glaccount.
*
*          WHEN 'LEVEL2'.
*            SELECT left( gl_data~glaccount , 4 )  AS keysubtotal,
*                   gl_data~glaccount,
*                   text_key~hierarchynodetext     AS account_text
*              FROM i_glaccount AS gl_data
*              INNER JOIN i_hierruntimerprstnnodetext AS text_key
*                      ON  ltrim( text_key~hierarchynode , '0' ) = left( gl_data~glaccount , 4 )
*                      AND text_key~language      = 'E'
*                      AND text_key~hierarchytype = 'GL05'
*              WHERE gl_data~chartofaccounts = 'YCOA'
*                AND gl_data~companycode     IN @lr_compnaycode
*                AND gl_data~glaccount       IN @lr_glaccount
*                AND gl_data~glaccount       NOT LIKE '00%'
*              ORDER BY keysubtotal, glaccount
*              INTO TABLE @lt_glaccount.
*
*          WHEN 'DETAIL'.
        SELECT gl_data~glaccount             AS keysubtotal,
               gl_data~glaccount,
               gl_text~glaccountname         AS account_text,
               left( gl_data~glaccount , 3 ) AS group_lv_1,
               left( gl_data~glaccount , 4 ) AS group_lv_2,
               '2'                           AS zlevel
          FROM i_glaccount AS gl_data
          LEFT OUTER JOIN i_glaccounttext AS gl_text
                  ON  gl_text~glaccount       = gl_data~glaccount
                  AND gl_text~language        = 'E'
                  AND gl_text~chartofaccounts = gl_data~chartofaccounts
          INNER JOIN i_hierruntimerprstnnodetext AS text_key
                  ON  ltrim( text_key~hierarchynode , '0' ) = left( gl_data~glaccount , 3 )
                  AND text_key~language      = 'E'
                  AND text_key~hierarchytype = 'GL05'
          WHERE gl_data~chartofaccounts = 'YCOA'
            AND gl_data~companycode     IN @lr_compnaycode
            AND gl_data~glaccount       IN @lr_glaccount
            AND gl_data~glaccount       NOT LIKE '00%'
          ORDER BY keysubtotal, gl_data~glaccount
          INTO TABLE @lt_glaccount.

        SELECT left( gl_acc~glaccount , 3 )  AS keysubtotal,
               gl_acc~glaccount,
               text_key~hierarchynodetext    AS account_text,
               left( gl_acc~glaccount , 3 )  AS group_lv_1,
               '1'                           AS zlevel
          FROM i_glaccount AS gl_acc
          INNER JOIN i_hierruntimerprstnnodetext AS text_key
                  ON  ltrim( text_key~hierarchynode , '0' ) = left( gl_acc~glaccount , 3 )
                  AND text_key~language      = 'E'
                  AND text_key~hierarchytype = 'GL05'
          WHERE gl_acc~chartofaccounts = 'YCOA'
            AND gl_acc~companycode     IN @lr_compnaycode
            AND gl_acc~glaccount       IN @lr_glaccount
            AND gl_acc~glaccount       NOT LIKE '00%'
          ORDER BY keysubtotal, glaccount
          INTO TABLE @lt_glaccount_level1.

        SELECT left( gl_data~glaccount , 4 ) AS keysubtotal,
               gl_data~glaccount,
               text_key~hierarchynodetext    AS account_text,
               left( gl_data~glaccount , 3 ) AS group_lv_1,
               left( gl_data~glaccount , 4 ) AS group_lv_2,
               '2'                           AS zlevel
          FROM i_glaccount AS gl_data
          INNER JOIN i_hierruntimerprstnnodetext AS text_key
                  ON  ltrim( text_key~hierarchynode , '0' ) = left( gl_data~glaccount , 4 )
                  AND text_key~language      = 'E'
                  AND text_key~hierarchytype = 'GL05'
          WHERE gl_data~chartofaccounts = 'YCOA'
            AND gl_data~companycode     IN @lr_compnaycode
            AND gl_data~glaccount       IN @lr_glaccount
            AND gl_data~glaccount       NOT LIKE '00%'
          ORDER BY keysubtotal, glaccount
          INTO TABLE @lt_glaccount_level2.
*        ENDCASE.

        DATA lr_wa_journal_type  TYPE if_rap_query_filter=>tt_range_option.
        DATA lr_wa_journal_entry TYPE if_rap_query_filter=>tt_range_option.
        DATA lt_check            TYPE tt_check.
        DATA lt_check_cl         TYPE tt_check.
        DATA lt_gl_debit_trongky  TYPE TABLE OF gty_gl_amount WITH EMPTY KEY.
        DATA lt_gl_credit_trongky TYPE TABLE OF gty_gl_amount WITH EMPTY KEY.
        DATA lt_gl_debit_before   TYPE TABLE OF gty_gl_amount WITH EMPTY KEY.
        DATA lt_gl_credit_before  TYPE TABLE OF gty_gl_amount WITH EMPTY KEY.

        IF lw_incl_wa-low IS INITIAL.
          APPEND VALUE #( sign = 'I' option = 'EQ' low = 'CO' high = '' ) TO lr_wa_journal_type.
          APPEND VALUE #( sign = 'I' option = 'EQ' low = 'PB' high = '' ) TO lr_wa_journal_type.

          me->get_acc_doc_wa(
            EXPORTING iv_condition = 'X'
                      iv_com_code  = lw_companycode-low
            IMPORTING e_table      = lt_check ).

          me->get_gl_acc_cl(
            EXPORTING i_com   = lw_companycode-low
                      i_year  = lw_report_year-low
            IMPORTING e_table = lt_check_cl ).

          APPEND LINES OF lt_check_cl TO lt_check.

          IF lt_check IS NOT INITIAL.
            LOOP AT lt_check INTO DATA(lw_check).
              APPEND VALUE #( sign = 'I' option = 'EQ' low = lw_check-accountingdocument high = '' )
                     TO lr_wa_journal_entry.
            ENDLOOP.

*---- A1 : phat sinh No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              INNER JOIN @lt_glaccount AS lt_data ON lt_data~glaccount = gl_data~glaccount
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN @lr_wa_journal_type
                AND gl_data~accountingdocument  NOT IN @lr_wa_journal_entry
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_trongky.

*---- A2 : phat sinh Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN @lr_wa_journal_type
                AND gl_data~accountingdocument  NOT IN @lr_wa_journal_entry
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_trongky.

*---- A3 : dau ky No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN @lr_wa_journal_type
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_before.

*---- A4 : dau ky Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN @lr_wa_journal_type
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_before.

          ELSE.
*---- B1 : phat sinh No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              INNER JOIN @lt_glaccount AS lt_data ON lt_data~glaccount = gl_data~glaccount
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_trongky.

*---- B2 : phat sinh Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_trongky.

*---- B3 : dau ky No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_before.

*---- B4 : dau ky Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_before.
          ENDIF.

        ELSE.
          APPEND VALUE #( sign = 'I' option = 'EQ' low = 'CO' high = '' ) TO lr_wa_journal_type.
          APPEND VALUE #( sign = 'I' option = 'EQ' low = 'PB' high = '' ) TO lr_wa_journal_type.

          me->get_gl_acc_cl(
            EXPORTING i_com   = lw_companycode-low
                      i_year  = lw_report_year-low
            IMPORTING e_table = lt_check_cl ).

          APPEND LINES OF lt_check_cl TO lt_check.

          IF lt_check IS NOT INITIAL.
            LOOP AT lt_check INTO lw_check.
              APPEND VALUE #( sign = 'I' option = 'EQ' low = lw_check-accountingdocument high = '' )
                     TO lr_wa_journal_entry.
            ENDLOOP.

*---- C1 : phat sinh No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              INNER JOIN @lt_glaccount AS lt_data ON lt_data~glaccount = gl_data~glaccount
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND gl_data~accountingdocument  NOT IN @lr_wa_journal_entry
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_trongky.

*---- C2 : phat sinh Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND gl_data~accountingdocument  NOT IN @lr_wa_journal_entry
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_trongky.

*---- C3 : dau ky No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND gl_data~isreversal IS INITIAL
                AND gl_data~isreversed IS INITIAL
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_before.

*---- C4 : dau ky Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND gl_data~isreversal IS INITIAL
                AND gl_data~isreversed IS INITIAL
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_before.

          ELSE.
*---- D1 : phat sinh No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              INNER JOIN @lt_glaccount AS lt_data ON lt_data~glaccount = gl_data~glaccount
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_trongky.

*---- D2 : phat sinh Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     IN @lr_report_period
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR', 'ML' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_trongky.

*---- D3 : dau ky No
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'S'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND gl_data~isreversal IS INITIAL
                AND gl_data~isreversed IS INITIAL
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_debit_before.

*---- D4 : dau ky Co
            SELECT gl_data~glaccount,
                   SUM( gl_data~amountincompanycodecurrency ) AS amount
              FROM i_glaccountlineitemrawdata AS gl_data
              LEFT JOIN i_journalentry AS bkpf
                     ON  bkpf~companycode        = gl_data~companycode
                     AND bkpf~fiscalyear         = gl_data~fiscalyear
                     AND bkpf~accountingdocument = gl_data~accountingdocument
              WHERE gl_data~companycode     IN @lr_compnaycode
                AND gl_data~glaccount       IN @lr_glaccount
                AND gl_data~postingdate     <  @lw_report_period-low
                AND gl_data~debitcreditcode = 'H'
                AND gl_data~sourceledger    = '0L'
                AND bkpf~accountingdocumenttype NOT IN ( 'CO' , 'PB' )
                AND gl_data~isreversal IS INITIAL
                AND gl_data~isreversed IS INITIAL
                AND (    ( gl_data~glaccount NOT LIKE '154%' AND gl_data~glaccount NOT LIKE '155%' )
                      OR   gl_data~glaccount IN ( '1540000001', '1540000002', '1540000003' , '1540009999' )
                      OR   bkpf~accountingdocumenttype NOT IN ( 'PR' ) )
              GROUP BY gl_data~glaccount
              ORDER BY gl_data~glaccount
              INTO TABLE @lt_gl_credit_before.
          ENDIF.
        ENDIF.

*---- TH2 : pre-fetch (1*)
        DATA lt_re_152_153 TYPE gtt_gl_amount.
        me->get_re_152_153(
          EXPORTING it_companycode = lr_compnaycode
                    it_glaccount   = lr_glaccount
                    it_period      = lr_report_period
                    iv_fiscalyear  = lw_report_year-low
          IMPORTING et_amount      = lt_re_152_153 ).

        DATA lv_date_before TYPE d.
        lv_date_before = lw_report_period-low.
        lv_date_before = lv_date_before - 1.

        SELECT zi_zkc_list~glaccount,
               zi_zkc_list~companycode,
               zi_zkc_list~fiscalyear,
               zi_zkc_list~fiscalperiod,
               zi_zkc_list~companycodecurrency,
               zi_zkc_list~amount,
               gl~glaccounttype,
               map_kc~sacct,
               map_kc~oacct,
               left( map_kc~sacct , 3 ) AS sacct_lv1,
               left( map_kc~sacct , 4 ) AS sacct_lv2,
               left( map_kc~oacct , 3 ) AS oacct_lv1,
               left( map_kc~oacct , 4 ) AS oacct_lv2
          FROM zi_zkc_list( p_startdate = '19900101' ,
                            p_enddate   = @lv_date_before )
          INNER JOIN ztb_zmapkc AS map_kc ON  map_kc~sacct = zi_zkc_list~glaccount
                                          AND map_kc~bukrs = zi_zkc_list~companycode
          LEFT JOIN  i_glaccount AS gl    ON  gl~glaccount   = zi_zkc_list~glaccount
                                          AND gl~companycode = zi_zkc_list~companycode
          WHERE zi_zkc_list~companycode IN @lr_compnaycode
            AND gl~glaccounttype = 'P'
          ORDER BY gl~glaccount, gl~companycode
          INTO TABLE @DATA(lt_gl_kc).

        SELECT SUM( amount ) AS amount, sacct
          FROM @lt_gl_kc AS gl_kc
          GROUP BY sacct
          ORDER BY sacct
          INTO TABLE @DATA(lt_sum_gl_kc_sacct).

        SELECT SUM( amount ) AS amount, oacct
          FROM @lt_gl_kc AS gl_kc
          GROUP BY oacct
          ORDER BY oacct
          INTO TABLE @DATA(lt_sum_gl_kc_oacct).

        TYPES: BEGIN OF lty_kc_gl_lv1,
                 sacct_lv1 TYPE string,
                 oacct_lv1 TYPE string,
                 amount    TYPE p DECIMALS 2 LENGTH 16,
               END OF lty_kc_gl_lv1.
        TYPES: BEGIN OF lty_kc_gl_lv2,
                 sacct_lv2 TYPE string,
                 oacct_lv2 TYPE string,
                 amount    TYPE p DECIMALS 2 LENGTH 16,
               END OF lty_kc_gl_lv2.
        DATA lt_sum_gl_kc_sacct_lv1_s TYPE STANDARD TABLE OF lty_kc_gl_lv1.
        DATA lt_sum_gl_kc_sacct_lv1_o TYPE STANDARD TABLE OF lty_kc_gl_lv1.
        DATA lt_sum_gl_kc_sacct_lv2_s TYPE STANDARD TABLE OF lty_kc_gl_lv2.
        DATA lt_sum_gl_kc_sacct_lv2_o TYPE STANDARD TABLE OF lty_kc_gl_lv2.

        SELECT sacct_lv1, SUM( amount ) AS amount
          FROM @lt_gl_kc AS gl_kc
          GROUP BY sacct_lv1
          ORDER BY sacct_lv1
          INTO CORRESPONDING FIELDS OF TABLE @lt_sum_gl_kc_sacct_lv1_s.

        SELECT oacct_lv1, SUM( amount ) AS amount
          FROM @lt_gl_kc AS gl_kc
          GROUP BY oacct_lv1
          ORDER BY oacct_lv1
          INTO CORRESPONDING FIELDS OF TABLE @lt_sum_gl_kc_sacct_lv1_o.

        LOOP AT lt_sum_gl_kc_sacct_lv1_s ASSIGNING FIELD-SYMBOL(<lfs_lv1_kc>).
          READ TABLE lt_sum_gl_kc_sacct_lv1_o INTO DATA(lw_lv1_kc_o)
               WITH KEY oacct_lv1 = <lfs_lv1_kc>-sacct_lv1 BINARY SEARCH.
          IF sy-subrc = 0.
            <lfs_lv1_kc>-amount = abs( <lfs_lv1_kc>-amount ) - abs( lw_lv1_kc_o-amount ).
          ENDIF.
        ENDLOOP.

        SELECT SUM( amount ) AS amount, sacct_lv2
          FROM @lt_gl_kc AS gl_kc
          GROUP BY sacct_lv2
          ORDER BY sacct_lv2
          INTO CORRESPONDING FIELDS OF TABLE @lt_sum_gl_kc_sacct_lv2_s.

        SELECT SUM( amount ) AS amount, oacct_lv2
          FROM @lt_gl_kc AS gl_kc
          GROUP BY oacct_lv2
          ORDER BY oacct_lv2
          INTO CORRESPONDING FIELDS OF TABLE @lt_sum_gl_kc_sacct_lv2_o.

        LOOP AT lt_sum_gl_kc_sacct_lv2_s ASSIGNING FIELD-SYMBOL(<lfs_lv2_kc>).
          READ TABLE lt_sum_gl_kc_sacct_lv2_o INTO DATA(lw_lv2_kc_o)
               WITH KEY oacct_lv2 = <lfs_lv2_kc>-sacct_lv2 BINARY SEARCH.
          IF sy-subrc = 0.
            <lfs_lv2_kc>-amount = abs( <lfs_lv2_kc>-amount ) - abs( lw_lv2_kc_o-amount ).
          ENDIF.
        ENDLOOP.

        DATA lv_dauky_co_n   TYPE zde_amount23.
        DATA lv_dauky_no_n   TYPE zde_amount23.
        DATA lv_trongky_no_n TYPE zde_amount23.
        DATA lv_trongky_co_n TYPE zde_amount23.
        DATA lv_cuoiky_no_n  TYPE zde_amount23.
        DATA lv_cuoiky_co_n  TYPE zde_amount23.

        DATA: lt_zpm02_da_331 TYPE tt_data_zpm02.
        DATA: lt_zrm02_da_131 TYPE tt_data_zpm02.
        DATA: lt_zrm02_da_141 TYPE tt_data_zpm02.
        me->get_data_zpm02_da(
          EXPORTING
            io_request = io_request
            i_gl_acc = '331'
          IMPORTING
            et_table   = lt_zpm02_da_331
        ).

        me->get_data_zrm02_da(
          EXPORTING
            io_request = io_request
            i_gl_acc = '131'
          IMPORTING
            et_table   = lt_zrm02_da_131
        ).

        me->get_data_zpm02_da(
          EXPORTING
            io_request = io_request
             i_gl_acc = '141'
          IMPORTING
            et_table   = lt_zrm02_da_141
        ).

*======== LOOP 1 : chi tiet (zlevel C)
        LOOP AT lt_glaccount INTO DATA(lw_glacc).
          DATA(lw_acc_1) = lw_glacc.

          READ TABLE lt_gl_debit_before INTO DATA(lw_debit_before)
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_dauky_no += lw_debit_before-amount.
          ENDIF.

          READ TABLE lt_gl_credit_before INTO DATA(lw_credit_before)
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_dauky_co += lw_credit_before-amount.
          ENDIF.

          READ TABLE lt_gl_debit_trongky INTO DATA(lw_debit_trongky)
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_trongky_no += lw_debit_trongky-amount.
          ENDIF.

          READ TABLE lt_gl_credit_trongky INTO DATA(lw_credit_trongky)
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_trongky_co += lw_credit_trongky-amount.
          ENDIF.

          lv_re_152_153 += VALUE #( lt_re_152_153[ glaccount = lw_acc_1-glaccount ]-amount
                                    DEFAULT 0 ).

          AT END OF keysubtotal.

            ls_data-uuid         = lv_uuid_fi.
            ls_data-keysubtotal  = lw_acc_1-keysubtotal.
            ls_data-glaccount    = lw_acc_1-glaccount.
            ls_data-account_text = lw_acc_1-account_text.

            lv_dauky = lv_dauky_no + lv_dauky_co.

            READ TABLE lt_sum_gl_kc_sacct INTO DATA(lw_sum_gl_kc_sacct)
                 WITH KEY sacct = lw_acc_1-keysubtotal BINARY SEARCH.
            IF sy-subrc = 0.
              lv_dauky = abs( lv_dauky ) + abs( lw_sum_gl_kc_sacct-amount ) * -1.
            ELSE.
              READ TABLE lt_sum_gl_kc_oacct INTO DATA(lw_sum_gl_kc_oacct)
                   WITH KEY oacct = lw_acc_1-keysubtotal BINARY SEARCH.
              IF sy-subrc = 0.
                READ TABLE lt_gl_debit_before TRANSPORTING NO FIELDS
                     WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
                IF sy-subrc = 0.
                  lv_dauky = abs( lv_dauky ) + abs( lw_sum_gl_kc_oacct-amount ) * -1.
                ELSE.
                  READ TABLE lt_gl_credit_before TRANSPORTING NO FIELDS
                       WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
                  IF sy-subrc = 0.
                    lv_dauky = abs( lv_dauky ) + abs( lw_sum_gl_kc_oacct-amount ) * -1.
                  ENDIF.
                ENDIF.
              ENDIF.
            ENDIF.

            IF lv_dauky > 0.
              ls_data-dauky_no = abs( lv_dauky ).
              ls_data-dauky_co = 0.
            ELSE.
              ls_data-dauky_no = 0.
              ls_data-dauky_co = abs( lv_dauky ).
            ENDIF.

            ls_data-phatsinh_no = lv_trongky_no.
            ls_data-phatsinh_co = lv_trongky_co * -1.

            IF strlen( lw_acc_1-keysubtotal ) >= 3
            AND (    lw_acc_1-keysubtotal(3) = gc_acc_grp_152
                  OR lw_acc_1-keysubtotal(3) = gc_acc_grp_153 ).
              ls_data-phatsinh_no = ls_data-phatsinh_no +  lv_re_152_153 .
              ls_data-phatsinh_co = ls_data-phatsinh_co +  lv_re_152_153 .
            ENDIF.

            lv_cuoiky = ls_data-dauky_no - ls_data-dauky_co
                      + ls_data-phatsinh_no - ls_data-phatsinh_co.
            IF lv_cuoiky > 0.
              ls_data-cuoiky_no = lv_cuoiky.
              ls_data-cuoiky_co = 0.
            ELSE.
              ls_data-cuoiky_no = 0.
              ls_data-cuoiky_co = lv_cuoiky * -1.
            ENDIF.

            lv_dauky_co_n   = ls_data-dauky_co.
            lv_dauky_no_n   = ls_data-dauky_no.
            lv_trongky_no_n = ls_data-phatsinh_no.
            lv_trongky_co_n = ls_data-phatsinh_co.
            lv_cuoiky_no_n  = ls_data-cuoiky_no.
            lv_cuoiky_co_n  = ls_data-cuoiky_co.

            ls_data-t_dauky_co    = zcl_format_amount=>format_amount( i_amount = lv_dauky_co_n   i_currency = 'VND' ).
            ls_data-t_dauky_no    = zcl_format_amount=>format_amount( i_amount = lv_dauky_no_n   i_currency = 'VND' ).
            ls_data-t_phatsinh_no = zcl_format_amount=>format_amount( i_amount = lv_trongky_no_n i_currency = 'VND' ).
            ls_data-t_phatsinh_co = zcl_format_amount=>format_amount( i_amount = lv_trongky_co_n i_currency = 'VND' ).
            ls_data-t_cuoiky_no   = zcl_format_amount=>format_amount( i_amount = lv_cuoiky_no_n  i_currency = 'VND' ).
            ls_data-t_cuoiky_co   = zcl_format_amount=>format_amount( i_amount = lv_cuoiky_co_n  i_currency = 'VND' ).

            lv_total_dauky_co   += ls_data-dauky_co.
            lv_total_dauky_no   += ls_data-dauky_no.
            lv_total_trongky_no += ls_data-phatsinh_no.
            lv_total_trongky_co += ls_data-phatsinh_co.
            lv_total_cuoiky_no  += ls_data-cuoiky_no.
            lv_total_cuoiky_co  += ls_data-cuoiky_co.

            ls_data-group_lv_1 = lw_acc_1-group_lv_1.
            ls_data-group_lv_2 = lw_acc_1-group_lv_2.
            ls_data-zlevel     = 'C'.
            APPEND ls_data TO lt_data.
            CLEAR: lv_dauky_no, lv_dauky_co, lv_trongky_no, lv_trongky_co,
                   lv_cuoiky, lv_re_152_153, ls_data.
          ENDAT.
        ENDLOOP.

        CLEAR: lw_glacc, lw_acc_1.
        DATA(lt_data_lv_c) = lt_data.
        SORT lt_data_lv_c BY group_lv_2.

*======== LOOP 2 : subtotal cap 2 (zlevel B)
        LOOP AT lt_glaccount_level2 INTO lw_glacc.
          lw_acc_1 = lw_glacc.

          READ TABLE lt_gl_debit_before INTO lw_debit_before
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_dauky_no += lw_debit_before-amount.
          ENDIF.

          READ TABLE lt_gl_credit_before INTO lw_credit_before
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_dauky_co += lw_credit_before-amount.
          ENDIF.

          READ TABLE lt_gl_debit_trongky INTO lw_debit_trongky
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_trongky_no += lw_debit_trongky-amount.
          ENDIF.

          READ TABLE lt_gl_credit_trongky INTO lw_credit_trongky
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_trongky_co += lw_credit_trongky-amount.
          ENDIF.

          lv_re_152_153 += VALUE #( lt_re_152_153[ glaccount = lw_acc_1-glaccount ]-amount
                                    DEFAULT 0 ).

          AT END OF keysubtotal.

            ls_data-uuid         = lv_uuid_fi.
            ls_data-keysubtotal  = lw_acc_1-keysubtotal.
            ls_data-glaccount    = lw_acc_1-glaccount.
            ls_data-account_text = lw_acc_1-account_text.

            lv_dauky = lv_dauky_no + lv_dauky_co.

            READ TABLE lt_sum_gl_kc_sacct_lv2_o INTO DATA(lw_sum_gl_kc_sacct_lv2)
                 WITH KEY oacct_lv2 = lw_acc_1-keysubtotal BINARY SEARCH.
            IF sy-subrc = 0.
              lv_dauky = abs( lv_dauky ) + abs( lw_sum_gl_kc_sacct_lv2-amount ) * -1.
            ENDIF.

            IF lv_dauky > 0.
              ls_data-dauky_no = abs( lv_dauky ).
              ls_data-dauky_co = 0.
            ELSE.
              ls_data-dauky_no = 0.
              ls_data-dauky_co = abs( lv_dauky ).
            ENDIF.

            ls_data-phatsinh_no = lv_trongky_no.
            ls_data-phatsinh_co = lv_trongky_co * -1.

            IF strlen( lw_acc_1-keysubtotal ) >= 3
            AND (    lw_acc_1-keysubtotal(3) = gc_acc_grp_152
                  OR lw_acc_1-keysubtotal(3) = gc_acc_grp_153 ).
              ls_data-phatsinh_no = ls_data-phatsinh_no + lv_re_152_153 .
              ls_data-phatsinh_co = ls_data-phatsinh_co +  lv_re_152_153 .
            ENDIF.

            IF (    lw_acc_1-keysubtotal = '3310'
                 OR lw_acc_1-keysubtotal = '1310'
                 OR lw_acc_1-keysubtotal = '1410' ).
              READ TABLE lt_data_lv_c INTO DATA(lw_data_lv_c)
                   WITH KEY group_lv_2 = lw_acc_1-keysubtotal BINARY SEARCH.
              IF sy-subrc = 0.
                DATA(lv_tabix_lv2) = sy-tabix.
                LOOP AT lt_data_lv_c INTO lw_data_lv_c FROM lv_tabix_lv2.
                  IF lw_data_lv_c-group_lv_2 <> lw_acc_1-keysubtotal.
                    EXIT.
                  ELSE.
                    ls_data-cuoiky_no += lw_data_lv_c-cuoiky_no.
                    ls_data-cuoiky_co += lw_data_lv_c-cuoiky_co.
                  ENDIF.
                ENDLOOP.
              ENDIF.
            ELSE.
              lv_cuoiky = ls_data-dauky_no - ls_data-dauky_co
                        + ls_data-phatsinh_no - ls_data-phatsinh_co.
              IF lv_cuoiky > 0.
                ls_data-cuoiky_no = lv_cuoiky.
                ls_data-cuoiky_co = 0.
              ELSE.
                ls_data-cuoiky_no = 0.
                ls_data-cuoiky_co = lv_cuoiky * -1.
              ENDIF.
            ENDIF.

            lv_dauky_co_n   = ls_data-dauky_co.
            lv_dauky_no_n   = ls_data-dauky_no.
            lv_trongky_no_n = ls_data-phatsinh_no.
            lv_trongky_co_n = ls_data-phatsinh_co.
            lv_cuoiky_no_n  = ls_data-cuoiky_no.
            lv_cuoiky_co_n  = ls_data-cuoiky_co.

            ls_data-t_dauky_co    = zcl_format_amount=>format_amount( i_amount = lv_dauky_co_n   i_currency = 'VND' ).
            ls_data-t_dauky_no    = zcl_format_amount=>format_amount( i_amount = lv_dauky_no_n   i_currency = 'VND' ).
            ls_data-t_phatsinh_no = zcl_format_amount=>format_amount( i_amount = lv_trongky_no_n i_currency = 'VND' ).
            ls_data-t_phatsinh_co = zcl_format_amount=>format_amount( i_amount = lv_trongky_co_n i_currency = 'VND' ).
            ls_data-t_cuoiky_no   = zcl_format_amount=>format_amount( i_amount = lv_cuoiky_no_n  i_currency = 'VND' ).
            ls_data-t_cuoiky_co   = zcl_format_amount=>format_amount( i_amount = lv_cuoiky_co_n  i_currency = 'VND' ).

            ls_data-group_lv_1 = lw_acc_1-group_lv_1.
            ls_data-group_lv_2 = lw_acc_1-group_lv_2.
            ls_data-zlevel     = 'B'.
            APPEND ls_data TO lt_data.
            CLEAR: lv_dauky_no, lv_dauky_co, lv_trongky_no, lv_trongky_co,
                   lv_cuoiky, lv_re_152_153, ls_data.
          ENDAT.
        ENDLOOP.

        SORT lt_data_lv_c BY group_lv_1.

*======== LOOP 3 : subtotal cap 1 (zlevel A)
        LOOP AT lt_glaccount_level1 INTO lw_glacc.
          lw_acc_1 = lw_glacc.

          READ TABLE lt_gl_debit_before INTO lw_debit_before
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_dauky_no += lw_debit_before-amount.
          ENDIF.

          READ TABLE lt_gl_credit_before INTO lw_credit_before
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_dauky_co += lw_credit_before-amount.
          ENDIF.

          READ TABLE lt_gl_debit_trongky INTO lw_debit_trongky
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_trongky_no += lw_debit_trongky-amount.
          ENDIF.

          READ TABLE lt_gl_credit_trongky INTO lw_credit_trongky
               WITH KEY glaccount = lw_acc_1-glaccount BINARY SEARCH.
          IF sy-subrc = 0.
            lv_trongky_co += lw_credit_trongky-amount.
          ENDIF.

          lv_re_152_153 += VALUE #( lt_re_152_153[ glaccount = lw_acc_1-glaccount ]-amount
                                    DEFAULT 0 ).

          AT END OF keysubtotal.

            ls_data-uuid         = lv_uuid_fi.
            ls_data-keysubtotal  = lw_acc_1-keysubtotal.
            ls_data-glaccount    = lw_acc_1-glaccount.
            ls_data-account_text = lw_acc_1-account_text.

            lv_dauky = lv_dauky_no + lv_dauky_co.

            READ TABLE lt_sum_gl_kc_sacct_lv1_o INTO DATA(lw_sum_gl_kc_sacct_lv1)
                 WITH KEY oacct_lv1 = lw_acc_1-keysubtotal BINARY SEARCH.
            IF sy-subrc = 0.
              lv_dauky = abs( lv_dauky ) + abs( lw_sum_gl_kc_sacct_lv1-amount ) * -1.
            ENDIF.

            IF lv_dauky > 0.
              ls_data-dauky_no = abs( lv_dauky ).
              ls_data-dauky_co = 0.
            ELSE.
              ls_data-dauky_no = 0.
              ls_data-dauky_co = abs( lv_dauky ).
            ENDIF.

            ls_data-phatsinh_no = lv_trongky_no.
            ls_data-phatsinh_co = lv_trongky_co * -1.

            IF strlen( lw_acc_1-keysubtotal ) >= 3
            AND (    lw_acc_1-keysubtotal(3) = gc_acc_grp_152
                  OR lw_acc_1-keysubtotal(3) = gc_acc_grp_153 ).
              ls_data-phatsinh_no = ls_data-phatsinh_no + lv_re_152_153 .
              ls_data-phatsinh_co = ls_data-phatsinh_co +  lv_re_152_153 .
            ENDIF.

            IF lw_acc_1-keysubtotal = '331' .

**              READ TABLE lt_data_lv_c INTO lw_data_lv_c
**                   WITH KEY group_lv_1 = lw_acc_1-keysubtotal BINARY SEARCH.
**              IF sy-subrc = 0.
**                DATA(lv_tabix_lv1) = sy-tabix.
**                LOOP AT lt_data_lv_c INTO lw_data_lv_c FROM lv_tabix_lv1.
**                  IF lw_data_lv_c-group_lv_1 <> lw_acc_1-keysubtotal.
**                    EXIT.
**                  ELSE.
**                    ls_data-cuoiky_no += lw_data_lv_c-cuoiky_no.
**                    ls_data-cuoiky_co += lw_data_lv_c-cuoiky_co.
**                  ENDIF.
**                ENDLOOP.
**              ENDIF.
              IF lt_zpm02_da_331 IS NOT INITIAL.
                ls_data-dauky_co =  lt_zpm02_da_331[ 1 ]-total_dauki_co_vn.
                ls_data-dauky_no =  lt_zpm02_da_331[ 1 ]-total_dauki_no_vn.
                ls_data-phatsinh_co =  lt_zpm02_da_331[ 1 ]-total_phatsinh_co_vn.
                ls_data-phatsinh_no =  lt_zpm02_da_331[ 1 ]-total_phatsinh_no_vn.
                ls_data-cuoiky_no = lt_zpm02_da_331[ 1 ]-total_cuoiki_no_vn.
                ls_data-cuoiky_co = lt_zpm02_da_331[ 1 ]-total_cuoiki_co_vn.
              ENDIF.
            ELSEIF  lw_acc_1-keysubtotal = '131'.
              IF lt_zrm02_da_131 IS NOT INITIAL.
                ls_data-dauky_co =  lt_zrm02_da_131[ 1 ]-total_dauki_co_vn.
                ls_data-dauky_no =  lt_zrm02_da_131[ 1 ]-total_dauki_no_vn.
                ls_data-phatsinh_co =  lt_zrm02_da_131[ 1 ]-total_phatsinh_co_vn.
                ls_data-phatsinh_no =  lt_zrm02_da_131[ 1 ]-total_phatsinh_no_vn.
                ls_data-cuoiky_no = lt_zrm02_da_131[ 1 ]-total_cuoiki_no_vn.
                ls_data-cuoiky_co = lt_zrm02_da_131[ 1 ]-total_cuoiki_co_vn.
              ENDIF.
            ELSEIF lw_acc_1-keysubtotal = '141'.
              IF lt_zrm02_da_141 IS NOT INITIAL.
                ls_data-dauky_co =  lt_zrm02_da_141[ 1 ]-total_dauki_co_vn.
                ls_data-dauky_no =  lt_zrm02_da_141[ 1 ]-total_dauki_no_vn.
                ls_data-phatsinh_co =  lt_zrm02_da_141[ 1 ]-total_phatsinh_co_vn.
                ls_data-phatsinh_no =  lt_zrm02_da_141[ 1 ]-total_phatsinh_no_vn.
                ls_data-cuoiky_no = lt_zrm02_da_141[ 1 ]-total_cuoiki_no_vn.
                ls_data-cuoiky_co = lt_zrm02_da_141[ 1 ]-total_cuoiki_co_vn.
              ENDIF.
            ELSE.
              lv_cuoiky = ls_data-dauky_no - ls_data-dauky_co
                        + ls_data-phatsinh_no - ls_data-phatsinh_co.
              IF lv_cuoiky > 0.
                ls_data-cuoiky_no = lv_cuoiky.
                ls_data-cuoiky_co = 0.
              ELSE.
                ls_data-cuoiky_no = 0.
                ls_data-cuoiky_co = lv_cuoiky * -1.
              ENDIF.
            ENDIF.

            lv_dauky_co_n   = ls_data-dauky_co.
            lv_dauky_no_n   = ls_data-dauky_no.
            lv_trongky_no_n = ls_data-phatsinh_no.
            lv_trongky_co_n = ls_data-phatsinh_co.
            lv_cuoiky_no_n  = ls_data-cuoiky_no.
            lv_cuoiky_co_n  = ls_data-cuoiky_co.

            ls_data-t_dauky_co    = zcl_format_amount=>format_amount( i_amount = lv_dauky_co_n   i_currency = 'VND' ).
            ls_data-t_dauky_no    = zcl_format_amount=>format_amount( i_amount = lv_dauky_no_n   i_currency = 'VND' ).
            ls_data-t_phatsinh_no = zcl_format_amount=>format_amount( i_amount = lv_trongky_no_n i_currency = 'VND' ).
            ls_data-t_phatsinh_co = zcl_format_amount=>format_amount( i_amount = lv_trongky_co_n i_currency = 'VND' ).
            ls_data-t_cuoiky_no   = zcl_format_amount=>format_amount( i_amount = lv_cuoiky_no_n  i_currency = 'VND' ).
            ls_data-t_cuoiky_co   = zcl_format_amount=>format_amount( i_amount = lv_cuoiky_co_n  i_currency = 'VND' ).

            ls_data-group_lv_1 = lw_acc_1-group_lv_1.
            ls_data-zlevel     = 'A'.
            APPEND ls_data TO lt_data.
            CLEAR: lv_dauky_no, lv_dauky_co, lv_trongky_no, lv_trongky_co,
                   lv_cuoiky, lv_re_152_153, ls_data.
          ENDAT.
        ENDLOOP.

        SORT lt_data BY group_lv_1 group_lv_2 zlevel keysubtotal glaccount.
        CASE lv_display_subtotal.
          WHEN 'LEVEL1'.
            DELETE lt_data WHERE zlevel <> 'A'.
          WHEN 'LEVEL2'.
            DELETE lt_data WHERE ( zlevel <> 'A' AND zlevel <> 'B' ).
          WHEN OTHERS.
            DELETE lt_data WHERE ( ( (  zlevel = 'B' OR zlevel = 'C' )  AND ( group_lv_1 = '331'  OR group_lv_1 = '131'  OR  group_lv_1 = '141' ) ) ).
        ENDCASE.
        DATA lo_logo TYPE REF TO zcl_get_logo_company.
        DATA lv_logo TYPE string.
        lv_company = lw_companycode-low.
        lo_logo = NEW #( ).
        lo_logo->get_logo( EXPORTING iv_company = lv_company IMPORTING lv_logo = lv_logo ).
        IF lv_logo IS INITIAL.
          lo_logo->get_logo( EXPORTING iv_company = '1000' IMPORTING lv_logo = lv_logo ).
        ENDIF.

        lv_xml = |<Header>|.
        lv_xml = lv_xml && |<Logo>{ lv_logo }</Logo>|.
        lv_xml = lv_xml && |<CompanyName>{ escape( val = ls_compnay-tencty_vn format = cl_abap_format=>e_xml_text ) }</CompanyName>|.
        lv_xml = lv_xml && |<CompanyAddress>{ escape( val = ls_compnay-diachi_vn format = cl_abap_format=>e_xml_text ) }</CompanyAddress>|.
        lv_xml = lv_xml && |<CompanyTaxNumber>{ escape( val = ls_compnay-mst format = cl_abap_format=>e_xml_text ) }</CompanyTaxNumber>|.

        DATA lv_tu_ky      TYPE string.
        DATA lv_tu_ngay_t  TYPE string.
        DATA lv_den_ngay_t TYPE string.
        IF lw_report_period-high IS INITIAL.
          lv_tu_ngay_t = |{ lw_report_period-low+6(2) }.{ lw_report_period-low+4(2) }.{ lw_report_period-low+0(4) }|.
          lv_tu_ky     = |Từ ngày :{ lv_tu_ngay_t }|.
        ELSE.
          lv_tu_ngay_t  = |{ lw_report_period-low+6(2) }.{ lw_report_period-low+4(2) }.{ lw_report_period-low+0(4) }|.
          lv_den_ngay_t = |{ lw_report_period-high+6(2) }.{ lw_report_period-high+4(2) }.{ lw_report_period-high+0(4) }|.
          lv_tu_ky      = |Từ ngày { lv_tu_ngay_t } đến ngày { lv_den_ngay_t } |.
        ENDIF.

        lv_xml = lv_xml && |<FromPeriod>{ escape( val = lv_tu_ky format = cl_abap_format=>e_xml_text ) }</FromPeriod>|.
        lv_xml = lv_xml && |<Data>|.
        LOOP AT lt_data INTO ls_data.
          lv_xml = lv_xml && |<Item>|.
          lv_xml = lv_xml && |<KeySubtotal>{ ls_data-keysubtotal }</KeySubtotal>|.
          lv_xml = lv_xml && |<GlAccount>{ ls_data-glaccount }</GlAccount>|.
          lv_xml = lv_xml && |<GlAccountName>{ escape( val = ls_data-account_text format = cl_abap_format=>e_xml_text ) }</GlAccountName>|.
          lv_xml = lv_xml && |<DauKyNo>{ ls_data-t_dauky_no }</DauKyNo>|.
          lv_xml = lv_xml && |<DauKyCo>{ ls_data-t_dauky_co }</DauKyCo>|.
          lv_xml = lv_xml && |<PhatSinhNo>{ ls_data-t_phatsinh_no }</PhatSinhNo>|.
          lv_xml = lv_xml && |<PhatSinhCo>{ ls_data-t_phatsinh_co }</PhatSinhCo>|.
          lv_xml = lv_xml && |<CuoikyNo>{ ls_data-t_cuoiky_no }</CuoikyNo>|.
          lv_xml = lv_xml && |<CuoikyCo>{ ls_data-t_cuoiky_co }</CuoikyCo>|.
          lv_xml = lv_xml && |<Zlevel>{ ls_data-zlevel }</Zlevel>|.
          lv_xml = lv_xml && |</Item>|.
        ENDLOOP.
        lv_xml = lv_xml && |</Data>|.
        lv_xml = lv_xml && |<TotalDaukyCo>{ lv_total_dauky_co }</TotalDaukyCo>|.
        lv_xml = lv_xml && |<TotalDaukyNo>{ lv_total_dauky_no }</TotalDaukyNo>|.
        lv_xml = lv_xml && |<TotalTrongkyCo>{ lv_total_trongky_co }</TotalTrongkyCo>|.
        lv_xml = lv_xml && |<TotalTrongkyNo>{ lv_total_trongky_no }</TotalTrongkyNo>|.
        lv_xml = lv_xml && |<TotalCuoikyCo>{ lv_total_cuoiky_co }</TotalCuoikyCo>|.
        lv_xml = lv_xml && |<TotalCuoikyNo>{ lv_total_cuoiky_no }</TotalCuoikyNo>|.
        lv_xml = lv_xml && |<NguoiLap>{ escape( val = lw_nguoi_lap-low format = cl_abap_format=>e_xml_text ) }</NguoiLap>|.
        lv_xml = lv_xml && |<KeToan>{ escape( val = lw_ke_toan-low format = cl_abap_format=>e_xml_text ) }</KeToan>|.
        lv_xml = lv_xml && |<GiamDoc>{ escape( val = lw_giam_doc-low format = cl_abap_format=>e_xml_text ) }</GiamDoc>|.
        lv_xml = lv_xml && |</Header>|.

        DATA(lv_xstring) = xco_cp=>string( lv_xml )->as_xstring( xco_cp_character=>code_page->utf_8 )->value.

        DATA ls_template TYPE zcl_fp_tmpl_store_client=>ty_abap_template.
        TRY.
            DATA(lo_store) = NEW zcl_fp_tmpl_store_client(
                                   iv_service_instance_name   = 'ZADSTEMPLSTORE'
                                   iv_use_destination_service = abap_false ).
            ls_template = lo_store->get_template_by_tcode( iv_tcode = 'ZGL02' ).
          CATCH zcx_fp_tmpl_store_error INTO DATA(lx_error_1).
            DATA(lv_err_1) = lx_error_1->get_text( ).
        ENDTRY.

        DATA lv_pdf TYPE xstring.
        TRY.
            cl_fp_ads_util=>render_pdf(
              EXPORTING iv_xml_data     = lv_xstring
                        iv_xdp_layout   = ls_template-xdp_template
                        iv_locale       = 'de_DE'
                        is_options      = VALUE #( trace_level = 0 )
              IMPORTING ev_pdf          = lv_pdf
                        ev_pages        = DATA(ev_pages)
                        ev_trace_string = DATA(ev_trace_string) ).
          CATCH cx_fp_ads_util INTO DATA(lx_error2).
            DATA(lv_err2) = lx_error2->get_text( ).
        ENDTRY.

        ls_header-uuid = lv_uuid_fi.
        CLEAR ls_data.

        ls_data-t_dauky_co    = zcl_format_amount=>format_amount( i_amount = lv_total_dauky_co   i_currency = 'VND' ).
        ls_data-t_dauky_no    = zcl_format_amount=>format_amount( i_amount = lv_total_dauky_no   i_currency = 'VND' ).
        ls_data-t_phatsinh_no = zcl_format_amount=>format_amount( i_amount = lv_total_trongky_no i_currency = 'VND' ).
        ls_data-t_phatsinh_co = zcl_format_amount=>format_amount( i_amount = lv_total_trongky_co i_currency = 'VND' ).
        ls_data-t_cuoiky_no   = zcl_format_amount=>format_amount( i_amount = lv_total_cuoiky_no  i_currency = 'VND' ).
        ls_data-t_cuoiky_co   = zcl_format_amount=>format_amount( i_amount = lv_total_cuoiky_co  i_currency = 'VND' ).
        ls_data-account_text  = 'Tổng cộng' ##NO_TEXT.
        ls_data-zlevel        = 'D'.
        APPEND ls_data TO lt_data.
        CLEAR ls_data.

        DATA lt_excel TYPE gtt_excel.
        APPEND VALUE #(
          h_company_name       = ls_compnay-tencty_vn
          h_company_add        = ls_compnay-diachi_vn
          h_company_mst        = ls_compnay-mst
          h_title_vn           = 'BẢNG CÂN ĐỐI SỐ PHÁT SINH TÀI KHOẢN'
          h_title_subtitle     = lv_tu_ky
          h_donvitinh          = 'Đơn vị tính: VND'
          i_title_taikhoan     = 'Tài khoản'
          i_title_tentaikhoan  = 'Tên tài khoản'
          i_title_dk_no        = 'Nợ'
          i_title_dk_co        = 'Có'
          i_title_ps_no        = 'Nợ'
          i_title_ps_co        = 'Có'
          i_title_ck_no        = 'Nợ'
          i_title_ck_co        = 'Có'
          i_title_dk           = 'Số dư đầu kỳ (VNĐ)'
          i_title_ps           = 'Phát sinh trong kỳ (VNĐ)'
          i_title_ck           = 'Số dư cuối kỳ (VNĐ)'
          item                 = lt_data
          f_ngaythangnam       = 'Ngày ... Tháng ... Năm ...'
          f_title_nguoilap     = 'Ngưọi lập'
          f_title_ketoantruong = 'Kế toán trưởng'
          f_title_tonggiamdoc  = 'Tổng giám đốc'
          f_nguoilap           = lw_nguoi_lap-low
          f_ketoantruong       = lw_ke_toan-low
          f_tonggiamdoc        = lw_giam_doc-low ) TO lt_excel.

        DATA lv_excel    TYPE zde_attachment_tmpl.
        DATA lv_filename TYPE string.
        DATA lv_mimetype TYPE string.
        me->create_excel(
          EXPORTING i_data     = lt_excel
          IMPORTING e_excel    = lv_excel
                    e_filename = lv_filename
                    e_mimetype = lv_mimetype ).

        ls_header-companycode    = lv_company.
        ls_header-fiscalperiod   = lw_report_period-low.
        ls_header-fiscalyear     = lw_report_year-low.
        ls_header-attachment     = lv_pdf.
        ls_header-mimetype       = 'application/pdf'.
        ls_header-filename       = |{ cl_abap_context_info=>get_system_date( ) }_{ cl_abap_context_info=>get_system_time( ) }.pdf|.
        ls_header-attachment_exc = lv_excel.
        ls_header-mimetype_exc   = lv_mimetype.
        ls_header-filename_exc   = lv_filename.
        APPEND ls_header TO lt_header.

        DATA(lo_saver) = NEW zcl_save_pdf_zgl02( ).
        lo_saver->save_pdf(
          iv_reportid = gc_report_id_pdf
          iv_objectid = lv_uuid_fi
          iv_pdf      = lv_pdf ).

      ELSE.
        MOVE-CORRESPONDING lw_pdf TO ls_header.
        SELECT SINGLE *
          FROM zr_tbfile_export
          WHERE reportid = 'ZGL02_EXC'
          INTO @DATA(ls_excel).
        ls_header-attachment_exc = ls_excel-attachment.
        ls_header-mimetype_exc   = ls_excel-mimetype.
        ls_header-filename_exc   = ls_excel-filename.
        APPEND ls_header TO lt_header.
        CLEAR ls_header.
      ENDIF.
    ENDIF.

    io_response->set_data( lt_header ).

    IF io_request->is_total_numb_of_rec_requested( ).
      io_response->set_total_number_of_records( lines( lt_header ) ).
    ENDIF.
  ENDMETHOD.


  METHOD authorization.
    AUTHORITY-CHECK OBJECT 'F_BKPF_BUK' ##AUTH_FLD_MISSING
      ID 'BUKRS' FIELD i_company.
    IF sy-subrc = 0.
      e_allow = 'X'.
    ELSE.
      e_allow = ''.
    ENDIF.
  ENDMETHOD.


  METHOD create_excel.
    DATA: lo_excel    TYPE REF TO zcl_export_excel_xlsx,
          lv_report   TYPE char72 VALUE 'ZGL02',
          lv_template TYPE char72 VALUE 'ZGL02_EXC',
          lv_filename TYPE string VALUE 'ZGL02.xlsx',
          lv_mimetype TYPE string VALUE 'application/vnd.ms-excel'.

    DATA lv_excel TYPE zde_attachment_tmpl.

    lo_excel = NEW #( ).
    lo_excel->export_excel(
      EXPORTING iv_template = lv_template
                iv_report   = lv_report
                it_data     = i_data
                iv_generate = ''
      IMPORTING lv_context  = lv_excel ).

    SELECT SINGLE report_id
      FROM ztb_file_export
      WHERE report_id = @lv_template
      INTO @DATA(lv_exist).

    IF lv_exist IS INITIAL.
      MODIFY ENTITIES OF zr_tbfile_export
        ENTITY zrtbfileexport
        CREATE AUTO FILL CID FIELDS ( reportid template attachment filename mimetype )
        WITH VALUE #( ( reportid   = lv_template
                        template   = lv_template
                        filename   = lv_filename
                        mimetype   = lv_mimetype
                        attachment = lv_excel ) )
        MAPPED   DATA(ls_mapped_cr)
        REPORTED DATA(ls_reported_cr)
        FAILED   DATA(ls_failed_cr).
    ELSE.
      MODIFY ENTITIES OF zr_tbfile_export
        ENTITY zrtbfileexport
        UPDATE FIELDS ( attachment filename mimetype )
        WITH VALUE #( ( reportid   = lv_template
                        template   = lv_template
                        filename   = lv_filename
                        mimetype   = lv_mimetype
                        attachment = lv_excel ) )
        MAPPED   DATA(ls_mapped_update)
        REPORTED DATA(ls_reported_update)
        FAILED   DATA(ls_failed_update).
    ENDIF.
    COMMIT ENTITIES.

    e_excel    = lv_excel.
    e_filename = lv_filename.
    e_mimetype = lv_mimetype.
  ENDMETHOD.


  METHOD get_acc_doc_wa.
    DATA lt_check TYPE tt_check.

    SELECT zlow
      FROM zc_einv_var_i
      WHERE variantname = 'ZGL02_TK_CHUYENKHO'
      INTO TABLE @DATA(lt_zgl02_tk_chuyenkho).

    DATA lv_condition TYPE string.
    IF lt_zgl02_tk_chuyenkho IS NOT INITIAL.
      lv_condition = lt_zgl02_tk_chuyenkho[ 1 ]-zlow.
    ENDIF.

    SELECT gl_data~accountingdocument,
           gl_data~glaccount
      FROM i_glaccountlineitemrawdata AS gl_data
      LEFT JOIN i_journalentry AS bkpf
             ON  bkpf~companycode        = gl_data~companycode
             AND bkpf~fiscalyear         = gl_data~fiscalyear
             AND bkpf~accountingdocument = gl_data~accountingdocument
      WHERE left( gl_data~glaccount , 3 ) = @lv_condition
        AND bkpf~accountingdocumenttype   = 'WA'
        AND gl_data~sourceledger          = '0L'
        AND gl_data~companycode           = @iv_com_code
      INTO TABLE @lt_check.

    SORT lt_check BY accountingdocument.
    DELETE ADJACENT DUPLICATES FROM lt_check COMPARING accountingdocument.

    DATA(lt_check_1) = lt_check.
    LOOP AT lt_check_1 INTO DATA(lw_check1).
      SELECT COUNT( accountingdocument ) AS count_line
        FROM i_glaccountlineitemrawdata
        WHERE accountingdocument = @lw_check1-accountingdocument
          AND sourceledger       = '0L'
          AND companycode        = @iv_com_code
        INTO @DATA(lv_line_doc).

      SELECT COUNT( accountingdocument ) AS count_line
        FROM i_glaccountlineitemrawdata AS gl_data
        WHERE left( gl_data~glaccount , 3 ) = @lv_condition
          AND sourceledger                  = '0L'
          AND companycode                   = @iv_com_code
          AND accountingdocument            = @lw_check1-accountingdocument
        INTO @DATA(lv_line_doc_out).

      IF lv_line_doc <> lv_line_doc_out.
        DELETE lt_check WHERE accountingdocument = lw_check1-accountingdocument.
      ENDIF.
    ENDLOOP.

    e_table = lt_check.
  ENDMETHOD.


  METHOD get_gl_acc_cl.
    SELECT companycode,
           accountingdocument,
           fiscalyear
      FROM zi_glacc_cl_zgl02
      WHERE companycode = @i_com
        AND fiscalyear  = @i_year
      INTO TABLE @DATA(lt_gl_cl).
    e_table = CORRESPONDING #( lt_gl_cl ).
  ENDMETHOD.


  METHOD get_re_152_153.
*---- TH2 : (1*) = SUM chung tu RE / ben Co / TK 152*,153* trong ky
    CLEAR et_amount.

    SELECT gl_data~glaccount,
           SUM( gl_data~amountincompanycodecurrency ) AS amount
      FROM i_glaccountlineitemrawdata AS gl_data
      LEFT JOIN i_journalentry AS bkpf
             ON  bkpf~companycode        = gl_data~companycode
             AND bkpf~fiscalyear         = gl_data~fiscalyear
             AND bkpf~accountingdocument = gl_data~accountingdocument
      WHERE gl_data~companycode     IN @it_companycode
        AND gl_data~glaccount       IN @it_glaccount
        AND gl_data~postingdate     IN @it_period
        AND gl_data~fiscalyear      =  @iv_fiscalyear
        AND gl_data~sourceledger    =  '0L'
        AND gl_data~debitcreditcode =  'H'
        AND bkpf~accountingdocumenttype = 'RE'
        AND ( gl_data~glaccount LIKE '152%' OR gl_data~glaccount LIKE '153%' )
      GROUP BY gl_data~glaccount
      INTO TABLE @et_amount.
  ENDMETHOD.

  METHOD get_data_zpm02_da.
    TYPES: BEGIN OF ty_lines,
             BEGIN OF items,
               companycode                TYPE string,
               fiscalyear                 TYPE string,
               object_id                  TYPE uuid,
               postingdate_fromto         TYPE string,
               glaccount                  TYPE string,
               balancetransactioncurrency TYPE waers,
               companycodecurrency        TYPE waers,

               "-- about supplier
               supplier                   TYPE string,
               suppliercode               TYPE string,
               suppliername               TYPE string,
               supplieraccountgroup       TYPE string,

               dauki_no_nt_fm             TYPE string,
               dauki_no_vn_fm             TYPE string,
               dauki_co_nt_fm             TYPE string,
               dauki_co_vn_fm             TYPE string,
               phatsinh_no_nt_fm          TYPE string,
               phatsinh_no_vn_fm          TYPE string,
               phatsinh_co_nt_fm          TYPE string,
               phatsinh_co_vn_fm          TYPE string,
               cuoiki_no_nt_fm            TYPE string,
               cuoiki_no_vn_fm            TYPE string,
               cuoiki_co_nt_fm            TYPE string,
               cuoiki_co_vn_fm            TYPE string,

               "-- exc
               dauki_no_nt                TYPE zde_amount,
               dauki_no_vn                TYPE zde_amount,
               dauki_co_nt                TYPE zde_amount,
               dauki_co_vn                TYPE zde_amount,
               phatsinh_no_nt             TYPE zde_amount,
               phatsinh_no_vn             TYPE zde_amount,
               phatsinh_co_nt             TYPE zde_amount,
               phatsinh_co_vn             TYPE zde_amount,
               cuoiki_no_nt               TYPE zde_amount,
               cuoiki_no_vn               TYPE zde_amount,
               cuoiki_co_nt               TYPE zde_amount,
               cuoiki_co_vn               TYPE zde_amount,
               zlevel                     TYPE char03,
             END OF items,
           END OF ty_lines.

    "-- table type item line PDF
    TYPES tt_zpm02_lines TYPE STANDARD TABLE OF ty_lines WITH EMPTY KEY.
    "-- structure header PDF
    TYPES: BEGIN OF ty_data,
             companycode          TYPE string,
             fiscalyear           TYPE string,
             postingdate_fromto   TYPE string,
             glaccount_1line      TYPE string,
             currentdate          TYPE string,

             "-- about company
             compname             TYPE string,
             compadd              TYPE string,
             compmst              TYPE string,

             nguoilap             TYPE string,
             ketoan               TYPE string,
             giamdoc              TYPE string,
             object_id            TYPE uuid,

*             "-- items
*             items                TYPE tt_zpm02_lines,
             "-- sum total
             total_dauki_no_nt    TYPE p LENGTH 13 DECIMALS 2,
             total_dauki_no_vn    TYPE p LENGTH 13 DECIMALS 2,
             total_dauki_co_nt    TYPE p LENGTH 13 DECIMALS 2,
             total_dauki_co_vn    TYPE p LENGTH 13 DECIMALS 2,

             total_phatsinh_no_nt TYPE p LENGTH 13 DECIMALS 2,
             total_phatsinh_no_vn TYPE p LENGTH 13 DECIMALS 2,
             total_phatsinh_co_nt TYPE p LENGTH 13 DECIMALS 2,
             total_phatsinh_co_vn TYPE p LENGTH 13 DECIMALS 2,

             total_cuoiki_no_nt   TYPE p LENGTH 13 DECIMALS 2,
             total_cuoiki_no_vn   TYPE p LENGTH 13 DECIMALS 2,
             total_cuoiki_co_nt   TYPE p LENGTH 13 DECIMALS 2,
             total_cuoiki_co_vn   TYPE p LENGTH 13 DECIMALS 2,
           END OF ty_data.



    " Filter bar
    DATA(ro_filter) = io_request->get_filter(  ).
    TRY.
        DATA(lt_range) = ro_filter->get_as_ranges(  ).
      CATCH cx_rap_query_filter_no_range ##NO_HANDLER.
    ENDTRY.

    DATA lr_supplier_range TYPE RANGE OF lifnr.
    IF lt_range IS NOT INITIAL.
      LOOP AT lt_range INTO DATA(ls_range).
        CASE ls_range-name.
          WHEN 'COMPANYCODE'.
            DATA(lr_compcode_range) = ls_range-range.
          WHEN 'SUPPLIERACCOUNTGROUP'.
            DATA(lr_supaccgrp_range) = ls_range-range.
*          WHEN 'SUPPLIER'.
*            LOOP AT ls_range-range ASSIGNING FIELD-SYMBOL(<ls_any_range>).
*              APPEND VALUE #( sign = <ls_any_range>-sign
*                              option = <ls_any_range>-option
*                              low = |{ <ls_any_range>-low ALPHA = IN }|
*                              high = |{ <ls_any_range>-high ALPHA = IN }| ) TO lr_supplier_range.
*            ENDLOOP.
          WHEN 'GLACCOUNT'.
            DATA(lr_glaccount_range) = ls_range-range.
*          WHEN 'BALANCETRANSACTIONCURRENCY'.
*            DATA(lr_cuki_range) = ls_range-range.
          WHEN 'FISCALPERIOD'.
            DATA(lr_postingdate_range) = ls_range-range.
          WHEN 'FISCALYEAR'.
            DATA(lr_fiscalyear_range) = ls_range-range.
*          WHEN 'NGUOILAP'.
*            DATA(lr_nguoilap) = ls_range-range.
*          WHEN 'KETOAN'.
*            DATA(lr_ketoan) = ls_range-range.
*          WHEN 'GIAMDOC'.
*            DATA(lr_giamdoc) = ls_range-range.
          WHEN 'IS_CLRDOC'.
            IF ls_range-range IS NOT INITIAL.
              DATA(l_isclrdoc) = ls_range-range[ 1 ]-low.
            ENDIF.
*
*            "-- pdf
*          WHEN 'OBJECT_ID'.
*            DATA(lr_object_id) = ls_range-range.
        ENDCASE.
      ENDLOOP.
    ENDIF.
    CLEAR: lr_glaccount_range.
   IF i_gl_acc = '331'.
      APPEND VALUE #( sign = 'I' option = 'CP' low = '331*' high = '' ) TO lr_glaccount_range.
    ELSE.
      APPEND VALUE #( sign = 'I' option = 'CP' low = '141*' high = '' ) TO lr_glaccount_range.
    ENDIF.
*    "-- Check pdf ? --"
*    IF lr_object_id IS NOT INITIAL.
*      SELECT
*      *
*      FROM ztb_pdf_zpm02
*      WHERE object_id IN @lr_object_id
*      ORDER BY object_id
*      INTO TABLE @DATA(lt_pdf).
*
*      SELECT
*        *
*        FROM ztb_fifa_excel
*        WHERE object_id IN @lr_object_id
*        AND report_id = 'ZPM02_DA'
*        ORDER BY object_id
*        INTO TABLE @DATA(lt_excel).
*    ENDIF.

    DATA(lv_currdate) = cl_abap_context_info=>get_system_date(  ).
    DATA(lv_current_date) = |Ngày { lv_currdate+6(2) } Tháng { lv_currdate+4(2) } Năm { lv_currdate+0(4) }|.


    " Begin: Fill data in to itab ouput
*    IF lt_pdf IS INITIAL.
    "-- Get parameter input
    DATA: lv_postingdate_from_fm TYPE string,
          lv_postingdate_to_fm   TYPE string,
          lv_date_from_fm        TYPE string,
          lv_date_to_fm          TYPE string.

    READ TABLE lr_postingdate_range INTO DATA(ls_date) INDEX 1.
    IF sy-subrc = 0.
      DATA(lv_prev_postingdate) =  ls_date-low. "|{ ls_date-low+0(4) }-{ ls_date-low+4(2) }-{ ls_date-low+6(2) }|.
      DATA(lv_next_postingdate) =  ls_date-high. "|{ ls_date-high+0(4) }-{ ls_date-high+4(2) }-{ ls_date-high+6(2) }|.
    ENDIF.

    IF lv_prev_postingdate IS NOT INITIAL.
      lv_postingdate_from_fm = |{ lv_prev_postingdate+6(2) }-{ lv_prev_postingdate+4(2) }-{ lv_prev_postingdate+0(4) }|.
      lv_date_from_fm        = |{ lv_prev_postingdate+6(2) }/{ lv_prev_postingdate+4(2) }/{ lv_prev_postingdate+0(4) }|.
    ELSE.
    ENDIF.

    IF lv_next_postingdate IS NOT INITIAL.
      lv_postingdate_to_fm = |{ lv_next_postingdate+6(2) }-{ lv_next_postingdate+4(2) }-{ lv_next_postingdate+0(4) }|.
      lv_date_to_fm        = |{ lv_next_postingdate+6(2) }/{ lv_next_postingdate+4(2) }/{ lv_next_postingdate+0(4) }|.
    ELSE.
    ENDIF.

    "------------------------------------ End: Màn hình tham số nhập  ------------------------------------"

    "------------------------------------ Begin: Get data processing ------------------------------------"
    " Begin: include TOP
    DATA: lt_data TYPE TABLE OF ty_data,
          ls_data TYPE ty_data.

    DATA: lt_lines TYPE TABLE OF ty_lines,
          ls_lines TYPE ty_lines.
    DATA: lt_header TYPE TABLE OF zfa_i_zpm02n,
          ls_header TYPE zfa_i_zpm02n.
    " End: include TOP

    " Begin: Processing data from CDS
    "-----------------------------------------------"
    "-- Tài khoản
    SELECT view_entity~companycode,
      view_entity~compname,
      view_entity~compadd,
      view_entity~compmst,
      view_entity~ledger,

      view_entity~supplieraccountgroup,
      view_entity~fiscalyear,
      view_entity~supplier,
      view_entity~suppliername,
      view_entity~ismarkedforarchiving,

      journalentryitem~glaccount,
      view_entity~glaccountlongname
    FROM zfa_i_zpm02n_view AS view_entity
    INNER JOIN i_journalentryitem AS journalentryitem
            ON view_entity~companycode  = journalentryitem~companycode
           AND view_entity~fiscalyear   = journalentryitem~fiscalyear
           AND view_entity~glaccount    = journalentryitem~glaccount
           AND journalentryitem~ledger  =  view_entity~ledger
           AND journalentryitem~supplier =  view_entity~supplier
    WHERE
*            journalentryitem~balancetransactioncurrency IN @lr_cuki_range AND
          journalentryitem~postingdate IN @lr_postingdate_range
      AND view_entity~companycode          IN @lr_compcode_range
      AND view_entity~fiscalyear           IN @lr_fiscalyear_range
      AND view_entity~supplieraccountgroup IN @lr_supaccgrp_range
      AND view_entity~glaccount            IN @lr_glaccount_range
      AND view_entity~supplier             IN @lr_supplier_range
      AND view_entity~ismarkedforarchiving IS INITIAL
    GROUP BY view_entity~companycode,view_entity~fiscalyear,
             view_entity~compname,
             view_entity~compadd,
             view_entity~compmst,
             view_entity~ledger,
             view_entity~supplier,
             view_entity~supplieraccountgroup,
             view_entity~suppliername,
             view_entity~ismarkedforarchiving,
             journalentryitem~glaccount,
             view_entity~glaccountlongname
    INTO TABLE @DATA(lt_about_glaccount).

    SELECT view_entity~companycode,
        view_entity~compname,
        view_entity~compadd,
        view_entity~compmst,
        view_entity~ledger,

        view_entity~supplieraccountgroup,
         view_entity~fiscalyear,
        view_entity~supplier,
        view_entity~suppliername,
        view_entity~ismarkedforarchiving,

        journalentryitem~glaccount,
        view_entity~glaccountlongname
      FROM zfa_i_zpm02n_view AS view_entity
      INNER JOIN i_journalentryitem AS journalentryitem
              ON view_entity~companycode   = journalentryitem~companycode
             AND view_entity~glaccount     = journalentryitem~glaccount
             AND journalentryitem~ledger   =  view_entity~ledger
             AND journalentryitem~supplier =  view_entity~supplier
      WHERE
            journalentryitem~postingdate < @lv_prev_postingdate
        AND view_entity~companycode          IN @lr_compcode_range
        AND view_entity~supplieraccountgroup IN @lr_supaccgrp_range
        AND view_entity~glaccount            IN @lr_glaccount_range
        AND view_entity~supplier             IN @lr_supplier_range
        AND view_entity~ismarkedforarchiving IS INITIAL
      GROUP BY view_entity~companycode,view_entity~fiscalyear,
               view_entity~compname,
               view_entity~compadd,
               view_entity~compmst,
               view_entity~ledger,
               view_entity~supplier,
               view_entity~supplieraccountgroup,
               view_entity~ismarkedforarchiving,
               view_entity~suppliername,
               journalentryitem~glaccount,
               view_entity~glaccountlongname
      APPENDING TABLE @lt_about_glaccount.

    IF lt_about_glaccount IS INITIAL.
      EXIT.
    ENDIF.

    .

    "-- GLACCOUNT 1 LINE --"
    DATA lv_glacc_grp TYPE string.
    SORT lt_about_glaccount BY companycode supplieraccountgroup supplier glaccount.
    DELETE ADJACENT DUPLICATES FROM lt_about_glaccount COMPARING companycode supplieraccountgroup supplier glaccount.

    IF    lr_glaccount_range IS INITIAL.
      lv_glacc_grp = |Tài khoản: All|.
    ELSE.

      SELECT gl~glaccount,
             gl~glaccountlongname
       FROM i_glaccounttext AS gl
       WHERE 'YCOA' = gl~chartofaccounts
         AND  gl~glaccount IN @lr_glaccount_range
       GROUP BY gl~glaccount, gl~glaccountlongname
       ORDER BY gl~glaccount
      INTO TABLE @DATA(lt_1line_gl).

      LOOP AT lt_1line_gl INTO DATA(ls_grp_glacc).
        DATA(glaccountname) = |{ ls_grp_glacc-glaccount }-{ ls_grp_glacc-glaccountlongname }|.
        lv_glacc_grp = |{ lv_glacc_grp }; { glaccountname }|.
        CLEAR: ls_grp_glacc.
      ENDLOOP.

      SHIFT lv_glacc_grp LEFT BY 2 PLACES.
      lv_glacc_grp = |Tài khoản: { lv_glacc_grp }|.
    ENDIF.

    "-----------------------------------------------"

    TYPES: BEGIN OF ty_sodu,
             supplieraccountgroup       TYPE ktokk,
             supplier                   TYPE lifnr,
             suppliername               TYPE string,
             glaccount                  TYPE string,
             balance                    TYPE p LENGTH 13 DECIMALS 2,
             balancetransactioncurrency TYPE waers,
             amountcompcode             TYPE p LENGTH 13 DECIMALS 2,
             companycodecurrency        TYPE waers,
             typesodu                   TYPE string,
           END OF ty_sodu.
    DATA lt_sodu TYPE TABLE OF ty_sodu.


    "-----------------------------------------------"
    "- Đầu kì
    SELECT gl_account~supplieraccountgroup,
           gl_account~supplier,
           gl_account~suppliername,
           gl_account~glaccount,
           SUM( journalentryitem~amountinbalancetransaccrcy ) AS balance,
           journalentryitem~balancetransactioncurrency,
           SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode ,
           journalentryitem~companycodecurrency,
           'DK' AS typesodu
     FROM @lt_about_glaccount AS gl_account
     INNER JOIN i_journalentryitem AS journalentryitem
             ON gl_account~companycode = journalentryitem~companycode
            AND gl_account~ledger      = journalentryitem~ledger
            AND gl_account~glaccount   = journalentryitem~glaccount
            AND gl_account~supplier    =  journalentryitem~supplier
    INNER JOIN i_journalentry AS journalentry
            ON journalentryitem~companycode        = journalentry~companycode
           AND journalentryitem~accountingdocument = journalentry~accountingdocument
    WHERE journalentryitem~postingdate < @lv_prev_postingdate
*        AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
    GROUP BY gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
             gl_account~glaccount,
             journalentryitem~balancetransactioncurrency,
             journalentryitem~companycodecurrency
    ORDER BY gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~glaccount
    INTO TABLE @DATA(lt_dk).

    "- Sum Đầu kì
    SELECT a~supplieraccountgroup,
           a~supplier,
           a~suppliername,
*             a~glaccount,
           SUM( a~balance ) AS balance,
           a~balancetransactioncurrency,
           SUM( a~amountcompcode ) AS amountcompcode ,
           a~companycodecurrency,
           a~typesodu
    FROM @lt_dk AS a
    GROUP BY a~supplieraccountgroup,
             a~supplier,
             a~suppliername,
*               a~glaccount,
             a~balancetransactioncurrency,
             a~companycodecurrency,
             a~typesodu
    ORDER BY a~supplieraccountgroup,
             a~supplier ", a~glaccount
    INTO CORRESPONDING FIELDS OF TABLE @lt_sodu.

    "-----------------------------------------------"
    "-- Phát sinh từ [App] Manage Supplier Line Items
    "------------------------ NaVTT/ 03.04.2026/ Phát sinh nợ check reversed -----------------------"
    IF l_isclrdoc = abap_true.
      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
*               gl_account~glaccount,
             journalentryitem~postingdate,
              SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy ,
              journalentryitem~balancetransactioncurrency,
              'PS_NO' AS typesodu,
              journalentryitem~isreversal,
              journalentryitem~debitcreditcode,
              SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
              journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
         FROM @lt_about_glaccount AS gl_account
         INNER JOIN i_journalentryitem AS journalentryitem
                 ON gl_account~companycode = journalentryitem~companycode
                AND gl_account~ledger      = journalentryitem~ledger
                AND gl_account~glaccount   = journalentryitem~glaccount
                AND gl_account~supplier    = journalentryitem~supplier
          INNER JOIN i_journalentry AS journalentry
                  ON journalentryitem~companycode        = journalentry~companycode
                 AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                 AND journalentryitem~accountingdocument = journalentry~accountingdocument
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*              AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
            AND journalentryitem~ledger = '0L'
            AND ( journalentryitem~financialaccounttype = 'K' OR
                ( journalentryitem~accountingdocumenttype = 'SA' AND
                  journalentryitem~supplier IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
            AND journalentryitem~debitcreditcode = 'S'
            AND journalentryitem~isreversal IS NOT INITIAL
          GROUP BY gl_account~supplieraccountgroup,
                   gl_account~supplier,
                   gl_account~suppliername,
*                     gl_account~glaccount,
                   journalentryitem~balancetransactioncurrency,
                   journalentryitem~postingdate,
                   journalentryitem~isreversal,
                   journalentryitem~debitcreditcode,
                   journalentryitem~companycodecurrency,
                   journalentryitem~accountingdocument,
                   journalentry~reversalreferencedocument,
                   journalentryitem~fiscalperiod
          ORDER BY gl_account~supplieraccountgroup,
                   gl_account~supplier,
*                     gl_account~glaccount,
                   journalentryitem~balancetransactioncurrency
       INTO TABLE @DATA(lt_phatsinh_no_isreversal).


      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
*               gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy ,
             journalentryitem~balancetransactioncurrency,
             'PS_NO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency ,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
         FROM @lt_about_glaccount AS gl_account
         INNER JOIN i_journalentryitem AS journalentryitem
                 ON gl_account~companycode = journalentryitem~companycode
                  AND gl_account~ledger    = journalentryitem~ledger
                  AND gl_account~glaccount = journalentryitem~glaccount
                  AND gl_account~supplier  = journalentryitem~supplier
          INNER JOIN i_journalentry AS journalentry
                  ON journalentryitem~companycode        = journalentry~companycode
                 AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                 AND journalentryitem~accountingdocument = journalentry~accountingdocument
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*              AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
            AND journalentryitem~ledger = '0L'
            AND ( journalentryitem~financialaccounttype = 'K' OR
                ( journalentryitem~accountingdocumenttype = 'SA' AND
                  journalentryitem~supplier IS NOT INITIAL ) )
            AND journalentryitem~debitcreditcode = 'S'
            AND journalentryitem~isreversed IS NOT INITIAL
          GROUP BY gl_account~supplieraccountgroup,
                   gl_account~supplier,
                   gl_account~suppliername,
*                     gl_account~glaccount,
                   journalentryitem~balancetransactioncurrency,
                   journalentryitem~postingdate,
                   journalentryitem~isreversal,
                   journalentryitem~debitcreditcode,
                   journalentryitem~companycodecurrency,
                   journalentryitem~accountingdocument,
                   journalentry~reversalreferencedocument,
                   journalentryitem~fiscalperiod
          ORDER BY gl_account~supplieraccountgroup,
                   gl_account~supplier,
*                     gl_account~glaccount,
                   journalentryitem~balancetransactioncurrency
          INTO TABLE @DATA(lt_phatsinh_no_isreversed).

      DATA: lv_count_reversed TYPE i,
            lv_count_reversal TYPE i.

      LOOP AT lt_phatsinh_no_isreversal INTO DATA(ls_rv_ps_no_isreversal).
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_no_isreversed INTO DATA(ls_rv_ps_no_isreversed) WITH KEY supplier = ls_rv_ps_no_isreversal-supplier
*                                                                                          glaccount = ls_rv_ps_no_isreversal-glaccount
                                                                                        balancetransactioncurrency = ls_rv_ps_no_isreversal-balancetransactioncurrency
                                                                                        reversalreferencedocument = ls_rv_ps_no_isreversal-accountingdocument BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_no_isreversal-fiscalperiod = ls_rv_ps_no_isreversed-fiscalperiod.
            DELETE lt_phatsinh_no_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_no_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.

      APPEND LINES OF lt_phatsinh_no_isreversed TO lt_phatsinh_no_isreversal.
      DELETE lt_phatsinh_no_isreversal WHERE postingdate NOT IN lr_postingdate_range.

      "------------------------ NaVTT/ 03.04.2026/ Phát sinh có check reversed -----------------------"
      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
*               gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
             'PS_CO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
      FROM @lt_about_glaccount AS gl_account
      INNER JOIN i_journalentryitem AS journalentryitem
              ON gl_account~companycode = journalentryitem~companycode
             AND gl_account~ledger      = journalentryitem~ledger
             AND gl_account~glaccount   = journalentryitem~glaccount
             AND gl_account~supplier    = journalentryitem~supplier
      INNER JOIN i_journalentry AS journalentry
              ON journalentryitem~companycode        = journalentry~companycode
             AND journalentryitem~fiscalyear         = journalentry~fiscalyear
             AND journalentryitem~accountingdocument = journalentry~accountingdocument
      WHERE journalentryitem~postingdate IN @lr_postingdate_range
        AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*          AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
        AND journalentryitem~ledger = '0L'
        AND ( journalentryitem~financialaccounttype = 'K' OR
            ( journalentryitem~accountingdocumenttype = 'SA' AND
              journalentryitem~supplier IS NOT INITIAL ) )
        AND journalentryitem~debitcreditcode = 'H'
        AND journalentryitem~isreversal IS NOT INITIAL
      GROUP BY gl_account~supplieraccountgroup,
               gl_account~supplier,
               gl_account~suppliername,
*                 gl_account~glaccount,
               journalentryitem~balancetransactioncurrency,
               journalentryitem~postingdate,
               journalentryitem~isreversal,
               journalentryitem~debitcreditcode,
               journalentryitem~companycodecurrency,
               journalentryitem~accountingdocument,
               journalentry~reversalreferencedocument,
               journalentryitem~fiscalperiod
      ORDER BY gl_account~supplieraccountgroup,
               gl_account~supplier,
*                 gl_account~glaccount,
               journalentryitem~balancetransactioncurrency,
               journalentryitem~accountingdocument
      INTO TABLE @DATA(lt_phatsinh_co_isreversal).


      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
             gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
             'PS_CO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
      FROM @lt_about_glaccount AS gl_account
      INNER JOIN i_journalentryitem AS journalentryitem
              ON gl_account~companycode       = journalentryitem~companycode
               AND gl_account~ledger            = journalentryitem~ledger
               AND gl_account~glaccount         = journalentryitem~glaccount
               AND gl_account~supplier = journalentryitem~supplier
      INNER JOIN i_journalentry AS journalentry
              ON journalentryitem~companycode        = journalentry~companycode
               AND journalentryitem~fiscalyear         = journalentry~fiscalyear
               AND journalentryitem~accountingdocument = journalentry~accountingdocument
      WHERE journalentryitem~postingdate IN @lr_postingdate_range
        AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*          AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
        AND journalentryitem~ledger = '0L'
        AND ( journalentryitem~financialaccounttype = 'K' OR ( journalentryitem~accountingdocumenttype = 'SA' AND journalentryitem~supplier IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
        AND journalentryitem~debitcreditcode = 'H'
        AND journalentryitem~isreversed IS NOT INITIAL
      GROUP BY gl_account~supplieraccountgroup, gl_account~supplier, gl_account~suppliername, gl_account~glaccount, journalentryitem~balancetransactioncurrency, journalentryitem~postingdate,
      journalentryitem~isreversal, journalentryitem~debitcreditcode, journalentryitem~companycodecurrency, journalentryitem~accountingdocument, journalentry~reversalreferencedocument, journalentryitem~fiscalperiod
      ORDER BY gl_account~supplieraccountgroup, gl_account~supplier, gl_account~glaccount, journalentryitem~balancetransactioncurrency
      INTO TABLE @DATA(lt_phatsinh_co_isreversed).

      LOOP AT lt_phatsinh_co_isreversal INTO DATA(ls_rv_ps_co_isreversal).
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_co_isreversed INTO DATA(ls_rv_ps_co_isreversed)
                                               WITH KEY supplier = ls_rv_ps_co_isreversal-supplier
*                                                         glaccount = ls_rv_ps_co_isreversal-glaccount
                                                        balancetransactioncurrency = ls_rv_ps_co_isreversal-balancetransactioncurrency
                                                        reversalreferencedocument = ls_rv_ps_co_isreversal-accountingdocument BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_co_isreversal-fiscalperiod = ls_rv_ps_co_isreversed-fiscalperiod.
            DELETE lt_phatsinh_co_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_co_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.

      DATA(lt_psco_tmp) = lt_phatsinh_co_isreversal.
      CLEAR lt_psco_tmp.
      MOVE-CORRESPONDING lt_phatsinh_co_isreversed TO lt_psco_tmp.

*        APPEND LINES OF lt_phatsinh_co_isreversed TO lt_phatsinh_co_isreversal.
      APPEND LINES OF lt_psco_tmp TO lt_phatsinh_co_isreversal.
      DELETE lt_phatsinh_co_isreversal WHERE postingdate NOT IN lr_postingdate_range.
      "-------------------------- test 03/04/2026 --------------------------"

      "-----------------------------------------------"
      "- Phát sinh NỢ
      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
*               gl_account~glaccount,
             SUM( journalentryitem~amountinbalancetransaccrcy )  AS balance,
             journalentryitem~balancetransactioncurrency,
             'PS_NO'                                             AS typesodu,
             journalentryitem~isreversal,
             journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode,
             journalentryitem~companycodecurrency
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                         AND gl_account~ledger      = journalentryitem~ledger
                                                         AND gl_account~glaccount   = journalentryitem~glaccount
                                                         AND gl_account~supplier    = journalentryitem~supplier
        WHERE journalentryitem~postingdate                IN @lr_postingdate_range
          AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*            AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
          AND journalentryitem~ledger                      = '0L'
          AND ( journalentryitem~financialaccounttype      = 'K'  OR
              ( journalentryitem~accountingdocumenttype    = 'SA' AND
              journalentryitem~supplier IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
          AND journalentryitem~debitcreditcode             = 'S'
          AND journalentryitem~isreversed                 IS INITIAL
          AND journalentryitem~isreversal                 IS INITIAL
        GROUP BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~suppliername,
*                   gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency,
                 journalentryitem~companycodecurrency,
                 journalentryitem~isreversal,
                 journalentryitem~debitcreditcode
        ORDER BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
*                   gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency
        INTO TABLE @DATA(lt_phatsinh_no).

      "- Phát sinh NỢ (reversed check) NaVTT/update 03.04.2025
      SELECT a~supplieraccountgroup,
             a~supplier,
             a~suppliername,
*               a~glaccount,
             SUM( a~amountinbalancetransaccrcy )  AS balance,
             a~balancetransactioncurrency,
             a~typesodu,
             a~isreversal,
             a~debitcreditcode,
             SUM( a~amountincompanycodecurrency ) AS amountcompcode, "-- quy đổi
             a~companycodecurrency
        FROM @lt_phatsinh_no_isreversal AS a
        GROUP BY a~supplieraccountgroup,
                 a~supplier,
                 a~suppliername,
*                   a~glaccount,
                 a~balancetransactioncurrency,
                 a~companycodecurrency,
                 a~isreversal,
                 a~debitcreditcode,
                 a~typesodu
        ORDER BY a~supplieraccountgroup,
                 a~supplier,
*                   a~glaccount,
                 a~balancetransactioncurrency
        APPENDING TABLE @lt_phatsinh_no.

      "-----------------------------------------------"
      "- Phát sinh CÓ
      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
*               gl_account~glaccount,
             SUM( journalentryitem~amountinbalancetransaccrcy )  AS balance,
             journalentryitem~balancetransactioncurrency,
             'PS_CO'                                             AS typesodu,
             journalentryitem~isreversal,
             journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode, "-- quy đổi
             journalentryitem~companycodecurrency
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                         AND gl_account~ledger      = journalentryitem~ledger
                                                         AND gl_account~glaccount   = journalentryitem~glaccount
                                                         AND gl_account~supplier    = journalentryitem~supplier
        WHERE journalentryitem~postingdate                IN @lr_postingdate_range
          AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
          AND journalentryitem~ledger                      = '0L'
          AND ( journalentryitem~financialaccounttype      = 'K'
             OR ( journalentryitem~accountingdocumenttype  = 'SA' AND journalentryitem~supplier IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
          AND journalentryitem~debitcreditcode             = 'H'
          AND journalentryitem~isreversed                 IS INITIAL
          AND journalentryitem~isreversal                 IS INITIAL
        GROUP BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~suppliername,
*                   gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency,
                 journalentryitem~companycodecurrency,
                 journalentryitem~isreversal,
                 journalentryitem~debitcreditcode
        ORDER BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
*                   gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency
        INTO TABLE @DATA(lt_phatsinh_co).
    ELSE.
      SELECT gl_account~supplieraccountgroup,
       gl_account~supplier,
       gl_account~suppliername,
       gl_account~glaccount,
       journalentryitem~postingdate,
       SUM( journalentryitem~amountinbalancetransaccrcy )  AS amountinbalancetransaccrcy,
       journalentryitem~balancetransactioncurrency,
       'PS_NO'                                             AS typesodu,
       journalentryitem~isreversal,
       journalentryitem~debitcreditcode,
       SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency, "-- quy đổi
       journalentryitem~companycodecurrency,
       journalentryitem~accountingdocument,
       journalentry~reversalreferencedocument,
       journalentryitem~fiscalperiod
  FROM @lt_about_glaccount AS gl_account
  INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                   AND gl_account~ledger      = journalentryitem~ledger
                                                   AND gl_account~glaccount   = journalentryitem~glaccount
                                                   AND gl_account~supplier    = journalentryitem~supplier
  INNER JOIN i_journalentry AS journalentry         ON journalentryitem~companycode        = journalentry~companycode
                                                   AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                                   AND journalentryitem~accountingdocument = journalentry~accountingdocument
  LEFT JOIN zi_zpm02_da_grp_sup AS cldoc             ON cldoc~companycode = gl_account~companycode
                                                   AND cldoc~fiscalyear  = gl_account~fiscalyear
* AND cldoc~glaccount   = gl_account~glaccount
                                                   AND cldoc~accountingdocument = journalentry~accountingdocument
                                                   AND cldoc~customer    = gl_account~supplier
                                                   AND cldoc~totalamntinbl IS INITIAL
  WHERE cldoc~customer                            IS NULL
    AND journalentryitem~postingdate                IN @lr_postingdate_range
    AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*      AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
    AND journalentryitem~ledger                      = '0L'
    AND ( journalentryitem~financialaccounttype      = 'K'
       OR ( journalentryitem~accountingdocumenttype  = 'SA' AND journalentryitem~supplier IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
    AND journalentryitem~debitcreditcode             = 'S'
    AND journalentryitem~isreversal                 IS NOT INITIAL
  GROUP BY gl_account~supplieraccountgroup,
           gl_account~supplier,
           gl_account~suppliername,
           gl_account~glaccount,
           journalentryitem~balancetransactioncurrency,
           journalentryitem~postingdate,
           journalentryitem~isreversal,
           journalentryitem~debitcreditcode,
           journalentryitem~companycodecurrency,
           journalentryitem~accountingdocument,
           journalentry~reversalreferencedocument,
           journalentryitem~fiscalperiod
  ORDER BY gl_account~supplieraccountgroup,
           gl_account~supplier,
           gl_account~glaccount,
           journalentryitem~balancetransactioncurrency
  INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_no_isreversal.


      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
             gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy )  AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
             'PS_NO'                                             AS typesodu,
             journalentryitem~isreversal,
             journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency, "-- quy đổi
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                         AND gl_account~ledger      = journalentryitem~ledger
                                                         AND gl_account~glaccount   = journalentryitem~glaccount
                                                         AND gl_account~supplier    = journalentryitem~supplier
        INNER JOIN i_journalentry AS journalentry         ON journalentryitem~companycode        = journalentry~companycode
                                                         AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                                         AND journalentryitem~accountingdocument = journalentry~accountingdocument
        LEFT JOIN zi_zpm02_da_grp_sup AS cldoc             ON cldoc~companycode = gl_account~companycode
                                                         AND cldoc~fiscalyear  = gl_account~fiscalyear
* AND cldoc~glaccount   = gl_account~glaccount
                                                         AND cldoc~accountingdocument = journalentry~accountingdocument
                                                         AND cldoc~customer    = gl_account~supplier
                                                         AND cldoc~totalamntinbl IS INITIAL
        WHERE cldoc~customer                            IS NULL
          AND journalentryitem~postingdate                IN @lr_postingdate_range
          AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*            AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
          AND journalentryitem~ledger                      = '0L'
          AND ( journalentryitem~financialaccounttype      = 'K'
             OR ( journalentryitem~accountingdocumenttype  = 'SA' AND journalentryitem~supplier IS NOT INITIAL ) )
          AND journalentryitem~debitcreditcode             = 'S'
          AND journalentryitem~isreversed                 IS NOT INITIAL
        GROUP BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~suppliername,
                 gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency,
                 journalentryitem~postingdate,
                 journalentryitem~isreversal,
                 journalentryitem~debitcreditcode,
                 journalentryitem~companycodecurrency,
                 journalentryitem~accountingdocument,
                 journalentry~reversalreferencedocument,
                 journalentryitem~fiscalperiod
        ORDER BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency
        INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_no_isreversed.

      LOOP AT lt_phatsinh_no_isreversal INTO ls_rv_ps_no_isreversal.
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_no_isreversed INTO ls_rv_ps_no_isreversed WITH KEY supplier = ls_rv_ps_no_isreversal-supplier
*                                                                                          glaccount = ls_rv_ps_no_isreversal-glaccount
                                                                                        balancetransactioncurrency = ls_rv_ps_no_isreversal-balancetransactioncurrency
                                                                                        reversalreferencedocument = ls_rv_ps_no_isreversal-accountingdocument BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_no_isreversal-fiscalperiod = ls_rv_ps_no_isreversed-fiscalperiod.
            DELETE lt_phatsinh_no_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_no_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.

      APPEND LINES OF lt_phatsinh_no_isreversed TO lt_phatsinh_no_isreversal.
      DELETE lt_phatsinh_no_isreversal WHERE postingdate NOT IN lr_postingdate_range.

      "------------------------ NaVTT/ 03.04.2026/ Phát sinh có check reversed -----------------------"
      SELECT gl_account~supplieraccountgroup,
         gl_account~supplier,
         gl_account~suppliername,
         gl_account~glaccount,
         journalentryitem~postingdate,
         SUM( journalentryitem~amountinbalancetransaccrcy )  AS amountinbalancetransaccrcy,
         journalentryitem~balancetransactioncurrency,
         'PS_CO'                                             AS typesodu,
         journalentryitem~isreversal,
         journalentryitem~debitcreditcode,
         SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
         journalentryitem~companycodecurrency,
         journalentryitem~accountingdocument,
         journalentry~reversalreferencedocument,
         journalentryitem~fiscalperiod
    FROM @lt_about_glaccount AS gl_account
    INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                     AND gl_account~ledger      = journalentryitem~ledger
                                                     AND gl_account~glaccount   = journalentryitem~glaccount
                                                     AND gl_account~supplier    = journalentryitem~supplier
    INNER JOIN i_journalentry AS journalentry         ON journalentryitem~companycode        = journalentry~companycode
                                                     AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                                     AND journalentryitem~accountingdocument = journalentry~accountingdocument
    LEFT JOIN zi_zpm02_da_grp_sup AS cldoc             ON cldoc~companycode = gl_account~companycode
                                                     AND cldoc~fiscalyear  = gl_account~fiscalyear
* AND cldoc~glaccount   = gl_account~glaccount
                                                     AND cldoc~accountingdocument = journalentry~accountingdocument
                                                     AND cldoc~customer    = gl_account~supplier
                                                     AND cldoc~totalamntinbl IS INITIAL
    WHERE cldoc~customer                            IS NULL
      AND journalentryitem~postingdate                IN @lr_postingdate_range
      AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*        AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
      AND journalentryitem~ledger                      = '0L'
      AND ( journalentryitem~financialaccounttype      = 'K'
         OR ( journalentryitem~accountingdocumenttype  = 'SA' AND journalentryitem~supplier IS NOT INITIAL ) )
      AND journalentryitem~debitcreditcode             = 'H'
      AND journalentryitem~isreversal                 IS NOT INITIAL
    GROUP BY gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
             gl_account~glaccount,
             journalentryitem~balancetransactioncurrency,
             journalentryitem~postingdate,
             journalentryitem~isreversal,
             journalentryitem~debitcreditcode,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
    ORDER BY gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~glaccount,
             journalentryitem~balancetransactioncurrency,
             journalentryitem~accountingdocument
    INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_co_isreversal.


      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
             gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy )  AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
             'PS_CO'                                             AS typesodu,
             journalentryitem~isreversal,
             journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                         AND gl_account~ledger      = journalentryitem~ledger
                                                         AND gl_account~glaccount   = journalentryitem~glaccount
                                                         AND gl_account~supplier    = journalentryitem~supplier
        INNER JOIN i_journalentry AS journalentry         ON journalentryitem~companycode        = journalentry~companycode
                                                         AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                                         AND journalentryitem~accountingdocument = journalentry~accountingdocument
        LEFT JOIN zi_zpm02_da_grp_sup AS cldoc             ON cldoc~companycode = gl_account~companycode
                                                         AND cldoc~fiscalyear  = gl_account~fiscalyear
* AND cldoc~glaccount   = gl_account~glaccount
                                                         AND cldoc~accountingdocument = journalentry~accountingdocument
                                                         AND cldoc~customer    = gl_account~supplier
                                                         AND cldoc~totalamntinbl IS INITIAL
        WHERE cldoc~customer                            IS NULL
          AND journalentryitem~postingdate                IN @lr_postingdate_range
          AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*            AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
          AND journalentryitem~ledger                      = '0L'
          AND ( journalentryitem~financialaccounttype      = 'K'
             OR ( journalentryitem~accountingdocumenttype  = 'SA' AND journalentryitem~supplier IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
          AND journalentryitem~debitcreditcode             = 'H'
          AND journalentryitem~isreversed                 IS NOT INITIAL
        GROUP BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~suppliername,
                 gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency,
                 journalentryitem~postingdate,
                 journalentryitem~isreversal,
                 journalentryitem~debitcreditcode,
                 journalentryitem~companycodecurrency,
                 journalentryitem~accountingdocument,
                 journalentry~reversalreferencedocument,
                 journalentryitem~fiscalperiod
        ORDER BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency
        INTO TABLE @lt_phatsinh_co_isreversed.

      LOOP AT lt_phatsinh_co_isreversal INTO ls_rv_ps_co_isreversal.
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_co_isreversed INTO ls_rv_ps_co_isreversed WITH KEY supplier = ls_rv_ps_co_isreversal-supplier
*                                                                               glaccount = ls_rv_ps_co_isreversal-glaccount
                                                                             balancetransactioncurrency = ls_rv_ps_co_isreversal-balancetransactioncurrency
                                                                             reversalreferencedocument = ls_rv_ps_co_isreversal-accountingdocument BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_co_isreversal-fiscalperiod = ls_rv_ps_co_isreversed-fiscalperiod.
            DELETE lt_phatsinh_co_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_co_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.

*        APPEND LINES OF lt_phatsinh_co_isreversed TO lt_phatsinh_co_isreversal.
      CLEAR lt_psco_tmp.
      MOVE-CORRESPONDING lt_phatsinh_co_isreversed TO lt_psco_tmp.

      APPEND LINES OF lt_psco_tmp TO lt_phatsinh_co_isreversal.
      DELETE lt_phatsinh_co_isreversal WHERE postingdate NOT IN lr_postingdate_range.
      "-------------------------- test 03/04/2026 --------------------------"

      "-----------------------------------------------"
      "- Phát sinh NỢ
      SELECT gl_account~supplieraccountgroup,
             gl_account~supplier,
             gl_account~suppliername,
             gl_account~glaccount,
             SUM( journalentryitem~amountinbalancetransaccrcy )  AS balance,
             journalentryitem~balancetransactioncurrency,
             'PS_NO'                                             AS typesodu,
             journalentryitem~isreversal,
             journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode, "-- quy đổi
             journalentryitem~companycodecurrency
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                         AND gl_account~ledger      = journalentryitem~ledger
                                                         AND gl_account~glaccount   = journalentryitem~glaccount
                                                         AND gl_account~supplier    = journalentryitem~supplier
        LEFT JOIN zi_zpm02_da_grp_sup AS cldoc             ON cldoc~companycode         = gl_account~companycode
                                                         AND cldoc~fiscalyear          = gl_account~fiscalyear
* AND cldoc~glaccount   = gl_account~glaccount
                                                         AND cldoc~accountingdocument  = journalentryitem~accountingdocument
                                                         AND cldoc~customer            = gl_account~supplier
                                                         AND cldoc~totalamntinbl      IS INITIAL
        WHERE cldoc~customer                             IS NULL
          AND journalentryitem~postingdate                IN @lr_postingdate_range
          AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*            AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
          AND journalentryitem~ledger                      = '0L'
          AND ( journalentryitem~financialaccounttype      = 'K'
             OR ( journalentryitem~accountingdocumenttype  = 'SA' AND
                  journalentryitem~supplier IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
          AND journalentryitem~debitcreditcode             = 'S'
          AND journalentryitem~isreversed                 IS INITIAL
          AND journalentryitem~isreversal                 IS INITIAL
        GROUP BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~suppliername,
                 gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency,
                 journalentryitem~companycodecurrency,
                 journalentryitem~isreversal,
                 journalentryitem~debitcreditcode
        ORDER BY gl_account~supplieraccountgroup,
                 gl_account~supplier,
                 gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency
        INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_no.

      "- Phát sinh NỢ (reversed check) NaVTT/update 03.04.2025
      SELECT a~supplieraccountgroup,
             a~supplier,
             a~suppliername,
*               a~glaccount,
             SUM( a~amountinbalancetransaccrcy )  AS balance,
             a~balancetransactioncurrency,
             a~typesodu,
             a~isreversal,
             a~debitcreditcode,
             SUM( a~amountincompanycodecurrency ) AS amountcompcode, "-- quy đổi
             a~companycodecurrency
        FROM @lt_phatsinh_no_isreversal AS a
        GROUP BY a~supplieraccountgroup,
                 a~supplier,
                 a~suppliername,
*                   a~glaccount,
                 a~balancetransactioncurrency,
                 a~companycodecurrency,
                 a~isreversal,
                 a~debitcreditcode,
                 a~typesodu
        ORDER BY a~supplieraccountgroup,
                 a~supplier,
*                   a~glaccount,
                 a~balancetransactioncurrency
        APPENDING TABLE @lt_phatsinh_no.


      "-----------------------------------------------"
      "- Phát sinh CÓ
      SELECT gl_account~supplieraccountgroup,
       gl_account~supplier,
       gl_account~suppliername,
       gl_account~glaccount,
       SUM( journalentryitem~amountinbalancetransaccrcy )  AS balance,
       journalentryitem~balancetransactioncurrency,
       'PS_CO'                                             AS typesodu,
       journalentryitem~isreversal,
       journalentryitem~debitcreditcode,
       SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode, "-- quy đổi
       journalentryitem~companycodecurrency
  FROM @lt_about_glaccount AS gl_account
  INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode = journalentryitem~companycode
                                                   AND gl_account~ledger      = journalentryitem~ledger
                                                   AND gl_account~glaccount   = journalentryitem~glaccount
                                                   AND gl_account~supplier    = journalentryitem~supplier
  LEFT JOIN zi_zpm02_da_grp_sup AS cldoc             ON cldoc~companycode         = gl_account~companycode
                                                   AND cldoc~fiscalyear          = gl_account~fiscalyear
* AND cldoc~glaccount   = gl_account~glaccount
                                                   AND cldoc~accountingdocument  = journalentryitem~accountingdocument
                                                   AND cldoc~customer            = gl_account~supplier
                                                   AND cldoc~totalamntinbl      IS INITIAL
  WHERE cldoc~customer                            IS NULL
    AND journalentryitem~postingdate                IN @lr_postingdate_range
    AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*      AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
    AND journalentryitem~ledger                      = '0L'
    AND journalentryitem~debitcreditcode             = 'H'
    AND journalentryitem~isreversed                 IS INITIAL
    AND journalentryitem~isreversal                 IS INITIAL
  GROUP BY gl_account~supplieraccountgroup,
           gl_account~supplier,
           gl_account~suppliername,
           gl_account~glaccount,
           journalentryitem~balancetransactioncurrency,
           journalentryitem~companycodecurrency,
           journalentryitem~isreversal,
           journalentryitem~debitcreditcode
  ORDER BY gl_account~supplieraccountgroup,
           gl_account~supplier,
           gl_account~glaccount,
           journalentryitem~balancetransactioncurrency
  INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_co.


      "- Phát sinh CÓ (reversed check) NaVTT/update 03.04.2025
      SELECT a~supplieraccountgroup,
             a~supplier,
             a~suppliername,
*               a~glaccount,
             SUM( a~amountinbalancetransaccrcy )  AS balance,
             a~balancetransactioncurrency,
             a~typesodu,
             a~isreversal,
             a~debitcreditcode,
             SUM( a~amountincompanycodecurrency ) AS amountcompcode, "-- quy đổi
             a~companycodecurrency
        FROM @lt_phatsinh_co_isreversal AS a
        GROUP BY a~supplieraccountgroup,
                 a~supplier,
                 a~suppliername,
*                   a~glaccount,
                 a~balancetransactioncurrency,
                 a~companycodecurrency,
                 a~isreversal,
                 a~debitcreditcode,
                 a~typesodu
        ORDER BY a~supplieraccountgroup,
                 a~supplier,
*                   a~glaccount,
                 a~balancetransactioncurrency
        APPENDING TABLE @lt_phatsinh_co.
    ENDIF.

    "-----------------------------------------------"
    "-- sum PS Có
    SELECT ps_co~supplieraccountgroup,
           ps_co~supplier,
           ps_co~suppliername,
*             ps_co~glaccount,
           SUM( ps_co~balance )        AS balance,
           ps_co~balancetransactioncurrency,
           SUM( ps_co~amountcompcode ) AS amountcompcode,
           ps_co~companycodecurrency,
           ps_co~typesodu
      FROM @lt_phatsinh_co AS ps_co
      GROUP BY ps_co~supplieraccountgroup,
               ps_co~supplier,
               ps_co~suppliername,
*                 ps_co~glaccount,
               ps_co~balancetransactioncurrency,
               ps_co~companycodecurrency,
               ps_co~typesodu
      APPENDING CORRESPONDING FIELDS OF TABLE @lt_sodu.

    "-- sum PS Nợ
    SELECT ps_no~supplieraccountgroup,
           ps_no~supplier,
           ps_no~suppliername,
*             ps_no~glaccount,
           SUM( ps_no~balance )        AS balance,
           ps_no~balancetransactioncurrency,
           SUM( ps_no~amountcompcode ) AS amountcompcode,
           ps_no~companycodecurrency,
           ps_no~typesodu
      FROM @lt_phatsinh_no AS ps_no
      GROUP BY ps_no~supplieraccountgroup,
               ps_no~supplier,
               ps_no~suppliername,
*                 ps_no~glaccount,
               ps_no~balancetransactioncurrency,
               ps_no~companycodecurrency,
               ps_no~typesodu
      APPENDING CORRESPONDING FIELDS OF TABLE @lt_sodu.

    "-----------------------------------------------"

    DATA: lt_sodu_vn TYPE TABLE OF ty_sodu,
          lt_sodu_nt TYPE TABLE OF ty_sodu,
          ls_sodu    TYPE ty_sodu.

    LOOP AT lt_sodu INTO ls_sodu.
      CASE ls_sodu-balancetransactioncurrency.
        WHEN 'VND'.
          APPEND ls_sodu TO lt_sodu_vn.
        WHEN OTHERS.
          APPEND ls_sodu TO lt_sodu_nt.
      ENDCASE.
    ENDLOOP.

    SORT lt_sodu_vn BY supplieraccountgroup supplier glaccount typesodu.
    SORT lt_sodu_nt BY supplieraccountgroup supplier glaccount typesodu.
    "-----------------------------------------------"
    "-- Cuối kì -> Ending Balance = Starting Balance + Total Debit – Total Credit
    "-----------------------------------------------"
    " End: Processing data from CDS
    "-------------------------------------------------------------------------------------------------------------------------------"

    DATA: lv_dauki_no_nt    TYPE p LENGTH 13 DECIMALS 2,
          lv_dauki_no_vn    TYPE p LENGTH 13 DECIMALS 2,
          lv_dauki_co_nt    TYPE p LENGTH 13 DECIMALS 2,
          lv_dauki_co_vn    TYPE p LENGTH 13 DECIMALS 2,

          lv_phatsinh_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_phatsinh_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_phatsinh_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_phatsinh_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_cuoiki_vn      TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_nt      TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_no_nt   TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_no_vn   TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_co_nt   TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_co_vn   TYPE p LENGTH 13 DECIMALS 2.

    DATA: lv_total_dk_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_dk_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_total_dk_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_dk_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_total_ps_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ps_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ps_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ps_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_total_ck_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ck_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ck_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ck_co_vn TYPE p LENGTH 13 DECIMALS 2.

    DATA: lv_subtotal_dk_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_dk_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_dk_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_dk_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_subtotal_ps_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ps_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ps_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ps_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_subtotal_ck_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ck_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ck_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ck_co_vn TYPE p LENGTH 13 DECIMALS 2.

    DATA lv_uuid_fi          TYPE uuid.
    TRY.
        lv_uuid_fi = cl_system_uuid=>if_system_uuid_rfc4122_static~create_uuid_c36_by_version( version = 4 ).
      CATCH cx_uuid_error INTO DATA(lx_err).
        DATA(lv_error3) = lx_err->get_text( ).  " Hoặc ghi log, v.v.
    ENDTRY.

    DELETE ADJACENT DUPLICATES FROM lt_about_glaccount COMPARING companycode supplieraccountgroup supplier.
    LOOP AT lt_about_glaccount INTO DATA(ls_glaccount).
      READ TABLE lt_sodu_vn TRANSPORTING NO FIELDS
                                          WITH KEY supplieraccountgroup = ls_glaccount-supplieraccountgroup
                                                   supplier = ls_glaccount-supplier
*                                                   glaccount = ls_glaccount-glaccount
                                                   BINARY SEARCH.
      IF sy-subrc = 0.
        LOOP AT lt_sodu_vn INTO DATA(ls_sd_vn) FROM sy-tabix.
          IF ls_sd_vn-supplieraccountgroup = ls_glaccount-supplieraccountgroup AND
             ls_sd_vn-supplier = ls_glaccount-supplier ."AND ls_sd_vn-glaccount = ls_glaccount-glaccount.

            ls_lines-items-balancetransactioncurrency = ls_sd_vn-balancetransactioncurrency.
            ls_lines-items-companycodecurrency = ls_sd_vn-companycodecurrency.
            IF ls_sd_vn-typesodu = 'DK'.

              IF ls_sd_vn-amountcompcode >= 0.
                lv_dauki_no_vn = abs( ls_sd_vn-amountcompcode ).
              ELSE.
                lv_dauki_co_vn =  abs( ls_sd_vn-amountcompcode ).
              ENDIF.

            ELSEIF ls_sd_vn-typesodu = 'PS_CO'.

              IF ls_sd_vn-amountcompcode > 0.
                lv_phatsinh_co_vn = ls_sd_vn-amountcompcode * -1.
              ELSE.
                lv_phatsinh_co_vn = abs( ls_sd_vn-amountcompcode ).
              ENDIF.

            ELSEIF ls_sd_vn-typesodu = 'PS_NO'.

              lv_phatsinh_no_vn = ls_sd_vn-amountcompcode .

            ENDIF.

          ELSE.
            EXIT.
          ENDIF.
        ENDLOOP.

        MOVE-CORRESPONDING ls_glaccount TO ls_lines-items.
        ls_lines-items-suppliercode = |{ ls_lines-items-supplier ALPHA = OUT }|.

        IF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS NOT INITIAL.

          IF lv_date_from_fm <> lv_date_to_fm.
            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm } - { lv_date_to_fm }|.
          ELSE.
            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
          ENDIF.

        ELSEIF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS INITIAL.
          ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
        ENDIF.

        "-- cuoi ki
        lv_cuoiki_vn =  lv_dauki_no_vn - lv_dauki_co_vn + lv_phatsinh_no_vn - lv_phatsinh_co_vn.
        IF lv_cuoiki_vn >= 0.
          lv_cuoiki_no_vn = lv_cuoiki_vn.
        ELSE.
          lv_cuoiki_co_vn =  lv_cuoiki_vn  .
        ENDIF.

        "-- currency excel
        ls_lines-items-dauki_co_vn    = lv_dauki_co_vn .
        ls_lines-items-dauki_no_vn    = lv_dauki_no_vn .
        ls_lines-items-phatsinh_co_vn = lv_phatsinh_co_vn.
        ls_lines-items-phatsinh_no_vn = lv_phatsinh_no_vn.
        ls_lines-items-cuoiki_co_vn   = lv_cuoiki_co_vn.
        ls_lines-items-cuoiki_no_vn   = lv_cuoiki_no_vn.
        ls_lines-items-dauki_co_vn    = lv_dauki_co_vn .
        ls_lines-items-dauki_no_vn    = lv_dauki_no_vn .
        ls_lines-items-phatsinh_co_vn = lv_phatsinh_co_vn.
        ls_lines-items-phatsinh_no_vn = lv_phatsinh_no_vn.
        ls_lines-items-cuoiki_co_vn   = lv_cuoiki_co_vn.
        ls_lines-items-cuoiki_no_vn   = lv_cuoiki_no_vn.

*          "-- format currency
*          IF lv_dauki_co_vn IS NOT INITIAL.
*            ls_lines-items-dauki_co_vn_fm = |{ format_amount( i_amount = lv_dauki_co_vn i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_dauki_no_vn IS NOT INITIAL.
*            ls_lines-items-dauki_no_vn_fm = |{ format_amount( i_amount = lv_dauki_no_vn i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_phatsinh_co_vn IS NOT INITIAL.
*            IF lv_phatsinh_co_vn < 0 .
*              ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_co_vn_fm = |{ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_phatsinh_no_vn IS NOT INITIAL.
*            IF lv_phatsinh_no_vn < 0 .
*              ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_vn ) i_currency = 'VND' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_no_vn_fm = |{ format_amount( i_amount = lv_phatsinh_no_vn i_currency = 'VND' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_cuoiki_co_vn IS NOT INITIAL.
*            ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_cuoiki_co_vn ) i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_cuoiki_no_vn IS NOT INITIAL.
*            ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = abs( lv_cuoiki_no_vn ) i_currency = 'VND' ) }|.
*          ENDIF.

*          ls_lines-items-dauki_co_vn_fm    = |{ lv_dauki_co_vn CURRENCY = 'VND' NUMBER = USER }|.
*          ls_lines-items-dauki_no_vn_fm    = |{ lv_dauki_no_vn CURRENCY = 'VND' NUMBER = USER }|.
*          ls_lines-items-phatsinh_co_vn_fm = |{ lv_phatsinh_co_vn CURRENCY = 'VND' NUMBER = USER }|.
*          ls_lines-items-phatsinh_no_vn_fm = |{ lv_phatsinh_no_vn CURRENCY = 'VND' NUMBER = USER }|.
*          ls_lines-items-cuoiki_co_vn_fm   = |{ lv_cuoiki_co_vn CURRENCY = 'VND' NUMBER = USER }|.
*          ls_lines-items-cuoiki_no_vn_fm   = |{ lv_cuoiki_no_vn CURRENCY = 'VND' NUMBER = USER }|.

*          ls_lines-items-dauki_co_nt_fm    = |{ 0 CURRENCY = 'USD' NUMBER = USER }|.
*          ls_lines-items-dauki_no_nt_fm    = |{ 0 CURRENCY = 'USD' NUMBER = USER }|.
*          ls_lines-items-phatsinh_co_nt_fm = |{ 0 CURRENCY = 'USD' NUMBER = USER }|.
*          ls_lines-items-phatsinh_no_nt_fm = |{ 0 CURRENCY = 'USD' NUMBER = USER }|.
*          ls_lines-items-cuoiki_co_nt_fm   = |{ 0 CURRENCY = 'USD' NUMBER = USER }|.
*          ls_lines-items-cuoiki_no_nt_fm   = |{ 0 CURRENCY = 'USD' NUMBER = USER }|.

        "-- line total
        lv_total_dk_no_vn = lv_total_dk_no_vn + lv_dauki_no_vn.
        lv_total_dk_co_vn = lv_total_dk_co_vn + lv_dauki_co_vn.
        lv_total_ps_no_vn = lv_total_ps_no_vn +  lv_phatsinh_no_vn.
        lv_total_ps_co_vn = lv_total_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_total_ck_no_vn = lv_total_ck_no_vn + lv_cuoiki_vn.
        ELSE.
          lv_total_ck_co_vn = lv_total_ck_co_vn + lv_cuoiki_vn.
        ENDIF.

        "-- line subtotal key customer quy đổi usd - vnd
        lv_subtotal_dk_no_vn = lv_subtotal_dk_no_vn + lv_dauki_no_vn.
        lv_subtotal_dk_co_vn = lv_subtotal_dk_co_vn + lv_dauki_co_vn.
        lv_subtotal_ps_no_vn = lv_subtotal_ps_no_vn +  lv_phatsinh_no_vn.
        lv_subtotal_ps_co_vn = lv_subtotal_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_subtotal_ck_no_vn = lv_subtotal_ck_no_vn + lv_cuoiki_vn.
        ELSE.
          lv_subtotal_ck_co_vn = lv_subtotal_ck_co_vn + lv_cuoiki_vn.
        ENDIF.

        IF  ls_lines-items-dauki_co_nt_fm IS NOT INITIAL
         OR ls_lines-items-dauki_no_nt_fm IS NOT INITIAL
         OR ls_lines-items-phatsinh_co_nt_fm IS NOT INITIAL
         OR ls_lines-items-phatsinh_no_nt_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_co_nt_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_no_nt_fm IS NOT INITIAL
         OR ls_lines-items-dauki_co_vn_fm IS NOT INITIAL
         OR ls_lines-items-dauki_no_vn_fm IS NOT INITIAL
         OR ls_lines-items-phatsinh_co_vn_fm  IS NOT INITIAL
         OR ls_lines-items-phatsinh_no_vn_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_co_vn_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_no_vn_fm IS NOT INITIAL.
          APPEND ls_lines TO lt_lines.
*            APPEND ls_lines-items TO lt_lines_exc. " excel
        ENDIF.

        CLEAR: ls_lines, lv_cuoiki_vn,
        lv_dauki_no_vn, lv_dauki_co_vn, lv_phatsinh_no_vn, lv_phatsinh_co_vn, lv_cuoiki_no_vn, lv_cuoiki_co_vn,
        lv_dauki_no_nt, lv_dauki_co_nt, lv_phatsinh_no_nt, lv_phatsinh_co_nt, lv_cuoiki_no_nt, lv_cuoiki_co_nt .
      ENDIF.

      READ TABLE lt_sodu_nt TRANSPORTING NO FIELDS
                            WITH KEY supplieraccountgroup = ls_glaccount-supplieraccountgroup
                                     supplier = ls_glaccount-supplier
*                                       glaccount = ls_glaccount-glaccount
                                     BINARY SEARCH.
      IF sy-subrc = 0.
        LOOP AT lt_sodu_nt INTO DATA(ls_sd_nt) FROM sy-tabix.
          IF ls_sd_nt-supplieraccountgroup = ls_glaccount-supplieraccountgroup AND
             ls_sd_nt-supplier = ls_glaccount-supplier. " AND ls_sd_nt-glaccount = ls_glaccount-glaccount.

            ls_lines-items-balancetransactioncurrency = ls_sd_nt-balancetransactioncurrency.
            ls_lines-items-companycodecurrency = ls_sd_nt-companycodecurrency.

            IF ls_sd_nt-typesodu = 'DK'.

              IF ls_sd_nt-balance >= 0.
                lv_dauki_no_nt =  ls_sd_nt-balance.
                lv_dauki_no_vn =  ls_sd_nt-amountcompcode. " quy đổi usd - vnd
              ELSE.
                lv_dauki_co_nt = abs( ls_sd_nt-balance ).
                lv_dauki_co_vn = abs( ls_sd_nt-amountcompcode ). " quy đổi usd - vnd
              ENDIF.

            ELSEIF ls_sd_nt-typesodu = 'PS_CO'.

              IF ls_sd_nt-balance > 0.
                lv_phatsinh_co_nt = ls_sd_nt-balance * -1.
              ELSE.
                lv_phatsinh_co_nt = abs( ls_sd_nt-balance ) .
              ENDIF.

              IF ls_sd_nt-amountcompcode > 0.
                lv_phatsinh_co_vn =  ls_sd_nt-amountcompcode * -1." quy đổi usd - vnd
              ELSE.
                lv_phatsinh_co_vn =  abs( ls_sd_nt-amountcompcode )." quy đổi usd - vnd
              ENDIF.

            ELSEIF ls_sd_nt-typesodu = 'PS_NO'.

              lv_phatsinh_no_nt = ls_sd_nt-balance.
              lv_phatsinh_no_vn = ls_sd_nt-amountcompcode." quy đổi usd - vnd

            ENDIF.

          ELSE.
            EXIT.
          ENDIF.
        ENDLOOP.

        MOVE-CORRESPONDING ls_glaccount TO ls_lines-items.
        ls_lines-items-suppliercode = |{ ls_lines-items-supplier ALPHA = OUT }|.

        IF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS NOT INITIAL.

          IF lv_date_from_fm <> lv_date_to_fm.
            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm } - { lv_date_to_fm }|.
          ELSE.
            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
          ENDIF.

        ELSEIF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS INITIAL.
          ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
        ENDIF.

        "-- cuoi ki
        lv_cuoiki_nt =  lv_dauki_no_nt - lv_dauki_co_nt + lv_phatsinh_no_nt - lv_phatsinh_co_nt.

        IF lv_cuoiki_nt >= 0.
          lv_cuoiki_no_nt = lv_cuoiki_nt.
        ELSE.
          lv_cuoiki_co_nt =  lv_cuoiki_nt.
        ENDIF.

        "-- quy đổi cuối kì usd - vnd
        lv_cuoiki_vn = lv_dauki_no_vn - lv_dauki_co_vn + lv_phatsinh_no_vn - lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_cuoiki_no_vn = lv_cuoiki_vn.
        ELSE.
          lv_cuoiki_co_vn =  lv_cuoiki_vn  .
        ENDIF.

        "-- currency excel
        ls_lines-items-dauki_co_nt    = lv_dauki_co_nt .
        ls_lines-items-dauki_no_nt    = lv_dauki_no_nt .
        ls_lines-items-phatsinh_co_nt = lv_phatsinh_co_nt.
        ls_lines-items-phatsinh_no_nt = lv_phatsinh_no_nt.
        ls_lines-items-cuoiki_co_nt   = lv_cuoiki_co_nt .
        ls_lines-items-cuoiki_no_nt   = lv_cuoiki_no_nt .
        ls_lines-items-dauki_co_vn    = lv_dauki_co_vn .
        ls_lines-items-dauki_no_vn    = lv_dauki_no_vn .
        ls_lines-items-phatsinh_co_vn = lv_phatsinh_co_vn.
        ls_lines-items-phatsinh_no_vn = lv_phatsinh_no_vn.
        ls_lines-items-cuoiki_co_vn   = lv_cuoiki_co_vn.
        ls_lines-items-cuoiki_no_vn   = lv_cuoiki_no_vn.

*          "-- format currency
*          IF lv_dauki_co_nt IS NOT INITIAL.
*            ls_lines-items-dauki_co_nt_fm = |{ format_amount( i_amount = lv_dauki_co_nt i_currency = 'USD' ) }|.
*          ENDIF.
*
*          IF lv_dauki_no_nt IS NOT INITIAL.
*            ls_lines-items-dauki_no_nt_fm = |{ format_amount( i_amount = lv_dauki_no_nt i_currency = 'USD' ) }|.
*          ENDIF.
*
*          IF lv_phatsinh_co_nt IS NOT INITIAL.
*            IF lv_phatsinh_co_nt < 0.
*              ls_lines-items-phatsinh_co_nt_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_nt ) i_currency = 'USD' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_co_nt_fm = |{ format_amount( i_amount = lv_phatsinh_co_nt i_currency = 'USD' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_phatsinh_no_nt IS NOT INITIAL.
*            IF lv_phatsinh_no_nt < 0.
*              ls_lines-items-phatsinh_no_nt_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_nt ) i_currency = 'USD' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_no_nt_fm = |{ format_amount( i_amount = lv_phatsinh_no_nt i_currency = 'USD' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_cuoiki_co_nt IS NOT INITIAL.
*            ls_lines-items-cuoiki_co_nt_fm = |{ format_amount( i_amount = abs( lv_cuoiki_co_nt ) i_currency = 'USD' ) }|.
*          ENDIF.
*
*          IF lv_cuoiki_no_nt IS NOT INITIAL.
*            ls_lines-items-cuoiki_no_nt_fm = |{ format_amount( i_amount = abs( lv_cuoiki_no_nt ) i_currency = 'USD' ) }|.
*          ENDIF.
*
*
*          "-- format currency quy đổi usd - vnd
*          IF lv_dauki_co_vn IS NOT INITIAL.
*            ls_lines-items-dauki_co_vn_fm = |{ format_amount( i_amount = lv_dauki_co_vn i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_dauki_no_vn IS NOT INITIAL.
*            ls_lines-items-dauki_no_vn_fm = |{ format_amount( i_amount = lv_dauki_no_vn i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_phatsinh_co_vn IS NOT INITIAL.
*            IF lv_phatsinh_co_vn < 0.
*              ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_co_vn_fm = |{ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_phatsinh_no_vn IS NOT INITIAL.
*            IF lv_phatsinh_no_vn < 0 .
*              ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_vn ) i_currency = 'VND' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_no_vn_fm = |{ format_amount( i_amount = lv_phatsinh_no_vn i_currency = 'VND' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_cuoiki_co_vn IS NOT INITIAL.
*            ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_cuoiki_co_vn ) i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_cuoiki_no_vn IS NOT INITIAL.
*            ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = abs( lv_cuoiki_no_vn ) i_currency = 'VND' ) }|.
*          ENDIF.

        "-- line total
        lv_total_dk_no_nt = lv_total_dk_no_nt + lv_dauki_no_nt.
        lv_total_dk_co_nt = lv_total_dk_co_nt + lv_dauki_co_nt.
        lv_total_ps_no_nt = lv_total_ps_no_nt +  lv_phatsinh_no_nt.
        lv_total_ps_co_nt = lv_total_ps_co_nt +  lv_phatsinh_co_nt.

        IF lv_cuoiki_nt >= 0.
          lv_total_ck_no_nt = lv_total_ck_no_nt + lv_cuoiki_nt.
        ELSE.
          lv_total_ck_co_nt = lv_total_ck_co_nt + lv_cuoiki_nt.
        ENDIF.

        "-- line total quy đổi usd - vnd
        lv_total_dk_no_vn = lv_total_dk_no_vn + lv_dauki_no_vn.
        lv_total_dk_co_vn = lv_total_dk_co_vn + lv_dauki_co_vn.
        lv_total_ps_no_vn = lv_total_ps_no_vn +  lv_phatsinh_no_vn.
        lv_total_ps_co_vn = lv_total_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_total_ck_no_vn = lv_total_ck_no_vn +  lv_cuoiki_vn.
        ELSE.
          lv_total_ck_co_vn = lv_total_ck_co_vn +  lv_cuoiki_vn.
        ENDIF.

        "-- line subtotal key customer
        lv_subtotal_dk_no_nt = lv_subtotal_dk_no_nt + lv_dauki_no_nt.
        lv_subtotal_dk_co_nt = lv_subtotal_dk_co_nt + lv_dauki_co_nt.
        lv_subtotal_ps_no_nt = lv_subtotal_ps_no_nt +  lv_phatsinh_no_nt.
        lv_subtotal_ps_co_nt = lv_subtotal_ps_co_nt +  lv_phatsinh_co_nt.

        IF lv_cuoiki_nt >= 0.
          lv_subtotal_ck_no_nt = lv_subtotal_ck_no_nt + lv_cuoiki_nt.
        ELSE.
          lv_subtotal_ck_co_nt = lv_subtotal_ck_co_nt + lv_cuoiki_nt.
        ENDIF.

        "-- line subtotal key customer quy đổi usd - vnd
        lv_subtotal_dk_no_vn = lv_subtotal_dk_no_vn + lv_dauki_no_vn.
        lv_subtotal_dk_co_vn = lv_subtotal_dk_co_vn + lv_dauki_co_vn.
        lv_subtotal_ps_no_vn = lv_subtotal_ps_no_vn +  lv_phatsinh_no_vn.
        lv_subtotal_ps_co_vn = lv_subtotal_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_subtotal_ck_no_vn = lv_subtotal_ck_no_vn + lv_cuoiki_vn.
        ELSE.
          lv_subtotal_ck_co_vn = lv_subtotal_ck_co_vn + lv_cuoiki_vn.
        ENDIF.

        IF  ls_lines-items-dauki_co_nt_fm IS NOT INITIAL
         OR ls_lines-items-dauki_no_nt_fm IS NOT INITIAL
         OR ls_lines-items-phatsinh_co_nt_fm IS NOT INITIAL
         OR ls_lines-items-phatsinh_no_nt_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_co_nt_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_no_nt_fm IS NOT INITIAL
         OR ls_lines-items-dauki_co_vn_fm IS NOT INITIAL
         OR ls_lines-items-dauki_no_vn_fm IS NOT INITIAL
         OR ls_lines-items-phatsinh_co_vn_fm  IS NOT INITIAL
         OR ls_lines-items-phatsinh_no_vn_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_co_vn_fm IS NOT INITIAL
         OR ls_lines-items-cuoiki_no_vn_fm IS NOT INITIAL.
          ls_lines-items-zlevel = 'A'.

          APPEND ls_lines TO lt_lines.
*            APPEND ls_lines-items TO lt_lines_exc. " excel

        ENDIF.

        CLEAR: ls_lines, lv_cuoiki_vn, lv_cuoiki_nt,
        lv_dauki_no_vn, lv_dauki_co_vn, lv_phatsinh_no_vn, lv_phatsinh_co_vn, lv_cuoiki_no_vn, lv_cuoiki_co_vn,
        lv_dauki_no_nt, lv_dauki_co_nt, lv_phatsinh_no_nt, lv_phatsinh_co_nt, lv_cuoiki_no_nt, lv_cuoiki_co_nt .
      ENDIF.

**-- Subtotal
      AT END OF supplieraccountgroup.
        CLEAR: ls_lines.
        "-- begin: total line
        IF ls_glaccount-supplieraccountgroup = 'Z10'.
          ls_lines-items-suppliername = |Tổng nhóm trong nước|.
        ELSEIF ls_glaccount-supplieraccountgroup = 'Z20'.
          ls_lines-items-suppliername = |Tổng nhóm nước ngoài|.
        ELSEIF ls_glaccount-supplieraccountgroup = 'Z30'.
          ls_lines-items-suppliername = |Tổng nhóm NH, HQ, CQNN|.
        ELSEIF ls_glaccount-supplieraccountgroup = 'Z40'.
          ls_lines-items-suppliername = |Tổng nhóm nội bộ|.
        ELSEIF ls_glaccount-supplieraccountgroup = 'Z50'.
          ls_lines-items-suppliername = |Tổng nhóm nhân viên|.
        ELSE.
          ls_lines-items-suppliername = |Tổng|.
        ENDIF.

*          ls_lines-items-balancetransactioncurrency = 'USD'.
*          ls_lines-items-companycodecurrency = 'VND'.

*          IF lv_subtotal_dk_co_nt IS NOT INITIAL.
*            ls_lines-items-dauki_co_nt_fm = |{ format_amount( i_amount = lv_subtotal_dk_co_nt i_currency = 'USD' ) }|.
*          ENDIF.
*
*          IF lv_subtotal_dk_no_nt IS NOT INITIAL.
*            ls_lines-items-dauki_no_nt_fm = |{ format_amount( i_amount = lv_subtotal_dk_no_nt i_currency = 'USD' ) }|.
*          ENDIF.
*
*          IF lv_subtotal_ps_co_nt IS NOT INITIAL.
*            IF lv_subtotal_ps_co_nt < 0 .
*              ls_lines-items-phatsinh_co_nt_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_co_nt ) i_currency = 'USD' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_co_nt_fm = |{ format_amount( i_amount = abs( lv_subtotal_ps_co_nt ) i_currency = 'USD' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_subtotal_ps_no_nt IS NOT INITIAL.
*            IF lv_subtotal_ps_no_nt < 0 .
*              ls_lines-items-phatsinh_no_nt_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_no_nt ) i_currency = 'USD' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_no_nt_fm = |{ format_amount( i_amount = lv_subtotal_ps_no_nt i_currency = 'USD' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF ( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) < 0.
*            ls_lines-items-cuoiki_co_nt_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) i_currency = 'USD' ) }|.
*          ELSE.
*            ls_lines-items-cuoiki_no_nt_fm = |{ format_amount( i_amount = lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt i_currency = 'USD' ) }|.
*          ENDIF.
*
*
*          IF lv_subtotal_dk_co_vn IS NOT INITIAL.
*            ls_lines-items-dauki_co_vn_fm = |{ format_amount( i_amount = lv_subtotal_dk_co_vn i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_subtotal_dk_no_vn IS NOT INITIAL.
*            ls_lines-items-dauki_no_vn_fm = |{ format_amount( i_amount = lv_subtotal_dk_no_vn i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_subtotal_ps_co_vn IS NOT INITIAL.
*            IF lv_subtotal_ps_co_vn < 0 .
*              ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_co_vn ) i_currency = 'VND' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_co_vn_fm = |{ format_amount( i_amount = lv_subtotal_ps_co_vn i_currency = 'VND' ) }|.
*            ENDIF.
*          ENDIF.
*
*          IF lv_subtotal_ps_no_vn IS NOT INITIAL.
*            IF lv_subtotal_ps_no_vn < 0 .
*              ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_no_vn ) i_currency = 'VND' ) })|.
*            ELSE.
*              ls_lines-items-phatsinh_no_vn_fm = |{ format_amount( i_amount = lv_subtotal_ps_no_vn i_currency = 'VND' ) }|.
*            ENDIF.
*          ENDIF.
*
*          "Replace {
**          IF ( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) > 0 .
**            ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn i_currency = 'VND' ) }|.
**          ELSE.
**            ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
**          ENDIF. " } by {
*
*          IF lv_subtotal_ck_no_vn IS NOT INITIAL.
*            ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
*          ENDIF.
*
*          IF lv_subtotal_ck_co_vn IS NOT INITIAL.
*            ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_vn ) i_currency = 'VND' ) }|.
*          ENDIF. "} endReplace


        ls_lines-items-zlevel = 'B'.

        APPEND ls_lines TO lt_lines.
*          APPEND ls_lines-items TO lt_lines_exc." excel

        CLEAR: ls_lines, lv_subtotal_dk_co_nt, lv_subtotal_dk_no_nt, lv_subtotal_ps_co_nt, lv_subtotal_ps_no_nt, lv_subtotal_ck_co_nt, lv_subtotal_ck_no_nt,
               lv_subtotal_dk_co_vn, lv_subtotal_dk_no_vn, lv_subtotal_ps_co_vn, lv_subtotal_ps_no_vn, lv_subtotal_ck_co_vn, lv_subtotal_ck_no_vn.
        "-- end: total line
      ENDAT.
    ENDLOOP.

    " Begin: Fill header line
    LOOP AT lt_about_glaccount ASSIGNING FIELD-SYMBOL(<lfs_header>).
      AT NEW companycode.

        MOVE-CORRESPONDING <lfs_header> TO ls_header.
        ls_header-object_id = lv_uuid_fi.
        ls_header-currentdate = lv_current_date.

        IF lv_postingdate_from_fm IS NOT INITIAL AND lv_postingdate_to_fm IS NOT INITIAL.
          IF lv_postingdate_from_fm <> lv_postingdate_to_fm.
            ls_header-postingdate_fromto = |Từ ngày: { lv_postingdate_from_fm } đến ngày: { lv_postingdate_to_fm }|.
          ELSE.
            ls_header-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
          ENDIF.
        ELSEIF lv_postingdate_from_fm IS NOT INITIAL.
          ls_header-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
        ENDIF.

        ls_header-postingdate = lv_prev_postingdate.
        APPEND ls_header TO lt_header.
        CLEAR ls_header.

        "-- itab export PDF Header
        MOVE-CORRESPONDING <lfs_header> TO ls_data.
        ls_data-object_id = lv_uuid_fi.
        ls_data-compmst = |Mã số thuế: { ls_data-compmst }|.
        ls_data-glaccount_1line = lv_glacc_grp.
        ls_data-currentdate = lv_current_date.

        IF lv_postingdate_from_fm IS NOT INITIAL AND lv_postingdate_to_fm IS NOT INITIAL.
          IF lv_postingdate_from_fm <> lv_postingdate_to_fm.
            ls_data-postingdate_fromto = |Từ ngày: { lv_postingdate_from_fm } đến ngày: { lv_postingdate_to_fm }|.
          ELSE.
            ls_data-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
          ENDIF.
        ELSEIF lv_postingdate_from_fm IS NOT INITIAL.
          ls_data-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
        ENDIF.

*          READ TABLE lr_nguoilap INTO DATA(ls_nl) INDEX 1.
*          IF sy-subrc = 0. ls_data-nguoilap = ls_nl-low. ENDIF.
*
*          READ TABLE lr_ketoan INTO DATA(ls_kt) INDEX 1.
*          IF sy-subrc = 0. ls_data-ketoan = ls_kt-low. ENDIF.
*
*          READ TABLE lr_giamdoc INTO DATA(ls_gd) INDEX 1.
*          IF sy-subrc = 0. ls_data-giamdoc = ls_gd-low. ENDIF.
*
*          ls_data-items = lt_lines. "-items itab
*          ls_data-itemsexc = lt_lines_exc. "-items itab excel

        "================ USD =================

*          IF lv_total_dk_no_nt IS NOT INITIAL.
*            ls_data-total_dauki_no_nt = format_amount( i_amount = abs( lv_total_dk_no_nt ) i_currency = 'USD' ).
*          ENDIF.
*
*          IF lv_total_dk_co_nt IS NOT INITIAL.
*            ls_data-total_dauki_co_nt = format_amount( i_amount = abs( lv_total_dk_co_nt ) i_currency = 'USD' ).
*          ENDIF.
*
*          IF lv_total_ps_no_nt IS NOT INITIAL.
*            ls_data-total_phatsinh_no_nt = format_amount( i_amount = abs( lv_total_ps_no_nt ) i_currency = 'USD' ).
*          ENDIF.
*
*          IF lv_total_ps_co_nt IS NOT INITIAL.
*            ls_data-total_phatsinh_co_nt = format_amount( i_amount = abs( lv_total_ps_co_nt ) i_currency = 'USD' ).
*          ENDIF.
*
*          IF lv_total_ck_co_nt IS NOT INITIAL.
*            ls_data-total_cuoiki_co_nt = format_amount( i_amount = abs( lv_total_ck_co_nt ) i_currency = 'USD' ).
*          ENDIF.
*
*          IF lv_total_ck_no_nt IS NOT INITIAL.
*            ls_data-total_cuoiki_no_nt = format_amount( i_amount = abs( lv_total_ck_no_nt ) i_currency = 'USD' ).
*          ENDIF.


        "================ VND =================
        IF lv_total_dk_no_vn IS NOT INITIAL.
          ls_data-total_dauki_no_vn =  abs( lv_total_dk_no_vn ) .
        ENDIF.

        IF lv_total_dk_co_vn IS NOT INITIAL.
          ls_data-total_dauki_co_vn = abs( lv_total_dk_co_vn ) .
        ENDIF.

        IF lv_total_ps_no_vn IS NOT INITIAL.
          ls_data-total_phatsinh_no_vn =   abs( lv_total_ps_no_vn ).
        ENDIF.

        IF lv_total_ps_co_vn IS NOT INITIAL.
          ls_data-total_phatsinh_co_vn = abs( lv_total_ps_co_vn ) .
        ENDIF.

        IF lv_total_ck_co_vn IS NOT INITIAL.
          ls_data-total_cuoiki_co_vn =  abs( lv_total_ck_co_vn ) .
        ENDIF.

        IF lv_total_ck_no_vn IS NOT INITIAL.
          ls_data-total_cuoiki_no_vn =   abs( lv_total_ck_no_vn ) .
        ENDIF.
*

        APPEND ls_data TO lt_data.
        CLEAR ls_data.

      ENDAT.
    ENDLOOP.

    et_table = lt_data.
  ENDMETHOD.
  METHOD format_amount.

    DATA: lv_str      TYPE string,
          lv_dec      TYPE string,
          lv_amount   TYPE p LENGTH 13 DECIMALS 2,
          lv_decimals TYPE i.

    " --- Nhân theo loại tiền ---
    CASE i_currency.
      WHEN 'VND'.
        lv_amount   = i_amount * 100.
        lv_decimals = 0.
      WHEN 'USD'.
        lv_amount   = i_amount.
        lv_decimals = 2.
      WHEN OTHERS.
        lv_amount   = i_amount * 100.
        lv_decimals = 0.
    ENDCASE.

    " --- Convert sang string theo số decimal ---
    lv_str = |{ lv_amount DECIMALS = lv_decimals }|.

    " --- Split integer + decimal ---
    DATA(lv_int) = lv_str.
    CLEAR lv_dec.

    IF lv_decimals > 0.
      SPLIT lv_str AT '.' INTO lv_int lv_dec.

      " đảm bảo đủ số decimal
      WHILE strlen( lv_dec ) < lv_decimals.
        lv_dec = lv_dec && '0'.
      ENDWHILE.

    ELSE.
      lv_int = lv_str.
    ENDIF.

    " --- Insert thousand separator (.) ---
    DATA lv_formatted_int TYPE string.
    DATA(l_length) = strlen( lv_int ).
    DATA lv_len TYPE i.
    lv_len = l_length.

    DATA lv_pos TYPE i.
    lv_pos = lv_len.

    WHILE lv_pos > 3.
      lv_pos = lv_pos - 3.
      lv_formatted_int = substring( val = lv_int off = lv_pos len = 3 ) && lv_formatted_int.
      lv_formatted_int = '.' && lv_formatted_int.
      lv_int = substring( val = lv_int off = 0 len = lv_pos ).
    ENDWHILE.

    lv_formatted_int = lv_int && lv_formatted_int.

    " --- Combine ---
    IF lv_decimals > 0.
      r_amount = lv_formatted_int && ',' && lv_dec.
    ELSE.
      r_amount = lv_formatted_int.
    ENDIF.
  ENDMETHOD.
  METHOD get_data_zrm02_da.
    DATA: lt_header TYPE TABLE OF zce_zrm02_da,
          ls_header TYPE zce_zrm02_da.

    DATA(ro_filter) = io_request->get_filter(  ).
    TRY.
        DATA(lt_range) = ro_filter->get_as_ranges(  ).
      CATCH cx_rap_query_filter_no_range ##NO_HANDLER.
    ENDTRY.

    DATA lr_supplier_range TYPE RANGE OF lifnr.
    IF lt_range IS NOT INITIAL.
      LOOP AT lt_range INTO DATA(ls_range).
        CASE ls_range-name.
          WHEN 'COMPANYCODE'.
            DATA(lr_compcode_range) = ls_range-range.
          WHEN 'SUPPLIERACCOUNTGROUP'.
            DATA(lr_supaccgrp_range) = ls_range-range.
*          WHEN 'SUPPLIER'.
*            LOOP AT ls_range-range ASSIGNING FIELD-SYMBOL(<ls_any_range>).
*              APPEND VALUE #( sign = <ls_any_range>-sign
*                              option = <ls_any_range>-option
*                              low = |{ <ls_any_range>-low ALPHA = IN }|
*                              high = |{ <ls_any_range>-high ALPHA = IN }| ) TO lr_supplier_range.
*            ENDLOOP.
          WHEN 'GLACCOUNT'.
            DATA(lr_glaccount_range) = ls_range-range.
*          WHEN 'BALANCETRANSACTIONCURRENCY'.
*            DATA(lr_cuki_range) = ls_range-range.
          WHEN 'FISCALPERIOD'.
            DATA(lr_postingdate_range) = ls_range-range.
          WHEN 'FISCALYEAR'.
            DATA(lr_fiscalyear_range) = ls_range-range.
*          WHEN 'NGUOILAP'.
*            DATA(lr_nguoilap) = ls_range-range.
*          WHEN 'KETOAN'.
*            DATA(lr_ketoan) = ls_range-range.
*          WHEN 'GIAMDOC'.
*            DATA(lr_giamdoc) = ls_range-range.
          WHEN 'IS_CLRDOC'.
            IF ls_range-range IS NOT INITIAL.
              DATA(l_isclrdoc) = ls_range-range[ 1 ]-low.
            ENDIF.
*
*            "-- pdf
*          WHEN 'OBJECT_ID'.
*            DATA(lr_object_id) = ls_range-range.
        ENDCASE.
      ENDLOOP.
    ENDIF.
    CLEAR: lr_glaccount_range.
    IF i_gl_acc = '131'.
      APPEND VALUE #( sign = 'I' option = 'CP' low = '131*' high = '' ) TO lr_glaccount_range.
    ELSE.
      APPEND VALUE #( sign = 'I' option = 'CP' low = '141*' high = '' ) TO lr_glaccount_range.
    ENDIF.

***  Begin: Get data processing
    DATA: lv_postingdate_from_fm TYPE string,
          lv_postingdate_to_fm   TYPE string,
          lv_date_from_fm        TYPE string,
          lv_date_to_fm          TYPE string.

    READ TABLE lr_postingdate_range INTO DATA(ls_date) INDEX 1.
    IF sy-subrc = 0.
      DATA(lv_prev_postingdate) =  ls_date-low. "|{ ls_date-low+0(4) }-{ ls_date-low+4(2) }-{ ls_date-low+6(2) }|.
      DATA(lv_next_postingdate) =  ls_date-high. "|{ ls_date-high+0(4) }-{ ls_date-high+4(2) }-{ ls_date-high+6(2) }|.
    ENDIF.

    IF lv_prev_postingdate IS NOT INITIAL.
      lv_postingdate_from_fm = |{ lv_prev_postingdate+6(2) }-{ lv_prev_postingdate+4(2) }-{ lv_prev_postingdate+0(4) }|.
      lv_date_from_fm        = |{ lv_prev_postingdate+6(2) }/{ lv_prev_postingdate+4(2) }/{ lv_prev_postingdate+0(4) }|.
    ELSE.
    ENDIF.

    IF lv_next_postingdate IS NOT INITIAL.
      lv_postingdate_to_fm = |{ lv_next_postingdate+6(2) }-{ lv_next_postingdate+4(2) }-{ lv_next_postingdate+0(4) }|.
      lv_date_to_fm        = |{ lv_next_postingdate+6(2) }/{ lv_next_postingdate+4(2) }/{ lv_next_postingdate+0(4) }|.
    ELSE.
    ENDIF.



***
    "-- Tài khoản
    SELECT view_entity~companycode,
      view_entity~compname,
      view_entity~compadd,
      view_entity~compmst,
      view_entity~ledger,

      view_entity~customeraccountgroup,
      view_entity~fiscalyear,
      view_entity~customer,
      view_entity~customername,
      view_entity~ismarkedforarchiving,

      view_entity~glaccount,
      view_entity~glaccountlongname
    FROM zfa_i_zrm02_view AS view_entity
    INNER JOIN i_journalentryitem AS journalentryitem ON view_entity~companycode = journalentryitem~companycode
                                                     AND view_entity~fiscalyear = journalentryitem~fiscalyear
                                                     AND view_entity~glaccount = journalentryitem~glaccount
                                                     AND journalentryitem~ledger =  view_entity~ledger
                                                     AND journalentryitem~customer =  view_entity~customer
    WHERE "journalentryitem~balancetransactioncurrency IN @lr_cuki_range
                   journalentryitem~postingdate IN @lr_postingdate_range
      AND view_entity~companycode          IN @lr_compcode_range
      AND view_entity~fiscalyear           IN @lr_fiscalyear_range
*      AND view_entity~supplieraccountgroup IN @lr_supaccgrp_range
      AND view_entity~glaccount            IN @lr_glaccount_range
*      AND view_entity~supplier             IN @lr_supplier_range
      AND view_entity~ismarkedforarchiving IS INITIAL
    GROUP BY view_entity~companycode,view_entity~fiscalyear,
             view_entity~compname,
             view_entity~compadd,
             view_entity~compmst,
             view_entity~ledger,
             view_entity~customer,
             view_entity~customeraccountgroup,
             view_entity~customername,
             view_entity~ismarkedforarchiving,
             view_entity~glaccount,
             view_entity~glaccountlongname
    INTO TABLE @DATA(lt_about_glaccount).

    SELECT view_entity~companycode,
        view_entity~compname,
        view_entity~compadd,
        view_entity~compmst,
        view_entity~ledger,

       view_entity~customeraccountgroup,
       view_entity~fiscalyear,
       view_entity~customer,
       view_entity~customername,
       view_entity~ismarkedforarchiving,

        view_entity~glaccount,
        view_entity~glaccountlongname
      FROM zfa_i_zrm02_view AS view_entity
      INNER JOIN i_journalentryitem AS journalentryitem ON view_entity~companycode = journalentryitem~companycode
                                                       AND view_entity~glaccount = journalentryitem~glaccount
                                                       AND journalentryitem~ledger =  view_entity~ledger
                                                       AND journalentryitem~customer =  view_entity~customer
      WHERE "journalentryitem~balancetransactioncurrency IN @lr_cuki_range
          journalentryitem~postingdate < @lv_prev_postingdate "123
      AND view_entity~companycode          IN @lr_compcode_range
      AND view_entity~fiscalyear           IN @lr_fiscalyear_range
*      AND view_entity~supplieraccountgroup IN @lr_supaccgrp_range
      AND view_entity~glaccount            IN @lr_glaccount_range
*      AND view_entity~supplier             IN @lr_supplier_range
        AND view_entity~ismarkedforarchiving IS INITIAL
      GROUP BY view_entity~companycode,view_entity~fiscalyear,
               view_entity~compname,
               view_entity~compadd,
               view_entity~compmst,
               view_entity~ledger,
               view_entity~customer,
               view_entity~customeraccountgroup,
               view_entity~customername,
               view_entity~ismarkedforarchiving,
               view_entity~glaccount,
               view_entity~glaccountlongname
       APPENDING TABLE @lt_about_glaccount.

    IF lt_about_glaccount IS INITIAL.
      EXIT.
    ENDIF.

    "-- GLACCOUNT 1 LINE
    DATA: lt_gl        TYPE string_table,
          lv_glacc_grp TYPE string.
    SORT lt_about_glaccount BY companycode customeraccountgroup customer glaccount.
    DELETE ADJACENT DUPLICATES FROM lt_about_glaccount COMPARING companycode customeraccountgroup customer glaccount.

*    IF s_filter-glaccount IS INITIAL.
*      lv_glacc_grp = |Tài khoản: All|.
*    ELSE.
*      SELECT gl~glaccount, gl~glaccountlongname
*        FROM i_glaccounttext AS gl
*       WHERE 'YCOA'   = gl~chartofaccounts
*         AND  gl~glaccount IN @s_filter-glaccount
*       GROUP BY gl~glaccount,
*                gl~glaccountlongname
*       ORDER BY gl~glaccount
*    INTO TABLE @DATA(lt_1line_gl).
*
*      IF lines( lt_1line_gl ) < 3.
*        LOOP AT lt_1line_gl INTO DATA(ls_grp_glacc).
*          DATA(glaccountname) = |{ ls_grp_glacc-glaccount }-{ ls_grp_glacc-glaccountlongname }|.
*          lv_glacc_grp = |{ lv_glacc_grp }; { glaccountname }|.
*          CLEAR: ls_grp_glacc.
*        ENDLOOP.
*
*        SHIFT lv_glacc_grp LEFT BY 2 PLACES.
*      ELSE. "TrucTT19 add
*        LOOP AT lt_1line_gl INTO ls_grp_glacc.
*          glaccountname = |{ ls_grp_glacc-glaccount+0(5) }*|.
*          APPEND glaccountname TO lt_gl.
*          CLEAR: glaccountname.
*        ENDLOOP.
*
*        SORT lt_gl.
*        DELETE ADJACENT DUPLICATES FROM lt_gl.
*        lv_glacc_grp = concat_lines_of( table = lt_gl  sep  = ';_' ).
*        REPLACE ALL OCCURRENCES OF '_' IN lv_glacc_grp WITH | |.
*      ENDIF.
*
*      lv_glacc_grp = |Tài khoản: { lv_glacc_grp }|.
*    ENDIF.


    "-----------------------------------------------"

    TYPES: BEGIN OF ty_sodu,
             customeraccountgroup       TYPE ktokd,
             customer                   TYPE kunnr,
             customername               TYPE string,
             glaccount                  TYPE string,
             balance                    TYPE p LENGTH 13 DECIMALS 2,
             balancetransactioncurrency TYPE waers,
             amountcompcode             TYPE p LENGTH 13 DECIMALS 2,
             companycodecurrency        TYPE waers,
             typesodu                   TYPE string,
           END OF ty_sodu.
    DATA lt_sodu TYPE TABLE OF ty_sodu.

    "-- Đầu kì
    SELECT gl_account~customeraccountgroup,
           gl_account~customer,
           gl_account~glaccount,
           gl_account~customername,
           SUM( journalentryitem~amountinbalancetransaccrcy ) AS balance,
           journalentryitem~balancetransactioncurrency,
           SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode ,
           journalentryitem~companycodecurrency,
           'DK' AS typesodu
      FROM @lt_about_glaccount AS gl_account
      INNER JOIN i_journalentryitem AS journalentryitem
              ON gl_account~companycode = journalentryitem~companycode
             AND gl_account~ledger        = journalentryitem~ledger
             AND gl_account~glaccount     = journalentryitem~glaccount
             AND gl_account~customer      = journalentryitem~customer
    INNER JOIN i_journalentry AS journalentry
            ON journalentryitem~companycode        = journalentry~companycode
           AND journalentryitem~accountingdocument = journalentry~accountingdocument
    WHERE journalentryitem~postingdate < @lv_prev_postingdate

*      AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
    GROUP BY gl_account~customeraccountgroup, gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
             journalentryitem~balancetransactioncurrency,
             journalentryitem~companycodecurrency
    ORDER BY gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~glaccount
    INTO TABLE @DATA(lt_dk).

    "-- Sum Đầu kì
    SELECT a~customeraccountgroup,
           a~customer,
*           a~glaccount,
           a~customername,
           SUM( a~balance ) AS balance,
           a~balancetransactioncurrency,
           SUM( a~amountcompcode ) AS amountcompcode ,
           a~companycodecurrency,
           a~typesodu
      FROM @lt_dk AS a
      GROUP BY a~customeraccountgroup,
               a~customer, a~customername,
*               a~glaccount,
               a~balancetransactioncurrency,
               a~companycodecurrency,a~typesodu
      ORDER BY a~customeraccountgroup,
               a~customer
*               a~glaccount
    INTO CORRESPONDING FIELDS OF TABLE @lt_sodu.


    "-----------------------------------------------"
    "-Phát sinh từ [App] Manage Customer Line Items-"
    "-----------------------------------------------"
    "------- Phát sinh nợ check reversed -----------"
    IF l_isclrdoc = abap_true.
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
*           gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy ,
             journalentryitem~balancetransactioncurrency,
             'PS_NO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
       FROM @lt_about_glaccount AS gl_account
       INNER JOIN i_journalentryitem AS journalentryitem
               ON gl_account~companycode  = journalentryitem~companycode
              AND gl_account~ledger       = journalentryitem~ledger
              AND gl_account~glaccount    = journalentryitem~glaccount
              AND gl_account~customer     = journalentryitem~customer
     INNER JOIN i_journalentry AS journalentry
             ON journalentryitem~companycode        = journalentry~companycode
            AND journalentryitem~fiscalyear         = journalentry~fiscalyear
            AND journalentryitem~accountingdocument = journalentry~accountingdocument
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*     AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
       AND journalentryitem~ledger = '0L'
       AND ( journalentryitem~financialaccounttype = 'D' OR
           ( journalentryitem~accountingdocumenttype = 'SA' AND
             journalentryitem~customer IS NOT INITIAL ) )
       AND journalentryitem~debitcreditcode = 'S'
       AND journalentryitem~isreversal IS NOT INITIAL
*       AND journalentryitem~accountingdocumenttype IN @lr_doctype
   GROUP BY gl_account~customeraccountgroup,
            gl_account~customer,
            gl_account~customername,
*          gl_account~glaccount,
            journalentryitem~balancetransactioncurrency,
            journalentryitem~postingdate,
            journalentryitem~isreversal,
            journalentryitem~debitcreditcode,
            journalentryitem~companycodecurrency,
            journalentryitem~accountingdocument,
            journalentry~reversalreferencedocument,
            journalentryitem~fiscalperiod
     ORDER BY gl_account~customeraccountgroup,
              gl_account~customer,
*            gl_account~glaccount,
              journalentryitem~balancetransactioncurrency
     INTO TABLE @DATA(lt_phatsinh_no_isreversal).

      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
*           gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy ,
             journalentryitem~balancetransactioncurrency,
             'PS_NO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency ,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
       FROM @lt_about_glaccount AS gl_account
       INNER JOIN i_journalentryitem AS journalentryitem
               ON gl_account~companycode  = journalentryitem~companycode
              AND gl_account~ledger       = journalentryitem~ledger
              AND gl_account~glaccount    = journalentryitem~glaccount
              AND gl_account~customer     = journalentryitem~customer
       INNER JOIN i_journalentry AS journalentry
               ON journalentryitem~companycode        = journalentry~companycode
              AND journalentryitem~fiscalyear         = journalentry~fiscalyear
              AND journalentryitem~accountingdocument = journalentry~accountingdocument
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*       AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
         AND journalentryitem~ledger = '0L'
         AND ( journalentryitem~financialaccounttype = 'D' OR
             ( journalentryitem~accountingdocumenttype = 'SA' AND
               journalentryitem~customer IS NOT INITIAL ) )
         AND journalentryitem~debitcreditcode = 'S'
         AND journalentryitem~isreversed IS NOT INITIAL
*         AND journalentryitem~accountingdocumenttype IN @lr_doctype
      GROUP BY gl_account~customeraccountgroup,
               gl_account~customer,
               gl_account~customername,
*             gl_account~glaccount,
               journalentryitem~balancetransactioncurrency,
               journalentryitem~postingdate,
               journalentryitem~isreversal,
               journalentryitem~debitcreditcode,
               journalentryitem~companycodecurrency,
               journalentryitem~accountingdocument,
               journalentry~reversalreferencedocument,
               journalentryitem~fiscalperiod
       ORDER BY gl_account~customeraccountgroup,
                gl_account~customer,
*              gl_account~glaccount,
                journalentryitem~balancetransactioncurrency
       INTO TABLE @DATA(lt_phatsinh_no_isreversed).

      DATA: lv_count_reversed TYPE i,
            lv_count_reversal TYPE i.

      LOOP AT lt_phatsinh_no_isreversal INTO DATA(ls_rv_ps_no_isreversal).
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_no_isreversed INTO DATA(ls_rv_ps_no_isreversed)
                                             WITH KEY customer  = ls_rv_ps_no_isreversal-customer
*                                                    glaccount = ls_rv_ps_no_isreversal-glaccount
                                                      balancetransactioncurrency = ls_rv_ps_no_isreversal-balancetransactioncurrency
                                                      reversalreferencedocument  = ls_rv_ps_no_isreversal-accountingdocument
                                                      BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_no_isreversal-fiscalperiod = ls_rv_ps_no_isreversed-fiscalperiod.
            DELETE lt_phatsinh_no_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_no_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.

      DATA(lt_psno_temp) = lt_phatsinh_no_isreversal.
      CLEAR lt_psno_temp.
      MOVE-CORRESPONDING lt_phatsinh_no_isreversed TO lt_psno_temp.

*    APPEND LINES OF lt_phatsinh_no_isreversed TO lt_phatsinh_no_isreversal.
      APPEND LINES OF lt_psno_temp TO lt_phatsinh_no_isreversal.
*      DELETE lt_phatsinh_no_isreversal WHERE postingdate NOT IN s_filter-postingdate.
      DELETE lt_phatsinh_no_isreversal WHERE postingdate NOT IN lr_postingdate_range.

      "------------------------ Phát sinh có check reversed -----------------------"
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
*           gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
             'PS_CO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
       FROM @lt_about_glaccount AS gl_account " } endReplace
       INNER JOIN i_journalentryitem AS journalentryitem
               ON gl_account~companycode       = journalentryitem~companycode
              AND gl_account~ledger            = journalentryitem~ledger
              AND gl_account~glaccount         = journalentryitem~glaccount
              AND gl_account~customer = journalentryitem~customer
      INNER JOIN i_journalentry AS journalentry
              ON journalentryitem~companycode        = journalentry~companycode
            AND journalentryitem~fiscalyear         = journalentry~fiscalyear
            AND journalentryitem~accountingdocument = journalentry~accountingdocument
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*      AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
        AND journalentryitem~ledger = '0L'
        AND ( journalentryitem~financialaccounttype   = 'D' OR
            ( journalentryitem~accountingdocumenttype = 'SA' AND
              journalentryitem~customer IS NOT INITIAL ) )
        AND journalentryitem~debitcreditcode = 'H'
        AND journalentryitem~isreversal IS NOT INITIAL
*        AND journalentryitem~accountingdocumenttype IN @lr_doctype
      GROUP BY gl_account~customeraccountgroup,
               gl_account~customer,
               gl_account~customername,
*             gl_account~glaccount,
               journalentryitem~balancetransactioncurrency,
               journalentryitem~postingdate,
               journalentryitem~isreversal,
               journalentryitem~debitcreditcode,
               journalentryitem~companycodecurrency,
               journalentryitem~accountingdocument,
               journalentry~reversalreferencedocument,
               journalentryitem~fiscalperiod
      ORDER BY gl_account~customeraccountgroup,
               gl_account~customer,
*             gl_account~glaccount,
               journalentryitem~balancetransactioncurrency,
               journalentryitem~accountingdocument
      INTO TABLE @DATA(lt_phatsinh_co_isreversal).

      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
             'PS_CO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
       FROM @lt_about_glaccount AS gl_account " } endReplace
       INNER JOIN i_journalentryitem AS journalentryitem
               ON gl_account~companycode       = journalentryitem~companycode
              AND gl_account~ledger            = journalentryitem~ledger
              AND gl_account~glaccount         = journalentryitem~glaccount
              AND gl_account~customer = journalentryitem~customer
         INNER JOIN i_journalentry AS journalentry
                 ON journalentryitem~companycode        = journalentry~companycode
                AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                AND journalentryitem~accountingdocument = journalentry~accountingdocument
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*         AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
           AND journalentryitem~ledger = '0L'
           AND ( journalentryitem~financialaccounttype   = 'D' OR
               ( journalentryitem~accountingdocumenttype = 'SA' AND
                 journalentryitem~customer IS NOT INITIAL ) )
           AND journalentryitem~debitcreditcode = 'H'
           AND journalentryitem~isreversed IS NOT INITIAL
*           AND journalentryitem~accountingdocumenttype IN @lr_doctype
         GROUP BY gl_account~customeraccountgroup,
                  gl_account~customer,
                  gl_account~customername,
                  gl_account~glaccount,
                  journalentryitem~balancetransactioncurrency,
                  journalentryitem~postingdate,
                  journalentryitem~isreversal,
                  journalentryitem~debitcreditcode,
                  journalentryitem~companycodecurrency,
                  journalentryitem~accountingdocument,
                  journalentry~reversalreferencedocument,
                  journalentryitem~fiscalperiod
         ORDER BY gl_account~customeraccountgroup,
                  gl_account~customer,
                  gl_account~glaccount,
                  journalentryitem~balancetransactioncurrency
         INTO TABLE @DATA(lt_phatsinh_co_isreversed).

      LOOP AT lt_phatsinh_co_isreversal INTO DATA(ls_rv_ps_co_isreversal).
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_co_isreversed INTO DATA(ls_rv_ps_co_isreversed)
                                            WITH KEY customer  = ls_rv_ps_co_isreversal-customer
*                                                   glaccount = ls_rv_ps_co_isreversal-glaccount
                                                     balancetransactioncurrency = ls_rv_ps_co_isreversal-balancetransactioncurrency
                                                     reversalreferencedocument  = ls_rv_ps_co_isreversal-accountingdocument
                                                     BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_co_isreversal-fiscalperiod = ls_rv_ps_co_isreversed-fiscalperiod.
            DELETE lt_phatsinh_co_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_co_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.

      DATA(lt_psco_tmp) = lt_phatsinh_co_isreversal.
      CLEAR lt_psco_tmp.
      MOVE-CORRESPONDING lt_phatsinh_co_isreversed TO lt_psco_tmp.

*    APPEND LINES OF lt_phatsinh_co_isreversed TO lt_phatsinh_co_isreversal.
      APPEND LINES OF lt_psco_tmp TO lt_phatsinh_co_isreversal.
*      DELETE lt_phatsinh_co_isreversal WHERE postingdate NOT IN s_filter-postingdate.
      DELETE lt_phatsinh_co_isreversal WHERE postingdate NOT IN lr_postingdate_range.
      "-----------------------------------------------"
      "- Phát sinh NỢ
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
*           gl_account~glaccount,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS balance ,
             journalentryitem~balancetransactioncurrency,
             'PS_NO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode ,
             journalentryitem~companycodecurrency
       FROM @lt_about_glaccount AS gl_account
       INNER JOIN i_journalentryitem AS journalentryitem
               ON gl_account~companycode       = journalentryitem~companycode
              AND gl_account~ledger            = journalentryitem~ledger
              AND gl_account~glaccount         = journalentryitem~glaccount
              AND gl_account~customer          = journalentryitem~customer
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*      AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
          AND journalentryitem~ledger = '0L'
          AND ( journalentryitem~financialaccounttype   = 'D' OR
              ( journalentryitem~accountingdocumenttype = 'SA' AND
                journalentryitem~customer IS NOT INITIAL ) )
          AND journalentryitem~debitcreditcode = 'S'
          AND journalentryitem~isreversed IS INITIAL
          AND journalentryitem~isreversal IS INITIAL
*          AND journalentryitem~accountingdocumenttype IN @lr_doctype
       GROUP BY gl_account~customeraccountgroup,
                gl_account~customer,
                gl_account~customername,
*              gl_account~glaccount,
                journalentryitem~balancetransactioncurrency,
                journalentryitem~companycodecurrency,
                journalentryitem~isreversal,
                journalentryitem~debitcreditcode
        ORDER BY gl_account~customeraccountgroup,
                 gl_account~customer,
*               gl_account~glaccount,
                 journalentryitem~balancetransactioncurrency
        INTO TABLE @DATA(lt_phatsinh_no).



      "- Phát sinh NỢ (reversed check) NaVTT/update 03.04.2025
      SELECT a~customeraccountgroup,
             a~customer,
             a~customername,
*           a~glaccount,
             SUM( a~amountinbalancetransaccrcy ) AS balance ,
             a~balancetransactioncurrency,
             a~typesodu,
             a~isreversal, a~debitcreditcode,
             SUM( a~amountincompanycodecurrency ) AS amountcompcode ,
             a~companycodecurrency
        FROM @lt_phatsinh_no_isreversal AS a
        GROUP BY a~customeraccountgroup,
                 a~customer,
                 a~customername,
*               a~glaccount,
                 a~balancetransactioncurrency,
                 a~companycodecurrency,
                 a~isreversal,
                 a~debitcreditcode,
                 a~typesodu
         ORDER BY a~customeraccountgroup,
                  a~customer,
*                a~glaccount,
                  a~balancetransactioncurrency
         APPENDING CORRESPONDING FIELDS OF TABLE @lt_phatsinh_no.

      "-----------------------------------------------"
      "- Phát sinh CÓ
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
*           gl_account~glaccount,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS balance ,
             journalentryitem~balancetransactioncurrency,
             'PS_CO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode ,
             journalentryitem~companycodecurrency
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem
                ON gl_account~companycode       = journalentryitem~companycode
               AND gl_account~ledger            = journalentryitem~ledger
               AND gl_account~glaccount         = journalentryitem~glaccount
               AND gl_account~customer = journalentryitem~customer
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
          WHERE journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
* AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
         AND journalentryitem~ledger = '0L'
         AND ( journalentryitem~financialaccounttype   = 'D' OR
             ( journalentryitem~accountingdocumenttype = 'SA' AND
               journalentryitem~customer IS NOT INITIAL ) )
         AND journalentryitem~debitcreditcode = 'H'
         AND journalentryitem~isreversed IS INITIAL
         AND journalentryitem~isreversal IS INITIAL
*         AND journalentryitem~accountingdocumenttype IN @lr_doctype
    GROUP BY gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
*           gl_account~glaccount,
             journalentryitem~balancetransactioncurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~isreversal,
             journalentryitem~debitcreditcode
    ORDER BY gl_account~customeraccountgroup,
             gl_account~customer,
*           gl_account~glaccount,
             journalentryitem~balancetransactioncurrency
    INTO TABLE @DATA(lt_phatsinh_co).
    ELSE.
      ""Phát sinh Nợ ctu hủy
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
             journalentryitem~postingdate,
            SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy ,
            journalentryitem~balancetransactioncurrency,
            'PS_NO' AS typesodu,
            journalentryitem~isreversal, journalentryitem~debitcreditcode,
            SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,  "-- quy đổi
            journalentryitem~companycodecurrency,


             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod

        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode       = journalentryitem~companycode
                                                          AND gl_account~ledger            = journalentryitem~ledger
                                                          AND gl_account~glaccount         = journalentryitem~glaccount
                                                          AND gl_account~customer          = journalentryitem~customer
        INNER JOIN i_journalentry AS journalentry  ON journalentryitem~companycode        = journalentry~companycode
                                               AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                               AND journalentryitem~accountingdocument = journalentry~accountingdocument

        LEFT JOIN zi_zrm02_da_grp_cus AS cldoc "TrucTT19 add
                    ON cldoc~companycode = gl_account~companycode
                   AND cldoc~fiscalyear  = gl_account~fiscalyear
*                     AND cldoc~glaccount   = gl_account~glaccount
                   AND cldoc~accountingdocument    = journalentry~accountingdocument
                   AND cldoc~customer    = gl_account~customer
                   AND cldoc~totalamntinbl IS INITIAL
          WHERE cldoc~customer IS NULL
*              AND journalentryitem~clearingjournalentry IS INITIAL
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
         AND  journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*            AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
            AND journalentryitem~ledger = '0L'
            AND ( journalentryitem~financialaccounttype = 'D' OR
                ( journalentryitem~accountingdocumenttype = 'SA' AND
                   journalentryitem~customer IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZRM02 ver 2.2.3
            AND journalentryitem~debitcreditcode = 'S'
            AND journalentryitem~isreversal IS NOT INITIAL
          GROUP BY gl_account~customeraccountgroup,
                   gl_account~customer, gl_account~customername, gl_account~glaccount,
                   journalentryitem~balancetransactioncurrency, journalentryitem~postingdate,
                   journalentryitem~isreversal, journalentryitem~debitcreditcode,
                   journalentryitem~companycodecurrency, journalentryitem~accountingdocument,
                   journalentry~reversalreferencedocument, journalentryitem~fiscalperiod
          ORDER BY gl_account~customeraccountgroup, gl_account~customer, gl_account~glaccount, journalentryitem~balancetransactioncurrency
          INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_no_isreversal.

      ""Phát sinh Nợ ctu bị hủy
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
             journalentryitem~postingdate,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy ,
             journalentryitem~balancetransactioncurrency,
             'PS_NO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency, "-- quy đổi
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem
                                      ON gl_account~companycode = journalentryitem~companycode
                                     AND gl_account~ledger      = journalentryitem~ledger
                                     AND gl_account~glaccount   = journalentryitem~glaccount
                                     AND gl_account~customer    = journalentryitem~customer
         INNER JOIN i_journalentry AS journalentry ON journalentryitem~companycode        = journalentry~companycode
                                                  AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                                  AND journalentryitem~accountingdocument = journalentry~accountingdocument
         LEFT JOIN zi_zrm02_da_grp_cus AS cldoc "TrucTT19 add
                    ON cldoc~companycode = gl_account~companycode
                   AND cldoc~fiscalyear  = gl_account~fiscalyear
*                     AND cldoc~glaccount   = gl_account~glaccount
                   AND cldoc~accountingdocument    = journalentry~accountingdocument
                   AND cldoc~customer    = gl_account~customer
                   AND cldoc~totalamntinbl IS INITIAL
          WHERE cldoc~customer IS NULL
*             AND journalentryitem~clearingjournalentry IS INITIAL
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
       AND journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*           AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
           AND journalentryitem~ledger = '0L'
           AND ( journalentryitem~financialaccounttype = 'D' OR
               ( journalentryitem~accountingdocumenttype = 'SA' AND
                 journalentryitem~customer IS NOT INITIAL ) )
           AND journalentryitem~debitcreditcode = 'S'
           AND journalentryitem~isreversed IS NOT INITIAL
         GROUP BY gl_account~customeraccountgroup, gl_account~customer,
                  gl_account~customername, gl_account~glaccount,
                  journalentryitem~balancetransactioncurrency, journalentryitem~postingdate,
                  journalentryitem~isreversal, journalentryitem~debitcreditcode,
                  journalentryitem~companycodecurrency, journalentryitem~accountingdocument,
                  journalentry~reversalreferencedocument, journalentryitem~fiscalperiod
         ORDER BY gl_account~customeraccountgroup, gl_account~customer, gl_account~glaccount, journalentryitem~balancetransactioncurrency
         INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_no_isreversed.

      LOOP AT lt_phatsinh_no_isreversal INTO ls_rv_ps_no_isreversal.
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_no_isreversed INTO ls_rv_ps_no_isreversed
                                         WITH KEY customer = ls_rv_ps_no_isreversal-customer
*                                                glaccount = ls_rv_ps_no_isreversal-glaccount
                                                balancetransactioncurrency = ls_rv_ps_no_isreversal-balancetransactioncurrency
                                                reversalreferencedocument = ls_rv_ps_no_isreversal-accountingdocument BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_no_isreversal-fiscalperiod = ls_rv_ps_no_isreversed-fiscalperiod.
            DELETE lt_phatsinh_no_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_no_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.

      APPEND LINES OF lt_phatsinh_no_isreversed TO lt_phatsinh_no_isreversal.
      DELETE lt_phatsinh_no_isreversal WHERE postingdate NOT IN lr_postingdate_range. " s_filter-postingdate.

      "" Phát sinh có check reversed
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
             journalentryitem~postingdate,
        SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
             'PS_CO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
        SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
             journalentryitem~companycodecurrency,
             journalentryitem~accountingdocument,
             journalentry~reversalreferencedocument,
             journalentryitem~fiscalperiod
  FROM @lt_about_glaccount AS gl_account
  INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode       = journalentryitem~companycode
                               AND gl_account~ledger            = journalentryitem~ledger
                               AND gl_account~glaccount         = journalentryitem~glaccount
                               AND gl_account~customer = journalentryitem~customer
  INNER JOIN i_journalentry AS journalentry   ON journalentryitem~companycode        = journalentry~companycode
                                             AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                             AND journalentryitem~accountingdocument = journalentry~accountingdocument
  LEFT JOIN zi_zrm02_da_grp_cus AS cldoc "TrucTT19 add
                    ON cldoc~companycode = gl_account~companycode
                   AND cldoc~fiscalyear  = gl_account~fiscalyear
*                    and cldoc~glaccount   = gl_account~glaccount
                   AND cldoc~accountingdocument    = journalentry~accountingdocument
                   AND cldoc~customer    = gl_account~customer
                   AND cldoc~totalamntinbl IS INITIAL
  WHERE cldoc~customer IS NULL
*      AND journalentryitem~clearingjournalentry IS INITIAL
*     WHERE journalentryitem~postingdate IN @s_filter-postingdate
*       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
          AND journalentryitem~postingdate IN @lr_postingdate_range
            AND journalentryitem~fiscalyear  IN @lr_fiscalyear_range
*    AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
    AND journalentryitem~ledger = '0L'
    AND ( journalentryitem~financialaccounttype = 'D' OR ( journalentryitem~accountingdocumenttype = 'SA' AND journalentryitem~customer IS NOT INITIAL ) )
    AND journalentryitem~debitcreditcode = 'H'
    AND journalentryitem~isreversal IS NOT INITIAL
  GROUP BY gl_account~customeraccountgroup, gl_account~customer,
           gl_account~customername, gl_account~glaccount,
           journalentryitem~balancetransactioncurrency, journalentryitem~postingdate,
           journalentryitem~isreversal, journalentryitem~debitcreditcode,
           journalentryitem~companycodecurrency, journalentryitem~accountingdocument,
           journalentry~reversalreferencedocument, journalentryitem~fiscalperiod
  ORDER BY gl_account~customeraccountgroup, gl_account~customer,
           gl_account~glaccount, journalentryitem~balancetransactioncurrency,
           journalentryitem~accountingdocument
  INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_co_isreversal.


      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
             journalentryitem~postingdate,
       SUM( journalentryitem~amountinbalancetransaccrcy ) AS amountinbalancetransaccrcy,
             journalentryitem~balancetransactioncurrency,
            'PS_CO' AS typesodu,
            journalentryitem~isreversal, journalentryitem~debitcreditcode,
        SUM( journalentryitem~amountincompanycodecurrency ) AS amountincompanycodecurrency,
          journalentryitem~companycodecurrency,
          journalentryitem~accountingdocument,
          journalentry~reversalreferencedocument,
          journalentryitem~fiscalperiod
      FROM  @lt_about_glaccount AS gl_account " } endReplace
      INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode       = journalentryitem~companycode
                                   AND gl_account~ledger            = journalentryitem~ledger
                                   AND gl_account~glaccount         = journalentryitem~glaccount
                                   AND gl_account~customer = journalentryitem~customer
      INNER JOIN i_journalentry AS journalentry         ON journalentryitem~companycode        = journalentry~companycode
                                                       AND journalentryitem~fiscalyear         = journalentry~fiscalyear
                                                       AND journalentryitem~accountingdocument = journalentry~accountingdocument
      LEFT JOIN zi_zrm02_da_grp_cus AS cldoc "TrucTT19 add
                    ON cldoc~companycode = gl_account~companycode
                   AND cldoc~fiscalyear  = gl_account~fiscalyear
*                    AND cldoc~glaccount   = gl_account~glaccount
                   AND cldoc~accountingdocument    = journalentry~accountingdocument
                   AND cldoc~customer    = gl_account~customer
                   AND cldoc~totalamntinbl IS INITIAL
        WHERE cldoc~customer IS NULL
*          AND journalentryitem~clearingjournalentry IS INITIAL
    AND journalentryitem~postingdate                IN @lr_postingdate_range
    AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*        AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
        AND journalentryitem~ledger = '0L'
        AND ( journalentryitem~financialaccounttype = 'D' OR ( journalentryitem~accountingdocumenttype = 'SA' AND journalentryitem~customer IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
        AND journalentryitem~debitcreditcode = 'H'
        AND journalentryitem~isreversed IS NOT INITIAL
      GROUP BY gl_account~customeraccountgroup, gl_account~customer, gl_account~customername, gl_account~glaccount, journalentryitem~balancetransactioncurrency, journalentryitem~postingdate,
      journalentryitem~isreversal, journalentryitem~debitcreditcode, journalentryitem~companycodecurrency, journalentryitem~accountingdocument, journalentry~reversalreferencedocument, journalentryitem~fiscalperiod
      ORDER BY gl_account~customeraccountgroup, gl_account~customer, gl_account~glaccount, journalentryitem~balancetransactioncurrency
      INTO TABLE @lt_phatsinh_co_isreversed.

      LOOP AT lt_phatsinh_co_isreversal INTO ls_rv_ps_co_isreversal.
        lv_count_reversal = sy-tabix.
        READ TABLE lt_phatsinh_co_isreversed INTO ls_rv_ps_co_isreversed WITH KEY customer = ls_rv_ps_co_isreversal-customer
*                                                                             glaccount = ls_rv_ps_co_isreversal-glaccount
                                                                             balancetransactioncurrency = ls_rv_ps_co_isreversal-balancetransactioncurrency
                                                                             reversalreferencedocument = ls_rv_ps_co_isreversal-accountingdocument BINARY SEARCH.
        IF sy-subrc = 0.
          lv_count_reversed = sy-tabix.
          IF ls_rv_ps_co_isreversal-fiscalperiod = ls_rv_ps_co_isreversed-fiscalperiod.
            DELETE lt_phatsinh_co_isreversal INDEX lv_count_reversal.
            DELETE lt_phatsinh_co_isreversed INDEX lv_count_reversed.
            CLEAR: lv_count_reversal, lv_count_reversed.
          ENDIF.
        ENDIF.
      ENDLOOP.


      CLEAR lt_psco_tmp.
      MOVE-CORRESPONDING lt_phatsinh_co_isreversed TO lt_psco_tmp.

*    APPEND LINES OF lt_phatsinh_co_isreversed TO lt_phatsinh_co_isreversal.
      APPEND LINES OF lt_psco_tmp TO lt_phatsinh_co_isreversal.
      DELETE lt_phatsinh_co_isreversal WHERE postingdate NOT IN lr_postingdate_range.

      "- Phát sinh NỢ
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
             SUM( journalentryitem~amountinbalancetransaccrcy ) AS balance ,
             journalentryitem~balancetransactioncurrency,
             'PS_NO' AS typesodu,
             journalentryitem~isreversal, journalentryitem~debitcreditcode,
             SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode ,"-- quy đổi
             journalentryitem~companycodecurrency
       FROM @lt_about_glaccount AS gl_account
       INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode       = journalentryitem~companycode
                                                        AND gl_account~ledger            = journalentryitem~ledger
                                                        AND gl_account~glaccount         = journalentryitem~glaccount
                                                        AND gl_account~customer          = journalentryitem~customer
        LEFT JOIN zi_zrm02_da_grp_cus AS cldoc "TrucTT19 add
                    ON cldoc~companycode = gl_account~companycode
                   AND cldoc~fiscalyear  = gl_account~fiscalyear
*                     AND cldoc~glaccount   = gl_account~glaccount
                   AND cldoc~accountingdocument    = journalentryitem~accountingdocument
                   AND cldoc~customer    = gl_account~customer
                   AND cldoc~totalamntinbl IS INITIAL
        WHERE cldoc~customer IS NULL
*            AND journalentryitem~clearingjournalentry IS INITIAL
    AND journalentryitem~postingdate                IN @lr_postingdate_range
    AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*          AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
          AND journalentryitem~ledger = '0L'
          AND ( journalentryitem~financialaccounttype = 'D' OR
              ( journalentryitem~accountingdocumenttype = 'SA' AND
                journalentryitem~customer IS NOT INITIAL ) ) "ViHT9/13.01.2026/ update ZPM02 ver 2.2.3
          AND journalentryitem~debitcreditcode = 'S'
          AND journalentryitem~isreversed IS INITIAL
          AND journalentryitem~isreversal IS INITIAL
       GROUP BY gl_account~customeraccountgroup, gl_account~customer, gl_account~customername, gl_account~glaccount,
         journalentryitem~balancetransactioncurrency, journalentryitem~companycodecurrency,
         journalentryitem~isreversal, journalentryitem~debitcreditcode
        ORDER BY gl_account~customeraccountgroup, gl_account~customer, gl_account~glaccount, journalentryitem~balancetransactioncurrency
        INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_no.

      "- Phát sinh NỢ (reversed check) NaVTT/update 03.04.2025
      SELECT a~customeraccountgroup, a~customer, a~customername, " a~glaccount,
             SUM( a~amountinbalancetransaccrcy ) AS balance ,
             a~balancetransactioncurrency,
             a~typesodu,
             a~isreversal, a~debitcreditcode,
             SUM( a~amountincompanycodecurrency ) AS amountcompcode ,
             a~companycodecurrency
        FROM @lt_phatsinh_no_isreversal AS a
        GROUP BY a~customeraccountgroup, a~customer, a~customername, "a~glaccount,
         a~balancetransactioncurrency, a~companycodecurrency,
         a~isreversal, a~debitcreditcode, a~typesodu
         ORDER BY a~customeraccountgroup, a~customer, "a~glaccount,
                  a~balancetransactioncurrency
         APPENDING TABLE @lt_phatsinh_no.


      "-----------------------------------------------"
      "- Phát sinh CÓ
      SELECT gl_account~customeraccountgroup,
             gl_account~customer,
             gl_account~customername,
             gl_account~glaccount,
          SUM( journalentryitem~amountinbalancetransaccrcy ) AS balance ,
            journalentryitem~balancetransactioncurrency,
            'PS_CO' AS typesodu,
            journalentryitem~isreversal, journalentryitem~debitcreditcode,
        SUM( journalentryitem~amountincompanycodecurrency ) AS amountcompcode ,          "-- quy đổi
        journalentryitem~companycodecurrency
        FROM @lt_about_glaccount AS gl_account
        INNER JOIN i_journalentryitem AS journalentryitem ON gl_account~companycode       = journalentryitem~companycode
                                                         AND gl_account~ledger            = journalentryitem~ledger
                                                         AND gl_account~glaccount         = journalentryitem~glaccount
                                                         AND gl_account~customer = journalentryitem~customer
        LEFT JOIN zi_zrm02_da_grp_cus AS cldoc "TrucTT19 add
                    ON cldoc~companycode = gl_account~companycode
                   AND cldoc~fiscalyear  = gl_account~fiscalyear
*                     AND cldoc~glaccount   = gl_account~glaccount
                   AND cldoc~accountingdocument    = journalentryitem~accountingdocument
                   AND cldoc~customer    = gl_account~customer
                   AND cldoc~totalamntinbl IS INITIAL
        WHERE cldoc~customer IS NULL
*           AND journalentryitem~clearingjournalentry IS INITIAL
    AND journalentryitem~postingdate                IN @lr_postingdate_range
    AND journalentryitem~fiscalyear                 IN @lr_fiscalyear_range
*         AND journalentryitem~balancetransactioncurrency IN @lr_cuki_range
         AND journalentryitem~ledger = '0L'
         AND journalentryitem~debitcreditcode = 'H'
         AND journalentryitem~isreversed IS INITIAL
         AND journalentryitem~isreversal IS INITIAL
         GROUP BY gl_account~customeraccountgroup, gl_account~customer, gl_account~customername, gl_account~glaccount,
         journalentryitem~balancetransactioncurrency, journalentryitem~companycodecurrency,
         journalentryitem~isreversal, journalentryitem~debitcreditcode
         ORDER BY gl_account~customeraccountgroup, gl_account~customer, gl_account~glaccount, journalentryitem~balancetransactioncurrency
         INTO CORRESPONDING FIELDS OF TABLE @lt_phatsinh_co.
    ENDIF.
    "- Phát sinh CÓ (reversed check) NaVTT/update 03.04.2025
    SELECT a~customeraccountgroup,
           a~customer,
           a~customername,
*           a~glaccount,
           SUM( a~amountinbalancetransaccrcy ) AS balance ,
           a~balancetransactioncurrency,
           a~typesodu,
           a~isreversal,
           a~debitcreditcode,
           SUM( a~amountincompanycodecurrency ) AS amountcompcode ,
           a~companycodecurrency
      FROM @lt_phatsinh_co_isreversal AS a
      GROUP BY a~customeraccountgroup,
               a~customer,
               a~customername,
*               a~glaccount,
               a~balancetransactioncurrency,
               a~companycodecurrency,
               a~isreversal,
               a~debitcreditcode,
               a~typesodu
      ORDER BY a~customeraccountgroup,
               a~customer,
*               a~glaccount,
               a~balancetransactioncurrency
    APPENDING TABLE @lt_phatsinh_co.


    "-----------------------------------------------"
    "-- sum PS Có
    SELECT ps_co~customeraccountgroup,
           ps_co~customer,
           ps_co~customername,
*           ps_co~glaccount,
           SUM( ps_co~balance ) AS balance ,
           ps_co~balancetransactioncurrency,
           SUM( ps_co~amountcompcode ) AS amountcompcode ,
           ps_co~companycodecurrency,
           ps_co~typesodu
      FROM @lt_phatsinh_co AS ps_co
      GROUP BY ps_co~customeraccountgroup,
               ps_co~customer,
               ps_co~customername,
*               ps_co~glaccount,
               ps_co~balancetransactioncurrency,
               ps_co~companycodecurrency,
               ps_co~typesodu
    APPENDING CORRESPONDING FIELDS OF TABLE @lt_sodu.

    "-- sum PS Nợ
    SELECT ps_no~customeraccountgroup,
           ps_no~customer,
           ps_no~customername,
*           ps_no~glaccount,
           SUM( ps_no~balance ) AS balance ,
           ps_no~balancetransactioncurrency,
           SUM( ps_no~amountcompcode ) AS amountcompcode ,
           ps_no~companycodecurrency,
           ps_no~typesodu
     FROM @lt_phatsinh_no AS ps_no
     GROUP BY ps_no~customeraccountgroup,
              ps_no~customer,
              ps_no~customername,
*              ps_no~glaccount,
              ps_no~balancetransactioncurrency,
              ps_no~companycodecurrency,
              ps_no~typesodu
    APPENDING CORRESPONDING FIELDS OF TABLE @lt_sodu.

    "-----------------------------------------------"
    DATA: lt_sodu_vn TYPE TABLE OF ty_sodu,
          lt_sodu_nt TYPE TABLE OF ty_sodu,
          ls_sodu    TYPE ty_sodu.

    LOOP AT lt_sodu INTO ls_sodu.
      CASE ls_sodu-balancetransactioncurrency.
        WHEN 'VND'.
          APPEND ls_sodu TO lt_sodu_vn.
        WHEN OTHERS.
          APPEND ls_sodu TO lt_sodu_nt.
      ENDCASE.
    ENDLOOP.

    SORT lt_sodu_vn BY customeraccountgroup customer glaccount typesodu.
    SORT lt_sodu_nt BY customeraccountgroup customer glaccount typesodu.


    "-----------------------------------------------"
    "-- Cuối kì -> Ending Balance = Starting Balance + Total Debit – Total Credit
    "-----------------------------------------------"
    DATA: lv_dauki_no_nt    TYPE p LENGTH 13 DECIMALS 2,
          lv_dauki_no_vn    TYPE p LENGTH 13 DECIMALS 2,
          lv_dauki_co_nt    TYPE p LENGTH 13 DECIMALS 2,
          lv_dauki_co_vn    TYPE p LENGTH 13 DECIMALS 2,

          lv_phatsinh_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_phatsinh_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_phatsinh_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_phatsinh_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_cuoiki_vn      TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_nt      TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_no_nt   TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_no_vn   TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_co_nt   TYPE p LENGTH 13 DECIMALS 2,
          lv_cuoiki_co_vn   TYPE p LENGTH 13 DECIMALS 2.

    DATA: lv_total_dk_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_dk_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_total_dk_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_dk_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_total_ps_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ps_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ps_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ps_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_total_ck_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ck_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ck_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_total_ck_co_vn TYPE p LENGTH 13 DECIMALS 2.

    DATA: lv_subtotal_dk_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_dk_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_dk_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_dk_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_subtotal_ps_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ps_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ps_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ps_co_vn TYPE p LENGTH 13 DECIMALS 2,

          lv_subtotal_ck_no_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ck_no_vn TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ck_co_nt TYPE p LENGTH 13 DECIMALS 2,
          lv_subtotal_ck_co_vn TYPE p LENGTH 13 DECIMALS 2.

*    DATA: lt_lines TYPE TABLE OF ty_lines,
*          ls_lines TYPE ty_lines.
*    DATA: lt_lines_exc TYPE TABLE OF ty_lines_exc,
*          ls_exc       TYPE ty_lines_exc.
    DATA: lt_data TYPE tt_data_zpm02,
          ls_data TYPE ty_data_zpm02.


    DATA lv_uuid_fi          TYPE uuid.
    TRY.
        lv_uuid_fi = cl_system_uuid=>if_system_uuid_rfc4122_static~create_uuid_c36_by_version( version = 4 ).
      CATCH cx_uuid_error INTO DATA(lx_err).
        DATA(lv_error3) = lx_err->get_text( ).  " Hoặc ghi log, v.v.
    ENDTRY.

    DELETE ADJACENT DUPLICATES FROM lt_about_glaccount COMPARING companycode customeraccountgroup customer.
    LOOP AT lt_about_glaccount INTO DATA(ls_glaccount).

      READ TABLE lt_sodu_vn TRANSPORTING NO FIELDS
                             WITH KEY customeraccountgroup = ls_glaccount-customeraccountgroup
                                      customer             = ls_glaccount-customer
*                                      glaccount = ls_glaccount-glaccount
                                      BINARY SEARCH.
      IF sy-subrc = 0.
        LOOP AT lt_sodu_vn INTO DATA(ls_sd_vn) FROM sy-tabix.
          IF ls_sd_vn-customeraccountgroup = ls_glaccount-customeraccountgroup AND
             ls_sd_vn-customer = ls_glaccount-customer. "AND ls_sd_vn-glaccount = ls_glaccount-glaccount.

*            ls_lines-items-balancetransactioncurrency = ls_sd_vn-balancetransactioncurrency.
*            ls_lines-items-companycodecurrency = ls_sd_vn-companycodecurrency.
            IF ls_sd_vn-typesodu = 'DK'.

              IF ls_sd_vn-amountcompcode >= 0.
                lv_dauki_no_vn = abs( ls_sd_vn-amountcompcode ).
              ELSE.
                lv_dauki_co_vn = abs( ls_sd_vn-amountcompcode ).
              ENDIF.

            ELSEIF ls_sd_vn-typesodu = 'PS_CO'.

              IF ls_sd_vn-amountcompcode > 0.
                lv_phatsinh_co_vn = ls_sd_vn-amountcompcode * -1.
              ELSE.
                lv_phatsinh_co_vn = abs( ls_sd_vn-amountcompcode ).
              ENDIF.

            ELSEIF ls_sd_vn-typesodu = 'PS_NO'.

              lv_phatsinh_no_vn = ls_sd_vn-amountcompcode.

            ENDIF.

          ELSE.
            EXIT.
          ENDIF.
        ENDLOOP.

*        MOVE-CORRESPONDING ls_glaccount TO ls_lines-items.
*        ls_lines-items-customercode = |{ ls_lines-items-customer ALPHA = OUT }|.

*        IF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS NOT INITIAL.
*
*          IF lv_date_from_fm <> lv_date_to_fm.
*            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm } - { lv_date_to_fm }|.
*          ELSE.
*            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
*          ENDIF.
*
*        ELSEIF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS INITIAL.
*          ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
*        ENDIF.

        "-- cuoi ki
        lv_cuoiki_vn = lv_dauki_no_vn - lv_dauki_co_vn + lv_phatsinh_no_vn - lv_phatsinh_co_vn.
        IF lv_cuoiki_vn >= 0.
          lv_cuoiki_no_vn = lv_cuoiki_vn.
        ELSE.
          lv_cuoiki_co_vn = lv_cuoiki_vn .
        ENDIF.

*        "-- currency excel
*        ls_lines-items-dauki_co_nt    = lv_dauki_co_nt .
*        ls_lines-items-dauki_no_nt    = lv_dauki_no_nt .
*        ls_lines-items-phatsinh_co_nt = lv_phatsinh_co_nt.
*        ls_lines-items-phatsinh_no_nt = lv_phatsinh_no_nt.
*        ls_lines-items-cuoiki_co_nt   = lv_cuoiki_co_nt .
*        ls_lines-items-cuoiki_no_nt   = lv_cuoiki_no_nt .
*        ls_lines-items-dauki_co_vn    = lv_dauki_co_vn .
*        ls_lines-items-dauki_no_vn    = lv_dauki_no_vn .
*        ls_lines-items-phatsinh_co_vn = lv_phatsinh_co_vn.
*        ls_lines-items-phatsinh_no_vn = lv_phatsinh_no_vn.
*        ls_lines-items-cuoiki_co_vn   = lv_cuoiki_co_vn.
*        ls_lines-items-cuoiki_no_vn   = lv_cuoiki_no_vn.

        "-- format currency
*        IF lv_dauki_co_vn IS NOT INITIAL.
*          ls_lines-items-dauki_co_vn_fm = format_amount( i_amount = lv_dauki_co_vn i_currency = 'VND' ).
*        ENDIF.

*        IF lv_dauki_no_vn IS NOT INITIAL.
*          ls_lines-items-dauki_no_vn_fm = format_amount( i_amount = lv_dauki_no_vn i_currency = 'VND' ).
*        ENDIF.

*        IF lv_phatsinh_co_vn IS NOT INITIAL.
*          IF lv_phatsinh_co_vn < 0.
*            ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_co_vn_fm = format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ).
*          ENDIF.
*        ENDIF.

*        IF lv_phatsinh_no_vn IS NOT INITIAL.
*          IF lv_phatsinh_no_vn < 0.
*            ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_vn ) i_currency = 'VND' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_no_vn_fm = format_amount( i_amount = lv_phatsinh_no_vn i_currency = 'VND' ).
*          ENDIF.
*        ENDIF.

*        IF lv_cuoiki_co_vn IS NOT INITIAL.
*          ls_lines-items-cuoiki_co_vn_fm = format_amount( i_amount = abs( lv_cuoiki_co_vn ) i_currency = 'VND' ).
*        ENDIF.
*
*        IF lv_cuoiki_no_vn IS NOT INITIAL.
*          ls_lines-items-cuoiki_no_vn_fm = format_amount( i_amount = abs( lv_cuoiki_no_vn ) i_currency = 'VND' ).
*        ENDIF.

        "-- line total
        lv_total_dk_no_vn = lv_total_dk_no_vn + lv_dauki_no_vn.
        lv_total_dk_co_vn = lv_total_dk_co_vn + lv_dauki_co_vn.
        lv_total_ps_no_vn = lv_total_ps_no_vn +  lv_phatsinh_no_vn.
        lv_total_ps_co_vn = lv_total_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_total_ck_no_vn = lv_total_ck_no_vn + lv_cuoiki_vn.
        ELSE.
          lv_total_ck_co_vn = lv_total_ck_co_vn + lv_cuoiki_vn.
        ENDIF.

        "-- line subtotal key customer quy đổi usd - vnd
        lv_subtotal_dk_no_vn = lv_subtotal_dk_no_vn + lv_dauki_no_vn.
        lv_subtotal_dk_co_vn = lv_subtotal_dk_co_vn + lv_dauki_co_vn.
        lv_subtotal_ps_no_vn = lv_subtotal_ps_no_vn +  lv_phatsinh_no_vn.
        lv_subtotal_ps_co_vn = lv_subtotal_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_subtotal_ck_no_vn = lv_subtotal_ck_no_vn + lv_cuoiki_vn.
        ELSE.
          lv_subtotal_ck_co_vn = lv_subtotal_ck_co_vn + lv_cuoiki_vn.
        ENDIF.

*        IF  ls_lines-items-dauki_co_nt_fm IS NOT INITIAL
*         OR ls_lines-items-dauki_no_nt_fm IS NOT INITIAL
*         OR ls_lines-items-phatsinh_co_nt_fm IS NOT INITIAL
*         OR ls_lines-items-phatsinh_no_nt_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_co_nt_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_no_nt_fm IS NOT INITIAL
*         OR ls_lines-items-dauki_co_vn_fm IS NOT INITIAL
*         OR ls_lines-items-dauki_no_vn_fm IS NOT INITIAL
*         OR ls_lines-items-phatsinh_co_vn_fm  IS NOT INITIAL
*         OR ls_lines-items-phatsinh_no_vn_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_co_vn_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_no_vn_fm IS NOT INITIAL.
*          APPEND ls_lines TO lt_lines.
*          APPEND ls_lines-items TO lt_lines_exc. " excel
*        ENDIF.

        CLEAR: lv_cuoiki_vn,
        lv_dauki_no_vn, lv_dauki_co_vn, lv_phatsinh_no_vn, lv_phatsinh_co_vn, lv_cuoiki_no_vn, lv_cuoiki_co_vn,
        lv_dauki_no_nt, lv_dauki_co_nt, lv_phatsinh_no_nt, lv_phatsinh_co_nt, lv_cuoiki_no_nt, lv_cuoiki_co_nt .
      ENDIF.

      READ TABLE lt_sodu_nt TRANSPORTING NO FIELDS
                            WITH KEY customeraccountgroup = ls_glaccount-customeraccountgroup
                            customer = ls_glaccount-customer
*                            glaccount = ls_glaccount-glaccount
                            BINARY SEARCH.
      IF sy-subrc = 0.
        LOOP AT lt_sodu_nt INTO DATA(ls_sd_nt) FROM sy-tabix.
          IF ls_sd_nt-customeraccountgroup = ls_glaccount-customeraccountgroup AND
             ls_sd_nt-customer = ls_glaccount-customer. "AND ls_sd_nt-glaccount = ls_glaccount-glaccount.

*            ls_lines-items-balancetransactioncurrency = ls_sd_nt-balancetransactioncurrency.
*            ls_lines-items-companycodecurrency = ls_sd_nt-companycodecurrency.

            IF ls_sd_nt-typesodu = 'DK'.

              IF ls_sd_nt-balance >= 0.
                lv_dauki_no_nt = abs( ls_sd_nt-balance ).
                lv_dauki_no_vn = abs( ls_sd_nt-amountcompcode ). " quy đổi usd - vnd
              ELSE.
                lv_dauki_co_nt = abs( ls_sd_nt-balance ).
                lv_dauki_co_vn = abs( ls_sd_nt-amountcompcode ). " quy đổi usd - vnd
              ENDIF.

            ELSEIF ls_sd_nt-typesodu = 'PS_CO'.

              IF ls_sd_nt-balance > 0.
                lv_phatsinh_co_nt = ls_sd_nt-balance * -1.
              ELSE.
                lv_phatsinh_co_nt = abs( ls_sd_nt-balance ) .
              ENDIF.

              IF ls_sd_nt-amountcompcode > 0.
                lv_phatsinh_co_vn =  ls_sd_nt-amountcompcode * -1." quy đổi usd - vnd
              ELSE.
                lv_phatsinh_co_vn =  abs( ls_sd_nt-amountcompcode )." quy đổi usd - vnd
              ENDIF.

            ELSEIF ls_sd_nt-typesodu = 'PS_NO'.

              lv_phatsinh_no_nt = ls_sd_nt-balance.
              lv_phatsinh_no_vn = ls_sd_nt-amountcompcode." quy đổi usd - vnd

            ENDIF.

          ELSE.
            EXIT.
          ENDIF.
        ENDLOOP.

*        MOVE-CORRESPONDING ls_glaccount TO ls_lines-items.
*        ls_lines-items-customercode = |{ ls_lines-items-customer ALPHA = OUT }|.

*        IF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS NOT INITIAL.
*
*          IF lv_date_from_fm <> lv_date_to_fm.
*            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm } - { lv_date_to_fm }|.
*          ELSE.
*            ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
*          ENDIF.
*
*        ELSEIF lv_date_from_fm IS NOT INITIAL AND lv_date_to_fm IS INITIAL.
*          ls_lines-items-postingdate_fromto  = |{ lv_date_from_fm }|.
*        ENDIF.

        "-- cuoi ki
        lv_cuoiki_nt = lv_dauki_no_nt - lv_dauki_co_nt + lv_phatsinh_no_nt - lv_phatsinh_co_nt.

        IF lv_cuoiki_nt >= 0.
          lv_cuoiki_no_nt = lv_cuoiki_nt.
        ELSE.
          lv_cuoiki_co_nt = lv_cuoiki_nt.
        ENDIF.

        "-- quy đổi cuối kì usd - vnd
        lv_cuoiki_vn = lv_dauki_no_vn - lv_dauki_co_vn + lv_phatsinh_no_vn - lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_cuoiki_no_vn = lv_cuoiki_vn.
        ELSE.
          lv_cuoiki_co_vn = lv_cuoiki_vn.
        ENDIF.

        "-- currency excel
*        ls_lines-items-dauki_co_nt    = lv_dauki_co_nt .
*        ls_lines-items-dauki_no_nt    = lv_dauki_no_nt .
*        ls_lines-items-phatsinh_co_nt = lv_phatsinh_co_nt.
*        ls_lines-items-phatsinh_no_nt = lv_phatsinh_no_nt.
*        ls_lines-items-cuoiki_co_nt   = lv_cuoiki_co_nt .
*        ls_lines-items-cuoiki_no_nt   = lv_cuoiki_no_nt .
*        ls_lines-items-dauki_co_vn    = lv_dauki_co_vn .
*        ls_lines-items-dauki_no_vn    = lv_dauki_no_vn .
*        ls_lines-items-phatsinh_co_vn = lv_phatsinh_co_vn.
*        ls_lines-items-phatsinh_no_vn = lv_phatsinh_no_vn.
*        ls_lines-items-cuoiki_co_vn   = lv_cuoiki_co_vn.
*        ls_lines-items-cuoiki_no_vn   = lv_cuoiki_no_vn.

        "-- format currency
*        IF lv_dauki_co_nt IS NOT INITIAL.
*          ls_lines-items-dauki_co_nt_fm = format_amount( i_amount = lv_dauki_co_nt i_currency = 'USD' ).
*        ENDIF.
*
*        IF lv_dauki_no_nt IS NOT INITIAL.
*          ls_lines-items-dauki_no_nt_fm = format_amount( i_amount = lv_dauki_no_nt i_currency = 'USD' ).
*        ENDIF.
*
*        IF lv_phatsinh_co_nt IS NOT INITIAL.
*          IF lv_phatsinh_co_nt < 0.
*            ls_lines-items-phatsinh_co_nt_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_nt ) i_currency = 'USD' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_co_nt_fm = format_amount( i_amount = lv_phatsinh_co_nt i_currency = 'USD' ).
*          ENDIF.
*        ENDIF.
*
*        IF lv_phatsinh_no_nt IS NOT INITIAL.
*          IF lv_phatsinh_no_nt < 0.
*            ls_lines-items-phatsinh_no_nt_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_nt ) i_currency = 'USD' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_no_nt_fm = format_amount( i_amount = lv_phatsinh_no_nt i_currency = 'USD' ).
*          ENDIF.
*        ENDIF.
*
*        IF lv_cuoiki_co_nt IS NOT INITIAL.
*          ls_lines-items-cuoiki_co_nt_fm = format_amount( i_amount = abs( lv_cuoiki_co_nt ) i_currency = 'USD' ).
*        ENDIF.
*
*        IF lv_cuoiki_no_nt IS NOT INITIAL.
*          ls_lines-items-cuoiki_no_nt_fm = format_amount( i_amount = abs( lv_cuoiki_no_nt ) i_currency = 'USD' ).
*        ENDIF.
*
*
*        "-- format currency quy đổi usd - vnd
*        IF lv_dauki_co_vn IS NOT INITIAL.
*          ls_lines-items-dauki_co_vn_fm = format_amount( i_amount = lv_dauki_co_vn i_currency = 'VND' ).
*        ENDIF.
*
*        IF lv_dauki_no_vn IS NOT INITIAL.
*          ls_lines-items-dauki_no_vn_fm = lv_dauki_no_vn. "format_amount( i_amount = lv_dauki_no_vn i_currency = 'VND' ).
*        ENDIF.
*
*        IF lv_phatsinh_co_vn IS NOT INITIAL.
*          IF lv_phatsinh_co_vn < 0.
*            ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_co_vn_fm = format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ).
*          ENDIF.
*        ENDIF.
*
*        IF lv_phatsinh_no_vn IS NOT INITIAL.
*          IF lv_phatsinh_no_vn < 0.
*            ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_vn ) i_currency = 'VND' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_no_vn_fm = format_amount( i_amount = lv_phatsinh_no_vn i_currency = 'VND' ).
*          ENDIF.
*        ENDIF.
*
*        IF lv_cuoiki_co_vn IS NOT INITIAL.
*          ls_lines-items-cuoiki_co_vn_fm = format_amount( i_amount = abs( lv_cuoiki_co_vn ) i_currency = 'VND' ).
*        ENDIF.
*
*        IF lv_cuoiki_no_vn IS NOT INITIAL.
*          ls_lines-items-cuoiki_no_vn_fm = format_amount( i_amount = abs( lv_cuoiki_no_vn ) i_currency = 'VND' ).
*        ENDIF.

        "-- line total
        lv_total_dk_no_nt = lv_total_dk_no_nt + lv_dauki_no_nt.
        lv_total_dk_co_nt = lv_total_dk_co_nt + lv_dauki_co_nt.
        lv_total_ps_no_nt = lv_total_ps_no_nt +  lv_phatsinh_no_nt.
        lv_total_ps_co_nt = lv_total_ps_co_nt +  lv_phatsinh_co_nt.

        IF lv_cuoiki_nt >= 0.
          lv_total_ck_no_nt = lv_total_ck_no_nt + lv_cuoiki_nt.
        ELSE.
          lv_total_ck_co_nt = lv_total_ck_co_nt + lv_cuoiki_nt.
        ENDIF.

        "-- line total quy đổi usd - vnd
        lv_total_dk_no_vn = lv_total_dk_no_vn + lv_dauki_no_vn.
        lv_total_dk_co_vn = lv_total_dk_co_vn + lv_dauki_co_vn.
        lv_total_ps_no_vn = lv_total_ps_no_vn +  lv_phatsinh_no_vn.
        lv_total_ps_co_vn = lv_total_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_total_ck_no_vn = lv_total_ck_no_vn +  lv_cuoiki_vn.
        ELSE.
          lv_total_ck_co_vn = lv_total_ck_co_vn +  lv_cuoiki_vn.
        ENDIF.

        "-- line subtotal key customer
        lv_subtotal_dk_no_nt = lv_subtotal_dk_no_nt + lv_dauki_no_nt.
        lv_subtotal_dk_co_nt = lv_subtotal_dk_co_nt + lv_dauki_co_nt.
        lv_subtotal_ps_no_nt = lv_subtotal_ps_no_nt +  lv_phatsinh_no_nt.
        lv_subtotal_ps_co_nt = lv_subtotal_ps_co_nt +  lv_phatsinh_co_nt.

        IF lv_cuoiki_nt >= 0.
          lv_subtotal_ck_no_nt = lv_subtotal_ck_no_nt + lv_cuoiki_nt.
        ELSE.
          lv_subtotal_ck_co_nt = lv_subtotal_ck_co_nt + lv_cuoiki_nt.
        ENDIF.

        "-- line subtotal key customer quy đổi usd - vnd
        lv_subtotal_dk_no_vn = lv_subtotal_dk_no_vn + lv_dauki_no_vn.
        lv_subtotal_dk_co_vn = lv_subtotal_dk_co_vn + lv_dauki_co_vn.
        lv_subtotal_ps_no_vn = lv_subtotal_ps_no_vn +  lv_phatsinh_no_vn.
        lv_subtotal_ps_co_vn = lv_subtotal_ps_co_vn +  lv_phatsinh_co_vn.

        IF lv_cuoiki_vn >= 0.
          lv_subtotal_ck_no_vn = lv_subtotal_ck_no_vn + lv_cuoiki_vn.
        ELSE.
          lv_subtotal_ck_co_vn = lv_subtotal_ck_co_vn + lv_cuoiki_vn.
        ENDIF.

*        IF  ls_lines-items-dauki_co_nt_fm IS NOT INITIAL
*         OR ls_lines-items-dauki_no_nt_fm IS NOT INITIAL
*         OR ls_lines-items-phatsinh_co_nt_fm IS NOT INITIAL
*         OR ls_lines-items-phatsinh_no_nt_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_co_nt_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_no_nt_fm IS NOT INITIAL
*         OR ls_lines-items-dauki_co_vn_fm IS NOT INITIAL
*         OR ls_lines-items-dauki_no_vn_fm IS NOT INITIAL
*         OR ls_lines-items-phatsinh_co_vn_fm  IS NOT INITIAL
*         OR ls_lines-items-phatsinh_no_vn_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_co_vn_fm IS NOT INITIAL
*         OR ls_lines-items-cuoiki_no_vn_fm IS NOT INITIAL.
*          ls_lines-items-zlevel = 'A'.
*
*          APPEND ls_lines TO lt_lines.
*          APPEND ls_lines-items TO lt_lines_exc. " excel
*
*        ENDIF.

        CLEAR:  lv_cuoiki_vn, lv_cuoiki_nt,
        lv_dauki_no_vn, lv_dauki_co_vn, lv_phatsinh_no_vn, lv_phatsinh_co_vn, lv_cuoiki_no_vn, lv_cuoiki_co_vn,
        lv_dauki_no_nt, lv_dauki_co_nt, lv_phatsinh_no_nt, lv_phatsinh_co_nt, lv_cuoiki_no_nt, lv_cuoiki_co_nt .
      ENDIF.

**-- Subtotal
      AT END OF customeraccountgroup.
*        CLEAR: ls_lines.
*        "-- begin: total line
*        IF ls_glaccount-customeraccountgroup = 'Z10'.
*          ls_lines-items-customername = |Tổng nhóm trong nước|.
*        ELSEIF ls_glaccount-customeraccountgroup = 'Z20'.
*          ls_lines-items-customername = |Tổng nhóm nước ngoài|.
*        ELSEIF ls_glaccount-customeraccountgroup = 'Z30'.
*          ls_lines-items-customername = |Tổng nhóm NH, HQ, CQNN|.
*        ELSEIF ls_glaccount-customeraccountgroup = 'Z40'.
*          ls_lines-items-customername = |Tổng nhóm nội bộ|.
*        ELSEIF ls_glaccount-customeraccountgroup = 'Z50'.
*          ls_lines-items-customername = |Tổng nhóm nhân viên|.
*        ELSE.
*          ls_lines-items-customername = |Tổng|.
*        ENDIF.

*          ls_lines-items-balancetransactioncurrency = 'USD'.
*          ls_lines-items-companycodecurrency = 'VND'.

*        IF lv_subtotal_dk_co_nt IS NOT INITIAL.
*          ls_lines-items-dauki_co_nt_fm = |{ format_amount( i_amount = lv_subtotal_dk_co_nt i_currency = 'USD' ) }|.
*        ENDIF.

*        IF lv_subtotal_dk_no_nt IS NOT INITIAL.
*          ls_lines-items-dauki_no_nt_fm = |{ format_amount( i_amount = lv_subtotal_dk_no_nt i_currency = 'USD' ) }|.
*        ENDIF.
*
*        IF lv_subtotal_ps_co_nt IS NOT INITIAL.
*          IF lv_subtotal_ps_co_nt < 0.
*            ls_lines-items-phatsinh_co_nt_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_co_nt ) i_currency = 'USD' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_co_nt_fm = |{ format_amount( i_amount = abs( lv_subtotal_ps_co_nt ) i_currency = 'USD' ) }|.
*          ENDIF.
*        ENDIF.

*        IF lv_subtotal_ps_no_nt IS NOT INITIAL.
*          IF lv_subtotal_ps_no_nt < 0.
*            ls_lines-items-phatsinh_no_nt_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_no_nt ) i_currency = 'USD' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_no_nt_fm = |{ format_amount( i_amount = lv_subtotal_ps_no_nt i_currency = 'USD' ) }|.
*          ENDIF.
*        ENDIF.

*        IF ( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) < 0.
*          ls_lines-items-cuoiki_co_nt_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) i_currency = 'USD' ) }|.
*        ELSE.
*          ls_lines-items-cuoiki_no_nt_fm = |{ format_amount( i_amount = ( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) i_currency = 'USD' ) }|.
*        ENDIF.


*        IF lv_subtotal_dk_co_vn IS NOT INITIAL.
*          ls_lines-items-dauki_co_vn_fm = |{ format_amount( i_amount = lv_subtotal_dk_co_vn i_currency = 'VND' ) }|.
*        ENDIF.
*
*        IF lv_subtotal_dk_no_vn IS NOT INITIAL.
*          ls_lines-items-dauki_no_vn_fm = |{ format_amount( i_amount = lv_subtotal_dk_no_vn i_currency = 'VND' ) }|.
*        ENDIF.
*
*        IF lv_subtotal_ps_co_vn IS NOT INITIAL.
*          IF lv_subtotal_ps_co_vn < 0.
*            ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_co_vn ) i_currency = 'VND' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_co_vn_fm = |{ format_amount( i_amount = lv_subtotal_ps_co_vn i_currency = 'VND' ) }|.
*          ENDIF.
*        ENDIF.

*        IF lv_subtotal_ps_no_vn IS NOT INITIAL.
*          IF lv_subtotal_ps_no_vn < 0.
*            ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_no_vn ) i_currency = 'VND' ) })|.
*          ELSE.
*            ls_lines-items-phatsinh_no_vn_fm = |{ format_amount( i_amount = lv_subtotal_ps_no_vn i_currency = 'VND' ) }|.
*          ENDIF.
*        ENDIF.

        "Replace {
*        IF ( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) > 0.
*          ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = ( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
*        ELSE.
*          ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
*        ENDIF. } by {
*        IF lv_subtotal_ck_no_vn IS NOT INITIAL.
*          ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
*        ENDIF.
*
*        IF lv_subtotal_ck_co_vn IS NOT INITIAL .
*          ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_vn ) i_currency = 'VND' ) }|.
*        ENDIF. " } endReplace




*        ls_lines-items-zlevel = 'B'.

*        APPEND ls_lines TO lt_lines.
*        APPEND ls_lines-items TO lt_lines_exc." excel

        CLEAR:  lv_subtotal_dk_co_nt, lv_subtotal_dk_no_nt, lv_subtotal_ps_co_nt, lv_subtotal_ps_no_nt, lv_subtotal_ck_co_nt, lv_subtotal_ck_no_nt,
               lv_subtotal_dk_co_vn, lv_subtotal_dk_no_vn, lv_subtotal_ps_co_vn, lv_subtotal_ps_no_vn, lv_subtotal_ck_co_vn, lv_subtotal_ck_no_vn.
        "-- end: total line
      ENDAT.
    ENDLOOP.


    DATA: lv_logo TYPE string.
    DATA: lo_logo       TYPE REF TO zcl_get_logo_company.
    DATA: lo_api  TYPE REF TO zcl_get_long_text.

    lo_logo = NEW #( ).
    lo_api = NEW #( ).

    DATA(lv_currdate) = cl_abap_context_info=>get_system_date(  ).
    DATA(lv_current_date) = |Ngày { lv_currdate+6(2) } Tháng { lv_currdate+4(2) } Năm { lv_currdate+0(4) }|.

    " Begin: Fill header line
    "Truc test
    DELETE ADJACENT DUPLICATES FROM lt_about_glaccount
                          COMPARING companycode customer.
    LOOP AT lt_about_glaccount ASSIGNING FIELD-SYMBOL(<lfs_header>).
      AT NEW companycode.

        MOVE-CORRESPONDING <lfs_header> TO ls_header.
        ls_header-object_id = lv_uuid_fi.
        ls_header-currentdate = lv_current_date.

        IF lv_postingdate_from_fm IS NOT INITIAL AND lv_postingdate_to_fm IS NOT INITIAL.
          IF lv_postingdate_from_fm <> lv_postingdate_to_fm.
            ls_header-postingdate_fromto = |Từ ngày: { lv_postingdate_from_fm } đến ngày: { lv_postingdate_to_fm }|.
          ELSE.
            ls_header-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
          ENDIF.
        ELSEIF lv_postingdate_from_fm IS NOT INITIAL AND lv_postingdate_to_fm IS INITIAL.
          ls_header-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
        ENDIF.

        ls_header-postingdate = lv_prev_postingdate. "--> Note: fill data temp tránh lỗi hệ thống sai data type
        APPEND ls_header TO lt_header.
        CLEAR: ls_header.

        "-- itab export PDF Header
        MOVE-CORRESPONDING <lfs_header> TO ls_data.
        ls_data-object_id = lv_uuid_fi.
        ls_data-compmst = |Mã số thuế: { ls_data-compmst }|.
        ls_data-glaccount_1line = lv_glacc_grp.
        ls_data-currentdate = lv_current_date.

        IF lv_postingdate_from_fm IS NOT INITIAL AND lv_postingdate_to_fm IS NOT INITIAL.
          IF lv_postingdate_from_fm <> lv_postingdate_to_fm.
            ls_data-postingdate_fromto = |Từ ngày: { lv_postingdate_from_fm } đến ngày: { lv_postingdate_to_fm }|.
          ELSE.
            ls_data-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
          ENDIF.
        ELSEIF lv_postingdate_from_fm IS NOT INITIAL AND lv_postingdate_to_fm IS INITIAL.
          ls_data-postingdate_fromto = |Ngày: { lv_postingdate_from_fm }|.
        ENDIF.

*        READ TABLE s_filter-nguoilap INTO DATA(ls_nl) INDEX 1.
*        IF sy-subrc = 0. ls_data-nguoilap = ls_nl-low. ENDIF.
*
*        READ TABLE s_filter-ketoan   INTO DATA(ls_kt) INDEX 1.
*        IF sy-subrc = 0. ls_data-ketoan   = ls_kt-low. ENDIF.
*
*        READ TABLE s_filter-giamdoc  INTO DATA(ls_gd) INDEX 1.
*        IF sy-subrc = 0. ls_data-giamdoc  = ls_gd-low. ENDIF.
*
*        ls_data-items = lt_lines. "-items itab
*        ls_data-itemsexc = lt_lines_exc. "-items itab excel

        "================ USD =================

*        IF lv_total_dk_no_nt IS NOT INITIAL.
*          ls_data-total_dauki_no_nt = |{ format_amount( i_amount = lv_total_dk_no_nt i_currency = 'USD' ) }|.
*        ENDIF.
*
*        IF lv_total_dk_co_nt IS NOT INITIAL.
*          ls_data-total_dauki_co_nt = |{ format_amount( i_amount = lv_total_dk_co_nt i_currency = 'USD' ) }|.
*        ENDIF.
*
*        IF lv_total_ps_no_nt IS NOT INITIAL.
*          IF lv_total_ps_no_nt < 0.
*            ls_data-total_phatsinh_no_nt = |({ format_amount( i_amount = abs( lv_total_ps_no_nt ) i_currency = 'USD' ) })|.
*          ELSE.
*            ls_data-total_phatsinh_no_nt = |{ format_amount( i_amount = lv_total_ps_no_nt i_currency = 'USD' ) }|.
*          ENDIF.
*        ENDIF.
*
*        IF lv_total_ps_co_nt IS NOT INITIAL.
*          IF lv_total_ps_co_nt < 0.
*            ls_data-total_phatsinh_co_nt = |({ format_amount( i_amount = abs( lv_total_ps_co_nt ) i_currency = 'USD' ) })|.
*          ELSE.
*            ls_data-total_phatsinh_co_nt = |{ format_amount( i_amount = lv_total_ps_co_nt i_currency = 'USD' ) }|.
*          ENDIF.
*        ENDIF.
*
*        IF lv_total_ck_no_nt IS NOT INITIAL.
*          ls_data-total_cuoiki_no_nt = |{ format_amount( i_amount =  abs( lv_total_ck_no_nt ) i_currency = 'USD' ) }|.
*        ENDIF.
*
*        IF lv_total_ck_co_nt IS NOT INITIAL.
*          ls_data-total_cuoiki_co_nt = |{ format_amount( i_amount = abs( lv_total_ck_co_nt ) i_currency = 'USD' ) }|.
*        ENDIF.


        "================ VND =================
        IF lv_total_dk_no_vn IS NOT INITIAL.
          ls_data-total_dauki_no_vn = lv_total_dk_no_vn.
        ENDIF.

        IF lv_total_dk_co_vn IS NOT INITIAL.
          ls_data-total_dauki_co_vn = lv_total_dk_co_vn.
        ENDIF.

        IF lv_total_ps_no_vn IS NOT INITIAL.
          IF lv_total_ps_no_vn < 0.
            ls_data-total_phatsinh_no_vn =  abs( lv_total_ps_no_vn ) .
          ELSE.
            ls_data-total_phatsinh_no_vn =  lv_total_ps_no_vn .
          ENDIF.
        ENDIF.

        IF lv_total_ps_co_vn IS NOT INITIAL.
          IF lv_total_ps_co_vn < 0.
            ls_data-total_phatsinh_co_vn =  abs( lv_total_ps_co_vn ) .
          ELSE.
            ls_data-total_phatsinh_co_vn =  lv_total_ps_co_vn .
          ENDIF.
        ENDIF.


        IF lv_total_ck_no_vn IS NOT INITIAL.
          ls_data-total_cuoiki_no_vn =  abs( lv_total_ck_no_vn ) .
        ENDIF.

        IF lv_total_ck_co_vn IS NOT INITIAL.
          ls_data-total_cuoiki_co_vn =  abs( lv_total_ck_co_vn ) .
        ENDIF.

        "title excel
*        ls_data-report_name = 'SỔ TỔNG HỢP CÔNG NỢ PHẢI THU KHÁCH HÀNG'.
*        ls_data-makh_tt     = 'Mã khách hàng'.
*        ls_data-tenkh_tt    = 'Tên khách hàng'.
*        ls_data-taikhoan_tt = 'Tài khoản'.
*        ls_data-dvt_tt      = 'Đơn vị tiền tệ'.
*        ls_data-nt_tt       = 'Số dư đầu kỳ ngoại tệ'.
*        ls_data-opvnd_tt    = 'Số dư đầu kỳ VND'.
*        ls_data-psnt_tt     = 'Phát sinh trong kỳ ngoại tệ'.
*        ls_data-psvnd_tt    = 'Phát sinh trong kỳ VND'.
*        ls_data-clnt_tt     = 'Số dư cuối kỳ ngoại tệ'.
*        ls_data-clvnd_tt    = 'Số dư cuối kỳ VND'.
*        ls_data-nnt_tt      = 'Nợ ngoại tệ'.
*        ls_data-cnt_tt      = 'Có ngoại tệ'.
*        ls_data-nvnd_tt     = 'Nợ VND'.
*        ls_data-cvnd_tt     = 'Có VND'.
*        ls_data-nguoilap_tt = 'Người lập'.
*        ls_data-giamdoc_tt  = 'Giám đốc'.
*        ls_data-ketoan_tt   = 'Kế Toán Trưởng'.
*        ls_data-tong_tt     = 'Tổng cộng'.

        " ZLOGO
*        lo_logo->get_logo( EXPORTING iv_company = <lfs_header>-companycode IMPORTING lv_logo = lv_logo ).
*        IF lv_logo IS INITIAL.
*          lo_logo->get_logo( EXPORTING iv_company = '1000' IMPORTING lv_logo = lv_logo ).
*        ENDIF.
*        ls_data-zlogo = lv_logo.

        APPEND ls_data TO lt_data.
        CLEAR: ls_data.

      ENDAT.
    ENDLOOP.
    " End: Fill header line

*** NEW LOGIC FOR ZRM02
*    DATA: lv_test TYPE p LENGTH 16 DECIMALS 2.
*    DATA(lt_data2) = lt_data.
*    CLEAR lt_data.
*    LOOP AT lt_data2 ASSIGNING FIELD-SYMBOL(<lf_data>).
*      ls_data = <lf_data>.
*
*      CLEAR: ls_data-items, ls_data-itemsexc.
*      "-- PDF
*      LOOP AT <lf_data>-items INTO DATA(ls_item). "GROUP BY ( cutomer = ls_item-items-customer ).
*        IF ls_lines-items-customercode IS INITIAL.
*          ls_lines-items = VALUE #( customercode = ls_item-items-customercode
*                                    customername = ls_item-items-customername
*                                    balancetransactioncurrency = ls_item-items-balancetransactioncurrency
*                                  ).
*        ENDIF.
*        "LOOP AT GROUP ls_item INTO DATA(ls_grp).
*        ls_lines-items-dauki_no_nt_fm += ls_item-items-dauki_no_nt_fm.
*        ls_lines-items-dauki_co_nt_fm += ls_item-items-dauki_co_nt_fm.
*
*        ls_lines-items-dauki_no_vn_fm += ls_item-items-dauki_no_vn_fm.
*        ls_lines-items-dauki_co_vn_fm += ls_item-items-dauki_co_vn_fm.
*
*        ls_lines-items-phatsinh_no_nt_fm += ls_item-items-phatsinh_no_nt_fm.
*        ls_lines-items-phatsinh_co_nt_fm += ls_item-items-phatsinh_co_nt_fm.
*
*        ls_lines-items-phatsinh_no_vn_fm += ls_item-items-phatsinh_no_vn_fm.
*        ls_lines-items-phatsinh_co_vn_fm += ls_item-items-phatsinh_co_vn_fm.
*
*        ls_lines-items-cuoiki_no_nt_fm   += ls_item-items-cuoiki_no_nt_fm.
*        ls_lines-items-cuoiki_co_nt_fm   += ls_item-items-cuoiki_co_nt_fm.
*
*        ls_lines-items-phatsinh_no_vn_fm += ls_item-items-phatsinh_no_vn_fm.
*        ls_lines-items-phatsinh_co_vn_fm += ls_item-items-phatsinh_co_vn_fm.
*        " ENDLOOP.
**        APPEND ls_lines TO ls_data-items.
**        CLEAR ls_lines.
*      ENDLOOP.
*      APPEND ls_lines TO ls_data-items.
*      CLEAR ls_lines.
*
*      "-- Excel
*      LOOP AT <lf_data>-itemsexc INTO DATA(ls_item_ex) GROUP BY ( cutomer = ls_item_ex-customer ).
*        LOOP AT GROUP ls_item_ex INTO DATA(ls_grpex).
*          ls_exc-dauki_no_nt_fm += ls_grpex-dauki_no_nt_fm.
*          ls_exc-dauki_co_nt_fm += ls_grpex-dauki_co_nt_fm.
*
*          ls_exc-dauki_no_vn_fm += ls_grpex-dauki_no_vn_fm.
*          ls_exc-dauki_co_vn_fm += ls_grpex-dauki_co_vn_fm.
*
*          ls_exc-phatsinh_no_nt_fm += ls_grpex-phatsinh_no_nt_fm.
*          ls_exc-phatsinh_co_nt_fm += ls_grpex-phatsinh_co_nt_fm.
*
*          ls_exc-phatsinh_no_vn_fm += ls_grpex-phatsinh_no_vn_fm.
*          ls_exc-phatsinh_co_vn_fm += ls_grpex-phatsinh_co_vn_fm.
*
*          ls_exc-cuoiki_no_nt_fm   += ls_grpex-cuoiki_no_nt_fm.
*          ls_exc-cuoiki_co_nt_fm   += ls_grpex-cuoiki_co_nt_fm.
*
*          ls_exc-phatsinh_no_vn_fm += ls_grpex-phatsinh_no_vn_fm.
*          ls_exc-phatsinh_co_vn_fm += ls_grpex-phatsinh_co_vn_fm.
*        ENDLOOP.
*        APPEND ls_exc TO ls_data-itemsexc.
*        CLEAR ls_exc.
*      ENDLOOP.
*
*      APPEND ls_data TO lt_data.
*    ENDLOOP.
***********************



    "-- form
*    DATA: ls_data_form TYPE ty_form.
*    ls_data_form = VALUE #( form = VALUE #( headers = lt_data ) ).
*
*    "render form PDF
*    DATA(lv_pdf) = render_form(
*      EXPORTING
*        ia_abap = ls_data_form
*    ).
*
*    "export Excel attachment
*    DATA: lv_attacment_exc TYPE zde_attachment,
*          lv_report        TYPE char72 VALUE 'ZRM02_DA',
*          lv_template      TYPE char72 VALUE 'ZRM02_DA_EXC'.
*
*    DATA: lo_excel       TYPE REF TO zcl_export_excel_xlsx.
*    lo_excel = NEW #( ).
*    lo_excel->export_excel( EXPORTING
*                            iv_template = lv_template
*                            iv_report = lv_report
*                            it_data = lt_data
*                            iv_generate = abap_false
*                            IMPORTING lv_context = lv_attacment_exc ).
*
*
*
*    GET TIME STAMP FIELD DATA(lv_timestamp).
*    LOOP AT lt_header ASSIGNING FIELD-SYMBOL(<lfs_data>).
*      <lfs_data>-attachment = lv_pdf.
*      <lfs_data>-mimetype = 'application/pdf'.
*      <lfs_data>-filename = |{ lv_timestamp }.pdf|.
*
*      "excel attachment
*      <lfs_data>-attachment_exc = lv_attacment_exc.
*      <lfs_data>-mimetype_exc = 'application/vnd.ms-excel'.
*      <lfs_data>-filename_exc = |{ lv_timestamp }.xlsx|.
*    ENDLOOP.
*
*    DATA(lo_saver) = NEW zcl_save_pdf_zpm02( ).
*
*    lo_saver->save_pdf_zpm02(
*      iv_reportid = 'ZRM02_DA'
*      iv_objectid = lv_uuid_fi
*      iv_pdf      = lv_pdf
*    ).
*
*    lo_saver->save_excel_zpm02(
*      iv_reportid = 'ZRM02_DA'
*      iv_objectid = lv_uuid_fi
*      iv_pdf      = lv_attacment_exc
*    ).
    CLEAR: lr_glaccount_range.
    et_table = lt_data.
  ENDMETHOD.

ENDCLASS.
