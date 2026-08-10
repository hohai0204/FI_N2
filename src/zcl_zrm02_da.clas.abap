CLASS zcl_zrm02_da DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC .

  PUBLIC SECTION.
    INTERFACES if_rap_query_provider .

    "----------------------------------"
    TYPES: BEGIN OF ty_pdf_line,
             dauki_no_nt_fm    TYPE string,
             dauki_no_vn_fm    TYPE string,
             dauki_co_nt_fm    TYPE string,
             dauki_co_vn_fm    TYPE string,
             phatsinh_no_nt_fm TYPE string,
             phatsinh_no_vn_fm TYPE string,
             phatsinh_co_nt_fm TYPE string,
             phatsinh_co_vn_fm TYPE string,
             cuoiki_no_nt_fm   TYPE string,
             cuoiki_no_vn_fm   TYPE string,
             cuoiki_co_nt_fm   TYPE string,
             cuoiki_co_vn_fm   TYPE string,
           END OF ty_pdf_line.

    "-- structure item line PDF
    TYPES: BEGIN OF ty_lines,
             BEGIN OF items,
               companycode                TYPE string,
               fiscalyear                 TYPE string,
               object_id                  TYPE uuid,
               postingdate_fromto         TYPE string,
               glaccount                  TYPE string,
               balancetransactioncurrency TYPE waers,
               companycodecurrency        TYPE waers,

               "-- about Customer
               customer                   TYPE string,
               customercode               TYPE string,
               customername               TYPE string,
               customeraccountgroup       TYPE string,

*               dauki_no_nt_fm             TYPE zde_amount,
*               dauki_no_vn_fm             TYPE zde_amount,
*               dauki_co_nt_fm             TYPE zde_amount,
*               dauki_co_vn_fm             TYPE zde_amount,
*               phatsinh_no_nt_fm          TYPE zde_amount,
*               phatsinh_no_vn_fm          TYPE zde_amount,
*               phatsinh_co_nt_fm          TYPE zde_amount,
*               phatsinh_co_vn_fm          TYPE zde_amount,
*               cuoiki_no_nt_fm            TYPE zde_amount,
*               cuoiki_no_vn_fm            TYPE zde_amount,
*               cuoiki_co_nt_fm            TYPE zde_amount,
*               cuoiki_co_vn_fm            TYPE zde_amount,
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

    "-- structure item line Excel
    TYPES: BEGIN OF ty_lines_exc,
             companycode                TYPE string,
             fiscalyear                 TYPE string,
             object_id                  TYPE uuid,
             postingdate_fromto         TYPE string,
             glaccount                  TYPE string,
             balancetransactioncurrency TYPE waers,
             companycodecurrency        TYPE waers,

             "-- about customer
             customer                   TYPE string,
             customercode               TYPE string,
             customername               TYPE string,
             customeraccountgroup       TYPE string,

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
           END OF ty_lines_exc.

    "-- table type item line PDF
    TYPES tt_zrm02_lines TYPE STANDARD TABLE OF ty_lines WITH EMPTY KEY.
    TYPES tt_zrm02_lines_exc TYPE STANDARD TABLE OF ty_lines_exc WITH EMPTY KEY.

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

             "-- items
             items                TYPE tt_zrm02_lines,
             zlogo                TYPE string,

             "-- items_excel
             itemsexc             TYPE tt_zrm02_lines_exc,

             "-- sum total
             total_dauki_no_nt    TYPE string,
             total_dauki_no_vn    TYPE string,
             total_dauki_co_nt    TYPE string,
             total_dauki_co_vn    TYPE string,

             total_phatsinh_no_nt TYPE string,
             total_phatsinh_no_vn TYPE string,
             total_phatsinh_co_nt TYPE string,
             total_phatsinh_co_vn TYPE string,

             total_cuoiki_no_nt   TYPE string,
             total_cuoiki_no_vn   TYPE string,
             total_cuoiki_co_nt   TYPE string,
             total_cuoiki_co_vn   TYPE string,

             "title excel
             nguoilap_tt          TYPE string,
             ketoan_tt            TYPE string,
             giamdoc_tt           TYPE string,
             report_name          TYPE string,
             makh_tt              TYPE string,
             tenkh_tt             TYPE string,
             taikhoan_tt          TYPE string,
             dvt_tt               TYPE string,
             nt_tt                TYPE string,
             opvnd_tt             TYPE string,
             psnt_tt              TYPE string,
             psvnd_tt             TYPE string,
             clnt_tt              TYPE string,
             clvnd_tt             TYPE string,
             nnt_tt               TYPE string,
             cnt_tt               TYPE string,
             nvnd_tt              TYPE string,
             cvnd_tt              TYPE string,
             tong_tt              TYPE string,
             t1                   TYPE string,
             t2                   TYPE string,
             t3                   TYPE string,
           END OF ty_data.

    "-- form pdf
    TYPES: BEGIN OF ty_form,
             BEGIN OF form,
               headers TYPE STANDARD TABLE OF ty_data WITH EMPTY KEY,
             END OF form,
           END OF ty_form.

    METHODS render_form
      IMPORTING ia_abap       TYPE any
      RETURNING VALUE(rv_pdf) TYPE xstring.

    METHODS abap2xml
      IMPORTING ia_abap            TYPE any
      RETURNING VALUE(rv_xml_data) TYPE string.

    METHODS dynamic_data
      IMPORTING i_data        TYPE any
                i_kind_type   TYPE c OPTIONAL
                i_name_parent TYPE string OPTIONAL
      CHANGING  co_writer     TYPE REF TO if_sxml_writer OPTIONAL.

  PROTECTED SECTION.
  PRIVATE SECTION.
    TYPES tt_report TYPE STANDARD TABLE OF zce_zrm02_da WITH EMPTY KEY.
    "Filter
    DATA: BEGIN OF s_filter,
            compcode    TYPE if_rap_query_filter=>tt_range_option,
            custaccgrp  TYPE if_rap_query_filter=>tt_range_option,
            customer    TYPE RANGE OF zfa_i_zrm02_view-customer,
            glaccount   TYPE if_rap_query_filter=>tt_range_option,
*            cuki        TYPE if_rap_query_filter=>tt_range_option,
            postingdate TYPE if_rap_query_filter=>tt_range_option,
            fiscalyear  TYPE if_rap_query_filter=>tt_range_option,
            nguoilap    TYPE if_rap_query_filter=>tt_range_option,
            ketoan      TYPE if_rap_query_filter=>tt_range_option,
            giamdoc     TYPE if_rap_query_filter=>tt_range_option,
            isclrdoc    TYPE string,
            object_id   TYPE if_rap_query_filter=>tt_range_option,
          END OF s_filter.

    TYPES: tt_pdf TYPE STANDARD TABLE OF ztb_pdf_zpm02,
           tt_xls TYPE STANDARD TABLE OF ztb_fifa_excel.

    METHODS set_selscreen
      IMPORTING
        it_filter TYPE if_rap_query_filter=>tt_name_range_pairs.

    METHODS get_data
      RETURNING
        VALUE(rt_data) TYPE tt_report.

    TYPES: ty_curr TYPE p LENGTH 13 DECIMALS 2.
    CLASS-METHODS format_amount
      IMPORTING
        i_amount        TYPE ty_curr
        i_currency      TYPE waers
      RETURNING
        VALUE(r_amount) TYPE string.

ENDCLASS.



CLASS zcl_zrm02_da IMPLEMENTATION.


  METHOD if_rap_query_provider~select.
    DATA: lt_data TYPE tt_report,
          ls_data TYPE zce_zrm02_da.

    "Pagination and Sorting
    DATA(top)              = io_request->get_paging( )->get_page_size( ).
    DATA(skip)             = io_request->get_paging( )->get_offset( ).
    DATA(requested_fields) = io_request->get_sort_elements( ).

    "Get & Set filter
    TRY.
        DATA(lo_filter) = io_request->get_filter( )->get_as_ranges( ).
      CATCH cx_rap_query_filter_no_range INTO DATA(lx_error).
        DATA(lv_err) = lx_error->get_text( ).  " Hoặc ghi log, v.v.
    ENDTRY.

    me->set_selscreen( lo_filter ).

    IF s_filter-object_id IS NOT INITIAL.
      SELECT *
        FROM ztb_pdf_zpm02
       WHERE object_id IN @s_filter-object_id
       ORDER BY object_id
      INTO TABLE @DATA(lt_pdf).

      SELECT *
        FROM ztb_fifa_excel
       WHERE object_id IN @s_filter-object_id
         AND report_id = 'ZRM02_DA'
      ORDER BY object_id
      INTO TABLE @DATA(lt_excel).

    ENDIF.


    IF lt_pdf IS NOT INITIAL.
      "-- Current date print
      READ TABLE lt_pdf ASSIGNING FIELD-SYMBOL(<lfs_pdf>) INDEX 1.
      IF sy-subrc = 0.
        MOVE-CORRESPONDING <lfs_pdf> TO ls_data.
*        ls_header-currentdate = lv_current_date.

        READ TABLE lt_excel ASSIGNING FIELD-SYMBOL(<lfs_excel>) INDEX 1.
        IF sy-subrc = 0.
          ls_data-attachment_exc = <lfs_excel>-attachment.
          ls_data-mimetype_exc   = <lfs_excel>-mimetype.
          ls_data-filename_exc   = <lfs_excel>-filename.
        ENDIF.

        APPEND ls_data TO lt_data.
      ENDIF.

** SET response
      io_response->set_data( lt_data ).

      IF io_request->is_total_numb_of_rec_requested(  ).
        io_response->set_total_number_of_records( lines( lt_data ) ).
      ENDIF.
    ENDIF.


    CHECK lt_pdf IS INITIAL.
**  Query Data
    lt_data = me->get_data( ).

** SET response
    io_response->set_data( lt_data ).

    IF io_request->is_total_numb_of_rec_requested(  ).
      io_response->set_total_number_of_records( lines( lt_data ) ).
    ENDIF.
  ENDMETHOD.


  METHOD get_data.
    DATA: lt_header TYPE TABLE OF zce_zrm02_da,
          ls_header TYPE zce_zrm02_da.


***  Begin: Get data processing
    DATA: lv_postingdate_from_fm TYPE string,
          lv_postingdate_to_fm   TYPE string,
          lv_date_from_fm        TYPE string,
          lv_date_to_fm          TYPE string.

    READ TABLE s_filter-postingdate INTO DATA(ls_date) INDEX 1.
    IF sy-subrc = 0.
      DATA(lv_prev_postingdate) =  ls_date-low.
      DATA(lv_next_postingdate) =  ls_date-high.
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
          journalentryitem~postingdate IN @s_filter-postingdate
      AND view_entity~companycode      IN @s_filter-compcode
      AND view_entity~fiscalyear       IN @s_filter-fiscalyear
      AND view_entity~customeraccountgroup IN @s_filter-custaccgrp
      AND view_entity~glaccount        IN @s_filter-glaccount
      AND view_entity~customer         IN @s_filter-customer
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
         journalentryitem~postingdate < @lv_prev_postingdate
        AND view_entity~companycode          IN @s_filter-compcode
        AND view_entity~customeraccountgroup IN @s_filter-custaccgrp
        AND view_entity~glaccount            IN @s_filter-glaccount
        AND view_entity~customer             IN @s_filter-customer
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

    IF s_filter-glaccount IS INITIAL.
      lv_glacc_grp = |Tài khoản: All|.
    ELSE.
      SELECT gl~glaccount, gl~glaccountlongname
        FROM i_glaccounttext AS gl
       WHERE 'YCOA'   = gl~chartofaccounts
         AND  gl~glaccount IN @s_filter-glaccount
       GROUP BY gl~glaccount,
                gl~glaccountlongname
       ORDER BY gl~glaccount
    INTO TABLE @DATA(lt_1line_gl).

      IF lines( lt_1line_gl ) < 3.
        LOOP AT lt_1line_gl INTO DATA(ls_grp_glacc).
          DATA(glaccountname) = |{ ls_grp_glacc-glaccount }-{ ls_grp_glacc-glaccountlongname }|.
          lv_glacc_grp = |{ lv_glacc_grp }; { glaccountname }|.
          CLEAR: ls_grp_glacc.
        ENDLOOP.

        SHIFT lv_glacc_grp LEFT BY 2 PLACES.
      ELSE. "TrucTT19 add
        LOOP AT lt_1line_gl INTO ls_grp_glacc.
          glaccountname = |{ ls_grp_glacc-glaccount+0(5) }*|.
          APPEND glaccountname TO lt_gl.
          CLEAR: glaccountname.
        ENDLOOP.

        SORT lt_gl.
        DELETE ADJACENT DUPLICATES FROM lt_gl.
        lv_glacc_grp = concat_lines_of( table = lt_gl  sep  = ';_' ).
        REPLACE ALL OCCURRENCES OF '_' IN lv_glacc_grp WITH | |.
      ENDIF.

      lv_glacc_grp = |Tài khoản: { lv_glacc_grp }|.
    ENDIF.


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
    IF s_filter-isclrdoc = abap_true.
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
     WHERE journalentryitem~postingdate IN @s_filter-postingdate
       AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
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
       WHERE journalentryitem~postingdate IN @s_filter-postingdate
         AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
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
      DELETE lt_phatsinh_no_isreversal WHERE postingdate NOT IN s_filter-postingdate.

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
      WHERE journalentryitem~postingdate IN @s_filter-postingdate
        AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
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
         WHERE journalentryitem~postingdate IN @s_filter-postingdate
           AND journalentryitem~fiscalyear IN @s_filter-fiscalyear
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
      DELETE lt_phatsinh_co_isreversal WHERE postingdate NOT IN s_filter-postingdate.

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
        WHERE journalentryitem~postingdate IN @s_filter-postingdate
          AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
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
       WHERE journalentryitem~postingdate IN @s_filter-postingdate
         AND journalentryitem~fiscalyear  IN @s_filter-fiscalyear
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
            AND journalentryitem~postingdate IN @s_filter-postingdate
            AND journalentryitem~fiscalyear IN @s_filter-fiscalyear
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
           AND journalentryitem~postingdate IN @s_filter-postingdate
           AND journalentryitem~fiscalyear IN @s_filter-fiscalyear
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
      DELETE lt_phatsinh_no_isreversal WHERE postingdate NOT IN s_filter-postingdate.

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
    AND journalentryitem~postingdate IN @s_filter-postingdate
    AND journalentryitem~fiscalyear IN @s_filter-fiscalyear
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
        AND journalentryitem~postingdate IN @s_filter-postingdate
        AND journalentryitem~fiscalyear IN @s_filter-fiscalyear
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
      DELETE lt_phatsinh_co_isreversal WHERE postingdate NOT IN s_filter-postingdate.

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
          AND journalentryitem~postingdate IN @s_filter-postingdate
          AND journalentryitem~fiscalyear IN @s_filter-fiscalyear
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
         AND journalentryitem~postingdate IN @s_filter-postingdate
         AND journalentryitem~fiscalyear IN @s_filter-fiscalyear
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

    DATA: lt_lines TYPE TABLE OF ty_lines,
          ls_lines TYPE ty_lines.
    DATA: lt_lines_exc TYPE TABLE OF ty_lines_exc,
          ls_exc       TYPE ty_lines_exc.
    DATA: lt_data TYPE TABLE OF ty_data,
          ls_data TYPE ty_data.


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

            ls_lines-items-balancetransactioncurrency = ls_sd_vn-balancetransactioncurrency.
            ls_lines-items-companycodecurrency = ls_sd_vn-companycodecurrency.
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

        MOVE-CORRESPONDING ls_glaccount TO ls_lines-items.
        ls_lines-items-customercode = |{ ls_lines-items-customer ALPHA = OUT }|.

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
        lv_cuoiki_vn = lv_dauki_no_vn - lv_dauki_co_vn + lv_phatsinh_no_vn - lv_phatsinh_co_vn.
        IF lv_cuoiki_vn >= 0.
          lv_cuoiki_no_vn = lv_cuoiki_vn.
        ELSE.
          lv_cuoiki_co_vn = lv_cuoiki_vn .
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

        "-- format currency
        IF lv_dauki_co_vn IS NOT INITIAL.
          ls_lines-items-dauki_co_vn_fm = format_amount( i_amount = lv_dauki_co_vn i_currency = 'VND' ).
        ENDIF.

        IF lv_dauki_no_vn IS NOT INITIAL.
          ls_lines-items-dauki_no_vn_fm = format_amount( i_amount = lv_dauki_no_vn i_currency = 'VND' ).
        ENDIF.

        IF lv_phatsinh_co_vn IS NOT INITIAL.
          IF lv_phatsinh_co_vn < 0.
            ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_lines-items-phatsinh_co_vn_fm = format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ).
          ENDIF.
        ENDIF.

        IF lv_phatsinh_no_vn IS NOT INITIAL.
          IF lv_phatsinh_no_vn < 0.
            ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_lines-items-phatsinh_no_vn_fm = format_amount( i_amount = lv_phatsinh_no_vn i_currency = 'VND' ).
          ENDIF.
        ENDIF.

        IF lv_cuoiki_co_vn IS NOT INITIAL.
          ls_lines-items-cuoiki_co_vn_fm = format_amount( i_amount = abs( lv_cuoiki_co_vn ) i_currency = 'VND' ).
        ENDIF.

        IF lv_cuoiki_no_vn IS NOT INITIAL.
          ls_lines-items-cuoiki_no_vn_fm = format_amount( i_amount = abs( lv_cuoiki_no_vn ) i_currency = 'VND' ).
        ENDIF.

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
          APPEND ls_lines-items TO lt_lines_exc. " excel
        ENDIF.

        CLEAR: ls_lines, lv_cuoiki_vn,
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

            ls_lines-items-balancetransactioncurrency = ls_sd_nt-balancetransactioncurrency.
            ls_lines-items-companycodecurrency = ls_sd_nt-companycodecurrency.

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

        MOVE-CORRESPONDING ls_glaccount TO ls_lines-items.
        ls_lines-items-customercode = |{ ls_lines-items-customer ALPHA = OUT }|.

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

        "-- format currency
        IF lv_dauki_co_nt IS NOT INITIAL.
          ls_lines-items-dauki_co_nt_fm = format_amount( i_amount = lv_dauki_co_nt i_currency = 'USD' ).
        ENDIF.

        IF lv_dauki_no_nt IS NOT INITIAL.
          ls_lines-items-dauki_no_nt_fm = format_amount( i_amount = lv_dauki_no_nt i_currency = 'USD' ).
        ENDIF.

        IF lv_phatsinh_co_nt IS NOT INITIAL.
          IF lv_phatsinh_co_nt < 0.
            ls_lines-items-phatsinh_co_nt_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_nt ) i_currency = 'USD' ) })|.
          ELSE.
            ls_lines-items-phatsinh_co_nt_fm = format_amount( i_amount = lv_phatsinh_co_nt i_currency = 'USD' ).
          ENDIF.
        ENDIF.

        IF lv_phatsinh_no_nt IS NOT INITIAL.
          IF lv_phatsinh_no_nt < 0.
            ls_lines-items-phatsinh_no_nt_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_nt ) i_currency = 'USD' ) })|.
          ELSE.
            ls_lines-items-phatsinh_no_nt_fm = format_amount( i_amount = lv_phatsinh_no_nt i_currency = 'USD' ).
          ENDIF.
        ENDIF.

        IF lv_cuoiki_co_nt IS NOT INITIAL.
          ls_lines-items-cuoiki_co_nt_fm = format_amount( i_amount = abs( lv_cuoiki_co_nt ) i_currency = 'USD' ).
        ENDIF.

        IF lv_cuoiki_no_nt IS NOT INITIAL.
          ls_lines-items-cuoiki_no_nt_fm = format_amount( i_amount = abs( lv_cuoiki_no_nt ) i_currency = 'USD' ).
        ENDIF.


        "-- format currency quy đổi usd - vnd
        IF lv_dauki_co_vn IS NOT INITIAL.
          ls_lines-items-dauki_co_vn_fm = format_amount( i_amount = lv_dauki_co_vn i_currency = 'VND' ).
        ENDIF.

        IF lv_dauki_no_vn IS NOT INITIAL.
          ls_lines-items-dauki_no_vn_fm = lv_dauki_no_vn. "format_amount( i_amount = lv_dauki_no_vn i_currency = 'VND' ).
        ENDIF.

        IF lv_phatsinh_co_vn IS NOT INITIAL.
          IF lv_phatsinh_co_vn < 0.
            ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_lines-items-phatsinh_co_vn_fm = format_amount( i_amount = abs( lv_phatsinh_co_vn ) i_currency = 'VND' ).
          ENDIF.
        ENDIF.

        IF lv_phatsinh_no_vn IS NOT INITIAL.
          IF lv_phatsinh_no_vn < 0.
            ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_phatsinh_no_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_lines-items-phatsinh_no_vn_fm = format_amount( i_amount = lv_phatsinh_no_vn i_currency = 'VND' ).
          ENDIF.
        ENDIF.

        IF lv_cuoiki_co_vn IS NOT INITIAL.
          ls_lines-items-cuoiki_co_vn_fm = format_amount( i_amount = abs( lv_cuoiki_co_vn ) i_currency = 'VND' ).
        ENDIF.

        IF lv_cuoiki_no_vn IS NOT INITIAL.
          ls_lines-items-cuoiki_no_vn_fm = format_amount( i_amount = abs( lv_cuoiki_no_vn ) i_currency = 'VND' ).
        ENDIF.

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
          APPEND ls_lines-items TO lt_lines_exc. " excel

        ENDIF.

        CLEAR: ls_lines, lv_cuoiki_vn, lv_cuoiki_nt,
        lv_dauki_no_vn, lv_dauki_co_vn, lv_phatsinh_no_vn, lv_phatsinh_co_vn, lv_cuoiki_no_vn, lv_cuoiki_co_vn,
        lv_dauki_no_nt, lv_dauki_co_nt, lv_phatsinh_no_nt, lv_phatsinh_co_nt, lv_cuoiki_no_nt, lv_cuoiki_co_nt .
      ENDIF.

**-- Subtotal
      AT END OF customeraccountgroup.
        CLEAR: ls_lines.
        "-- begin: total line
        IF ls_glaccount-customeraccountgroup = 'Z10'.
          ls_lines-items-customername = |Tổng nhóm trong nước|.
        ELSEIF ls_glaccount-customeraccountgroup = 'Z20'.
          ls_lines-items-customername = |Tổng nhóm nước ngoài|.
        ELSEIF ls_glaccount-customeraccountgroup = 'Z30'.
          ls_lines-items-customername = |Tổng nhóm NH, HQ, CQNN|.
        ELSEIF ls_glaccount-customeraccountgroup = 'Z40'.
          ls_lines-items-customername = |Tổng nhóm nội bộ|.
        ELSEIF ls_glaccount-customeraccountgroup = 'Z50'.
          ls_lines-items-customername = |Tổng nhóm nhân viên|.
        ELSE.
          ls_lines-items-customername = |Tổng|.
        ENDIF.

*          ls_lines-items-balancetransactioncurrency = 'USD'.
*          ls_lines-items-companycodecurrency = 'VND'.

        IF lv_subtotal_dk_co_nt IS NOT INITIAL.
          ls_lines-items-dauki_co_nt_fm = |{ format_amount( i_amount = lv_subtotal_dk_co_nt i_currency = 'USD' ) }|.
        ENDIF.

        IF lv_subtotal_dk_no_nt IS NOT INITIAL.
          ls_lines-items-dauki_no_nt_fm = |{ format_amount( i_amount = lv_subtotal_dk_no_nt i_currency = 'USD' ) }|.
        ENDIF.

        IF lv_subtotal_ps_co_nt IS NOT INITIAL.
          IF lv_subtotal_ps_co_nt < 0.
            ls_lines-items-phatsinh_co_nt_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_co_nt ) i_currency = 'USD' ) })|.
          ELSE.
            ls_lines-items-phatsinh_co_nt_fm = |{ format_amount( i_amount = abs( lv_subtotal_ps_co_nt ) i_currency = 'USD' ) }|.
          ENDIF.
        ENDIF.

        IF lv_subtotal_ps_no_nt IS NOT INITIAL.
          IF lv_subtotal_ps_no_nt < 0.
            ls_lines-items-phatsinh_no_nt_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_no_nt ) i_currency = 'USD' ) })|.
          ELSE.
            ls_lines-items-phatsinh_no_nt_fm = |{ format_amount( i_amount = lv_subtotal_ps_no_nt i_currency = 'USD' ) }|.
          ENDIF.
        ENDIF.

        IF ( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) < 0.
          ls_lines-items-cuoiki_co_nt_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) i_currency = 'USD' ) }|.
        ELSE.
          ls_lines-items-cuoiki_no_nt_fm = |{ format_amount( i_amount = ( lv_subtotal_ck_co_nt + lv_subtotal_ck_no_nt ) i_currency = 'USD' ) }|.
        ENDIF.


        IF lv_subtotal_dk_co_vn IS NOT INITIAL.
          ls_lines-items-dauki_co_vn_fm = |{ format_amount( i_amount = lv_subtotal_dk_co_vn i_currency = 'VND' ) }|.
        ENDIF.

        IF lv_subtotal_dk_no_vn IS NOT INITIAL.
          ls_lines-items-dauki_no_vn_fm = |{ format_amount( i_amount = lv_subtotal_dk_no_vn i_currency = 'VND' ) }|.
        ENDIF.

        IF lv_subtotal_ps_co_vn IS NOT INITIAL.
          IF lv_subtotal_ps_co_vn < 0.
            ls_lines-items-phatsinh_co_vn_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_co_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_lines-items-phatsinh_co_vn_fm = |{ format_amount( i_amount = lv_subtotal_ps_co_vn i_currency = 'VND' ) }|.
          ENDIF.
        ENDIF.

        IF lv_subtotal_ps_no_vn IS NOT INITIAL.
          IF lv_subtotal_ps_no_vn < 0.
            ls_lines-items-phatsinh_no_vn_fm = |({ format_amount( i_amount = abs( lv_subtotal_ps_no_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_lines-items-phatsinh_no_vn_fm = |{ format_amount( i_amount = lv_subtotal_ps_no_vn i_currency = 'VND' ) }|.
          ENDIF.
        ENDIF.

        "Replace {
*        IF ( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) > 0.
*          ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = ( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
*        ELSE.
*          ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_vn + lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
*        ENDIF. } by {
        IF lv_subtotal_ck_no_vn IS NOT INITIAL.
          ls_lines-items-cuoiki_no_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_no_vn ) i_currency = 'VND' ) }|.
        ENDIF.

        IF lv_subtotal_ck_co_vn IS NOT INITIAL .
          ls_lines-items-cuoiki_co_vn_fm = |{ format_amount( i_amount = abs( lv_subtotal_ck_co_vn ) i_currency = 'VND' ) }|.
        ENDIF. " } endReplace




        ls_lines-items-zlevel = 'B'.

        APPEND ls_lines TO lt_lines.
        APPEND ls_lines-items TO lt_lines_exc." excel

        CLEAR: ls_lines, lv_subtotal_dk_co_nt, lv_subtotal_dk_no_nt, lv_subtotal_ps_co_nt, lv_subtotal_ps_no_nt, lv_subtotal_ck_co_nt, lv_subtotal_ck_no_nt,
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

        READ TABLE s_filter-nguoilap INTO DATA(ls_nl) INDEX 1.
        IF sy-subrc = 0. ls_data-nguoilap = ls_nl-low. ENDIF.

        READ TABLE s_filter-ketoan   INTO DATA(ls_kt) INDEX 1.
        IF sy-subrc = 0. ls_data-ketoan   = ls_kt-low. ENDIF.

        READ TABLE s_filter-giamdoc  INTO DATA(ls_gd) INDEX 1.
        IF sy-subrc = 0. ls_data-giamdoc  = ls_gd-low. ENDIF.

        ls_data-items = lt_lines. "-items itab
        ls_data-itemsexc = lt_lines_exc. "-items itab excel

        "================ USD =================

        IF lv_total_dk_no_nt IS NOT INITIAL.
          ls_data-total_dauki_no_nt = |{ format_amount( i_amount = lv_total_dk_no_nt i_currency = 'USD' ) }|.
        ENDIF.

        IF lv_total_dk_co_nt IS NOT INITIAL.
          ls_data-total_dauki_co_nt = |{ format_amount( i_amount = lv_total_dk_co_nt i_currency = 'USD' ) }|.
        ENDIF.

        IF lv_total_ps_no_nt IS NOT INITIAL.
          IF lv_total_ps_no_nt < 0.
            ls_data-total_phatsinh_no_nt = |({ format_amount( i_amount = abs( lv_total_ps_no_nt ) i_currency = 'USD' ) })|.
          ELSE.
            ls_data-total_phatsinh_no_nt = |{ format_amount( i_amount = lv_total_ps_no_nt i_currency = 'USD' ) }|.
          ENDIF.
        ENDIF.

        IF lv_total_ps_co_nt IS NOT INITIAL.
          IF lv_total_ps_co_nt < 0.
            ls_data-total_phatsinh_co_nt = |({ format_amount( i_amount = abs( lv_total_ps_co_nt ) i_currency = 'USD' ) })|.
          ELSE.
            ls_data-total_phatsinh_co_nt = |{ format_amount( i_amount = lv_total_ps_co_nt i_currency = 'USD' ) }|.
          ENDIF.
        ENDIF.

        IF lv_total_ck_no_nt IS NOT INITIAL.
          ls_data-total_cuoiki_no_nt = |{ format_amount( i_amount =  abs( lv_total_ck_no_nt ) i_currency = 'USD' ) }|.
        ENDIF.

        IF lv_total_ck_co_nt IS NOT INITIAL.
          ls_data-total_cuoiki_co_nt = |{ format_amount( i_amount = abs( lv_total_ck_co_nt ) i_currency = 'USD' ) }|.
        ENDIF.


        "================ VND =================
        IF lv_total_dk_no_vn IS NOT INITIAL.
          ls_data-total_dauki_no_vn = |{ format_amount( i_amount = lv_total_dk_no_vn i_currency = 'VND' ) }|.
        ENDIF.

        IF lv_total_dk_co_vn IS NOT INITIAL.
          ls_data-total_dauki_co_vn = |{ format_amount( i_amount = lv_total_dk_co_vn i_currency = 'VND' ) }|.
        ENDIF.

        IF lv_total_ps_no_vn IS NOT INITIAL.
          IF lv_total_ps_no_vn < 0.
            ls_data-total_phatsinh_no_vn = |({ format_amount( i_amount = abs( lv_total_ps_no_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_data-total_phatsinh_no_vn = |{ format_amount( i_amount = lv_total_ps_no_vn i_currency = 'VND' ) }|.
          ENDIF.
        ENDIF.

        IF lv_total_ps_co_vn IS NOT INITIAL.
          IF lv_total_ps_co_vn < 0.
            ls_data-total_phatsinh_co_vn = |({ format_amount( i_amount = abs( lv_total_ps_co_vn ) i_currency = 'VND' ) })|.
          ELSE.
            ls_data-total_phatsinh_co_vn = |{ format_amount( i_amount = lv_total_ps_co_vn i_currency = 'VND' ) }|.
          ENDIF.
        ENDIF.


        IF lv_total_ck_no_vn IS NOT INITIAL.
          ls_data-total_cuoiki_no_vn = |{ format_amount( i_amount = abs( lv_total_ck_no_vn ) i_currency = 'VND' ) }|.
        ENDIF.

        IF lv_total_ck_co_vn IS NOT INITIAL.
          ls_data-total_cuoiki_co_vn = |{ format_amount( i_amount = abs( lv_total_ck_co_vn ) i_currency = 'VND' ) }|.
        ENDIF.

        "title excel
        ls_data-report_name = 'SỔ TỔNG HỢP CÔNG NỢ PHẢI THU KHÁCH HÀNG'.
        ls_data-makh_tt     = 'Mã khách hàng'.
        ls_data-tenkh_tt    = 'Tên khách hàng'.
        ls_data-taikhoan_tt = 'Tài khoản'.
        ls_data-dvt_tt      = 'Đơn vị tiền tệ'.
        ls_data-nt_tt       = 'Số dư đầu kỳ ngoại tệ'.
        ls_data-opvnd_tt    = 'Số dư đầu kỳ VND'.
        ls_data-psnt_tt     = 'Phát sinh trong kỳ ngoại tệ'.
        ls_data-psvnd_tt    = 'Phát sinh trong kỳ VND'.
        ls_data-clnt_tt     = 'Số dư cuối kỳ ngoại tệ'.
        ls_data-clvnd_tt    = 'Số dư cuối kỳ VND'.
        ls_data-nnt_tt      = 'Nợ ngoại tệ'.
        ls_data-cnt_tt      = 'Có ngoại tệ'.
        ls_data-nvnd_tt     = 'Nợ VND'.
        ls_data-cvnd_tt     = 'Có VND'.
        ls_data-nguoilap_tt = 'Người lập'.
        ls_data-giamdoc_tt  = 'Giám đốc'.
        ls_data-ketoan_tt   = 'Kế Toán Trưởng'.
        ls_data-tong_tt     = 'Tổng cộng'.

        " ZLOGO
        lo_logo->get_logo( EXPORTING iv_company = <lfs_header>-companycode IMPORTING lv_logo = lv_logo ).
        IF lv_logo IS INITIAL.
          lo_logo->get_logo( EXPORTING iv_company = '1000' IMPORTING lv_logo = lv_logo ).
        ENDIF.
        ls_data-zlogo = lv_logo.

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
    DATA: ls_data_form TYPE ty_form.
    ls_data_form = VALUE #( form = VALUE #( headers = lt_data ) ).

    "render form PDF
    DATA(lv_pdf) = render_form(
      EXPORTING
        ia_abap = ls_data_form
    ).

    "export Excel attachment
    DATA: lv_attacment_exc TYPE zde_attachment,
          lv_report        TYPE char72 VALUE 'ZRM02_DA',
          lv_template      TYPE char72 VALUE 'ZRM02_DA_EXC'.

    DATA: lo_excel       TYPE REF TO zcl_export_excel_xlsx.
    lo_excel = NEW #( ).
    lo_excel->export_excel( EXPORTING
                            iv_template = lv_template
                            iv_report = lv_report
                            it_data = lt_data
                            iv_generate = abap_false
                            IMPORTING lv_context = lv_attacment_exc ).



    GET TIME STAMP FIELD DATA(lv_timestamp).
    LOOP AT lt_header ASSIGNING FIELD-SYMBOL(<lfs_data>).
      <lfs_data>-attachment = lv_pdf.
      <lfs_data>-mimetype = 'application/pdf'.
      <lfs_data>-filename = |{ lv_timestamp }.pdf|.

      "excel attachment
      <lfs_data>-attachment_exc = lv_attacment_exc.
      <lfs_data>-mimetype_exc = 'application/vnd.ms-excel'.
      <lfs_data>-filename_exc = |{ lv_timestamp }.xlsx|.
    ENDLOOP.

    DATA(lo_saver) = NEW zcl_save_pdf_zpm02( ).

    lo_saver->save_pdf_zpm02(
      iv_reportid = 'ZRM02_DA'
      iv_objectid = lv_uuid_fi
      iv_pdf      = lv_pdf
    ).

    lo_saver->save_excel_zpm02(
      iv_reportid = 'ZRM02_DA'
      iv_objectid = lv_uuid_fi
      iv_pdf      = lv_attacment_exc
    ).

    rt_data = lt_header.
  ENDMETHOD.


  METHOD set_selscreen.
    LOOP AT it_filter INTO DATA(ls_range).
      CHECK ls_range-range IS NOT INITIAL.
      CASE ls_range-name.
        WHEN 'COMPANYCODE'.
          s_filter-compcode = ls_range-range.
        WHEN 'CUSTOMERACCOUNTGROUP'.
          s_filter-custaccgrp = ls_range-range.
        WHEN 'CUSTOMER'.
          LOOP AT ls_range-range ASSIGNING FIELD-SYMBOL(<ls_any_range>).
            APPEND VALUE #( sign = <ls_any_range>-sign
                            option = <ls_any_range>-option
                            low  = |{ <ls_any_range>-low ALPHA = IN }|
                            high = |{ <ls_any_range>-high ALPHA = IN }|
                        ) TO s_filter-customer.
          ENDLOOP.
*          s_filter-customer = ls_range-range.
        WHEN 'GLACCOUNT'.
          s_filter-glaccount = ls_range-range.
*        WHEN 'BALANCETRANSACTIONCURRENCY'.
*          s_filter-cuki = ls_range-range.
        WHEN 'POSTINGDATE'.
          s_filter-postingdate = ls_range-range.
        WHEN 'FISCALYEAR'.
          s_filter-fiscalyear = ls_range-range.
        WHEN 'NGUOILAP'.
          s_filter-nguoilap = ls_range-range.
        WHEN 'KETOAN'.
          s_filter-ketoan = ls_range-range.
        WHEN 'GIAMDOC'.
          s_filter-giamdoc = ls_range-range.
        WHEN 'IS_CLRDOC'.
          IF ls_range-range IS NOT INITIAL.
            s_filter-isclrdoc = ls_range-range[ 1 ]-low.
          ENDIF.
          "-- pdf
        WHEN 'OBJECT_ID'.
          s_filter-object_id = ls_range-range.
      ENDCASE.
    ENDLOOP.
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


  METHOD render_form.
    TRY.
        "-- Render Form
        DATA(lo_store) = NEW zcl_fp_tmpl_store_client(
              iv_use_destination_service = abap_false
              iv_service_instance_name   = 'ZADSTEMPLSTORE'
            ).

        "-- test lấy abap2xml
        DATA: lv_xml_string TYPE xstring,
              lv_xml        TYPE string.
        lv_xml = abap2xml( ia_abap ).

        DATA(ls_template) = lo_store->get_template_by_tcode( iv_tcode = 'ZRM02_DA' ).

        lv_xml_string = xco_cp=>string( lv_xml )->as_xstring( xco_cp_character=>code_page->utf_8 )->value.
        cl_fp_ads_util=>render_pdf( EXPORTING iv_xml_data     = lv_xml_string
                                              iv_xdp_layout   = ls_template-xdp_template
                                              iv_locale       = 'en_US'
                                              is_options      = VALUE #( trace_level = 4 ) " Use 0 in production environment
                                    IMPORTING
                                    " TODO: variable is assigned but never used (ABAP cleaner)
                                              ev_trace_string = DATA(lv_trace)
                                    " TODO: variable is assigned but never used (ABAP cleaner)
                                              ev_pdf          = DATA(lv_pdf) ).
        rv_pdf = lv_pdf.
      CATCH cx_fp_fdp_error zcx_fp_tmpl_store_error cx_fp_ads_util INTO DATA(exc).
        "Exception occurred whiling render_form
        DATA(lv_error_message) = exc->get_text( ).
    ENDTRY.
  ENDMETHOD.


  METHOD abap2xml.
    DATA(writer) = CAST if_sxml_writer( cl_sxml_string_writer=>create( type     = if_sxml=>co_xt_xml10
                                                                                      encoding = 'UTF-8' ) ).


    dynamic_data( EXPORTING i_data         = ia_abap
*                            i_kind_type    = cl_abap_typedescr=>typekind_struct2 "TrucTT19 delete
*                            i_name_mapping = zcl_einvoice=>name_mappings_request- preview_invoice "TrucTT19 delete
                  CHANGING  co_writer      = writer ).

    DATA(xml) = CAST cl_sxml_string_writer( writer )->get_output(  ).
    DATA(lv_xml) = xco_cp=>xstring( xml )->as_string( xco_cp_character=>code_page->utf_8 )->value.

    REPLACE '<?xml version="1.0" encoding="utf-8"?>' IN lv_xml WITH ''.

    RETURN lv_xml.
  ENDMETHOD.


  METHOD dynamic_data.
    DATA lo_table_descr         TYPE REF TO cl_abap_tabledescr.
    DATA lo_struct_descr        TYPE REF TO cl_abap_structdescr.
    DATA lo_struct_descr1       TYPE REF TO cl_abap_structdescr.
    DATA lo_line_type           TYPE REF TO cl_abap_typedescr.
    DATA lt_components          TYPE cl_abap_structdescr=>component_table.
*    DATA lt_comp_tab            TYPE STANDARD TABLE OF abap_compdescr.
    DATA ls_component           TYPE cl_abap_structdescr=>component.
    DATA lo_data_descr          TYPE REF TO cl_abap_datadescr.
    DATA lv_abap_kind_type      TYPE abap_typekind.
    DATA lv_abap_kind_type_comp TYPE abap_typekind.

*    DATA lv_field_name_mapping TYPE string.
    DATA lv_row_index           TYPE i.
    FIELD-SYMBOLS <lv_field> TYPE any.

    TRY.

        lo_data_descr ?= cl_abap_typedescr=>describe_by_data( i_data ).
        lv_abap_kind_type = lo_data_descr->type_kind. " i_kind_type.

        IF lv_abap_kind_type = cl_abap_typedescr=>typekind_table OR lv_abap_kind_type = cl_abap_typedescr=>kind_table.
          lo_table_descr = CAST cl_abap_tabledescr( lo_data_descr ).
          lo_line_type = lo_table_descr->get_table_line_type( ).
          lo_struct_descr ?= lo_line_type.
          LOOP AT i_data ASSIGNING FIELD-SYMBOL(<lfs_tab_line>).
*            co_writer->open_element(
*                name = COND #( WHEN i_name_parent IS SUPPLIED THEN |{ i_name_parent }_LINE| ELSE 'LINE' ) ).
            dynamic_data( EXPORTING i_data    = <lfs_tab_line>
                          CHANGING  co_writer = co_writer ).
*            co_writer->close_element( ).
          ENDLOOP.
          RETURN.
        ELSE.
          lo_struct_descr = CAST cl_abap_structdescr( lo_data_descr ).
        ENDIF.

        lt_components = lo_struct_descr->get_components( ).
*        lt_comp_tab = lo_struct_descr->components.

        LOOP AT lt_components INTO ls_component.
          lv_row_index = sy-tabix.
          lv_abap_kind_type_comp = ls_component-type->type_kind.

          IF ls_component-as_include = abap_true.
            lo_struct_descr1 ?= ls_component-type.
*            APPEND LINES OF lo_struct_descr1->get_components( ) TO lt_components.
            lv_row_index += 1.
            INSERT LINES OF lo_struct_descr1->get_components( ) INTO lt_components INDEX lv_row_index.
            CONTINUE.
          ENDIF.

          ASSIGN COMPONENT ls_component-name OF STRUCTURE i_data TO <lv_field>.
          IF <lv_field> IS NOT ASSIGNED.
            CONTINUE.
          ENDIF.

*          lv_field_name_mapping = name_mappings_request-preview_invoice[ abap = to_lower( ls_component-name ) ]-json.
          " lv_field_name_mapping = ls_component-name.
          co_writer->open_element( name = ls_component-name ).

          CASE lv_abap_kind_type_comp.
            WHEN cl_abap_typedescr=>typekind_table OR cl_abap_typedescr=>kind_table.
              dynamic_data( EXPORTING i_data        = <lv_field>
                                      i_kind_type   = lv_abap_kind_type_comp
                                      i_name_parent = ls_component-name     " Using for line item
                            CHANGING  co_writer     = co_writer ).
            WHEN cl_abap_typedescr=>typekind_struct1 OR cl_abap_typedescr=>typekind_struct2.
              dynamic_data( EXPORTING i_data      = <lv_field>
                                      i_kind_type = lv_abap_kind_type_comp
                            CHANGING  co_writer   = co_writer ).
              ##WHEN_DOUBLE_OK
            WHEN cl_abap_typedescr=>typekind_string
                OR cl_abap_typedescr=>typekind_num
                OR cl_abap_typedescr=>typekind_int
                OR cl_abap_typedescr=>typekind_int1
                OR cl_abap_typedescr=>typekind_int2
                OR cl_abap_typedescr=>typekind_int8
                OR cl_abap_typedescr=>typekind_char
                OR cl_abap_typedescr=>typekind_date
                OR cl_abap_typedescr=>typekind_decfloat
                OR cl_abap_typedescr=>typekind_decfloat16
                OR cl_abap_typedescr=>typekind_decfloat34
                OR cl_abap_typedescr=>typekind_float
                OR cl_abap_typedescr=>typekind_packed
                OR cl_abap_typedescr=>typekind_time
                OR cl_abap_typedescr=>typekind_utclong
                OR cl_abap_typedescr=>typekind_hex.

              co_writer->write_value( CONV #( <lv_field> ) ).

          ENDCASE.

          co_writer->close_element( ).
        ENDLOOP.

      CATCH cx_sxml_state_error INTO DATA(lx_sxml_error).
        " TODO: variable is assigned but never used (ABAP cleaner)
        DATA(lv_error_message) = lx_sxml_error->get_text( ).

      CATCH cx_sxml_name_error INTO DATA(lx_sxml_name_error).
        " TODO: variable is assigned but never used (ABAP cleaner)
        DATA(lv_error_message_1) = lx_sxml_name_error->get_text( ).
    ENDTRY.
  ENDMETHOD.
ENDCLASS.
