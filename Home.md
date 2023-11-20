Welcome to the mob_dir wiki!
*&---------------------------------------------------------------------*
**& Report ZISU_CM_CUSTOMER_UPLOAD
**&---------------------------------------------------------------------*
**& Description :
**& Requirement Provided By :
**& Code Written By :
**& Code Written On (DD.MM.YYYY):
**& Company Name :
**& Transport Request No :
**& Transaction code :
**&---------------------------------------------------------------------*
**&---------------------------------------------------------------------*
**& CHANGE HISTORY:
**& Date:
**& Changed By:
**& Description:
**"---------------------------------------------------------------------*
*&---------------------------------------------------------------------*
*& Report ZISU_CM_CUSTOMER_UPLOAD
*&---------------------------------------------------------------------*
*&
*&---------------------------------------------------------------------*
REPORT zisu_cm_customer_upload.
TYPE-POOLS: slis.
RANGES r_date FOR sy-datum.
DATA : lv         TYPE c LENGTH 3,
       l_filename TYPE string.
DATA : gt_cm_bp_data  TYPE TABLE OF zcm_bp_data,
*       gt_CM_BP_DATA1 TYPE TABLE OF zcm_s_dma_data,
       la_cm_bp_data  TYPE  zcm_bp_data,
       ls_cm_group_ca TYPE zcm_group_ca.
DATA : ls_return TYPE  bapiret2.

TYPES: BEGIN OF ty_final,
         app_num   TYPE bu_bpext,
         bp_number TYPE bu_partner,
         sr_number TYPE crmt_object_id_db,
         con_acc   TYPE vkont_kk,
         er_mss    TYPE string,
       END OF ty_final.

DATA : gt_final    TYPE TABLE OF ty_final.
DATA: gt_fieldcat TYPE slis_t_fieldcat_alv,
      lw_fieldcat TYPE slis_fieldcat_alv.

DATA:
  lv_rc          TYPE  i,
  lv_user_action TYPE  i,
  lt_file_table  TYPE  filetable,
  ls_file_table  LIKE LINE OF lt_file_table.
*DATA : lv_FILENAME_1 TYPE string.

SELECTION-SCREEN BEGIN OF BLOCK 0001 WITH FRAME TITLE TEXT-001.
  SELECTION-SCREEN BEGIN OF BLOCK 0002 WITH FRAME TITLE TEXT-002.
    PARAMETERS : p_bp   TYPE rlgrap-filename MODIF ID m2 . "OBLIGATORY.  " FOR spfli-carrid MODIF ID m1,
  SELECTION-SCREEN END OF BLOCK 0002.
SELECTION-SCREEN END OF BLOCK 0001.

INITIALIZATION.
  SET PF-STATUS 'STATUS_MAIN'.

AT SELECTION-SCREEN.
  "Provide the functionality to download Excel Template
  CASE sy-ucomm.
    WHEN 'CUSTTEMP'.
      PERFORM download_cust_template.
  ENDCASE.

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_bp.
*----------------------------------------------------------------------*


  cl_gui_frontend_services=>file_open_dialog(
      EXPORTING
        window_title        = 'Customer File'
        multiselection      = ''
        default_extension   = '*.xlsx'
        file_filter         = 'Text file (*.xlsx)|*.xlsx|All (*.*)|*.*'
      CHANGING
        file_table          = lt_file_table
        rc                  = lv_rc
        user_action         = lv_user_action
      EXCEPTIONS
        OTHERS              = 1 ).
  IF sy-subrc = 0.
    IF lv_user_action = cl_gui_frontend_services=>action_ok.
      IF lt_file_table IS NOT INITIAL.
        READ TABLE lt_file_table INTO ls_file_table INDEX 1.
        IF sy-subrc = 0.
          l_filename = ls_file_table-filename.
        ENDIF.
      ENDIF.
    ENDIF.
  ENDIF.

*  CALL METHOD cl_gui_frontend_services=>directory_browse
*    EXPORTING
*      window_title         = 'Directory to use'
*      initial_folder       = 'Z:'
*    CHANGING
*      selected_folder      = l_filename
*    EXCEPTIONS
*      cntl_error           = 1
*      error_no_gui         = 2
*      not_supported_by_gui = 3
*      OTHERS               = 4.
*  IF sy-subrc <> 0.
*    MESSAGE ID sy-msgid TYPE sy-msgty NUMBER sy-msgno
*               WITH sy-msgv1 sy-msgv2 sy-msgv3 sy-msgv4.
*  ENDIF.

*  ***
  p_bp = l_filename.


START-OF-SELECTION.

  DEFINE mig_fieldcat.
    CLEAR  lw_fieldcat.
           lw_fieldcat-col_pos      = &1.
           lw_fieldcat-fieldname    = &2.
           lw_fieldcat-seltext_l    = &3.
           lw_fieldcat-outputlen    = 500.
           APPEND lw_fieldcat TO gt_fieldcat.

  END-OF-DEFINITION.

  IF p_bp IS NOT INITIAL.

    PERFORM get_file_data_bp_excel.
    PERFORM create_bp.
  ENDIF.
  IF gt_final IS NOT INITIAL.
    PERFORM alv_dispaly.
  ENDIF.
*&---------------------------------------------------------------------*
*& Form Get_file_data
*&---------------------------------------------------------------------*
*& text
*&---------------------------------------------------------------------*
*& -->  p1        text
*& <--  p2        text
*&---------------------------------------------------------------------*
FORM get_file_data_bp .

  DATA : it_excel_data TYPE TABLE OF alsmex_tabline,
         lv_row_count  TYPE i,
         ls_file_data  TYPE zcm_bp_data,
         lv_bp         TYPE bu_partner,
         lv_mandt      TYPE char100.

  DATA : lv_bp_cat  TYPE  bu_type,
         lv_bp_role TYPE  partner_role.
  CALL FUNCTION 'ALSM_EXCEL_TO_INTERNAL_TABLE'
    EXPORTING
      filename                = p_bp
      i_begin_col             = 1
      i_begin_row             = 2
      i_end_col               = 200
      i_end_row               = 9999
    TABLES
      intern                  = it_excel_data
    EXCEPTIONS
      inconsistent_parameters = 1
      upload_ole              = 2
      OTHERS                  = 3.
  IF sy-subrc <> 0.

  ENDIF.


*Populate data to internal tables and structures

  SORT it_excel_data BY row col.
  lv_row_count =  |001|.
  DESCRIBE TABLE it_excel_data LINES DATA(lv_line).


  LOOP AT it_excel_data ASSIGNING FIELD-SYMBOL(<fs_excel_data>).
    IF lv_row_count NE <fs_excel_data>-row.
      IF ls_file_data-application_number IS NOT INITIAL.
        ls_file_data-created_date = sy-datum.
        APPEND  ls_file_data TO gt_cm_bp_data.
      ELSE.
*          ELSE.
        APPEND INITIAL LINE TO gt_final ASSIGNING FIELD-SYMBOL(<fs_final>).
        <fs_final>-app_num = lv_bp.
        CONCATENATE <fs_final>-er_mss  'Duplicate Application number' INTO <fs_final>-er_mss SEPARATED BY space.
        CLEAR : lv_bp.
        CLEAR : ls_file_data.
      ENDIF.
      lv_row_count = <fs_excel_data>-row.
      CLEAR ls_file_data.
    ENDIF.
    CASE <fs_excel_data>-col.
*      WHEN 004.

      WHEN 001.
*        SELECT SINGLE bpext FROM but000 INTO lv_BP WHERE bpext = <fs_excel_data>-value.
*        IF sy-subrc EQ 0.
*          CLEAR : ls_file_data.
*        ELSE.
*          IF <fs_excel_data>-value IS NOT INITIAL.
        ls_file_data-application_number         = <fs_excel_data>-value.
        TRANSLATE ls_file_data-application_number TO UPPER CASE.
*          ELSE.
*            lv_mandt = |Application number is mandatory|.
*          ENDIF.
*        ENDIF.
      WHEN 002.
*          ls_file_data-
      WHEN 003.
        DATA : lv_ptype TYPE char4.
        lv_ptype = <fs_excel_data>-value.
        CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
          EXPORTING
            input  = lv_ptype
          IMPORTING
            output = lv_ptype.
        ls_file_data-house_hold                 = lv_ptype.

*      WHEN 4.
*        ls_file_data-pre_reg_date_no            = <fs_excel_data>-value.
*      WHEN 5.
*        ls_file_data-pre_reg_time_no            = <fs_excel_data>-value.
      WHEN 4.
        ls_file_data-mobile_no                 = <fs_excel_data>-value.
      WHEN 5.
*        CONCATENATE <fs_excel_data>-value '.' INTO <fs_excel_data>-value.
*        ls_file_data-title                      = <fs_excel_data>-value.
        DATA : lv_ttype TYPE char4.
        lv_ttype = <fs_excel_data>-value.
        CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
          EXPORTING
            input  = lv_ttype
          IMPORTING
            output = lv_ttype.
        ls_file_data-title                 = lv_ttype.
      WHEN 6.
        ls_file_data-first_name                 = <fs_excel_data>-value.
      WHEN 7.
        ls_file_data-middle_name                = <fs_excel_data>-value.
      WHEN 8.
        ls_file_data-last_name                  = <fs_excel_data>-value.
      WHEN 9.
        CONCATENATE <fs_excel_data>-value+6(4) <fs_excel_data>-value+3(2) <fs_excel_data>-value+0(2) INTO  <fs_excel_data>-value.
        ls_file_data-date_of_birth              = <fs_excel_data>-value.

      WHEN 10.
        ls_file_data-grid_code                   = <fs_excel_data>-value.
      WHEN 11.
        ls_file_data-door_no                    = <fs_excel_data>-value.
      WHEN 12.
        ls_file_data-house_no                   = <fs_excel_data>-value.
      WHEN 13.
        ls_file_data-floor_no                   = <fs_excel_data>-value.
      WHEN 14.
        ls_file_data-ward_no                   = <fs_excel_data>-value.
      WHEN 15.
        ls_file_data-street_area                    = <fs_excel_data>-value.      "landmark
      WHEN 16.
        ls_file_data-land_mark                   = <fs_excel_data>-value.
      WHEN 17.
        ls_file_data-district                   = <fs_excel_data>-value.
      WHEN 18.
        ls_file_data-postal_code                = <fs_excel_data>-value.
      WHEN 19.
        ls_file_data-grid_name          = <fs_excel_data>-value.
      WHEN 20.
*        IF <fs_excel_data>-value IS NOT INITIAL.
        ls_file_data-state                      =  'Assam'."<fs_excel_data>-value.
*        ELSE.
*          lv_mandt = |State is mandatory|.
*        ENDIF.
      WHEN 21.
        ls_file_data-mobile_alternate                = <fs_excel_data>-value.
      WHEN 22.
        ls_file_data-email_address             = <fs_excel_data>-value.
      WHEN 23.
        DATA : lv_stype TYPE char4.
        lv_stype = <fs_excel_data>-value.
        CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
          EXPORTING
            input  = lv_stype
          IMPORTING
            output = lv_stype.
        ls_file_data-scheme                 = lv_stype.


      WHEN 24.
        ls_file_data-receiving_point              =  <fs_excel_data>-value.
      WHEN 25.
        ls_file_data-photo_identity_proof              =  <fs_excel_data>-value.
      WHEN 26.
        ls_file_data-photo_id_no               =  <fs_excel_data>-value.
      WHEN 27.
        ls_file_data-address_proof      =  <fs_excel_data>-value.
      WHEN 28.
        ls_file_data-address_proof_id_no        =  <fs_excel_data>-value.
      WHEN 29.
        ls_file_data-ownership_proof        =  <fs_excel_data>-value.
      WHEN 30.
        ls_file_data-ownership_proof_id_no          =  <fs_excel_data>-value.
      WHEN 31.
        ls_file_data-bank_name          =  <fs_excel_data>-value.
      WHEN 32.
        ls_file_data-pay_date          =  <fs_excel_data>-value.
      WHEN 33.
        ls_file_data-branch_name          =  <fs_excel_data>-value.
      WHEN 34.
        ls_file_data-trans_type          =  <fs_excel_data>-value.
      WHEN 35.
        ls_file_data-ref_id          =  <fs_excel_data>-value.
      WHEN 36.
        ls_file_data-paid_upamt          =  <fs_excel_data>-value.
      WHEN 37.
        ls_file_data-bank_cle_gl          =  <fs_excel_data>-value.
      WHEN 38.
        ls_file_data-house_bank          =  <fs_excel_data>-value.
      WHEN 39.
        ls_file_data-acc_id         =  <fs_excel_data>-value.
    ENDCASE.

    IF sy-tabix EQ lv_line.
      IF ls_file_data-application_number IS NOT INITIAL.
        ls_file_data-created_date = sy-datum.
        APPEND  ls_file_data TO gt_cm_bp_data.
      ELSE.
        APPEND INITIAL LINE TO gt_final ASSIGNING <fs_final>.
        <fs_final>-app_num = lv_bp.
        CONCATENATE <fs_final>-er_mss 'Duplicate Application number' INTO <fs_final>-er_mss SEPARATED BY space.
        CLEAR : lv_bp.
      ENDIF.
    ENDIF.
  ENDLOOP.
  SORT gt_cm_bp_data  BY application_number.
  DELETE ADJACENT DUPLICATES FROM gt_cm_bp_data COMPARING application_number.
*  MODIFY ZCM_BP_DATA FROM TABLE gt_CM_BP_DATA.
*  COMMIT WORK AND WAIT.

ENDFORM.
*&---------------------------------------------------------------------*
*& Form create_bp
*&---------------------------------------------------------------------*
*& text
*&---------------------------------------------------------------------*
*& -->  p1        text
*& <--  p2        text
*&---------------------------------------------------------------------*
FORM create_bp .

  DATA : lv_new_conn  TYPE REF TO zcl_cm_utility,
         lv_posting   TYPE REF TO zcl_fica_scheme_postings,
         lv_bp        TYPE bu_partner,
         lv_sr_no     TYPE crmt_object_id_db,
         l_number     TYPE ad_pagnmbr,
         lv_cont      TYPE vkont_kk,
         lv_cont_flag TYPE char1,        " gsp
         iv_fica      TYPE char1. ",
*         lv_cust_fields TYPE zcs_adp_cust_fields,
*         lv_reg_date    TYPE datum,
*         lv_total       TYPE zde_tot_amnt_nonup.

  SELECT * FROM zscheme_sd_ip1 INTO TABLE @DATA(lt_scheme) .
  SELECT * FROM zcm_group_ca INTO TABLE @DATA(lt_gc_ca) WHERE bp_type = 'ZDOM'.
  IF gt_cm_bp_data IS NOT INITIAL.

    SELECT  application_number , bp_number , vkont , sr_number FROM zcm_bp_data INTO TABLE @DATA(lt_bp) FOR ALL ENTRIES IN
            @gt_cm_bp_data WHERE application_number = @gt_cm_bp_data-application_number.
  ENDIF.
  CREATE OBJECT lv_new_conn.
  CREATE OBJECT lv_posting.

*SORT
  DATA(lv_rows) = lines( gt_cm_bp_data ).
  LOOP AT gt_cm_bp_data ASSIGNING FIELD-SYMBOL(<fs_bp_data>).

    CLEAR : lv_bp,lv_sr_no,lv_cont,iv_fica.

    APPEND INITIAL LINE TO gt_final ASSIGNING FIELD-SYMBOL(<fs_final>).

    lv_new_conn->gt_cm_bp_data = <fs_bp_data>.
    READ TABLE lt_gc_ca INTO ls_cm_group_ca WITH KEY grid_code = <fs_bp_data>-grid_code.
    lv_new_conn->gt_cm_ca_data = ls_cm_group_ca.

    IF line_exists( lt_bp[ application_number = <fs_bp_data>-application_number ] ).
      DATA(la_bp) = lt_bp[ application_number = <fs_bp_data>-application_number ].
      IF la_bp-bp_number IS NOT INITIAL AND la_bp-vkont IS NOT INITIAL AND la_bp-sr_number IS NOT INITIAL.
        <fs_final>-bp_number = la_bp-bp_number.
        <fs_final>-app_num      = <fs_bp_data>-application_number.
        <fs_final>-sr_number    = la_bp-sr_number.
        <fs_final>-con_acc      = la_bp-vkont . "la_bp-bp_number.  Gsp
        CONCATENATE  <fs_final>-er_mss 'Duplicate Application number' INTO <fs_final>-er_mss SEPARATED BY space.
        CLEAR : la_bp.
        CONTINUE.
      ENDIF.
    ENDIF.
    IF la_bp-bp_number IS INITIAL.
      PERFORM validactions_data USING <fs_bp_data>
                                CHANGING <fs_final>-er_mss.
      IF <fs_final>-er_mss IS NOT INITIAL.
        <fs_final>-app_num      = <fs_bp_data>-application_number.
        CLEAR : la_bp.
        CONTINUE.
      ENDIF.

      CALL METHOD lv_new_conn->create_bp
        IMPORTING
          es_bp     = lv_bp
          et_return = ls_return.
      IF ls_return-message IS NOT INITIAL.
        CONCATENATE <fs_final>-er_mss ls_return-message INTO <fs_final>-er_mss SEPARATED BY space.
      ENDIF.

    ELSE.
      lv_bp = la_bp-bp_number.
    ENDIF.
    IF lv_bp IS INITIAL .
      <fs_final>-app_num      = <fs_bp_data>-application_number.
      CONCATENATE <fs_final>-er_mss ', Error in Business Partner creation' INTO <fs_final>-er_mss SEPARATED BY space.
      CONTINUE.
    ENDIF.

*    CLEAR : la_bp.   " gsp
    IF lv_bp IS NOT INITIAL.
      CLEAR lv_cont_flag.
      IF la_bp-vkont IS INITIAL. "gsp
        CALL METHOD lv_new_conn->create_contratacct
          EXPORTING
            ev_partner = lv_bp
          IMPORTING
            ev_cont    = lv_cont
            es_return  = ls_return.

        IF ls_return-message IS NOT INITIAL.
          CONCATENATE <fs_final>-er_mss ls_return-message INTO <fs_final>-er_mss SEPARATED BY space.
        ENDIF.

      ELSE.                           "gsp
        lv_cont = la_bp-vkont.       " gsp
        lv_cont_flag = 'X'.
      ENDIF.   "gsp
      IF lv_cont IS INITIAL .
        <fs_final>-bp_number    = lv_bp.
        <fs_final>-app_num      = <fs_bp_data>-application_number.
        CONCATENATE <fs_final>-er_mss 'Error in contract account creation' INTO <fs_final>-er_mss SEPARATED BY space.
        CONTINUE.
      ENDIF.
*
      IF lv_cont IS NOT INITIAL.
        IF line_exists( lt_scheme[ cust_cl = <fs_bp_data>-scheme ] ).
          DATA(la_scheme) = lt_scheme[ cust_cl = <fs_bp_data>-scheme ].
          DATA(lv_amount) =  la_scheme-tot_amnt_payup.
          DATA(lv_amc)   = <fs_bp_data>-paid_upamt."la_scheme-reg_up  + la_scheme-con_sd_up_dom + la_scheme-admin_chg +  la_scheme-gas_con_sd_upfront.
*          CONCATENATE <fs_dma_data>-reg_date_no+6(4) <fs_dma_data>-reg_date_no+3(2) <fs_dma_data>-reg_date_no+0(2) INTO lv_reg_date.
*          lv_total   = <fs_dma_data>-amt_paid_pymt1.
*          IF lv_amount GT 0 ."OR lv_total IS NOT INITIAL.
*            iv_fica = abap_true.
        ENDIF.
        IF lv_cont IS NOT INITIAL AND lv_bp IS NOT INITIAL AND lv_cont_flag IS INITIAL. " gsp
          CALL METHOD lv_posting->post_fpsec1_connection_gas
            EXPORTING
              im_sec_gpart  = lv_bp
              im_sec_vkont  = lv_cont
              im_sec_scheme = la_scheme-cust_cl
              im_sec_amc    = lv_amc
*             im_scheme_name    = la_scheme-scheme_name
*             im_totamount  = la_scheme-tot_amnt_payup
*             im_paidamount = lv_total
            IMPORTING
              ex_return     = DATA(lv_ret).
*
*
          IF lv_ret IS NOT INITIAL.
            CONCATENATE <fs_final>-er_mss  lv_ret-message INTO <fs_final>-er_mss SEPARATED BY space.
            CONTINUE.
*
*              CLEAR lv_amount.
          ENDIF.

*          payment update for initial upfront payment

          IF lv_cont IS NOT INITIAL AND lv_bp IS NOT INITIAL AND lv_cont_flag IS INITIAL. " gsp
            CALL METHOD lv_posting->post_payment_lot_query1
              EXPORTING
                im_vkont        = lv_cont
                im_gpart        = lv_bp
                im_paidamount   = <fs_bp_data>-paid_upamt
                im_bank_name    = <fs_bp_data>-bank_name
                im_payment_date = <fs_bp_data>-pay_date
                im_branch_name  = <fs_bp_data>-branch_name
                im_type_trans   = <fs_bp_data>-trans_type
                im_bvrko        = <fs_bp_data>-bank_cle_gl
                im_hbkid        = <fs_bp_data>-house_bank
                im_hktid        = <fs_bp_data>-acc_id
                im_scheme       = la_scheme-cust_cl
*               im_scheme_name  = la_scheme-scheme_name
*               im_totamount    = la_scheme-tot_amnt_payup
*               im_paidamount   = lv_total
              IMPORTING
                ex_return       = DATA(lv_ret1).
*
*
            IF lv_ret IS NOT INITIAL.
              CONCATENATE <fs_final>-er_mss  lv_ret-message INTO <fs_final>-er_mss SEPARATED BY space.
              CONTINUE.
*
*              CLEAR lv_amount.
            ENDIF.
          ENDIF.
        ENDIF.
      ENDIF.
      CALL METHOD lv_new_conn->create_sr
        EXPORTING
          iv_bp     = lv_bp
          iv_ca     = lv_cont
*         iv_fica   = iv_fica
*         iv_cust_fields = lv_cust_fields
        IMPORTING
          es_req_no = lv_sr_no.

      IF lv_sr_no IS INITIAL.
        <fs_final>-bp_number    = lv_bp.
        <fs_final>-app_num      = <fs_bp_data>-application_number.
        <fs_final>-con_acc      = lv_cont.
      ENDIF.

      IF lv_sr_no IS INITIAL AND lv_cont IS NOT INITIAL AND lv_bp IS NOT INITIAL.  "GSP
        CONCATENATE <fs_final>-er_mss 'Error in SR creation' INTO <fs_final>-er_mss SEPARATED BY space.                          "GSP
*          CONTINUE.                                                                   "GSP
      ENDIF.
      "GSP
      "MAIL
*          IF lv_sr_no IS NOT INITIAL AND <fs_bp_data>-email_address IS NOT INITIAL.
*            CALL METHOD lv_new_conn->email_send
*              EXPORTING
*                iv_appno = <fs_dma_data>-application_number
*                iv_srreq = lv_sr_no
*                iv_crno  = lv_cont
*                iv_email = <fs_dma_data>-email_address
*                iv_cust  = abap_true.
*          ENDIF.

      "SMS
*          IF lv_sr_no IS NOT INITIAL AND <fs_bp_data>-cell_phone IS NOT INITIAL.
*            CLEAR : l_number.
*            IF sy-sysid = 'S4D' OR sy-sysid = 'S4Q'.
*              l_number  = '9818690967'."Manoj Pachava
*            ELSEIF sy-sysid = 'S4P'.
*              l_number  = <fs_dma_data>-cell_phone.
*            ENDIF.

*            CALL METHOD lv_new_conn->sms_send_customer
*              EXPORTING
*                lv_number  = l_number
*                lv_request = lv_sr_no
*                lv_ca      = lv_cont
*                lv_bp      = lv_bp.

*          ENDIF.

      <fs_bp_data>-sr_number = lv_sr_no.
      <fs_bp_data>-bp_number = lv_bp.
      <fs_bp_data>-vkont     = lv_cont.
      <fs_bp_data>-sr_number = lv_sr_no.
      <fs_bp_data>-bp_kind          = lv_new_conn->gt_cm_ca_data-bp_type.
      <fs_bp_data>-created_date   = sy-datum.


*      DATA date TYPE d.
*      IF <fs_bp_data>-date_of_birth NE '00000000'.
*        date = <fs_bp_data>-date_of_birth.
*        CLEAR <fs_bp_data>-date_of_birth.
*        <fs_bp_data>-date_of_birth = |{ date DATE = USER }|. "RAW, ISO, USER, ENVIRONMENT
*      ELSE.
*        CLEAR <fs_bp_data>-date_of_birth.
*      ENDIF.


      MODIFY zcm_bp_data FROM <fs_bp_data>.
      COMMIT WORK .
*    ELSE.
*      <fs_final>-er_mss       = |Invalid GA Code|.f
    ENDIF.
    CLEAR : la_bp. "gsp
    IF lv_bp IS NOT INITIAL AND lv_cont IS NOT INITIAL AND lv_sr_no IS NOT INITIAL.
      <fs_final>-bp_number = lv_bp.
      <fs_final>-app_num      = <fs_bp_data>-application_number.
      <fs_final>-sr_number    = lv_sr_no.
      <fs_final>-con_acc      = lv_cont.
      <fs_final>-er_mss       = |Record created successfully |.
    ELSE.
      <fs_final>-bp_number    = lv_bp.
      <fs_final>-app_num      = <fs_bp_data>-application_number.
      <fs_final>-er_mss       = <fs_final>-er_mss.
*      <fs_final>-er_mss       = |Error in creation of BP/CA/SR|.
    ENDIF.
* BOC by Prabh on 15/01/2023
    cl_progress_indicator=>progress_indicate(
      EXPORTING
         i_text               = | Total Number of records processed  { sy-tabix } / { lv_rows } |
         i_output_immediately  = 'X'
    ).
* EOC by Prabh on 15/01/2023
*    CLEAR date.
  ENDLOOP.



ENDFORM.
*&---------------------------------------------------------------------*
*& Form ALV_dispaly
*&---------------------------------------------------------------------*
*& text
*&---------------------------------------------------------------------*
*& -->  p1        text
*& <--  p2        text
*&---------------------------------------------------------------------*
FORM alv_dispaly .

  DATA: ls_layout  TYPE slis_layout_alv,
        ls_variant TYPE disvariant.

  ls_layout-zebra = abap_true.
  ls_layout-colwidth_optimize = abap_true.

  CONSTANTS : lc_srreq      TYPE char50  VALUE 'SR_NUMBER',
              lc_srname     TYPE char50  VALUE 'Service Request',
              lc_error      TYPE char50  VALUE 'ER_MSS',
              lc_errname    TYPE char50  VALUE  'Remarks',
              lc_appno      TYPE char50  VALUE 'APP_NUM',
              lc_appno_name TYPE char50  VALUE 'Application Number',
              lc_bp         TYPE char50  VALUE 'BP_NUMBER',
              lc_bpname     TYPE char50  VALUE 'PARTNER',
              lc_cont       TYPE char50  VALUE 'CON_ACC',
              lc_contname   TYPE char50  VALUE 'Contract account'..

  IF p_bp IS NOT INITIAL.
    mig_fieldcat      1     lc_appno      lc_appno_name         .
    mig_fieldcat      2     lc_bp         lc_bpname  .
    mig_fieldcat      3     lc_srreq      lc_srname .
    mig_fieldcat      4     lc_cont       lc_contname   .
    mig_fieldcat      5     lc_error      lc_errname   .

  ENDIF.

  CALL FUNCTION 'REUSE_ALV_GRID_DISPLAY'
    EXPORTING
      i_callback_program       = sy-repid
      i_callback_user_command  = 'USER_COMMAND'
      it_fieldcat              = gt_fieldcat
      is_layout                = ls_layout
      i_callback_pf_status_set = 'SET_PF_STATUS'
      i_save                   = 'A'
      is_variant               = ls_variant
    TABLES
      t_outtab                 = gt_final
    EXCEPTIONS
      program_error            = 1
      OTHERS                   = 2.

ENDFORM.
*&---------------------------------------------------------------------*
*& Form download_cust_template
*&---------------------------------------------------------------------*
*& text
*&---------------------------------------------------------------------*
*& -->  p1        text
*& <--  p2        text
*&---------------------------------------------------------------------*
FORM download_cust_template .
  DATA: lo_excel              TYPE REF TO zcl_excel,
        lo_worksheet          TYPE REF TO zcl_excel_worksheet,
        lo_style              TYPE REF TO zcl_excel_style,
        lo_style_date         TYPE REF TO zcl_excel_style,
        lo_style_editable     TYPE REF TO zcl_excel_style,
        lo_data_validation    TYPE REF TO zcl_excel_data_validation,
        lt_field_catalog      TYPE zexcel_t_fieldcatalog,
        ls_table_settings     TYPE zexcel_s_table_settings,
        ls_table_settings_out TYPE zexcel_s_table_settings,
        lv_style_guid         TYPE zexcel_cell_style,
        lv_row                TYPE char10,
        lo_border_light       TYPE REF TO zcl_excel_style_border,
        lv_validation         TYPE string,
        lo_fill               TYPE REF TO zcl_excel_style_fill,
        lo_fill_cell          TYPE REF TO zexcel_fill_type.

  FIELD-SYMBOLS: <lfs_field_catalog> TYPE zexcel_s_fieldcatalog.

  " Creates active sheet
  CREATE OBJECT: lo_excel, lo_border_light, lo_fill.

  " Get active sheet
  lo_worksheet = lo_excel->get_active_worksheet( ).
  lo_worksheet->set_title( ip_title = 'Customer' ).

  "C_STYLE_WARNING
  "Drop down for BP Type "
  lv_validation = '"ZDOM"'.
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.

*    lo_data_validation->type           = zcl_excel_data_validation=>C_STYLE_WARNING.
*  lo_style->fill->fgcolor-rgb  = zcl_excel_style_color=>c_white.
* lo_border_light->border_style = zcl_excel_style_border=>c_border_thin.
*  lo_fill->type =                   zcl_excel_style_fill=>c_fill_pattern_lightgray.
*  lo_data_validation->type           = zcl_excel_data_validation=>C_STYLE_WARNING.
*  lo_style->type =     zcl_excel_style_fill=>C_FILL_PATTERN_LIGHTGRAY.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'B'.
  lo_data_validation->cell_column_to = 'B'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  "Drop down for Premise Type "
  lv_validation = '"0014, 0015, 0016, 0017"'.
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'C'.
  lo_data_validation->cell_column_to = 'C'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = ''.
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_operator_greaterthan.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'D'.
  lo_data_validation->cell_column_to = 'D'.
  lo_data_validation->allowblank     = ' '.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  "Drop down for BP Type "Begin
  lv_validation = '"0001, 0002, 0006, 0007, 0009, 00011"'.
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'E'.
  lo_data_validation->cell_column_to = 'E'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  "Drop down for BP Type "Begin
*  lv_validation = '"0001, 0002, 0006, 0007, 0009, 00011"'.
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_date.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'I'.
  lo_data_validation->cell_column_to = 'I'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = '"DUL, DIB, TIN, MOR, SIV, NAZ, NAH, DIG, GOL, JOR, MAR, TIT, BAR"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'J'.
  lo_data_validation->cell_column_to = 'J'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

*   lv_validation = '"1, 2, 3,  4,  5,  6,  7,  8,  9,  10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25,"'.
*   lv_validation = '"26,  27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59,"'.
*   lv_validation = '"  60, 61, 62, 63, 64, 65, 66, 67, 68, 69, 70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88,"'.
*    lv_validation = '"89,  90, 91, 92, 93, 94, 95, 96, 97, 98, 99, 100"'.
*
*  "Drop down for BP Type "Begin
*  lo_data_validation = lo_worksheet->add_new_data_validation( ).
*  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
*  lo_data_validation->formula1       = lv_validation.
*  lo_data_validation->cell_row       = 2.
*  lo_data_validation->cell_row_to    = 10000.
*  lo_data_validation->cell_column    = 'N'.
*  lo_data_validation->cell_column_to = 'N'.
*  lo_data_validation->allowblank     = 'X'.
*  lo_data_validation->showdropdown   = 'X'.
*  CLEAR: lv_validation.

  lv_validation = '"Duliajan, Dibrugarh, Tinsukia, Moran, Sivsagar, Nazira, Naharkatia, Digboi, Golaghat, Jorhat, Margherita, Titabar, Barmathurapur"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'S'.
  lo_data_validation->cell_column_to = 'S'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = '"01, 02, 03"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'W'.
  lo_data_validation->cell_column_to = 'W'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = '"FS0002, ZVOT, ZAADH, ZPAN, ZANY"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'Y'.
  lo_data_validation->cell_column_to = 'Y'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = '"ZLAND, ZELBL, ZTEBL, ZNOJO, ZVOT, FS0002, ZANY"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'AA'.
  lo_data_validation->cell_column_to = 'AA'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = '"ZINDC, ZSSC, ZPOSS, ZANY"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'AC'.
  lo_data_validation->cell_column_to = 'AC'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = '"RTGS, NEFT, Cheque, Cash, POS"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'AH'.
  lo_data_validation->cell_column_to = 'AH'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

  lv_validation = '"0001, 0002, 0003"'.

  "Drop down for BP Type "Begin
  lo_data_validation = lo_worksheet->add_new_data_validation( ).
  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
  lo_data_validation->formula1       = lv_validation.
  lo_data_validation->cell_row       = 2.
  lo_data_validation->cell_row_to    = 10000.
  lo_data_validation->cell_column    = 'AM'.
  lo_data_validation->cell_column_to = 'AM'.
  lo_data_validation->allowblank     = 'X'.
  lo_data_validation->showdropdown   = 'X'.
  CLEAR: lv_validation.

*  lv_validation  = '"ZDOM, ZCOM, ZIND"'.
  "Drop down for BP Type "end.


*
*  "Add dropdown for Meter Location
*  lo_data_validation = lo_worksheet->add_new_data_validation( ).
*  lv_validation = |"'001, '002, '003, '004"|.
*
*  lo_data_validation->type           = zcl_excel_data_validation=>c_type_list.
*  lo_data_validation->formula1       = lv_validation.
*  lo_data_validation->cell_row       = 2.
*  lo_data_validation->cell_row_to    = 10000.
*  lo_data_validation->cell_column    = 'M'.
*  lo_data_validation->cell_column_to = 'M'.
*  lo_data_validation->allowblank     = 'X'.
*  lo_data_validation->showdropdown   = 'X'.


  " sheet style (white background)
*  lo_style = lo_excel->add_new_style( ).
*  lo_style->fill->filltype = zcl_excel_style_fill=>c_fill_solid.
*  lo_style->fill->fgcolor-rgb  = zcl_excel_style_color=>c_white.
*
*  lo_border_light->border_style = zcl_excel_style_border=>c_border_thin.
*  lo_style->borders->allborders = lo_border_light.
*  lv_style_guid = lo_style->get_guid( ).
*
*  lo_worksheet->zif_excel_sheet_properties~set_style( lv_style_guid ).

  " sheet style (white background)

*  lo_style->fill->filltype = zcl_excel_style_fill=>c_fill_solid.
*  lo_style->fill->fgcolor-rgb  = zcl_excel_style_color=>c_white.

  lo_style = lo_excel->add_new_style( ).
  lo_border_light->border_style = zcl_excel_style_border=>c_border_thin.
  lo_style->borders->allborders = lo_border_light.
  lv_style_guid = lo_style->get_guid( ).
  lo_worksheet->zif_excel_sheet_properties~set_style( lv_style_guid ).
  lo_style->fill->fgcolor-rgb  = zcl_excel_style_color=>c_white.

  lt_field_catalog = zcl_excel_common=>get_fieldcatalog( ip_table = gt_cm_bp_data ).


  LOOP AT lt_field_catalog ASSIGNING <lfs_field_catalog>.
    CASE <lfs_field_catalog>-fieldname.

      WHEN 'APPLICATION_NUMBER'.
        <lfs_field_catalog>-position   = 1.
        <lfs_field_catalog>-style_header   = lo_fill->c_fill_pattern_darkgray.
*        <lfs_field_catalog>-dynpfld    = abap_true.
*        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = |Application Number|.
*        lo_style->fill->fgcolor-rgb  = zcl_excel_style_color=>c_red.

      WHEN 'BP_KIND'.
        <lfs_field_catalog>-position   = 2.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = |BP Category|.
      WHEN 'HOUSE_HOLD'.
        <lfs_field_catalog>-position   = 3.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'House Hold Type'.
      WHEN 'MOBILE_NO'.
        <lfs_field_catalog>-position   = 4.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Mobile No'.
      WHEN 'TITLE'.
        <lfs_field_catalog>-position   = 5.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Title'.
      WHEN 'FIRST_NAME'.
        <lfs_field_catalog>-position   = 6.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'First name'.
      WHEN 'MIDDLE_NAME'.
        <lfs_field_catalog>-position   = 7.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Middle Name'.
      WHEN 'LAST_NAME'.
        <lfs_field_catalog>-position   = 8.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Last Name'.
      WHEN 'DATE_OF_BIRTH'.
        <lfs_field_catalog>-position   = 9.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Date of Birth'.
      WHEN 'GRID_CODE'.
        <lfs_field_catalog>-position   = 10.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Grid Code'.
      WHEN 'DOOR_NO'.
        <lfs_field_catalog>-position   = 11.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = |Door No|.
      WHEN 'HOUSE_NO'.
        <lfs_field_catalog>-position   = 12.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = |House No|.
      WHEN 'FLOOR_NO'.
        <lfs_field_catalog>-position   = 13.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Floor No'.
      WHEN 'WARD_NO'.
        <lfs_field_catalog>-position   = 14.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Ward No.'.
      WHEN 'STREET_AREA'.
        <lfs_field_catalog>-position   = 15.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Street/Area'.
      WHEN 'LAND_MARK'.
        <lfs_field_catalog>-position   = 16.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Landmark'.
      WHEN 'DISTRICT'.
        <lfs_field_catalog>-position   = 17.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'District'.
      WHEN 'POSTAL_CODE'.
        <lfs_field_catalog>-position   = 18.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Postal code'.
      WHEN 'GRID_NAME'.
        <lfs_field_catalog>-position   = 19.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Grid Name'.
      WHEN 'STATE'.
        <lfs_field_catalog>-position   = 20.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'state'.
      WHEN 'MOBILE_ALTERNATE'.
        <lfs_field_catalog>-position   = 21.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Mobile Number (Alternate)'.
      WHEN 'EMAIL_ADDRESS'.
        <lfs_field_catalog>-position   = 22.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Email Address'.
      WHEN 'SCHEME'.
        <lfs_field_catalog>-position   = 23.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Scheme ID'.
      WHEN 'RECEIVING_POINT'.
        <lfs_field_catalog>-position   = 24.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Receiving Point'.
*      WHEN 'ZUPAMT'.
*        <lfs_field_catalog>-position   = 25.
*        <lfs_field_catalog>-dynpfld    = abap_true.
*        <lfs_field_catalog>-style      = lo_style->get_guid( ).
*        <lfs_field_catalog>-scrtext_l  = 'Received Upfront Amount'.
      WHEN 'PHOTO_IDENTITY_PROOF'.
        <lfs_field_catalog>-position   = 25.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Photo Identity proof'.
      WHEN 'PHOTO_ID_NO'.
        <lfs_field_catalog>-position   = 26.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Photo Id Number'.
      WHEN 'ADDRESS_PROOF'.
        <lfs_field_catalog>-position   = 27.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Address ID Proof'.
      WHEN 'ADDRESS_PROOF_ID_NO'.
        <lfs_field_catalog>-position   = 28.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Address ID Number'.
      WHEN 'OWNERSHIP_PROOF'.
        <lfs_field_catalog>-position   = 29.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Ownership ID Proof'.
      WHEN 'OWNERSHIP_PROOF_ID_NO'.
        <lfs_field_catalog>-position   = 30.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Ownership ID Number'.
      WHEN 'BANK_NAME'.
        <lfs_field_catalog>-position   = 31.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Bank Name'.
      WHEN 'PAY_DATE'.
        <lfs_field_catalog>-position   = 32.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Date of Payment'.
      WHEN 'BRANCH_NAME'.
        <lfs_field_catalog>-position   = 33.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Branch Name'.
      WHEN 'TRANS_TYPE'.
        <lfs_field_catalog>-position   = 34.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Type of Transaction'.
      WHEN 'REF_ID'.
        <lfs_field_catalog>-position   = 35.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Reference ID'.
      WHEN 'PAID_UPAMT'.
        <lfs_field_catalog>-position   = 36.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Paid Amount'.
      WHEN 'BANK_CLE_GL'.
        <lfs_field_catalog>-position   = 37.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Bank Clearing GL'.
      WHEN 'HOUSE_BANK'.
        <lfs_field_catalog>-position   = 38.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'House Bank ID'.
      WHEN 'ACC_ID'.
        <lfs_field_catalog>-position   = 39.
        <lfs_field_catalog>-dynpfld    = abap_true.
        <lfs_field_catalog>-style      = lo_style->get_guid( ).
        <lfs_field_catalog>-scrtext_l  = 'Account ID'.
      WHEN OTHERS.
        <lfs_field_catalog>-dynpfld = abap_false.
    ENDCASE.
  ENDLOOP.

  ls_table_settings-table_style       = zcl_excel_table=>builtinstyle_medium2.
  ls_table_settings-nofilters         = abap_true.

  lo_worksheet->bind_table( EXPORTING
                              ip_table          = gt_cm_bp_data
                              it_field_catalog  = lt_field_catalog
                              is_table_settings = ls_table_settings
                              iv_default_descr = 'L'
                            IMPORTING
                              es_table_settings = ls_table_settings_out ).

* Create output
  PERFORM file_download USING lo_excel.
ENDFORM.
*&---------------------------------------------------------------------*
*& Form file_download
*&---------------------------------------------------------------------*
*& text
*&---------------------------------------------------------------------*
*&      --> LO_EXCEL
*&---------------------------------------------------------------------*
FORM file_download  USING    cl_excel.
  DATA: lv_filename  TYPE string,
        lv_path      TYPE string,
        lv_fullpath  TYPE string,
        lv_message   TYPE string,
        lt_rawdata   TYPE solix_tab,
        lv_bytecount TYPE i,
        lv_xdata     TYPE xstring,
        lo_writer    TYPE REF TO zif_excel_writer,
        lo_error     TYPE REF TO zcx_excel.

  TRY.
      CREATE OBJECT lo_writer TYPE zcl_excel_writer_2007.

      lv_xdata = lo_writer->write_file( cl_excel ).

      lt_rawdata = cl_bcs_convert=>xstring_to_solix( iv_xstring  = lv_xdata ).
      lv_bytecount = xstrlen( lv_xdata ).

      CALL METHOD cl_gui_frontend_services=>file_save_dialog
        EXPORTING
          window_title              = 'Template Download'
          default_extension         = 'xlsx'
        CHANGING
          filename                  = lv_filename
          path                      = lv_path
          fullpath                  = lv_fullpath
        EXCEPTIONS
          cntl_error                = 1
          error_no_gui              = 2
          not_supported_by_gui      = 3
          invalid_default_file_name = 4
          OTHERS                    = 5. "#EC NOTEXT
      IF lv_fullpath IS NOT INITIAL.
* Get trailing blank
        cl_gui_frontend_services=>gui_download( EXPORTING bin_filesize = lv_bytecount
                                                          filename     = lv_filename
                                                          filetype     = 'BIN'
                                                 CHANGING data_tab     = lt_rawdata
                                               EXCEPTIONS OTHERS       = 1 ).
        IF sy-subrc <> 0.
          MESSAGE ID sy-msgid TYPE sy-msgty NUMBER sy-msgno
                  WITH sy-msgv1 sy-msgv2 sy-msgv3 sy-msgv4 INTO lv_message.
          RAISE EXCEPTION TYPE zcx_excel EXPORTING error = lv_message.
        ENDIF.
      ENDIF.

    CATCH zcx_excel INTO lo_error.
      RAISE EXCEPTION lo_error.
  ENDTRY.
ENDFORM.
*&---------------------------------------------------------------------*
*& Form Validactions_data
*&---------------------------------------------------------------------*
*& text
*&---------------------------------------------------------------------*
*&      --> <FS_DMA_DATA>
*&      <-- <FS_FINAL>_ER_MSS
*&---------------------------------------------------------------------*
FORM validactions_data  USING    p_bp_data TYPE zcm_bp_data
                        CHANGING p_final.

  IF p_bp_data-remarks IS NOT INITIAL.
    CONCATENATE  p_final p_bp_data-remarks INTO p_final SEPARATED BY space.
  ENDIF.
  IF p_bp_data-application_number IS INITIAL ."AND lv_BP IS INITIAL .
    CONCATENATE  p_final 'Application number is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

*  IF p_bp_data-date_of_birth IS INITIAL.
*    CONCATENATE  p_final 'DOB is mandatory' INTO p_final SEPARATED BY space.
*  ENDIF.

*  IF p_bp_data-date_of_birth IS NOT INITIAL.
*    DATA: lv_dob TYPE string .
*    lv_dob = p_bp_data-date_of_birth.
*    IF lv_dob+2(1) CO '/.' AND
*      lv_dob+5(1) CO '/.' AND
*     lv_dob+10(1) CO '/.' .
*    ELSE.
*      CONCATENATE  p_final 'DOB format is Wrong,' INTO p_final SEPARATED BY space.
*    ENDIF.
*  ENDIF.

  IF p_bp_data-bp_kind IS INITIAL.
    CONCATENATE  p_final 'BP Category is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-house_hold IS INITIAL.
    CONCATENATE  p_final 'House Hold type is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-mobile_no IS INITIAL.
    CONCATENATE  p_final 'Mobile No is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-mobile_no IS NOT INITIAL.
    DATA(lv_mo_length) = strlen( p_bp_data-mobile_no ).
    IF lv_mo_length <> 10.
      CONCATENATE  p_final 'Mobile No should be 10 digits,' INTO p_final SEPARATED BY space.
    ENDIF.
*    IF p_bp_data-mobile_no CN '0123456789'.
*      else.
*      CONCATENATE  p_final 'Mobile number contains inavlid characters' INTO p_final SEPARATED BY space.
*    ENDIF.
  ENDIF.

  IF p_bp_data-first_name IS INITIAL.
    CONCATENATE  p_final 'First Name is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

*  IF p_bp_data-last_name IS INITIAL.
*    CONCATENATE  p_final 'Last Name is mandatory,' INTO p_final SEPARATED BY space.
*  ENDIF.

  IF p_bp_data-grid_code IS INITIAL.
    CONCATENATE  p_final 'Grid Code is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-ward_no IS INITIAL.
    CONCATENATE  p_final 'Ward No is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-district IS INITIAL.
    CONCATENATE  p_final 'District is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-postal_code IS INITIAL.
    CONCATENATE  p_final 'Postal Code is mandatory,' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-postal_code IS NOT INITIAL.
    DATA(lv_p_length) = strlen( p_bp_data-postal_code ).
    IF lv_p_length <> 6.
      CONCATENATE  p_final 'Postal code should be 6 digit,' INTO p_final SEPARATED BY space.
    ENDIF.
  ENDIF.

*  IF p_bp_data-email_address IS INITIAL.
*    CONCATENATE  p_final 'Email Address is mandatory,' INTO p_final SEPARATED BY space.
*  ENDIF.

  IF p_bp_data-email_address IS NOT INITIAL.
    DATA: iv_email TYPE string.
    iv_email =  p_bp_data-email_address.
    IF iv_email CP '+*.+*@+*.++*' OR
       iv_email CP '+*@+*.++*'.
      CONDENSE iv_email NO-GAPS.
      IF iv_email CO 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ1234567890.@-_ '.
*        CONCATENATE  p_final 'Email address is correct' INTO p_final SEPARATED BY space.
      ELSE.
        CONCATENATE  p_final 'Inavlid email address format,' INTO p_final SEPARATED BY space.
      ENDIF.
    ELSE.
      CONCATENATE  p_final 'Inavlid email address format,' INTO p_final SEPARATED BY space.
    ENDIF.
  ENDIF.

  IF p_bp_data-scheme IS INITIAL.
    CONCATENATE  p_final 'Scheme is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-photo_identity_proof IS INITIAL.
    CONCATENATE  p_final 'Photo Identity Proof is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-photo_id_no IS INITIAL.
    CONCATENATE  p_final 'Photo ID No is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-address_proof IS INITIAL.
    CONCATENATE  p_final 'Address Proof is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-address_proof_id_no IS INITIAL.
    CONCATENATE  p_final ' Address Proof ID No is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

*  IF p_bp_data-ownership_proof IS INITIAL.
*    CONCATENATE  p_final 'Ownership Proof is mandatory' INTO p_final SEPARATED BY space.
*  ENDIF.
*
*  IF p_bp_data-ownership_proof_id_no IS INITIAL.
*    CONCATENATE  p_final 'Ownership Proof ID No is mandatory' INTO p_final SEPARATED BY space.
*  ENDIF.


  IF p_bp_data-ownership_proof = 'ZGST' .

    IF p_bp_data-ownership_proof_id_no IS NOT INITIAL.
      DATA(lv_oid) = strlen( p_bp_data-ownership_proof_id_no ).
      IF lv_oid <> 15.
        CONCATENATE  p_final 'GST Number must be 15 digits,' INTO p_final SEPARATED BY space.
      ENDIF.
    ENDIF.
  ENDIF.

  IF p_bp_data-address_proof = 'ZGST'.

    IF p_bp_data-address_proof_id_no IS NOT INITIAL.
      DATA(lv_aid) = strlen( p_bp_data-address_proof_id_no ).
      IF lv_aid <> 15.
        CONCATENATE  p_final ' GST Number must be 15 digits,' INTO p_final SEPARATED BY space.
      ENDIF.
    ENDIF.
  ENDIF.

  IF  p_bp_data-photo_identity_proof = 'ZGST'.
    IF p_bp_data-photo_id_no IS NOT INITIAL.
      DATA(lv_pid) = strlen( p_bp_data-photo_id_no ).
      IF lv_pid <> 15.
        CONCATENATE  p_final 'GST Number must be 15 digits,' INTO p_final SEPARATED BY space.
      ENDIF.
    ENDIF.
  ENDIF.

  IF p_bp_data-bank_cle_gl IS INITIAL.
    CONCATENATE  p_final 'Bank Clearing GL is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-house_bank IS INITIAL.
    CONCATENATE  p_final 'House Bank ID is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

  IF p_bp_data-acc_id IS INITIAL.
    CONCATENATE  p_final 'Account ID is mandatory' INTO p_final SEPARATED BY space.
  ENDIF.

ENDFORM.
*&---------------------------------------------------------------------*
*& Form get_file_data_bp_excel
*&---------------------------------------------------------------------*
*& text
*&---------------------------------------------------------------------*
*& -->  p1        text
*& <--  p2        text
*&---------------------------------------------------------------------*
FORM get_file_data_bp_excel .
  DATA:lr_data    TYPE REF TO data,
       wa_data    TYPE zcm_bp_data_s,
       lv_int     TYPE i,
       lv_val     TYPE string,
       lv_remarks TYPE string.
  CONSTANTS: lv_pointer TYPE i VALUE 79.
  FIELD-SYMBOLS:<lt_data> TYPE STANDARD TABLE.
  lr_data = NEW zcl_utility_excel( )->readexcelfile( v_file = CONV string( p_bp ) ).
  ASSIGN lr_data->* TO <lt_data>.

  LOOP AT <lt_data> ASSIGNING FIELD-SYMBOL(<wa_data>).
    IF sy-tabix = 1.
      CONTINUE.
    ENDIF.
    DO lv_pointer TIMES.
      ASSIGN COMPONENT sy-index OF STRUCTURE <wa_data> TO FIELD-SYMBOL(<wa_xl_data>).
      ASSIGN COMPONENT sy-index OF STRUCTURE wa_data TO FIELD-SYMBOL(<wa_tab_data>).
      IF <wa_xl_data> IS ASSIGNED AND <wa_xl_data> IS NOT INITIAL AND <wa_tab_data> IS ASSIGNED.
        CASE sy-index.

          WHEN 001.
            TRANSLATE <wa_xl_data> TO UPPER CASE.
            <wa_tab_data> = <wa_xl_data>.
            CLEAR <wa_xl_data>.
          WHEN 003.
            DATA : lv_ptype TYPE char4.
            lv_ptype = <wa_xl_data>.
            CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
              EXPORTING
                input  = lv_ptype
              IMPORTING
                output = lv_ptype.
            <wa_tab_data> = lv_ptype..
            CLEAR <wa_xl_data>.

          WHEN 005.
            DATA : lv_ttype TYPE char4.
            lv_ttype = <wa_xl_data>.
            CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
              EXPORTING
                input  = lv_ttype
              IMPORTING
                output = lv_ttype.
            <wa_tab_data> = lv_ttype..
            CLEAR <wa_xl_data>.

          WHEN  009.

            CONCATENATE    <wa_xl_data>+0(4) <wa_xl_data>+5(2) <wa_xl_data>+8(2) INTO  <wa_xl_data> .
            <wa_tab_data> = <wa_xl_data>.
            CLEAR <wa_xl_data>.

          WHEN 032.

            CLEAR : lv_int.
            lv_val = <wa_xl_data>+0(4).
            CALL FUNCTION 'CONVERT_STRING_TO_INTEGER'
              EXPORTING
                p_string      = lv_val
              IMPORTING
                p_int         = lv_int
              EXCEPTIONS
                overflow      = 1
                invalid_chars = 2
                OTHERS        = 3.
            IF sy-subrc <> 0.
              CONCATENATE    <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data> .
              <wa_tab_data> = <wa_xl_data>.
            ELSE .
              CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
              <wa_tab_data> = <wa_xl_data>.
            ENDIF.
            CLEAR <wa_xl_data>.

          WHEN 023.
            DATA : lv_stype TYPE char2.
            lv_stype = <wa_xl_data>.
            CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
              EXPORTING
                input  = lv_stype
              IMPORTING
                output = lv_stype.
            <wa_tab_data> = lv_stype..
            CLEAR <wa_xl_data>.

          WHEN 037.
            DATA : lv_gtype TYPE char10.
            lv_gtype = <wa_xl_data>.
            CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
              EXPORTING
                input  = lv_gtype
              IMPORTING
                output = lv_gtype.
            <wa_tab_data> = lv_gtype.
            CLEAR <wa_xl_data>.

          WHEN 039.
            DATA : lv_atype TYPE char4.
            lv_atype = <wa_xl_data>.
            CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
              EXPORTING
                input  = lv_atype
              IMPORTING
                output = lv_atype.
            <wa_tab_data> = lv_atype.
            CLEAR <wa_xl_data>.
*          WHEN 004.
*            CLEAR : lv_int,lv_val.
*            lv_val = <wa_xl_data>+0(4).
*            CALL FUNCTION 'CONVERT_STRING_TO_INTEGER'
*              EXPORTING
*                p_string      = lv_val
*              IMPORTING
*                p_int         = lv_int
*              EXCEPTIONS
*                overflow      = 1
*                invalid_chars = 2
*                OTHERS        = 3.
*            IF sy-subrc <> 0.
** Implement suitable error handling here
*
*              CONCATENATE  <wa_xl_data>+0(2) <wa_xl_data>+3(2) <wa_xl_data>+6(4)  INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ELSE .
*
*              CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ENDIF.

*          WHEN 005. " Titlte
**            CONCATENATE <wa_xl_data> '.' INTO <wa_xl_data>.
*            TRANSLATE <wa_xl_data> TO UPPER CASE.
*            <wa_tab_data> = <wa_xl_data>.
*          WHEN 009.
*
*            DATA: lv_dob TYPE string .
*            lv_dob = <wa_xl_data>.
*            IF lv_dob+2(1) NE '/' AND
*              lv_dob+5(1) NE '/'.
*              CONCATENATE  lv_remarks 'DOB format is Wrong,' INTO lv_remarks SEPARATED BY space.
*            ELSE.
*              CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data> .
*              <wa_tab_data> = <wa_xl_data>.
*            ENDIF.


*
*            ELSE ."1976-02-14
*              CONCATENATE <wa_xl_data>+0(4) <wa_xl_data>+5(2) <wa_xl_data>+8(2) INTO  <wa_xl_data> .
*              <wa_tab_data> = <wa_xl_data>.
*            ENDIF.
*            CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data>.
*            <wa_tab_data> = <wa_xl_data>.


*            CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
*            <wa_tab_data> = <wa_xl_data>.

*          WHEN 49.
*            TRANSLATE <wa_xl_data> TO UPPER CASE.
*            IF <wa_xl_data> EQ 'NO'.
*              CLEAR : <wa_xl_data>.
*            ENDIF.
*            <wa_tab_data> = <wa_xl_data>.
*          WHEN 52.
*            REPLACE ALL OCCURRENCES OF REGEX '[^\d]' IN <wa_xl_data> WITH ''.
*            <wa_xl_data>        = <wa_xl_data> / 100.
*            <wa_tab_data> = <wa_xl_data>.
*          WHEN 055.
*            CLEAR : lv_int.
*            lv_val = <wa_xl_data>+0(4).
*            CALL FUNCTION 'CONVERT_STRING_TO_INTEGER'
*              EXPORTING
*                p_string      = lv_val
*              IMPORTING
*                p_int         = lv_int
*              EXCEPTIONS
*                overflow      = 1
*                invalid_chars = 2
*                OTHERS        = 3.
*            IF sy-subrc <> 0.
** Implement suitable error handling here
*              CONCATENATE  <wa_xl_data>+0(2) <wa_xl_data>+3(2) <wa_xl_data>+6(4)  INTO  <wa_xl_data> SEPARATED BY '.'.
**              CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ELSE .
*
*              CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ENDIF.
*            CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
*            <wa_tab_data> = <wa_xl_data>.

*          WHEN 63.
*            CLEAR : lv_int.
*            lv_val = <wa_xl_data>+0(4).
*            CALL FUNCTION 'CONVERT_STRING_TO_INTEGER'
*              EXPORTING
*                p_string      = lv_val
*              IMPORTING
*                p_int         = lv_int
*              EXCEPTIONS
*                overflow      = 1
*                invalid_chars = 2
*                OTHERS        = 3.
*            IF sy-subrc <> 0.
** Implement suitable error handling here
**              CONCATENATE  <wa_xl_data>+0(2) <wa_xl_data>+3(2) <wa_xl_data>+6(4)  INTO  <wa_xl_data> SEPARATED BY '.'.
*              CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data> .
*              <wa_tab_data> = <wa_xl_data>.
*
*            ELSE .
*
*              CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ENDIF.
**            CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
***            CONCATENATE <wa_xl_data>+0(4) <wa_xl_data>+5(2) <wa_xl_data>+8(2)   INTO  <wa_xl_data>.
**            <wa_tab_data> = <wa_xl_data>.
*          WHEN 67.
*            REPLACE ALL OCCURRENCES OF  ',' IN  <wa_xl_data>  WITH ''.
*            <wa_tab_data> = <wa_xl_data>.
*          WHEN 69.
*            CLEAR : lv_int.
*            lv_val = <wa_xl_data>+0(4).
*            CALL FUNCTION 'CONVERT_STRING_TO_INTEGER'
*              EXPORTING
*                p_string      = lv_val
*              IMPORTING
*                p_int         = lv_int
*              EXCEPTIONS
*                overflow      = 1
*                invalid_chars = 2
*                OTHERS        = 3.
*            IF sy-subrc <> 0.
** Implement suitable error handling here
**               CONCATENATE  <wa_xl_data>+0(2) <wa_xl_data>+3(2) <wa_xl_data>+6(4)  INTO  <wa_xl_data> SEPARATED BY '.'.
*              CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data> .
*              <wa_tab_data> = <wa_xl_data>.
*
*            ELSE .
*
*              CONCATENATE <wa_xl_data>+0(4) <wa_xl_data>+5(2) <wa_xl_data>+8(2)   INTO  <wa_xl_data> .
*              <wa_tab_data> = <wa_xl_data>.
*
*            ENDIF.
*
**            CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
***            CONCATENATE <wa_xl_data>+0(4) <wa_xl_data>+5(2) <wa_xl_data>+8(2)   INTO  <wa_xl_data>.
**            <wa_tab_data> = <wa_xl_data>.
**            CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data>.
**            <wa_tab_data> = <wa_xl_data>.
*          WHEN 72.
*            CLEAR : lv_int.
*            lv_val = <wa_xl_data>+0(4).
*            CALL FUNCTION 'CONVERT_STRING_TO_INTEGER'
*              EXPORTING
*                p_string      = lv_val
*              IMPORTING
*                p_int         = lv_int
*              EXCEPTIONS
*                overflow      = 1
*                invalid_chars = 2
*                OTHERS        = 3.
*            IF sy-subrc <> 0.
** Implement suitable error handling here
*              CONCATENATE  <wa_xl_data>+0(2) <wa_xl_data>+3(2) <wa_xl_data>+6(4)  INTO  <wa_xl_data> SEPARATED BY '.'.
**              CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ELSE .
*
*              CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ENDIF.
**            CONCATENATE <wa_xl_data>+0(4) <wa_xl_data>+5(2) <wa_xl_data>+8(2)   INTO  <wa_xl_data>.
**            <wa_tab_data> = <wa_xl_data>.
**            CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data>.
**            <wa_tab_data> = <wa_xl_data>.
*          WHEN 76.
*            REPLACE ALL OCCURRENCES OF  ',' IN  <wa_xl_data>  WITH ''.
*            <wa_tab_data> = <wa_xl_data>.
*          WHEN 78.
*            CLEAR : lv_int.
*            lv_val = <wa_xl_data>+0(4).
*            CALL FUNCTION 'CONVERT_STRING_TO_INTEGER'
*              EXPORTING
*                p_string      = lv_val
*              IMPORTING
*                p_int         = lv_int
*              EXCEPTIONS
*                overflow      = 1
*                invalid_chars = 2
*                OTHERS        = 3.
*            IF sy-subrc <> 0.
** Implement suitable error handling here
*              CONCATENATE  <wa_xl_data>+0(2) <wa_xl_data>+3(2) <wa_xl_data>+6(4)  INTO  <wa_xl_data> SEPARATED BY '.'.
**              CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ELSE .
*
*              CONCATENATE <wa_xl_data>+8(2) <wa_xl_data>+5(2) <wa_xl_data>+0(4) INTO  <wa_xl_data> SEPARATED BY '.'.
*              <wa_tab_data> = <wa_xl_data>.
*
*            ENDIF.
**            CONCATENATE <wa_xl_data>+0(4) <wa_xl_data>+5(2) <wa_xl_data>+8(2)   INTO  <wa_xl_data>.
**            <wa_tab_data> = <wa_xl_data>.
**            CONCATENATE <wa_xl_data>+6(4) <wa_xl_data>+3(2) <wa_xl_data>+0(2) INTO  <wa_xl_data>.
**            <wa_tab_data> = <wa_xl_data>.
          WHEN OTHERS.
            <wa_tab_data> = <wa_xl_data>.
        ENDCASE.
      ENDIF.
    ENDDO.
    " Registration date no and KYC Date should be mapped
*    wa_data-kyc_date = wa_data-reg_date_no.
    APPEND INITIAL LINE TO gt_cm_bp_data ASSIGNING FIELD-SYMBOL(<fs_bp_data>).
    MOVE-CORRESPONDING wa_data TO <fs_bp_data>.
    IF <fs_bp_data>-application_number IS NOT INITIAL.
      <fs_bp_data>-created_date = sy-datum.
      <fs_bp_data>-remarks = lv_remarks.
      CLEAR:lv_remarks.
    ELSE.
*      APPEND INITIAL LINE TO gt_final ASSIGNING <fs_final>.
*      <fs_final>-app_num = lv_bp.
*      <fs_final>-er_mss  = |Duplicate Application number|.
*      CLEAR : lv_bp.
    ENDIF.
    CLEAR wa_data.
  ENDLOOP.
  SORT gt_cm_bp_data  BY application_number.
  DELETE ADJACENT DUPLICATES FROM gt_cm_bp_data COMPARING application_number.
  DELETE gt_cm_bp_data WHERE created_date IS INITIAL.
ENDFORM.