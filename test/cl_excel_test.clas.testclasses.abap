CLASS ltcl DEFINITION FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.
  PUBLIC SECTION.
    METHODS quoted_template_sheet_name FOR TESTING RAISING cx_static_check.
    METHODS test FOR TESTING RAISING cx_static_check.
ENDCLASS.

CLASS ltcl IMPLEMENTATION.
  METHOD quoted_template_sheet_name.
    DATA: lo_excel    TYPE REF TO zcl_excel,
          lo_sheet    TYPE REF TO zcl_excel_worksheet,
          lo_range    TYPE REF TO zcl_excel_range,
          lo_template TYPE REF TO zcl_excel_fill_template,
          ls_range    TYPE zcl_excel_fill_template=>ts_range.

    CREATE OBJECT lo_excel.
    lo_sheet = lo_excel->get_active_worksheet( ).
    lo_sheet->set_title( `Team's Plan!` ).
    lo_range = lo_excel->add_new_range( ).
    lo_range->name = 'ITEMS'.
    lo_range->set_range_value( `'Team''s Plan!'!$2:$4` ).

    lo_template = zcl_excel_fill_template=>create( lo_excel ).
    READ TABLE lo_template->mt_range INTO ls_range WITH KEY name = 'ITEMS'.
    cl_abap_unit_assert=>assert_subrc( ).
    cl_abap_unit_assert=>assert_equals( exp = lo_sheet->get_title( ) act = ls_range-sheet ).
    cl_abap_unit_assert=>assert_equals( exp = 2 act = ls_range-start ).
    cl_abap_unit_assert=>assert_equals( exp = 4 act = ls_range-stop ).
  ENDMETHOD.

  METHOD test.
    cl_excel_test=>run( ).
  ENDMETHOD.
ENDCLASS.