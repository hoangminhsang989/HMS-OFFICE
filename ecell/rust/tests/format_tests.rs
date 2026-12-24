use hms_excel_core::format::{format_cell_value, FormattedDisplay};
use hms_excel_core::grid::{CalcMode, CellValue, ExcelError, Workbook, WorkbookOptions};

#[test]
fn test_general_and_numeric_sections_with_color_and_conditions() {
    // General formatting
    assert_eq!(
        format_cell_value(&CellValue::Number(1234.567), "General", 12, false).unwrap(),
        FormattedDisplay {
            text: "1234.567".to_string(),
            color_rgb: None,
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(123456789012.0), "General", 12, false).unwrap(),
        FormattedDisplay {
            text: "1.23457E+11".to_string(),
            color_rgb: None,
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-0.0), "General", 12, false)
            .unwrap()
            .text,
        "0"
    );

    // Grouping + 2 decimals
    assert_eq!(
        format_cell_value(&CellValue::Number(1234.567), "#,##0.00", 12, false)
            .unwrap()
            .text,
        "1,234.57"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-1234.567), "#,##0.00", 12, false)
            .unwrap()
            .text,
        "-1,234.57"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-0.001), "0.00", 12, false)
            .unwrap()
            .text,
        "0.00"
    );

    // 4-section format with skip-width, color, negative parens, zero dash, text @
    let four_sec = "#,##0.00_);[Red](#,##0.00);\"-\";@";
    assert_eq!(
        format_cell_value(&CellValue::Number(1234.5), four_sec, 12, false).unwrap(),
        FormattedDisplay {
            text: "1,234.50 ".to_string(),
            color_rgb: None,
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-1234.5), four_sec, 12, false).unwrap(),
        FormattedDisplay {
            text: "(1,234.50)".to_string(),
            color_rgb: Some(0xFF0000),
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(0.0), four_sec, 12, false).unwrap(),
        FormattedDisplay {
            text: "-".to_string(),
            color_rgb: None,
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Text("Total".to_string()), four_sec, 12, false).unwrap(),
        FormattedDisplay {
            text: "Total".to_string(),
            color_rgb: None,
        }
    );

    // Conditional sections
    let cond = "[>=1000]#,##0\"K\";#,##0";
    assert_eq!(
        format_cell_value(&CellValue::Number(1500.0), cond, 12, false)
            .unwrap()
            .text,
        "1,500K"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(500.0), cond, 12, false)
            .unwrap()
            .text,
        "500"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-25.0), cond, 12, false)
            .unwrap()
            .text,
        "-25"
    );
    assert_eq!(
        format_cell_value(
            &CellValue::Number(-1234.5),
            "[<0][Red](#,##0.00);#,##0.00",
            12,
            false
        )
        .unwrap(),
        FormattedDisplay {
            text: "(1,234.50)".to_string(),
            color_rgb: Some(0xFF0000),
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-5.0), "[<100]0.00;0.00", 12, false)
            .unwrap()
            .text,
        "-5.00"
    );

    // Thousands scaling trailing comma
    assert_eq!(
        format_cell_value(&CellValue::Number(15000.0), "#,##0,", 12, false)
            .unwrap()
            .text,
        "15"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(2_500_000.0), "#,##0.0,,\"M\"", 12, false)
            .unwrap()
            .text,
        "2.5M"
    );

    // Percentage
    assert_eq!(
        format_cell_value(&CellValue::Number(0.256), "0.0%", 12, false)
            .unwrap()
            .text,
        "25.6%"
    );

    // Scientific notation
    assert_eq!(
        format_cell_value(&CellValue::Number(12345.6), "0.00E+00", 12, false)
            .unwrap()
            .text,
        "1.23E+04"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(0.0123), "0.00E+00", 12, false)
            .unwrap()
            .text,
        "1.23E-02"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(12345.6), "0.00E-00", 12, false)
            .unwrap()
            .text,
        "1.23E04"
    );

    // Fraction
    assert_eq!(
        format_cell_value(&CellValue::Number(0.5), "# ?/?", 12, false)
            .unwrap()
            .text,
        " 1/2"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(2.25), "# ?/?", 12, false)
            .unwrap()
            .text,
        "2 1/4"
    );

    // Accounting padding with * and _ (Excel 16 Calibri 11pt pixel fill budget @ col_width=16)
    let acct = "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)";
    let pos_acct = format_cell_value(&CellValue::Number(1234.5), acct, 16, false).unwrap();
    assert_eq!(pos_acct.text, " $                1,234.50 ");
    assert_eq!(pos_acct.text.chars().count(), 27);

    let neg_acct = format_cell_value(&CellValue::Number(-1234.5), acct, 16, false).unwrap();
    assert_eq!(neg_acct.text, " $              (1,234.50)");
    assert_eq!(neg_acct.text.chars().count(), 26);

    let zero_acct = format_cell_value(&CellValue::Number(0.0), acct, 16, false).unwrap();
    assert_eq!(zero_acct.text, " $                             -   ");
    assert_eq!(zero_acct.text.chars().count(), 35);

    let txt_acct = format_cell_value(&CellValue::Text("N/A".to_string()), acct, 16, false).unwrap();
    assert_eq!(txt_acct.text, " N/A ");
}

#[test]
fn test_date_time_m_disambiguation_quoted_literals_and_1900_1904() {
    // 1900 vs 1904 serial 60
    assert_eq!(
        format_cell_value(&CellValue::Number(60.0), "yyyy-mm-dd", 12, false)
            .unwrap()
            .text,
        "1900-02-29"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(60.0), "yyyy-mm-dd", 12, true)
            .unwrap()
            .text,
        "1904-03-01"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(0.0), "yyyy-mm-dd", 12, true)
            .unwrap()
            .text,
        "1904-01-01"
    );

    // Date + time with m/mm disambiguation
    assert_eq!(
        format_cell_value(&CellValue::Number(45620.5), "dd/mm/yyyy hh:mm", 20, false)
            .unwrap()
            .text,
        "24/11/2024 12:00"
    );
    assert_eq!(
        format_cell_value(
            &CellValue::Number(45620.25),
            "yyyy-mmm-dd h:mm AM/PM",
            25,
            false
        )
        .unwrap()
        .text,
        "2024-Nov-24 6:00 AM"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(45620.75), "h:mm:ss AM/PM", 20, false)
            .unwrap()
            .text,
        "6:00:00 PM"
    );

    // Elapsed time
    assert_eq!(
        format_cell_value(&CellValue::Number(1.5), "[h]:mm:ss", 12, false)
            .unwrap()
            .text,
        "36:00:00"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(1.5), "[m]:ss", 12, false)
            .unwrap()
            .text,
        "2160:00"
    );

    // Quoted literals containing 'd'/'y'/'m'/'h'/'s' do NOT trigger date mode
    assert_eq!(
        format_cell_value(&CellValue::Number(12.345), "0.00 \"USD\"", 12, false)
            .unwrap()
            .text,
        "12.35 USD"
    );

    // Formula TEXT() integration including quoted literals and 1904 mode
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "=TEXT(12.345, \"0.00 \"\"USD\"\"\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=TEXT(60, \"yyyy-mm-dd\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "=DATE(1904, 3, 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=YEAR(60)").unwrap();
    wb.set_cell_input("Sheet1", 0, 4, "=MONTH(60)").unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "=DAY(60)").unwrap();
    wb.set_cell_input("Sheet1", 0, 6, "=EOMONTH(0, 0)").unwrap();
    wb.set_cell_input("Sheet1", 0, 7, "=WEEKDAY(0, 1)").unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("12.35 USD".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("1900-02-29".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(1522.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(1900.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 4).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(29.0)
    );

    // Flip to 1904 mode -> formulas automatically recalculate in Auto mode
    wb.set_date_1904(true);
    assert!(wb.date_1904());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("1904-03-01".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(60.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(1904.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 4).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 6).unwrap(),
        CellValue::Number(30.0)
    ); // 1904-01-31
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 7).unwrap(),
        CellValue::Number(6.0)
    ); // 1904-01-01 = Friday
}

#[test]
fn test_manual_calc_mode_defers_recalc_until_recalculate() {
    let mut wb = Workbook::new();
    assert_eq!(
        *wb.options(),
        WorkbookOptions {
            calc_mode: CalcMode::Auto,
            date_1904: false,
            r1c1_mode: false,
            iterate: false,
            iterate_count: 100,
            iterate_delta: 0.001,
            filter_privacy: false,
            hide_pivot_field_list: false,
            tab_ratio: None,
            show_horizontal_scroll: true,
            show_vertical_scroll: true,
            show_sheet_tabs: true,
            show_objects: hms_excel_core::grid::ShowObjectsMode::All,
            backup_file: false,
            auto_compress_pictures: true,
            full_precision: true,
            force_full_calc: false,
            concurrent_calc: true,
            save_external_link_values: true,
            check_compatibility: false,
            refresh_all_connections: false,
            update_links: hms_excel_core::grid::UpdateLinksMode::UserSet,
            allow_refresh_query: true,
            auto_filter_date_grouping: true,
            calc_on_save: true,
            auto_recover: true,
            show_border_unselected_tables: true,
            show_ink_annotation: true,
            window_visibility: hms_excel_core::grid::WorkbookWindowVisibility::Visible,
            first_sheet: 0,
            show_pivot_chart_filter: false,
            publish_items: false,
            window_minimized: false,
            window_x: None,
            window_y: None,
            window_width: None,
            window_height: None,
            concurrent_manual_count: None,
            repair_load: false,
            crash_save: false,
            data_extract_load: false,
            date_compatibility: None,
            prompted_solutions: false,
            builtin_function_group_count: None,
            web_pub_css: None,
            web_pub_thicket: None,
            web_pub_long_file_names: None,
            web_pub_vml: None,
            web_pub_allow_png: None,
            web_pub_target_screen_size: None,
            web_pub_dpi: None,
            web_pub_code_page: None,
            default_theme_version: None,
            smart_tag_embed: false,
            smart_tag_show: None,
        }
    );

    wb.set_cell_input("Sheet1", 0, 0, "5").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=A1*2").unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "10");

    wb.set_calc_mode(CalcMode::Manual);
    assert_eq!(wb.calc_mode(), CalcMode::Manual);

    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    // Stale until recalculate()
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "10");
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(10.0)
    );

    wb.recalculate();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "20");
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(20.0)
    );

    // Switching back to Auto triggers evaluation of pending dirty edits
    wb.set_cell_input("Sheet1", 0, 0, "15").unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "20");
    wb.set_calc_mode(CalcMode::Auto);
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "30");
}

#[test]
fn test_format_errors_escapes_colors_and_special_values() {
    // Error and Bool passthrough
    assert_eq!(
        format_cell_value(&CellValue::Error(ExcelError::Div0), "#,##0.00", 12, false).unwrap(),
        FormattedDisplay {
            text: "#DIV/0!".to_string(),
            color_rgb: None,
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Bool(true), "0.00", 12, false).unwrap(),
        FormattedDisplay {
            text: "TRUE".to_string(),
            color_rgb: None,
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Empty, "0.00", 12, false).unwrap(),
        FormattedDisplay {
            text: "".to_string(),
            color_rgb: None,
        }
    );

    // Escaped semicolon between placeholders vs escaped zero, and indexed color [Color5] (Blue = 0x0000FF)
    assert_eq!(
        format_cell_value(&CellValue::Number(42.0), "[Color5]0\\;0", 12, false).unwrap(),
        FormattedDisplay {
            text: "4;2".to_string(),
            color_rgb: Some(0x0000FF),
        }
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(42.0), "[Color5]0\\;\\0", 12, false).unwrap(),
        FormattedDisplay {
            text: "42;0".to_string(),
            color_rgb: Some(0x0000FF),
        }
    );

    // Unterminated quote / bracket return FormatError
    assert!(format_cell_value(&CellValue::Number(1.0), "\"unterminated", 12, false).is_err());
    assert!(format_cell_value(&CellValue::Number(1.0), "[Red0.00", 12, false).is_err());

    // Invalid TEXT() format produces #VALUE!
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "=TEXT(12, \"\"\"unclosed\")")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );

    // Subseconds, fixed-denominator fraction, locale currency tag, and empty zero section
    assert_eq!(
        format_cell_value(&CellValue::Number(0.50025), "hh:mm:ss.0", 12, false)
            .unwrap()
            .text,
        "12:00:21.6"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(2.5), "# ?/4", 12, false)
            .unwrap()
            .text,
        "2 2/4"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(1234.5), "[$€-2] #,##0.00", 16, false)
            .unwrap()
            .text,
        "€ 1,234.50"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(0.0), "0;-0;;@", 12, false)
            .unwrap()
            .text,
        ""
    );

    // 1904 mode TODAY(), NOW(), EDATE(), and manual-mode date_1904 flip deferral
    let mut wb1904 = Workbook::new();
    wb1904.set_cell_input("Sheet1", 0, 0, "=TODAY()").unwrap();
    wb1904.set_cell_input("Sheet1", 0, 1, "=NOW()").unwrap();
    wb1904
        .set_cell_input("Sheet1", 0, 2, "=EDATE(0, 2)")
        .unwrap();
    wb1904
        .set_cell_input("Sheet1", 0, 3, "=DATE(1903, 12, 31)")
        .unwrap();
    let CellValue::Number(today_1900) = wb1904.get_cell_value("Sheet1", 0, 0).unwrap() else {
        panic!("expected TODAY number");
    };
    let CellValue::Number(now_1900) = wb1904.get_cell_value("Sheet1", 0, 1).unwrap() else {
        panic!("expected NOW number");
    };
    assert!(now_1900 >= today_1900);

    wb1904.set_calc_mode(CalcMode::Manual);
    wb1904.set_date_1904(true);
    // In manual mode, formulas stay stale until recalculate()
    assert_eq!(
        wb1904.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(today_1900)
    );
    wb1904.recalculate();
    let CellValue::Number(today_1904) = wb1904.get_cell_value("Sheet1", 0, 0).unwrap() else {
        panic!("expected TODAY number in 1904");
    };
    assert_eq!(today_1900 - today_1904, 1462.0);
    assert_eq!(
        wb1904.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(60.0) // 1904-03-01
    );
    assert_eq!(
        wb1904.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
}

#[test]
fn test_review_regressions_utf8_leading_decimal_fixed_den_and_elapsed_bounds() {
    // 1. Multi-byte UTF-8 after unquoted 'a'/'g' must not panic
    assert_eq!(
        format_cell_value(&CellValue::Number(12.34), "0.00 a€", 12, false)
            .unwrap()
            .text,
        "12.34 a€"
    );
    // Verified live on Excel 16 COM: unquoted `g` outside `General` is the era token (`""`),
    // so `"gä€€"` evaluates to `"ä€€"` without UTF-8 slicing panics.
    assert_eq!(
        format_cell_value(&CellValue::Number(12.34), "gä€€", 12, false)
            .unwrap()
            .text,
        "ä€€"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(12.34), "general€", 12, false)
            .unwrap()
            .text,
        "12.34€"
    );

    // 2. Leading-decimal formats preserve integer digits when |val| >= 1 and omit leading 0 when |val| < 1
    assert_eq!(
        format_cell_value(&CellValue::Number(12.34), ".00", 12, false)
            .unwrap()
            .text,
        "12.34"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-12.34), ".00", 12, false)
            .unwrap()
            .text,
        "-12.34"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(0.34), ".00", 12, false)
            .unwrap()
            .text,
        ".34"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-0.34), ".00", 12, false)
            .unwrap()
            .text,
        "-.34"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(12.34), "$.00", 12, false)
            .unwrap()
            .text,
        "$12.34"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(-12.34), "$.00", 12, false)
            .unwrap()
            .text,
        "-$12.34"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(0.34), "$.00", 12, false)
            .unwrap()
            .text,
        "$.34"
    );

    // 3. Fixed-denominator fractions containing '0' (/10, /100) and trailing text
    assert_eq!(
        format_cell_value(&CellValue::Number(0.3), "# ?/10", 12, false)
            .unwrap()
            .text,
        " 3/10"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(1.25), "# ?/100", 12, false)
            .unwrap()
            .text,
        "1 25/100"
    );
    // Verified live on Excel 16 COM: quoted trailing text `"# ?/4 \"in\""` yields `"2 2/4 in"`,
    // while unquoted `n` in `"# ?/4 in"` is rejected with `#VALUE!`.
    assert_eq!(
        format_cell_value(&CellValue::Number(2.5), "# ?/4 \"in\"", 12, false)
            .unwrap()
            .text,
        "2 2/4 in"
    );
    assert!(matches!(
        format_cell_value(&CellValue::Number(2.5), "# ?/4 in", 12, false),
        Err(hms_excel_core::format::FormatError::InvalidValue)
    ));

    // 4. Pure `[h]` exceeds MAX_SERIAL_DATE without error, while `[h]:mm:ss` caps at MAX_SERIAL_DATE
    //    matching live EXCEL.EXE 16 COM (`m28_dt_over_eh_only`, `m28_dt_over_eh_hms`).
    assert_eq!(
        format_cell_value(&CellValue::Number(3_000_000.0), "[h]", 16, false)
            .unwrap()
            .text,
        "72000000"
    );
    assert!(matches!(
        format_cell_value(&CellValue::Number(3_000_000.0), "[h]:mm:ss", 16, false),
        Err(hms_excel_core::format::FormatError::InvalidValue)
    ));
    assert_eq!(
        format_cell_value(&CellValue::Number(0.5), "hh:mm:ss.000", 20, false)
            .unwrap()
            .text,
        "12:00:00.000"
    );
    assert!(matches!(
        format_cell_value(&CellValue::Number(0.5), "hh:mm:ss.0000", 20, false),
        Err(hms_excel_core::format::FormatError::InvalidValue)
    ));
    assert!(matches!(
        format_cell_value(&CellValue::Number(0.5), "hh:mm:ss.00000000", 20, false),
        Err(hms_excel_core::format::FormatError::InvalidValue)
    ));
    assert_eq!(
        format_cell_value(&CellValue::Number(-12.34), "0.00;[Red]General", 12, false).unwrap(),
        FormattedDisplay {
            text: "12.34".to_string(),
            color_rgb: Some(0xFF0000),
        }
    );
    assert_eq!(
        format_cell_value(
            &CellValue::Text("Hi".to_string()),
            "\"Prefix \"General",
            12,
            false
        )
        .unwrap()
        .text,
        // Excel 16: TEXT("Hi", """Prefix ""General") == "Hi" (numeric-only section ignores text)
        "Hi"
    );
}

#[test]
fn test_serial_to_date_hms_midnight_rollover() {
    let base = hms_excel_core::format::date_to_serial(2026, 3, 15, false).unwrap();
    let serial = (base as f64) + 0.999_999;
    assert_eq!(
        hms_excel_core::format::serial_to_date_hms(serial, false).unwrap(),
        (2026, 3, 16, 0, 0, 0)
    );
    assert_eq!(
        hms_excel_core::format::serial_to_hms(serial, false).unwrap(),
        (0, 0, 0)
    );
}
