<?php
/*
Plugin Name: OBS Geniki Taxydromiki Voucher Export
Plugin URI: 
Description: Export voucher numbers based on creation date for Geniki Taxydromiki
Version: 1.0.1
Requires at least: 5.8
Tested up to: 7.0
WC requires at least: 5.0
WC tested up to: 10.8
Author: 
Text Domain: geniki-voucher-export
Requires PHP: 7.4
*/

// Security check
defined('ABSPATH') || exit;

// Plugin class
class Geniki_Voucher_Export {

    // Initialize plugin
    public function __construct() {
        add_action('admin_menu', [$this, 'add_admin_menu']);
    }

    // Add admin menu
    public function add_admin_menu() {
        add_submenu_page(
            'woocommerce',
            __('Voucher Export', 'geniki-voucher-export'),
            __('Voucher Export', 'geniki-voucher-export'),
            'manage_woocommerce',
            'geniki-voucher-export',
            [$this, 'render_export_page']
        );
    }

    // Render export page
    public function render_export_page() {
        ?>
        <div class="wrap">
            <h1><?php esc_html_e('Export Vouchers', 'geniki-voucher-export');?></h1>
            <form method="post">
                <?php wp_nonce_field('geniki_export_nonce', 'geniki_nonce'); ?>
                <label for="start_date"><?php esc_html_e('Start Date:', 'geniki-voucher-export'); ?></label>
                <input type="date" name="start_date" required>
                
                <label for="end_date"><?php esc_html_e('End Date:', 'geniki-voucher-export'); ?></label>
                <input type="date" name="end_date" required>
                
                <input type="submit" name="export_vouchers" 
                       class="button button-primary" 
                       value="<?php esc_attr_e('Export', 'geniki-voucher-export'); ?>">
            </form>
        </div>
        <?php
    }

    // Process export
    public function process_export() {
        if (!isset($_POST['export_vouchers'])) return;

        // Security checks
        check_admin_referer('geniki_export_nonce', 'geniki_nonce');
        if (!current_user_can('manage_woocommerce')) wp_die(__('Permission denied', 'geniki-voucher-export'));

        // Get dates
        $start_date_input = isset($_POST['start_date']) ? sanitize_text_field(wp_unslash($_POST['start_date'])) : '';
        $end_date_input = isset($_POST['end_date']) ? sanitize_text_field(wp_unslash($_POST['end_date'])) : '';

        if (empty($start_date_input) || empty($end_date_input)) {
            wp_die(__('Please select a valid date range', 'geniki-voucher-export'));
        }

        $start_date = $start_date_input . ' 00:00:00';
        $end_date = $end_date_input . ' 23:59:59';

        // Get voucher data
        $data = $this->get_voucher_data($start_date, $end_date);
        
        if (empty($data)) {
            wp_die(__('No vouchers found in selected date range', 'geniki-voucher-export'));
        }

        // Generate XLSX
        $this->generate_xlsx($data);
    }

    // Get voucher data
    private function get_voucher_data($start_date, $end_date) {
        global $wpdb;

        $query = $wpdb->prepare(
            "SELECT c.comment_post_ID as order_id, 
                    c.comment_date as voucher_date,
                    c.comment_content as note_content
             FROM {$wpdb->comments} c
             WHERE c.comment_type = 'order_note'
             AND c.comment_content LIKE '%Geniki%'
             AND c.comment_date >= %s
             AND c.comment_date <= %s
             ORDER BY c.comment_date ASC",
            $start_date,
            $end_date
        );

        $notes = $wpdb->get_results($query);
        $vouchers = [];
		$order_ids = [];

        foreach ($notes as $note) {
			$order_ids[$note->order_id] = $note;
		}
		
        foreach ($order_ids as $order_id => $note) {
			$order = wc_get_order($order_id);
			if (!$order || !method_exists($order, 'get_payment_method') || 'cod' !== $order->get_payment_method()) {
				continue;
			}
            if (preg_match('/\b\d{10}\b/', $note->note_content, $matches)) {
                $vouchers[$matches[0]] = [
                    'order_id' => $order_id,
                    'voucher_number' => $matches[0],
                    'voucher_date' => $note->voucher_date,
					'order_amount' => $order->get_total()
                ];
            }
        }

        return array_values($vouchers);
    }

    // Generate XLSX file
    private function generate_xlsx($data) {
        if (!class_exists('ZipArchive')) {
            wp_die(__('The PHP ZipArchive extension is required to export vouchers.', 'geniki-voucher-export'));
        }

        $tmp_file = wp_tempnam('voucher_export.xlsx');
        if (!$tmp_file) {
            wp_die(__('Could not create the export file.', 'geniki-voucher-export'));
        }

        $zip = new ZipArchive();
        if (true !== $zip->open($tmp_file, ZipArchive::OVERWRITE)) {
            wp_die(__('Could not create the export archive.', 'geniki-voucher-export'));
        }

        $zip->addFromString('[Content_Types].xml', $this->xlsx_content_types());
        $zip->addFromString('_rels/.rels', $this->xlsx_root_relationships());
        $zip->addFromString('xl/workbook.xml', $this->xlsx_workbook());
        $zip->addFromString('xl/_rels/workbook.xml.rels', $this->xlsx_workbook_relationships());
        $zip->addFromString('xl/styles.xml', $this->xlsx_styles());
        $zip->addFromString('xl/worksheets/sheet1.xml', $this->xlsx_sheet($data));
        $zip->close();

        // Output
        header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        header('Content-Disposition: attachment;filename="voucher_export.xlsx"');
        header('Cache-Control: max-age=0');

        readfile($tmp_file);
        unlink($tmp_file);
        exit;
    }

    private function xlsx_sheet($data) {
        $rows = [];
        $rows[] = '<row r="1">' .
            $this->xlsx_string_cell('A1', __('Order ID', 'geniki-voucher-export'), 1) .
            $this->xlsx_string_cell('B1', __('Voucher Number', 'geniki-voucher-export'), 1) .
            $this->xlsx_string_cell('C1', __('Voucher Date', 'geniki-voucher-export'), 1) .
            $this->xlsx_string_cell('D1', __('Order Amount', 'geniki-voucher-export'), 1) .
            '</row>';

        $row_number = 2;
        foreach ($data as $item) {
            $amount = isset($item['order_amount']) && is_numeric($item['order_amount']) ? $item['order_amount'] : '';
            $amount_cell = '' === $amount
                ? $this->xlsx_string_cell('D' . $row_number, '')
                : $this->xlsx_number_cell('D' . $row_number, $amount);

            $rows[] = '<row r="' . $row_number . '">' .
                $this->xlsx_number_cell('A' . $row_number, $item['order_id']) .
                $this->xlsx_string_cell('B' . $row_number, $item['voucher_number']) .
                $this->xlsx_string_cell('C' . $row_number, date('Y-m-d', strtotime($item['voucher_date']))) .
                $amount_cell .
                '</row>';
            $row_number++;
        }

        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' .
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' .
            '<dimension ref="A1:D' . max(1, $row_number - 1) . '"/>' .
            '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' .
            '<sheetFormatPr defaultRowHeight="15"/>' .
            '<cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="18" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/><col min="4" max="4" width="14" customWidth="1"/></cols>' .
            '<sheetData>' . implode('', $rows) . '</sheetData>' .
            '</worksheet>';
    }

    private function xlsx_string_cell($cell, $value, $style = 0) {
        return '<c r="' . $cell . '" t="inlineStr"' . $this->xlsx_style_attribute($style) . '><is><t>' . $this->xml_escape($value) . '</t></is></c>';
    }

    private function xlsx_number_cell($cell, $value, $style = 0) {
        return '<c r="' . $cell . '"' . $this->xlsx_style_attribute($style) . '><v>' . $this->xml_escape($value) . '</v></c>';
    }

    private function xlsx_style_attribute($style) {
        return $style ? ' s="' . absint($style) . '"' : '';
    }

    private function xml_escape($value) {
        return htmlspecialchars((string) $value, ENT_XML1 | ENT_COMPAT, 'UTF-8');
    }

    private function xlsx_content_types() {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' .
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' .
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' .
            '<Default Extension="xml" ContentType="application/xml"/>' .
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' .
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' .
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' .
            '</Types>';
    }

    private function xlsx_root_relationships() {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' .
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' .
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' .
            '</Relationships>';
    }

    private function xlsx_workbook() {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' .
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' .
            '<sheets><sheet name="Vouchers" sheetId="1" r:id="rId1"/></sheets>' .
            '</workbook>';
    }

    private function xlsx_workbook_relationships() {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' .
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' .
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' .
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' .
            '</Relationships>';
    }

    private function xlsx_styles() {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' .
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' .
            '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' .
            '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' .
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' .
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' .
            '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' .
            '</styleSheet>';
    }
}

// Initialize plugin
$geniki_voucher_export = new Geniki_Voucher_Export();

// Handle form submission
add_action('admin_init', [$geniki_voucher_export, 'process_export']);
