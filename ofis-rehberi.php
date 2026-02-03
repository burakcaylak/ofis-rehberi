<?php
/**
 * Plugin Name: Ofis Rehberi
 * Description: WordPress siteniz için ofis rehberi tablosunu yönetmenizi ve görüntülemenizi sağlar. Excel import/export, arama özellikleri ve embed desteği içerir.
 * Version: 1.0.0
 * Author: Ahmet Burak ÇAYLAK
 * Text Domain: ofis-rehberi
 */

// Güvenlik kontrolü
if (!defined('ABSPATH')) {
    exit;
}

// PhpSpreadsheet kütüphanesini dahil et (hata kontrolü ile)
$autoload_path = plugin_dir_path(__FILE__) . 'vendor/autoload.php';
if (file_exists($autoload_path)) {
    require_once $autoload_path;
}

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;

// Sabitler
if (!defined('OFIS_REHBERI_VERSION')) {
    define('OFIS_REHBERI_VERSION', '1.0.0');
}
if (!defined('OFIS_REHBERI_PATH')) {
    define('OFIS_REHBERI_PATH', plugin_dir_path(__FILE__));
}
if (!defined('OFIS_REHBERI_URL')) {
    define('OFIS_REHBERI_URL', plugin_dir_url(__FILE__));
}

// Kütüphane yoksa uyarı göster
if (!file_exists($autoload_path)) {
    add_action('admin_notices', function() {
        echo '<div class="notice notice-error"><p><strong>Ofis Rehberi Hatası:</strong> PhpSpreadsheet kütüphanesi bulunamadı. Lütfen <code>composer install</code> komutunu çalıştırarak kütüphaneyi kurun.</p></div>';
    });
}

// Admin menÃ¼sÃ¼nÃ¼ ekleme
function ofis_rehberi_menu() {
    add_menu_page(
        'Ofis Rehberi',
        'Ofis Rehberi',
        'manage_options',
        'ofis-rehberi',
        'ofis_rehberi_admin_page',
        'dashicons-book',
        3
    );
}
add_action('admin_menu', 'ofis_rehberi_menu');

/**
 * MenÃ¼ sÄ±rasÄ±nÄ± 4. sÄ±raya sabitle
 */
add_filter('custom_menu_order', '__return_true', 999);
add_filter('menu_order', function($menu_order) {
    if (!is_array($menu_order)) return $menu_order;
    $slug = 'ofis-rehberi';
    $dash = 'index.php';

    if (!in_array($slug, $menu_order, true)) return $menu_order;

    $menu_order = array_values(array_diff($menu_order, array($slug)));
    $idx = array_search($dash, $menu_order, true);
    if ($idx === false) {
        array_unshift($menu_order, $slug);
    } else {
        // Dashboard'dan sonra 2. sÄ±raya ekle (toplam 4. sÄ±ra: Dashboard, 2. menÃ¼, 3. menÃ¼, Ofis Rehberi)
        array_splice($menu_order, $idx + 3, 0, array($slug));
    }
    return $menu_order;
}, 999);

// Admin sayfa iÃ§eriÄŸi
function ofis_rehberi_admin_page() {
    $table_data_raw = get_option('ofis_rehberi_data', '[]');
    $table_data = json_decode($table_data_raw, true);

    // Veri yoksa veya bozuksa varsayılan tabloyu kullan
    if (!is_array($table_data) || empty($table_data) || !isset($table_data[0]) || !is_array($table_data[0])) {
        $table_data = [['Ofis Adı', 'Kat Numarası', 'Telefon'], ['Muhasebe', '2', '0212 123 45 67'], ['Pazarlama', '3', '0212 123 45 68']];
        update_option('ofis_rehberi_data', json_encode($table_data));
    }

    // Kaydetme iÅŸlemi
    if (isset($_POST['ofis_rehberi_submit'])) {
        check_admin_referer('ofis_rehberi_save');
        if (isset($_POST['table_data']) && is_array($_POST['table_data'])) {
            $new_data = array_map(function($row) {
                return array_map('sanitize_text_field', (array)$row);
            }, (array)$_POST['table_data']);
            if (!empty($new_data) && isset($new_data[0]) && is_array($new_data[0])) {
                $column_count = count($new_data[0]);
                foreach ($new_data as &$row) {
                    $row = array_pad(array_slice((array)$row, 0, $column_count), $column_count, '');
                }
                update_option('ofis_rehberi_data', json_encode($new_data));
                $table_data = $new_data;
                echo '<div class="ofis-rehberi-notice bg-green-100 border-l-4 border-green-500 text-green-700 p-4 mb-4">Tablo kaydedildi!</div>';
            } else {
                echo '<div class="ofis-rehberi-notice bg-red-100 border-l-4 border-red-500 text-red-700 p-4 mb-4">Tablo verisi geçersiz!</div>';
            }
        } else {
            echo '<div class="ofis-rehberi-notice bg-red-100 border-l-4 border-red-500 text-red-700 p-4 mb-4">Tablo verisi bulunamadı!</div>';
        }
    }

    // Excel'den içe aktarma
    if (isset($_FILES['import_excel']) && $_FILES['import_excel']['error'] === UPLOAD_ERR_OK && class_exists('PhpOffice\PhpSpreadsheet\IOFactory')) {
        $file = $_FILES['import_excel']['tmp_name'];
        $spreadsheet = \PhpOffice\PhpSpreadsheet\IOFactory::load($file);
        $worksheet = $spreadsheet->getActiveSheet();
        $new_data = $worksheet->toArray(null, true, true, true);

        $imported_data = [];
        foreach ($new_data as $row) {
            $filtered_row = array_filter($row, function($value) {
                return $value !== null && $value !== '';
            });
            if (!empty($filtered_row)) {
                $imported_data[] = array_values($filtered_row);
            }
        }

        if (!empty($imported_data)) {
            // Tüm satırların sütun sayısını eşitle
            if (isset($imported_data[0]) && is_array($imported_data[0])) {
                $column_count = count($imported_data[0]);
                foreach ($imported_data as &$row) {
                    $row = array_pad(array_slice((array)$row, 0, $column_count), $column_count, '');
                }
                unset($row);
            }
            update_option('ofis_rehberi_data', json_encode($imported_data));
            $table_data = $imported_data;
            echo '<div class="ofis-rehberi-notice bg-green-100 border-l-4 border-green-500 text-green-700 p-4 mb-4">Excel\'den veri başarıyla içe aktarıldı!</div>';
        } else {
            echo '<div class="ofis-rehberi-notice bg-red-100 border-l-4 border-red-500 text-red-700 p-4 mb-4">Excel dosyası boş veya hatalı!</div>';
        }
    }
    ?>
    <div class="wrap ofis-rehberi-admin-wrapper">
        <div style="display: flex; align-items: center; justify-content: space-between; margin: 8px 0 20px;">
            <h1 class="servis-page-title" style="font-family: 'Futura LT W02 Book', 'Futura', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif; font-weight: 600; color: var(--servis-primary); font-size: 20px; margin: 0; letter-spacing: 0.2px;">Ofis Rehberi</h1>
            <div style="display: flex; align-items: center; gap: 10px;">
                <span style="font-family: 'Futura LT W02 Book', 'Futura', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif; font-size: 13px; color: var(--servis-muted);">Embed URL:</span>
                <input type="text" readonly value="<?php echo esc_url(home_url('/?ofis_rehberi_embed=1')); ?>" onclick="this.select();" style="font-family: 'Futura LT W02 Book', 'Futura', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif; font-size: 13px; padding: 6px 12px; border: 1px solid var(--servis-border); border-radius: var(--servis-radius); background: var(--servis-card-bg); color: var(--servis-text); min-width: 300px; cursor: pointer;" />
            </div>
        </div>
        <p class="mb-6 text-gray-600" style="font-family: 'Futura LT W02 Book', 'Futura', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif; font-size: 14px; color: var(--servis-muted);">Tablonuzu aşağıda düzenleyebilirsiniz. Satır ve sütunları sürükleyerek yer değiştirebilir, ekleyebilir veya silebilirsiniz.</p>
        <form method="post" action="" enctype="multipart/form-data" id="ofis-rehberi-form">
            <?php wp_nonce_field('ofis_rehberi_save'); ?>
            <div style="background: var(--servis-card-bg); border: 1px solid var(--servis-border); border-radius: var(--servis-radius); box-shadow: 0 1px 3px rgba(0,0,0,.05); overflow-x: auto;">
                <table id="ofis-rehberi-table" class="min-w-full divide-y divide-gray-200">
                    <thead class="bg-gradient-to-r" style="background: #19468D !important; color: #fff !important;">
                        <tr>
                            <?php
                            foreach ($table_data[0] as $cell_index => $cell) {
                                echo '<th class="sortable-column px-4 py-3 text-left text-sm font-semibold" style="padding: 12px 15px !important; vertical-align: middle; background: #19468D !important; color: #fff !important;">';
                                echo '<div class="flex items-center space-x-2">';
                                echo '<input type="text" class="flex-1" name="table_data[0][' . $cell_index . ']" value="' . esc_attr($cell) . '" style="font-family: \'Futura LT W02 Book\', \'Futura\', -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Helvetica Neue\', Arial, sans-serif; font-size: 16px; color: #fff !important; padding: 12px 15px; border: 2px solid rgba(255,255,255,0.3); border-radius: 0.3rem; transition: border-color 0.2s ease, box-shadow 0.2s ease; box-sizing: border-box; background-color: rgba(255,255,255,0.1); min-width: 100px; width: 100%;" onfocus="this.style.borderColor=\'rgba(255,255,255,0.6)\'; this.style.boxShadow=\'0 0 0 3px rgba(255, 255, 255, 0.2)\';" onblur="this.style.borderColor=\'rgba(255,255,255,0.3)\'; this.style.boxShadow=\'none\';" placeholder="Sütun Adı" />';
                                echo '<button type="button" class="delete-column text-gray-200 hover:text-red-400" data-col-index="' . $cell_index . '"><svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5-4h4M3 7h18"></path></svg></button>';
                                echo '</div>';
                                echo '</th>';
                            }
                            ?>
                        </tr>
                    </thead>
                    <tbody class="divide-y divide-gray-200">
                        <?php
                        for ($row_index = 1; $row_index < count($table_data); $row_index++) {
                            if (isset($table_data[$row_index]) && is_array($table_data[$row_index])) {
                                echo '<tr class="hover:bg-gray-50">';
                                foreach ($table_data[$row_index] as $cell_index => $cell) {
                                    echo '<td class="px-4 py-3" style="padding: 12px 15px !important; vertical-align: middle;"><input type="text" class="w-full" name="table_data[' . $row_index . '][' . $cell_index . ']" value="' . esc_attr($cell) . '" style="font-family: \'Futura LT W02 Book\', \'Futura\', -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Helvetica Neue\', Arial, sans-serif; font-size: 14px; color: #111827; padding: 10px 12px; border: 1px solid #e3e7f4; border-radius: 0.3rem; transition: border-color 0.2s ease, box-shadow 0.2s ease; box-sizing: border-box; width: 100%; min-width: 100px;" onfocus="this.style.borderColor=\'#19468D\'; this.style.boxShadow=\'0 0 0 3px rgba(25, 70, 141, 0.1)\';" onblur="this.style.borderColor=\'#e3e7f4\'; this.style.boxShadow=\'none\';" /></td>';
                                }
                                echo '<td class="px-4 py-3 text-center"><button type="button" class="delete-row text-red-500 hover:text-red-700" data-row-index="' . $row_index . '"><svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5-4h4M3 7h18"></path></svg></button></td>';
                                echo '</tr>';
                            }
                        }
                        ?>
                    </tbody>
                </table>
            </div>
            <div style="margin-top: 20px; display: flex; gap: 12px; flex-wrap: wrap; align-items: center;">
                <button type="button" id="add-row" class="servis-buton-primary" style="background: var(--servis-primary) !important; color: #fff !important; border: none !important; padding: 10px 20px !important; border-radius: 6px !important; font-weight: 600 !important; font-size: 14px !important; cursor: pointer !important; transition: all 0.2s ease !important; box-shadow: 0 2px 4px rgba(0,0,0,.1) !important;">Satır Ekle</button>
                <button type="button" id="add-column" class="servis-buton-primary" style="background: var(--servis-primary) !important; color: #fff !important; border: none !important; padding: 10px 20px !important; border-radius: 6px !important; font-weight: 600 !important; font-size: 14px !important; cursor: pointer !important; transition: all 0.2s ease !important; box-shadow: 0 2px 4px rgba(0,0,0,.1) !important;">Sütun Ekle</button>
                <input type="submit" name="ofis_rehberi_submit" class="servis-buton-primary" style="background: var(--servis-primary) !important; color: #fff !important; border: none !important; padding: 10px 20px !important; border-radius: 6px !important; font-weight: 600 !important; font-size: 14px !important; cursor: pointer !important; transition: all 0.2s ease !important; box-shadow: 0 2px 4px rgba(0,0,0,.1) !important;" value="Tabloyu Kaydet" />
                <button type="button" id="export-excel" class="servis-buton-secondary" style="background: var(--servis-muted) !important; color: #fff !important; border: none !important; padding: 10px 20px !important; border-radius: 6px !important; font-weight: 600 !important; font-size: 14px !important; cursor: pointer !important; transition: all 0.2s ease !important; box-shadow: 0 2px 4px rgba(0,0,0,.1) !important;">Excel'e Aktar</button>
            </div>
            <div style="margin-top: 20px; padding: 20px; background: var(--servis-card-bg); border: 1px solid var(--servis-border); border-radius: var(--servis-radius); box-shadow: 0 1px 3px rgba(0,0,0,.05);">
                <label for="import_excel" style="font-family: 'Futura LT W02 Book', 'Futura', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif; font-weight: 600; font-size: 14px; color: var(--servis-text); margin-bottom: 8px; display: block;">Excel'den Aktar:</label>
                <div style="display: flex; gap: 12px; align-items: flex-end;">
                    <div style="flex: 1;">
                        <input type="file" id="import_excel" name="import_excel" accept=".xlsx,.xls" style="font-family: 'Futura LT W02 Book', 'Futura', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif; font-size: 14px; padding: 10px 12px; border: 1px solid var(--servis-border); border-radius: var(--servis-radius); transition: border-color 0.2s ease, box-shadow 0.2s ease; box-sizing: border-box; width: 100%;" onfocus="this.style.borderColor='var(--servis-primary)'; this.style.boxShadow='0 0 0 3px rgba(25, 70, 141, 0.1)';" onblur="this.style.borderColor='var(--servis-border)'; this.style.boxShadow='none';" />
                    </div>
                        <input type="submit" name="import_submit" class="servis-buton-primary" style="background: var(--servis-primary) !important; color: #fff !important; border: none !important; padding: 10px 20px !important; border-radius: 6px !important; font-weight: 600 !important; font-size: 14px !important; cursor: pointer !important; transition: all 0.2s ease !important; box-shadow: 0 2px 4px rgba(0,0,0,.1) !important; white-space: nowrap;" value="Dosyayı Yükle" formnovalidate />
                </div>
            </div>
        </form>
    </div>
    <script>
        jQuery(document).ready(function($) {
            // Buton hover stilleri
            $('#add-row, #add-column, input[name="ofis_rehberi_submit"]').hover(
                function() { $(this).css('background', '#153a6e'); },
                function() { $(this).css('background', '#19468D'); }
            );
            $('#export-excel').hover(
                function() { $(this).css('background', '#555'); },
                function() { $(this).css('background', '#666'); }
            );
            
            $('#ofis-rehberi-table tbody').sortable({
                update: function(event, ui) {
                    updateRowIndices();
                }
            }).disableSelection();

            $('#ofis-rehberi-table thead tr').sortable({
                axis: 'x',
                items: 'th',
                placeholder: 'bg-gray-300',
                update: function(event, ui) {
                    updateColumnIndices();
                },
                start: function(event, ui) {
                    ui.item.attr('data-index', ui.item.index());
                }
            }).disableSelection();

            $('#add-row').click(function() {
                var rowCount = $('#ofis-rehberi-table tbody tr').length + 1;
                var colCount = $('#ofis-rehberi-table thead tr th').length;
                var newRow = '<tr class="hover:bg-gray-50">';
                for (var i = 0; i < colCount; i++) {
                    newRow += '<td class="px-4 py-3" style="padding: 12px 15px !important;"><input type="text" class="w-full" name="table_data[' + rowCount + '][' + i + ']" value="" style="font-family: \'Futura LT W02 Book\', \'Futura\', -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Helvetica Neue\', Arial, sans-serif; font-size: 14px; color: #111827; padding: 10px 12px; border: 1px solid #e3e7f4; border-radius: 0.3rem; transition: border-color 0.2s ease, box-shadow 0.2s ease; box-sizing: border-box; width: 100%; min-width: 100px;" onfocus="this.style.borderColor=\'#19468D\'; this.style.boxShadow=\'0 0 0 3px rgba(25, 70, 141, 0.1)\';" onblur="this.style.borderColor=\'#e3e7f4\'; this.style.boxShadow=\'none\';" /></td>';
                }
                newRow += '<td class="px-4 py-3 text-center"><button type="button" class="delete-row text-red-500 hover:text-red-700" data-row-index="' + rowCount + '"><svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5-4h4M3 7h18"></path></svg></button></td>';
                newRow += '</tr>';
                $('#ofis-rehberi-table tbody').append(newRow);
            });

            $('#add-column').click(function() {
                var colCount = $('#ofis-rehberi-table thead tr th').length;
                $('#ofis-rehberi-table thead tr').append('<th class="sortable-column px-4 py-3 text-left text-sm font-semibold" style="background: #19468D !important; color: #fff !important; font-family: \'Futura LT W02 Book\', \'Futura\', -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Helvetica Neue\', Arial, sans-serif !important; font-weight: 600 !important; font-size: 14px !important; padding: 12px 15px !important; border: none !important;"><div class="flex items-center space-x-2"><input type="text" class="flex-1" name="table_data[0][' + colCount + ']" value="" style="font-family: \'Futura LT W02 Book\', \'Futura\', -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Helvetica Neue\', Arial, sans-serif; font-size: 16px; padding: 12px 15px; border: 2px solid rgba(255,255,255,0.3); border-radius: 0.3rem; transition: border-color 0.2s ease, box-shadow 0.2s ease; box-sizing: border-box; background-color: rgba(255,255,255,0.1); color: #fff !important; min-width: 100px; width: 100%;" onfocus="this.style.borderColor=\'rgba(255,255,255,0.6)\'; this.style.boxShadow=\'0 0 0 3px rgba(255, 255, 255, 0.2)\';" onblur="this.style.borderColor=\'rgba(255,255,255,0.3)\'; this.style.boxShadow=\'none\';" placeholder="SÃ¼tun AdÄ±" /><button type="button" class="delete-column text-gray-200 hover-text-red-400" data-col-index="' + colCount + '"><svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5-4h4M3 7h18"></path></svg></button></div></th>');
                $('#ofis-rehberi-table tbody tr').each(function(rowIndex) {
                    $(this).children('td:last-child').before('<td class="px-4 py-3" style="padding: 12px 15px !important;"><input type="text" class="w-full" name="table_data[' + (rowIndex + 1) + '][' + colCount + ']" value="" style="font-family: \'Futura LT W02 Book\', \'Futura\', -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Helvetica Neue\', Arial, sans-serif; font-size: 14px; color: #111827; padding: 10px 12px; border: 1px solid #e3e7f4; border-radius: 0.3rem; transition: border-color 0.2s ease, box-shadow 0.2s ease; box-sizing: border-box; width: 100%; min-width: 100px;" onfocus="this.style.borderColor=\'#19468D\'; this.style.boxShadow=\'0 0 0 3px rgba(25, 70, 141, 0.1)\';" onblur="this.style.borderColor=\'#e3e7f4\'; this.style.boxShadow=\'none\';" /></td>');
                });
            });

            $(document).on('click', '.delete-row', function() {
                if ($('#ofis-rehberi-table tbody tr').length > 1) {
                    $(this).closest('tr').remove();
                    updateRowIndices();
                } else {
                    alert('En az bir satır kalmalı!');
                }
            });

            $(document).on('click', '.delete-column', function() {
                if ($('#ofis-rehberi-table thead th').length > 1) {
                    var colIndex = $(this).data('col-index');
                    $('#ofis-rehberi-table tr').each(function() {
                        $(this).children().eq(colIndex).remove();
                    });
                    updateColumnIndices();
                } else {
                    alert('En az bir sütun kalmalı!');
                }
            });

            function updateRowIndices() {
                $('#ofis-rehberi-table tr').each(function(rowIndex) {
                    $(this).find('input').each(function(colIndex) {
                        $(this).attr('name', 'table_data[' + (rowIndex + (rowIndex === 0 ? 0 : 1)) + '][' + colIndex + ']');
                    });
                    $(this).find('.delete-row').attr('data-row-index', rowIndex + 1);
                });
            }

            function updateColumnIndices() {
                $('#ofis-rehberi-table tr').each(function(rowIndex) {
                    $(this).find('input').each(function(colIndex) {
                        $(this).attr('name', 'table_data[' + (rowIndex + (rowIndex === 0 ? 0 : 1)) + '][' + colIndex + ']');
                    });
                    $(this).find('.delete-column').each(function(colIndex) {
                        $(this).attr('data-col-index', colIndex);
                    });
                });
            }

            // Excel'e dışa aktar için AJAX
            $('#export-excel').click(function() {
                $.ajax({
                    url: '<?php echo admin_url('admin-ajax.php'); ?>',
                    type: 'POST',
                    data: {
                        action: 'ofis_rehberi_export_excel'
                    },
                    xhrFields: {
                        responseType: 'blob'
                    },
                    beforeSend: function() {
                        console.log('Excel dışa aktarma başladı...');
                    },
                    success: function(response, status, xhr) {
                        console.log('Yanıt alındı:', response);
                        var filename = 'ofis_rehberi_' + new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14) + '.xlsx';
                        var blob = new Blob([response], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
                        var link = document.createElement('a');
                        link.href = window.URL.createObjectURL(blob);
                        link.download = filename;
                        document.body.appendChild(link);
                        link.click();
                        document.body.removeChild(link);
                    },
                    error: function(xhr, status, error) {
                        console.error('Hata:', error);
                        alert('Excel dışa aktarma sırasında bir hata oluştu: ' + error);
                    }
                });
            });
        });
    </script>
    <?php
}

// AJAX ile Excel dÄ±ÅŸa aktarma
function ofis_rehberi_export_excel() {
    if (ob_get_length()) {
        ob_end_clean();
    }
    ob_start();

    if (!class_exists('PhpOffice\PhpSpreadsheet\Spreadsheet')) {
        header('Content-Type: application/json');
        echo json_encode(['error' => 'PhpSpreadsheet kütüphanesi yüklü değil.']);
        exit;
    }

    $table_data_raw = get_option('ofis_rehberi_data', '[]');
    $table_data = json_decode($table_data_raw, true);

    if (!is_array($table_data) || empty($table_data) || !isset($table_data[0])) {
        $table_data = [['Ofis Adı', 'Kat Numarası', 'Telefon'], ['Muhasebe', '2', '0212 123 45 67'], ['Pazarlama', '3', '0212 123 45 68']];
    }

    $spreadsheet = new Spreadsheet();
    $sheet = $spreadsheet->getActiveSheet();
    foreach ($table_data as $row_index => $row) {
        foreach ($row as $col_index => $cell) {
            $columnLetter = Coordinate::stringFromColumnIndex($col_index + 1);
            $sheet->setCellValue($columnLetter . ($row_index + 1), $cell);
        }
    }

    $writer = new Xlsx($spreadsheet);
    header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    header('Content-Disposition: attachment;filename="ofis_rehberi_' . date('Ymd_His') . '.xlsx"');
    header('Cache-Control: max-age=0');
    $writer->save('php://output');

    $excel_output = ob_get_clean();
    echo $excel_output;
    exit;
}
add_action('wp_ajax_ofis_rehberi_export_excel', 'ofis_rehberi_export_excel');

// Kısa kod ile tabloyu görüntüleme
function ofis_rehberi_shortcode() {
    $table_data_raw = get_option('ofis_rehberi_data', '[]');
    $table_data = json_decode($table_data_raw, true);

    // Veri yoksa veya bozuksa varsayılan tabloyu kullan
    if (!is_array($table_data) || empty($table_data) || !isset($table_data[0]) || !is_array($table_data[0])) {
        $table_data = [['Ofis Adı', 'Kat Numarası', 'Telefon'], ['Muhasebe', '2', '0212 123 45 67'], ['Pazarlama', '3', '0212 123 45 68']];
        update_option('ofis_rehberi_data', json_encode($table_data));
    }

    $column_count = count($table_data[0]);
    foreach ($table_data as &$row) {
        $row = array_pad(array_slice((array)$row, 0, $column_count), $column_count, '');
    }
    unset($row);

    $output = '<div class="ofis-rehberi-table-wrapper">';
    // Arama bölümü - Servis Yönetimi gibi
    $output .= '<div class="servis-arama-bolumu">';
    $output .= '<div class="arama-alan arama-alan-full">';
    $output .= '<label for="ofis-rehberi-arama">Tabloda Ara:</label>';
    $output .= '<input type="text" id="ofis-rehberi-arama" placeholder="Ara..." style="font-family: \'Futura LT W02 Book\', \'Futura\', -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Helvetica Neue\', Arial, sans-serif;" />';
    $output .= '</div>';
    $output .= '</div>';
    
    // Mobil kart görünümü için container
    $output .= '<div class="ofis-rehberi-mobile-cards" id="ofis-rehberi-mobile-cards"></div>';
    
    $output .= '<table id="ofis-rehberi-frontend-table" class="ofis-rehberi-front-table">';
    $output .= '<thead>';
    $output .= '<tr>';
    foreach ($table_data[0] as $header) {
        $output .= '<th>' . esc_html($header) . '</th>';
    }
    $output .= '</tr></thead>';
    $output .= '<tbody>';
    for ($i = 1; $i < count($table_data); $i++) {
        if (isset($table_data[$i]) && is_array($table_data[$i])) {
            $output .= '<tr>';
            foreach ($table_data[$i] as $cell) {
                $output .= '<td>' . esc_html($cell) . '</td>';
            }
            $output .= '</tr>';
        }
    }
    $output .= '</tbody>';
    $output .= '</table>';
    $output .= '</div>';
    return $output;
}
add_shortcode('ofis_rehberi', 'ofis_rehberi_shortcode');

// Embed iÃ§in Ã¶zel endpoint
function ofis_rehberi_embed_handler() {
    if (!isset($_GET['ofis_rehberi_embed']) || $_GET['ofis_rehberi_embed'] !== '1') {
        return;
    }

    header('Content-Type: text/html; charset=utf-8');
    echo '<!DOCTYPE html><html><head><meta charset="UTF-8">';
    echo '<link rel="stylesheet" href="' . OFIS_REHBERI_URL . 'assets/jquery.dataTables.min.css">';
    echo '<link rel="stylesheet" href="' . OFIS_REHBERI_URL . 'assets/fixedHeader.dataTables.min.css">';
    echo '<link rel="stylesheet" href="' . OFIS_REHBERI_URL . 'assets/style.css">';
    echo '<script src="https://code.jquery.com/jquery-3.6.0.min.js"></script>';
    echo '<script src="' . OFIS_REHBERI_URL . 'assets/jquery.dataTables.min.js"></script>';
    echo '<script src="' . OFIS_REHBERI_URL . 'assets/dataTables.fixedHeader.min.js"></script>';
    echo '</head><body>';
    $table_data_raw = get_option('ofis_rehberi_data', '[]');
    $table_data = json_decode($table_data_raw, true);
    if (!is_array($table_data) || empty($table_data) || !isset($table_data[0]) || !is_array($table_data[0])) {
        $table_data = [['Ofis Adı', 'Kat Numarası', 'Telefon'], ['Muhasebe', '2', '0212 123 45 67'], ['Pazarlama', '3', '0212 123 45 68']];
    }
    $column_count = count($table_data[0]);
    foreach ($table_data as &$row) {
        $row = array_pad(array_slice((array)$row, 0, $column_count), $column_count, '');
    }
    unset($row);
    echo '<div class="ofis-rehberi-table-wrapper">';
    echo '<div class="servis-arama-bolumu">';
    echo '<div class="arama-alan arama-alan-full">';
    echo '<label for="ofis-rehberi-arama">Tabloda Ara:</label>';
    echo '<input type="text" id="ofis-rehberi-arama" placeholder="Ara..." />';
    echo '</div>';
    echo '</div>';
    
    // Mobil kart görünümü için container
    echo '<div class="ofis-rehberi-mobile-cards" id="ofis-rehberi-mobile-cards"></div>';
    
    echo '<table id="ofis-rehberi-frontend-table" class="ofis-rehberi-front-table">';
    echo '<thead><tr>';
    foreach ($table_data[0] as $header) {
        echo '<th>' . esc_html($header) . '</th>';
    }
    echo '</tr></thead><tbody>';
    for ($i = 1; $i < count($table_data); $i++) {
        if (isset($table_data[$i]) && is_array($table_data[$i])) {
            echo '<tr>';
            foreach ($table_data[$i] as $cell) {
                echo '<td>' . esc_html($cell) . '</td>';
            }
            echo '</tr>';
        }
    }
    echo '</tbody></table></div>';
    echo '<script>
        jQuery(document).ready(function($) {
            if ($("#ofis-rehberi-frontend-table").length > 0) {
                if (!$.fn.DataTable.isDataTable("#ofis-rehberi-frontend-table")) {
                    var table = $("#ofis-rehberi-frontend-table").DataTable({
                        fixedHeader: {
                            header: true,
                            headerOffset: 0
                        },
                        searching: true,
                        paging: false,
                        info: false,
                        dom: "t",
                        scrollX: false,
                        autoWidth: false,
                        language: {
                            search: "",
                            searchPlaceholder: "",
                    zeroRecords: "Eşleşen kayıt bulunamadı"
                        },
                        order: [],
                        columnDefs: [
                            { targets: "_all", orderable: true }
                        ]
                    });
                    // DataTables arama kutusunu gizle
                    $(".dataTables_wrapper .dataTables_filter").hide();
                    
                    // Türkçe karakter normalize fonksiyonu
                    var normalize = function(str) {
                        if (!str) return "";
                        return String(str)
                            .replace(/Ä°/g, "i")
                            .replace(/Ä±/g, "i")
                            .replace(/I/g, "i")
                            .replace(/Ä/g, "g")
                            .replace(/ÄŸ/g, "g")
                            .replace(/Ãœ/g, "u")
                            .replace(/Ã¼/g, "u")
                            .replace(/Å/g, "s")
                            .replace(/ÅŸ/g, "s")
                            .replace(/Ã–/g, "o")
                            .replace(/Ã¶/g, "o")
                            .replace(/Ã‡/g, "c")
                            .replace(/Ã§/g, "c")
                            .toLowerCase();
                    };
                    
                    // Mobil kart gÃ¶rÃ¼nÃ¼mÃ¼nÃ¼ oluÅŸtur
                    function createMobileCards() {
                        var $table = $("#ofis-rehberi-frontend-table");
                        var $cardsContainer = $("#ofis-rehberi-mobile-cards");
                        var $headerRow = $table.find("thead tr");
                        var $bodyRows = $table.find("tbody tr");
                        var headers = [];
                        
                        $headerRow.find("th").each(function() {
                            headers.push($(this).text());
                        });
                        
                        $cardsContainer.empty();
                        
                        $bodyRows.each(function() {
                            var $row = $(this);
                            var $card = $("<div>").addClass("ofis-rehberi-mobile-card");
                            
                            $row.find("td").each(function(index) {
                                if (headers[index]) {
                                    var $item = $("<div>").addClass("ofis-rehberi-mobile-card-item");
                                    var $label = $("<div>").addClass("ofis-rehberi-mobile-card-label").text(headers[index]);
                                    var $value = $("<div>").addClass("ofis-rehberi-mobile-card-value").text($(this).text());
                                    $item.append($label).append($value);
                                    $card.append($item);
                                }
                            });
                            
                            $cardsContainer.append($card);
                        });
                    }
                    
                    // Ä°lk yÃ¼klemede mobil kartlarÄ± oluÅŸtur
                    createMobileCards();
                    
                    // Tablo gÃ¼ncellendiÄŸinde mobil kartlarÄ± da gÃ¼ncelle
                    table.on("draw", function() {
                        createMobileCards();
                    });
                    
                    // TÃ¼rkÃ§e karakter duyarsÄ±z arama fonksiyonu
                    $.fn.dataTable.ext.search.push(
                        function(settings, data, dataIndex) {
                            var searchValue = $("#ofis-rehberi-arama").val();
                            if (!searchValue || searchValue.trim() === "") return true;
                            
                            var normalizedSearch = normalize(searchValue);
                            
                            // TÃ¼m sÃ¼tunlarda ara
                            for (var i = 0; i < data.length; i++) {
                                var cellValue = data[i] || "";
                                var normalizedCell = normalize(cellValue);
                                if (normalizedCell.indexOf(normalizedSearch) !== -1) {
                                    return true;
                                }
                            }
                            return false;
                        }
                    );
                    
                    // Ã–zel arama kutusunu baÄŸla
                    $("#ofis-rehberi-arama").on("keyup", function() {
                        table.draw();
                        
                        // Mobil kart görünümünde de filtreleme yap
                        var searchValue = $(this).val();
                        var normalizedSearch = normalize(searchValue);
                        
                        $("#ofis-rehberi-mobile-cards .ofis-rehberi-mobile-card").each(function() {
                            var $card = $(this);
                            var cardText = $card.text();
                            var normalizedCardText = normalize(cardText);
                            
                            if (!searchValue || normalizedCardText.indexOf(normalizedSearch) !== -1) {
                                $card.show();
                            } else {
                                $card.hide();
                            }
                        });
                    });
                }
            }
        });
    </script>';
    echo '</body></html>';
    exit;
}
add_action('init', 'ofis_rehberi_embed_handler');

// Stil ve script dosyalarÄ±nÄ± ekleme
function ofis_rehberi_enqueue_scripts() {
    if (is_admin()) {
        return;
    }
    
    wp_enqueue_style('datatables-css', OFIS_REHBERI_URL . 'assets/jquery.dataTables.min.css', array(), '1.11.5');
    wp_enqueue_script('datatables-js', OFIS_REHBERI_URL . 'assets/jquery.dataTables.min.js', array('jquery'), '1.11.5', true);
    wp_enqueue_style('datatables-fixedheader-css', OFIS_REHBERI_URL . 'assets/fixedHeader.dataTables.min.css', array(), '3.2.0');
    wp_enqueue_script('datatables-fixedheader-js', OFIS_REHBERI_URL . 'assets/dataTables.fixedHeader.min.js', array('datatables-js'), '3.2.0', true);
    wp_enqueue_style('ofis-rehberi-style', OFIS_REHBERI_URL . 'assets/style.css', array(), OFIS_REHBERI_VERSION);

    wp_add_inline_script('datatables-js', '
        jQuery(document).ready(function($) { 
            if ($("#ofis-rehberi-frontend-table").length > 0) {
                if (!$.fn.DataTable.isDataTable("#ofis-rehberi-frontend-table")) {
                    var table = $("#ofis-rehberi-frontend-table").DataTable({
                        fixedHeader: {
                            header: true,
                            headerOffset: 0
                        },
                        searching: true,
                        paging: false,
                        info: false,
                        dom: "t",
                        scrollX: false,
                        autoWidth: false,
                        language: {
                            search: "",
                            searchPlaceholder: "",
                    zeroRecords: "Eşleşen kayıt bulunamadı"
                        },
                        order: [],
                        columnDefs: [
                            { targets: "_all", orderable: true }
                        ]
                    });
                    // DataTables arama kutusunu gizle
                    $(".dataTables_wrapper .dataTables_filter").hide();
                    
                    // Türkçe karakter normalize fonksiyonu
                    var normalize = function(str) {
                        if (!str) return "";
                        return String(str)
                            .replace(/Ä°/g, "i")
                            .replace(/Ä±/g, "i")
                            .replace(/I/g, "i")
                            .replace(/Ä/g, "g")
                            .replace(/ÄŸ/g, "g")
                            .replace(/Ãœ/g, "u")
                            .replace(/Ã¼/g, "u")
                            .replace(/Å/g, "s")
                            .replace(/ÅŸ/g, "s")
                            .replace(/Ã–/g, "o")
                            .replace(/Ã¶/g, "o")
                            .replace(/Ã‡/g, "c")
                            .replace(/Ã§/g, "c")
                            .toLowerCase();
                    };
                    
                    // Mobil kart gÃ¶rÃ¼nÃ¼mÃ¼nÃ¼ oluÅŸtur
                    function createMobileCards() {
                        var $table = $("#ofis-rehberi-frontend-table");
                        var $cardsContainer = $("#ofis-rehberi-mobile-cards");
                        var $headerRow = $table.find("thead tr");
                        var $bodyRows = $table.find("tbody tr");
                        var headers = [];
                        
                        $headerRow.find("th").each(function() {
                            headers.push($(this).text());
                        });
                        
                        $cardsContainer.empty();
                        
                        $bodyRows.each(function() {
                            var $row = $(this);
                            var $card = $("<div>").addClass("ofis-rehberi-mobile-card");
                            
                            $row.find("td").each(function(index) {
                                if (headers[index]) {
                                    var $item = $("<div>").addClass("ofis-rehberi-mobile-card-item");
                                    var $label = $("<div>").addClass("ofis-rehberi-mobile-card-label").text(headers[index]);
                                    var $value = $("<div>").addClass("ofis-rehberi-mobile-card-value").text($(this).text());
                                    $item.append($label).append($value);
                                    $card.append($item);
                                }
                            });
                            
                            $cardsContainer.append($card);
                        });
                    }
                    
                    // Ä°lk yÃ¼klemede mobil kartlarÄ± oluÅŸtur
                    createMobileCards();
                    
                    // Tablo gÃ¼ncellendiÄŸinde mobil kartlarÄ± da gÃ¼ncelle
                    table.on("draw", function() {
                        createMobileCards();
                    });
                    
                    // TÃ¼rkÃ§e karakter duyarsÄ±z arama fonksiyonu
                    $.fn.dataTable.ext.search.push(
                        function(settings, data, dataIndex) {
                            var searchValue = $("#ofis-rehberi-arama").val();
                            if (!searchValue || searchValue.trim() === "") return true;
                            
                            var normalizedSearch = normalize(searchValue);
                            
                            // TÃ¼m sÃ¼tunlarda ara
                            for (var i = 0; i < data.length; i++) {
                                var cellValue = data[i] || "";
                                var normalizedCell = normalize(cellValue);
                                if (normalizedCell.indexOf(normalizedSearch) !== -1) {
                                    return true;
                                }
                            }
                            return false;
                        }
                    );
                    
                    // Ã–zel arama kutusunu baÄŸla
                    $("#ofis-rehberi-arama").on("keyup", function() {
                        table.draw();
                        
                        // Mobil kart görünümünde de filtreleme yap
                        var searchValue = $(this).val();
                        var normalizedSearch = normalize(searchValue);
                        
                        $("#ofis-rehberi-mobile-cards .ofis-rehberi-mobile-card").each(function() {
                            var $card = $(this);
                            var cardText = $card.text();
                            var normalizedCardText = normalize(cardText);
                            
                            if (!searchValue || normalizedCardText.indexOf(normalizedSearch) !== -1) {
                                $card.show();
                            } else {
                                $card.hide();
                            }
                        });
                    });
                }
            }
        });
    ');
}
add_action('wp_enqueue_scripts', 'ofis_rehberi_enqueue_scripts');

// Admin iÃ§in Tailwind ve jQuery UI ekleme (sadece bizim sayfada aktif)
function ofis_rehberi_admin_scripts($hook) {
    if ($hook !== 'toplevel_page_ofis-rehberi') {
        return;
    }
    wp_enqueue_style('tailwind-css', 'https://cdn.jsdelivr.net/npm/tailwindcss@2.2.19/dist/tailwind.min.css');
    wp_enqueue_script('jquery-ui-sortable');
    wp_enqueue_style('jquery-ui-css', 'https://code.jquery.com/ui/1.12.1/themes/base/jquery-ui.css');
    
    // Admin iÃ§in Ã¶zel CSS - Servis YÃ¶netimi stillerine gÃ¶re
    wp_add_inline_style('tailwind-css', '
        :root {
            --servis-primary: #19468D;
            --servis-primary-dark: #15376d;
            --servis-primary-hover: #153a6e;
            --servis-text: #111827;
            --servis-muted: #6b7280;
            --servis-border: #e3e7f4;
            --servis-border-soft: #e6e8ef;
            --servis-card-bg: #ffffff;
            --servis-radius: 0.3rem;
        }
        .ofis-rehberi-admin-wrapper {
            font-family: "Futura LT W02 Book", "Futura", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
        }
        .ofis-rehberi-admin-wrapper #ofis-rehberi-table thead th {
            background: var(--servis-primary) !important;
            color: #fff !important;
            font-family: "Futura LT W02 Book", "Futura", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            padding: 12px 15px !important;
            border: none !important;
        }
        .ofis-rehberi-admin-wrapper #ofis-rehberi-table tbody td {
            font-family: "Futura LT W02 Book", "Futura", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
            color: var(--servis-text) !important;
            font-size: 14px !important;
            padding: 12px 15px !important;
            border-bottom: 1px solid var(--servis-border) !important;
        }
        .ofis-rehberi-admin-wrapper #ofis-rehberi-table tbody tr:hover {
            background: #f9f9f9 !important;
        }
        .ofis-rehberi-admin-wrapper input[type="text"] {
            font-family: "Futura LT W02 Book", "Futura", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
            font-size: 14px !important;
            color: var(--servis-text) !important;
            padding: 10px 12px !important;
            border: 1px solid var(--servis-border) !important;
            border-radius: var(--servis-radius) !important;
            transition: border-color 0.2s ease, box-shadow 0.2s ease !important;
            box-sizing: border-box !important;
        }
        .ofis-rehberi-admin-wrapper input[type="text"]:focus {
            outline: none !important;
            border-color: var(--servis-primary) !important;
            box-shadow: 0 0 0 3px rgba(25, 70, 141, 0.1) !important;
        }
        .ofis-rehberi-admin-wrapper button,
        .ofis-rehberi-admin-wrapper input[type="submit"] {
            font-family: "Futura LT W02 Book", "Futura", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            border-radius: 6px !important;
            transition: all 0.2s ease !important;
            cursor: pointer !important;
        }
        .ofis-rehberi-admin-wrapper #add-row,
        .ofis-rehberi-admin-wrapper #add-column {
            background: var(--servis-primary) !important;
            color: #fff !important;
            border: none !important;
            padding: 10px 20px !important;
            box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1) !important;
        }
        .ofis-rehberi-admin-wrapper #add-row:hover,
        .ofis-rehberi-admin-wrapper #add-column:hover {
            background: var(--servis-primary-hover) !important;
            box-shadow: 0 2px 6px rgba(25, 70, 141, 0.3) !important;
        }
        .ofis-rehberi-admin-wrapper input[type="submit"][name="ofis_rehberi_submit"],
        .ofis-rehberi-admin-wrapper input[type="submit"][name="import_submit"] {
            background: var(--servis-primary) !important;
            color: #fff !important;
            border: none !important;
            padding: 10px 20px !important;
            box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1) !important;
        }
        .ofis-rehberi-admin-wrapper input[type="submit"][name="ofis_rehberi_submit"]:hover,
        .ofis-rehberi-admin-wrapper input[type="submit"][name="import_submit"]:hover {
            background: var(--servis-primary-dark) !important;
            box-shadow: 0 2px 6px rgba(25, 70, 141, 0.3) !important;
        }
        .ofis-rehberi-admin-wrapper #export-excel {
            background: var(--servis-muted) !important;
            color: #fff !important;
            border: none !important;
            padding: 10px 20px !important;
            box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1) !important;
        }
        .ofis-rehberi-admin-wrapper #export-excel:hover {
            background: var(--servis-primary-dark) !important;
            box-shadow: 0 2px 6px rgba(0, 0, 0, 0.15) !important;
        }
        .ofis-rehberi-admin-wrapper input[type="file"] {
            font-family: "Futura LT W02 Book", "Futura", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
            font-size: 14px !important;
            padding: 10px 12px !important;
            border: 1px solid var(--servis-border) !important;
            border-radius: var(--servis-radius) !important;
            transition: border-color 0.2s ease, box-shadow 0.2s ease !important;
        }
        .ofis-rehberi-admin-wrapper input[type="file"]:focus {
            outline: none !important;
            border-color: var(--servis-primary) !important;
            box-shadow: 0 0 0 3px rgba(25, 70, 141, 0.1) !important;
        }
        .ofis-rehberi-admin-wrapper label {
            font-family: "Futura LT W02 Book", "Futura", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            color: var(--servis-text) !important;
        }
    ');
}
add_action('admin_enqueue_scripts', 'ofis_rehberi_admin_scripts');


