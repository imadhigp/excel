<?php
require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;


// Create spreadsheet and set properties
$spreadsheet = new Spreadsheet();
$sheet = $spreadsheet->getActiveSheet();
$spreadsheet->getProperties()
    ->setCreator('excle')
    ->setTitle('Sample Export')
    ->setDescription('Generated with PhpSpreadsheet');

//  Add header rows
$headers = ['ID', 'Name', 'Email', 'Signup Date', 'Balance'];
$col = 'A';
foreach ($headers as $h) {
    $sheet->setCellValue($col.'1', $h);
    $col++;
}

//  Add data rows  
$data = [
    [1, 'nayana', 'nayana@example.com', '2025-10-01', 120.50],
    [2, 'amara',   'amara@example.com',   '2025-10-02', 95.00],
    [3, 'kamal', 'kamal@example.com', '2025-10-03', 56.12],
     [4, 'saman', 'saman@gmail.com', '2025-10-04', 2500.75],
];
$row = 2;
foreach ($data as $r) {
    $sheet->setCellValue("A{$row}", $r[0]); 
    $sheet->setCellValue("B{$row}", $r[1]);
    $sheet->setCellValue("C{$row}", $r[2]); 
    $sheet->setCellValue("D{$row}", \PhpOffice\PhpSpreadsheet\Shared\Date::stringToExcel($r[3]));
    $sheet->getStyle("D{$row}")->getNumberFormat()->setFormatCode('yyyy-mm-dd');
    $sheet->setCellValue("E{$row}", $r[4]);
    $sheet->getStyle("E{$row}")->getNumberFormat()->setFormatCode('#,##0.00');
    $row++;
}

//  Make header bold &  set auto size columns
$sheet->getStyle('A1:E1')->getFont()->setBold(true);
foreach (range('A', 'E') as $col) {
    $sheet->getColumnDimension($col)->setAutoSize(true);
}


//  Output to browser for download

$filename = 'datasheet_export_' . date('Ymd_His') . '.xlsx';
header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
header("Content-Disposition: attachment;filename=\"{$filename}\"");
header('Cache-Control: max-age=0');

$writer = new Xlsx($spreadsheet);
$writer->save('php://output');
exit;
