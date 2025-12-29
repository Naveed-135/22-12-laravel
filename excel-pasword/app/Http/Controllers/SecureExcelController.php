<?php

namespace App\Http\Controllers;

use App\Models\ExcelUpload;
use Illuminate\Http\Request;
use Symfony\Component\HttpFoundation\StreamedResponse;

class SecureExcelController extends Controller
{
    public function download()
    {
        $fileName = 'secure_excel.xlsx';
        $password = '123456'; 

        $filePath = storage_path('app/' . $fileName);

        // Start Excel
        $excel = new \COM("Excel.Application");
        $excel->Visible = false;
        $excel->DisplayAlerts = false;

        // Create workbook
        $workbook = $excel->Workbooks->Add();
        $sheet = $workbook->Sheets(1);

        // Headers
        $sheet->Cells(1, 1)->Value = "ID";
        $sheet->Cells(1, 2)->Value = "Name";
        $sheet->Cells(1, 3)->Value = "Email";
        $sheet->Cells(1, 4)->Value = "Status";
        $sheet->Cells(1, 5)->Value = "Date";
        $sheet->Cells(1, 6)->Value = "Department";
        $sheet->Cells(1, 7)->Value = "Salary";

        // Style header row (bold)
        $headerRange = $sheet->Range($sheet->Cells(1, 1), $sheet->Cells(1, 7));
        $headerRange->Font->Bold = true;
        $headerRange->Interior->Color = 0xE0E0E0; // Light gray background

        // Sample data rows
        $data = [
            [1, "John Doe", "john.doe@example.com", "Active", date('Y-m-d'), "IT", 75000],
            [2, "Jane Smith", "jane.smith@example.com", "Active", date('Y-m-d', strtotime('-1 day')), "HR", 65000],
            [3, "Bob Johnson", "bob.johnson@example.com", "Pending", date('Y-m-d', strtotime('-2 days')), "Finance", 70000],
            [4, "Alice Williams", "alice.williams@example.com", "Active", date('Y-m-d', strtotime('-3 days')), "Marketing", 68000],
            [5, "Charlie Brown", "charlie.brown@example.com", "Active", date('Y-m-d', strtotime('-4 days')), "IT", 72000],
            [6, "Diana Prince", "diana.prince@example.com", "Pending", date('Y-m-d', strtotime('-5 days')), "Sales", 69000],
            [7, "Edward Norton", "edward.norton@example.com", "Active", date('Y-m-d', strtotime('-6 days')), "IT", 76000],
            [8, "Fiona Apple", "fiona.apple@example.com", "Active", date('Y-m-d', strtotime('-7 days')), "HR", 67000],
            [9, "George Lucas", "george.lucas@example.com", "Pending", date('Y-m-d', strtotime('-8 days')), "Finance", 71000],
            [10, "Helen Keller", "helen.keller@example.com", "Active", date('Y-m-d', strtotime('-9 days')), "Marketing", 69000],
        ];

        // Populate data rows
        $row = 2;
        foreach ($data as $rowData) {
            $col = 1;
            foreach ($rowData as $value) {
                $sheet->Cells($row, $col)->Value = $value;
                $col++;
            }
            $row++;
        }

        // Auto-fit columns
        $usedRange = $sheet->UsedRange;
        $usedRange->Columns->AutoFit();

        // Apply password
        $workbook->Password = $password;

        // Save Excel
        $workbook->SaveAs($filePath);

        // Close Excel
        $workbook->Close(false);
        $excel->Quit();
        unset($sheet, $workbook, $excel);

        // Download
        return response()->download($filePath)->deleteFileAfterSend(true);
    }
    public function uploadForm()
{
    return view('upload-excel');
}
public function uploadExcel(Request $request)
{
    $request->validate([
        'excel' => 'required|file|mimes:xlsx,xls|max:5120',
    ]);

    $file = $request->file('excel');

    $fileName = time().'_'.$file->getClientOriginalName();
    $path = $file->storeAs('uploaded-excel', $fileName);

    // Excel COM
    $excel = new \COM("Excel.Application");
    $excel->Visible = false;
    sleep(1);

    $workbook = $excel->Workbooks->Open(storage_path('app/'.$path));
    $sheet = $workbook->Worksheets(1);

    $row = 2; // assuming row 1 is header

    while ($sheet->Cells($row, 1)->Value != null) {

        ExcelUpload::create([
            'name' => $sheet->Cells($row, 1)->Value,
            'email' => $sheet->Cells($row, 2)->Value,
            'status' => $sheet->Cells($row, 3)->Value,
            'date' => date('Y-m-d', strtotime($sheet->Cells($row, 4)->Value)),
            'department' => $sheet->Cells($row, 5)->Value,
            'salary' => $sheet->Cells($row, 6)->Value,
            'original_filename' => $file->getClientOriginalName(),
            'file_path' => $path,
        ]);

        $row++;
    }

    $workbook->Close(false);
    $excel->Quit();
    unset($sheet, $workbook, $excel);

    return back()->with('success', 'Excel uploaded & data stored successfully!');
}

}
