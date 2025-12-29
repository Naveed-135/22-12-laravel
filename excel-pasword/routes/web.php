<?php

use App\Http\Controllers\SecureExcelController;
use Illuminate\Support\Facades\Route;

Route::get('/', function () {
    return view('welcome');
});

Route::get('/download-secure-excel', [SecureExcelController::class, 'download']);
Route::get('/upload-excel', [SecureExcelController::class, 'uploadForm']);
Route::post('/upload-excel', [SecureExcelController::class, 'uploadExcel'])->name('upload.excel');