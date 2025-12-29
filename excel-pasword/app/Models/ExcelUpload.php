<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;

class ExcelUpload extends Model
{
    protected $table = 'excel_uploads'; 
    protected $fillable = [
        'name',
        'email',
        'status',
        'date',
        'department',
        'salary',
        'original_filename',
        'file_path',
    ];
    
}
