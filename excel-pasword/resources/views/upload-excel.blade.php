<!DOCTYPE html>
<html>
<head>
    <title>Upload Excel</title>
</head>
<body>

<h2>Upload Excel File</h2>

@if(session('success'))
    <p style="color:green">{{ session('success') }}</p>
@endif

<form method="POST" action="{{ route('upload.excel') }}" enctype="multipart/form-data">
    @csrf

    <input type="file" name="excel" required>
    <br><br>
    <button type="submit">Upload</button>
</form>

</body>
</html>
