$dbPath = "c:\Users\Renjith\STUDY 2\database.accdb"
$connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$dbPath;"

$conn = New-Object -ComObject ADODB.Connection
$conn.Open($connString)

# Create Admins Table
$sqlCreate = "CREATE TABLE Admins (
    ID COUNTER PRIMARY KEY,
    Username TEXT(50) UNIQUE,
    [Password] TEXT(50) 
)"

try {
    $conn.Execute($sqlCreate)
    Write-Host "Table 'Admins' created successfully."
    
    # Insert Default Admin
    $sqlInsert = "INSERT INTO Admins (Username, [Password]) VALUES ('admin', 'admin123')"
    $conn.Execute($sqlInsert)
    Write-Host "Default admin user added."
} catch {
    Write-Host "Table 'Admins' might already exist or error: $_"
}

$conn.Close()
