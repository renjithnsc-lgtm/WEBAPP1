$dbPath = "c:\Users\Renjith\STUDY 2\database.accdb"
$connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$dbPath;"

# Create Database
$catalog = New-Object -ComObject ADOX.Catalog
try {
    $catalog.Create($connString)
    Write-Host "Database created successfully at $dbPath"
} catch {
    Write-Host "Database already exists or error creating: $_"
}

# Create Table
$conn = New-Object -ComObject ADODB.Connection
$conn.Open($connString)

$sql = "CREATE TABLE Users (
    ID COUNTER PRIMARY KEY,
    FullName TEXT(255),
    Age INT,
    PhotoPath TEXT(255)
)"

try {
    $conn.Execute($sql)
    Write-Host "Table 'Users' created successfully."
} catch {
    Write-Host "Table 'Users' might already exist or error: $_"
}

$conn.Close()
