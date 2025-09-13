# Excel Dosyasını Seçme
 [System.Reflection.Assembly]::LoadWithPartialName("System.windows.forms") | Out-Null
 $excelDialog = New-Object System.Windows.Forms.OpenFileDialog
 $excelDialog.Filter ="Excel Files|*.xlsx;*xls"
 $excelDialog.Title = "Excel Dosyasini Sec (alisteler.xlsx)"
 if ($excelDialog.ShowDialog()-eq "OK"){
    $excelFile = $excelDialog.FileName
 }else{
    Write-Host "Excel Dosyasi Seçilemedi, Script Sonlandirildi"
    exit
 }

 #Ek Klasörü Seç
 $FolderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
 $FolderBrowser.Description = "Ek Klasorlerin Bulundugu Klasoru Sec"
 if ($FolderBrowser.ShowDialog() -eq "OK"){
    $ekDosyalari = $FolderBrowser.SelectedPath
 }else{
    Write-Host "Ek Klasoru Secilmedi, Script Sonlandiriliyor"
exit
}

# Excel Uygulmasını Açma (Görünmez)
$excel =New-Object -ComObject Excel.Application
$excel.Visible =$false
$workbook = $excel.Workbooks.Open($excelFile)

# 1--Firmalar Sayfası
$sayfaFirmalar= $workbook.Sheets.Item("Firmalar")
$firmaMails = @()
$rows =2
While ($null -ne $sayfaFirmalar.Cells.Item($rows , 1).Value())
{
    $firmaMails+= $sayfaFirmalar.Cells.Item($rows, 1).Value()
    $rows++
}

#2--CC sayfası
$sayfaCC=$workbook.Sheets.Item("CC")
$ccList=@()
$rows=2
while($null -ne $sayfaCC.Cells.Item($rows,1).Value()){
    $ccList += $sayfaCC.Cells.Item($rows,1).Value()
    $rows++
}
$ccAdresleri = $ccList -join "; "
#3--Konu Sayfası
 $sayfaKonu = $workbook.Sheets.Item("Konu")
 $konuBaslik= $sayfaKonu.Cells.Item(2,1).Value()

#4--Mail İçeriği
$sayfaMailMetin= $workbook.Sheets.Item("Metin")
$metinSatirSayisi = @()
$rows = 2
while ($null -ne $sayfaMailMetin.Cells.Item($rows,1).Value() ) {
    $metinSatirSayisi+= $sayfaMailMetin.Cells.Item($rows,1).Value()
    $rows ++ 
}
$body = ($metinSatirSayisi -join "'n")

#Excel Dosyasını KApat
$workbook.Close($false)
$excel.Quit()

#Oyutlook Uzerinden Mail Oluştur
$outlook = New-Object -ComObject Outlook.Application

foreach ($firmaMail in $firmaMails){
    $mail = $outlook.CreateItem(0)
    $mail.To = $firmaMail
    $mail.CC=$ccAdresleri
    $mail.Subject = $konuBaslik
    $mail.Body=$body

    #Ek Klasördeki Tüm Dosyaları Ekle
    if (Test-Path $ekDosyalari)
    {
        Get-ChildItem -Path $ekDosyalari -File | ForEach-Object{
            $mail.Attachments.Add($_.FullName)
        }
    }

    #Mail Penceresini Aç
    $mail.Display()
}