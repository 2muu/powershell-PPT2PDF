# PowerShell ConvertPPT

Add-Type -AssemblyName System.Windows.Forms

$folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
$folderBrowser.Description = 'Select a Folder'
$folderBrowser.RootFolder = [Environment+SpecialFolder]::Desktop
$folderBrowser.ShowNewFolderButton = $false

$result = $folderBrowser.ShowDialog()

if ($result -eq [Windows.Forms.DialogResult]::OK) {
    $folderPath = $folderBrowser.SelectedPath

    # 创建 PowerPoint 应用对象（不要设置 Visible）
    $ppt_app = New-Object -ComObject PowerPoint.Application

    # 获取所有 PPT/PPTX 文件
    $files = Get-ChildItem -Path $folderPath -Recurse -Include *.ppt, *.pptx
    $fileCount = $files.Count
    $currentFileNumber = 0

    $files | ForEach-Object {
        $currentFileNumber++
        $pptPath = $_.FullName
        $pdfPath = [System.IO.Path]::ChangeExtension($pptPath, 'pdf')

        if (-Not (Test-Path $pdfPath)) {
            Write-Progress -PercentComplete (($currentFileNumber / $fileCount) * 100) `
                -Status "Processing $pptPath" `
                -Activity "$currentFileNumber of $fileCount files processed"

            # 打开 PPT 文件（不读写、不显示）
            $presentation = $ppt_app.Presentations.Open($pptPath, $false, $false, $false)

            # 保存为 PDF（格式 32）
            $presentation.SaveAs($pdfPath, 32)

            # 关闭文件
            $presentation.Close()
        }
        else {
            Write-Progress -PercentComplete (($currentFileNumber / $fileCount) * 100) `
                -Status "Skipping $pptPath (PDF already exists)" `
                -Activity "$currentFileNumber of $fileCount files processed"
        }
    }

    # 退出 PowerPoint
    $ppt_app.Quit()

    Write-Output "Conversion completed!"
}
