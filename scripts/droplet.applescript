on run
	set chosenFiles to choose file with prompt "请选择需要修复的 PPTX 文件（可按 Command 键多选）：" of type {"org.openxmlformats.presentationml.presentation", "pptx"} with multiple selections allowed
	processFiles(chosenFiles)
end run

on open droppedItems
	processFiles(droppedItems)
end open

on processFiles(itemList)
	if (count of itemList) is 0 then return

	set userChoice to display dialog "已选中 " & (count of itemList) & " 个项目。" & return & return & "程序会自动修复微信预览白板、图片遮挡、圆角串页与文字错位，并在原文件旁生成「*_微信兼容版.pptx」（不覆盖原稿）。" & return & return & "是否同时导出高清 PDF？" with title "PPT 微信修复器" buttons {"取消", "修复并转高清 PDF", "仅修复 PPTX"} default button "仅修复 PPTX"
	set btn to button returned of userChoice
	if btn is "取消" then return

	set pdfFlag to ""
	if btn is "修复并转高清 PDF" then
		set pdfFlag to " --pdf"
	end if

	set scriptPath to POSIX path of (path to resource "pptx_wechat_fixer.py")
	set pyBin to "/opt/homebrew/bin/python3"
	try
		do shell script "test -x " & quoted form of pyBin
	on error
		set pyBin to "python3"
	end try

	set argStr to ""
	set firstPosix to ""
	repeat with anItem in itemList
		set p to POSIX path of anItem
		if firstPosix is "" then set firstPosix to p
		set argStr to argStr & " " & quoted form of p
	end repeat

	try
		set cmd to quoted form of pyBin & " " & quoted form of scriptPath & pdfFlag & argStr & " 2>&1"
		set resText to do shell script cmd
		set doneDialog to display dialog resText with title "修复完成 ✅" buttons {"好", "在访达中显示"} default button "在访达中显示"
		if button returned of doneDialog is "在访达中显示" then
			set targetDir to do shell script "dirname " & quoted form of firstPosix
			do shell script "open " & quoted form of targetDir
		end if
	on error errMsg
		display dialog "处理失败，请检查文件是否为有效 .pptx：" & return & return & errMsg with title "PPT 微信修复器" buttons {"好"} default button "好" with icon stop
	end try
end processFiles
