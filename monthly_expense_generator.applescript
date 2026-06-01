use scripting additions

on open droppedItems
	repeat with droppedItem in droppedItems
		my runGenerator(POSIX path of droppedItem)
	end repeat
end open

on run
	set selectedPdf to (choose file with prompt "作業実績表PDFを選んでください")
	my runGenerator(POSIX path of selectedPdf)
end run

on runGenerator(pdfPath)
	set toolDir to "/path/to/monthly-attendance-expense-tool"
	set pythonPath to "/usr/bin/python3"
	set scriptPath to toolDir & "/generate_expense.py"
	set commandText to quoted form of pythonPath & " " & quoted form of scriptPath & " " & quoted form of pdfPath
	try
		set resultText to do shell script commandText
		display dialog resultText buttons {"OK"} default button "OK" with title "月経費生成 完了"
	on error errorMessage
		display dialog errorMessage buttons {"OK"} default button "OK" with title "月経費生成 エラー"
	end try
end runGenerator
