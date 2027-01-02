/*	GUACAMOLE conference data browser (C)2023 TC
	Version 2 - uses AHK2 and improved GUI
*/
#Requires AutoHotkey v2
SetWorkingDir(A_ScriptDir)
#Include "%A_ScriptDir%\Includes"
#Warn VarUnset, OutputDebug

;#region == Initialization ==============================================================================
/*	Set environment and vars
*/
	conf := {
		user:A_UserName,
		isDevt:InStr(A_WorkingDir,"AhkProjects")
	}
	path := Map()
	if (conf.isDevt) {
		path.net := A_WorkingDir "\devfiles\Tuesday_Conference"							; local files
		conf.Start := "20261208140000"
		tmp := choiceBox("Development",
						"Choose date",
						[conf.Start,"TODAY"],
						"-iconQ")
		if (tmp="TODAY") {
			conf.Start := A_Now
		}
		
	} else {
		path.net := "\\childrens\files\HCConference\Tuesday_Conference"					; networked Conference folder
		conf.Start := A_Now
	}
	path.Inbox := path.net "\Inbox"
	path.Archive := path.net "\Archive"

	res := MsgBox("Are you launching GUACAMOLE for patient presentation?","GUACAMOLE",36)
	if res="Yes"
		conf.isPresenter := true
	else
		conf.isPresenter := false

	conf.firstRun := true
	conf.List := Map()
	conf.Xls := path.net "\PCC Agenda.xlsx"

	screen := {guiW:1200,guiH:400,Width:A_ScreenWidth,Height:A_ScreenHeight}

	splashUI := Gui("-Caption")
	splashUI.Add("Picture","",".\files\guac.jpg")
	splashUI.Add("Progress","cBlue vprogress wP")
	splashUI.Show("AutoSize")

	datedir := Map()
	datedir.Default := Map()
	mo := ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
	winDim := {gw:1200,gh:400,scrX:A_ScreenWidth,scrY:A_ScreenHeight}

	; RegCOM(".\Includes\dsoframer.manifest")
;#endregion

;#region == Main Loop ===================================================================================
	MainGUI()																			; Draw the main GUI
	if (conf.firstRun) {
		splashUI.Destroy
		conf.firstRun := false
	}
	SetTimer(confTimer, 1000)															; Update ConfTime every 1000 ms
	WinWaitClose("GUACAMOLE Main")														; wait until main GUI is closed

ExitApp()
;#endregion

;#region == TIMERS ===============================================================================================
confTimer() {
	global conf, mainUI

	mainUI.conftime.value := FormatTime(A_now,"HH:mm:ss")								; Update the main GUI current time
	
	if (conf.isPresenter) {																; For presenter only,
		mainUI.confdur.value := elapsed(conf.Start,A_Now).HHMMSS						; Update the main GUI elapsed time
	}
	Return
}

elapsed(start,end) {
	tdiff := formatSec(DateDiff(end,start,"Seconds"))
	return tdiff
}

formatSec(secs) {
	HH := zDigit(floor(secs/3600))														; Derive HH from total time (secs)
	MM := zDigit(floor((secs-HH*3600)/60))												; Derive MM from remainder of HH
	SS := zDigit(secs-HH*3600-MM*60)													; Derive SS from remainder of MM
	Return {hh:HH, mm:MM, ss:SS
		, HHMMSS:HH ":" MM ":" SS
		, HHMM:HH ":" MM
		, MMSS:MM ":" SS}
}

patCxTimer() {
	/*
	tt := elapsed(PatTime,A_Now)														; get elapsed time between PatTime and A_Now
	GuiControl, PatCx:Text, PatCxT, tt.mm ":" tt.ss									; update PatCx time display
	
	if (tt.mm >= 15) {																	; bkgd alternates RED/YEL every cycle (0.5 sec)
		PatCxColor := !(PatCxColor)
		Gui, PatCx:Color
		, % (patCxColor) 
		? "Red" 
		: "Yellow"
	}
	else if (tt.mm >= 12) {																; bkgd alternates RED/YEL every other sec if over 12 mins
		Gui, PatCx:Color
		, % (mod(tt.ss,2)=0) 
		? "Red" 
		: "Yellow"
	}
	else if (tt.mm >= 10) {
		Gui, PatCx:Color, Red															; change bkgd RED if over 10 mins
	} 
	else if (tt.mm >= 8) {
		Gui, PatCx:Color, Yellow														; otherwise change bkgd YEL if over 8 mins
	}
	return
	*/
}
;#endregion  ============================================================================================

;#region == MAIN GUI ===============================================================================================
MainGUI()
{
	global conf, winDim, mainUI

	if !ObjHasOwnProp(conf,"Date") {
		if (conf.isDevt) {
			conf.Date := GetConfDate(conf.Start)										; use test dir. change this if want "live" handling
		} else {
			conf.Date := GetConfDate()													; determine next conference date into array dt
		}
	}
	GetConfDir(conf.Date)																; find confList, confXls, gXml

	mainUI := Gui("","GUACAMOLE Main - " conf.Date.MDY)
	mainUI.SetFont("s16 Bold")
	mainUI.conftime := mainUI.Add("Text","y26 x20","              ")					; Conference real time
	mainUI.confdur := mainUI.Add("Text","y26 x" winDim.gw-100 ,"              ")		; Conference duration (only exists for Presenter)
	mainUI.Add("Text","y0 x0 w" winDim.gw " h20 +Center",".-= GUACAMOLE =-.")
	mainUI.SetFont("s8 Norm Italic")
	mainUI.Add("Text","yp+30 xp wp +Center","General Use Access for Conference Archive")
	mainUI.Add("Text","yp+14 xp wp +Center","Merged OnLine Elements")
	mainUI.Add("Text","y10 x54","Time")
	mainUI.Add("Text","y10 x" winDim.gw-72,"Duration")
	mainUI.SetFont("Norm s16")
	makeConfLV()																		; Draw the patient grid ListView
	mainDateBtn := mainUI.Add("Button","wp +Center ", conf.Date.MDY)					; Date selector button
	mainDateBtn.OnEvent("Click",DateGUI)
	mainUI.Show("AutoSize")

	Return
}

DateGUI(*) {
	global conf
	dateGUI := Gui("AlwaysOnTop -MaximizeBox -MinimizeBox","Select PCC date...")		; Show selected date and month selector
	cal := dateGUI.Add("MonthCal",,conf.Date.YMD)
	btn := dateGUI.Add("Button","Center","Jump to date")
	btn.OnEvent("Click", (*) => dateGUI.Hide())
	dateGUI.Show("AutoSize")
	WinWaitClose(dateGUI)
	
	enc := cal.Value
	dateGUI.Destroy()
	return enc
}

;#endregion  ============================================================================================

;#region == CONFERENCE DIRECTORIES ======================================================================
GetConfDate(dt:=A_Now) {
; Get next conference date. If not argument, assume today
	Wday := FormatTime(dt,"WDay")														; Today's day of the week (Sun=1)
	if (Wday > 3) {																		; if Wed-Sat, next Tue
		t2 := DateAdd(dt,10-Wday,"Days")
	} else {																			; if Sun-Tue, this Tue
		t2 := DateAdd(dt,3-Wday,"Days")
	}
	conf := ParseDate(dt)
	return {YYYY:conf.YYYY, MM:conf.MM, MMM:conf.MMM, DD:conf.DD
		, YMD:conf.YMD, MDY:conf.MDY}
}

GetConfDir(confDate) {
/*	Find conference folder path for confDate
	Get list of patient folders, push to confList, save in guac.xml
*/
	global conf, path

	path.conf := NetConfDir(confDate)													; get path to conference folder based on predicted date "confDate"
	
	if !FileExist(path.net "\" path.conf) {
		dt := conf.Date
		DirCreate(path.net "\" dt.YYYY "\" dt.MM " " dt.MMM "\" dt.MM "." dt.DD "." dt.YY)
		conf.Dir := NetConfDir(conf.Date)
	}
	SetWorkingDir(path.net "\" path.conf)
	if !IsObject(conf.List) {															; make sure confList array exists
		conf.List := {}
	}

	conf.Xml := ComObject("Msxml2.DOMDocument.6.0")
	If FileExist("guac.xml")
	{
		conf.Xml.load("guac.xml")														; Open existing guac.xml
	} else {
		conf.Xml.loadXML("<root/>")														; Create new blank guac.xml if it doesn't exist
		conf.Xml.save("guac.xml")
	}
	filelist := ""																		; Clear out filelist string
	patnum := ""																		; and zero out count of patient folders
	
	Loop Files ".\*", "D"																; Loop through all directories in confDir
	{
		tmpNm := A_LoopFileName
		fNam := tmpNm																	; store path name before transforms
		if (tmpNm ~= "i)FT - |Fast.?Track|-FT|\sFT|\sPrep\.")							; exclude Fast Track files and folders
			continue
		tmpNm := RegExReplace(tmpNm,"\'","_")
		if !(conf.List.Has(tmpNm)) {													; confList is empty
			tmpNmUP := RegExReplace(format("{:U}",tmpNm),"\'","_")						; place filename in all UPPER CASE
			tmpNmUP := RegExReplace(tmpNmUP,"^(OP|IP)\s*-\s*")
			conf.List[tmpNmUP] := {fname:fnam,name:tmpNm,done:0,note:""}				; name=actual filename, done=no, note=cleared
		}
		tmpPath := "/root/id[@name='" tmpNmUP "']"
		if !IsObject(tmpE := conf.Xml.selectSingleNode(tmpPath)) {
			xml.addElement(conf.Xml.selectSingleNode("root"),"id",{name:tmpNmUP})		; Add to Guac XML if not present
		}
	}
	splashUI["progress"].value := 20
	if (conf.Xls) {																		; Read confXls if present
		readXls()
	}
	conf.Xml.save("guac.xml")															; Write Guac XML
	Return
}

makeConfLV() {
	global conf, winDim

	mainLV := mainUI.Add("ListView"
		, "r" conf.List.Count+1 " x20 w" windim.gw-20
		 	. " Hdr AltSubmit Grid BackgroundSilver NoSortHdr NoSort"
		, ["Name","Done","Takt","Diagnosis","Request"])
	mainLV.OnEvent("DoubleClick",PatDir)

	for name,val in conf.List
	{
		keyElement := "/root/id[@name='" name "']"
		keyNode := conf.Xml.selectSingleNode(keyElement)
		keyDx := xml.getText(keyNode.selectSingleNode("diagnosis"))						; DIAGNOSIS, if present
		keyDone := keyNode.getAttribute("done")											; DONE flag
		keyDur := (tmp:=keyNode.getAttribute("dur")) ? formatSec(tmp) : ""				; DUR, if present
		keyNote := xml.getText(keyNode.selectSingleNode("notes"))						; NOTE, if present
		keyQues := xml.getText(keyNode.selectSingleNode("proposed"))					; PROPOSED, if present
		mainLV.Add(""
			,name																		; UPPER CASE name
			,(keyDone) ? "x" : ""														; DONE or not
			,(keyDur) ? keyDur.MM ":" keyDur.SS : ""									; total DUR spent on this patient MM:SS
			,(keyDx) ? keyDx : ""														; Diagnosis
			,(keyQues) ? keyQues : "")													; note for this patient
	}
	splashUI.Destroy

	mainLV.ModifyCol()
	mainLV.ModifyCol(1,"200")
	mainLV.ModifyCol(2,"AutoHdr Center")
	mainLV.ModifyCol(3,"AutoHdr Center")
	mainLV.ModifyCol(4,"600")
	mainLV.ModifyCol(5,"AutoHdr")
	
	Return
}

NetConfDir(confDate) {
	global path, datedir, mo
	
	yyyy := confDate.yyyy
	mmm := confDate.mmm
	dd := confDate.dd

	if (datedir[yyyy].Has(mmm)) {														; YYYY\MMM already exists
		return yyyy "\" datedir[yyyy,mmm].dir "\" datedir[yyyy,mmm,dd]					; return the string for YYYY\MMM
	}
	if !(datedir.Has(yyyy)) {
		datedir[yyyy] := Map()
	}
	Loop Files path.net "\" yyyy "\*", "D"												; Get the month dirs in YYYY
	{
		file := A_LoopFileName
		for key,obj in mo																; Compare "file" name with Mo abbrevs
		{
			if (instr(file,obj)) {														; mo MMM abbrev is in A_loopfilename
				datedir[yyyy][obj] := Map()
				datedir[yyyy][obj].dir := file 											; insert wonky name as yr[yyyy,mmm,{dir:filename}]
			}
		}
	}
	Loop Files path.net "\" yyyy "\" datedir[yyyy][mmm].dir "\*" , "D"					; check for conf dates within that month (dir:filename)
	{
		file := A_LoopFileName
		if (regexmatch(file,"\d{1,2}\.\d{1,2}\.\d{1,2}")) {								; sometimes named "6.19.15"
			d0 := zdigit(strX(file,".",1,1,".",1,1))
			datedir[yyyy][mmm][d0] := file
		} else if (RegExMatch(file,"\w\s\d{1,2}")){										; sometimes named "Jun 19" or "June 19"
			d0 := zdigit(strX(file," ",1,1,"",1,0))
			datedir[yyyy][mmm][d0] := file
		} else if (regexmatch(file,"\b\d{1,2}\b")) {									; sometimes just named "19"
			d0 := zdigit(file)
			datedir[yyyy][mmm][d0] := file
		}																				; inserts dir name into datedir[yyyy,mmm,dd]
	}
	return yyyy "\" datedir[yyyy][mmm].dir "\" datedir[yyyy][mmm][dd]					; returns path to that date's conference 
}

ReadXls() {
	global conf, path

	tmpXml := xml.getText(conf.Xml.selectSingleNode("/root/done"))
	tmpXls:=FileGetTime(conf.Xls)														; get XLS modified time
	if (DateDiff(tmpXls,tmpXml,"Seconds") < 0) {										; Compare XLS-XML time diff
		; return
	}
 	FileCopy(conf.Xls, "guac.xlsx", 1)													; Create a copy of the active XLS file 
	oWorkbook := ComObjGet(path.net "\" path.conf "\guac.xlsx")							; Open the copy in memory (this is a one-way street)
	splashUI["progress"].value += 20

	colArr := ["A","B","C","D","E","F","G","H","I","J","K","L","M"
				,"N","O","P","Q","R","S","T","U","V","W","X","Y","Z"]				 	; array of column letters
	xls_sheet := oWorkbook.Worksheets("New Format")
	; xls_sheet.ShowAllData																; Unlocks all rows
	xls_used := xls_sheet.UsedRange
	maxcol := xls_used.Columns.Count
	maxrow := xls_used.Rows.Count

	splashUI["progress"].value += 20
	banner:=getXlsHeader(xls_used)
	xls_staff := banner.staffCol
	hdrDate := xls_staff[ObjHasValue(xls_staff,"Conf Date")+1]
	xls_hdr := banner.headerCol
	dateCol := ObjHasValue(xls_hdr,"PCC_date")
	hdrDate := RegExReplace(conf.Date.mm,"^0") "/" RegExReplace(conf.Date.dd,"^0") "/" conf.Date.yyyy
	staffRow := 0
	headerRow := 0
	dataRow := false

	for row in xls_used.Rows															; iterate through visible rows
	{
		RowNum := A_Index
		if (RowNum<=banner.headerRow) {
			continue
		}
		; if (row.SpecialCells(12).Cells="") {											; Ignore rows that are hidden
		; 	continue
		; }
		splashUI["progress"].value := Round((100*RowNum/maxrow))
		xls_cel := Map()
		for col in row.Cells															; iterate through columns
		{
			ColNum := A_Index
			cel := col.value
			if (Type(cel)~="Values|String|Integer|Float") { 
				xls_cel[ColNum] := cel													; Add valid cels to xls_cel[]
			}
		}
		if !(xls_cel[dateCol]=hdrDate) {
			continue
		}

		xls_mrn := Round(xls_cel[ObjHasValue(xls_hdr,"MRN")])							; Get value in xls_hdr MRN column 
		xls_name := xls_cel[ObjHasValue(xls_hdr,"Name")]								; Get name from xls_hdr Name column
		if !(xls_mrn) {																	; Empty MRN, move on
			Continue
		}
		if (Type(xls_mrn)="String") {
			xls_mrn := RegExReplace(xls_mrn,"(\D.*?$)")
		}
		xls_nameL := RegExReplace(strX(xls_name,"",1,1,",",1,1),"\'","_")
		xls_nameUP := StrUpper(xls_nameL)												; Name in upper case
		xls_id := "/root/id[@name='" xls_nameUP "']"									; Element string for id[@name]
		
		if !IsObject(conf.Xml.selectSingleNode(xls_id)) {								; Add new element if not present
			xml.addElement(conf.Xml.selectSingleNode("root"),"id",{name:xls_nameUP})
		}
		gXlsID := conf.Xml.selectSingleNode(xls_id)
		gXlsID.setAttribute("mrn",Round(xls_mrn))										; Set MRN
		; conf.Xml.setAtt(xls_id,{order:xls_cel[ObjHasValue(xls_hdr,"order")]})
		if !IsObject(gXlsID.selectSingleNode("name_full")) {							; Add full name if not present
			xml.addElement(gXlsID,"name_full",xls_name)
		}
		if !IsObject(gXlsID.selectSingleNode("diagnosis")) {							; Add Diagnosis
			xml.addElement(gXlsID,"diagnosis",xls_cel[ObjHasValue(xls_hdr,"Diagnosis")])
		}
		if !IsObject(gXlsID.selectSingleNode("proposed")) {								; Add Question/Proposed Intervention
			xml.addElement(gXlsID,"proposed",xls_cel[ObjHasValue(xls_hdr,"Proposed")])
		}
		if !IsObject(gXlsID.selectSingleNode("prep")) {
			xml.addElement(gXlsID,"prep",xls_cel[ObjHasValue(xls_hdr,"Studies")])
		}
		if !IsObject(gXlsID.selectSingleNode("notes")) {
			xml.addElement(gXlsID,"notes",xls_cel[ObjHasValue(xls_hdr,"Notes")])
		}
	}
	if !IsObject(conf.Xml.selectSingleNode("/root/done")) {
		xml.addElement(conf.Xml.selectSingleNode("root"),"done",A_Now)						; Add <done> element when has been scanned to prevent future scans
	} else {
		conf.Xml.selectSingleNode("/root/done").text := A_now							; Set <done> value to now
	}
	oExcel := oWorkbook.Application														; close workbook
	oExcel.DisplayAlerts := false
	oExcel.quit
	Return
}

getXlsHeader(sheet) {
	xls_hdr := Object()
	staffRow := 0
	headerRow := 0

	for row in sheet.Rows {
		RowNum := A_Index
		
		for col in row.Cells															; iterate through columns
		{
			ColNum := A_Index
			cel := col.value															; Get value of cell

			if !(staffRow) && (cel ~= "i)Conf Date|\d{1,2}.\d{1,2}.\d{2,4}|Echo MD|Fellow") {
				staffRow := RowNum
				staffcels := readXlsStaff(row)
				break
			}
			if (cel ~= "i)Pt Type|Pt Name|MRN|Cardiologist|Order") {
				headerRow := RowNum
				headercels := readXlsHeaders(row)
				break
			}
		}
		if ((staffRow)&&(headerRow)) {
			break
		}
	}
	return {staffRow:staffRow,staffCol:staffcels,headerRow:headerRow,headerCol:headercels}
}

readXlsStaff(row) {
	staff := []
	for col in row.Cells {
		colNum := A_Index
		cel := col.Value

		if (cel) {
			staff.Push(trim(cel,": "))
		}
	}
	return staff
}

readXlsHeaders(row) {
	hdr := Map()

	aliases := [
		["Pt type","Type"],
		["Date Received","Date_In"],
		["Present By","Date_Due"],
		["PCC Date","PCC_Date"],
		["Pt name","Name"],
		["Conf Prep Notes","Prep"],
		["Scheduling Notes","Notes"],
		["echo","Imaging"],
		["imaging","Imaging"],
		["Date Received","Received"],
		["Present By","Due"],
		["Pt Location","Location"],
		["Proposed Intervention","Proposed"]
	]

	for col in row.Cells {
		colNum := A_Index
		cel := checkHdrName(col.Value)
		; Patient name / MRN / Cardiologist / Diagnosis / Proposed Intervention / Conference Prep / Scheduling notes / Timing / Deferred / Preop Imaging / Surgeons/Case length / Conference prep notes

		hdr[ColNum] := trim(cel)												; Add cel to headers xls_hdr[]
	}
	return hdr

	checkHdrName(name) {
		name := Trim(name)
		for val in aliases {
			if InStr(name,val[1]) {
				return val[2]
			}
		}
		return name
	}
}


	
;#endregion

;#region == PATIENT DIRECTORY HANDLING =====================================================================
PatDir(LV,rownum) {
	global conf, path
	
	if WinExist("[Guac] Patient:") {													; if another PatL window still open, close it and all associated windows
		PatLGuiClose()
	}
	conf.Xml.load("guac.xml")															; refresh conf.Xml from guac.xml

	mainUI.Submit(false)																; use Submit to update variables
	PatName := LV.getText(rownum,1)														; get PatName from first column in LV?
	PatFolder := conf.List[PatName].fName
	PatTime := A_Now																	; timer start
	/*
	PatTime += -gXml.getAtt("/root/id[@name='" patName "']","dur"), Seconds				; add to previous cumulative dur time from gXml
	filepath := netdir "\" confdir "\" RegExReplace(PatFolder,"_","'")					; PatName is name of folder
	filePmax = 																			; clear max file field length
	fileNmax =																			; clear max filename length
	filelist =																			; clear out filelist
	filenum =																			; clear total valid files
	
/*

	Loop, Files, % filepath "\*" , F													; read only files in patDir filepath
	{
		name := A_LoopFileName
		if (name~="i)(\~\$|Thumbs.db)") {												; exclude ~$ temp and thumbs.db files
			continue
		}
		pdoc := (name~="i)(?<!CXR)(PCC|note)?.*\.(doc|pdf)") ? filepath "\" name : ""	; match "*PCC|note*.doc*" (exclude CXR), pdoc is complete filepath to doc, else ""
		filelist .= (name) ? name "|" : ""												; if exists, append name to listbox "filelist"
		filenum ++																		; increment filenum (total files added)
		fileNmax := (StrLen(name)>fileNmax) ? StrLen(name) : fileNmax					; Increase max filename length
	}
	
	patLBw := (fileNmax>32) ? (fileNmax-32)*12+360 : 360								; listbox width has min 360px, adds 12px for each char over 32		*** could probably consolidate this ***
	
	if !(filelist) {																	; empty filelist string
		MsgBox No files
		Gui, main:Show																	; redisplay main GUI
		return
	}
	
	gXmlPt := gXml.selectSingleNode("/root/id[@name='" patName "']")					; gXml node for PATIENT NAME
	patMRN := gXmlPt.getAttribute("mrn")												; MRN from gXmlPt node
	
	Gui, PatL:Default
	Gui, Destroy
	Gui, Font, s16
	Gui, Add, ListBox, % "r" filenum " section w" patLBw " vPatFile gPatFileGet", % filelist
	Gui, Font, s12
	Gui, Add, Button, wP Disabled vplMRNbut, % patMRN
	Gui, Add, Button, wP gPatFileGet , Open all files...
	Gui, Font, s8
	Gui, Show, w800 AutoSize, % "[Guac] Patient: " PatName
	
	Gosub PatConsole																	; launch PatConsole for patient clock, "Close All", "Open file", etc.
	SetTimer, PatCxTimer, 500															; start clock for PatCxTimer

	if (patMRN) {																		; still have MRN but done
		return																			; finish
	}
	
;	TODO: This could be an IF/ELSE clause
;	TODO: the plMRNbut + checkChip() could be a final common section
	IfExist %doc%																		; no known MRN but doc exists
	{
		GuiControl, , plMRNbut, Scanning...												; change plMRNbut button to indicate scanning
		ptmp := parsePatDoc(pdoc)														; populate pdoc obj as array of document section text blocks
		gXmlPt.setAttribute("mrn",ptmp.MRN)												; add found MRN to gXML
		gXml.save("guac.xml")															; save the changes to gXML
		gosub PatDir																	; redraw entire patDir GUI
	}
	return
	*/
}

PatLGuiClose() {
	/*
	SetTimer, PatCxTimer, Off															; cancel PatCxTimer
	Gui, PatCx:Destroy																	; destroy PatCx GUI
	
	Progress, 100, Progress, Closing files, % patName
	Loop, Files, % filepath "\*" , F													; Loop through files in pat directory "filepath"
	{
		tmpNm := A_LoopFileName
		tmpExt := A_LoopFileExt
		StringReplace , tmpNm, tmpNm, .%tmpExt%											; convert tmpNm without ext
		WinKill, %tmpNm%																; close it
	}
	
	if (PatLCons := WinExist("ahk_class NUIDialog ahk_exe WINWORD.EXE")) {
		ControlSend,, {n}, ahk_id %PatLCons%
	}
	if (PatLCons := WinExist("Acrobat","close all tabs")) {
		ControlSend,, {t}, ahk_id %PatLCons%
	}
	WinClose, % patName " ahk_exe explorer.exe"
	
	Gui, PatL:Destroy																	; destroy PatList GUI
	if (isPresenter) {																	; update Takt time for Presenter only
		PatTime -= A_Now, Seconds														; time diff for time patient data opened
		gXml.setAtt("/root/id[@name='" patName "']",{dur:-PatTime})						; update gXML with new total dur
		gXml.save("guac.xml")															; save gXML
	}
	Progress, Off
	gosub MainGUI																		; all patient GUI's closed, reopen main GUI
	*/
}

	
;#endregion

;#region == FORMATTING =====================================================================================
readIni(section) {
/*	Reads a set of variables

	[section]					==	 		var1 := res1, var2 := res2
	var1=res1
	var2=res2
	
	[array]						==			array := ["ccc","bbb","aaa"]
	=ccc
	=bbb
	=aaa
	
	[objet]						==	 		objet := {aaa:10,bbb:27,ccc:31}
	aaa:10
	bbb:27
	ccc:31
*/
	global
	local x, i, key, val, k, v
		, i_res
		, i_type := []
		, i_lines := []
		, iniFile := ".\files\guac.ini"
	i_type.var := i_type.obj := i_type.arr := false

	x:=IniRead(iniFile,section)
	loop parse x, "`n", "`r"
	{
		i := A_LoopField
		if (i~="(?<!`")[=]") 															; find = not preceded by "
		{
			if (i ~= "^=") {															; starts with "=" is an array list
				i_type.arr := true
				i_res := Array()
			} else {																	; "aaa=123" is a var declaration
				i_type.var := true
			}
		} 
		else																			; does not contain a quoted =
		{
			if (i~="(?<!`")[:]") {														; find : not preceded by " is an object
				i_type.obj := true
				i_res := Map()
		} else {																		; contains neither = nor : can be an array list
				i_type.arr := true
				i_res := Array()
			}
		}
	}
	if ((i_type.obj) + (i_type.arr) + (i_type.var)) > 1 {								; too many types, return error
		return error
	}
	Loop parse x, "`n","`r"																; now loop through lines
	{
		i := A_LoopField
		if (i_type.var) {
			key := strX(i,"",1,0,"=",1,1)
			val := trim(strX(i,"=",1,1,"",1,0),'`"')
			k := &key
			v := &val
			%k% := %v%
		}
		if (i_type.obj) {
			key := trim(strX(i,"",1,0,":",1,1),'`"')
			val := trim(strX(i,":",1,1,"",0),'`"')
			i_res[key] := val
		}
		if (i_type.arr) {
			i := RegExReplace(i,"^=")													; remove preceding =
			i_res.push(trim(i,'`"'))
		}
	}
	return i_res
}

ParseDate(x) {
	mo := ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
	moStr := "Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec"
	dSep := "[ \-\._/]"
	date := {yyyy:"",mmm:"",mm:"",dd:"",date:""}
	time := {hr:"",min:"",sec:"",days:"",ampm:"",time:""}

	x := RegExReplace(x,"[,\(\)]")

	if (x~="\d{4}.\d{2}.\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z") {
		x := RegExReplace(x,"[TZ]","|")
	}
	if (x~="\d{4}.\d{2}.\d{2}T\d{2,}") {
		x := RegExReplace(x,"T","|")
	}

	if RegExMatch(x,"i)(\d{1,2})" dSep "(" moStr ")" dSep "(\d{4}|\d{2})",&d) {			; 03-Jan-2015
		date.dd := zdigit(d[1])
		date.mmm := d[2]
		date.mm := zdigit(objhasvalue(mo,d[2]))
		date.yyyy := d[3]
		date.date := trim(d[0])
	}
	else if RegExMatch(x,"\b(\d{4})[\-\.](\d{2})[\-\.](\d{2})\b",&d) {					; 2015-01-03
		date.yyyy := d[1]
		date.mm := zdigit(d[2])
		date.mmm := mo[d[2]]
		date.dd := zdigit(d[3])
		date.date := trim(d[0])
	}
	else if RegExMatch(x,"i)(" moStr "|\d{1,2})" dSep "(\d{1,2})" dSep "(\d{4}|\d{2})",&d) {	; Jan-03-2015, 01-03-2015
		date.dd := zdigit(d[2])
		date.mmm := objhasvalue(mo,d[1]) 
			? d[1]
			: mo[d[1]]
		date.mm := objhasvalue(mo,d[1])
			? zdigit(objhasvalue(mo,d[1]))
			: zdigit(d[1])
		date.yyyy := (d[3]~="\d{4}")
			? d[3]
			: (d[3]>50)
				? "19" d[3]
				: "20" d[3]
		date.date := trim(d[0])
	}
	else if RegExMatch(x,"i)(" moStr ")\s+(\d{1,2}),?\s+(\d{4})",&d) {					; Dec 21, 2018
		date.mmm := d[1]
		date.mm := zdigit(objhasvalue(mo,d[1]))
		date.dd := zdigit(d[2])
		date.yyyy := d[3]
		date.date := trim(d[0])
	}
	else if RegExMatch(x,"\b(19\d{2}|20\d{2})(\d{2})(\d{2})((\d{2})(\d{2})(\d{2})?)?\b",&d)  {	; 20150103174307 or 20150103
		date.yyyy := d[1]
		date.mm := d[2]
		date.mmm := mo[d[2]]
		date.dd := d[3]
		if (d[1]) {
			date.date := d[1] "-" d[2] "-" d[3]
		}
		
		time.hr := d[5]
		time.min := d[6]
		time.sec := d[7]
		if (d[5]) {
			time.time := d[5] ":" d[6] . strQ(d[7],":###")
		}
	}

	if RegExMatch(x,"i)(\d+):(\d{2})(:\d{2})?(:\d{2})?(.*)?(AM|PM)?",&t) {				; 17:42 PM
		hasDays := (t[4]) ? true : false 											; 4 nums has days
		time.days := (hasDays) ? t[1] : ""
		time.hr := trim(t[1+hasDays])
		time.min := trim(t[2+hasDays]," :")
		time.sec := trim(t[3+hasDays]," :")
		if (time.min>59) {
			time.hr := floor(time.min/60)
			time.min := zDigit(Mod(time.min,60))
		}
		if (time.hr>23) {
			time.days := floor(time.hr/24)
			time.hr := zDigit(Mod(time.hr,24))
			DHM:=true
		}
		time.ampm := trim(t[5])
		time.time := trim(t[0])
	}

	return {yyyy:date.yyyy, mm:date.mm, mmm:date.mmm, dd:date.dd, date:date.date
			, YMD:date.yyyy date.mm date.dd
			, YMDHMS:date.yyyy date.mm date.dd zDigit(time.hr) zDigit(time.min) zDigit(time.sec)
			, MDY:date.mm "/" date.dd "/" date.yyyy
			, MMDD:date.mm "/" date.dd 
			, hrmin:zdigit(time.hr) ":" zdigit(time.min)
			, days:zdigit(time.days)
			, hr:zdigit(time.hr), min:zdigit(time.min), sec:zdigit(time.sec)
			, ampm:time.ampm, time:time.time
			, DHM:zdigit(time.days) ":" zdigit(time.hr) ":" zdigit(time.min) " (DD:HH:MM)" 
			, DT:date.mm "/" date.dd "/" date.yyyy " at " zdigit(time.hr) ":" zdigit(time.min) ":" zdigit(time.sec) }
}

zDigit(x) {
; Returns 2 digit number with leading 0
	return SubStr("00" x, -2)
}

strQ(var1,txt,null:="") {
/*	Print Query - Returns text based on presence of var
	var1	= var to query
	txt		= text to return with ### on spot to insert var1 if present
	null	= text to return if var1="", defaults to ""
*/
	return (var1="") ? null : RegExReplace(txt,"###",var1)
}

ObjHasValue(aObj, aValue, rx:="") {
	for key, val in aObj
		if (rx="RX") {																	; argument 3 is "RX" 
			if (aValue="") {															; null aValue in "RX" is error
				return false
			}
			if (val ~= aValue) {														; val=text, aValue=RX
				return key
			}
			if (aValue ~= val) {														; aValue=text, val=RX
				return key
			}
		} else {
			if (val = aValue) {															; otherwise just string match
				return key
			}
		}
	return false																		; fails match, return err
}

;#endregion

; ============ INCLUDES =================
#Include xml2.ahk
#Include strx2.ahk
#Include choicebox.ahk
; #Include Class_LV_Colors.ahk
; #Include sift3.ahk
