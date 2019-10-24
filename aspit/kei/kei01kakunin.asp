<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>

<!-- ﾌｫｰﾑﾃﾞｰﾀｸﾘｱ -->
<!-- #include file="./EB004FormClear.inc" -->
<!-- #include file="./BizFunc.inc" -->
<!-- #include file="./InitProc.inc" -->
<!-- #include file="./EBSSIFormSaveChangeHTML.inc" -->

<%
'-------------------------------------------------------------------------------
' タイトル  ：内容確認（掲示板）
' ファイル名：KEI01Kakunin.asp
' 処理内容  ：内容確認画面を表示する
' 備考      ： 
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>
<%
	'%CUSTOMIZE 2(2)%↓
	IchiranLineColor1 = "#ffe4b5"			'一覧行の背景色(偶数行)
	IchiranLineColor2 = "#fafad2"		'一覧行の背景色(奇数行)
	MyAppSubID = "KEI"	'ｺﾝﾃﾝﾂID

%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">
<!-- %CUSTOMIZE 1(1)% --><title><%= Session("LinkType") %></title>
<script LANGUAGE="JavaScript">
// ボタンをdisable、enable化
var daburi=false;
function formSubmit()
{
	if (daburi)
	{
		alert("送信済みです");
		return false;
	}
	else
	{
		daburi=true;
//		document.forms[0].submit();
		return true;
	}
}
</script>
</head>
<body style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0">
	<tr><td><img src="../Image/header/ALL-KN.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<tr><td>&nbsp;</td></tr>
	<tr><td align="left">
	<table width="750" border="0" cellspacing="0" cellpadding="0">
		<tr>
		<td width="15%" align="center">
		<form action="<%= Application("portal") %>" method="post" id="form1" name="form1">
		<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" WIDTH="85" HEIGHT="27">
		</form>
		</td>
		<td width="85%"></td>
		</tr>
	</table>
	</td></tr>


	<form action="<%= Application(MyAppSubID & "KakuninAfterURL") %>" method="post" onsubmit="return formSubmit();">
	<!-- %CUSTOMIZE 2(1)①% -->
	<tr><td>
	<table width="100%">
		<tr><td><center>
		<input type="image" src="../Image/button/kakiko.gif" name="Send" border="0" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% -->
		<input type="image" src="../Image/button/modoru.gif" name="Return" border="0" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)②% -->
		</td></tr>
	</table>
	</td></tr>

	<tr><td><center>
	<table border="0" cellpadding="3" cellspacing="1" width="600">
<%

	on error resume next

	'----------
	' 初期設定
	'----------
	Text_Cnt = 1						' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ
	TextArea_Cnt = 1					' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
	CheckBox_Cnt = 1					' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
	RadioBtn_Cnt = 1					' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
	DropDown_Cnt = 1					' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
	ListBox_Cnt = 1						' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
	UpLoad_Cnt = 1						' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ

	wTableItem = ""
	wTableValue = ""
	wKugiriItem = ""
	wKugiriValue = ""

	' ﾌﾗｸﾞの設定
	Session("NumFlag") = "OK"			' 数値ﾁｪｯｸﾌﾗｸﾞ
	Session("DateFlag") = "OK"			' 日付ﾁｪｯｸﾌﾗｸﾞ
	Session("HisuuFlag") = "OK"			' 必須入力ﾁｪｯｸﾌﾗｸﾞ
	Session("MaxLenFlag") = "OK"		' 最大文字数ﾁｪｯｸﾌﾗｸﾞ(ﾃｷｽﾄｴﾘｱ)
	Session("AreaFlag") = "OK"		    ' 範囲ﾁｪｯｸﾌﾗｸﾞ
    Session("Upload1") = "OK"           ' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
    Session("HisuuDateFlag") = "OK"
    Session("KeikaDate") = "OK"

	Session("ErrItemLen") = ""			' ｴﾗｰ項目(最大文字数ﾁｪｯｸ用)
	Session("ErrItemDate") = ""         ' ｴﾗｰ項目(日付ﾁｪｯｸ用)
	Session("ErrItemArea") = ""         ' ｴﾗｰ項目(範囲ﾁｪｯｸ用)
	Session("ErrArea") = ""             ' ｴﾗｰ項目(範囲ﾁｪｯｸ用)範囲
	Session("ErrHisuu") = ""			' ｴﾗｰ項目(必須入力項目)

	' 金額項目型名定義
	TypeMony= "money"
	TypeSmallMony= "smallmoney"
	TypeBit= "bit"

    Set objNTFile = Server.CreateObject("IBFT.NTFile")
    'ﾌｫｰﾑのﾃﾞｰﾀをｾｯﾄ
    objNTFile.FormName = "text1"
    Session("Text1") = objNTFile.GetFormData

	objNTFile.FormName = "dropdown1"
	Session("dropdown1") = objNTFile.GetFormData

    '*** 日付セット ***
    objNTFile.FormName = "KigenNen"
	Session("KigenNen") =objNTFile.GetFormData
    objNTFile.FormName = "KigenTuki"
	Session("KigenTuki") =objNTFile.GetFormData        
    objNTFile.FormName = "KigenHi"
	Session("KigenHi") =objNTFile.GetFormData
	Session("Text2") =Session("KigenNen") & "/" & Session("Kigentuki") & "/" & Session("KigenHi")
		    
    objNTFile.FormName = "textarea1"
    Session("Textarea1") = objNTFile.GetFormData
    objNTFile.FormName = "text3"
    Session("Text3") = objNTFile.GetFormData
    objNTFile.FormName = "radiobtn1"
    Session("radiobtn1") = objNTFile.GetFormData
    
	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
    objNTFile.Path = Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName")
    objNTFile.FolderName = "."

	objNTFile.FormName = "uploadFile1"
	strFile = objNTFile.GetFileName
	If strFile <> "" Then
		strTemp = Mid(strFile, InstrRev(strFile, "\"))
		If strTemp = strFile Then
			strFile = strTemp
		Else
			strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
		End If
		
		if (strFile = session("file2")) then
			session("Upload1") = "NG"
			Response.Redirect(Application(Session("ENQID") & "EnqueteURL"))	
		else
			objNTFile.Upload
			session("file1") = strFile
		end if 
	end if

	'-----------------
	' ｱﾝｹｰﾄ内容の表示
	'-----------------
	wKey = Session("Enqueteobj").Keys
	wItem = Session("Enqueteobj").Items
	for i = 0 to Session("Enqueteobj").count - 1
		' 縞模様設定
		if i Mod 2 = 0 then %>
			<tr bgcolor="<%= IchiranLineColor1 %>"><%
		else %>
			<tr bgcolor="<%= IchiranLineColor2 %>"><%
		end if

		Moji_Cnt = 0
		if wKey(i) = "G" & CheckBox_Cnt then
			'===========
			' ﾁｪｯｸﾎﾞｯｸｽ
			'===========
			ItemName = wItem(i)
			ItemValue = ""
			wKugiri = ""
			wCheckBox = Session("checkbox" & CheckBox_Cnt)
			Kanma = ","
			wMoji = trim(funDivide(wCheckBox,Kanma))

			'--------------
			' 必須入力ﾁｪｯｸ
			'--------------

			' ﾁｪｯｸﾎﾞｯｸｽｸﾞﾙｰﾌﾟ取得
			for j = 1 to Application(MyAppSubID & "ItemN")
				if Application(MyAppSubID & "Group" & j) = ItemName then
					ChkFlag = false
					do while wMoji <> ""
						if cstr(wMoji) = cstr(j) then
							Moji_Cnt = Moji_Cnt + 1
							Session("Group" & CheckBox_Cnt & Moji_Cnt) = wMoji

							ItemValue = ItemValue & wKugiri & Application(MyAppSubID & "ItemName" & wMoji)
							wKugiri = ","
							ChkFlag = true
							exit do
						end if
						wMoji = trim(funDivide(wCheckBox,Kanma))
					loop

					' ﾃﾞｰﾀﾍﾞｰｽ格納用のﾃｰﾌﾞﾙ項目
					wTableItem = wTableItem & wKugiriItem & Application(MyAppSubID & "ItemID" & j)
					wKugiriItem = ","

					' ﾃﾞｰﾀﾍﾞｰｽ格納用の値
					if ChkFlag then
						wTableValue = wTableValue & wKugiriValue & "'1'"
					else
						wTableValue = wTableValue & wKugiriValue & "'0'"
						Moji_Cnt = Moji_Cnt + 1
						Session("Group" & CheckBox_Cnt & Moji_Cnt) = ""
					end if
					wKugiriValue = ","
				end if
				wCheckBox = Session("checkbox" & CheckBox_Cnt)
				Kanma = ","
				wMoji = trim(funDivide(wCheckBox,Kanma))
			next

			CheckBox_Cnt = CheckBox_Cnt + 1

		else
			select case Application(MyAppSubID & "HTML" & wKey(i))
				'================
				' ﾃｷｽﾄﾎﾞｯｸｽ(1行)
				'================
				case "Textbox"
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					ItemValue = Session("text" & Text_Cnt)
					wItemValue = ChangeForDB(ItemValue)
					'----------------
					' 最大文字数ﾁｪｯｸ
					'----------------
					Set objStringCheck = Server.CreateObject("StringCheck.EBComStringCheck")
					ObjStringCheck.chkString = ReturnFromHTML(ItemValue)
					chkByte = ObjStringCheck.chkByte

					if chkByte > cint(Application(MyAppSubID & "ItemLength" & wKey(i))) then
						if Session("ErrItemLen") = "" then
							Session("ErrItemLen") = Session("ErrItemLen") & ItemName
						else
							Session("ErrItemLen") = Session("ErrItemLen") & ", " & ItemName
						end if
						Session("MaxLenFlag") = "NG"
					end if

					set ojbStringCheck = nothing
					
					'----------
					' 数値ﾁｪｯｸ
					'----------
					if Application(MyAppSubID & "ItemType" & wKey(i)) = "numeric" then
						if isNumeric(ItemValue) = false and ItemValue <> "" then
							Session("NumFlag") = "NG"
							Session("ErrItemDate") = ItemName
						end if
					end if
					
					'----------
					' 日付ﾁｪｯｸ
					'----------
					if Application(MyAppSubID & "ItemType" & wKey(i)) = "datetime" then
						if ItemValue = "//" then
							Session("HisuuDateFlag") = "NG"
						end if
						
						if isdate(ItemValue) = false and ItemValue <> "" then
							Session("DateFlag") = "NG"
							Session("ErrItemDate") = ItemName
						else
							' 日付ﾁｪｯｸOKの時(日付型に変換)
							wItemValue = cdate(ItemValue)

							set objFormat = Server.CreateObject("EBCheck.EBComFormat")
							objFormat.Value = wItemValue
							objFormat.VarType = VarType(wItemValue)
							objFormat.FormatJoken = "YYYY/MM/DD HH:NN"

							wItemValue = objFormat.FormatChange
							
							today = date
							if today > Cdate(wItemValue) then
								Session("KeikaDate") = "NG"
							end if
						end if
					end if

					'----------
					' 範囲ﾁｪｯｸ
					'----------
					if ItemValue = "" then
					else
						if isnumeric(ItemValue) then
							if (cdbl(ItemValue) >= cdbl(Application(MyAppSubID & "LenMin" & wKey(i))) ) AND _
								(cdbl(ItemValue) <= cdbl(Application(MyAppSubID & "LenMax" & wKey(i))) ) then
							else
								Session("AreaFlag") = "NG"
								Session("ErrItemArea") = ItemName
								Session("ErrArea") = Application(MyAppSubID & "LenMin" & wKey(i)) & "～" & Application(MyAppSubID & "LenMax" & wKey(i))
							end if
						end if
					end if

					Text_Cnt = Text_Cnt + 1

				'==================
				' ﾃｷｽﾄﾎﾞｯｸｽ(複数行)
				'==================
				case "TextArea"
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					wTextAreaValue = Session("textarea" & TextArea_Cnt)
					wItemValue = ChangeForDB(wTextAreaValue)

					ItemValue = ""
					'wMoji = trim(funDivide(wTextAreaValue,chr(13)))
					'do while wMoji <> ""
					'	ItemValue = ItemValue & wMoji & "<BR>"
					'	wMoji = trim(funDivide(wTextAreaValue,chr(13)))
					'loop
					if LenB(wTextAreaValue) > 0 then
						ItemValue = Replace(wItemValue,Chr(13),"<BR>")
					end if

					'----------------
					' 最大文字数ﾁｪｯｸ
					'----------------
					Set objStringCheck = Server.CreateObject("StringCheck.EBComStringCheck")
					ObjStringCheck.chkString = ReturnFromHTML(ItemValue)
					chkByte = ObjStringCheck.chkByte

					if chkByte > cint(Application(MyAppSubID & "ItemLength" & wKey(i))) then
						if Session("ErrItemLen") = "" then
							Session("ErrItemLen") = Session("ErrItemLen") & ItemName
						else
							Session("ErrItemLen") = Session("ErrItemLen") & ", " & ItemName
						end if
						Session("MaxLenFlag") = "NG"
					end if

					set ojbStringCheck = nothing

					TextArea_Cnt = TextArea_Cnt + 1

				'==========
				' ﾗｼﾞｵﾎﾞﾀﾝ
				'==========
				case "RadioButton"
				    
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					ItemValue = Session("Radiobtnobj" & RadioBtn_Cnt).Item(Session("radiobtn" & RadioBtn_Cnt))
					wItemValue = Session("radiobtn" & RadioBtn_Cnt)
 
                    if session("radiobtn1") = "0" then
                       ItemValue = "許可する"
                    else 
                       ItemValue = "許可しない"
                    end if
					RadioBtn_Cnt = RadioBtn_Cnt + 1

				'=================
				' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ
				'=================
				case "Dropdown"
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					
					ItemValue = Session("Dropdownobj" & DropDown_Cnt).Item(Session("dropdown" & DropDown_Cnt))
					wItemValue = Session("dropdown" & DropDown_Cnt)
					if ItemValue = "" then
						ItemValue = "全企業"
					end if					
					DropDown_Cnt = DropDown_Cnt + 1

				'==========
				' ﾘｽﾄﾎﾞｯｸｽ
				'==========
				case "Listbox"
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					ItemValue = Session("Listboxobj" & ListBox_Cnt).Item(Session("listbox" & ListBox_Cnt))
					wItemValue = Session("listbox" & ListBox_Cnt)

					ListBox_Cnt = ListBox_Cnt + 1

				'==========
				' ｱｯﾌﾟﾛｰﾄﾞ
				'==========
				case "UpLoad"
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					ItemValue = Session("upload" & UpLoad_Cnt)
					wItemValue = ItemValue

					UpLoad_Cnt = UpLoad_Cnt + 1
			end select

			'--------------
			' 必須入力ﾁｪｯｸ
			'--------------
			if Application(MyAppSubID & "Hisuu" & wKey(i)) = 1 or _
			   Application(MyAppSubID & "Hisuu" & wKey(i)) = 2 then
				if ItemValue = ""  then
					if Session("ErrHisuu") = "" then
						Session("ErrHisuu") = Session("ErrHisuu") & ItemName
					else
						Session("ErrHisuu") = Session("ErrHisuu") & ", " & ItemName
					end if
					Session("HisuuFlag") = "NG"
				end if
			end if

			if i = 1 and ItemValue = "//" then
				if Session("ErrHisuu") = "" then
					Session("ErrHisuu") = Session("ErrHisuu") & ItemName
				else
					Session("ErrHisuu") = Session("ErrHisuu") & ", " & ItemName
				end if
				Session("HisuuFlag") = "NG"
			end if
			
			' Bit型入力チェック
			if trim(Application(MyAppSubID & "TypeName" & wKey(i))) = TypeBit then
				if wItemValue = "" then
					wItemValue = 0
				end if
			end if

			if wItemValue <> "" then
				' ﾃﾞｰﾀﾍﾞｰｽ格納用のﾃｰﾌﾞﾙ項目
				wTableItem = wTableItem & wKugiriItem & Application(MyAppSubID & "ItemID" & wKey(i))
				wKugiriItem = ","

				' ﾃﾞｰﾀﾍﾞｰｽ格納用の値
				if trim(Application(MyAppSubID & "TypeName" & wKey(i))) = TypeMony or _
				   trim(Application(MyAppSubID & "TypeName" & wKey(i))) = TypeSmallMony or _
				   trim(Application(MyAppSubID & "TypeName" & wKey(i))) = "numeric"   then
					' 金額項目は数値としてセットする
					wTableValue = wTableValue & wKugiriValue & wItemValue
				else
					wTableValue = wTableValue & wKugiriValue & "'" & wItemValue & "'"
				end if
				wKugiriValue = ","
			end if

		end if %>

		<td width="20%" id="ichiran" NOWRAP valign="top"><%= ItemName %></td><%
		if ItemValue <> "" then %>
			<td width="80%" id="ichiran"><%

			' 画像ﾌｧｲﾙが存在するとき
			if Application(MyAppSubID & "Image" & wKey(i)) <> "" then
				'**
				Set objfs = CreateObject("Scripting.FileSystemObject")
				Kakuchoushi = objfs.GetExtensionName( ItemValue )
				set objfs = nothing
					if (kakuchoushi = "gif") or (kakuchoushi = "bmp") or (kakuchoushi = "jpg") or (kakuchoushi = "jpeg") then
					%>
					<%= ItemValue %><br><img src="<%= Application(MyAppSubID & "ImageDataPath") & "/" & ItemValue %>" alt="<%= ItemValue %>">
					<%
					else
					%>
					<a href="<%= Application(MyAppSubID & "ImageDataPath") & "/" & ItemValue %>" alt="<%= ItemValue %>" id="ichiran"><%= ItemValue %></a>
					<%
					end if
				'**
			else %>
				<%= ItemValue %>
			<%
			end if %>
			</td><%
		else %>
			<td>　</td><%
		end if %>
		</tr><%
	next

	if i Mod 2 = 0 then %>
		<tr bgcolor="<%= IchiranLineColor1 %>"><%
	else %>
		<tr bgcolor="<%= IchiranLineColor2 %>"><%
	end if %>
	<td id="ichiran" NOWRAP valign="top">添付ファイル</td><td id="ichiran"><%= session("file1") %></td></tr>

<%
	' ｱｯﾌﾟﾛｰﾄﾞﾎﾞﾀﾝがｸﾘｯｸされた時
	Session("ClickBtn") = ""
	for i = 1 to Session("UpLoad_Cnt")
		'%CUSTOMIZE upload 3(1)①↓%
		if Request.Form("UpLoadBtn" & i & ".X") <> "" then
			Session("ClickBtn") = i
		end if
	next

	if Session("ClickBtn") <> "" then
		Session("HisuuFlag") = "OK"
		Session("DateFlag") = "OK"
		Session("MaxLenFlag") = "OK"
		Session("AreaFlag") = "OK"

		' ｱｯﾌﾟﾛｰﾄﾞ画面へ移動
		Response.Redirect(Application(MyAppSubID & "UpLoadURL"))
	end if

	' ｴﾗｰﾁｪｯｸ(必須、日付、最大文字数)
	if Session("HisuuFlag") = "NG" or _
	   Session("DateFlag") = "NG" or _
	   Session("MaxLenFlag") = "NG" or _
	   Session("AreaFlag") = "NG" or _
	   Session("NumFlag") = "NG" or _
	   Session("HisuuDateFlag") = "NG" or _
	   Session("KeikaDate") = "NG" then
	    ' ｱﾝｹｰﾄ入力画面へ移動
		Response.Redirect(Application(MyAppSubID & "EnqueteURL"))
	end if

	'-------------
	' sql文の作成
	'-------------
	for i = 1 to Application(MyAppSubID & "ItemN")
		' ｼｽﾃﾑ日付の登録
		if Application(MyAppSubID & "Sysdate" & i) = "1" then
			' ﾃﾞｰﾀﾍﾞｰｽ格納用のﾃｰﾌﾞﾙ項目
			wTableItem = wTableItem & wKugiriItem & Application(MyAppSubID & "ItemID" & i)

			' ﾃﾞｰﾀﾍﾞｰｽ格納用の値
			wValue = now
			set objFormat = Server.CreateObject("EBCheck.EBComFormat")
			objFormat.Value = wValue
			objFormat.VarType = VarType(wValue)
			objFormat.FormatJoken = "YYYY年MM月DD日 HH時NN分"

			ValueChange = ""
			ValueChange = objFormat.FormatChange

			wTableValue = wTableValue & wKugiriValue & "'" & ValueChange & "'"
		end if
	next
    
	Session("sql_insert") = "insert into " & Application(MyAppSubID & "TableID") & _
						    "(" & wTableItem & ") values (" & wTableValue & ")"
	Session("wTableItem") = "企業CD,店舗CD,投稿者名称,掲示板種類," & wTableItem & ",ﾌｧｲﾙ名1K,ﾕｰｻﾞID"
	Session("wTableValue") = Session("ComCD") & "," & Session("BrcCD") & ",'" & Session("Toukousha") & "'," & Session("BbsType") & "," & wTableValue & ",'" & Session("File1") & "','" & Session("LogonID") & "'"
	if wTableValue = "" then
		Session("sql_insert") = ""
	end if

%>
	</table>
	<br>
	</td></tr>

	<tr><td>
	<table width="100%">
		<tr><td><center>
		<input type="image" src="../Image/button/kakiko.gif" name="Send" border="0" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% -->
		<input type="image" src="../Image/button/modoru.gif" name="Return" border="0" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)②% -->
		</td></tr>
	</table>
	</td></tr>

	<!-- %CUSTOMIZE 2(1)②% -->
	</form>
</table>

</body>
</html>
<%
'================
' 文字列抽出処理
'================
function funDivide(Moji,Kugiri)
	Pos = instr(Moji,Kugiri)
	if Pos <> 0 then
		funDivide = left(Moji, Pos -1)
		Moji = right(Moji, len(Moji) - Pos)
	else
		funDivide = Moji
		Moji = ""
	end if
end function
%>
<%
'================
' ｶﾝﾏ削除処理
'================
function funDeleteKanma(Moji)
	strlen = len(Moji)
	
	if instr(Moji,".") > 0 then
		strFirst = left(Moji,instr(Moji,".") - 1)
		strLast = right(Moji,strlen - instr(Moji,"."))
	else
		strFirst = Moji
		strLast = ""					
	end if

	strFirstLen = len(strFirst) 
	strDelkanma = ""
	
	for delkanma = 1 to strFirstLen
		strChar = mid(strFirst,delkanma,1)
		if strChar <> "," then
			strDelkanma = strDelkanma & strChar
		end if
	next
					
	if strLast <> "" then
		strDelkanma = strDelkanma & "."
	end if
					
	funDeleteKanma = strDelkanma & strLast

end function
%>

