<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>

<!-- ﾌｫｰﾑﾃﾞｰﾀｸﾘｱ -->
<!-- #include file="./EB004FormClear.inc" -->
<!-- #include file="./BizFunc.inc" -->
<!-- #include file="./InitProc.inc" -->
<!-- #include file="./EBSSIFormSaveChangeHTML.inc" -->

<%
	'%CUSTOMIZE 2(2)%↓
'	IchiranLineColor1 = "LightCyan"			'一覧行の背景色(偶数行)
'	IchiranLineColor2 = "PowderBlue"		'一覧行の背景色(奇数行)
	MyAppSubID = MyAppID & "01"	'ｺﾝﾃﾝﾂID
    IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
	IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
	IchiranMojiColor = "#000000"					'一覧行の文字色
	
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta NAME="GENERATOR" Content="UNISYS Bizaction 3.0">
<link REL="stylesheet" TYPE="text/css" HREF="../enquete.css">
<!-- %CUSTOMIZE 1(1)% --><title>会員情報</title>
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
	<table cellspacing="0" cellpadding="0" border="0" width="750">
		<tr><td>
			<img src="../Image/header/ALL-KN.gif" WIDTH="776" HEIGHT="55">
		</td></tr>
		<tr><td width="100%">&nbsp;</td></tr>
		<tr><td>
			<table width="750" border="0" cellspacing="0" cellpadding="0">
				<tr><td width="15%" align="center">
					<form action="<%= Application("portal") %>" method="post">
					<input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
					</form>
				</td>
				<td width="85%">&nbsp;</td>
				</tr>
			</table>
		</td></tr>

		<tr><td align="center">
		<form action="<%= Application(MyAppID & "KakuninAfterURL") %>" method="post" onsubmit="return formSubmit();" name="form1">
		<table width="100%">
			<tr>
			<td align="right" width="50%">
				<input type="image" src="../Image/button/kakiko.gif" name="Send" value="書きこむ" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% -->
			</td>
			<td align="left" width="50%">
				<input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)②% -->
			</td>
			</tr>
		</table>
		<!-- %CUSTOMIZE 2(1)①% -->
		<table border="0" cellpadding="3" cellspacing="1">
		<%
'	on error resume next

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
	Hidden_Cnt = 1						' 非表示項目ｶｳﾝﾀ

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

	Session("ErrItemLen") = ""			' ｴﾗｰ項目(最大文字数ﾁｪｯｸ用)
	Session("ErrItemDate") = ""         ' ｴﾗｰ項目(日付ﾁｪｯｸ用)
	Session("ErrItemArea") = ""         ' ｴﾗｰ項目(範囲ﾁｪｯｸ用)
	Session("ErrArea") = ""             ' ｴﾗｰ項目(範囲ﾁｪｯｸ用)範囲
	Session("ErrHisuu") = ""			' ｴﾗｰ項目(必須入力項目)

	' 金額項目型名定義
	TypeMony= "money"
	TypeSmallMony= "smallmoney"
	TypeBit= "bit"


	' 取り消すﾎﾞﾀﾝがｸﾘｯｸされた時
	'%CUSTOMIZE enq 3(1)②↓%
	if Request.Form("Cansel.X") <> "" then%>

		<!-- ﾌｫｰﾑﾃﾞｰﾀｸﾘｱ -->
		<!-- #include file="./EB004FormClear.inc" --><%

		' ｱﾝｹｰﾄ入力画面へ移動
		Response.Redirect(Application(MyAppID & "EnqueteURL") & "?InitFlg=True")

	' ﾒﾆｭｰへ戻るﾎﾞﾀﾝがｸﾘｯｸされた時
	'%CUSTOMIZE enq 3(1)③↓%
	elseif Request.Form("Cansel.X") <> "" then

		' ﾒﾆｭｰ画面へ移動
		Response.Redirect(Application(MyAppID & "StartURL"))
	end if

	'-----------------
	' ｱﾝｹｰﾄ内容の表示
	'-----------------
	wKey = Session("Enqueteobj").Keys
	wItem = Session("Enqueteobj").Items
	wColor = IchiranLineColor2
	for i = 0 to Session("Enqueteobj").count - 2
		' 縞模様設定
		' -- 非表示の場合は設定しない --
		if Application(MyAppSubID & "HTML" & wKey(i)) <> "Hidden" then
			%>
			<tr bgcolor="<%= wColor %>">
			<%
			if wColor = IchiranLineColor2 then
				wColor = IchiranLineColor1
			else
				wColor = IchiranLineColor2
			end if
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
			for j = 1 to Application(MyAppID & "ItemN")
				if Application(MyAppID & "Group" & j) = ItemName then
					ChkFlag = false
					do while wMoji <> ""
						if cstr(wMoji) = cstr(j) then
							Moji_Cnt = Moji_Cnt + 1
							Session("Group" & CheckBox_Cnt & Moji_Cnt) = wMoji

							ItemValue = ItemValue & wKugiri & Application(MyAppID & "ItemName" & wMoji)
							wKugiri = ","
							ChkFlag = true
							exit do
						end if
						wMoji = trim(funDivide(wCheckBox,Kanma))
					loop

					' ﾃﾞｰﾀﾍﾞｰｽ格納用のﾃｰﾌﾞﾙ項目
					wTableItem = wTableItem & wKugiriItem & Application(MyAppID & "ItemID" & j)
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
			select case Application(MyAppID & "HTML" & wKey(i))
				'================
				' ﾃｷｽﾄﾎﾞｯｸｽ(1行)
				'================
				case "Textbox"
					ItemName = Application(MyAppID & "ItemName" & wKey(i))
					ItemValue = Session("text" & Text_Cnt)
					wItemValue = ChangeForDB(ItemValue)

					'----------------
					' 最大文字数ﾁｪｯｸ
					'----------------
					Set objStringCheck = Server.CreateObject("StringCheck.EBComStringCheck")
					ObjStringCheck.chkString = ReturnFromHTML(ItemValue)
					chkByte = ObjStringCheck.chkByte

					if chkByte > cint(Application(MyAppID & "ItemLength" & wKey(i))) then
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
					if Application(MyAppID & "ItemType" & wKey(i)) = "numeric" then
						if isNumeric(ItemValue) = false and ItemValue <> "" then
							Session("NumFlag") = "NG"
							Session("ErrItemDate") = ItemName
						end if
					end if
					
					'----------
					' 日付ﾁｪｯｸ
					'----------
					if Application(MyAppID & "ItemType" & wKey(i)) = "datetime" then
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

						end if
					end if

					'----------
					' 範囲ﾁｪｯｸ
					'----------
				'	if ItemValue = "" then
				'	else
				'		if isnumeric(ItemValue) then
				'			if (cdbl(ItemValue) >= cdbl(Application(MyAppID & "LenMin" & wKey(i))) ) AND _
				'				(cdbl(ItemValue) <= cdbl(Application(MyAppID & "LenMax" & wKey(i))) ) then
				'			else
				'				Session("AreaFlag") = "NG"
				'				Session("ErrItemArea") = ItemName
				'				Session("ErrArea") = Application(MyAppID & "LenMin" & wKey(i)) & "～" & Application(MyAppID & "LenMax" & wKey(i))
				'			end if
				'		end if
				'	end if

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

					RadioBtn_Cnt = RadioBtn_Cnt + 1

				'=================
				' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ
				'=================
				case "Dropdown"
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					ItemValue = Session("Dropdownobj" & DropDown_Cnt).Item(Session("dropdown" & DropDown_Cnt))
					wItemValue = Session("dropdown" & DropDown_Cnt)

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

				'================
				' 非表示
				'================
				case "Hidden"
					ItemName = Application(MyAppSubID & "ItemName" & wKey(i))
					ItemValue = Session("Hidden" & Hidden_Cnt)
					wItemValue = ItemValue

					Hidden_Cnt = Hidden_Cnt + 1

			end select

			'--------------
			' 必須入力ﾁｪｯｸ
			'--------------
			if Application(MyAppID & "Hisuu" & wKey(i)) = 1 or _
			   Application(MyAppID & "Hisuu" & wKey(i)) = 2 then
				if ItemValue = "" then
					if Session("ErrHisuu") = "" then
						Session("ErrHisuu") = Session("ErrHisuu") & ItemName
					else
						Session("ErrHisuu") = Session("ErrHisuu") & ", " & ItemName
					end if
					Session("HisuuFlag") = "NG"
				end if
			end if

			' Bit型入力チェック
			if trim(Application(MyAppID & "TypeName" & wKey(i))) = TypeBit then
				if wItemValue = "" then
					wItemValue = 0
				end if
			end if

			if wItemValue <> "" then
				' ﾃﾞｰﾀﾍﾞｰｽ格納用のﾃｰﾌﾞﾙ項目
				wTableItem = wTableItem & wKugiriItem & Application(MyAppID & "ItemID" & wKey(i))
				wKugiriItem = ","

				' ﾃﾞｰﾀﾍﾞｰｽ格納用の値
				if trim(Application(MyAppID & "TypeName" & wKey(i))) = TypeMony or _
				   trim(Application(MyAppID & "TypeName" & wKey(i))) = TypeSmallMony then
					' 金額項目は数値としてセットする
					wTableValue = wTableValue & wKugiriValue & wItemValue
				else
					wTableValue = wTableValue & wKugiriValue & "'" & wItemValue & "'"
				end if
				wKugiriValue = ","
			end if

		end if

		'値の表示
		' -- 非表示以外を表示 --
		if Application(MyAppID & "HTML" & wKey(i)) <> "Hidden" then
			%>
			<td width="120" id="td"><%= ItemName %></td>
			<%
			if ItemValue <> "" then
				%>
				<td width="120" id="td">
				<%
				' 画像ﾌｧｲﾙが存在するとき 
				if Application(MyAppID & "Image" & wKey(i)) <> "" then
					'**
					Set objfs = CreateObject("Scripting.FileSystemObject")
					Kakuchoushi = objfs.GetExtensionName( ItemValue )
					set objfs = nothing
						if (kakuchoushi = "gif") or (kakuchoushi = "bmp") or (kakuchoushi = "jpg") or (kakuchoushi = "jpeg") then
						%>
						<%= ItemValue %><br><img src="<%= Application(MyAppID & "ImageDataPath") & "/" & ItemValue %>" alt="<%= ItemValue %>">
						<%
						else
						%>
						<a href="<%= Application(MyAppID & "ImageDataPath") & "/" & ItemValue %>" alt="<%= ItemValue %>" id="ichiran"><%= ItemValue %></a>
						<%
						end if
					'**
				else
					%>
					<%= ItemValue %>
					<%
				end if
				%></td><%
			else
				%><td>　</td><%
			end if
			%></tr><%
		end if

	next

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
		Response.Redirect(Application(MyAppID & "UpLoadURL"))
	end if

	' ｴﾗｰﾁｪｯｸ(必須、日付、最大文字数)
	if Session("HisuuFlag") = "NG" or _
	   Session("DateFlag") = "NG" or _
	   Session("MaxLenFlag") = "NG" or _
	   Session("AreaFlag") = "NG" or _
	   Session("NumFlag") = "NG" then

	    ' ｱﾝｹｰﾄ入力画面へ移動
		Response.Redirect(Application(MyAppID & "EnqueteURL"))
	end if

	'-------------
	' sql文の作成
	'-------------
	'自動更新項目部分の編集
	for i = 1 to Application(MyAppID & "ItemN")
		if Application(MyAppID & "AutoUpdate" & i) <> "" then
			' ﾃﾞｰﾀﾍﾞｰｽ格納用のﾃｰﾌﾞﾙ項目
			wTableItem = wTableItem & wKugiriItem & Application(MyAppID & "ItemID" & i)
			select case Application(MyAppID & "AutoUpdate" & i)
				' ｼｽﾃﾑ日付の登録
				case "Sysdate"
					wValue = now
					set objFormat = Server.CreateObject("EBCheck.EBComFormat")
					objFormat.Value = wValue
					objFormat.VarType = VarType(wValue)
					objFormat.FormatJoken = "YY/MM/DD HH:NN"

					wValue = ""
					wValue = objFormat.FormatChange
				' ログオンIDの登録
				case "LogonID"
					wValue = Session("LogonID")
				' 社員コードの登録
				case "EmployeeID"
					wValue = Session("EmployeeID")
				' 氏名の登録
				case "Name"
					wValue = Session("LastName_Kanji") & Session("FirstName_Kanji")
				' Ｅメールアドレスの登録
				case "EmailAddress"
					wValue = Session("EmailAddress")
				' 組織コードの登録
				case "OrganizationID"
					wValue = Session("OrganizationID")
				' 組織名の登録
				case "Organization"
					wValue = Session("Organization")
				' 役職コードの登録
				case "PositionID"
					wValue = Session("PositionID")
				' 職掌コードの登録
				case "GradeID"
					wValue = Session("GradeID")
			end select
		end if
	next

	wValue = now
	Session("sql_update") = "update M_ﾕｰｻﾞ set ﾊﾟｽﾜｰﾄﾞ = '" & Session("Text2") & "' "& _
							",更新日付 = " & "'" & wValue & "'" & " where 企業CD = " & Session("ComCD") & _
							" and 店舗CD = " & Session("BrcCD") & _
							" and ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	%>
	</table>

	<table width="100%">
		<tr><td>&nbsp;</tr></td>
		<tr>
			<td align="right" width="50%">
				<input type="image" src="../Image/button/kakiko.gif" name="Send" value="書きこむ" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% -->
			</td>
			<td align="left" width="50%">
				<input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)②% -->
			</td>
		</tr>
	</table>

<!-- %CUSTOMIZE 2(1)②% -->
	</form>
	</td></tr>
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
