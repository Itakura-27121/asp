<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>

<!-- #include file="./Adovbs.inc" -->
<!-- #include file="./InitProc.inc" -->
<%
	conComCD = 1
	conBrcCD = 2
	conComName = 3
	conBrcName = 4
	conUserID = 5
	conPassword = 6
	conRiyousha = 7
	conEmail = 8
	conKousinbi = 9
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta NAME="GENERATOR" Content="UNISYS Bizaction 3.0">
<link REL="stylesheet" TYPE="text/css" HREF="../Ichiran.css">
<!-- %CUSTOMIZE 1(1)% --><title>会員情報</title>
<%
	on error resume next

	'変数宣言
	Dim iIdx
	dim Init_Text_Cnt			' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ
	dim Init_TextArea_Cnt		' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
	dim Init_DropDown_Cnt		' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_CheckBox_Cnt		' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_RadioBtn_Cnt		' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
	dim Init_ListBox_Cnt		' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_UpLoad_Cnt			' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ
	dim Init_Hidden_Cnt			' 非表示項目ｶｳﾝﾀ


	MyAppSubID = MyAppID & "01"	'ｺﾝﾃﾝﾂID

	Session("AppSubID") = MyAppID


	' ｳｨｻﾞｰﾄﾞにて置き換えられる
	EnqueteTitle = "会員情報"				'%CUSTOMIZE 1(2)%
	EnqueteSubTitle = ""		'%CUSTOMIZE 1(3)%

	' 初期値設定フラグがTrueの場合、初期値設定を行なう
	if Session("InitFlg") = 0 then

		Session("InitFlg") = 1%>
		<!-- ﾌｫｰﾑﾃﾞｰﾀｸﾘｱ -->
		<!-- #include file="./EB004FormClear.inc" --><%
		' 初期設定
		Init_Text_Cnt = 1			' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ
		Init_TextArea_Cnt = 1		' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
		Init_DropDown_Cnt = 1		' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
		Init_CheckBox_Cnt = 1		' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
		Init_RadioBtn_Cnt = 1		' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
		Init_ListBox_Cnt = 1		' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
		Init_UpLoad_Cnt = 1			' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ
		Init_Hidden_Cnt = 1			' 非表示項目ｶｳﾝﾀ

		for iIdx = 1 to Application(MyAppSubID & "ItemN")
			select case Application(MyAppSubID & "HTML" & iIdx)
				'================
				' ﾃｷｽﾄﾎﾞｯｸｽ(1行)
				'================
				case "Textbox"
					Session("text" & Init_Text_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_Text_Cnt = Init_Text_Cnt + 1

				'==================
				' ﾃｷｽﾄﾎﾞｯｸｽ(複数行)
				'==================
				case "TextArea"
					Session("textarea" & Init_TextArea_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_TextArea_Cnt = Init_TextArea_Cnt + 1

				'===========
				' ﾁｪｯｸﾎﾞｯｸｽ
				'===========
				case "CheckBox"
					if Init_CheckBoxGrp_Cnt = 0 then
						Init_CheckBoxGrp_Cnt = 1
						w_Grp_Cnt = Init_CheckBoxGrp_Cnt
						Session("CheckBoxTblCnt" & Init_CheckBoxGrp_Cnt) = 1
						Session("CheckBoxTbl" & Init_CheckBoxGrp_Cnt) = trim(Application(MyAppSubID & "Group" & iIdx))
					else
						iGrpFlg = 0
						for iIdx2 = 1 to Init_CheckBoxGrp_Cnt
							if Session("CheckBoxTbl" & iIdx2) = trim(Application(MyAppSubID & "Group" & iIdx)) then
								iGrpFlg = 1
								w_Grp_Cnt = iIdx2
								Session("CheckBoxTblCnt" & iIdx2) = Session("CheckBoxTblCnt" & iIdx2) + 1
								exit for
							end if
						next
						if iGrpFlg = 0 then
							Init_CheckBoxGrp_Cnt = Init_CheckBoxGrp_Cnt + 1
							w_Grp_Cnt = Init_CheckBoxGrp_Cnt
							Session("CheckBoxTblCnt" & Init_CheckBoxGrp_Cnt) = 1
							Session("CheckBoxTbl" & Init_CheckBoxGrp_Cnt) = trim(Application(MyAppSubID & "Group" & iIdx))
						end if
					end if
					if Application(MyAppSubID & "InitValue" & iIdx) = "1" then
						Session("Group" & w_Grp_Cnt & Session("CheckBoxTblCnt" & w_Grp_Cnt)) = iIdx
					end if

				'==========
				' ﾗｼﾞｵﾎﾞﾀﾝ
				'==========
				case "RadioButton"
					Session("radiobtn" & Init_RadioBtn_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_RadioBtn_Cnt = Init_RadioBtn_Cnt + 1

				'=================
				' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ
				'=================
				case "Dropdown"
					Session("dropdown" & Init_DropDown_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_DropDown_Cnt = Init_DropDown_Cnt + 1

				'==========
				' ﾘｽﾄﾎﾞｯｸｽ
				'==========
				case "Listbox"
					Session("listbox" & Init_ListBox_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_ListBox_Cnt = Init_ListBox_Cnt + 1

				'==========
				' ｱｯﾌﾟﾛｰﾄﾞ
				'==========
				case "UpLoad"
					Session("upload" & Init_UpLoad_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_UpLoad_Cnt = Init_UpLoad_Cnt + 1
				'================
				' 非表示
				'================
				case "Hidden"
					Session("Hidden" & Init_Hidden_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_Hidden_Cnt = Init_Hidden_Cnt + 1
			end select
		next
	end if

	' 初期設定
	Session("Text_Cnt") = 0				' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ
	Session("TextArea_Cnt") = 0			' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
	Session("DropDown_Cnt") = 0			' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
	Session("CheckBox_Cnt") = 0			' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
	Session("RadioBtn_Cnt") = 0			' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
	Session("ListBox_Cnt") = 0			' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
	Session("UpLoad_Cnt") = 0			' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ
	Session("Hidden_Cnt") = 0			' 非表示項目ｶｳﾝﾀ

	' ｴﾗｰﾒｯｾｰｼﾞIDｾｯﾄ
	ErrDBConnection = "E02001"			' DBｱｸｾｽｴﾗｰ

	' ﾃｰﾌﾞﾙ名設定(候補登録ﾃｰﾌﾞﾙ)
	TableNameE = "EB004Kouho"
	TableNameU = MyAppID & "_Kouho"

	' ﾃﾞｨｸｼｮﾅﾘｵﾌﾞｼﾞｪｸﾄの生成(項目の並びを格納)
	set Session("Enqueteobj") = CreateObject("Scripting.Dictionary")
%>
<script LANGUAGE="JavaScript" SRC="./EBJS.js">
</script>
<script LANGUAGE="JavaScript">
// 必須入力ﾁｪｯｸ、日付ﾁｪｯｸ
function datecheck(wDate,wHisuu,wNum,wErrItemDate,wMaxlen,wErrItemLen,wArea,wErrItemArea,wErrArea,wHisuuItem) {
	if (wHisuu == 'NG') {
//		alert("必須入力項目が入力されていません。")
		alert("必須入力項目の" + wHisuuItem + "が入力されていません。")
	} else {
		if (wNum == 'NG') {
			alert(wErrItemDate + "に入力された値は数値ではありません。")
		} else {
			if (wDate == 'NG') {
				alert(wErrItemDate + "に入力された値は日付ではありません。")
			} else {
				if (wMaxlen == 'NG') {
					alert(wErrItemLen + "に入力された文字数は規定値を超えてます。")
				} else {
					if (wArea == 'NG') {
						alert(wErrItemArea + "は" + wErrArea + "の範囲で入力してください。")
					}
				}
			}
		}
	}
}
function passcheck(dbpass) {
	with (window.document.form1) {
		moto = text2.value
		moto = new String(moto)
		len = moto.length
		result = moto.search(/[^0-9a-zA-Z]/)

		if (dbpass != text1.value) {
			alert("旧パスワードを正しく入力して下さい。")
			return false;
		} else {
			if (text2.value != text3.value) {
				alert("新パスワードが一致していません。")
				return false;
			} else {
				if (result >= 0) {
					alert("パスワードは半角英数6～8文字で入力して下さい。")
					return false;
				} else {
					if ((text2.value.length < 6) || (text2.value.length > 8)) {
						alert("パスワードは半角英数6～8文字で入力して下さい。")
						return false;
					}
				}	
			}
		}
	}
}
function Round(num){
    return Math.round(num);
}
function RoundDecimal(num,dec){
	var decval = Math.pow(10,dec)
    return Math.round(num * decval) / decval;
}

</script>
</head>
<body style="margin:0px;" onload="datecheck('<%= Session("DateFlag") %>','<%= Session("HisuuFlag") %>','<%= Session("ErrItemDate") %>','<%= Session("MaxLenFlag") %>','<%= Session("ErrItemLen") %>','<%= Session("AreaFlag") %>','<%= Session("ErrItemArea") %>','<%= Session("ErrArea") %>')">

<%

	'==============
	' 詳細一覧作成
	'==============
	Dim MyEnqueteItemN
	MyEnqueteItemN = cint(Application(MyAppID & "ItemN"))
	ReDim MyEnqueteLabel(MyEnqueteItemN)
	ReDim MyEnqueteValue(MyEnqueteItemN)

	sql = "select * from M_ﾕｰｻﾞ where 企業CD = " & Session("ComCD") & " and 店舗CD  = " & Session("BrcCD") & " AND ﾕｰｻﾞID='" & Session("LogonID") & "'"

'	sql = "select * from " & Application(MyAppSubID & "DataTableName") & _
'		  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("EnqueteItemKey") & "'"
'	sql = "select * from M_ﾕｰｻﾞ where 企業CD = 1 and 店舗CD = 1"
	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly

	'選択レコードが削除されている場合はエラー表示を行う
	if rs.eof then
		rs.close
		set rs = nothing
		Session("MessageFLG") = "UPD"
		Response.Redirect "../MessageCom.asp"
	end if
	
	if err.Number <> 0 then
		Session("ErrorNumber") = err.Number
		Session("ErrorDescription") = err.Description
		Session("ErrorSQL") = sql
		rs.close
		set rs = nothing
		Session("ErrorID") = ErrDBConnection
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if 

	for i = 1 to Application(MyAppID & "ItemN")
		ItemID = Application(MyAppID & "ItemID" & i)
		ItemValue = ""
		ItemValue = rs.fields(ItemID)
		if Application(MyAppID & "Format" & i) <> ""	then ' ﾌｫｰﾏｯﾄ変換（ｶﾝﾏ編集、日付編集）
			if Application(MyAppID & "ItemID" & i) = "更新日付" then
				ItemValue = Cdate(ItemValue)
			End if
			set objFormat = Server.CreateObject("EBCheck.EBComFormat")
			objFormat.Value = ItemValue
			objFormat.VarType = VarType(ItemValue)
			objFormat.FormatJoken = Application(MyAppID & "Format" & i)

			ValueChange = ""
			ValueChange = objFormat.FormatChange
			if ValueChange <> "" then
				ItemValue = ValueChange
			end if
		end if
				
		MyEnqueteLabel(i) = Application(MyAppID & "ItemName" & i)
		MyEnqueteValue(i) = ItemValue
		session("MyEnqueteLabel" & i) = MyEnqueteLabel(i)
		session("MyEnqueteValue" & i) = MyEnqueteValue(i)
	next

	Session("dbpass") = trim(Session("MyEnqueteValue" & conPassword)) 
	rs.close
	

%>

<table cellspacing="0" cellpadding="0" BORDER="0" width="750">
	<tr><td>
		<img src="../Image/header/PWD-S.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>		
	<tr><td>
		<table BORDER="0" width="750" cellspacing="0" cellpadding="0">
		<tr>
			<form action="<%= Application("portal") %>" method="post" name="form2">
			<td width="15%" align="center">
			<input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
			</td>
			</form>
		<td width="85%">&nbsp;
		</td></tr>
		</table>
	</td></tr>
	<tr><td>
		<table BORDER="0" width="100%">
			<tr><td align="right">
				<font color="#993366">
				最終更新日&nbsp;<%= Session("MyEnqueteValue" & conKousinbi) %>
				</font>
			</td></tr>
			<tr><td>&nbsp;</td></tr>
		</table>
	</td></tr>
	<tr><td align="center">
		<table BORDER="0" cellspacing="3" cellpadding="3" width="70%" align="center">
			<tr><td width="25%" align="right">
				<img src="../Image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17">
			</td><td width="75%">	
				( <%= Session("MyEnqueteValue" & conComCD) %> )
				<%= Session("MyEnqueteValue" & conComName) %>
			</td></tr>
			<% if session("ComType") <> 1 and session("ComType") <> 2 then %>
			<tr><td width="25%" align="right">
				<img src="../Image/midashi/tenpo.gif" WIDTH="73" HEIGHT="17">
			</td><td width="75%">	
				( <%= Session("MyEnqueteValue" & conBrcCD) %> )
				<%= Session("MyEnqueteValue" & conBrcName) %>
			</td></tr>
			<% end if %>
			<tr><td width="25%" align="right">
				<img src="../Image/midashi/kaiincd.gif" WIDTH="73" HEIGHT="17">
			</td><td width="75%">	
				<%= Session("MyEnqueteValue" & conUserID) %>
			</td></tr>
			<tr><td width="25%" align="right">
				<img src="../Image/midashi/E-mail.gif" WIDTH="73" HEIGHT="17">
			</td><td width="75%">	
				<%= Session("MyEnqueteValue" & conEmail) %>
			</td></tr>
		</table>
		<tr><td>
		<table BORDER="0" width="70%" align="center">
			<tr><td><hr></td></tr>
		</table>
		</td></tr>
	</td></tr>
	
	<tr><td>
		<table BORDER="0" width="70%" align="center">
			<tr><td align="center">
			<strong>新しいパスワードを設定することが出来ます。</strong>
			</td></tr>
		</table>
	</td></tr>
	<tr><td>&nbsp;</td></tr>
	<tr><td>
	<form action="<%= Application(MyAppID & "KakuninURL") %>" method="post" name="form1">
		<tr><td>
			<table BORDER="0" width="70%" align="center">
				<tr><td width="40%"></td>
				<td width="60%">
				<input type="image" src="../Image/button/kakunin.gif" name="Send" border="0" onclick="return passcheck('<%= Session("dbpass") %>')" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% -->
				</td></tr>
			</table>
		</td></tr>
		<tr><td>
			<table BORDER="0" align="center" width="70%">
				<tr><td align="center">
					<table BORDER="0" cellspacing="3" cellpadding="3" align="center"> 
						<tr>
							<td>
							<img src="../Image/midashi/password-old.gif" WIDTH="121" HEIGHT="17">
							</td>
							<td>	
							<% IDX = 6%>
							<!--#include file="./PWD01Textbox6.cnt"-->
							</td>
							<td>
							<img src="../Image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
							</td>
						</tr>
						<tr>
							<td>
							<img src="../Image/midashi/password-new1.gif" WIDTH="121" HEIGHT="17">
							</td>
							<td>
							<% IDX = 2%>
							<!--#include file="./PWD01Textbox2.cnt"-->
							</td>
							<td>
							<img src="../Image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
							</td>
						</tr>
						<tr>
							<td>
							<img src="../Image/midashi/password-new2.gif" WIDTH="121" HEIGHT="17">
							</td>
							<td>
							<% IDX = 4%>
							<!--#include file="./PWD01Textbox4.cnt"-->
							</td>
							<td>
							<img src="../Image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
							</td>
						</tr>
					</table>
				</td></tr>
				<tr><td align="center">
					<table BORDER="0" width="80%" align="center"> 
					<tr><td>＜注意＞</td></tr>
					<tr>
						<td>
						パスワードは<strong>半角英数6～8文字</strong>で入力して下さい。<br>
						数字（0 ～ 9）および大文字と小文字のアルファベット（A ～ Z および a ～ z）は使用できますが、<strong>スペース、記号は使用できません</strong>。<br>
						ほかのユーザーに推測されにくいパスワードにしてください。
						</td>
					</tr>
					</table>
				</td></tr>
			</table>
		</td></tr>
		<tr><td>&nbsp;</td></tr>
		<tr><td>
			<table BORDER="0" width="70%" align="center">
				<tr><td width="40%"></td>
				<td width="60%">
				<input type="image" src="../Image/button/kakunin.gif" name="Send" border="0" onclick="return passcheck('<%= Session("dbpass") %>')" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% -->
				</td></tr>
			</table>
		</td></tr>
	</form>	
	</td></tr>
</table>
</body>
</html>
