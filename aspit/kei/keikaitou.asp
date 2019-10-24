<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' ?^?C?g??  ?F?n?????e?i?f?|?A?j
' ?t?@?C?????FKEIKaitou.asp
' ?????a?e  ?F?n?????e?a?E?d?\?|?・?e
' ?o?l      ?F 
' ???i??    ?FAll Rights Reserved. Copyright (C) 2001 ?u?{???j?V?X???R?i?D
'-------------------------------------------------------------------------------
%>

<!-- #include file="./InitProc.inc" -->
<!-- #include file="./Adovbs.inc" -->
<!-- #include file="./EBSSIFormSave.inc" -->

<!-- この行はＡＰ生成ウィザードで作成される -->

<%
	on error resume next
%>
<%
MyAppSubID = "KEI"
MyAppSubName = "掲示板"
Session("ENQID") = "KEI"
TitleStringFontColor = ""							'ﾍﾟｰｼﾞﾀｲﾄﾙ色
TitleStringFontSize = ""							'ﾍﾟｰｼﾞﾀｲﾄﾙｻｲｽﾞ
ShosaiTableBorder = "0"								'詳細表示<TABLE>（Border）
' %CUSTOMIZE 2(1)%
ShosaiTableAlign = "center"							'詳細表示<TABLE>（Align）
ShosaiTableCellpadding = "3"						'詳細表示<TABLE>（Cellpadding）
ChildTableStripe = "1"								'明細リスト<TABLE>（縞縞にする）
' %CUSTOMIZE 3(6)%
ChildTableStringAlign = "center"					'明細リスト<TABLE>（各セルの横位置）
' %CUSTOMIZE 3(4)%
ChildTableHeaderBackgroundColor= "PaleGoldenrod"	'明細リスト<TABLE>（列ﾀｲﾄﾙの背景色）
' %CUSTOMIZE 3(5)%
ChildTableStripeColor1 = "Tan"						'明細リスト<TABLE>（縞縞の色１）
ChildTableStripeColor2 = "PaleGoldenrod"			'明細リスト<TABLE>（縞縞の色２）

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">
<title><%= Session("LinkType") %></title>
<script LANGUAGE="JavaScript" SRC="./EBJS.js">
</script>
<script LANGUAGE="JavaScript">
<!--
// 必須入力ﾁｪｯｸ
function hisuucheck(myfm) {
	if (myfm.text1.value == "") {
		alert("回答タイトルが入力されていません。")
		return false
	}
	if (myfm.textarea1.value == "") {
		alert("回答内容が入力されていません。")
		return false
	}	
	return true
}

// 最大文字数ﾁｪｯｸ
function lengthcheck(wMaxlen,wErrItemLen) {
	if (wMaxlen == 'NG') {
		alert(wErrItemLen + "に入力された文字数は規定値を超えてます。")
	}
}

// 戻る処理
function Modoru(url){
    with (window.document.mainForm)
	{
		action = "../"+url;
        encoding = "application/x-www-form-urlencoded";
	    method = "post";
		submit();
    }
	return;		
}
-->
</script>


</head>
<body style="margin:0px;" onload="lengthcheck('<%= Session("KaitouFlag") %>','<%= Session("ErrItemLen") %>')">
<center>

<%
     ' 連番の取得
    wRenban = Request.QueryString("Renban")
	if Request.Form("deleteBack1") = "true" or Request.Form("deleteBack2") = "true" then
		wRenban = Request.Form("Renban")
	end if
	wKaitoushaMeishou = ""
	wKaitouTitle = ""
	wKaitouNaiyou = ""
	
	if Session("KaitouFlag") = "NG" then
        wRenban = Session("Renban")
    else
		' ﾌﾗｸﾞの初期化
		Session("KaitouFlag") = "OK"
		Session("ErrItemLen") = ""
		session("Upload1") = "OK"
		session("Upload2") = "OK"
		
	end if
	
	if wRenban <> "" then
	    wTitle = "掲示板　回答修正"
	else
	    wTitle = "掲示板　回答入力"	
	end if

%>
<!-- %CUSTOMIZE 1(1)% -->

<%
	on error resume next

	ErrDBConnection = "E001007"			'DBｱｸｾｽｴﾗｰ

	Session("AppSubID") = MyAppSubID

	'==============
	' 詳細一覧作成
	'==============
	%>
	<div align="left">
	
	<table cellspacing="0" cellpadding="0" border="0">
<%	if wRenban <> "" then
		if Session("LinkType") = "本部からのお知らせ" then %>
		<tr><td><img src="../Image/header/KEI-HO-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<%	elseif Session("LinkType") = "外食企業様からの問い合わせ" then %>
		<tr><td><img src="../Image/header/KEI-GA-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<%  elseif Session("LinkType") = "取引先様への問い合わせ" then %>
		<tr><td><img src="../Image/header/KEI-TO-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<% elseif Session("LinkType") = "取引先様からのお知らせ" Then %>
		<tr><td><img src="../Image/header/OSI-TO-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<% elseif Session("LinkType") = "外食企業様へのお知らせ" Then %>
		<tr><td><img src="../Image/header/OSI-GA-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<%  end if 
	    wTitle = "掲示板　回答修正"
	else 
		if Session("LinkType") = "本部からのお知らせ" then %>
		<tr><td><img src="../Image/header/KEI-HO-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<%	elseif Session("LinkType") = "外食企業様からの問い合わせ" then %>
		<tr><td><img src="../Image/header/KEI-GA-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<%  elseif Session("LinkType") = "取引先様への問い合わせ" then %>
		<tr><td><img src="../Image/header/KEI-TO-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<% elseif Session("LinkType") = "取引先様からのお知らせ" Then %>
		<tr><td><img src="../Image/header/OSI-TO-K.gif" WIDTH="776" HEIGHT="55"></td></tr>		
	<% elseif Session("LinkType") = "外食企業様へのお知らせ" Then %>
		<tr><td><img src="../Image/header/OSI-GA-K.gif" WIDTH="776" HEIGHT="55"></td></tr>
	<%  end if 
	    wTitle = "掲示板　回答入力"	
	end if %>
	<tr><td>&nbsp;</td></tr>
	<tr><td align="left">
     <table width="750" border="0" cellspacing="0" cellpadding="0">
       <tr>
         <td width="15%" align="center"> 
			<form action="<%= Application("portal") %>" method="post">
				<input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
			</form>
		 </td>
		 <td width="85%">
		 </td>		 
	   </tr>
	 </table>
	</td></tr>


<tr><td>
  <table border="0" align="left">
		<tr>
			<td align="right" width="110"><font color="#993366">投稿者&nbsp;</font></td>
			<% if Session("MyShosaiValue")(Session("conmailAddress")) = "" then %>
				<td width="400"><font color="#993366"><%= Session("MyShosaiValue")(Session("conToukoushaMeishou")) %></font></td>
			<% else %>
				<td width="400"><font color="#993366"><%= Session("MyShosaiValue")(Session("conToukoushaMeishou")) %><br>&lt;<a href="mailto:<%= Session("MyShosaiValue")(Session("conmailAddress")) %>"><%= Session("MyShosaiValue")(Session("conmailAddress")) %></a>&gt;</font></td>
			<% end if %>
			<td align="left" width="50"><font color="#993366">投稿日</font></td>
			<td width="190"><font color="#993366"><%= Session("MyShosaiValue")(Session("conToukoubi")) %></font></td>
		</tr>
	</table>
</td></tr>
<tr><td>
	<table width="750"><tr><td>
	<table border="0" align="left" cellpadding="2" width="100%">
			<tr>
				<td width="3%">&nbsp;</td>
				<td valign="top" align="left"></td>
				<td valign="middle" align="left"></td>
			</tr>
			<tr>
				<td width="3%">&nbsp;</td>
				<td valign="top" align="left" width="15%"><img src="../Image/midashi/title.gif" border="0" WIDTH="73" HEIGHT="17"></td>
				<td valign="middle" align="left" width="69%"><%= Session("MyShosaiValue")(Session("conTitle")) %></td><td width="13%"></td>
			</tr>
			<tr>
				<td width="3%">&nbsp;</td>
				<td valign="top" align="left"></td>
				<td valign="middle" align="left"></td>
			</tr>
			<tr>
				<td width="3%">&nbsp;</td>
				<td valign="top" align="left" width="15%"><img src="../Image/midashi/Kaitou-Kigen.gif" border="0" WIDTH="73" HEIGHT="17"></td>
				<td valign="middle" align="left" width="69%"><%= Session("MyShosaiValue")(Session("conKaitoukigen")) %></td><td width="13%"></td>
			</tr>
			<tr>
				<td width="3%">&nbsp;</td>
				<td valign="top" align="left"></td>
				<td valign="middle" align="left"></td>
			</tr>
			<tr>
				<td width="3%">&nbsp;</td>
				<td valign="top" align="left" width="15%"><img src="../Image/midashi/Naiyou.gif" border="0" WIDTH="73" HEIGHT="17"></td>
				<td valign="middle" align="left" width="69%"><%= Session("MyShosaiValue")(Session("conNaiyou")) %></td><td width="13%"></td>
			</tr>
	</table>
	</td></tr></table>
</td></tr>
<tr><td>
	<table width="750">
	<tr><td><hr></td></tr>
	<%

	'===============
	' 回答内容の取得
	'===============
	if wRenban <> "" then
		' SQL文作成
		sql = "select * from " & Application(MyAppSubID & "ChildDataTableName") & _
			  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'" & _
			  " and 連番 = '" & wRenban & "'"

		set rs = server.createobject("adodb.recordset")
		rs.open sql,Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly

		if err.Number <> 0 then
			rs.close
			set rs = nothing
			Session("ErrorID") = ErrDBConnection
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
		end if
		
		rs.movefirst
		if rs.eof then
			rs.close
			set rs = nothing
			Session("MessageFLG") = "UPD"
			Response.Redirect "../MessageCom.asp"
		else
			wKaitouTitle = rs.fields("ﾀｲﾄﾙ")
			wKaitouNaiyou = rs.fields("内容")
			rs.movenext
		end if

		rs.close
		set rs = nothing

		' 更新ﾌﾗｸﾞの設定（UPDATE）
		Session("updateflag") = true
		Session("Renban") = wRenban
		wKaitoushaMeishou = Request.QueryString("shimei")
	else

		' 更新ﾌﾗｸﾞの設定（INSERT）
		Session("updateflag") = false
		Session("Renban") = ""
		wKaitoushaMeishou = Session("ComName") & "　" & Session("BrcName")
	end if
	if Request.Form("deleteBack1") = "true" or Request.Form("deleteBack2") = "true" then
		wKaitoushaMeishou = Session("ComName") & "　" & Session("BrcName")
		wKaitouTitle = Request.Form("KaitouTitle")
		wKaitouNaiyou = Request.Form("KaitouNaiyou")
	end if
	if Session("KaitouFlag") = "NG" then
	    wKaitoushaMeishou = Session("ComName") & "　" & Session("BrcName")
		wKaitouTitle = Session("KaitouTitle")
		wKaitouNaiyou = Session("KaitouNaiyou")
	end if
	
%>
<% Session("KaitoushaMeishou") = wKaitoushaMeishou

' ﾌｫｰﾏｯﾄ変換(日付編集)
ima = now
set objFormat = Server.CreateObject("EBCheck.EBComFormat")
objFormat.Value = ima
objFormat.VarType = VarType(ima)
objFormat.FormatJoken = "YYYY年MM月DD日"

nowValue = ""
nowValue = objFormat.FormatChange
set objFormat = nothing

%>
<tr><td>
<form action="<%= Application(MyAppSubID & "KaitouAfterURL") %>" target method="post" enctype="multipart/form-data" name="mainForm">
<input type="hidden" name="Renban" value="<%= wRenban %>">
</td></tr>

<tr><td>
	<table align="center">
		<tr><td><center>
		<input type="image" src="../Image/button/kakiko.gif" name="Send" value="書き込む" onclick="return hisuucheck(this.form)" WIDTH="85" HEIGHT="27">
		<input type="image" src="../Image/button/modoru.gif" name="back" value="戻る" onclick="Modoru('<%= "./KEI/" & Application(MyAppSubID & "ShosaiURL")%>')" WIDTH="85" HEIGHT="27">
		</td></tr>
	</table>
</td></tr>

<tr><td width="750" border="0">
	<table>
	<tr><td colspan="5" align="center"><font Color="#993366">回答者　<%= Session("KaitoushaMeishou") %>　<%= nowValue %></font></td></tr>
	<tr><td>&nbsp;</td></tr>
	<tr>
	<td width="3%">&nbsp;</td>
	<td width="15%" align="left" valign="top"><img src="../Image/midashi/kaitou-title.gif" WIDTH="73" HEIGHT="17"></td>
	<td width="71%" align="left" colspan="2"><input type="text" name="text1" value="<%= wKaitouTitle %>" size="100"></td>
	<td width="11%" align="left" valign="top"><img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15"></td>
	</tr>
	<tr><td>&nbsp;</td></tr>
	<tr><td width="3%">&nbsp;</td>
	<td width="15%" align="left" valign="top"><img src="../Image/midashi/kaitou-naiyou.gif" WIDTH="73" HEIGHT="17"></td>
	<td width="71%" align="left" colspan="2"><textarea name="textarea1" rows="7" cols="70"><%= wKaitouNaiyou %></textarea></td>
	<td width="11%" align="left" valign="top"><img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15"></td>
	</tr>
	<tr><td>&nbsp;</td></tr>
	</table>
</td></tr>

<tr><td>
	<table align="center">
		<tr><td><center>
		<input type="image" src="../Image/button/kakiko.gif" name="Send" value="書き込む" onclick="return hisuucheck(this.form)" WIDTH="85" HEIGHT="27">
		<input type="image" src="../Image/button/modoru.gif" name="back" value="戻る" onclick="Modoru('<%= "./KEI/" & Application(MyAppSubID & "ShosaiURL")%>')" WIDTH="85" HEIGHT="27">
		</td></tr>
	</table>
</td></tr>

</form>
</td></tr>
</table>
</td></tr>
</table>

</body>
</html>

<%
'=========================
' 文字列抽出処理（改行ｺｰﾄﾞ）
'=========================
function funDivide(Moji)
	Pos = instr(Moji,chr(13))
	if Pos <> 0 then
		funDivide = left(Moji, Pos -1)
		Moji = right(Moji, len(Moji) - Pos)
	else
		funDivide = Moji
		Moji = ""
	end if	
end function
%>
