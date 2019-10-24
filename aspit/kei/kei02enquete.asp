<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>

<!-- #include file="./Adovbs.inc" -->
<!-- #include file="./InitProc.inc" -->

<%
'-------------------------------------------------------------------------------
' タイトル  ：投稿（掲示板）
' ファイル名：KEI01Enquete.asp
' 処理内容  ：投稿画面を表示する
' 備考      ： 
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>

<%
	on error resume next
     MyAppSubID = "KEI"	'ｺﾝﾃﾝﾂID
	' ｳｨｻﾞｰﾄﾞにて置き換えられる
	EnqueteTitle = "掲示板"				'%CUSTOMIZE 1(2)%
	EnqueteSubTitle = ""		'%CUSTOMIZE 1(3)%
    Session("ENQID") = "KEI"
    
	'変数宣言
	Dim iIdx
	dim Init_Text_Cnt			' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ 
	dim Init_TextArea_Cnt		' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
	dim Init_DropDown_Cnt		' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_CheckBox_Cnt		' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_RadioBtn_Cnt		' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
	dim Init_ListBox_Cnt		' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_UpLoad_Cnt			' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ

	if Request.QueryString("StartFlg") = "true" then
		'---------------------------------
		' セッション変数の内容を初期化
		'---------------------------------
		Session("MaxLenFlag") = "OK"		' 最大文字数ﾁｪｯｸﾌﾗｸﾞ(ﾃｷｽﾄｴﾘｱ)
		Session("DateFlag") = "OK"			' 日付ﾁｪｯｸﾌﾗｸﾞ
		Session("HisuuFlag") = "OK"			' 必須入力ﾁｪｯｸﾌﾗｸﾞ
		Session("AreaFlag") = "OK"		    ' 範囲ﾁｪｯｸﾌﾗｸﾞ
		Session("NumericFlag") = "OK"
		Session("HisuuDateFlag") = "OK"		'日付入力ﾁｪｯｸﾌﾗｸﾞ
		Session("KeikaDate") = "OK"			'経過ﾁｪｯｸﾌﾗｸﾞ
		
		Session("KigenNen") = ""
		Session("KigenTuki") = ""
		Session("KigenHi") = ""

		session("Upload1") = "OK"
	end if

    '*** 処理内容の取得 ***    
    strCommand = Trim(Request.QueryString("command"))

	if Request.Form("deleteBack1") = "true" or Request.Form("deleteBack2") = "true" then
		'---------------------------------
		' セッション変数の内容を初期化
		'---------------------------------
		session("Ko1ModoruFlag") = ""
		Session("MaxLenFlag") = "OK"
		Session("DateFlag") = "OK"
		Session("HisuuFlag") = "OK"
		Session("NumericFlag") = "OK"
		Session("HisuuDateFlag") = "OK"		'日付入力ﾁｪｯｸﾌﾗｸﾞ
		Session("KeikaDate") = "OK"			'経過ﾁｪｯｸﾌﾗｸﾞ
		Session("Upload1") = "OK"

	end if
	
	if (Session("MaxLenFlag") = "NG") or (Session("DateFlag") = "NG") or (Session("HisuuFlag") = "NG") or (Session("NumericFlag") = "NG") then
	else				
		If  strCommand = "REFRESH" Then
			'---------------------------------
			' Request.Form("KEI")にて内容を再セット
			'---------------------------------			
			session("text1") = Trim( Request.Form("text1"))
	        session("text2") = Trim( Request.Form("text2"))
	        session("text3") = Trim( Request.Form("text3"))

			Session("KigenNen") = Trim( Request.Form("KigenNen"))
			Session("KigenTuki") = Trim( Request.Form("KigenTuki"))
			Session("KigenHi") = Trim( Request.Form("KigenHi"))

			session("textarea1") = Trim( Request.Form("textarea1"))
			session("dropdown1") = Request.Form("dropdown1")
			session("radiobtn1") = Request.Form("radiobtn1")
			
			if Request.Form("deleteBack1") = "true" then
				session("file1") = ""
			end if

		end if
	end if
	
	' IDの取得
	if Request.QueryString("ENQID") <> "" then
		Session("ENQID") = Request.QueryString("ENQID") %>

		<!-- ﾌｫｰﾑﾃﾞｰﾀｸﾘｱ -->
		<!-- #include file="./EB004FormClear.inc" --><%

	end if

	' 初期設定
	Session("Text_Cnt") = 0				' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ
	Session("TextArea_Cnt") = 0			' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
	Session("DropDown_Cnt") = 0			' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
	Session("CheckBox_Cnt") = 0			' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
	Session("RadioBtn_Cnt") = 0			' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
	Session("ListBox_Cnt") = 0			' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
	Session("UpLoad_Cnt") = 0			' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ
	
	' ｴﾗｰﾒｯｾｰｼﾞIDｾｯﾄ
	ErrDBConnection = "E004001"			' DBｱｸｾｽｴﾗｰ

	' ﾃｰﾌﾞﾙ名設定(候補登録ﾃｰﾌﾞﾙ)
	TableNameE = "EB004Kouho"
	TableNameU = Application("MyAppID") & "_Kouho"

	' ﾃﾞｨｸｼｮﾅﾘｵﾌﾞｼﾞｪｸﾄの生成(項目の並びを格納)
	set Session("Enqueteobj") = CreateObject("Scripting.Dictionary")
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">
<title><%= Session("LinkType") %></title>
<!-- %CUSTOMIZE 1(1)% -->
<script LANGUAGE="JavaScript" SRC="./EBJS.js">
</script> 
<script LANGUAGE="JavaScript">
<!--
// 必須入力ﾁｪｯｸ、日付ﾁｪｯｸ
function datecheck(wDate,wHisuu,wErrItemDate,wMaxlen,wErrItemLen,wArea,wErrItemArea,wErrArea,wHisuuDateFlag,wKeikaDate) {
	if (wHisuu == 'NG') {
		alert("必須入力項目が入力されていません。")
	} else {
		if (wHisuuDateFlag == 'NG') {
			alert("回答期限を指定してください。")
		} else {	
			if (wDate == 'NG') {
				alert("回答期限を正しく指定してください。")
			} else {	
				if (wKeikaDate == 'NG') {
					alert("回答期限が過ぎています。")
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
}

function doRegist1( )
{
	var inputflag;
	var nIndex;
	var uploadflag;

	inputflag = 0;	
    with (window.document.mainForm)
    {
		if (confirm('修正を中止してよろしいですか？')) {
			action = "./KEIShosai.asp";
			encoding = "application/x-www-form-urlencoded";
			method = "post";
			submit();
			return true;

		} else {
			return false;
		}
	}
}

// 添付ファイル削除処理
function doDelete1() {

    with (window.document.mainForm) {

        // 削除ASPに飛ぶ
        if (window.document.mainForm.file1_name.value == "") {
			alert("削除するファイルがありません。");
			return false;
        } else {
			strTarget = "delete1";
        }

		name = "mainForm"
        action = "KEI02Delete.asp?TempFolder=delete1";
		action += "&command=delete&target=" + strTarget;
//		submit();
    }
    return true;
}

-->
</script>
</head>
<body style="margin:0px;" onload="datecheck('<%= Session("DateFlag") %>','<%= Session("HisuuFlag") %>','<%= Session("ErrItemDate") %>','<%= Session("MaxLenFlag") %>','<%= Session("ErrItemLen") %>','<%= Session("AreaFlag") %>','<%= Session("ErrItemArea") %>','<%= Session("ErrArea") %>','<%= Session("HisuuDateFlag") %>','<%= Session("KeikaDate") %>')">

<table cellspacing="0" cellpadding="0" border="0">
<% if Session("LinkType") = "本部からのお知らせ" then %>
<tr><td align="left" valign="top"><img src="../Image/header/KEI-HO-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "外食企業様からの問い合わせ" then %>
<tr><td align="left" valign="top"><img src="../Image/header/KEI-GA-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "取引先様への問い合わせ" then %>
<tr><td align="left" valign="top"><img src="../Image/header/KEI-TO-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "取引先様からのお知らせ" then %>
<tr><td align="left" valign="top"><img src="../Image/header/OSI-TO-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "外食企業様へのお知らせ" then %>
<tr><td align="left" valign="top"><img src="../Image/header/OSI-GA-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% end if %>
<tr><td>&nbsp;</td></tr>
<tr>
  <td align="left">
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
<tr><td align="right">

<%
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

<p align="center"><font color="#993366">投稿者&nbsp;&nbsp;<%= Session("Toukousha") %> 　 <%= nowValue %></font></p>

</td></tr>

<tr><td><center>
<form name="mainForm" enctype="multipart/form-data" action="<%= Application(Session("ENQID") & "SKakuninURL") %>" method="post">
<br>
<table><tr>
<td><input type="image" src="../Image/button/kakunin.gif" name="Send" value="内容確認" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% --></td>
<td><input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" onclick="return doRegist1()" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)②% --></td>
</tr></table>
<br>

<!-- ｳｨｻﾞｰﾄﾞにて作成される -->
<!-- %CUSTOMIZE 2(1)% -->
<div align="center">
<table><tr><td align="left">
<% IDX = 1 %>
<table width="650"><tr>
<!-- #include file= "./KEI01Textbox1.cnt" -->
</tr></table><br>

<% if ((Session("ComType") = 1 or Session("ComType") = 3) and Session("LinkType") = "取引先様への問い合わせ") or ((Session("ComType") = 1 or Session("ComType") = 2) and Session("LinkType") = "外食企業様へのお知らせ") then
   IDX = 2 %>
<table width="650"><tr>
<!-- #include file= "./KEI01dropdown1.cnt" -->
</tr></table><br>
<% end if %>

<% IDX = 3 %>
<table width="650"><tr>
<!-- #include file= "./KEI01Textbox2.cnt" -->
</tr></table><br>

<% IDX = 4 %>
<table width="650"><tr>
<!-- #include file= "./KEI01TextArea3.cnt" -->
</tr></table><br>

<table width="650">
<tr><td NOWRAP width="12%" align="right" valign="top">
<img src="../Image/midashi/file.gif" WIDTH="73" HEIGHT="17">&nbsp;&nbsp;</td>
<td width="8%"><input type="submit" value="削除" onClick="return doDelete1()" id="submit1" name="submit1">&nbsp;&nbsp;</td><td width="40%" align="left">
<input type="file" name="uploadFile1" size="30"></td>
<td width="40%" align="left"><b><%= session("file1") %></b>
<input type="hidden" name="file1_name" value="<%= session("file1") %>">
</td></tr>

</table>
<br>
<% IDX = 5 %>
<table width="650"><tr>
<!-- #include file= "./KEI01Textbox4.cnt" -->
</tr></table><br>

<% IDX = 6 %>
<table width="650"><tr>
<!-- #include file= "./KEI01radiobutton5.cnt" -->
</tr></table><br>

</td></tr>
</table>

<table><tr>
<td><input type="image" src="../Image/button/kakunin.gif" name="Send" value="内容確認" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% --></td>
<td><input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" onclick="return doRegist1()" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)②% --></td>
</tr></table>
</form>
</center>
</td></tr>
</table>

</body>
</html>
