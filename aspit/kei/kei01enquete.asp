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

	MyAppSubDir = "KEI"   ' ﾃﾞｨﾚｸﾄﾘ名
	MyContentID = "KEI"          ' ｺﾝﾃﾝﾂID
	MyAppSubID = "KEI"           ' ｻﾌﾞID


	'変数宣言
	Dim iIdx
	dim Init_Text_Cnt			' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ
	dim Init_TextArea_Cnt		' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
	dim Init_DropDown_Cnt		' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_CheckBox_Cnt		' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_RadioBtn_Cnt		' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
	dim Init_ListBox_Cnt		' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
	dim Init_UpLoad_Cnt			' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ

	' ｳｨｻﾞｰﾄﾞにて置き換えられる
	EnqueteTitle = "掲示板投稿画面"				'%CUSTOMIZE 1(2)%
	EnqueteSubTitle = ""		'%CUSTOMIZE 1(3)%

    if Request.QueryString("StartFlg") = "true" then
		'---------------------------------
		' TempFile内のﾌｧｲﾙをすべて削除する
		'---------------------------------
		Set objfs = CreateObject("Scripting.FileSystemObject")
		objfs.DeleteFile Server.MapPath("/Aspit") & "\Tmpfile\" & session("TempFolderName") & "\" & "*.*"
		set objfs = nothing

		'---------------------------------
		' セッション変数の内容を初期化
		'---------------------------------
	' ｴﾗｰの初期化
	' ﾌﾗｸﾞの設定
		Session("DateFlag") = "OK"			' 日付ﾁｪｯｸﾌﾗｸﾞ
		Session("HisuuFlag") = "OK"			' 必須入力ﾁｪｯｸﾌﾗｸﾞ
		Session("MaxLenFlag") = "OK"		' 最大文字数ﾁｪｯｸﾌﾗｸﾞ(ﾃｷｽﾄｴﾘｱ)
		Session("AreaFlag") = "OK"		    ' 範囲ﾁｪｯｸﾌﾗｸﾞ
		Session("NumericFlag") = "OK"
		Session("HisuuDateFlag") = "OK"		'日付入力ﾁｪｯｸﾌﾗｸﾞ
		Session("KeikaDate") = "OK"			'経過ﾁｪｯｸﾌﾗｸﾞ
		
		Session("KigenNen") = ""
		Session("KigenTuki") = ""
		Session("KigenHi") = ""

		session("Upload1") = "OK"

		session("file1") = ""

	end if
	
    '*** 処理内容の取得 ***    
    strCommand = Trim(Request.QueryString("command"))	

	if Request.Form("deleteBack1") = "true"  then
		'---------------------------------
		' セッション変数の内容を初期化
		'---------------------------------
		Session("DateFlag") = "OK"			' 日付ﾁｪｯｸﾌﾗｸﾞ
		Session("HisuuFlag") = "OK"			' 必須入力ﾁｪｯｸﾌﾗｸﾞ
		Session("MaxLenFlag") = "OK"		' 最大文字数ﾁｪｯｸﾌﾗｸﾞ(ﾃｷｽﾄｴﾘｱ)
		Session("AreaFlag") = "OK"		    ' 範囲ﾁｪｯｸﾌﾗｸﾞ
		Session("NumericFlag") = "OK"
		Session("HisuuDateFlag") = "OK"		'日付入力ﾁｪｯｸﾌﾗｸﾞ
		Session("KeikaDate") = "OK"			'経過ﾁｪｯｸﾌﾗｸﾞ
		session("Upload1") = "OK"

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
		<!-- #include file="./EB004FormClear.inc" -->
		<!-- #include file="./UserSet.inc" --><%
		Session("Text3") = EmailAddress
		Session("dropdown1") = ""
	end if

	' 初期値設定フラグが０（未設定）の場合、初期値設定を行なう
	if Session("InitFlg") = 0 then
		Session("InitFlg") = 1
		' 初期設定
		Init_Text_Cnt = 1			' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(1行)項目ｶｳﾝﾀ 
		Init_TextArea_Cnt = 1		' ﾃｷｽﾄﾌｨｰﾙﾄﾞ(複数行)項目ｶｳﾝﾀ
		Init_DropDown_Cnt = 1		' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
		Init_CheckBox_Cnt = 1		' ﾁｪｯｸﾎﾞｯｸｽ項目ｶｳﾝﾀ
		Init_RadioBtn_Cnt = 1		' ﾗｼﾞｵﾎﾞﾀﾝ項目ｶｳﾝﾀ
		Init_ListBox_Cnt = 1		' ﾘｽﾄﾎﾞｯｸｽ項目ｶｳﾝﾀ
		Init_UpLoad_Cnt = 1			' ｱｯﾌﾟﾛｰﾄﾞ項目ｶｳﾝﾀ

		for iIdx = 1 to Application(MyAppSubID & "ItemN")
			select case Application(MyAppSubID & "HTML" & iIdx)
				'================
				' ﾃｷｽﾄﾎﾞｯｸｽ(1行)
				'================
				case "Textbox"
				    if iIdx <> 5 then
					Session("text" & Init_Text_Cnt) = Application(MyAppSubID & "InitValue" & iIdx)
					Init_Text_Cnt = Init_Text_Cnt + 1
                    end if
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

	' ｴﾗｰﾒｯｾｰｼﾞIDｾｯﾄ
	ErrDBConnection = "E02001"			' DBｱｸｾｽｴﾗｰ

	' ﾃﾞｨｸｼｮﾅﾘｵﾌﾞｼﾞｪｸﾄの生成(項目の並びを格納)
	set Session("Enqueteobj") = CreateObject("Scripting.Dictionary")

%>

<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">
<!-- %CUSTOMIZE 1(1)% --><title><%= Session("LinkType") %></title>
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
						alert(wErrItemLen + "に入力された文字数は規定値を超えています。")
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
		// 入力チェック
		if (text1.value != "" || textarea1.value != "" ) {

			if (confirm('投稿を中止してよろしいですか？')) {
				inputflag = 1;
			}
		} else {
			inputflag = 1;
		}
		
		if (inputflag == 1) {

			action = "../KEI/KEIIchiran.asp";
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
        action = "KEI01Delete.asp?TempFolder=delete1";
		action += "&command=delete&target=" + strTarget;
		submit();
    }

    return true;
}

-->
</script>
</head>
<body style="margin:0px;" onload="datecheck('<%= Session("DateFlag") %>','<%= Session("HisuuFlag") %>','<%= Session("ErrItemDate") %>','<%= Session("MaxLenFlag") %>','<%= Session("ErrItemLen") %>','<%= Session("AreaFlag") %>','<%= Session("ErrItemArea") %>','<%= Session("ErrArea") %>','<%= Session("HisuuDateFlag") %>','<%= Session("KeikaDate") %>')">

<table cellspacing="0" cellpadding="0" border="0">
<% if Session("LinkType") = "本部からのお知らせ" then %>
<tr><td><img src="../Image/header/KEI-HO-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "外食企業様からの問い合わせ" then %>
<tr><td><img src="../Image/header/KEI-GA-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "取引先様への問い合わせ" then %>
<tr><td><img src="../Image/header/KEI-TO-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "取引先様からのお知らせ" then %>
<tr><td><img src="../Image/header/OSI-TO-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "外食企業様へのお知らせ" then %>
<tr><td><img src="../Image/header/OSI-GA-T.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% end if %>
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

Session("Toukousha") = Session("ComName") & "　" & Session("BrcName")

%>

<p align="center"><font color="#993366">投稿者&nbsp;&nbsp;<%= Session("Toukousha") %> 　 <%= nowValue %></font></p>

</td></tr>

<tr><td><center>
<form name="mainForm" enctype="multipart/form-data" action="<%= Application(MyAppID & "KakuninURL") %>" method="post">
<br>
<table><tr>
<td><input type="image" src="../Image/button/kakunin.gif" name="Send" value="内容確認" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)①% --></td>
<td><input type="image" src="../Image/button/Back.gif" name="Return" value="戻る" onclick="return doRegist1()" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)③% --></td>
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

<% if (Session("LinkType") = "取引先様への問い合わせ") or (Session("LinkType") = "外食企業様へのお知らせ") then
   IDX = 2 %>
<table width="650"><tr>
<!-- #include file= "./KEI01dropdown1.cnt" -->
</tr></table><br>

<% end if %>
<% IDX = 3 %>
<table width="650">
<tr>
<!-- #include file= "./KEI01Textbox2.cnt" -->
</tr>
</table><br>

<% IDX = 4 %>
<table width="650"><tr>
<!-- #include file= "./KEI01TextArea3.cnt" -->
</tr></table><br>

<table width="650">
<tr><td NOWRAP width="12%" align="right" valign="top">
<img src="../Image/midashi/file.gif" WIDTH="73" HEIGHT="17">&nbsp;&nbsp;</td>
<td width="8%"><input type="submit" value="削除" onClick="return doDelete1()" id="submit1" name="submit1">&nbsp;&nbsp;</td><td width="40%" align="left">
<input type="file" name="uploadFile1" size="30"></td>
<td width="40%" align="center"><b><%= session("file1") %></b>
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
<td><input type="image" src="../Image/button/Back.gif" name="Return" value="戻る" onclick="return doRegist1()" WIDTH="85" HEIGHT="27"><!-- %CUSTOMIZE 3(1)③% --></td>
</tr></table>

</form>
</center>
</td></tr>
</table>

</body>
</html>
