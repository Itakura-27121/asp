<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 確認画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)
	Dim	aplngShiiresakiCd	'ﾛｸﾞｲﾝ企業CD
	dim apstrCenterName     '物流ｾﾝﾀｰ名
	dim apUserIdCnt
	dim apstrKinouTbl()
	dim agstrResultFlg

	 
	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	aplngShiiresakiCd = Session("wk_ComCD")

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	if not afTourokuChkCenter then exit sub

	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				
				<p><center>
				<font color="red"><b>
				<%if afSakujoChk = true then%>
					以下の内容を削除しますか？
				<%else%>
					取扱商品ｸﾞﾙｰﾌﾟ設定も削除されますがよろしいですか？
				<%end if%></b>
				</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red" b>以下の内容を登録しますか？</font></center>
					<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red" b>以下の内容で更新しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 登録確認のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim apstrTemp
					
	'HTML作成
	%>
	<table WIDTH="420px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	
	<tr height="26px">
	    <td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">物流ｾﾝﾀｰ名称</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><label><% = apstrCenterName %></label>
			<input type="hidden" name="hidCenterCd" value="<% = Request("hidCenterCd") %>"></td></tr>
			<input type="hidden" name="hidCenterName" value="<% = apstrCenterName %>"></td></tr>

	<tr height="26px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
	    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGroupCd") %></label>
			<input type="hidden" name="hidGroupCd" value="<% = Request("hidGroupCd") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取扱商品ｸﾞﾙｰﾌﾟ名称</font></td>
	    <td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGroupName") %></label>
			<input type="hidden" name="hidGroupName" value="<% = Request("hidGroupName") %>"></td></tr>


	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<tr>
		<td align="center">
			<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table></form></td></tr>
	</table>
	</body>
	</html>

<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim apstrKubun

	afTourokuChk = true
	
	'データ重複チェック
	
	xStr =" SELECT 物流ｾﾝﾀｰ仕入先CD, 物流ｾﾝﾀｰCD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "
	xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & Request("hidCenterCd")
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & Request("hidGroupCd") 
	
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
			<center><font color="red"><strong>取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ「<% = Request("hidGroupCd") %>」はすでに登録済みです</strong></font>
			<p>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidCenterCd" value="<% = Request("hidCenterCd") %>">
				<input type="hidden" name="hidGroupCd" value="<% = Request("hidGroupCd") %>">
				<input type="hidden" name="hidGroupName" value="<% = Request("hidGroupName") %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		exit function
	end if
	objRS.Close
	
end function
%>
<%
function afTourokuChkCenter()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************

	afTourokuChkCenter = false
	
	if clng(Request("hidCenterCd")) = 0 then  '****全物流ｾﾝﾀｰ向け用
		apstrCenterName = "全物流センター"
		afTourokuChkCenter = true
		exit function
	end if
	
	xStr ="SELECT 物流ｾﾝﾀｰ名称 FROM M_物流ｾﾝﾀｰ "
	xstr = xstr & " WHERE 仕入先CD=" & aplngShiiresakiCd
	xstr = xstr & " and 物流ｾﾝﾀｰCD=" & Request("hidCenterCd")

	objRS.Open xStr,objConn
	if objRS.EOF then
		afTourokuChkCenter = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>物流ｾﾝﾀｰCD「<% = Request("hidCenterCd") %>」は、ユーザにより<br>
					すでにデータが削除されています</strong></font>	</center></td></tr>
			</table>
			</body>
		</html>
		<%
		exit function
	end if
		
	apstrCenterName = objRS("物流ｾﾝﾀｰ名称")
	objRS.close
	
	afTourokuChkCenter = true

end function
%>
<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xMsg

	afKoushinChk = true
	
on error resume next

	'データ削除チェック
	xStr =" SELECT 物流ｾﾝﾀｰ仕入先CD, 物流ｾﾝﾀｰCD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "
	xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & Request("hidCenterCd")
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & Request("hidGroupCd") 
	
	objRS.Open xStr,objConn

	if err<>0 then
		call csOutputLogTxt(err.number, "afMain(list.asp):" & err.Description, "Error","gmfi20")
		xMsg = "データチェックに失敗しました"
		objRS.Close
		afKoushinChk = false
	else
		if objRS.EOF then
			xMsg = "取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ「" & Request("hidGroupCd") & "」は、ユーザにより<br>	すでにデータが削除されています"
			afKoushinChk = false
		end if
	end if
	
	objRS.Close
	if xMsg<>"" then
	%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong><% = xMsg %></strong></font>	</center></td></tr>
			</table>
			</body>
	<%
	end if
	%>
		</html>
			<input type="hidden" name="hidCenterCd" value="<% = Request("hidCenterCd") %>">
			<input type="hidden" name="hidCenterName" value="<% = apstrCenterName %>">
			<input type="hidden" name="hidGroupCd" value="<% = Request("hidGroupCd") %>">
			<input type="hidden" name="hidGroupName" value="<% = Request("hidGroupName") %>">
	<%
end function
%>
<%
function afSakujoChk()
'************************************************************************
'*  関数名　　: Sub afSakujoChk() 
'*  版数　　　: 001
'*  機能概要　: 削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 対照データなし, False 削除対象設定有り
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim apstrKubun

	afSakujoChk = false

	'データ削除チェック
	xStr =" SELECT 物流ｾﾝﾀｰ仕入先CD, 物流ｾﾝﾀｰCD, 仕分ｸﾞﾙｰﾌﾟCD " 
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 " 
	xStr = xStr & " WHERE  " 
	xStr = xStr & " 物流ｾﾝﾀｰ仕入先CD= " & aplngShiiresakiCd 
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & Request("hidCenterCd")
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & Request("hidGroupCd")
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		afSakujoChk = true
		exit function
	end if
	objRS.Close

end function
%>

