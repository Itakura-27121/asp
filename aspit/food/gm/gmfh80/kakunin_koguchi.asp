<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin_koguchi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 小口仕入先のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim aglngKigyoCd		'企業CD
	
	Dim aglngKoguchiShiiresakiCd		'小口仕入先コード
	Dim agstrKoguchiShiiresakiNm		'小口仕入先名称
	
	Dim agintKanrendukeFlg	'小口仕入先と商品の関連付け設定フラグ（0:関連付け設定なし、1:関連付け設定あり）
	Dim agstrMsg			'表示メッセージ
	
	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	aglngKoguchiShiiresakiCd = Request("hidKoguchiShiiresakiCd")	'小口仕入先コード
	agstrKoguchiShiiresakiNm = Request("hidKoguchiShiiresakiNm")	'小口仕入先名称	
	
	Select case Request("hidPhase")
	case 7
	'削除
		'データチェック
		if not DelChk then exit sub
		
		'■小口仕入先商品関連付けマスタに設定があるか確認
		if Not afKanrendukeMstCHK() then
			agstrMsg = "以下の内容を削除しますか"
		else
			agstrMsg = "関連づいている商品も削除されます。よろしいですか？"
		end if
		
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<form action="meisai_koguchi.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red"><%= agstrMsg %></font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "削除"
		call asEditHTML
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai_koguchi.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
				<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNm = "登録"
		call asEditHTML_Add
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai_koguchi.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
				<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "更新"
		call asEditHTML
	End select
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

	Dim agblnResultFlg      '検索結果フラグ

	'HTML作成
%>
	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="370px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td noWrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngKoguchiShiiresakicd %></label>
				<input type="hidden" name="hidKoguchiShiiresakiCd" value="<% = aglngKoguchiShiiresakicd %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先名称</font></td>
			<td noWrap width="225px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrKoguchiShiiresakiNm %></label>
				<input type="hidden" name="hidKoguchiShiiresakiNm" value="<% = agstrKoguchiShiiresakiNm %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" 
			 onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();"
			 id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
Sub asEditHTML_Add()
'************************************************************************
'*  関数名　　: asEditHTML_Add 
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

'HTML作成
%>

	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="370px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td noWrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngKoguchiShiiresakiCd %></label>
				<input type="hidden" name="hidKoguchiShiiresakiCd" value="<% = aglngKoguchiShiiresakiCd %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">小口仕入先名称</font></td>
			<td noWrap width="225px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrKoguchiShiiresakiNm %></label>
				<input type="hidden" name="hidKoguchiShiiresakiNm" value="<% = agstrKoguchiShiiresakiNm %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

	afTourokuChk = true
	
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="SELECT 小口仕入先CD FROM M_小口仕入先" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 小口仕入先CD = " & aglngKoguchiShiiresakiCd
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red" ><strong>小口仕入先コード「<% = aglngKoguchiShiiresakiCd %>」はすでに登録済みです</strong></font>
			<p>
				<form action="meisai_koguchi.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidKoguchiShiiresakiCd" value="<% = aglngKoguchiShiiresakiCd %>">
					<input type="hidden" name="hidKoguchiShiiresakiNm" value="<% = agstrKoguchiShiiresakiNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'■データ削除チェック
	xStr ="SELECT 小口仕入先CD FROM M_小口仕入先" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 小口仕入先CD = " & aglngKoguchiShiiresakicd 
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>小口仕入先コード「<% = aglngKoguchiShiiresakicd %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>

<%
function DelChk()
'************************************************************************
'*  関数名　　: DelChk 
'*  版数　　　: 001
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

	DelChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	
	xStr ="SELECT 小口仕入先CD FROM M_小口仕入先"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 小口仕入先CD = " & aglngKoguchiShiiresakiCd
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		DelChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>小口仕入先コード「<% = aglngKoguchiShiiresakiCd %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
		
	'データベース接続解除
	call cfCloseDatabase

end function
%>


<%
function afKanrendukeMstCHK()
'************************************************************************
'*  関数名　　: afKanrendukeMstCHK 
'*  版数　　　: 001
'*  機能概要　: データ削除時の関連付けチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/18 Ver 001 版数を001とする  by 高木
'************************************************************************

	afKanrendukeMstCHK = false
	
	call cfConnectDatabase
	
	'データ削除チェック
	
	xStr ="SELECT 小口仕入先CD FROM M_小口仕入先商品関連付け"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 小口仕入先CD = " & aglngKoguchiShiiresakiCd
	
	objRS.Open xStr,objConn
	if Not objRS.EOF then
		afKanrendukeMstCHK = true
	end if
		
	'データベース接続解除
	call cfCloseDatabase

end function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		</CENTER>
	</body>
	</html>
	<%
end sub
%>