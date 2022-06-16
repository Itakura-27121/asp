<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/02 Ver 001 ?A???d001?A??E?e  by ?c??
'*  　　　　    　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=50
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngGinkoCd		'銀行コード
	Dim agstrGinkoNm		'銀行名称
	Dim aglngGinkoshitenCd	'銀行支店コード
	Dim agstrGinkoshitenNm	'銀行支店名称

	Dim agstrGinkoData()	'銀行検索結果データ
	Dim aglngTotalData		'銀行検索データ総数
	Dim agstrResultFlg		'検索結果フラグ
	Dim agintPhase			'ﾌｪｰｽﾞ


	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngGinkoCd = Request("hidGinkoCd")				'銀行コード
	agstrGinkoNm = Request("hidGinkoNm")				'銀行名称
	aglngGinkoshitenCd = Request("hidGinkoshitenCd")	'銀行支店コード
	agstrGinkoshitenNm = Request("hidGinkoshitenNm")	'銀行支店名称

	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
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
//更新データチェック
function afChkKakunin()
{
	//銀行ブランクチェック
	<% csIsBlank "document.frmKakunin.hidGinkoCd","銀行名称" %>
	//支店名ブランクチェック
	<% csIsBlank "document.frmKakunin.hidGinkoshitenNm","支店名" %>
	//支店名文字数チェック
	<% csChkLength "document.frmKakunin.hidGinkoshitenNm",NAME_MAXLENGTH %>	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//銀行支店CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidGinkoshitenCd","支店コード" %>
	//銀行支店CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidGinkoshitenCd" %>
	//銀行支店CD数値チェック
	<% csIsCode "document.frmKakunin.hidGinkoshitenCd" %>
	//銀行名ブランクチェック,銀行名文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}
//銀行名の取得
function afSendGinkoNm()
{
	//銀行名の取得
	document.frmKakunin.hidGinkoNm.value = document.frmKakunin.hidGinkoCd[document.frmKakunin.hidGinkoCd.selectedIndex].text;
}

//銀行コードから銀行セレクトボックスを選択
function asjSetSearchCode()
{
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmKakunin.txtSearchCd" %>
	//数値チェック(To)
	<% csIsCode "document.frmKakunin.txtSearchCd" %>
var jIndx;
	jIndx=0;
	while (jIndx <= frmKakunin.hidGinkoCd.length-1){
		if (frmKakunin.txtSearchCd.value==frmKakunin.hidGinkoCd[jIndx].value)
		{
			frmKakunin.hidGinkoCd[jIndx].selected=true;
			return;
		}
		jIndx++;
	}
	alert('入力されたコードは存在しません。')
	frmKakunin.txtSearchCd.focus()
	return false;
}
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="Select 銀行CD,銀行名 from M_銀行 where 銀行CD = " & aglngGinkoCd 
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
	%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4"><strong>銀行コード「<% = aglngGinkoCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
		exit sub
	end if
	objRS.close
	set objRS=nothing

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="Select M_銀行支店.銀行CD,M_銀行支店.銀行支店CD,M_銀行支店.支店名,M_銀行.銀行名 " &_
	      "from M_銀行支店 inner join M_銀行 on M_銀行支店.銀行CD = M_銀行.銀行CD " & _
		  "where M_銀行支店.銀行CD = " & aglngGinkoCd & " and M_銀行支店.銀行支店CD = " & aglngGinkoshitenCd
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4"><strong>銀行支店コード「<% = aglngGinkoshitenCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		agstrGinkoNm = objRS("銀行名")		'銀行名称
		agstrGinkoshitenNm = objRS("支店名")	'銀行支店名称
		call asMeisaiHTML
	end if
	call cfCloseDatabase
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidGinkoshitenNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">銀行コード</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngGinkoCd %></label>
						<input type="hidden" name="hidGinkoCd" value="<% =aglngGinkoCd %>"></td></tr>
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">銀行名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrGinkoNm %></label>
						<input type="hidden" name="hidGinkoNm" value="<% = agstrGinkoNm %>"></td></tr>
				<tr>
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支店コード</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngGinkoshitenCd %>
						<input type="hidden" name="hidGinkoshitenCd" value="<% = aglngGinkoshitenCd %>"></td></tr>
				<tr>
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支店名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidGinkoshitenNm" value="<% = agstrGinkoshitenNm %>" style="HEIGHT: 22px; WIDTH: 260px" maxlength="50" type="search">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    				
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <% = apstrEnable %>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
'HTML作成
	'M_銀行検索
	'SQL文
	xStr = "Select 銀行CD,銀行名 from M_銀行 order by 銀行CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrGinkoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asNullHTML_GinkoM
	case SQL_NG
	'Dbエラー時処理
		 call asErrorHTML_GinkoM
	end select
	
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidGinkoCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table width="455px" height="26px" ALIGN="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">銀行名称</font></td>
					<td nowrap width="375px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="GinkoCdList" name="hidGinkoCd" style="HEIGHT: 22px; WIDTH: 260px">
						<%
							call csMakeList(agstrGinkoData,0,1,aglngGinkoCd,False,aglngTotalData)
						%>	
						</select>&nbsp
						<input type="text" name="txtSearchCd" style="HEIGHT: 22px; WIDTH: 50px; text-align:right" maxlength="4">
						<input type="button" value="検索" name="btnSearchCd" style="HEIGHT: 22px;WIDTH: 50px" onclick="asjSetSearchCode()">
						</td></tr>
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支店コード</font></td>
					<td nowrap width="375px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidGinkoshitenCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4" value="<%=aglngGinkoshitenCd%>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支店名称</font></td>
					<td nowrap width="375px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidGinkoshitenNm" style="HEIGHT: 22px; WIDTH: 260px" value="<%=agstrGinkoshitenNm%>" maxlength="50" type="search">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>                                         
				</table>
				<p>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="475px">
				  <td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendGinkoNm();frmKakunin.hidPhase.value=8;
							 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
				</table>
				<input type="hidden" name="hidGinkoNm"></form></td></tr>
		</table>		
	</body>
	</html>

<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apintRecCont	'更新レコード件数
on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="Select 支店名,更新日付,ﾕｰｻﾞID from M_銀行支店"
	xStr = xStr & " where 銀行CD = " & aglngGinkoCd & " and 銀行支店CD = " & aglngGinkoshitenCd
	objRS.Open xStr,objConn,3,3
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4"><strong>銀行支店コード「<% = aglngGinkoshitenCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		'objRS("支店名") = agstrGinkoshitenNm
		'objRS("更新日付") = cfSetdatetime()
		'objRS("ﾕｰｻﾞID") = Session("LogonID")
		'objRS.Update 
		xStr = "UPDATE M_銀行支店 SET "
		xStr = xStr & "支店名 = '" & agstrGinkoshitenNm & "',"
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 銀行CD = " & aglngGinkoCd & " and 銀行支店CD = " & aglngGinkoshitenCd

		objConn.EXECUTE xStr,apintRecCont
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_銀行支店 where 銀行CD = " & aglngGinkoCd & " AND 銀行支店CD = " & aglngGinkoshitenCd
	
	objConn.execute xStr,apintRecCont
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数
on error resume next
	'M_銀行存在チェック
	xStr ="Select 銀行CD from M_銀行 "
	xStr = xStr & "where 銀行CD = " & aglngGinkoCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 銀行CD,銀行支店CD from M_銀行支店"
	xStr = xStr & " where 銀行CD = " & aglngGinkoCd & " and 銀行支店CD = " & aglngGinkoshitenCd
	objRS.Open xStr,objConn
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	
	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4"><strong>銀行支店コード「<% = aglngGinkoshitenCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidGinkoCd" value="<% = aglngGinkoCd %>">
				<input type="hidden" name="hidGinkoshitenCd" value="<% = aglngGinkoshitenCd %>">
				<input type="hidden" name="hidGinkoshitenNm" value="<% = agstrGinkoshitenNm %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
'	xStr ="Select 銀行CD,銀行支店CD,支店名,ユーザID,更新日付 from M_銀行支店"
'	xStr = xStr & " where 銀行CD = " & aglngGinkoCd & " and 銀行支店CD = " & aglngGinkoshitenCd
'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("銀行CD") = aglngGinkoCd
'	objRS("銀行支店CD") = aglngGinkoshitenCd
'	objRS("支店名") = agstrGinkoshitenNm
'	objRS("更新日付") = cfSetdatetime() 
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS.Update
	xStr = "INSERT INTO M_銀行支店 ("
	xStr = xStr & "銀行CD,銀行支店CD,支店名,ユーザID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngGinkoCd & ","
	xStr = xStr & aglngGinkoshitenCd & ","
	xStr = xStr & "'" & agstrGinkoshitenNm & "',"
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

<%
Sub asNullHTML_GinkoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_GinkoM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/05 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	call asHTML_HEADDER
	%>
	<script language="JavaScript">
	<!--
	function afGinkoM_NONE_HTML()
	{
		parent.location.href="ginkomdata_none.asp?xMsg=銀行マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afGinkoM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>



