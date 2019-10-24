<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　    : 2010/06/17 Rev 10.6.17 複写登録押下時JavaScriptエラーになる不具合を修正 by 田坂
'*  　　　　　　　: Rev 11.7.20 Session("wk_ComType")型違いによるバグ修正 by 神田
'************************************************************************
%>
<%
Const NAME_MAXLENGTH = "20"		'名称のフィールドサイズ

	Dim agstrTenpoData()		'店舗検索結果データ
	Dim aglngTotalData			'店舗検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngTenpoTotal			'店舗検索データトータル件数
	
	Dim agintTenpoCd			'店舗CD
	Dim agintTenpoKbn			'店舗区分	2001/04/23 Otani Add
	Dim agstrJTenpoNm			'自店舗名	2001/04/23 Otani Add
	
	Dim agintHattyuBunruiCd		'発注分類CD
	Dim agstrHattyuBunruiNm		'発注分類名称
	
	Dim aglngKigyoCd			'企業CD
	Dim aglngUserCd				'ユーザID
	
	Dim aglngRecCnt				'更新件数
	
	'*** 2001/11/14 Add start Takamatsu ***
	Dim agintJyokenKbn          '条件区分    
	Dim agintComType            '利用者区分
	Dim aghidKigyoCd            '企業ＣＤ
	Dim aghidKigyoNm            '企業名称
	Dim aglngKigyoCnt			'企業データ件数
	Dim agstrKigyoData()		'企業検索結果データ
	Dim agblnResultFlg			'検索結果フラグ
	'*** 2001/11/14 Add end Takamatsu ***
	
	'メイン
	call asMain
	
sub asMain()

	Dim apintPhase				'フェイズ

	'セッションチェック
	if not cfSessionChk then exit sub
	
	
	'店舗CD
	agintTenpoCd = Request("hidTenpoCd")		
	'店舗区分
	agintTenpoKbn = Request("hidTenpoKbn")		
	'自店舗名
	agstrJTenpoNm = Session("wk_BrcName")		
	'発注分類CD
	agintHattyuBunruiCd = Request("hidHattyuBunruiCd")
	'発注分類名称			
	agstrHattyuBunruiNm = Request("hidHattyuBunruiNm")
		
	'企業CD
	aglngKigyoCd = Session("wk_ComCD")
	'ユーザID
	aglngUserCd = Session("LogonID")		
	'フェイズ設定
	apintPhase = Request("hidPhase")
	
	'*** 2001/11/14 add start takamatsu ***
	'企業CD
	aghidKigyoCd = Request("hidKigyoCd")
	'企業名称
	aghidKigyoNm = Request("hidKigyoNm")
	'条件区分
	agintJyokenKbn = Request("hidJyokenKbn")
	'自店舗CD
	agintComType = Cstr(Session("wk_ComType")) 
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		'仕入先取得
		if not(afGetKigyoCd()) then
			exit sub
		end if
	end if
	'*** 2001/11/14 add end takamatsu ***
	
	select Case apintPhase
	Case 0
	'明細表示
		call asMeisaiHTML
	Case 1
	'更新キャンセル時表示
		call asCancelKoushinHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時表示
		call asCancelTourokuHTML	
	Case 4
	'複写登録
		call asCopyTourokuHTML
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
'*  版数　　　: 002
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンの無効化
history.forward(); 

//更新データチェック
function afChkKakunin()
{
	//発注分類名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtHattyuBunruiNm","発注分類名称" %>
	//発注分類名称文字数チェック
	<% csChkLength "document.frmKakunin.txtHattyuBunruiNm",NAME_MAXLENGTH %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//発注分類CDブランクチェック
	<% csIsBlank "document.frmKakunin.txtHattyuBunruiCd","発注分類コード" %>
	//発注分類CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.txtHattyuBunruiCd" %>
	//発注分類CD数値チェック
	<% csIsCode "document.frmKakunin.txtHattyuBunruiCd" %>
	//発注分類名称ブランクチェック,発注分類名称文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}
//名称の取得
function afSendMeisyou(apComType)
{
	//企業名称の取得
	if (apComType == "2"){
		document.frmKakunin.hidKigyoNm.value = document.frmKakunin.hidKigyoCd[document.frmKakunin.hidKigyoCd.selectedIndex].text;
	}else{
		document.frmKakunin.hidKigyoNm.value = document.frmKakunin.hidKigyoCd.value;
	}
	//店舗名称の取得
	document.frmKakunin.hidTenpoNm.value = document.frmKakunin.hidTenpoCd[document.frmKakunin.hidTenpoCd.selectedIndex].text;
}
-->
</script>
</head>

<%
end Sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 002
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	
Dim apstrEnable
	
	if cstr(agintComType) <> CON_SIIRE then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'*** 2001/11/14 update start takamatsu ***
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	if agintJyokenKbn = 1 then '【業態】 
		'M_業態存在チェック
		xStr ="Select 業態CD from M_業態" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd 
	else '【店舗】 
		'M_店舗存在チェック
		xStr ="Select 店舗CD from M_店舗" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd 
	end if
	
	if cfGetSearchData(xStr,agintTenpoCd,true) <> SQL_SUCCESS then
	'データがすでに削除されている時の処理
		call asDisplayMsg(1)
		exit sub
	end if

	'データベース接続
	call cfConnectDatabase
	
	if agintJyokenKbn = 1 then '【業態】 
		'SQL文作成
		xStr = "Select M_業態発注分類.業態CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,M_業態.業態名称,M_業態発注分類.企業CD,M_企業.企業略称" 
		xStr = xStr & " from M_業態発注分類 inner join M_業態 on M_業態.業態CD=M_業態発注分類.業態CD and M_業態.企業CD=M_業態発注分類.企業CD inner join M_企業 on M_企業.企業CD=M_業態発注分類.企業CD"
		xStr = xStr & " where M_業態発注分類.企業CD = " & aghidKigyoCd & " and M_業態発注分類.業態CD = " & agintTenpoCd & " and M_業態発注分類.発注分類CD = " & agintHattyuBunruiCd
	else '【店舗】 
		'SQL文作成
		xStr = "Select M_発注分類.店舗CD,M_発注分類.発注分類CD,M_発注分類.発注分類名称,M_店舗.店舗名称,M_発注分類.企業CD,M_発注分類.企業CD,M_企業.企業略称" 
		xStr = xStr & " from M_発注分類 inner join M_店舗 on M_店舗.店舗CD=M_発注分類.店舗CD and M_店舗.企業CD=M_発注分類.企業CD inner join M_企業 on M_企業.企業CD=M_発注分類.企業CD"
		xStr = xStr & " where M_発注分類.企業CD = " & aglngKigyoCd & " and M_発注分類.店舗CD = " & agintTenpoCd & " and M_発注分類.発注分類CD = " & agintHattyuBunruiCd
	end if
	'*** 2001/11/14 update start takamatsu ***
	
	objRS.Open xStr,objConn
	
	call asHTML_HEADDER
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(11)
	else
		'HTML作成
		%>
		<body onload="frmKakunin.txtHattyuBunruiNm.focus();frmKakunin.txtHattyuBunruiNm.select();">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
		<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
		<table width="350px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
			<tr>
				<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業コード</font></td>
				<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("企業CD") %></label>
					<input type="hidden" name="hidKigyoCd" value="<% = objRS("企業CD") %>">
				</td></tr>
			<tr>
				<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称</font></td>
				<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("企業略称") %></label>
					<input type="hidden" name="hidKigyoNm" value="<% = objRS("企業略称") %>">
				</td></tr>
		<%else%>
			<input type="hidden" name="hidKigyoCd" value="<% = objRS("企業CD") %>">
			<input type="hidden" name="hidKigyoNm" value="<% = objRS("企業略称") %>">
		<%end if%>
		<%if agintJyokenKbn = 1 then '【業態】 %>
			<tr>
				<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態コード</font></td>
				<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("業態CD") %></label>
					<input type="hidden" name="hidTenpoCd" value="<% = objRS("業態CD") %>">
				</td></tr>
			<tr>
				<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
				<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("業態名称") %></label>
					<input type="hidden" name="hidTenpoNm" value="<% = objRS("業態名称") %>">
				</td></tr>
		<%else '【店舗】 %>
			<%if (agintTenpoKbn = "1") then '【本部・業態】 %>
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
					<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("店舗CD") %></label>
						<input type="hidden" name="hidTenpoCd" value="<% = objRS("店舗CD") %>">
					</td></tr>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("店舗名称") %></label>
						<input type="hidden" name="hidTenpoNm" value="<% = objRS("店舗名称") %>">
					</td></tr>

			<%else '【店舗】 %>
					<input type="hidden" name="hidTenpoCd" value="<% = objRS("店舗CD") %>">
					<input type="hidden" name="hidTenpoNm" value="<% = objRS("店舗名称") %>">
			<%end if %>
		<%end if%>
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類コード</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("発注分類CD") %></label>
				<input type="hidden" name="txtHattyuBunruiCd" value="<% = objRS("発注分類CD") %>">
			</td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類名称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtHattyuBunruiNm" value="<% = objRS("発注分類名称") %>" style="HEIGHT: 22px; WIDTH: 200px">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td></tr>
		</table>
		<p>
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		  <td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
				if (afChkKakunin()){frmKakunin.submit();}" id="btnKoushin"></td>
		  <td align="center">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
		  <td align="center">
			<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
		  <td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmFukusya.submit();" id="button2" name="btnCopyAdd"></td>
		</table>
		</form>
		<!--複写登録-->
		<form action="meisai.asp" method="POST" name="frmFukusya" target="_self" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="4">
			<%if agintJyokenKbn = 1 then '【業態】 %>
				<input type="hidden" name="hidTenpoCd" value="<% = objRS("業態CD") %>">
			<%else '【店舗】 %>
				<input type="hidden" name="hidTenpoCd" value="<% = objRS("店舗CD") %>">
			<%end if %>
			<input type="hidden" name="hidHattyuBunruiCd" value="<% = objRS("発注分類CD") %>">	
			<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
			<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
			<input type="hidden" name="hidKigyoCd" value="<%=aghidKigyoCd %>">
			<input type="hidden" name="hidKigyoNm" value="<%=aghidKigyoNm %>">
		</form>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
	
End sub
%>
	
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 003
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*  　　　　　: 2001/11/14 Ver 003 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	
	'*** 2001/11/14 update start takamatsu ***
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	'M_企業存在チェック
	xStr ="Select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	
	if agintJyokenKbn = 1 then '【業態】 
		'M_業態存在チェック
		xStr ="Select 業態CD from M_業態 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd 
	else '【店舗】 
		'M_店舗存在チェック
		xStr ="Select 店舗CD from M_店舗 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd 
	end if
	
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	if agintJyokenKbn = 1 then '【業態】 
		'SQL文作成
		xStr ="Select 発注分類名称,ﾕｰｻﾞID,更新日付 from M_業態発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	else '【店舗】 
		'SQL文作成
		xStr ="Select 発注分類名称,ﾕｰｻﾞID,更新日付 from M_発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	end if
	
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(11)
	else

		on Error Resume next

'************* 変更 -S- Hayashida **************
'		objRS("発注分類名称") = agstrHattyuBunruiNm
'		objRS("ﾕｰｻﾞID") = aglngUserCd
'		objRS("更新日付") = cfSetDatetime() 
'		objRS.Update 
	
		'データ更新
		if agintJyokenKbn = 1 then '【業態】 
			xStr ="UPDATE M_業態発注分類 SET"
			xStr = xStr & " 発注分類名称='" & agstrHattyuBunruiNm & "'" 
 			xStr = xStr & ",更新日付='" & cfSetdatetime() & "'" 
 			xStr = xStr & ",ﾕｰｻﾞID='" & Session("LogonID") & "'" 
 			xStr = xStr & " where 企業CD=" & aglngKigyoCd 
 			xStr = xStr & " and 業態CD=" & agintTenpoCd 
 			xStr = xStr & " and 発注分類CD=" & agintHattyuBunruiCd
		else '【店舗】 
			xStr ="UPDATE M_発注分類 SET"
			xStr = xStr & " 発注分類名称='" & agstrHattyuBunruiNm & "'" 
 			xStr = xStr & ",更新日付='" & cfSetdatetime() & "'" 
 			xStr = xStr & ",ﾕｰｻﾞID='" & Session("LogonID") & "'" 
 			xStr = xStr & " where 企業CD=" & aglngKigyoCd 
 			xStr = xStr & " and 店舗CD=" & agintTenpoCd 
 			xStr = xStr & " and 発注分類CD=" & agintHattyuBunruiCd
		end if
		
 		'*** 2001/11/14 update end takamatsu ***

		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
		End If

'************* 変更 -E- Hayashida **************

	end if
	
	call cfCloseDatabase

End sub
%>
			
<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 002
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

	'HTML文作成	
	call asCreateComboSQL
	
	call asHTML_HEADDER
	
	call asEditJAVA
	
	%>
	<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
		<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
			<body onload="frmKakunin.hidKigyoCd.focus();afChangeKigyo(null);">
		<%else '【店舗】 %>
			<body onload="frmKakunin.txtHattyuBunruiCd.focus();frmKakunin.txtHattyuBunruiCd.select();afChangeKigyo(null);">
		<%end if %>
	<%else%>
		<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
			<body onload="frmKakunin.hidTenpoCd.focus();">
		<%else '【店舗】 %>
			<body onload="frmKakunin.txtHattyuBunruiCd.focus();frmKakunin.txtHattyuBunruiCd.select();">
		<%end if %>
	<%end if %>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="350px" height="26px" ALIGN="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
		<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称</font></td>
		<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="KigyoCdList" name="hidKigyoCd" style="HEIGHT: 22px; WIDTH: 200px" onchange="afChangeKigyo(null);">
			<%call csMakeList(agstrKigyoData,0,1,agstrKigyoData(0,0),false,aglngKigyoCnt)%>
			</select>
			<input type="hidden" name="hidKigyoNm">
		</td></tr>
	<%else%>
		<input type="hidden" name="hidKigyoCd" value="<% = aghidKigyoCd %>">
		<input type="hidden" name="hidKigyoNm" value="<% = aghidKigyoNm %>">
	<%end if%>
	<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then%>
	  <tr>
		<%if agintJyokenKbn = 1 then '【業態】 %>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
		<%else '【店舗】 %>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<%end if %>
		<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="TenpoCdList" name="hidTenpoCd" style="HEIGHT: 22px; WIDTH: 200px">
			<%call csMakeList(agstrTenpoData,0,1,agstrTenpoData(0,0),False,aglngTotalData)%>	
			</select>
			<input type="hidden" name="hidTenpoNm">

			<!--<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">-->	
		</td></tr>
	
	<%else '【店舗】 %>
		<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">
		<input type="hidden" name="hidTenpoNm" value="<% = agstrJTenpoNm %>">
	<%end if %>
		
	<tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類コード</font></td>
	    <td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtHattyuBunruiCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
		</td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類名称</font></td>
	    <td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtHattyuBunruiNm" style="HEIGHT: 22px; WIDTH: 200px">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
	    </td></tr>	
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td nowrap align="center">
	<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendMeisyou(<%=cstr(agintComType)%>);frmKakunin.hidPhase.value=8;
			if(afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	<%else '【店舗】 %>
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
			if(afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	<%end if %>

	  <td nowrap align="center">
	<%if cstr(agintComType) = CON_SIIRE then '【仕入先】 %>
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();afChangeKigyo(null);"></td>
	<%else%>
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
	<%end if %>
	</table>
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
		<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 003
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*  　　　　　: 2001/11/14 Ver 003 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: 2002/04/02 Ver 004 OBに残るデータも削除  by 宮城
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	Dim apintidx	
	
	'*** 2001/11/14 update start takamatsu ***
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	'M_企業存在チェック
	xStr ="Select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	
	if agintJyokenKbn = 1 then '【業態】 
		'M_業態存在チェック
		xStr ="Select 業態CD from M_業態 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd 
	else '【店舗】 
		'M_店舗存在チェック
		xStr ="Select 店舗CD from M_店舗 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd 
	end if
	
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	
	'データベース接続
	call cfConnectDatabase
	
	on Error Resume next

'************* 変更 -S- Hayashida **************
	if agintJyokenKbn = 1 then '【業態】 
		'SQL文作成
		xStr ="Select 発注分類CD from M_業態発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	else '【店舗】 
		'SQL文作成
		xStr ="Select 発注分類CD from M_発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	end if
	
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(11)
	else
		for apintidx = 0 to 1
			
			if apintidx = 0 then
				if agintJyokenKbn = 1 then '【業態】 
					xStr ="DELETE from M_業態発注分類" 
					xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
				else '【店舗】 
					xStr ="DELETE from M_発注分類" 
					xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
				end if
			else
				'2002/04/01	miyagi OBに残るデータも削除
				if agintJyokenKbn = 1 then '【業態】 
					xStr ="DELETE from M_業態ｵｰﾀﾞﾌﾞｯｸ" 
					xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
				else '【店舗】 
					xStr ="DELETE from M_ｵｰﾀﾞﾌﾞｯｸ" 
					xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
				end if
			end if
			'*** 2001/11/14 update end takamatsu ***
			objConn.execute xStr,aglngRecCnt

			If ERR.NUMBER = 0 Then
				if apintidx = 1 then
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(3)
				end if
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(93)
			End If
		next
'************* 変更 -E- Hayashida **************

	end if
	
	call cfCloseDatabase
	
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 003
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*  　　　　　: 2001/11/14 Ver 003 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	
	'*** 2001/11/14 update start takamatsu ***
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	'M_企業存在チェック
	xStr ="Select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	
	if agintJyokenKbn = 1 then '【業態】 
		'M_業態存在チェック
		xStr ="Select 業態CD from M_業態 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd 
	else '【店舗】 
		'M_店舗存在チェック
		xStr ="Select 店舗CD from M_店舗 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd 
	end if
	
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	
	'データベース接続
	call cfConnectDatabase
	
	if agintJyokenKbn = 1 then '【業態】 
		'データ重複チェック
		xStr ="Select 発注分類CD from M_業態発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	else '【店舗】 
		'データ重複チェック
		xStr ="Select 発注分類CD from M_発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	end if 
	'*** 2001/11/14 update end takamatsu ***

	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	
	on Error Resume next

'************* 変更 -S- Hayashida **************

'	xStr ="Select 企業CD,店舗CD,発注分類CD,発注分類名称,ﾕｰｻﾞID,更新日付 from M_発注分類"
'	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd

'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = aglngKigyoCd
'	objRS("店舗CD") = agintTenpoCd
'	objRS("発注分類CD") = agintHattyuBunruiCd
'	objRS("発注分類名称") = agstrHattyuBunruiNm
'	objRS("ﾕｰｻﾞID") = aglngUserCd 
'	objRS("更新日付") = cfSetDateTime() 
'	objRS.Update
	
	'データ登録
	'*** 2001/11/14 update start takamatsu ***
	if agintJyokenKbn = 1 then '【業態】 
		xStr ="INSERT INTO M_業態発注分類 (" 
		xStr = xStr & " 企業CD" 
		xStr = xStr & ",業態CD" 
	else '【店舗】 
		xStr ="INSERT INTO M_発注分類 (" 
		xStr = xStr & " 企業CD" 
		xStr = xStr & ",店舗CD" 
	end if
	xStr = xStr & ",発注分類CD" 
	xStr = xStr & ",発注分類名称" 
	xStr = xStr & ",更新日付" 
	xStr = xStr & ",ﾕｰｻﾞID" 
	xStr = xStr & ") VALUES (" 
	xStr = xStr & "" & aglngKigyoCd 
	xStr = xStr & "," & agintTenpoCd 
	xStr = xStr & "," & agintHattyuBunruiCd 
	xStr = xStr & ",'" & agstrHattyuBunruiNm & "'" 
	xStr = xStr & ",'" & cfSetdatetime() & "'"
	xStr = xStr & ",'" & aglngUserCd & "')"
	'*** 2001/11/14 update end takamatsu ***

		objConn.execute xStr,aglngRecCnt
		
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(2)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
		End If

'************* 変更 -E- Hayashida **************

	call cfCloseDatabase
	
End sub
%>

<%
Sub asCopyTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asCopyTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: 複写登録表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

	'データベース接続
	call cfConnectDatabase
	
	'*** 2001/11/14 update start takamatsu ***
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	if agintJyokenKbn = 1 then '【業態】 
		'SQL文作成
		xStr ="Select 業態CD,発注分類CD,発注分類名称 from M_業態発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	else '【店舗】 
		'SQL文作成
		xStr ="Select 店舗CD,発注分類CD,発注分類名称 from M_発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd & " and 発注分類CD = " & agintHattyuBunruiCd
	end if
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(11)
		objRS.Close
		call cfCloseDatabase
		
	else
		'*** 2001/11/14 update start takamatsu ***
		if agintJyokenKbn = 1 then '【業態】 
			agintTenpoCd = objRS("業態CD")
		else '【店舗】 
			agintTenpoCd = objRS("店舗CD")
		end if
	
		agintHattyuBunruiCd = objRS("発注分類CD")			
		agstrHattyuBunruiNm = objRS("発注分類名称")
		
		objRS.Close
		call cfCloseDatabase
		
		if agintJyokenKbn = 1 then '【業態】 
			'M_業態存在チェック
			xStr ="Select 業態CD from M_業態" 
			xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & agintTenpoCd 
		else '【店舗】 
			'M_店舗存在チェック
			xStr ="Select 店舗CD from M_店舗" 
			xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd 
		end if
		'*** 2001/11/14 update end takamatsu ***		
		
		if cfGetSearchData(xStr,agintTenpoCd,true) <> SQL_SUCCESS then
			'HTML作成
			'データがすでに削除されている時の処理
			call asDisplayMsg(1)
			exit sub
		end if
		
		'HTML作成
		call asCreateComboSQL
		
		call asHTML_HEADDER
		
		call asEditJAVA

		%>
		<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
			<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
				<body onload="frmKakunin.hidKigyoCd.focus();afChangeKigyo(<%=agintTenpoCd%>);">
			<%else '【店舗】 %>
				<body onload="frmKakunin.txtHattyuBunruiCd.focus();frmKakunin.txtHattyuBunruiCd.select();afChangeKigyo(<%=agintTenpoCd%>);">
			<%end if %>
		<%else%>
			<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
				<body onload="frmKakunin.hidTenpoCd.focus();">
			<%else '【店舗】 %>
				<body onload="frmKakunin.txtHattyuBunruiCd.focus();frmKakunin.txtHattyuBunruiCd.select();">
			<%end if %>
		<%end if %>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table width="350px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称</font></td>
			<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="KigyoCdList" name="hidKigyoCd" style="HEIGHT: 22px; WIDTH: 200px" onchange="afChangeKigyo(null);">
				<%call csMakeList(agstrKigyoData,0,1,aghidKigyoCd,false,aglngKigyoCnt)%>
				</select>	
				<input type="hidden" name="hidKigyoNm">
			</td></tr>
		<%else%>
			<input type="hidden" name="hidKigyoCd" value="<% = aghidKigyoCd %>">
			<input type="hidden" name="hidKigyoNm" value="<% = aghidKigyoNm %>">
		<%end if%>
		<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
		  <tr>
			<%if agintJyokenKbn = 1 then '【業態】 %>
				<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
			<%else '【店舗】 %>
				<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
			<%end if%>
			<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="TenpoCdList" name="hidTenpoCd" style="HEIGHT: 22px; WIDTH: 200px">
				<%call csMakeList(agstrTenpoData,0,1,agintTenpoCd,False,aglngTotalData)%>	
				</select>	
				<input type="hidden" name="hidTenpoNm">

				<!--<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">-->
			</td></tr>
		<%else '【店舗】 %>
			  	<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">
			  	<input type="hidden" name="hidTenpoNm" value="<% = agstrJTenpoNm %>">
		<%end if %>
		
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類コード</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtHattyuBunruiCd" value="<% = agintHattyuBunruiCd %>" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td></tr>
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類名称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtHattyuBunruiNm" value="<% = agstrHattyuBunruiNm %>" style="HEIGHT: 22px; WIDTH: 200px">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td></tr>
		</table>
		<p>
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		  <td nowrap align="center">
			<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
				<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendMeisyou(<%=cstr(agintComType)%>);frmKakunin.hidPhase.value=8;
					if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
			<%else '【店舗】 %>
				<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
					if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
			<%end if %>
		  <td nowrap align="center">
			<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
				<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();afChangeKigyo(<%=agintTenpoCd%>);"></td>
			<%else%>
				<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();"></td>
			<%end if %>
		</table>
			<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
			<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
		</form>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
		
End sub
%>

<%
Sub asCancelKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asCancelKoushinHTML() 
'*  版数　　　: 002
'*  機能概要　: 更新キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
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
	<body onload="frmKakunin.txtHattyuBunruiNm.focus();frmKakunin.txtHattyuBunruiNm.select();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
	<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
	<table width="350px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
	  <tr>
		<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業コード</font></td>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aghidKigyoCd %></label>
			<input type="hidden" name="hidKigyoCd" value="<% = aghidKigyoCd %>">
	    </td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称</font></td>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidKigyoNm") %></label>
			<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>">
	    </td></tr>
	<%else%>
	 	<input type="hidden" name="hidKigyoCd" value="<% = aghidKigyoCd %>">
	 	<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>">
	<%end if%>
	<%if (agintTenpoKbn = "1") or (agintJyokenKbn = 1) then '【本部・業態】 %>
	  <tr>
		<%if agintJyokenKbn = 1 then '【業態】 %>
			<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態コード</font></td>
		<%else '【店舗】 %>
			<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		<%end if %>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintTenpoCd %></label>
			<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">
	    </td></tr>
	  <tr>
		<%if agintJyokenKbn = 1 then '【業態】 %>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
		<%else '【店舗】 %>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<%end if %>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTenpoNm") %></label>
			<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>">
	    </td></tr>
	<%else '【店舗】 %>
		<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">
		<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>">
	<%end if %>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類コード</font></td>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintHattyuBunruiCd %></label>
			<input type="hidden" name="txtHattyuBunruiCd" value="<% = agintHattyuBunruiCd %>">
	    </td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類名称</font></td>
	    <td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtHattyuBunruiNm" value="<% = agstrHattyuBunruiNm %>" style="HEIGHT: 22px; WIDTH: 200px">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
	    </td></tr>    
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td>
		<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
			if (afChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
	  <td>
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
	  <td>
		<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmFukusya.submit();" id="button2" name="btnCopyAdd"></td>
	</table>
	</form>
	<form action="meisai.asp" method="POST" name="frmFukusya" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="4">
		<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">		   
		<input type="hidden" name="hidHattyuBunruiCd" value="<% = agintHattyuBunruiCd %>">		
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
		<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
		<input type="hidden" name="hidKigyoCd" value="<%=aghidKigyoCd %>">
		<input type="hidden" name="hidKigyoNm" value="<%=aghidKigyoNm %>">
	</form>

	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asCancelTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asCancelTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: 新規登録キャンセル表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	'HTML文作成
	call asCreateComboSQL
	
	call asHTML_HEADDER
	
	call asEditJAVA
	
	%>
	<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
		<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
			<body onload="frmKakunin.hidKigyoCd.focus();afChangeKigyo(<%=agintTenpoCd%>);">
		<%else '【店舗】 %>
			<body onload="frmKakunin.txtHattyuBunruiCd.focus();frmKakunin.txtHattyuBunruiCd.select();afChangeKigyo(<%=agintTenpoCd%>);">
		<%end if %>
	<%else%>
		<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
			<body onload="frmKakunin.hidTenpoCd.focus();">
		<%else '【店舗】 %>
			<body onload="frmKakunin.txtHattyuBunruiCd.focus();frmKakunin.txtHattyuBunruiCd.select();">
		<%end if %>
	<%end if%>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="350px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"> 
	<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
		<tr>
		<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称</font></td>
		<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="KigyoCdList" name="hidKigyoCd" style="HEIGHT: 22px; WIDTH: 200px" onchange="afChangeKigyo(null);">
			<%call csMakeList(agstrKigyoData,0,1,aghidKigyoCd,False,aglngKigyoCnt)%>	
			</select>
			<input type="hidden" name="hidKigyoNm">
		</td></tr>
	<%else%>
		<input type="hidden" name="hidKigyoCd" value="<% = aghidKigyoCd %>">
		<input type="hidden" name="hidKigyoNm" value="<% = aghidKigyoNm %>">
	<%end if%>
	<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
	  <tr>
		<%if agintJyokenKbn = 1 then '【業態】 %>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
		<%else '【店舗】 %>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<%end if%>
		<td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="TenpoCdList" name="hidTenpoCd" style="HEIGHT: 22px; WIDTH: 200px">
			<%call csMakeList(agstrTenpoData,0,1,agintTenpoCd,False,aglngTotalData)%>	
			</select>
			<!--<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">-->	
			<input type="hidden" name="hidTenpoNm">
		</td></tr>
	
	<%else '【店舗】 %>
		<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">
		<input type="hidden" name="hidTenpoNm" value="<% = agstrJTenpoNm %>">
	<%end if %>
	  <tr>
		<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類コード</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtHattyuBunruiCd" value="<% = agintHattyuBunruiCd %>" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
		</td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類名称</font></td>
	    <td nowrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtHattyuBunruiNm" value="<% = agstrHattyuBunruiNm %>" style="HEIGHT: 22px; WIDTH: 200px">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
	    </td></tr>      
	</table>	
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td nowrap align="center">
	<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then '【本部・業態】 %>
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendMeisyou(<%=cstr(agintComType)%>);frmKakunin.hidPhase.value=8;
				 if(afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	
	<%else '【店舗】 %>
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
				 if(afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	
	<%end if %>	  
	<td nowrap align="center">
	<%if cstr(agintComType) = CON_SIIRE then '【仕入先】%>
		<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();afChangeKigyo(<%=agintTenpoCd%>);"></td>
	<%else%>
		<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();"></td>
	<%end if%>
	</table>
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
		<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>
    
<%
Sub asCreateComboSQL()
'************************************************************************
'*  関数名　　: asCreateComboSQL
'*  版数　　　: 002
'*  機能概要　: コンボ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: 2010/06/17 Rev 10.6.17 複写登録押下時JavaScriptエラーになる不具合を修正 by 田坂
'************************************************************************
	'*** 2001/11/14 update start takamatsu ***
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		if agintJyokenKbn = 1 then '【業態】 
			'M_業態検索
			'SQL文
			xStr = "Select 業態CD,業態名称,企業CD from M_業態"
			xStr = xStr & " WHERE 企業CD IN (SELECT 企業CD FROM M_企業選択 WHERE 仕入先CD=" & Session("wk_ComCD") & ")"
			xStr = xStr & " order by 企業CD,業態CD"
		else '【店舗】 
			'M_店舗検索
			'SQL文
			xStr = "Select 店舗CD,店舗名称,企業CD from M_店舗"
			xStr = xStr & " WHERE 企業CD IN (SELECT 企業CD FROM M_企業選択 WHERE 仕入先CD=" & Session("wk_ComCD") & ")"
			xStr = xStr & " order by 企業CD,店舗CD"
		end if
	else
		if agintJyokenKbn = 1 then '【業態】 
			'M_業態検索
			'SQL文
			xStr = "Select 業態CD,業態名称 from M_業態 where 企業CD = " & aglngKigyoCd
			xStr = xStr & " order by 業態CD"
		else '【店舗】 
			'M_店舗検索
			'SQL文
			xStr = "Select 店舗CD,店舗名称 from M_店舗 where 企業CD = " & aglngKigyoCd
			xStr = xStr & " order by 店舗CD"
		end if
	end if
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		 aglngTenpoTotal = 0
		 call asDisplayMsg(7)
		 exit sub
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		 aglngTenpoTotal = 0
		 call asDisplayMsg(99)
		 exit sub
	end select
	
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		cgstrSecondValueNm	= "valTenpo"									'業態・店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"										'業態・店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm = "cntTenpo"										'業態・店舗リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)							'配列セット(企業)
		call csMoveArray(agstrTenpoData,cgintSecond)						'配列セット(業態・店舗)
		call csMakeSecondArray(agblnResultFlg,aglngKigyoCnt,0,2,0,1)		'Java配列セット
		call csChgSecondListValue
	end if
	'*** 2001/11/14 update end takamatsu ***
		
End sub
%>	

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 002
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		'*** 2001/11/14 update start takamatsu ***
		if agintJyokenKbn = 1 then '【業態】 
			apstrMsg = "業態コード「" & agintTenpoCd & "」は、他のユーザにより<br>データが削除されています"
		else '【店舗】 
			apstrMsg = "店舗コード「" & agintTenpoCd & "」は、他のユーザにより<br>データが削除されています"
		end if
		'*** 2001/11/14 update end takamatsu ***
	case 11
		apstrMsg = "発注分類コード「" & agintHattyuBunruiCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "発注分類マスタが登録されていません"
	case 6
		apstrMsg = "発注分類コード「" & agintHattyuBunruiCd & "」は登録済みです"
	case 7
		'*** 2001/11/14 update start takamatsu ***
		if agintJyokenKbn = 1 then '【業態】 
			apstrMsg = "業態マスタに該当データがありませんでした"
		else '【店舗】 
			apstrMsg = "店舗マスタに該当データがありませんでした"
		end if
		'*** 2001/11/14 update end takamatsu ***
	case 8
		apstrMsg = "企業仕入先マスタに該当データがありませんでした"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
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
	<% if apintMsgCd = 6 then %>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku" >
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">
				<input type="hidden" name="txtHattyuBunruiCd" value="<% = agintHattyuBunruiCd %>">
				<input type="hidden" name="txtHattyuBunruiNm" value="<% = agstrHattyuBunruiNm %>">
				<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn %>">
				<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn %>">
				<input type="hidden" name="hidKigyoCd" value="<%=aghidKigyoCd %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack" >
			</form>
	<% end if %>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

<%
function afGetKigyoCd()
'************************************************************************
'*  関数名　　: function afGetKigyoCd() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/14 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql

	afGetKigyoCd = false
	
	if cstr(agintComType) = CON_SIIRE then '【仕入先】
		if agintJyokenKbn = 1 then '【業態】 
			apstrSql = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 " _
					 & "FROM M_企業仕入先,M_企業,M_業態 " _
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " AND " _
					 & "M_企業仕入先.企業CD = M_企業.企業CD AND " _
					 & "M_業態.企業CD = M_企業.企業CD " _
					 & "GROUP BY M_企業仕入先.企業CD,M_企業.企業略称 " _
					 & "ORDER BY M_企業仕入先.企業CD "
					 
		else '【店舗】 
			apstrSql = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 " _
					 & "FROM M_企業仕入先,M_企業,M_店舗 " _
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " AND " _
					 & "M_企業仕入先.企業CD = M_企業.企業CD AND " _
					 & "M_店舗.企業CD = M_企業.企業CD " _
					 & "GROUP BY M_企業仕入先.企業CD,M_企業.企業略称 " _
					 & "ORDER BY M_企業仕入先.企業CD "
					 
		end if
	
		select case cfMkArraySearchData(apstrSql,aglngKigyoCnt,agstrKigyoData,True)
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			call asDisplayMsg(8)
			exit function
		end select
	
	else
		aglngKigyoCnt = 1
		redim agstrKigyoData(1,0)
		agstrKigyoData(0,0) = aglngKigyoCd
		agstrKigyoData(1,0) = Session("wk_ComName")
	end if
	
	afGetKigyoCd = true
	
End function
%>
<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/14 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************

%>
<script Language="JavaScript">
<!--

//企業変更
function afChangeKigyo(apIdx)
{
	csChgSecondListValue(frmKakunin.hidTenpoCd,frmKakunin.hidKigyoCd.selectedIndex,apIdx,false,false,valTenpo,txtTenpo,cntTenpo,null,true);
}

//-->
</script>
<%
End Sub
%>