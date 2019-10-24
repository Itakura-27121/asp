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
'*  版数　　　　　: 001
'*  機能概要　　　: ﾚｼﾞ明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	Dim agintIndx 			'カウンタ
	Dim agstrTenpoM()		'検索結果データ
	Dim agintTenpoCnt		'検索データ総数
	Dim agstrKindM()		'検索結果データ
	Dim agintKindCnt		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintTenpoCd		'店舗CD
	Dim agintRejiCd			'ﾚｼﾞCD
	Dim agstrTenpoNm		'店舗名称
	Dim agstrRejiNm			'ﾚｼﾞ名称
	Dim agintKindCd			'ﾚｼﾞ種類CD
	Dim agstrKindNm			'ﾚｼﾞ種類名称
	Dim agintOrderKbn		'ｵｰﾀﾞﾘﾝｸﾞ区分
	Dim agstrRejiPath		'ﾚｼﾞﾊﾟｽ
	Dim agstrSvPath			'ｻｰﾊﾞｰﾊﾟｽ
	dim apintRecCont
	
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintTenpoCd = Request("selTenpoCd")	'店舗CD
	agintRejiCd = Request("txtRejiCd")		'ﾚｼﾞCD
	agstrTenpoNm = Request("hidTenpoNm")	'店舗名称
	agstrRejiNm = Request("hidRejiNm")		'ﾚｼﾞ名称
	agintKindCd = Request("selKindCd")		'ﾚｼﾞ種類CD
	agstrKindNm = Request("hidKindNm")		'ﾚｼﾞ種類名称
	agintOrderKbn = Request("selOrdKbn")	'ｵｰﾀﾞﾘﾝｸﾞ区分
	agstrRejiPath = Request("txtRejiPath")	'ﾚｼﾞﾊﾟｽ
	agstrSvPath = Request("txtSvPath")		'ｻｰﾊﾞｰﾊﾟｽ
	
	'フェイズ設定
	apintPhase = Request("hidPhase")

	select Case apintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録,登録ｷｬﾝｾﾙ,複写登録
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>

	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	<%
		call csFuncIsBlank
		call csFuncIsCode
		call csFuncIsNumeric
		call csFuncToHankaku
		call csFuncChkLength
		call csFuncChkSQL
		call csFuncChkZenkaku
	%>
	//コードチェック
	function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
	{
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
		if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	}
	//文字チェック
	function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
	{
		if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
		csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
		if (apblnZen==true){
			if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
			}
	}
	//更新データチェック
	function afChkKakunin()
	{
		if (afChkStrBlk(frmKakunin.hidRejiNm,'レジ名称',20,true)==false){return false};
		if (afChkStrBlk(frmKakunin.txtRejiPath,'レジパス',50,true)==false){return false};
		if (afChkStrBlk(frmKakunin.txtSvPath,'売上ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ',50,false)==false){return false};
		return true;
	}
	//新規登録＆複写登録データチェック
	function afChkShinki()
	{
		//ﾁｹｯﾄCDチェック
		if (afChkCode(frmKakunin.txtRejiCd,'レジコード',4,true,1)==false){return false;}
		if (afChkKakunin()==false){return false;}
		return true;	
	}
	//名称ｾｯﾄ
	function afSetName()
	{
		//ｵｰﾀﾞﾘﾝｸﾞ区分の取得
		document.frmKakunin.hidOrdKbnNm.value = document.frmKakunin.selOrdKbn[document.frmKakunin.selOrdKbn.selectedIndex].text;
		//レジ種類の取得
		document.frmKakunin.hidKindNm.value = document.frmKakunin.selKindCd[document.frmKakunin.selKindCd.selectedIndex].text;
	}	
	//-->
	</script>
<%
end Sub
%>

<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp		'検索結果格納変数

on error resume next

	'M_店舗存在チェック
	xStr ="SELECT 店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd
	aplngTemp = cfGetSearchData(xStr,agstrTenpoNm,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'SQL文作成
	xStr = "SELECT M_店舗.店舗CD, M_店舗.店舗名称, M_売上ﾚｼﾞ管理.ﾚｼﾞCD, M_売上ﾚｼﾞ管理.ﾚｼﾞ名称," & _
	       "M_売上ﾚｼﾞ管理.ﾚｼﾞ種類,M_売上ﾚｼﾞ管理.ｵｰﾀﾞﾘﾝｸﾞ区分,M_売上ﾚｼﾞ管理.ﾚｼﾞﾊﾟｽ,M_売上ﾚｼﾞ管理.売上ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ " & _
		   "FROM M_売上ﾚｼﾞ管理,M_店舗 " & _
		   "WHERE M_売上ﾚｼﾞ管理.店舗CD = M_店舗.店舗CD AND M_売上ﾚｼﾞ管理.企業CD = M_店舗.企業CD " & _
		   "AND M_売上ﾚｼﾞ管理.企業CD = " & aglngKigyoCd & " AND M_売上ﾚｼﾞ管理.店舗CD = " & agintTenpoCd  & " AND M_売上ﾚｼﾞ管理.ﾚｼﾞCD = " & agintRejiCd

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(2)
		else
			agstrTenpoNm = objRS("店舗名称")			'店舗名称
			agstrRejiNm = objRS("ﾚｼﾞ名称")			'ﾚｼﾞ名称
			agintKindCd = objRS("ﾚｼﾞ種類")			'ﾚｼﾞ種類CD
			agintOrderKbn = objRS("ｵｰﾀﾞﾘﾝｸﾞ区分")	'ｵｰﾀﾞﾘﾝｸﾞ区分
			agstrRejiPath = objRS("ﾚｼﾞﾊﾟｽ")			'ﾚｼﾞﾊﾟｽ
			agstrSvPath = objRS("売上ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")	'ｻｰﾊﾞｰﾊﾟｽ
			
			'データベース接続解除
			call cfCloseDatabase

			call asMeisaiHTML
			exit sub
		end if
	end if
	

	'データベース接続解除
	call cfCloseDatabase
end sub
%>
	
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

	xStr = "SELECT 種類CD,種類名称 FROM M_ﾚｼﾞ種類 ORDER BY 種類CD "

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintKindCnt,agstrKindM,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select


	'HTML作成
	call asHTML_HEADDER
	%>
	<body onLoad="frmKakunin.hidRejiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="500px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
						<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>">
						<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNM %>"></td></tr>
				<tr>
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">レジコード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintRejiCd %></label>
						<input type="hidden" name="txtRejiCd" value="<% = agintRejiCd %>"></td></tr>
<%
					call asCommonHTML
%>
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
				<tr>
					<td align="center">
						<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;if(afChkKakunin()){afSetName();frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
					<td align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td>
					<td align="center">
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;afSetName();frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asCommonHTML()
'************************************************************************
'*  関数名　　: asCommonHTML
'*  版数　　　: 001
'*  機能概要　: 共通HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
				<tr>
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">レジ名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					   <input name="hidRejiNm" value="<% = agstrRejiNm %>" style="HEIGHT: 22px; WIDTH:215px" maxlength="20">
					   <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>  
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">レジ種類</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="KindList" name="selKindCd" style="WIDTH:215px">
<%
					call csMakeList(agstrKindM,0,1,agintKindCd,false,agintKindCnt)
%>
						</select>
						<input type="hidden" name="hidKindNm"></td></tr>
				<tr>
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">オーダリング区分</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="selOrdKbnid" name="selOrdKbn" style="WIDTH:70px">
<%				if cint(agintOrderKbn) = 0 then		
%>						<option value="0" selected>なし</option>	
						<option value="1" >あり</option>				<%
				else				
%>						<option value="0" >なし</option>	
						<option value="1" selected>あり</option>		<%
				end if
%>						</select>
						<input type="hidden" name="hidOrdKbnNm"></td></tr>
				<tr>
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">レジパス</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtRejiPath" value="<% = agstrRejiPath %>" style="HEIGHT: 22px; WIDTH:300px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">売上データサーバーパス</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtSvPath" value="<% = agstrSvPath %>" style="HEIGHT: 22px; WIDTH:300px" maxlength="50"></td></tr>
<%
End sub
%>
<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 新規登録/複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成

	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd '  & " AND 店舗区分 = 0"
	xStr = xStr & " ORDER BY 店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpoM,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(8)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select
	
	'種類M取得
	xStr = "SELECT 種類CD,種類名称 FROM M_ﾚｼﾞ種類 ORDER BY 種類CD "

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintKindCnt,agstrKindM,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	'HTML作成
	call asHTML_HEADDER
	%>
	<body onLoad="frmKakunin.selTenpoCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="500px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selTenpoCd" style="WIDTH:215px">
<%
					call csMakeList(agstrTenpoM,0,1,agintTenpoCd,false,agintTenpoCnt)
%>
						</select>
						<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNM %>"></td></tr>				
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">レジコード</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtRejiCd" style="text-align:right" value="<%=agintRejiCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
<%
					call asCommonHTML
%>
				</table>

			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;frmKakunin.hidTenpoNm.value=frmKakunin.selTenpoCd[frmKakunin.selTenpoCd.selectedIndex].text;if(afChkShinki()){afSetName();frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp		'検索結果格納変数
Dim aplngTemp		'検索結果
Dim apintRecCont	'更新レコード件数

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(0)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = "  & agintTenpoCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select

	'データ存在チェック
	xStr ="SELECT ﾚｼﾞCD FROM M_売上ﾚｼﾞ管理"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾚｼﾞCD = " & agintRejiCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(2)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	xStr = " UPDATE M_売上ﾚｼﾞ管理 SET" & _
		   " ﾚｼﾞ名称 = '" & agstrRejiNm & "'" & _
		   ",ﾚｼﾞ種類 = " & agintKindCd & _
		   ",ｵｰﾀﾞﾘﾝｸﾞ区分 = " & agintOrderKbn & _
		   ",ﾚｼﾞﾊﾟｽ = '" & agstrRejiPath & "'" & _
		   ",売上ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ = '" & agstrSvPath & "'" & _
		   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
		   ",更新日付 = '" & cfSetDatetime() & "'" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 店舗CD = " & agintTenpoCd & _
		   " AND ﾚｼﾞCD = " & agintRejiCd	
			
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
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintRecCont	'更新レコード件数

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="DELETE FROM M_売上ﾚｼﾞ管理 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾚｼﾞCD = " & agintRejiCd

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
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp		'検索結果格納変数
Dim aplngTemp		'検索結果
Dim apintRecCont	'更新レコード件数

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(0)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = "  & agintTenpoCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	
	'データ重複チェック
	xStr ="SELECT ﾚｼﾞCD FROM M_売上ﾚｼﾞ管理"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾚｼﾞCD = " & agintRejiCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_SUCCESS
		call asDisplayMsg(3)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	xStr=" INSERT INTO M_売上ﾚｼﾞ管理 (企業CD,店舗CD,ﾚｼﾞCD,ﾚｼﾞ名称," & _
		 " ﾚｼﾞ種類,ｵｰﾀﾞﾘﾝｸﾞ区分,ﾚｼﾞﾊﾟｽ,売上ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,ﾕｰｻﾞID,更新日付) " & _
		 "VALUES ( " & aglngKigyoCd & "," & agintTenpoCd & "," & agintRejiCd & _
		 ",'" & agstrRejiNm & "'," & agintKindCd & "," & agintOrderKbn & _
		 ",'" & agstrRejiPath & "','" & agstrSvPath & "'" & _
		 ",'"& Session("LogonID") & "','" & cfSetDatetime() & "'" & ")"
		
	'SQL実行
	objConn.EXECUTE xStr,apintRecCont
		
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 0
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザによりデータが削除されています"
	case 1
		apstrMsg = "店舗コード「" & agintTenpoCd & "」は、他のユーザによりデータが削除されています"
	case 2
		apstrMsg = "レジコード「" & agintRejiCd & "」は、他のユーザによりデータが削除されています"
	case 3
		apstrMsg = "レジコード「" & agintRejiCd & "」は登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "種類マスタが登録されていません"
	case 8
		apstrMsg = "店舗マスタが登録されていません"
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
<%
	if apintMsgCd=3 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>">
					<input type="hidden" name="txtRejiCd" value="<% = agintRejiCd %>">
					<input type="hidden" name="hidRejiNm" value="<% = agstrRejiNm %>">
					<input type="hidden" name="selKindCd" value="<% = agintKindCd %>">
					<input type="hidden" name="selOrdKbn" value="<% = agintOrderKbn %>">
					<input type="hidden" name="txtRejiPath" value="<% = agstrRejiPath %>">
					<input type="hidden" name="txtSvPath" value="<% = agstrSvPath %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

