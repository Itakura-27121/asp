<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : ?H?T?E?d?u?????U?A?i?I???o?a?E?d?i?￢
'*  備考        :
'*  更新履歴    : 2001/04/11 Ver 001 ?A???d001?A?・?e  by ???I
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2003/10/10 Ver 3.10.10 部門対応 by 山村
'*              : 2003/12/22 Ver 3.12.22 抽出条件追加対応 by toho大森
'*              : 2004/08/23 Ver 4.8.23 抽出条件追加(仕入先)対応 by 山村
'*              : 2009/03/09 Rev 9.3.9 ストアド移行＆AR2.0対応 by 鈴木
'*              : 2010/04/22 Rev 10.4.22 入力チェック追加 by 田坂
'*              : 2010/04/22 Rev 10.4.22 実績種別に[平均単価]追加 by 田坂
'*              : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraMeisai.location.href="../null.asp";
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vKigyoCd, vKitenbi,vFCkbn)
{
	afjWinClose();
	if(vFCkbn == 3){
		var jKigyouCd = ''
	}
	else{
		var jKigyouCd = frmSearch.selKigyo.options[frmSearch.selKigyo.selectedIndex].value
	}
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmSearch.selDataTenpo', vKigyoCd, vKitenbi, "", vFCkbn, jKigyouCd, undefined, 12)
}

//検索条件入力チェック
function afChkSearch()
{
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtSyokuzaiCdF" %>
	<% csChkSQL "document.frmSearch.txtSyokuzaiCdT" %>
	<% csChkSQL "document.frmSearch.txtSyokuzaiNm" %>
	
	//全角から半角へ変更
	<% csToHankaku "document.frmSearch.txtSyokuzaiCdF" %>
	<% csToHankaku "document.frmSearch.txtSyokuzaiCdT" %>
	
	//食材コードチェック
	if (frmSearch.txtSyokuzaiCdF.value != ""){
	    <% csChkSyokuzaiCd "document.frmSearch.txtSyokuzaiCdF","食材コード(From)" %>
	}
	if (frmSearch.txtSyokuzaiCdT.value != ""){
	    <% csChkSyokuzaiCd "document.frmSearch.txtSyokuzaiCdT","食材コード(To)" %>
	}

	//大小比較チェック(文字列が含まれる可能性があるのでcsNumcompareは使わない)
	if (frmSearch.txtSyokuzaiCdF.value !="" && frmSearch.txtSyokuzaiCdT.value !="") {
	    if (frmSearch.txtSyokuzaiCdF.value > frmSearch.txtSyokuzaiCdT.value){
	        alert("範囲指定が誤っています");
	    		frmSearch.txtSyokuzaiCdF.focus();
	    	return false;
	    }
	}
	return true;
}

<%
	If (Right(SESSION("PROCID"),1) = "1" or Right(SESSION("PROCID"),1) = "2") Then
%>
// FCジー企業変更
function ajChgZeeKigyoCd(xIdxFcZee)
{
	csChgSecondListValue(frmSearch.selDataTenpo,xIdxFcZee,null,false,true,valTenpo,txtTenpo,cntTenpo);
	for (var apIdx = 0; apIdx < frmSearch.selDataTenpo.length; apIdx++) {
		frmSearch.selDataTenpo[apIdx].selected = false;
	}
	frmSearch.selDataTenpo[0].selected = true;
	
	csChgSecondListValue(frmSearch.selDataBunrui,xIdxFcZee,null,false,true,valBunrui,txtBunrui,cntBunrui);
	for (var apIdx = 0; apIdx < frmSearch.selDataBunrui.length; apIdx++) {
		frmSearch.selDataBunrui[apIdx].selected = false;
	}
	frmSearch.selDataBunrui[0].selected = true;
	
	csChgSecondListValue(frmSearch.selShiire,xIdxFcZee,null,false,true,valShiire,txtShiire,cntShiire);
	for (var apIdx = 0; apIdx < frmSearch.selShiire.length; apIdx++) {
		frmSearch.selShiire[apIdx].selected = false;
	}
	frmSearch.selShiire[0].selected = true;
	if (xIdxFcZee == 0) {
		frmSearch.selDataBunrui.disabled = true;
	} else {
		frmSearch.selDataBunrui.disabled = false;
	}
}
<%
	End If
%>

// 初期化処理
function afInitialize()
{
<%
	If (Right(SESSION("PROCID"),1) = "1" or Right(SESSION("PROCID"),1) = "2") Then
		Response.Write vbTab & "ajChgZeeKigyoCd(0);"
	End If
%>	document.frmSearch.ShiireFrom_Year.focus();
}

//-->
</script>
</head>

<%
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngTenpoCd			'引継店舗CD
	Dim agintTenpoKbn			'店舗区分（4：店舗 3:本部）
    Dim agboolBumonFlg		    '部門存在フラグ
	
'グローバル定数定義
'agstrFCZeeData用
Const IDXZ_KigyoCd = 0		'企業CD
Const IDXZ_KigyoCd2 = 2		'企業CD2
'agarrTenpoDataTbl用
Const IDXT_KigyoCd = 0		'企業CD
Const IDXT_KigyoCd2 = 3		'企業CD2
Const IDXT_KigyoTenpoCd = 1	'企業店舗CD
Const IDXT_TenpoNm = 2		'店舗名称
'agstrDaibunruiData用
Const IDXD_KigyoCd = 0		'企業CD
Const IDXD_BunruiCd = 1		'大分類CD
Const IDXD_BunruiNm = 2		'大分類名称
'agstrShiiresakiData用
Const IDXS_KigyoCd = 0		'企業CD
Const IDXS_ShiireCdNm = 1	'仕入先CD.仕入先略称
Const IDXS_ShiireNm = 2		'仕入先略称
Const IDXS_ForOrder = 3		'ForOrder(仕入先CD)


Dim aglngKigyoCnt			'企業検索結果データ
Dim agstrKigyoData()		'企業検索データ総数
Dim agstrKigyoResult
Dim agarrTenpoDataTbl()		'検索結果(店舗)データ
Dim aglngTenpoCnt			'検索結果(店舗)件数
Dim agstrTenpoData
Dim agstrDaibunruiData()	'検索結果(大分類)データ
Dim aglngDaibunruiCnt		'検索結果(大分類)件数
Dim agstrShiiresakiData()	'検索結果(仕入先)データ
Dim aglngShiiresakiCnt		'検索結果(仕入先)件数
Dim apstrKitenbi			'基点日
Dim apstrSvrUserId			'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

	'メイン
	call asMain

Sub asMain()
Dim xCols1				'一時値(実績種別のcolspan)

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session変数取得
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	apstrSvrUserId = Session("LogonId")
	agintTenpoKbn = SESSION("WK_COMTYPE")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．月度初日、月度最終日取得
'	If Not(afGet_Kessan()) Then
'		Call cfCloseDatabase
'		Exit Sub
'	End If
	
	'M_企業を検索し、データを配列に格納
	If (Right(SESSION("PROCID"),1) = "1" or Right(SESSION("PROCID"),1) = "2") Then
		If Not(afGetKigyoM()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．本部ユーザの場合→M_店舗を検索し、データを配列に格納
	If agintTenpoKbn <> 4 Then
		If Not(afGet_TenpoM()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．部門存在チェック
	If Not(afGet_BumonM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．M_大分類を検索し、データを配列に格納
	If Not(afGet_DaibunruiM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．M_企業仕入先を検索し、データを配列に格納
	If Not(afGet_ShiiresakiM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase

	'第１・２コンボボックス作成
	If (Right(SESSION("PROCID"),1) = "1" or Right(SESSION("PROCID"),1) = "2") Then
		cgstrSecondValueNm	= "valTenpo"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtTenpo"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntTenpo"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agarrTenpoDataTbl,cgintSecond)		'配列セット(第２コンボボックス：店舗)
		if Right(SESSION("PROCID"),1) = "1" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXT_KigyoCd,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXT_KigyoCd2,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		end if

		cgstrSecondValueNm	= "valBunrui"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtBunrui"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntBunrui"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrDaibunruiData,cgintSecond)	'配列セット(第２コンボボックス：大分類)
		if Right(SESSION("PROCID"),1) = "1" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		end if
		cgstrSecondValueNm	= "valShiire"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtShiire"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntShiire"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrShiiresakiData,cgintSecond)	'配列セット(第２コンボボックス：仕入先)
		if Right(SESSION("PROCID"),1) = "1" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXS_KigyoCd,IDXS_ForOrder,IDXS_ShiireNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXS_KigyoCd,IDXS_ForOrder,IDXS_ShiireNm)	'配列セット
		end if
		'JavaScript関数csChgSecondListValue生成
		Call csChgSecondListValue
	End If

    '実績種別のcolspan設定
	If (Right(SESSION("PROCID"),1) = "1" or Right(SESSION("PROCID"),1) = "2") Then
        xCols1 = 3
    Else
        xCols1 = 1
	End If
    
%>
<center>
<body onload="afInitialize();document.frmSearch.ShiireFrom_Year.focus();" onunload="afjWinClose();">
	<table height=100%>
	<tr><td align="center" valign="center">
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" >
			<table border="1" width="680px" cellspacing="1" cellpadding="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<%'============== 仕入日 ==============%>
			<tr height="23px">
			<%
				Call asSet_Shiire
			%>
			</tr>
	<%'============== 出力単位 ==============%>
	<%If agintTenpoKbn <> "4" Then %>				
			<tr height="23px">
			<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
				<font color="white">出力単位</font>
			</td>
			<td nowrap width="140px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<input type="radio" name="radTani_T" value="0" checked onclick="idChikukei.innerText='地区計'">地区別
				<input type="radio" name="radTani_T" value="1" onclick="idChikukei.innerText='業態計'">業態別
			</td>
	<%End if %>
	<%'============== 明細単位 ==============%>
	<%If agboolBumonFlg = True Then %>		
			<td width="60px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
				<font color="white">明細単位</font>
			</td>
		<%If agintTenpoKbn <> "4" Then %>
			<td width="350px" nowrap  bgcolor="<% = PURCHASE_TABLE_FIELD %>">
		<%Else %>
			<td nowrap  bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=3>
		<%End If %>
				<input type="radio" name="rdoMeisai" value="0" checked onclick="hidBumon.value=0">店舗
				<input type="radio" name="rdoMeisai" value="1" onclick="hidBumon.value=1">部門
				<input type="radio" name="rdoMeisai" value="2" onclick="hidBumon.value=2">店舗/部門
		<%If agintTenpoKbn <> "4" Then %>
				<input type="radio" name="rdoMeisai" value="3" onclick="hidBumon.value=3">無
			</td></tr>
		<%End If %>
	<%Else %>
		<%If agintTenpoKbn <> "4" Then%>		
			<td width="40px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
				<font color="white">明細</font>
			</td>
			<td width="350px" nowrap  bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<input type="radio" name="rdoMeisai" value="0" checked onclick="hidBumon.value=0">有
				<input type="radio" name="rdoMeisai" value="3" onclick="hidBumon.value=3">無
			</td></tr>
		<%Else %>
				<input type="hidden" name="rdoMeisai" value="0">
			</td></tr>
		<%End If %>
	<%End If%>
	<%'============== 地区計 ==============%>
	<%If agintTenpoKbn <> "4" Then%>				
			<tr height="23px">
				<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
					<font color="white" id="idChikukei">地区計</font>
				</td>
				<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input type="radio" name="rdoChiku" value=0 checked onclick="hidChiku.value=0">有
					<input type="radio" name="rdoChiku" value=1 onclick="hidChiku.value=1">無
				</td>
				<td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">総合計</font>
				</td>
				<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					<input type="radio" name="rdoHyouji" value="0" checked onclick="hidGokei.value=0">有
					<input type="radio" name="rdoHyouji" value="1" onclick="hidGokei.value=1">無
				</td>
			</tr>
	<%End If%>
	<%'============== 実績種別 ==============%>
			<tr height="23px">
				<td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">実績種別</font></td>
				<td width="180px" nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan = "<% =xCols1 %>">
					<input type="radio" name="radJiseki" value="0" checked>金額
					<input type="radio" name="radJiseki" value="1">数量
					<input type="radio" name="radJiseki" value="2">平均単価
				</td>
	<%'============== 企業(R) ==============%>
<%
	If Right(SESSION("PROCID"),1) = "1" Then
%>		<tr>
			<td WIDTH="70px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">企業(R)</font>
			</td>
			<td BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<select name="selKigyo" style="width:100%" onchange="afjWinClose();ajChgZeeKigyoCd(this.selectedIndex)">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
				</select>
			</td>

	<%'============== 企業(E) ==============%>
<%
	Elseif Right(SESSION("PROCID"),1) = "2" then
%>		<tr>
			<td WIDTH="70px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">企業(E)</font>
			</td>
			<td BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<select name="selKigyo" style="width:100%" onchange="afjWinClose();ajChgZeeKigyoCd(this.selectedIndex)">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
				</select>
			</td>

<%
	Else
%>		<input type="hidden" name="selKigyo" value="">
<%
	End If
%>

				
	<%'============== 仕入先 ==============%>
				<td width="40px" nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">仕入先</font></td>
				<td width="265px" nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
					<select name="selShiire" style="HEIGHT: 20px; WIDTH: 100%">
		<%
			Call csMakeList(agstrShiiresakiData,3,2,null,true,aglngShiiresakiCnt)
		%>
					</select>
					</td>
			</tr>
	<%'============== 食材大分類 ==============%>
			<tr height="23px">
					<%
					Call asSet_DataBunrui()
					%>
	<%'============== 店舗 ==============%>
	<%If agintTenpoKbn <> "4" Then%>
					<input type="hidden" name="hidHonbu" value="1">
					<%
					Call asSet_DataTenpo()
					%>
	<%Else%>
				<td nowrap align=center  bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=2>
					<input type="hidden" name="hidHonbu" value="0">
					<input type="hidden" name="selDataTenpo" value="<%=Session("wk_BrcCD")%>"></td>
					<input type="hidden" name="rdoHyouji" value="1">
					<input type="hidden" name="rdoChiku" value="1">
					<input type="hidden" name="radTani_T" value="0">
	<%End If%>
			</tr>
	<%'============== 食材ｺｰﾄﾞ ==============%>
			<tr height="23px">
				<td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">食材コード</font></td>
				<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="3">
					<input type="text" name="txtSyokuzaiCdF" maxlength="13" style="WIDTH:120px">～
					<input type="text" name="txtSyokuzaiCdT" maxlength="13" style="WIDTH:120px"></td>
	<%'============== 食材名称 ==============%>
			<tr>
				<td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
					<font color="white">食材名称</font></td>
				<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
					＊<input type="text" name="txtSyokuzaiNm" maxlength="50" style="WIDTH:200px">＊</td>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" align="center">
	<%'============== 入力リセット ==============%>
	<%If agintTenpoKbn <> "4" Then%>				
				<input type="button" value="入力リセット" style="HEIGHT:23px; WIDTH:80px" id="reset1" name="btnReset" onclick="reset();afInitialize();idChikukei.innerText='地区計';afjWinClose();">
	<%Else	%>
				<input type="button" value="入力リセット" style="HEIGHT:23px; WIDTH:80px" id="reset1" name="btnReset" onclick="reset();afjWinClose();">
	<%End If%>								
		</td></tr></table>
		
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">	<!--検索画面での企業CDからvalueが設定-->
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">	<!--検索画面での店舗CDからvalueが設定-->
		<input type="hidden" name="hidTani">		<!--検索画面での出力単位からvalueが設定-->
		<input type="hidden" name="hidYear">		<!--検索画面での仕入日年（From）-->
		<input type="hidden" name="hidMonth">		<!--検索画面での仕入日月（From）-->
		<input type="hidden" name="hidselBunruiCnt" value=1><!--指定分類数-->
		<input type="hidden" name="hidselTenpoCnt"  value=1>	<!--指定店舗数-->
		<input type="hidden" name="hidBumon" value="0">
		<input type="hidden" name="hidChiku" value="0">
		<input type="hidden" name="hidGokei" value="0">
		</form>
		
	</td></tr></table>
	
</body>
</center>
</html>
	<%
	Call csOpenTenpoSubWinS_multiChk
end sub

function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
	Dim xSql 
	Dim aplngIndex
				
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	select case Right(Session("PROCID"),1)
		case "1"
			agstrKigyoResult = cfGetKigyoR(aglngKigyoCd, apstrKitenbi, "", aglngKigyoCnt, agstrKigyoData, false)
		case "2"
			agstrKigyoResult = cfGetKigyoE(aglngKigyoCd, apstrKitenbi, "", aglngKigyoCnt, agstrKigyoData, false)
	end select

	select case agstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description , "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
	end select
		
	afGetKigyoM = true	'戻値セット
	
end function

Function afGet_TenpoM()
'************************************************************************
'*  関数名      : function afGet_TenpoM()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴　  : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx
Dim xTo
Dim xToday
Dim xGatsudo
Dim xTemp
Dim xTempData()
	
	afGet_TenpoM = False

	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_TenpoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		exit function
	end select

	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)
	
	Dim agintResult
	'SQL文作成
	select case Right(Session("PROCID"),1)
	case "0"
		agintResult = cfGetTenpo(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "1" 
		agintResult = cfGetTenpoR(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "2" 
		agintResult = cfGetTenpoE(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "3" 
		agintResult = cfGetTenpoSVR(aglngKigyoCd, apstrSvrUserId, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	end select	
	select case agintResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_TenpoM(list.asp):" & err.Description, "Error",Session("PROCID"))
			call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			call asErrorHTML(2)
			Exit Function
	End Select
	
	select case Right(Session("PROCID"),1)
	case "3" 
		'全取得企業CD+店舗CDのCSVを生成
		agstrTenpoData = ""
		For xIdx = 0 To aglngTenpoCnt - 1
			If agstrTenpoData <> "" Then
				agstrTenpoData = agstrTenpoData & ","
			End If
			agstrTenpoData = agstrTenpoData & "'" & Trim(CStr(agarrTenpoDataTbl(0,xIdx))) & "'"
		Next
	end select	

	afGet_TenpoM = True
	
end function

Function afGet_BumonM()
'************************************************************************
'*  関数名      : Function afGet_BumonM()
'*  版数        : 001
'*  機能概要    : 部門マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴　  : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
	
	afGet_BumonM = False
	
	'SQL文
	select case Right(Session("PROCID"),1)
	case "0"
		xSql = "Select 企業CD from M_部門 where 企業CD=" & aglngKigyoCd 
	case "1"
		xSql = "Select M_部門.企業CD from M_部門" 
		xSql = xSql & " INNER JOIN M_店舗" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
	case "2"
		xSql = "Select M_部門.企業CD from M_部門" 
		xSql = xSql & " INNER JOIN M_店舗" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR    M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
	case "3"
		xSql = "Select M_部門.企業CD from M_部門" 
		xSql = xSql & " INNER JOIN M_店舗" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"

	end select
	
	'検索データの取得
	xResult = cfGetSearchData(xSql,xTemp,False)
	Select Case xResult
	Case SQL_DATA_NONE
	'データ無し処理
		agboolBumonFlg=False
	Case SQL_NG
	'DBエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_BumonM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	Case Else
		agboolBumonFlg=True
	End Select
	
	afGet_BumonM = True
	
End Function


Function afGet_DaibunruiM()
'************************************************************************
'*  関数名      : Function afGet_DaibunruiM()
'*  版数        : 001
'*  機能概要    : 検索条件の大分類データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴　  : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
Dim xSql
Dim xResult
	
	afGet_DaibunruiM = False
	
	'SQL文
	select case Right(Session("PROCID"),1)
	case "0"
	'SQL文
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "1"
		xSql = "SELECT M_大分類.企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "2"
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "3"
		xSql = "SELECT CASE WHEN M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & " THEN 0"
		xSql = xSql & " ELSE M_店舗.企業CD"
		xSql = xSql & " END AS 企業CD"
		xSql = xSql & ",M_大分類.大分類CD"
		xSql = xSql & ",M_大分類.大分類名称"
		xSql = xSql & " FROM M_大分類"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " M_店舗 "
		xSql = xSql & " ON M_大分類.企業CD = M_店舗.企業CD"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       CASE WHEN M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & "            THEN 0"
		xSql = xSql & "            ELSE M_店舗.企業CD"
		xSql = xSql & "        END"
		xSql = xSql & "     , 大分類CD"
		xSql = xSql & "     , 大分類名称"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       CASE WHEN M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & "            THEN 0"
		xSql = xSql & "            ELSE M_店舗.企業CD"
		xSql = xSql & "        END"
		xSql = xSql & "     , 大分類CD"
	end select
	'検索データの取得
	'Call asHTMLDEBUGtextarea("M_大分類検索", xSql, 60, 8, True)
	xResult = cfMkArraySearchData(xSql,aglngDaibunruiCnt,agstrDaibunruiData,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		call asErrorHTML(1)
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_DaibunruiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End Select
	
	afGet_DaibunruiM = True
	
End Function

Function afGet_ShiiresakiM()
'************************************************************************
'*  関数名      : Function afGet_ShiiresakiM()
'*  版数        : 001
'*  機能概要    : 検索条件の仕入先データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴　  : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
Dim xSql
Dim xResult
	
	afGet_ShiiresakiM = False
	
	'SQL文
	select case Right(Session("PROCID"),1)
	case "0"
		xSql = "SELECT (CASE M_企業仕入先.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_企業仕入先.企業CD END) AS 企業CD"
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "1"
		xSql = "(SELECT 0 AS 企業CD,CONVERT(varchar,仕入先CD) + '.' + 仕入先略称,仕入先略称,仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY 仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " UNION"
		xSql = xSql & "(SELECT"
		xSql = xSql & " M_企業仕入先.企業CD"
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "2"
		xSql = "(SELECT -99 AS 企業CD,CONVERT(varchar,仕入先CD) + '.' + 仕入先略称,仕入先略称,仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY 仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " UNION"
		xSql = xSql & "(SELECT"
		xSql = xSql & " (CASE M_企業仕入先.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_企業仕入先.企業CD END) AS 企業CD"
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "3"
		xSql = "SELECT 0 AS Dummy"	'配列の数をGSR190にそろえる為
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"
		xSql = xSql & " GROUP BY 仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY ForOrder"

	end select
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,aglngShiiresakiCnt,agstrShiiresakiData,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		call asErrorHTML(3)
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_ShiiresakiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End Select
	
	afGet_ShiiresakiM = True
	
End Function

%>

<%
Sub asSet_Shiire()
'************************************************************************
'*  関数名　　    : Sub asSet_Shiire() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の仕入日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2001/04/11 Ver 001 版数を001とする  by 白石
'*  　　　　　    : 2003/12/22 Ver 002 開始終了年月指定可能とする  by toho大森
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngFT_Year_First	'1年分期間の年始め(またぎ考慮) → 追加
	Dim aplngFT_Month_First	'1年分期間の月始め(またぎ考慮) → 追加
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-5,now))	'システム年 - 5年
	aplngYear_Last = DatePart("yyyy",now)						'システム年
	aplngFT_Year_First = DatePart("yyyy",dateadd("m",-11,now))	'システム年 - 12ヶ月(1年)
	aplngFT_Month_First = DatePart("m",dateadd("m",-11,now))	'システム月 - 12ヶ月(1年)
%>	
		<td nowrap width="70px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">仕入日</font>
		</td>
		<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=3>

		<%'開始～終了年月セット → 追加%>
		<%'開始年セット%>
			<select size="1" id="ShiireFrom_Year" name="ShiireFrom_Year" style="WIDTH: 55px">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = aplngFT_Year_First then	'システム年 - 12ヶ月(1年)%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
		<%'開始月セット%>
			<select size="1" id="ShiireFrom_Month" name="ShiireFrom_Month" style="WIDTH: 40px">
			<%
			for aplngIdx = 1 to 12
				if aplngIdx = aplngFT_Month_First then	'システム月 - 12ヶ月(1年)%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月～

		<input type="hidden" name="hidShiireFrom_Day" value="01">
		<%'終了年セット%>
			<select size="1" id="ShiireTo_Year" name="ShiireTo_Year" style="WIDTH: 55px">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
		<%'終了月セット%>
			<select size="1" id="ShiireTo_Month" name="ShiireTo_Month" style="WIDTH: 40px">
			<%
			for aplngIdx = 1 to 12
				if aplngIdx = DatePart("m",now) then	'システム月%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月まで(最大期間12ヶ月)
		<input type="hidden" name="hidShiireTo_Day" value="01">
		</td>
	<%
end sub

Sub asSet_DataBunrui()
'************************************************************************
'*  関数名　　    : Sub asSet_DataBunrui() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の大分類データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：選択なし
'*  更新履歴　    : 2001/04/11 Ver 001 版数を001とする  by 白石
'*  　　　　　    : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
	Dim Idx
	
%>	
	   <td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">食材大分類</font>
	   </td>
	   <td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<select size="3" multiple id="selDataBunrui" name="selDataBunrui" style="WIDTH: 100%">
				<option value="NOSELECT" selected>選択なし</option>
<%
					Idx = 0
					Do until Idx > ubound(agstrDaibunruiData,2)
%>
						<option value="<%=agstrDaibunruiData(1,Idx)%>"><%=agstrDaibunruiData(2,Idx)%></option>
<%						Idx = Idx + 1

					loop 
%>
			</select>
  	   </td>
	<input type="hidden" name="hidselBunruiCd" value="NOSELECT">
<%

		Idx = 0
		Do until Idx > ubound(agstrDaibunruiData,2)
%>
			<input type="hidden" name="hidselBunruiCd" value="<%= agstrDaibunruiData(1,Idx)%>">
<%			Idx = Idx + 1
		loop

end sub

Sub asSet_DataTenpo()
'************************************************************************
'*  関数名　　    : Sub asSet_DataTenpo() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の店舗データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：選択なし
'*  更新履歴　    : 2001/04/06 Ver 001 版数を001とする  by 白石
'*          　    : 2009/03/09 Ver 9.3.9 閉店店舗対応 by 鈴木
'*  　　　　　    : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************	
    Dim Idx
%>		
	   <td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">店舗名</font>
	   </td>
	   <td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<table border="0" height="100%" width="100%" cellspacing="0" cellpadding="0">
			<tr>
			<td nowrap style="WIDTH:80%">
			<select size="3" multiple id="selDataTenpo" name="selDataTenpo" style="WIDTH:100%">
				<option value="NOSELECT" selected>選択なし</option>
<%
					Idx = 0
					Do until Idx > ubound(agarrTenpoDataTbl,2)
%>
						<option value="<%=agarrTenpoDataTbl(0,Idx)%>"><%=agarrTenpoDataTbl(1,Idx)%></option>
<%						Idx = Idx + 1

					loop
%>
			</select>
			</td>
			<td nowrap style="WIDTH:20%">
<%		If Right(SESSION("PROCID"),1) = "0" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:80px;" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selDataTenpo',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>','',0);">
<%		ElseIf Right(SESSION("PROCID"),1) = "1" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:80px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',1)" style="WIDTH:65px">
<%		ElseIf Right(SESSION("PROCID"),1) = "2" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:80px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',2)" style="WIDTH:65px">
<%		ElseIf Right(SESSION("PROCID"),1) = "3" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:80px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',3)" style="WIDTH:65px">
<%		End If %>
  			</td>
			</tr>
			</table>
  	   </td>
	<input type="hidden" name="hidselTenpoCd" value="NOSELECT">
<%
		Idx = 0
		Do until Idx > ubound(agarrTenpoDataTbl,2)
%>
			<input type="hidden" name="hidselTenpoCd" value="<%= agarrTenpoDataTbl(0,Idx)%>">
<%			Idx = Idx + 1
		loop

end sub
%>

<%
Sub asErrorHTML(vIntError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vIntError:メッセージCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/23 Ver 001 版数を001とする  by 白石
'*  　　　　　: 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = vIntError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
