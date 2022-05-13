<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/dispstatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 本部発注入力の明細画面を作成
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更  by 林田
'*              : 2006/03/03 Ver 003 数量合計小数不具合対応 by toho大森
'*              : 2009/03/05 Rev 9.3.5 半製品を選択時のバグ修正 by M.Iiduka
'*              : Rev 12.6.26 発注ログ出力 by 鈴木
'*              : Rev 12.11.1 バグ修正(操作ログ出力関数でエラークリアされるため位置変更) by tamura
'*              : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_StyleSheet %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
function afSetKeisan(pjIdx){
var jKingaku;

	if (frmMeisai.txtHacchuryo.length>1){
		if(isNaN(frmMeisai.txtHacchuryo[pjIdx].value)){return;}
		jKingaku=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo[pjIdx].value)*Number(frmMeisai.hidTanka[pjIdx].value);
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku[pjIdx].innerText=jKingaku;
		frmMeisai.hidKingaku[pjIdx].value=jKingaku;
		frmMeisai.hidSuKei.value=(Number(frmMeisai.hidSuKei.value*1000)-Number(frmMeisai.hidSu_old[pjIdx].value*1000)+Number(frmMeisai.txtHacchuryo[pjIdx].value*1000))/1000;
		if (frmMeisai.txtHacchuryo[pjIdx].value==""){
			frmMeisai.hidSu_old[pjIdx].value=0;}
		else{
			frmMeisai.hidSu_old[pjIdx].value=frmMeisai.txtHacchuryo[pjIdx].value;}
		frmMeisai.hidKinkei.value=Number(frmMeisai.hidKinkei.value)-Number(frmMeisai.hidKingaku_old[pjIdx].value)+Number(frmMeisai.hidKingaku[pjIdx].value);
		frmMeisai.hidKingaku_old[pjIdx].value=frmMeisai.hidKingaku[pjIdx].value;
		ajSetKei();
		}
	else{
		if(isNaN(frmMeisai.txtHacchuryo.value)){return;}
		jKingaku=frmMeisai.hidIrisu.value*frmMeisai.txtHacchuryo.value*frmMeisai.hidTanka.value;
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku.innerText=jKingaku;
		frmMeisai.hidKingaku.value=jKingaku;
		frmMeisai.hidSuKei.value=(Number(frmMeisai.hidSuKei.value*1000)-Number(frmMeisai.hidSu_old.value*1000)+Number(frmMeisai.txtHacchuryo.value*1000))/1000;
		if (frmMeisai.txtHacchuryo.value==""){
			frmMeisai.hidSu_old.value=0;}
		else{
			frmMeisai.hidSu_old.value=frmMeisai.txtHacchuryo.value;}
		frmMeisai.hidKinkei.value=Number(frmMeisai.hidKinkei.value)-Number(frmMeisai.hidKingaku_old.value)+Number(frmMeisai.hidKingaku.value);
		frmMeisai.hidKingaku_old.value=frmMeisai.hidKingaku.value;
		ajSetKei();
		}		
}


//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKoushin.removeAttribute("disabled");
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKoushin.setAttribute("disabled", true);
}

//指定ページへ移動
function MovePage(xNum)
{
	frmMeisai.hidPageHoukou.value=1;
	frmMeisai.hidPhase.value=2;
	frmMeisai.hidRecNum.value=<% = request("selKensu")%> * (xNum - 2);
	frmMeisai.submit();
}
//次(前)ページへ移動
function NextPage(xNum)
{
	if (ChkKoushin()){
		frmMeisai.hidPageHoukou.value=xNum;
		frmMeisai.hidPhase.value=2;
		frmMeisai.submit();
	}
}
//-->
</script>
<% call csRoundNumber %>

</head>

<%

Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ
Dim agstrSQL			'SQL文
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ

Dim agstrUserId			'ﾕｰｻﾞｰID
Dim aglngKigyoCd		'引継企業コード
Dim aglngShiireCd		'仕入先コード
Dim aglngShokuzaiCd		'食材コード
Dim agstrNohinbi		'納品日
Dim agintIrisu			'入数
Dim agintID				'ID

Dim aglngKingaku		'金額
Dim agdblRuikeiHacchu	'累計発注量
Dim agdblRuikeiKingaku	'累計金額
Dim agstrMsg			'エラーメッセージ
Dim agintHacchuryo_o	'発注量（旧）
Dim agintHacchuryo_n	'発注量（新）
	
Dim aglngGyoshokuCd
Dim agstrKirikaeTime

Dim apWkTime
Dim apKamoku
Dim apKamokuNm
Dim agErrCnt
Dim agstrHyojiTbl()
Dim apHaisoCd

Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim aglngRecCnt				'検索結果データ総数

	'メイン
	call Main
	call csRoundNumber
	call cfFmtPoint
	call cfSrchWriteEndLog(false,apWkTime)
	call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectdatabase) then 
		call asErrorHTML(99)
		exit sub
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	aglngKigyoCd	= Session("Wk_ComCd")			'企業コード
	agstrUserId		= Session("LogonID")			'ﾕｰｻﾞｰID
	aglngShiireCd	= Request("hidShiireCd")		'仕入先コード
	aglngShokuzaiCd = Request("hidShokuzaiCd")		'食材コード
	agstrNohinbi	= Request("hidNohinbi")			'納品日
	agintIrisu		= ccur(Request("hidIrisu"))		'入数
	agintID			= Request("hidID")				'ID
	agstrMsg		= Request("hidMsg")				'エラーメッセージ
	aglngGyoshokuCd	= Request("hidGyoshokuCd")		'業者食材コード
	apWkTime        = Request("hidWkTime")
	apHaisoCd       = Request("selHaiso")
	if apWkTime="" then
		apWkTime=Format(now,"yyyy/mm/dd") & " " & format(now,"hh:nn:ss")
	end if
	call cfSrchWriteLog(false,apWkTime)
	apKamoku        = Request("selKamoku")
	if apKamoku<>"0" then
		apKamokuNm = Request("hidKamokuNM")
	end if
	
	agintHyojiKensu = request("selKensu")				'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー

	if Not(afGetHacchuDay) then 
		call asErrorHTML(99)
		exit sub
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	if (agstrMsg <> "") then
		call asErrorHTML(99)
		exit sub
	end if
	
	select case cstr(Request("hidPhase"))
	case "0"
		call afGetdata
	case "2"
		if afWkKoushin then
			call afGetWk
		end if
	case "9"
		if afWkKoushin then
			if Not(afUpdData) then exit sub
			if agErrCnt>0 then
				call asErrorHTML(4)
			else
				call asErrorHTML(2)
			end if
		end if
	case else
		call afGetdata
	end select
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim xBgColor
Dim xChiku
Dim xButtonBack
Dim xButtonNext
Dim xIdx
Dim xOnload

	select case agstrHyojiResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	end select

	xOnload=""
'HTML作成
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
	
<body OnLoad="CommandRedrawOK();ajSetKei();">
	
	<table width="850px" border="0" height="100%" align="center">
	<tr height="20px"><td>
		<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<div id="Layer_Top" style="position:absolute; width:100%; height:40px; z-index:2;top: 5px;">
		<!--見出し・明細部-->
		<table width="827px" BORDER="0" CELLSPACING="0" CELLPADDING="0" align="left">
		<tr height="20px"><td>
			<table WIDTH="100%" height="28px" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0" background="../../common/images/gh.gif">
			<tr height="100%" valign="bottom">
				<td NOWRAP align="left" width="150px"></td>
				<td width="100px" align="right"><%=xButtonBack%></td>
				<td NOWRAP align="center" width="300px">
					<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px">
					<tr><td NOWRAP bgcolor="<% = ORDER_table_TITLE %>" height="21px" align="center">
						<font color="white">件数：</font>
						<font color="white"><strong><% = aglngRecCnt %></strong></font>
						<font color="white">件（</font>
						<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
						<%for xIdx=1 to (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
							if xIdx = clng(aglngRecNum)/clng(agintHyojiKensu)+1 then
								%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
							else
								%><option value="<%=xIdx%>"><%=xIdx%></option><%
							end if
						next%></select>
						<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
						</font></td></tr>
					</table></td>
				<td align="left"><%=xButtonNext%></td></tr>
		</table></td></tr>
		<tr height="20px"><td>
			<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="827px" bordercolor="<% = ORDER_table_BORDERCOLOR %>" bordercolordark="<% = ORDER_table_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_table_BORDERCOLORLIGHT %>">
			<tr bgcolor="<% = ORDER_table_TITLE %>" height="18px">
				<td width="7%" align="center"><font color="white">店舗ｺｰﾄﾞ</font></td>
				<td width="26%" align="center"><font color="white">店舗名称</font></td>
				<td width="7%" align="center"><font color="white">部門ｺｰﾄﾞ</font></td>
				<td width="23%" align="center"><font color="white">部門名称</font></td>
				<td width="9%" align="center"><font color="white">発注済量</font></td>
				<td width="9%" align="center"><font color="white">発注量</font></td>
				<td width="9%" align="center"><font color="white">単価</font></td>
				<td width="10%" align="center"><font color="white">金額</font></td></tr></table>
			</td></tr></table>
		</div>		
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:86%; overflow: auto;z-index:1; top: 55px;">
		<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="827px" bordercolor="<% = ORDER_table_BORDERCOLOR %>" bordercolordark="<% = ORDER_table_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_table_BORDERCOLORLIGHT %>">
<%
		xChiku=0
		for agintI=0 to ubound(agvalTblData,2)
			if agintI mod 2 = 0 then
				xBgColor = ORDER_table_FIELD		'偶数行
			else
				xBgColor = PURCHASE_table_SYUKKA	'奇数行
			end if
			
			if clng(xChiku)<>clng(agvalTblData(0,agintI)) then
%>
		<tr height="20px" bgcolor="LightSteelBlue">
			<td width="7%" align="left" colspan="8"><b>地区名：　<% = agvalTblData(0,agintI) %> &nbsp;&nbsp;<% = agvalTblData(1,agintI) %></b></td></tr>						<!--地区-->
<%	
			end if	
'			aglngKingaku = round(ccur((ccur(agvalTblData(4,agintI)) + ccur(agvalTblData(5,agintI))) * agintIrisu * ccur(agvalTblData(7,agintI))))
'			agdblRuikeiHacchu = ccur(agdblRuikeiHacchu) + ccur(agvalTblData(5,agintI))
'			agdblRuikeiKingaku = ccur(agdblRuikeiKingaku) + ccur(aglngKingaku)
		
%>
		<tr height="23px" bgcolor="<% = xBgColor %>">
			<td width="7%" align="right"><% = agvalTblData(2,agintI) %></td>						<!--店舗CD-->
			<td width="26%" align="left"><% = cfSetSpace(agvalTblData(3,agintI)) %></td>			<!--店舗名称-->
			<td width="7%" align="right"><% = afSetNull(agvalTblData(4,agintI),1) %></td>						<!--部門CD-->
			<td width="23%" align="left"><% = cfSetSpace(agvalTblData(5,agintI)) %></td>			<!--部門名称-->			
			<td width="9%" align="right"><% = afSetNull(agvalTblData(7,agintI),1) %></td>			<!--発注済量-->			
			<td width="9%" align="right">
				<input name="txtHacchuryo" style="text-align:right;WIDTH: 100%" maxlength="9" value="<% = afSetNull(agvalTblData(6,agintI),"") %>" onblur="afSetKeisan(<%=agintI%>);"></td>							<!--発注量-->		
			<td width="9%" align="right"><% = agvalTblData(8,agintI) %>
				<input type="hidden" name="hidTanka" value="<% = agvalTblData(8,agintI) %>"></td>			<!--単価-->	
			<td width="10%" align="right">&nbsp;
				<font id="fntKingaku"><% =  agvalTblData(9,agintI)%></font>
				<input type="hidden" name="hidKingaku" value="<% = agvalTblData(9,agintI)%>"><!--金額-->
				<input type="hidden" name="hidTenpoCd" value="<%= agvalTblData(2,agintI) %>">	<!--店舗CD-->
				<input type="hidden" name="hidBumonCd" value="<%= agvalTblData(4,agintI) %>">	<!--部門CD-->
				<input type="hidden" name="hidKingaku_old" value="<% = agvalTblData(9,agintI)%>"><!--金額-->
				<input type="hidden" name="hidSu_old" value="<% = agvalTblData(6,agintI)%>"><!--金額-->
			</td>	
		</tr>
<%
			xChiku=agvalTblData(0,agintI)
		next
%>
	</table>
	</div>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidRecNum" value="<%=aglngRecNum%>">
	<input type="hidden" name="hidPageHoukou" value="0">
	<input type="hidden" name="hidWkTime" value="<% = apWkTime %>">
	<input type="hidden" name="selKamoku" value="<%=Request("selKamoku")%>">		<!--科目CD-->
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">			<!--表示件数-->
	<input type="hidden" name="radSort" value="<%=Request("radSort")%>">			<!--表示順-->
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">				<!--ﾕｰｻﾞｰID-->
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">			<!--企業CD-->
	<input type="hidden" name="hidShiireCd" value="<% = aglngShiireCd %>">			<!--仕入先CD-->
	<input type="hidden" name="hidShokuzaiCd" value="<% = aglngShokuzaiCd %>">		<!--企業食材CD-->
	<input type="hidden" name="hidNohinbi" value="<% = agstrNohinbi %>">			<!--納品日-->
	<input type="hidden" name="hidIrisu" value="<% = agintIrisu %>">			<!--入数-->
	<input type="hidden" name="hidSuKei" value="<% = agvalTblData(10,0)%>">						<!--頁方向-->
	<input type="hidden" name="hidKinkei" value="<% = agvalTblData(11,0)%>">
								
	
	</form>
	</td></tr>
	</table></center>	
	
</body>
</html>
	
<script language="JavaScript">
<!--

//更新前チェック
function ChkKoushin()
{	
	var idx;
	if (frmMeisai.txtHacchuryo.length>1){
		for (idx=0; idx<frmMeisai.txtHacchuryo.length; idx++){
			<% csIsNumeric2 "frmMeisai.txtHacchuryo[idx]","7","1" %>
			//金額桁チェック
			if (frmMeisai.hidKingaku[idx].value > 9999999){
				alert("金額桁数が制限を超えています");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;}
			if (frmMeisai.txtHacchuryo[idx].value<0){
				alert("発注量はマイナス入力できません");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;}
		}
	}else{
		<% csIsNumeric2 "frmMeisai.txtHacchuryo","7","1" %>
		if (frmMeisai.hidKingaku.value > 9999999){
			alert("金額桁数が制限を超えています");
			frmMeisai.hidKingaku.focus();
			return false;}
			if (frmMeisai.txtHacchuryo.value<0){
				alert("発注量はマイナス入力できません");
				frmMeisai.txtHacchuryo.focus();
				return false;}
	}
	parent.fraCommand.document.imgKoushin.setAttribute("disabled", true);
	return true;
}

function ajSetKei(){

	parent.fraShokuzai.idSukei.innerText=cfChgNumToStr(frmMeisai.hidSuKei.value,1);
	parent.fraShokuzai.idKinkei.innerText=cfChgNumToStr(frmMeisai.hidKinkei.value,1);
}


//-->
</script>
<% call cfChgNumToStr %>	
<%
end sub
%>

<%

function afChkDay(pKigyo,pTenpo,pChiku,pBumon,pShiire,pSDate,pPtn)
'************************************************************************
'*  関数名　　: afChkDay() 
'*  版数　　　: 001
'*  機能概要　: 指定納品日の配送ﾁｪｯｸ
'*  引数　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*　　　　　　: pChiku	  : 地区CD
'*　　　　　　: pBumon	  : 部門CD
'*　　　　　　: pShiire	  : 仕入先CD(配送部門CD) 選択無し時は0 
'*　　　　　　: pSDate	  : 指定納品日
'*　　　　　　: pPtn		  : 配送ﾊﾟﾀｰﾝCD
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp
'Index
Dim xCnt				'ﾊﾟﾀｰﾝ件数
Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
Dim xDayLoop			'加算日

'変数
Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
Dim xWkNohinDay			'納品日
Dim xChkTime			'発注締時間(発注日込)
Dim xNowTime			'ｼｽﾃﾑ日付
Dim xWeekDay			'発注曜日
Dim xNohinKbn			'当日納品区分

on error resume next
	
	afChkDay = false
	
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xCnt = 0
	xStr = "SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),店舗名称 FROM"
	xStr = xStr & " (SELECT M_配送ﾊﾟﾀｰﾝ.配送部門CD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
	xStr = xStr & " FROM M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0) M_配送ﾊﾟﾀｰﾝ設定"
	xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
	xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
	xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & " LEFT JOIN M_店舗"
	xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_店舗.企業CD"
	xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_店舗.店舗CD"
	xStr = xStr & " WHERE M_配送ﾊﾟﾀｰﾝ.企業CD=" & pKigyo
	if pShiire<>"0" then
		xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=" & pShiire
	end if
	if pPtn<>"" then
		xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=" & pPtn
	end if
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_店舗.店舗CD 配送部門CD,M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送ﾊﾟﾀｰﾝ設定"
	xStr = xStr & "   ON M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
	xStr = xStr & "  AND M_店舗.店舗CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
	xStr = xStr & " WHERE M_店舗.企業CD=" & pKigyo
		xStr = xStr & " AND M_店舗.店舗区分=2" 
	if pShiire<>"0" then
		xStr = xStr & " AND M_店舗.店舗CD=" & pShiire 
	end if
	if pPtn<>"" then
		xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD=" & pPtn
	end if
	xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & " GROUP BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,店舗名称"
	xStr = xStr & " ORDER BY 1,2"
	Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_SUCCESS
		for xRowPtn=0 to ubound(xHaisoPtn,2)
			xWkNohinDay=pSDate
			xChkTime=""
			xNohinKbn=xHaisoPtn(3,xRowPtn)
			'配送可能かﾁｪｯｸ(引数)
			if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
				agintError = 99
				exit function
			end if
			if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
				xNohinKbn=0
				if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
					agintError = 99
					exit function
				end if
			end if

			if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime then
			'締時間ﾁｪｯｸ
				afChkDay = true
				exit function
			end if
		next
	end select
			
End function

%>
<%
Sub afGetdata()
'************************************************************************
'*  関数名      : sub afGetdata()
'*  機能概要    : 企業食材マスタよりデータ取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*              : 2009/03/05 Rev 9.3.5 半製品を選択時のバグ修正 by M.Iiduka
'*              : Rev 12.6.15 発注ログ出力 by 鈴木
'************************************************************************
	Dim xSql
	Dim xTaisyo()
	Dim xCnt
	Dim xIdx
	Dim xFlg
	Dim xTenpo
	Dim xPtn
	Dim xLoopCnt
	
On Error Resume Next
	
	'操作ログ出力(検索開始)
	Call asPutUserActionLog_Search_Start(aglngShiireCd, apHaisoCd, agstrNohinbi, apKamoku, aglngShokuzaiCd, agintHyojiKensu)
	
	xSql = " SELECT M_店舗.地区CD,M_地区.地区名称,WK_食材.店舗CD,WK_食材.店舗名称,IsNull(M_部門.部門CD,0),IsNull(M_部門.部門名称,'')"
	xSql = xSql & ",CASE WHEN 新仕入先開始日>'" & agstrNohinbi & "' THEN"
	xSql = xSql & "      CASE WHEN 新単価開始日>'" & agstrNohinbi & "' THEN 店舗旧売価 ELSE 店舗新売価 END"
	xSql = xSql & " ELSE CASE WHEN 新新単価開始日>'" & agstrNohinbi & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END END"
	xSql = xSql & ",科目CD"
	xSql = xSql & ",CASE WHEN 半製品区分=1 THEN 0 ELSE CASE WHEN 新仕入先開始日>'" & agstrNohinbi & "' THEN 配送ﾊﾟﾀｰﾝCD ELSE 新配送ﾊﾟﾀｰﾝCD END END "
	xSql = xSql & ",CASE WHEN 新振替単価開始日>'" & agstrNohinbi & "' THEN 振替単価 ELSE 新振替単価 END "
	xSql = xSql & ",CASE WHEN 新振替単価開始日>'" & agstrNohinbi & "' THEN 振替単価適用区分 ELSE 新振替単価適用区分 END "
	xSql = xSql & ",半製品区分,半製品原価"
	xSql = xSql & " FROM (SELECT * FROM VM_企業店舗食材 WHERE 企業CD=" & aglngKigyoCd & " AND 企業食材CD='" & aglngShokuzaiCd & "') WK_食材"
	xSql = xSql & " LEFT JOIN M_店舗 ON WK_食材.企業CD=M_店舗.企業CD AND WK_食材.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
	xSql = xSql & " LEFT JOIN M_部門 ON M_店舗.企業CD=M_部門.企業CD AND M_店舗.店舗CD=M_部門.店舗CD"
	xSql = xSql & " LEFT JOIN M_大分類 ON WK_食材.企業CD=M_大分類.企業CD AND WK_食材.大分類CD=M_大分類.大分類CD"
	'WHERE条件
	xSql = xSql & " WHERE 配送部門CD=" & apHaisoCd
	if aglngGyoshokuCd<>"" then
		xSql = xSql & " AND CASE WHEN 新仕入先開始日>'" & agstrNohinbi & "' THEN 仕入先CD ELSE 新仕入先CD END=" & aglngShiireCd
		xSql = xSql & " AND CASE WHEN 新仕入先開始日>'" & agstrNohinbi & "' THEN 業者食材CD ELSE 新業者食材CD END='" & aglngGyoshokuCd & "'"
	end if

	'検索データの取得
	select case cfMkArraySearchData(xSql,xCnt,xTaisyo,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
	case SQL_SUCCESS
	'検索データあり
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		xTenpo=0
		xPtn=0
		xLoopCnt=0
		for xIdx=0 to ubound(xTaisyo,2)
'☆☆☆　Satus表示　☆☆☆☆
			if ubound(xTaisyo,2)/10*xLoopCnt<xIdx then
				call csSetPGSTATUS_Bar(1)
				xLoopCnt=xLoopCnt+1
			end if
'☆☆☆　Satus表示　☆☆☆☆
			if clng(xTenpo)<>clng(xTaisyo(2,xIdx)) or clng(xPtn)<>clng(xTaisyo(8,xIdx)) then
				xFlg=""
				xTenpo=xTaisyo(2,xIdx) 
				xPtn=xTaisyo(8,xIdx)
			end if
			if xFlg="" then
				xFlg=afChkDay(aglngKigyoCd,xTaisyo(2,xIdx),xTaisyo(0,xIdx),xTaisyo(4,xIdx),apHaisoCd,agstrNohinbi,xTaisyo(8,xIdx))
			end if 
			if xFlg=true then
				if cint(xTaisyo(11,xIdx))=1 then
					xTaisyo(6,xIdx)=xTaisyo(12,xIdx)
				end if
				select case cint(xTaisyo(10,xIdx))
				case 0
				'UP率
					xTaisyo(6,xIdx)=FormatNumber(ccur(xTaisyo(6,xIdx))*(1+ccur(xTaisyo(9,xIdx))/100),2,,,0)
				case 1
				'UP金額
					xTaisyo(6,xIdx)=ccur(xTaisyo(6,xIdx))+ccur(xTaisyo(9,xIdx))
				case 2
				'固定金額
					xTaisyo(6,xIdx)=xTaisyo(9,xIdx)
				end select
				
				xSql = "INSERT INTO WH_本部発注入力更新 ("
				xSql = xSql & " SESSIONID,作成日時,仕入先CD,食材CD,配送部門CD"
				xSql = xSql & ",地区CD,地区名称,店舗CD,店舗名称,部門CD,部門名称"
				xSql = xSql & ",納品日,発注済数量,発注量,単価,金額,ID,配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & ",科目CD,指定科目CD"
				xSql = xSql & " ) VALUES ("
				xSql = xSql & "'" & Session.SessionID & "','" & apWkTime & "'"
				xSql = xSql & ",0,'" & aglngShokuzaiCd & "'," & apHaisoCd
				if Request("radSort")="1" then
					xSql = xSql & ",0,''"   
				else
					xSql = xSql & "," & xTaisyo(0,xIdx) & ",'" & xTaisyo(1,xIdx) & "'"   
				end if
				xSql = xSql & "," & xTaisyo(2,xIdx) & ",'" & xTaisyo(3,xIdx) & "'"   
				xSql = xSql & "," & xTaisyo(4,xIdx) & ",'" & xTaisyo(5,xIdx) & "'"   
				xSql = xSql & ",'" & agstrNohinbi & "',0,0"
				xSql = xSql & "," & xTaisyo(6,xIdx) & ",0,'NON'," & xTaisyo(8,xIdx)
				if clng(xTaisyo(7,xIdx))=clng(apKamoku) then
					xSql = xSql & "," & xTaisyo(7,xIdx) & ",0" & ")"
				else
					xSql = xSql & "," & xTaisyo(7,xIdx) & "," & apKamoku & ")"
				end if
			
				objconn.execute xSql
				if err <> 0 then
					'call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
					call asErrorHTML(99)
					exit sub
				end if
			end if
		next
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " UPDATE WH_本部発注入力更新 SET"
		xSql = xSql & " 発注済数量=ISNULL(WK_発注済量.発注数量,0)"
		xSql = xSql & ",発注量=IsNull(WK_発注量.発注数量,0)"
		xSql = xSql & ",金額=ROUND((IsNull(WK_発注量.発注数量,0)+IsNull(WK_発注済量.発注数量,0))*" & agintIrisu & "*単価+0.49,0)"
		xSql = xSql & ",ID=IsNull(CONVERT(VARCHAR,WK_発注量.ID),'NEW')"
		xSql = xSql & " FROM WH_本部発注入力更新 "
		'発注量(入力済み)
		xSql = xSql & " LEFT JOIN (SELECT 店舗CD,部門CD,科目CD,企業食材CD,納品日,ID,発注数量,発注金額 FROM H_発注F "
		xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		   AND 納品日 = '" & agstrNohinbi & "'" 
		xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 0) AS WK_発注量" 
		xSql = xSql & "   ON WH_本部発注入力更新.店舗CD = WK_発注量.店舗CD"
		xSql = xSql & "  AND WH_本部発注入力更新.部門CD = WK_発注量.部門CD"
		xSql = xSql & "  AND WH_本部発注入力更新.食材CD = WK_発注量.企業食材CD"
		xSql = xSql & "  AND WH_本部発注入力更新.納品日 = WK_発注量.納品日"
		xSql = xSql & "  AND WH_本部発注入力更新.指定科目CD = WK_発注量.科目CD"
		'発注済量(締済み)
		xSql = xSql & " LEFT JOIN (SELECT 店舗CD,部門CD,科目CD,企業食材CD,納品日,SUM(発注数量) AS 発注数量 FROM H_発注F "
		xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & "		   AND 納品日 = '" & agstrNohinbi & "'" 
		xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 1"
		xSql = xSql & " GROUP BY 店舗CD,部門CD,科目CD,企業食材CD,納品日) AS WK_発注済量" 
		xSql = xSql & "   ON WH_本部発注入力更新.店舗CD = WK_発注済量.店舗CD"
		xSql = xSql & "  AND WH_本部発注入力更新.部門CD = WK_発注済量.部門CD"
		xSql = xSql & "  AND WH_本部発注入力更新.食材CD = WK_発注済量.企業食材CD"
		xSql = xSql & "  AND WH_本部発注入力更新.納品日 = WK_発注済量.納品日"
		xSql = xSql & "  AND WH_本部発注入力更新.指定科目CD = WK_発注済量.科目CD"

		xSql = xSql & " WHERE WH_本部発注入力更新.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & " AND WH_本部発注入力更新.作成日時 = '" & apWkTime & "'"
		xSql = xSql & " AND WH_本部発注入力更新.ID = 'NON'"

		objConn.execute xSql
		if err <> 0 then
			call asErrorHTML(99)
			exit sub
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		call afGetWk()

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
			
	end select
	
	'操作ログ出力(検索終了)
	Call asPutUserActionLog_Search_End(xCnt)
	
end sub
%>

<%
sub afGetWk()
'************************************************************************
'*  関数名　　: sub afGetdata()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim xSql

	xSql = "SELECT 地区CD,地区名称,店舗CD,店舗名称,部門CD,部門名称,発注量,発注済数量,単価,金額,数計,金計 "
	xSql = xSql & " FROM WH_本部発注入力更新"
	xSql = xSql & " LEFT JOIN (SELECT SUM(発注量) 数計,SUM(金額) 金計,SESSIONID,作成日時 FROM WH_本部発注入力更新"
	xSql = xSql & "            WHERE SESSIONID='" & session.SessionID & "'"
	xSql = xSql & "              AND 作成日時='" & apWkTime & "'"
	xSql = xSql & "            GROUP BY SESSIONID,作成日時) WK_合計"
	xSql = xSql & "   ON WH_本部発注入力更新.SESSIONID=WK_合計.SESSIONID"
	xSql = xSql & "  AND WH_本部発注入力更新.作成日時=WK_合計.作成日時"
	xSql = xSql & " WHERE WH_本部発注入力更新.SESSIONID='" & session.SessionID & "'"
	xSql = xSql & " AND WH_本部発注入力更新.作成日時='" & apWkTime & "'"
	xSql = xSql & " ORDER BY 地区CD,店舗CD,部門CD"

	agstrHyojiResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,aglngRecCnt,agvalTblData,false)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		call asErrorHTML(0)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
	case else
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		call asEditHTML
	end select		
	
end sub
%>

<%
function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/07/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL
Dim xIdx
Dim xTenpo
Dim xBumon
Dim xSu
Dim xKingaku

on error resume next

	afWkKoushin = false
	
	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	xTenpo=split(Request("hidTenpoCd"),",")
	xBumon=split(Request("hidBumonCd"),",")
	xSu=split(Request("hidSu_old"),",")
	xKingaku=split(Request("hidKingaku"),",")

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	for xIdx=0 to ubound(xTenpo) 		
		
		if Trim(xSu(xIdx))="" then
			xSu(xIdx)=0
		end if
		if Trim(xKingaku(xIdx))="" then
			xKingaku(xIdx)=0
		end if
		xSql = "UPDATE WH_本部発注入力更新 SET "
		xSql = xSql & " 発注量 = " & xSu(xIdx)
		xSql = xSql & ",金額 = " & xKingaku(xIdx) 
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "  AND 作成日時 = '" & apWkTime & "'"
		xSql = xSql & "  AND 店舗CD = " & xTenpo(xIdx) 
		xSql = xSql & "  AND 部門CD = " & xBumon(xIdx)
		objConn.execute xSql
		
		'ｴﾗｰﾁｪｯｸ
		if err <> 0 then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call asErrorHTML(99)
			exit function
		end if
	next
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	afWkKoushin = true
	
End function
%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: H_発注Fにデータ登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/07/21 Ver 001 版数を001とする  by 山村
'*            : Rev 12.11.1 バグ修正(操作ログ出力関数でエラークリアされるため位置変更) by tamura
'************************************************************************
	Dim xSql				'SQL
	Dim xTemp				'Temp
	Dim xRow				'INDEX
	Dim xUpdIdx				'INDEX
	Dim xUpdShiire()		'更新対象仕入先
	Dim xWkData()			'更新対照ﾃﾞｰﾀ
	Dim xChkTime			'更新ﾁｪｯｸ時間	
	Dim xUpdDate			'更新日付
	Dim xShimeTime()		'締時間
	Dim xShimeFlg			'締またぎﾌﾗｸﾞ
	Dim xAryTemp()			'Temp
	Dim xUpdCount
	Dim xCommitFlag
	
On Error Resume Next
	
	afUpdData = false
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'更新対象仕入先検索
	xSql = " SELECT 納品日,地区CD,店舗CD,店舗名称,配送部門CD,配送ﾊﾟﾀｰﾝCD,食材CD"
	xSql = xSql & " FROM WH_本部発注入力更新"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apWkTime & "'"
	xSql = xSql & "   AND (ID<>'NEW' OR 発注量<>0)"
	xSql = xSql & " GROUP BY 納品日,地区CD,店舗CD,店舗名称,配送部門CD,配送ﾊﾟﾀｰﾝCD,食材CD"
	xSql = xSql & " ORDER BY 地区CD,店舗CD,配送ﾊﾟﾀｰﾝCD"
	select case cfMkArraySearchData(xSql,xTemp,xUpdShiire,false)	
	case SQL_DATA_NONE
	'更新するデータが存在しない
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'他ﾕｰｻﾞからの更新ﾁｪｯｸ
	xSql = "SELECT 更新日付 FROM H_発注F "
	xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & " AND 更新日付 > '" & apWkTime & "'"
	xSql = xSql & " AND 納品日 = '" & xUpdShiire(0,0) & "'"
	xSql = xSql & " AND 企業食材CD = '" & xUpdShiire(6,0) & "'"
	xSql = xSql & " AND 発注締ﾌﾗｸﾞ = 0"
	select case cfGetSearchData(xSql,xTemp,false)
	case SQL_SUCCESS
	'他ユーザからの更新有り,更新は不可
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'操作ログ出力(更新開始)
	Call asPutUserActionLog_Update_Start()
	
	'変数初期化
	agErrCnt  = 0
	xUpdCount = 0
	
	'仕入先(営業所、配送部門)単位での更新
	for xRow=0 to ubound(xUpdShiire,2)
		xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	'更新日付
		xShimeFlg = false	'初期化
		'配送部門
		xTemp=""
		'通常ﾁｪｯｸ
		if not(cfGetHaisoShime(aglngKigyoCd,xUpdShiire(2,xRow),xUpdShiire(1,xRow),xUpdShiire(4,xRow),agstrToday,0,xUpdShiire(5,xRow),xTemp)) then exit function
		if xTemp<>"" then
			'締時間またぎﾁｪｯｸ
			if cstr(xTemp) < cstr(mid(apWkTime,12,5)) then
				xChkTime = Format(dateadd("d",1,apWkTime),"yyyy/mm/dd") & " " & xTemp
			else
				xChkTime = Format(apWkTime,"yyyy/mm/dd") & " " & xTemp
			end if
			if xChkTime > apWkTime and xChkTime <= xUpdDate then
				redim preserve agstrHyojiTbl(2,agErrCnt)
				agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
				agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
				agstrHyojiTbl(2,agErrCnt) = xTemp
				agErrCnt=agErrCnt+1
				xShimeFlg = true
			end if
		end if
		if xShimeFlg=false then
			xTemp=""	'初期化
			'当日ﾁｪｯｸ
			if not(cfGetHaisoShime(aglngKigyoCd,xUpdShiire(2,xRow),xUpdShiire(1,xRow),xUpdShiire(4,xRow),agstrToday,1,xUpdShiire(5,xRow),xTemp)) then exit function
			if xTemp<>"" then
				'締時間またぎﾁｪｯｸ
				if cstr(xTemp) < cstr(mid(xChkTime,12,5)) then
					xChkTime = Format(dateadd("d",1,xChkTime),"yyyy/mm/dd") & " " & xTemp
				else
					xChkTime = Format(xChkTime,"yyyy/mm/dd") & " " & xTemp
				end if
				if xChkTime > apWkTime and xChkTime <= xUpdDate then
					redim preserve agstrHyojiTbl(2,agErrCnt)
					agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrHyojiTbl(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = true
				end if
			end if
		end if
		
		if xShimeFlg=false then
			'WKからﾃﾞｰﾀ取得
			xSql = "SELECT 店舗CD,部門CD,納品日,食材CD,発注量,ID,金額,配送部門CD,指定科目CD "
			xSql = xSql & " FROM WH_本部発注入力更新 "
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "  AND 作成日時 = '" & apWkTime & "' "
			xSql = xSql & "  AND 店舗CD = " & xUpdShiire(2,xRow)  
			xSql = xSql & "  AND 納品日 = '" & xUpdShiire(0,xRow) & "'" 
			select case cfMkArraySearchData(xSql,xTemp,xWkData,false)	
			case SQL_SUCCESS
				'***** ﾄﾗﾝｻﾞｸｼｮﾝ *****
				objConn.BeginTrans
				xCommitFlag = False
				for xUpdIdx=0 to ubound(xWkData,2)
					xSql = ""
					if xWkData(5,xUpdIdx) = "NEW" then
						'登録(発注量が0なら登録しない)
						if cstr(xWkData(4,xUpdIdx)) <> "0" then
							xSql = "INSERT INTO H_発注F(企業CD,店舗CD,部門CD,科目CD,仕入先CD,二次店仕入先CD,本部配送部門CD,発注日,納品日,企業伝票番号,"
							xSql = xSql & "仕入先伝票番号,企業食材CD,発注数量,発注締ﾌﾗｸﾞ,締日時,ﾕｰｻﾞID,更新日付,発注金額,営業所CD) VALUES("
							xSql = xSql & aglngKigyoCd & "," & xWkData(0,xUpdIdx) & "," & xWkData(1,xUpdIdx) & "," & xWkData(8,xUpdIdx) & ",0,0," & xWkData(7,xUpdIdx) & ","
							xSql = xSql & "'" & agstrToday & "','" & xWkData(2,xUpdIdx) & "',0,0,'"
							xSql = xSql & xWkData(3,xUpdIdx) & "'," & xWkData(4,xUpdIdx) & ",0,Null,'" & agstrUserId & "','" & xUpdDate & "',"
							xSql = xSql & xWkData(6,xUpdIdx) & ",0)"
						end if
					else
						'更新
						xSql = "UPDATE H_発注F SET 発注数量 = " & xWkData(4,xUpdIdx) & ",ﾕｰｻﾞID = '" & agstrUserId & "'"
						xSql = xSql & ",更新日付 = '" & xUpdDate & "',発注金額 = " & xWkData(6,xUpdIdx) & " "
						xSql = xSql & "WHERE ID = " & xWkData(5,xUpdIdx)
					end if
					If xSql <> "" Then
						'SQL実行
						objConn.execute xSql
						'ｴﾗｰﾁｪｯｸ
						if err<>0 then
							call csOutputLogTxt(err.number, "afUpdData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf070")
							'***** ﾛｰﾙﾊﾞｯｸ *****
							objConn.RollbackTrans
							'操作ログ出力(ロールバック)
							Call asPutUserActionLog("ロールバック")
							call asErrorHTML(99)
							exit function
						end if
						'操作ログ出力(更新実行)
						Call asPutUserActionLog_Update(xWkData(0,xUpdIdx), xWkData(1,xUpdIdx), xWkData(4,xUpdIdx), xWkData(6,xUpdIdx), (xWkData(5,xUpdIdx) = "NEW"))
						'変数保存
						xUpdCount = xUpdCount + 1
						xCommitFlag = True
					End If
				next
				'***** ｺﾐｯﾄ *****
				objConn.CommitTrans
				'操作ログ出力(コミット)
				If xCommitFlag Then
					Call asPutUserActionLog("コミット")
				End If
			case SQL_NG
				'エラー
				call asErrorHTML(99)
				exit function
			end select	
		end if	
	next
	
	'操作ログ出力(更新終了)
	Call asPutUserActionLog_Update_End(xUpdCount)
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	afUpdData = true
	
End function

%>


<%
'Function afUpdate()
''************************************************************************
''*  関数名　　: function afUpdate()
''*  版数　　　: 001
''*  機能概要　: 更新処理
''*  引数　　　:
''*  戻り値　　:
''*  備考　　　:
''*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
''************************************************************************
'
'Dim apobjCommand        'ｺﾏﾝﾄﾞ
'Dim apintIndex          'ﾙｰﾌﾟｶｳﾝﾀ
'Dim apintMeisaiCnt      '明細件数
'Dim apstrMeisaiData     '更新内容
'Dim apUpdCnt            '更新行数
'Dim aplngHacchuryo      '発注量
'Dim aplngKingaku        '発注金額
'Dim apintHacchuryo_o    '発注量（旧）
'Dim apintHacchuryo_n    '発注量（新）
'
''ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
'
'    afUpdate = False
'
'    '明細件数セット
'    apintMeisaiCnt = Request("hidMeisaiCnt")
'
'    apUpdCnt = -1
'    For apintIndex = 0 To apintMeisaiCnt
'        apintHacchuryo_o = CCur(Request("hidUpdPhase" & apintIndex))
'        apintHacchuryo_n = CCur(cfSetZero(Request("txtHacchuryo" & apintIndex)))
'        '未更新行は対象としない
'        If (apintHacchuryo_o <> apintHacchuryo_n) Then
'            '【発注量】
'            If (Request("hidHacchuryo" & apintIndex) < 0) Then
'                aplngHacchuryo = Replace(Request("hidHacchuryo" & apintIndex), "-", "")
'                aplngHacchuryo = "-" & Right("000000000" & aplngHacchuryo, 9)
'            Else
'                aplngHacchuryo = "+" & Right("000000000" & Request("hidHacchuryo" & apintIndex), 9)
'            End If
'
'            '【金額】
'            If (Request("hidKingaku" & apintIndex) < 0) Then
'                aplngKingaku = Replace(Request("hidKingaku" & apintIndex), "-", "")
'                aplngKingaku = "-" & Right("0000000" & aplngKingaku, 7)
'            Else
'                aplngKingaku = "+" & Right("0000000" & Request("hidKingaku" & apintIndex), 7)
'            End If
'
'            '明細データセット（店舗CD・発注量・発注金額・二次店仕入先CD・ID）
'            apstrMeisaiData = apstrMeisaiData & Right("0000" & Request("hidTenpoCd" & apintIndex), 4) & aplngHacchuryo & aplngKingaku & Right("00000000" & Request("hidNijiten" & apintIndex), 8) & Right("000000000000" & Request("hidID" & apintIndex), 12)
'
'            apUpdCnt = apUpdCnt + 1
'        End If
'    Next
'
'
'    If apUpdCnt < 0 Then
'        afUpdate = True
'        Exit Function
'    End If
'
'    'DB接続
'    Call cfConnectdatabase
'
'    'ｵﾌﾞｼﾞｪｸﾄ生成
'    Set apobjCommand = Server.CreateObject("ADODB.Command")
'
'    'M_配送基本更新処理
'    With apobjCommand
'        'ｺﾈｸﾄ
'        Set .ActiveConnection = objConn
'        'TimeOut時間の設定
'        .CommandTimeout = SQL_TIMEOUT
'        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'        .CommandType = 4
'        'ｽﾄｱﾄﾞ名設定
'        .CommandText = "PH_本部発注入力更新"
'        'ﾊﾟﾗﾒｰﾀ設定
'        .Parameters.Append .CreateParameter("Return_Value", 3, 4)                   '結果戻り値
'        .Parameters.Append .CreateParameter("KigyouCd", 3, 1, , aglngKigyoCd)       '企業CD
'        .Parameters.Append .CreateParameter("ShiiresakiCd", 3, 1, , aglngShiireCd)  '仕入先CD
'        .Parameters.Append .CreateParameter("ShokuzaiCd", 200, 1, 13, aglngShokuzaiCd) '企業食材CD
'        .Parameters.Append .CreateParameter("Nohinbi", 200, 1, 10, agstrNohinbi)    '納品日
'        .Parameters.Append .CreateParameter("MeisaiData", 200, 1, 5000, apstrMeisaiData) '明細データ
'        .Parameters.Append .CreateParameter("MeisaiCnt", 3, 1, , apUpdCnt + 1)      '明細カウント
'        .Parameters.Append .CreateParameter("UserID", 200, 1, 8, agstrUserId)       'ﾕｰｻﾞｰID
'
'        Err.Number = 0
'
'        '実行
'        .Execute
'
'        If Err.Number <> 0 Then
'            Call asMsgHTML("データ更新に失敗しました", "")
'            'ｵﾌﾞｼﾞｪｸﾄ解放
'            Set apobjCommand = Nothing
'
'            'DB接続解除
'            Call cfCloseDatabase
'            Exit Function
'        End If
'
'    End With
'
'    'ｵﾌﾞｼﾞｪｸﾄ解放
'    Set apobjCommand = Nothing
'
'    'DB接続解除
'    Call cfCloseDatabase
'
'    afUpdate = True
'
'End Function
%>


<%
'Function afUpdateChk()
''************************************************************************
''*  関数名　　: function afUpdateChk()
''*  版数　　　: 001
''*  機能概要　: 確認処理
''*  引数　　　:
''*  戻り値　　:
''*  備考　　　:
''*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
''************************************************************************
'
'Dim apobjCommand        'ｺﾏﾝﾄﾞ
'Dim apintIndex          'ﾙｰﾌﾟｶｳﾝﾀ
'Dim apintMeisaiCnt      '明細件数
'Dim apstrMeisaiData     '更新内容
'Dim apUpdCnt            '更新行数
'Dim apintHacchuryo_o    '発注量（旧）
'Dim apintHacchuryo_n    '発注量（新）
'
'
''ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
'
'    afUpdateChk = False
'
'    '明細件数セット
'    apintMeisaiCnt = Request("hidMeisaiCnt")
'
'    apUpdCnt = -1
'    For apintIndex = 0 To apintMeisaiCnt
'        '未更新行は対象としない
'        apintHacchuryo_o = CCur(Request("hidUpdPhase" & apintIndex))
'        apintHacchuryo_n = CCur(cfSetZero(Request("txtHacchuryo" & apintIndex)))
'
'        If (apintHacchuryo_o <> apintHacchuryo_n) Then
'            '明細データセット（ID・更新日付）
'            apstrMeisaiData = apstrMeisaiData & Right("000000000000" & Request("hidID" & apintIndex), 12) & Right("0000000000000000000" & Request("hidUpdate" & apintIndex), 19) & Right("0000" & Request("hidTenpoCd" & apintIndex), 4)
'            apUpdCnt = apUpdCnt + 1
'        End If
'    Next
'
'
'    If apUpdCnt < 0 Then
'        afUpdateChk = True
'        Exit Function
'    End If
'
'
'    'ｵﾌﾞｼﾞｪｸﾄ生成
'    Set apobjCommand = Server.CreateObject("ADODB.Command")
'
'    With apobjCommand
'        'ｺﾈｸﾄ
'        Set .ActiveConnection = objConn
'        'TimeOut時間の設定
'        .CommandTimeout = SQL_TIMEOUT
'        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'        .CommandType = 4
'        'ｽﾄｱﾄﾞ名設定
'        .CommandText = "PH_本部発注入力確認"
'        'ﾊﾟﾗﾒｰﾀ設定
'        .Parameters.Append .CreateParameter("Return_Value", 3, 4)                   '結果戻り値
'        .Parameters.Append .CreateParameter("MeisaiData", 200, 1, 5000, apstrMeisaiData) '明細データ
'        .Parameters.Append .CreateParameter("MeisaiCnt", 3, 1, , apUpdCnt + 1)      '明細カウント
'        .Parameters.Append .CreateParameter("KigyouCd", 3, 1, , aglngKigyoCd)       '企業CD
'        .Parameters.Append .CreateParameter("ShiiresakiCd", 3, 1, , aglngShiireCd)  '仕入先CD
'        .Parameters.Append .CreateParameter("ShokuzaiCd", 200, 1, 13, aglngShokuzaiCd) '企業食材CD
'        .Parameters.Append .CreateParameter("Nohinbi", 200, 1, 10, agstrNohinbi)    '納品日
'        Err.Number = 0
'
'        '実行
'        .Execute
'
'        If Err.Number <> 0 Then
'            Call asMsgHTML("データ確認に失敗しました", "")
'            'ｵﾌﾞｼﾞｪｸﾄ解放
'            Set apobjCommand = Nothing
'
'            'DB接続解除
'            Call cfCloseDatabase
'            Exit Function
'        End If
'
'        '戻り値により画面表示
'        Select Case apobjCommand.Parameters("Return_Value").Value
'        Case 100
'            '発注ファイルの更新日付チェック
'            Call asMsgHTML("他ユーザからの更新がありました。", "検索をやり直してください。")
'
'            'ｵﾌﾞｼﾞｪｸﾄ解放
'            Set apobjCommand = Nothing
'
'            'DB接続解除
'            Call cfCloseDatabase
'            Exit Function
'        Case 110
'            '発注締ﾌﾗｸﾞチェック
'            Call asMsgHTML("発注ファイルのデータは既に締められています。", "検索をやり直してください。")
'
'            'ｵﾌﾞｼﾞｪｸﾄ解放
'            Set apobjCommand = Nothing
'
'            'DB接続解除
'            Call cfCloseDatabase
'            Exit Function
'        End Select
'
'    End With
'
'    'ｵﾌﾞｼﾞｪｸﾄ解放
'    Set apobjCommand = Nothing
'
'    'DB接続解除
'    Call cfCloseDatabase
'
'    afUpdateChk = True
'
'End Function
%>

<%
function afGetHacchuDay()
'************************************************************************
'*  関数名　　: afGetHacchuDay() 
'*  版数　　　: 001
'*  機能概要　: 入力発注日の取得(本日度)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/08 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp

	afGetHacchuDay = false
	
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_SUCCESS
		agstrKirikaeTime = cstr(xTemp)
	end select
	
	'現在日設定
	agstrToday = cfSetDatetime()
	if cstr(agstrKirikaeTime) >= cstr(mid(agstrToday,12,5)) then
	'システム日付－1
		agstrToday = left(dateadd("d",-1,agstrToday),10)
	else
	'システム日付
		agstrToday = left(agstrToday,10)
	end if
	
	afGetHacchuDay = true
	
End function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/22 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
Dim xIdx

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apWkTime)
		end if
	end if
	
	'エラー分別
	select case cint(pErr)
	case 0
		xMsg = "発注可能な店舗がありませんでした"
	case 1
		xMsg = "更新対象データがありませんでした"
	case 2
		xMsg = "発注データを確かに更新しました"
		xOnload="alert('更新されました');"
	case 3
		xMsg = "他ユーザからの更新がありました。検索からやり直してください"
	case 4
		xMsg = "以下の店舗は締時間を過ぎている為、更新できませんでした"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body onload="CommandRedrawNone();<%=xOnload%>">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font></td></tr>
<%
	if cint(pErr)=4 then
%>	
	<tr align="center">
		<td nowrap align="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="230px" nowrap align="left">
				<font color="white">店舗名</font></td>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" nowrap align="left">
				<font color="white">締時間</font></td></tr>
<%'結果データ表示
		for xIdx=0 to ubound(agstrHyojiTbl,2)%>
		<tr height="20px">
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
				<% = cfSetSpace(agstrHyojiTbl(1,xIdx)) %></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
				<% = cfSetSpace(agstrHyojiTbl(2,xIdx)) %></td></tr>
<%
		next
%>
		</table></td></tr>
<%
	end if
%>
	</table>
	
</body>
</html>
	
<%
end sub
%>


<%
Function afSetNull(ByVal aplngNum, ByVal apintFlg)
'************************************************************************
'*  関数名　　: function afSetNull()
'*  版数　　　: 001
'*  機能概要　: 0の場合にNULLに変換。
'*  引数　　　: ByVal aplngNum 比較文字列
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	if (cstr(aplngNum) = "0") then
		if (cstr(apintFlg) = "") then
			afSetNull = ""
		else
			afSetNull = "　"
		end if
	else
		afSetNull = aplngNum
	end if

End function

%>
