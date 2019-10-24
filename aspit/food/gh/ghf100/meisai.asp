<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="UserActionLog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2005/02/23 Ver 002 全面見直し(配送部門対応)  by 山村
'*  更新履歴　　　: 2008/05/16 Rev 8.5.16 仕入先取引停止日判断追加 by 大庭
'*  更新履歴　　　: 2011/03/25 Rev 11.3.25 iPhone/iPad対応 by 神田
'*  更新履歴　　　: Rev 11.11.10 ﾏﾙﾁ端末対応 by 神田
'*  　　　　　　　: Rev 12.8.10  発注コメント機能追加対応 by tamura
'*  　　　　　　　: Rev 12.12.18 明細ヘッダ固定化対応・WITH (NOLOCK)追加 by 吉村
'************************************************************************

	'セッションチェック
	if cfSessionChk then 
		'更新
		if cfConnectDatabase then	'DB接続
			call asMain
			'DB接続解除
			call cfCloseDatabase		
		else
			call asDispHTML(99)
		end if
	end if

Sub asMain()
Dim xTemp

	apstrKanshiTime = cfSetDatetime() 
	
	aplngKigyoCd = Session("wk_ComCD")				'企業CD
	aplngTenpoCd = Request("hidTenpoCd")			'店舗CD
	aplngBumonCd = Request("hidBumonCd")			'部門CD
	apstrHacchuDay = Request("hidHacchuDay")		'発注日
	apintWeekDay = Weekday(apstrHacchuDay)			'発注曜日
	apstrDispBaseDay = Request("hidBaseDay")		'表示基点日
	apintBaseWeekDay = Weekday(apstrDispBaseDay)	'表示基点曜日
	
	apintPhase = Request("hidPhase")				'ﾌｪｰｽﾞ
	apintDispKensu = request("selKensu")			'1頁の最大表示件数
	aplngRecNum = Request("hidRecNum")				'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	apintPageHoko = Request("hidPageHoukou")		'頁方向
	apstrWkTime = Request("hidWkTime")				'WK登録用作成日時
	apstrSessionID = SESSION.SessionID				'SESSIONID
	apstrKamokuCd = Request("hidKamoku")
	'発注コメント列表示フラグ
	if request("hidHattyuCommentRowFlg") <> "" then
		apHacchuCommentRowFlg = request("hidHattyuCommentRowFlg")
	else
		apHacchuCommentRowFlg = 0						
	end if
	
	apstrBumonInputKbn = Request("hidBumonInputKbn")	'部門入力区分 (0:しない 1:する  全部門表示用)
	If apstrBumonInputKbn = "" Then
		'初期値設定
		apstrBumonInputKbn = 0
	End If
		
		
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) WHERE ID = 1"
	select case cfGetSearchData(xStr,apstrKirikaeTime,false)
	case SQL_NG
	'エラー
		call asDispHTML(99)
		call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
		exit sub
	case SQL_DATA_NONE
		call asDispHTML(99)
		exit sub
	end select
	
	'現在日設定
	apstrNow = cfSetDatetime()
	if cstr(apstrKirikaeTime) >= cstr(mid(apstrNow,12,5)) then
	'システム日付－1 & 時刻に２４を加える
		xTemp = 24 + int(left(mid(apstrNow,12,5),2)) 
		apstrTime = xTemp & right(mid(apstrNow,12,5),3)
		apstrNow = left(dateadd("d",-1,apstrNow),10)
	else
	'システム日付
		apstrTime = mid(apstrNow,12,5)
		apstrNow = left(apstrNow,10)
	end if
	
	'チェック用更新日時取得
	apstrChkWkUpdateTime = cfSetDatetime
	
	select case apintPhase
	case "1"	'改ページ時
		'WK更新
		if Not(afWkKoushin) then exit sub
	case "2"
	'入力
		'WK更新
		if Not(afWkKoushin) then exit sub
		call asRedirectHacchu
		exit sub
	case else
	'初回時
		'操作監視履歴(検索開始)
		if PG_KANSHI="ON" then
			call cfSrchWriteLog(false,apstrKanshiTime)
		end if
	
		aplngRecNum = 0					'頁のﾚｺｰﾄﾞ№初期化
		apintPageHoko = 0				'頁方向初期化
		
		'WK削除
		if Not(afDelWk) then exit sub
		
        '■■■■■操作ログ出力(検索開始時)■■■■■
        Call asPutUserActionLog_Search_Start(Request.Form("selKensu"),Request.Form("hidHacchuDay"),Request.Form("hidBaseDay"),Request.Form("hidTenpoCd"),Request.Form("hidBumonCd"),Request.Form("hidKamoku"))

		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'表示データ取得(配送部門)
		if Not(afGetHaisoBumon) then exit sub

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'表示データ取得(仕入先)
		if Not(afGetShiire) then exit sub
		
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'WKからﾃﾞｰﾀ取得
	if Not(afGetHyojiDataTbl) then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F
	call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆

	'HTML出力
	call asDispList	
	
	if apintPhase<>"1" and apintPhase<>"2" then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrKanshiTime)
		end if
	end if
		
End sub
%>

<%
Sub asDispList()
'************************************************************************
'*  関数名　　: Sub asDispList() 
'*  版数　　　: 001
'*  機能概要　: 一覧表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/23 Ver 001 版数を001とする  by 山村
'*  　　　　　: Rev 12.8.10 発注コメント機能追加 by tamura
'*  　　　　　: Rev 12.12.18 明細ヘッダ固定化対応 by 吉村
'************************************************************************
Const SCROLL_HEIGHT = "260px"	'5件を表示なら140px、10件を表示なら260px
Dim xButtonNext
Dim xButtonBack
Dim xDaySpan
Dim xRow
Dim xNohinDay
Dim xDispDay
Dim xDispCd
Dim xCheckBx
Dim xCol
Dim xCol2
Dim xBkColor
Dim xFrColor
Dim xBkCd
Dim xCkCd
Dim xDispNm
Dim xHtml
Dim xBkFldColor
Dim xDayColor
Dim xWk_Kbn
Dim xIdx
Dim xScrollWidth
Dim xNOWRAP
	If Request("rdoFixHeader") = "1" Then
		xNOWRAP = ""
		If apHacchuCommentRowFlg = 1 And (clng(apstrBumonInputKbn)=0 Or clng(aplngBumonCd) <> 0) Then
			xScrollWidth = "1010px"
		Else
			xScrollWidth = "965px"
		End If
	Else
		xNOWRAP = "NOWRAP"
	End If

	select case apWkResult
	case BUTTON_NONE
		xButtonNext=""
		xButtonBack=""
	case BUTTON_NEXT
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afjDisable(1);frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();'>"
		xButtonBack=""
	case BUTTON_BACK
		xButtonNext=""
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afjDisable(1);frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();'>"
	case BUTTON_BOTH
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afjDisable(1);frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();'>"
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afjDisable(1);frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();'>"
	end select
%>
<script Language="JavaScript">
<!--
//ﾍﾟｰｼﾞ遷移
function afjMovePage(vNum)
{
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidRecNum.value=<% = apintDispKensu%> * (vNum - 2);
	frmKoushin.submit();
}

//2重ｸﾘｯｸ防止
function afjDisable(vFlg){

	if (vFlg==0){
		//解除
		if (frmKoushin.btnNext!=undefined){frmKoushin.btnNext.disabled=false;}
		if (frmKoushin.btnBack!=undefined){frmKoushin.btnBack.disabled=false;}
		frmKoushin.selPage.disabled=false;		
	}else{
		//押下不可
		if (frmKoushin.btnNext!=undefined){frmKoushin.btnNext.disabled=true;}
		if (frmKoushin.btnBack!=undefined){frmKoushin.btnBack.disabled=true;}
		frmKoushin.selPage.disabled=true;
		parent.fraCommand.kensakuimg.disabled=true;
		parent.fraCommand.kensakuimg.src="../images/kensakukaishi_disable.gif";	
		parent.fraCommand.imgNyuryoku.disabled=true;
		parent.fraCommand.imgNyuryoku.src="images/nyuryoku_disable.gif";
	}
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK(){
	parent.fraCommand.kensakuimg.disabled=false;
	parent.fraCommand.kensakuimg.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgNyuryoku.disabled=false;
	parent.fraCommand.imgNyuryoku.src="images/nyuryoku.gif";
}
var popHelp;
function ajPop()
{
var url
var option

	asWindowChk();
	
	url = 'pop.asp?'

	option = 'width=610,height=460,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)
	frmHelpSubwin.submit();
}


//ﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

//-->
</script>
<%Call asJavaScript()%>
<body OnLoad="CommandRedrawKoushinOK();afjDisable(0);" onunload="asWindowChk();asWindowHattyuCommentChk();">
	<table align="center" border="0" cellPadding="0" cellSpacing="0" WIDTH="100%">
	<tr>
		<td align="left">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<table border="0" cellPadding="1" cellSpacing="1" WIDTH="990px">
				<tr height="24px">
					<td width="24%">
						<INPUT type="button" value="全選択" style="HEIGHT:23px;WIDTH:80px" onclick="Sentaku();" name="btnSentaku">&nbsp;
						<INPUT type="button" value="全選択解除" name="btnNoSentaku" style="HEIGHT:23px;WIDTH:80px" onclick="Sentakukaisyo();"></td>
					<td width="12%" align="right"><%=xButtonBack%></td>
					<td NOWRAP align="center" width="28%">
						<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
						<tr height="21px">
							<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" align="center">
								<font color="white">件数：<%=apintRecCnt%>件</font>
								<font color="white">（					
								<SELECT name="selPage" style="WIDTH: 45px" onchange="afjMovePage(this.value);">
								<%for xIdx=1 to (clng(apintRecCnt)+clng(apintDispKensu)-1)\clng(apintDispKensu)
									if xIdx = clng(aplngRecNum)/clng(apintDispKensu)+1 then
										%><OPTION value="<%=xIdx%>" selected><%=xIdx%></OPTION><%
									else
										%><OPTION value="<%=xIdx%>"><%=xIdx%></OPTION><%
									end if
								next%></SELECT> / <% = (clng(apintRecCnt)+clng(apintDispKensu)-1)\clng(apintDispKensu) %>ページ)</font></td></tr>
						</table></td>	
					<td width="12%" align="left"><%=xButtonNext%></td>
					<td align="right"><a href="javascript:ajPop();"><font color="red">各項目の説明はここをクリックしてください</font></a></td></tr>
				</table>
		</td>
	</tr>
	<tr>
		<td align="left">
			<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
			 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="15px">
				<td NOWRAP width="62px"  align="center" bgcolor="<% = ORDER_TABLE_TITLE %>" rowspan="2">
					<font color="white">仕入先ｺｰﾄﾞ</font></td>
				<td NOWRAP width="195px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>" rowspan="2">
					<font color="white">仕入先名</font></td>
				<td NOWRAP width="20px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>" rowspan="2">
					<font color="white">選<br>択</font></td>
				<td NOWRAP width="133px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>" rowspan="2">
					<font color="white">配送ﾊﾟﾀｰﾝ名</font></td>
				<td NOWRAP width="40px"  align="center" bgcolor="<% = ORDER_TABLE_TITLE %>" rowspan="2">
					<font color="white">締時間</font></td>
				<td NOWRAP colspan="2"   align="center" bgcolor="<% = ORDER_TABLE_TITLE %>">
					<font color="white">発注未確定分</font></td>
<%
	'納品日タイトル表示
	for xDaySpan=0 to 7 
		xNohinDay=Format(Dateadd("d",xDaySpan,apstrDispBaseDay),"yyyy/mm/dd") 
		xDispDay=right(xNohinDay,5) & "<br>(" & WeekDayName(WeekDay(xNohinDay),true) & ")"
%>
				<td NOWRAP width="40px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>" rowspan="2">
					<font color="white"><% = xDispDay%></font>
					<input type="hidden" name="hidNohinDay" value="<% = xNohinDay%>"></td>
<%
	next
%>	
<%		if apHacchuCommentRowFlg = 1 and (clng(apstrBumonInputKbn)=0 or clng(aplngBumonCd) <> 0) then%>
				<td NOWRAP width="40px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>" rowspan="2">
					<font color="white">発注<br>コメント</font></td>
<%		end if%>
			</tr>
			<tr height="15px">
				<td NOWRAP width="30px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>">
					<font color="white">件数</font></td>
				<td NOWRAP width="70px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>">
					<font color="white">金額</font></td>
			</tr>
			<% If Request("rdoFixHeader") = "1" Then %>
			</table>
			<div id="Layer_Bottom" style="height: <% = Request("hidScrollHeight") %>px; overflow: auto; width: <% = xScrollWidth %>;">
			<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
			 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<% End If %>
<%
'結果データ表示
	for xRow=0 to ubound(apstrHyojiTbl,2)
		'表示仕入先ｺｰﾄﾞ
		if cstr(apstrHyojiTbl(P_CON_SHIIRE_CD,xRow)) = "999999999" then
		'配送部門
			xDispCd="h" & apstrHyojiTbl(P_CON_HAISOU_BUMON_CD,xRow)
			xCkCd="h" & apstrHyojiTbl(P_CON_HAISOU_BUMON_CD,xRow)
			xBkFldColor="PowderBlue"
		else
		'仕入先
			xDispCd="0" & apstrHyojiTbl(P_CON_SHIIRE_CD,xRow)
			xCkCd="0" & apstrHyojiTbl(P_CON_SHIIRE_CD,xRow)
			xBkFldColor=ORDER_TABLE_FIELD
		end if
		
		xDispNm=apstrHyojiTbl(P_CON_SHIIRE_NAME,xRow)
		if xCkCd=xBkCd then
			xDispCd=""
			xDispNm=""
		else
			xWk_Kbn=""
		end if
		
		if cstr(apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xRow))="0" then
			xDayColor=xBkFldColor
		else
			xDayColor="#ffccff"
		end if
		
		'選択ﾁｪｯｸ
		select case cstr(apstrHyojiTbl(P_CON_SELECT,xRow))
		case "0"
			xCheckBx=""
		case "1"
			xCheckBx="checked"
		case else
			xCheckBx="disabled"
		end select
%>
			<tr height="20px" bgcolor="<% = xBkFldColor %>">
<%	if xDispNm<>"" then	%>
				<td <%=xNOWRAP%> width="62px"  align="right" rowspan="<% = apstrHyojiTbl(P_CON_HAISOU_COUNT,xRow)%>"><% = cfSetSpace(mid(xDispCd,2))%></td><%' 仕入先ｺｰﾄﾞ %>
				<td <%=xNOWRAP%> width="195px" align="left"  rowspan="<% = apstrHyojiTbl(P_CON_HAISOU_COUNT,xRow)%>"><% = cfSetSpace(xDispNm) %></td><%' 仕入先名 %>
<%	end if	%>
				<td <%=xNOWRAP%> width="20px"  align="center">
					<INPUT type="checkbox" name="chkSentaku" <%=xCheckBx%> value="<% = xRow%>">
					<input type="hidden" name="hidShiireCd" value="<% = xCkCd%>">
					<input type="hidden" name="hid">
					<input type="hidden" name="hidHaisoCd" value="<% = apstrHyojiTbl(P_CON_HAISOU_PTRN_CD,xRow)%>">
					<input type="hidden" name="hidKbn" value="<% = apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xRow)%>">
				</td><%' 選択 %>
				<td <%=xNOWRAP%> width="133px" align="left"><% = cfSetSpace(apstrHyojiTbl(P_CON_HAISOU_PTRN_NAME,xRow)) %></td><%' 配送ﾊﾟﾀｰﾝ名 %>
				<td <%=xNOWRAP%> width="40px"  align="center"><% = cfSetSpace(apstrHyojiTbl(P_CON_SHIME_TIME,xRow)) %></td><%' 締時間 %>
<%	if xDispNm<>"" or cstr(xWk_Kbn)="0" then	%>
				<td <%=xNOWRAP%> width="30px"  align="right" rowspan="<% = cint(apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xRow))+1 %>"><% = apstrHyojiTbl(P_CON_COUNT,xRow) %></td><%' 件数 %>
				<td <%=xNOWRAP%> width="70px"  align="right" rowspan="<% = cint(apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xRow))+1 %>"><% = Formatnumber(apstrHyojiTbl(P_CON_MONEY,xRow),0,-1,0,-1) %></td><%' 金額 %>
<%	end if	
'納品日欄
		for xCol=6 to 13
			xBkColor=xDayColor	'初期化
			select case apstrHyojiTbl(xCol,xRow)
			case "To"	'指定発注日に発注すべき納品日
				xBkColor="DarkGray"
				xHtml="<A HREF=""" & "Javascript:ajNyuryoku('" & xCol-6 & "','" & xRow & "')""" & ">"
				xHtml=xHtml & "<font color=black>○</font></A>"
			case "RTo"	'指定発注日に発注すべき特殊納品日
				xBkColor="DarkGray"
				xHtml="<A HREF=""" & "Javascript:ajNyuryoku('" & xCol-6 & "','" & xRow & "')""" & ">"
				xHtml=xHtml & "<font color=red>○</font></A>"
			case "o"	'通常納品日
				xHtml="<A HREF=""" & "Javascript:ajNyuryoku('" & xCol-6 & "','" & xRow & "')""" & ">"
				xHtml=xHtml & "<font color=black>○</font></A>"
			case "Ro"	'特殊納品日
				xHtml="<A HREF=""" & "Javascript:ajNyuryoku('" & xCol-6 & "','" & xRow & "')""" & ">"
				xHtml=xHtml & "<font color=red>○</font></A>"
			case "x"	'納品日(過締時間)
				xHtml="<font color=black>×</font>"
			case "Rx"	'特殊納品日取り消し
				xHtml="<font color=red>×</font>"
			case ""	'その他
				xHtml="&nbsp;"
				xFrColor="black"
			case else
				xHtml="<A HREF=""" & "Javascript:ajNyuryoku('" & xCol-6 & "','" & xRow & "')""" & ">"
				xHtml=xHtml & "<font color=black>" & apstrHyojiTbl(xCol,xRow) & "</font></A>"
			end select
			
			'発注コメント入力有無
			xCol2 = xCol + 13 '発注コメント有無（当日～ｺﾒﾝﾄ7）
			if apstrHyojiTbl(xCol2,xRow) <> "" then
				xHtml=xHtml & "|有"
			end if
%>
				<td <%=xNOWRAP%> width="40px" align="center" bgcolor="<%=xBkColor%>"><%=xHtml%></td>
<%
		next
		
		'発注コメント表示 発注コメント使用する かつ 部門が全部門でないこと
		if apHacchuCommentRowFlg = 1 and (clng(apstrBumonInputKbn)=0 or clng(aplngBumonCd) <> 0) then%>
				<td <%=xNOWRAP%> width="40px" align="center">
			<%if apstrHyojiTbl(P_CON_COMMENT_USE_FLG,xRow) = "1" then%>
					<input type="button" name="btnHattyuNyuryoku" value="入力" style="HEIGHT:23px;WIDTH:40px" onclick="asOpenHattyuCommentSubWin(0,<%=apstrHyojiTbl(P_CON_SHIIRE_CD,xRow)%>,<% = apstrHyojiTbl(P_CON_HAISOU_PTRN_CD,xRow)%>,<%=apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xRow)%>);">
			<%else%>
					&nbsp;
			<%end if%>
				</td>
<%		end if%>
			</tr>
<%
		xBkCd=xCkCd
		xWk_Kbn=apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xRow)
	next
%>
			</table>
			<% If Request("rdoFixHeader") = "1" Then %>
			</div>
			<% End If %>
		</td>
	</tr>
	</table>
<%
'******* hiddenで持っていくデータ ****************************************************************
'フェイズ,件数,企業CD,店舗CD,発注日,レコードナンバー,部門CD,発注分類CD,本部or店舗
'各行の仕入先CD,各行の選択チェックボックス
'*************************************************************************************************
%>
	<input type="hidden" name="hidPageHoukou">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidKensu" value="<% = xRow %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
	<input type="hidden" name="hidHacchuDay" value="<% = apstrHacchuDay %>">
	<input type="hidden" name="hidBaseDay" value="<% = apstrDispBaseDay %>">
	<input type="hidden" name="hidRecNum" value="<% = aplngRecNum %>">
	<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
	<input type="hidden" name="hidHBunruiCd" value="<% = Request("hidHBunruiCd") %>">
	<input type="hidden" name="hidWkTime" value="<% = apstrWkTime %>">
	<input type="hidden" name="hidZensyuRiyou" value="<% = Request("hidZensyuRiyou") %>">
	<input type="hidden" name="hidSyokiHyoji" value="<% = Request("hidSyokiHyoji") %>">
	<input type="hidden" name="hidMenuHyoji" value="<% = Request("hidMenuHyoji") %>">
	<input type="hidden" name="selKensu" value="<% = Request("selKensu") %>">
	<input type="hidden" name="hidIchiranTime" value="<%=cfSetDatetime()%>">
	<input type="hidden" name="hidKamoku" value="<%= apstrKamokuCd %>">
	<input type="hidden" name="hidBumonInputKbn" value="<%= Request("hidBumonInputKbn")%>">
	<input type="hidden" name="hidHattyuCommentRowFlg" value="<%=apHacchuCommentRowFlg%>">
	<input type="hidden" name="hidScrollHeight" value="<% = Request("hidScrollHeight") %>">
</form>
<%
'******* 個別発注入力フォーム(hiddenで持っていくデータ) ******************************************
'企業CD,店舗CD,発注日,仕入先CD,納品日,部門CD,発注分類CD,本部or店舗,実際発注日
'*************************************************************************************************
%>
<FORM action="../ghf020/default_k.asp"  target="_top" method="POST" name="frmKobetsuHacchu">
	<input type="hidden" name="hidShiireCd">
	<input type="hidden" name="hidNouhinDay">
	<input type="hidden" name="hidNouhinKbn">
	<input type="hidden" name="hidHaisoPtn">
	<input type="hidden" name="hidHacchuDay" value="<% = apstrHacchuDay %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
	<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
	<input type="hidden" name="hidHBunruiCd" value="<% = Request("hidHBunruiCd") %>">
	<input type="hidden" name="hidWkTime" value="<% = apstrWkTime %>">
	<input type="hidden" name="hidZensyuRiyou" value="<% = Request("hidZensyuRiyou") %>">
	<input type="hidden" name="hidSyokiHyoji" value="<% = Request("hidSyokiHyoji") %>">
	<input type="hidden" name="hidMenuHyoji" value="<% = Request("hidMenuHyoji") %>">
	<input type="hidden" name="hidIchiranTime" value="<%=cfSetDatetime()%>">
	<input type="hidden" name="hidKamoku" value="<%= apstrKamokuCd %>">
	<input type="hidden" name="hidBumonInputKbn" value="<%= Request("hidBumonInputKbn")%>">
</FORM>
<%
'******* 個別発注コメント入力フォーム(hiddenで持っていくデータ) ******************************************
'*************************************************************************************************
%>
	<form action="comment_default.asp" method="post" name="frmHattyuCommentSubwin" target="subWindow" onsubmit="return false">
		<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
		<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
		<input type="hidden" name="hidShiireCd">
		<input type="hidden" name="hidHaisoPtnCd">
		<input type="hidden" name="hidNouhinKbn">
		<input type="hidden" name="hidWkTime" value="<% = apstrWkTime %>">
		<input type="hidden" name="hidHacchuDay" value="<% = apstrHacchuDay %>">
		<input type="hidden" name="hidBaseDay" value="<% = apstrDispBaseDay %>">
		<input type="hidden" name="hidChkWkUpdateTime" value="<%=apstrChkWkUpdateTime%>">
	</form>		
	

<%
'******* 説明画面ポップアップウィンドウ(hiddenで持っていくデータ) ******************************************
'*************************************************************************************************
%>
	<form action="pop.asp" method="post" name="frmHelpSubwin" target="Help" onsubmit="return false">
	<input type="hidden" name="hidHattyuCommentReportFlg" value="<%=apHacchuCommentRowFlg%>">
	</form>		
<script Language="JavaScript">
<!--
	parent.fraTitle.idDay.innerText="<%=left(apstrNow,4) & "年" & mid(apstrNow,6,2) & "月" & right(apstrNow,2) & "日 (" & WeekDayName(WeekDay(apstrNow),true) & ")"%>";

function ajNyuryoku(jCol,jRow){
	var jShiire;
	var jHaiso;
	var jKbn;
	if (frmKoushin.hidShiireCd.length>1){
		 jShiire=frmKoushin.hidShiireCd[jRow].value;
		 jHaiso=frmKoushin.hidHaisoCd[jRow].value;
		 jKbn=frmKoushin.hidKbn[jRow].value;}
	else{
		 jShiire=frmKoushin.hidShiireCd.value;
		 jHaiso=frmKoushin.hidHaisoCd.value;
		 jKbn=frmKoushin.hidKbn.value;}

	frmKobetsuHacchu.hidShiireCd.value = jShiire;
	frmKobetsuHacchu.hidNouhinDay.value = frmKoushin.hidNohinDay[jCol].value;
	frmKobetsuHacchu.hidHaisoPtn.value = jHaiso;
	frmKobetsuHacchu.hidNouhinKbn.value = jKbn;
	frmKobetsuHacchu.submit();
}

//全選択解除
function Sentakukaisyo()
{
	var jIdx;
	if (frmKoushin.chkSentaku.length>1){
		for (jIdx=0;jIdx<frmKoushin.chkSentaku.length;jIdx++){
			frmKoushin.chkSentaku[jIdx].checked=false;}}
	else{
		frmKoushin.chkSentaku.checked=false;}
}
//全選択
function Sentaku()
{
	var jIdx;
	if (frmKoushin.chkSentaku.length>1){
		for (jIdx=0;jIdx<frmKoushin.chkSentaku.length;jIdx++){
			if (frmKoushin.chkSentaku[jIdx].disabled==false){
				frmKoushin.chkSentaku[jIdx].checked=true;}}}
	else{
		if (frmKoushin.chkSentaku.disabled==false){
			frmKoushin.chkSentaku.checked=true;}}
}
//個別発注入力
function GotoKobetsuHacchuNyuryoku(xShiireCd,xHaisoCd,xNouhinbi,xJissaiHacchubi)
{
	if (xShiireCd == 999999999){
		document.frmKobetsuHacchu.hidShiireCd.value = 'h' + xHaisoCd;
	}else{
	document.frmKobetsuHacchu.hidShiireCd.value = xShiireCd;}
	document.frmKobetsuHacchu.hidNouhinDay.value = xNouhinbi;
	document.frmKobetsuHacchu.hidJissaiHacchuDay.value = xJissaiHacchubi;
	document.frmKobetsuHacchu.submit();
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</body>

</html>
<%	

End sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: pErr:ﾌｪｰｽﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F
	call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆

	select case cstr(pErr)
	case "0"
	'マスタにデータが存在しない
		xMsg="発注可能な仕入先がありません。マスタ(店舗仕入先設定等)を再度確認してください"
	case "98"
	'マスタにデータが存在しない
		xMsg="マスタデータが削除されているので<br>処理できませんでした。"
	case "99"
		'データベースエラー処理
		xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select	
	
%>
<script Language="JavaScript">
<!--
function CommandRedrawKoushinOK(){
	parent.fraCommand.kensakuimg.disabled=false;
	parent.fraCommand.kensakuimg.src="../images/kensakukaishi.gif";
//	parent.fraCommand.imgNyuryoku.disabled=false;
//	parent.fraCommand.imgNyuryoku.src="images/nyuryoku.gif";
}
//-->
</script>

<body onload="CommandRedrawKoushinOK();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red" ><strong><%=xMsg%><p></strong></font>
	</td></tr></table>
	
</body>
</html>
<%
end sub

%>

