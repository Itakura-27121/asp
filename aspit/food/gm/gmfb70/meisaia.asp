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
'*  ﾌｧｲﾙ名		    : meisaia.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2005/02/25 Ver 001 版数を001とする  by 元野
'*  更新履歴　　	: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'************************************************************************

	Dim aglngRcdNum				'レコードナンバー
	Dim agstrTblData()			'表示用データ
	Dim agstrData()				'検索結果データ
	Dim agintRcdCnt				'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintKensakuHoko		'検索方向
	Dim agstrSQL				'SQL文
	
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintUpFlg
	Dim agintUpdPhase
	
	Dim aglngHyoujikensu		'明細部に表示件数
	Dim agintJokenFlg			'表示対象ﾌﾗｸﾞ(0:配送 1:締時間）
	Dim agintSetteiFlg			'配送設定(0:設定 1:未設定 2:全部）

	Dim agstrCenterCd			'配送センターｺｰﾄﾞ
	Dim agstrPatternCd
	Dim aglngTenpoCnt			'該当店舗数	
	Dim agstrSentaku			'営業所・店舗選択ﾌﾗｸﾞ

	'色定数
	Const COLOR_KIGYO = "#ffb466"
	Const COLOR_TENPO = "#ffcd95"
	Const COLOR_HEAD  = "#cc3300"

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg()
{

	document.frmMeisai.hidUpFlg.value=0;
	afFrmInfo(0);	
	return true;
	
}

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

function afFrmInfo(xFlg)
{
	if (xFlg == 0){
	//明細
		document.frmMeisai.action = "meisaia.asp"
		document.frmMeisai.target = "fraMeisai"
	}
	else{
	//修正
		document.frmMeisai.action = "nyuryoku.asp"
		document.frmMeisai.target = "fraUpdate"
	}
		
	frmMeisai.submit();

}
//-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd	 = ccur(Session("wk_ComCD"))	'引継業者CD
	agstrUserId		 = Session("LogonID")			'引継ﾕｰｻﾞID
	aglngHyoujikensu = Request("selKensu")			'引継明細部表示件数
	agintUpFlg		 = Request("hidUpFlg")
	agintUpdPhase	 = Request("hidUpdPhase")
	
	agstrCenterCd	 = Request("selCenterList")
	agstrPatternCd	 = Request("selPatternList")
	agintJokenFlg	 = Request("rdoJoken")			
	agintSetteiFlg	 = Request("rdoSettei")			
	agstrSentaku = Request("hidSentaku")
	
	'検索開始レコード位置設定 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0

	select case agintUpFlg
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData
	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②明細表示
		call afGetData
		
	end select
	
End sub
%>

<%
Sub afGetData()
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'*  更新履歴　: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'************************************************************************

Dim xIdx
Dim xJoin(2)

	xJoin(0)="INNER"
	xJoin(1)="LEFT"
	xJoin(2)="LEFT"
	
	agstrSQL = " SELECT 地区店舗.区分,地区店舗.企業CD,ﾊﾟﾀｰﾝ設定.配送部門CD,ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD,"
	agstrSQL = agstrSQL & " 地区店舗.地区CD,地区店舗.店舗CD,地区店舗.名称"
	For xIdx = 1 To 7
		agstrSQL = agstrSQL & " ,ﾊﾟﾀｰﾝ設定.納品日" & xIdx
	Next
	For xIdx = 1 To 7
		agstrSQL = agstrSQL & " ,ﾊﾟﾀｰﾝ設定.当日納品日" & xIdx
	Next
	agstrSQL = agstrSQL & " ,ISNULL(M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日,NULL)"	'追加
	agstrSQL = agstrSQL & " FROM (SELECT 1 区分,企業CD,0 地区CD,0 店舗CD,'基本設定' 名称,0 順位"
	agstrSQL = agstrSQL & "         FROM M_企業"
	agstrSQL = agstrSQL & "        WHERE 企業CD=" & aglngKigyoCd
	agstrSQL = agstrSQL & "    UNION"
    agstrSQL = agstrSQL & "       SELECT 2 区分,M_店舗.企業CD,M_店舗.地区CD,0 店舗CD,M_地区.地区名称 名称,M_店舗.地区CD 順位"
    agstrSQL = agstrSQL & "         FROM M_地区 INNER JOIN "
	agstrSQL = agstrSQL & " (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd &") AS M_店舗 " & xJoin(agintSetteiFlg) & " JOIN M_配送店舗設定"
	Select Case Cstr(agintSetteiFlg)
	Case "0"		'設定 
		agstrSQL = agstrSQL & "           ON M_店舗.店舗CD=M_配送店舗設定.店舗CD AND M_店舗.企業CD=M_配送店舗設定.企業CD"
		agstrSQL = agstrSQL & "           ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
		agstrSQL = agstrSQL & "        WHERE M_配送店舗設定.配送部門CD=" & agstrCenterCd
	Case "1","2"	'未設定 
		agstrSQL = agstrSQL & "           ON M_店舗.店舗CD=M_配送店舗設定.店舗CD"
		agstrSQL = agstrSQL & "           ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
		agstrSQL = agstrSQL & "              AND M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗区分<>2"
		IF Cstr(agintSetteiFlg)="1"Then	'全部
			agstrSQL = agstrSQL & "        WHERE M_配送店舗設定.配送部門CD Is null Or M_配送店舗設定.配送部門CD<>" & agstrCenterCd
		End If
	End Select
    agstrSQL = agstrSQL & "     GROUP BY M_店舗.企業CD,M_店舗.地区CD,M_地区.地区名称"
	agstrSQL = agstrSQL & "    UNION"
	agstrSQL = agstrSQL & "       SELECT 3 区分,M_店舗.企業CD,0 地区CD,M_店舗.店舗CD,M_店舗.店舗名称 名称,M_店舗.地区CD 順位"
	agstrSQL = agstrSQL & "         FROM M_地区 INNER JOIN "
	agstrSQL = agstrSQL & " (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd 
	if Trim(Request("txtFromCd"))<>"" then
		agstrSQL = agstrSQL & " AND 店舗CD>=" & Request("txtFromCd")
	end if
	if Trim(Request("txtToCd"))<>"" then
		agstrSQL = agstrSQL & " AND 店舗CD<=" & Request("txtToCd")
	end if
	if Trim(Request("txtName"))<>"" then
		agstrSQL = agstrSQL & " AND 店舗名称 like '%" & Request("txtName") & "%'"
	end if
	agstrSQL = agstrSQL & ") M_店舗 "
	agstrSQL = agstrSQL & xJoin(agintSetteiFlg) & " JOIN M_配送店舗設定"
	Select Case Cstr(agintSetteiFlg)
	Case "0"		'設定 
		agstrSQL = agstrSQL & "           ON M_店舗.店舗CD=M_配送店舗設定.店舗CD AND M_店舗.企業CD=M_配送店舗設定.企業CD"
		agstrSQL = agstrSQL & "           ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
		agstrSQL = agstrSQL & "        WHERE M_配送店舗設定.配送部門CD=" & agstrCenterCd
	Case "1","2"	'未設定 
		agstrSQL = agstrSQL & "           ON M_店舗.店舗CD=M_配送店舗設定.店舗CD"
		agstrSQL = agstrSQL & "           ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
		agstrSQL = agstrSQL & "              AND M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗区分<>2"
		IF Cstr(agintSetteiFlg)="1"Then	'全部
			agstrSQL = agstrSQL & "        WHERE M_配送店舗設定.配送部門CD Is null Or M_配送店舗設定.配送部門CD<>" & agstrCenterCd
		End If
	End Select
		
    agstrSQL = agstrSQL & ") 地区店舗 LEFT JOIN (SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,地区CD,店舗CD"
	For xIdx = 1 To 7
		agstrSQL = agstrSQL & " ,  SUM(CASE WHEN 当日納品区分 = 0 THEN 納品日" & xIdx & " ELSE 0 END) 納品日" & xIdx
	Next
	For xIdx = 1 To 7
		agstrSQL = agstrSQL & " ,  SUM(CASE WHEN 当日納品区分 = 1 THEN 納品日" & xIdx & " ELSE 0 END) 当日納品日" & xIdx
	Next
    agstrSQL = agstrSQL & "              FROM M_配送ﾊﾟﾀｰﾝ設定"
    agstrSQL = agstrSQL & "             WHERE 企業CD=" & aglngKigyoCd
    agstrSQL = agstrSQL & "               AND 配送部門CD=" & agstrCenterCd
    agstrSQL = agstrSQL & "               AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
    agstrSQL = agstrSQL & "          GROUP BY 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,地区CD,店舗CD) ﾊﾟﾀｰﾝ設定" 
    agstrSQL = agstrSQL & "        ON (地区店舗.店舗CD = ﾊﾟﾀｰﾝ設定.店舗CD)"
    agstrSQL = agstrSQL & "       AND (地区店舗.地区CD = ﾊﾟﾀｰﾝ設定.地区CD)"
    agstrSQL = agstrSQL & "       AND (地区店舗.企業CD = ﾊﾟﾀｰﾝ設定.企業CD)"

	'追加
    agstrSQL = agstrSQL & " LEFT JOIN M_配送ﾋﾟｯｷﾝｸﾞ日 "
    agstrSQL = agstrSQL & "        ON (地区店舗.店舗CD = M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD)"
    agstrSQL = agstrSQL & "       AND (地区店舗.地区CD = M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD)"
    agstrSQL = agstrSQL & "       AND (地区店舗.企業CD = M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD)"
    agstrSQL = agstrSQL & "       AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD=" & agstrCenterCd
    agstrSQL = agstrSQL & "       AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd

    agstrSQL = agstrSQL & "  ORDER BY 順位,地区店舗.店舗CD"      

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,aglngHyoujikensu,aglngRcdNum,agintRcdCnt,agstrData,True)
	select case agintResultFlg
	case SQL_DATA_NONE
		call asMessageHTML(0)
		exit sub
	
	case SQL_DATA_DEL
	'データ無し処理 
		call asMessageHTML(1)
		exit sub

	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit sub
	case else
	'HTML文作成
		call asEditHTML
	end select	
	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'*  更新履歴　: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'************************************************************************
Dim xIdx
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim xBtnNext
Dim xBtnBack

	select case agintResultFlg
	'ボタン表示なし
	case BUTTON_NONE
		xBtnNext=""
		xBtnBack=""
	'最後のページのときの処理
	case BUTTON_BACK
		xBtnNext=""
		xBtnBack="<input type='button' value='前のデータ' name='btnBefore' style='WIDTH: 75px;height:25px' onclick='frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();afRedraw_fraUpdate();'>"
	'途中のページのときの処理
	case BUTTON_BOTH
		xBtnNext="<input type='button' value='次のデータ' name='btnAfter' style='WIDTH: 75px;height:25px' onclick='frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();afRedraw_fraUpdate();'>"
		xBtnBack="<input type='button' value='前のデータ' name='btnBefore' style='WIDTH: 75px;height:25px' onclick='frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();afRedraw_fraUpdate();'>"
	'最初のページのときの処理
	case BUTTON_NEXT
		xBtnBack=""
		xBtnNext="<input type='button' value='次のデータ' name='btnAfter' style='WIDTH: 75px;height:25px' onclick='frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();afRedraw_fraUpdate();'>"
	end select	
		
	'HTML作成
	%>
<script Language="JavaScript">
<!--

function MovePage(xNum)
{
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidRcdNumber.value=<% = aglngHyoujikensu%> * (xNum - 2);
	frmMeisai.submit();
}
//-->
</script>

	<body onload="afRedraw_fraUpdate();">
	
	<center>
	<form action="meisaiA.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="720px">
	<tr>
		<td width="20%" align="right"></td>
		<td width="60%" align="center">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td width="25%" align="right"><%=xBtnBack%></td>
				<td width="50%" align="center">
					<table width="200" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr>		
						<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px">
							<font color="white">件数：</font>
							<font color="white"><strong><% = agintRcdCnt %></strong>件&nbsp;&nbsp;(</font>
							<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
							<%for xIdx=1 to (clng(agintRcdCnt)+clng(aglngHyoujikensu)-1)\clng(aglngHyoujikensu)
								if xIdx = clng(aglngRcdNum)/clng(aglngHyoujikensu)+1 then
									%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
								else
									%><option value="<%=xIdx%>"><%=xIdx%></option><%
								end if
							next%></select>
							<font color="white"> / <% = (clng(agintRcdCnt)+clng(aglngHyoujikensu)-1)\clng(aglngHyoujikensu) %>ページ）
							</font></td></tr>
					</table></td>
				<td width="25%" align="left"><%=xBtnNext%></td></tr>
			</table></td>
		<td width="20%" align="right">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td bgcolor="Salmon">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
				<td><font color="red"><b>当日配送可</b></font></td></tr>
			</table></td></tr>
	</table>

	<!--見出し・明細部-->
	<table WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<!--全体ﾍｯﾀﾞｰ-->
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="40%" height="14" align="center" colspan="4">
			<font color="white">名称</font></td>
		<td width="8%" height="14px" align="center">
			<font color="white">納品曜日</font></td>
		<td width="6%" height="14px" align="center">
			<font color="white">日</font></td>
		<td width="6%" height="14px" align="center">
			<font color="white">月</font></td>
		<td width="6%" height="14px" align="center">
			<font color="white">火</font></td>
		<td width="6%" height="14px" align="center">
			<font color="white">水</font></td>
		<td width="6%" height="14px" align="center">
			<font color="white">木</font></td>
		<td width="6%" height="14px" align="center">
			<font color="white">金</font></td>
		<td width="6%" height="14px" align="center">
			<font color="white">土</font></td>
		<td width="10%" height="14px" align="center">
			<font color="white">ﾋﾟｯｷﾝｸﾞ日</font></td></tr>

	<%'明細部作成
		call asEditSentakuMeisai
	%>

	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
	<input type="hidden" name="selKensu" value="<% = aglngHyoujikensu %>">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="<%= aglngRcdNum %>">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidRecCnt" value="<%= ubound(agstrData,2) %>">
	<input type="hidden" name="hidIndex" value="<% = apintI %>">
	<input type="hidden" name="hidSentaku" value="<%=agstrSentaku %>">
	<!--センター選択-->
	<input type="hidden" name="selCenterList" value="<% = Request("selCenterList") %>">
	<input type="hidden" name="selPatternList" value="<% = Request("selPatternList") %>">
	<input type="hidden" name="rdoSettei" value="<% = Request("rdoSettei") %>">
	<input type="hidden" name="rdoJoken" value="<% = Request("rdoJoken") %>">
	<input type="hidden" name="txtFromCd" value="<% = Request("txtFromCd") %>">
	<input type="hidden" name="txtToCd" value="<% = Request("txtToCd") %>">
	<input type="hidden" name="txtName" value="<% = Request("txtName") %>">

	<%
	for apintI=0 to ubound(agstrData,2)
	%>
		<!--更新区分-->
		<input type="hidden" name="hidKigyoCd<%=apintI%>" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidKBN<%=apintI%>" value="<% = agstrData(0,apintI) %>">
		<input type="hidden" name="hidTikuCd<%=apintI%>" value="<% = agstrData(4,apintI) %>">
		<input type="hidden" name="hidTenpoCd<%=apintI%>" value="<% = agstrData(5,apintI) %>">
		<input type="hidden" name="hidKigyoNm<%=apintI%>" value="<% = agstrData(6,apintI) %>">
		<input type="hidden" name="hidUpdPhase<%=apintI%>" value="0">
		<input type="hidden" name="hidNohin1_<%=apintI%>" value="<% = agstrData(7,apintI) %>">
		<input type="hidden" name="hidNohin2_<%=apintI%>" value="<% = agstrData(8,apintI) %>">
		<input type="hidden" name="hidNohin3_<%=apintI%>" value="<% = agstrData(9,apintI) %>">
		<input type="hidden" name="hidNohin4_<%=apintI%>" value="<% = agstrData(10,apintI) %>">
		<input type="hidden" name="hidNohin5_<%=apintI%>" value="<% = agstrData(11,apintI) %>">
		<input type="hidden" name="hidNohin6_<%=apintI%>" value="<% = agstrData(12,apintI) %>">
		<input type="hidden" name="hidNohin7_<%=apintI%>" value="<% = agstrData(13,apintI) %>">
		<input type="hidden" name="hidTodayNohin1_<%=apintI%>" value="<% = agstrData(14,apintI) %>">
		<input type="hidden" name="hidTodayNohin2_<%=apintI%>" value="<% = agstrData(15,apintI) %>">
		<input type="hidden" name="hidTodayNohin3_<%=apintI%>" value="<% = agstrData(16,apintI) %>">
		<input type="hidden" name="hidTodayNohin4_<%=apintI%>" value="<% = agstrData(17,apintI) %>">
		<input type="hidden" name="hidTodayNohin5_<%=apintI%>" value="<% = agstrData(18,apintI) %>">
		<input type="hidden" name="hidTodayNohin6_<%=apintI%>" value="<% = agstrData(19,apintI) %>">
		<input type="hidden" name="hidTodayNohin7_<%=apintI%>" value="<% = agstrData(20,apintI) %>">

		<input type="hidden" name="hidPickDay<%=apintI%>" value="<% = agstrData(21,apintI) %>">
	<%
	next
	%>
	</form>
	</center>
	
</body>
</html>

<%
end sub
%>

<%
Sub asEditSentakuMeisai()
'************************************************************************
'*  関数名　　: Sub asEditSentakuMeisai() 
'*  版数　　　: 001
'*  機能概要　: 選択明細作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'*  更新履歴　: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'************************************************************************
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintColor
Dim apstrMeisyo
Dim apintRow
Dim apintCol


	For apintI = 0 to ubound(agstrData,2)

		Select Case agstrData(0,apintI)	'区分
		'企業
		Case "1"
			apintColor = COLOR_KIGYO
			apstrMeisyo = "基本設定"
			apintCol="4"
		'地区
		Case "2"
			apintColor = MASTER_TABLE_FIELD
			apstrMeisyo = "地区"
			apintCol="3"
		'店舗
		Case "3"
			apintColor = COLOR_TENPO
			apstrMeisyo = "店舗"
			apintCol="3"
			
'			'通常発注が指定されていない場合は、前日発注日をｾｯﾄ
'			if afSetNohinbi(agstrData(7,apintI)) = "　" and _
'				afSetNohinbi(agstrData(8,apintI)) = "　" and _
'				afSetNohinbi(agstrData(9,apintI)) = "　" and _
'				afSetNohinbi(agstrData(10,apintI)) = "　" and _
'				afSetNohinbi(agstrData(11,apintI)) = "　" and _
'				afSetNohinbi(agstrData(12,apintI)) = "　" and _
'				afSetNohinbi(agstrData(13,apintI)) = "　" then
'				agstrData(7,apintI) = 7
'				agstrData(8,apintI) = 1
'				agstrData(9,apintI) = 2
'				agstrData(10,apintI) = 3
'				agstrData(11,apintI) = 4
'				agstrData(12,apintI) = 5
'				agstrData(13,apintI) = 6
'			end if									
			
		End Select
		%>

		<tr id="trDataRow<%=apintI %>" height="14px" bgcolor="<%=apintColor%>">			
			<%If Cstr(agstrData(0,apintI))<>"1" Then%>
				<td width="5%" height="10px" align="Left" rowspan="<%=apintRow%>">
					<font color="<%=COLOR_HEAD%>"><%=apstrMeisyo%></font></td>
			<%End IF%>
			<!--企業名-->
			<td width="40%" height="14px" align="left" colspan="<%=apintCol%>">
				<a href="javascript:frmMeisai.hidIndex.value= <%=apintI%>;frmMeisai.hidUpFlg.value=1;afFrmInfo(1);"><%= agstrData(6,apintI) %></a></td>
			<td width="8%" height="10px" align="center">
				<font color="SaddleBrown">発注曜日</font></td>
			<!--納品日1-->
			<td width="6%" height="10px" align="center" bgcolor="<% = afSetTodayColor(agstrData(14,apintI)) %>">
				<font id="fntNohinbi1_<%=apintI %>"><% = afSetNohinbi(agstrData(7,apintI)) %></font></td>
			<!--納品日2-->
			<td width="6%" height="10px" align="center" bgcolor="<% = afSetTodayColor(agstrData(15,apintI)) %>">
				<font id="fntNohinbi2_<%=apintI %>"><% = afSetNohinbi(agstrData(8,apintI)) %></font></td>
			<!--納品日3-->
			<td width="6%" height="10px" align="center" bgcolor="<% = afSetTodayColor(agstrData(16,apintI)) %>">
				<font id="fntNohinbi3_<%=apintI %>"><% = afSetNohinbi(agstrData(9,apintI)) %></font></td>
			<!--納品日4-->
			<td width="6%" height="10px" align="center" bgcolor="<% = afSetTodayColor(agstrData(17,apintI)) %>">
				<font id="fntNohinbi4_<%=apintI %>"><% = afSetNohinbi(agstrData(10,apintI)) %></font></td>
			<!--納品日5-->
			<td width="6%" height="10px" align="center" bgcolor="<% = afSetTodayColor(agstrData(18,apintI)) %>">
				<font id="fntNohinbi5_<%=apintI %>"><% = afSetNohinbi(agstrData(11,apintI)) %></font></td>
			<!--納品日6-->
			<td width="6%" height="10px" align="center" bgcolor="<% = afSetTodayColor(agstrData(19,apintI)) %>">
				<font id="fntNohinbi6_<%=apintI %>"><% = afSetNohinbi(agstrData(12,apintI)) %></font></td>
			<!--納品日7-->
			<td width="6%" height="10px" align="center" bgcolor="<% = afSetTodayColor(agstrData(20,apintI)) %>">
				<font id="fntNohinbi7_<%=apintI %>"><% = afSetNohinbi(agstrData(13,apintI)) %></font></td>
			<!--ﾋﾟｯｷﾝｸﾞ日-->
			<td width="10%" height="10px" align="center">
				<font id="fntPickDay_<%=apintI %>">
<%				if isnull(agstrData(21,apintI)) or agstrData(21,apintI) = "" then	%>
					　
<%				else	%>
					<% = agstrData(21,apintI) & "日前" %>
<%				end if	%>
				</font></td>
		</tr>
<%

	Next

end sub
%>

<%
function afUpdate()
'******************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'*  更新履歴　: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'******************************************************************************
Dim apobjCommand        'ｺﾏﾝﾄﾞ
Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintSentaku		'選択区分
Dim apstrTodayNohin
Dim apstrNohin(6)
Dim apFlg
Dim xSql
Dim xData()
Dim xSysDate
Dim apstrTodayFlg
Dim xTemp()
Dim xTmpCnt
Dim xUpFlg
Dim xUpFlg2				'追加
Dim xIdx
Dim xJouiFlg

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	'データベース接続
	if cfConnectDatabase=false then
		call asMessageHTML(99)
		exit function
	end if

	objConn.BeginTrans'ﾄﾗﾝｻﾞｸｼｮﾝ

	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	apstrTodayFlg=0 

	'****** Delete ******
	xSql = "DELETE FROM M_配送ﾊﾟﾀｰﾝ設定"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
	xSql = xSql & " AND 地区CD=" & Request("hidTikuCd")
	xSql = xSql & " AND 店舗CD=" & Request("hidTenpoCd")
		   
	objconn.execute xSql
	if err<>0 then'異常終了
		xErrFlg = 1
		 objConn.RollbackTrans'ﾛｰﾙﾊﾞｯｸ
		call asMessageHTML(SQL_NG)
		exit function
	end if

	'追加
	xSql = "DELETE FROM M_配送ﾋﾟｯｷﾝｸﾞ日"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
	xSql = xSql & " AND 地区CD=" & Request("hidTikuCd")
	xSql = xSql & " AND 店舗CD=" & Request("hidTenpoCd")
		   
	objconn.execute xSql
	if err<>0 then'異常終了
		xErrFlg = 1
		 objConn.RollbackTrans'ﾛｰﾙﾊﾞｯｸ
		call asMessageHTML(SQL_NG)
		exit function
	end if

	If agintUpdPhase = "2" Then
		apstrTodayNohin = split(Request("hidTodayNohin"),",")
		For apintIndex = 0 To 6
			If cfSetZero(trim(apstrTodayNohin(apintIndex)))<>0 Then 
				apstrTodayFlg=1 
				Exit For
			End If	
		Next
	
		For apintIndex = 0 To 6 
			apstrNohin(apintIndex) = Request("selNohinbi" & apintIndex + 1 )
		Next

		xUpFlg=0
		xJouiFlg=0
		For apFlg = 0 To 1
			
			if Request("hidTenpoCd")<>"0" then				
				xSql = "SELECT 納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7"
				xSql = xSql & " FROM M_配送ﾊﾟﾀｰﾝ設定 INNER JOIN M_店舗"
				xSql = xSql & "  ON M_配送ﾊﾟﾀｰﾝ設定.企業CD=M_店舗.企業CD"
				xSql = xSql & " AND M_配送ﾊﾟﾀｰﾝ設定.地区CD=M_店舗.地区CD"
				xSql = xSql & " WHERE M_配送ﾊﾟﾀｰﾝ設定.企業CD=" & aglngKigyoCd
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.配送部門CD=" & agstrCenterCd
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.当日納品区分=" & apFlg
				xSql = xSql & "   AND M_店舗.店舗CD=" & Request("hidTenpoCd")
   				select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
				case SQL_SUCCESS	
				'正常
					xJouiFlg=1
					for xIdx=0 to 6
						if apFlg=0 then
							if cint(xTemp(xIdx,0))<>cint(cfSetZero(trim(apstrNohin(xIdx)))) then
								xUpFlg=1
								exit for
							end if
						else
							if cint(xTemp(xIdx,0))<>cint(cfSetZero(trim(apstrTodayNohin(xIdx)))) then
								xUpFlg=1
								exit for
							end if
						end if
					next
				case SQL_NG
				'エラー
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					call asMessageHTML(SQL_NG)
					exit function
				case SQL_DATA_NONE
				'検索データ無し
					if xJouiFlg=1 and apstrTodayFlg=1 then 
						xUpFlg=1
					else
						xSql = "SELECT 納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7"
						xSql = xSql & " FROM M_配送ﾊﾟﾀｰﾝ設定"
						xSql = xSql & " WHERE M_配送ﾊﾟﾀｰﾝ設定.企業CD=" & aglngKigyoCd
						xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.配送部門CD=" & agstrCenterCd
						xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
						xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.当日納品区分=" & apFlg
						xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.地区CD=0" 
						xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.店舗CD=0" 
	   					select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
						case SQL_SUCCESS
						'正常
							if xJouiFlg=0 then
								for xIdx=0 to 6
									if apFlg=0 then
										if cint(xTemp(xIdx,0))<>cint(cfSetZero(trim(apstrNohin(xIdx)))) then
											xUpFlg=1
											exit for
										end if
									else
										if cint(xTemp(xIdx,0))<>cint(cfSetZero(trim(apstrTodayNohin(xIdx)))) then
											xUpFlg=1
											exit for
										end if
									end if
								next
							end if
						case SQL_NG
						'エラー
							objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
							call asMessageHTML(SQL_NG)
							exit function
						case SQL_DATA_NONE
							if apstrTodayFlg=1 or apFlg=0 then
								xUpFlg=1
							end if
						end select
					end if
				end select	
			end if
			
			if Request("hidTikuCd")<>"0" then				
				xSql = "SELECT 納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7"
				xSql = xSql & " FROM M_配送ﾊﾟﾀｰﾝ設定 "
				xSql = xSql & " WHERE M_配送ﾊﾟﾀｰﾝ設定.企業CD=" & aglngKigyoCd
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.配送部門CD=" & agstrCenterCd
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.当日納品区分=" & apFlg
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.地区CD=0" 
				xSql = xSql & "   AND M_配送ﾊﾟﾀｰﾝ設定.店舗CD=0" 
	   			select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
				case SQL_SUCCESS	
				'正常
					for xIdx=0 to 6
						if apFlg=0 then
							if cint(xTemp(xIdx,0))<>cint(cfSetZero(trim(apstrNohin(xIdx)))) then
								xUpFlg=1
								exit for
							end if
						else
							if cint(xTemp(xIdx,0))<>cint(cfSetZero(trim(apstrTodayNohin(xIdx)))) then
								xUpFlg=1
								exit for
							end if
						end if
					next
				case SQL_NG
				'エラー
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					call asMessageHTML(SQL_NG)
					exit function
				case SQL_DATA_NONE
					if apstrTodayFlg=1 or apFlg=0 then
						xUpFlg=1
					end if
				end select
			end if			
		next	

		if Request("hidTikuCd")="0" and Request("hidTenpoCd")="0" then
			xUpFlg=1
		end if

		'****** Insert ******
		if xUpFlg=1 then
			For apFlg = 0 To 1
				If apFlg=1 And apstrTodayFlg=0 Then Exit For
				xSql = "INSERT INTO M_配送ﾊﾟﾀｰﾝ設定 ("
				xSql = xSql & "企業CD," 
				xSql = xSql & "配送部門CD," 
				xSql = xSql & "配送ﾊﾟﾀｰﾝCD," 
				xSql = xSql & "地区CD," 
				xSql = xSql & "店舗CD," 
				xSql = xSql & "当日納品区分," 
				For apintIndex = 1 To 7
					xSql = xSql & "納品日" & apintIndex & "," 
				Next
				xSql = xSql & "ﾕｰｻﾞID,更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & aglngKigyoCd & "," 
				xSql = xSql & agstrCenterCd & ","
				xSql = xSql & agstrPatternCd & ","
				xSql = xSql & Request("hidTikuCd") & ","
				xSql = xSql & Request("hidTenpoCd") & ","
				xSql = xSql & apFlg & ","
				If apFlg = 0 Then	'納品日
					For apintIndex = 0 To 6
						xSql = xSql & cfSetZero(trim(apstrNohin(apintIndex))) & ","
					Next
				Else	'当日納品日
					For apintIndex = 0 To 6
						xSql = xSql & cfSetZero(trim(apstrTodayNohin(apintIndex))) & ","
					Next
				End If		
				xSql = xSql & "'" & agstrUserId & "',"
				xSql = xSql & "'" & xSysDate & "')"
	
				objconn.execute xSql

				if err<>0 then				'異常終了
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					call asMessageHTML(SQL_NG)
					exit function
				end if
			Next
		end if


		xUpFlg2=0	'追加
		xJouiFlg=0
			
		if Request("hidTenpoCd")<>"0" then				
			xSql = "SELECT ﾋﾟｯｷﾝｸﾞ日"	'追加
			xSql = xSql & " FROM M_配送ﾋﾟｯｷﾝｸﾞ日 INNER JOIN M_店舗"
			xSql = xSql & "   ON M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD=M_店舗.企業CD"
			xSql = xSql & "  AND M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD=M_店舗.地区CD"

			xSql = xSql & " WHERE M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD=" & aglngKigyoCd
			xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD=" & agstrCenterCd
			xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
			xSql = xSql & "   AND M_店舗.店舗CD=" & Request("hidTenpoCd")
   			select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
			case SQL_SUCCESS	
			'正常
				xJouiFlg=1
				'追加
				if cint(xTemp(0,0))<>cint(cfSetZero(trim(Request("selPickDay")))) then
					xUpFlg2=1
				end if
			case SQL_NG
			'エラー
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				call asMessageHTML(SQL_NG)
				exit function
			case SQL_DATA_NONE
			'検索データ無し
				if xJouiFlg=1 then 
					xUpFlg2=1	'追加
				else
					xSql = "SELECT ﾋﾟｯｷﾝｸﾞ日"	'追加
					xSql = xSql & " FROM M_配送ﾋﾟｯｷﾝｸﾞ日"
					xSql = xSql & " WHERE M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD=" & aglngKigyoCd
					xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD=" & agstrCenterCd
					xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
					xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD=0" 
					xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD=0" 
	   				select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
					case SQL_SUCCESS
					'正常
						if xJouiFlg=0 then
							'追加
							if cint(xTemp(0,0))<>cint(cfSetZero(trim(Request("selPickDay")))) then
								xUpFlg2=1
							end if
						end if
					case SQL_NG
					'エラー
						objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
						call asMessageHTML(SQL_NG)
						exit function
					case SQL_DATA_NONE
						xUpFlg2=1	'追加
					end select
				end if
			end select	
		end if
			
		if Request("hidTikuCd")<>"0" then				
			xSql = "SELECT ﾋﾟｯｷﾝｸﾞ日"	'追加
			xSql = xSql & " FROM M_配送ﾋﾟｯｷﾝｸﾞ日"
			xSql = xSql & " WHERE M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD=" & aglngKigyoCd
			xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD=" & agstrCenterCd
			xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
			xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD=0" 
			xSql = xSql & "   AND M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD=0" 
	   		select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
			case SQL_SUCCESS	
			'正常
				'追加
				if cint(xTemp(0,0))<>cint(cfSetZero(trim(Request("selPickDay")))) then
					xUpFlg2=1
				end if
			case SQL_NG
			'エラー
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				call asMessageHTML(SQL_NG)
				exit function
			case SQL_DATA_NONE
				xUpFlg2=1	'追加
			end select
		end if			

		if Request("hidTikuCd")="0" and Request("hidTenpoCd")="0" then
			xUpFlg2=1	'追加
		end if

		'追加
		if xUpFlg2=1 and trim(Request("selPickDay"))<>"9" then
			xSql = "INSERT INTO M_配送ﾋﾟｯｷﾝｸﾞ日 ("
			xSql = xSql & "企業CD," 
			xSql = xSql & "配送部門CD," 
			xSql = xSql & "配送ﾊﾟﾀｰﾝCD," 
			xSql = xSql & "地区CD," 
			xSql = xSql & "店舗CD," 
			xSql = xSql & "ﾋﾟｯｷﾝｸﾞ日," 
			xSql = xSql & "ﾕｰｻﾞID,更新日付"
			xSql = xSql & ") VALUES ("
			xSql = xSql & aglngKigyoCd & "," 
			xSql = xSql & agstrCenterCd & ","
			xSql = xSql & agstrPatternCd & ","
			xSql = xSql & Request("hidTikuCd") & ","
			xSql = xSql & Request("hidTenpoCd") & ","
			if Request("selPickDay") = "9" then
				xSql = xSql & "NULL,"
			else
				xSql = xSql & cint(cfSetZero(trim(Request("selPickDay")))) & ","
			end if
			xSql = xSql & "'" & agstrUserId & "',"
			xSql = xSql & "'" & xSysDate & "')"
	
			objconn.execute xSql

			if err<>0 then				'異常終了
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				call asMessageHTML(SQL_NG)
				exit function
			end if
		end if

	End If
	
	objConn.CommitTrans				'ｺﾐｯﾄ

	call cfCloseDatabase		'データベース接続解除
	
	afUpdate=true

end function
%>

<%
function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	select case apintNohinbi
	case "1"
	    afSetNohinbi = "日"
	case "2"
	    afSetNohinbi = "月"
	case "3"
	    afSetNohinbi = "火"
	case "4"
	    afSetNohinbi = "水"
	case "5"
	    afSetNohinbi = "木"
	case "6"
	    afSetNohinbi = "金"
	case "7"
	    afSetNohinbi = "土"
	case else
	    afSetNohinbi = "　"
	end select

end function
%>

<%
function afSetTodayColor(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetTodayColor() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: afSetTodayColor
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	select case apintNohinbi
	case "1","2","3","4","5","6","7"
	    afSetTodayColor = "Salmon"
	case else
	    afSetTodayColor = ""
	end select

end function
%>

<%
sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "企業仕入先マスタが登録されていません"
		case 1
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 2
			apstrMsg = "仕入先営業所設定マスタが登録されていません"
		case 3
			apstrMsg = "更新に失敗しました"
		case 4
			apstrMsg = "店舗マスタが登録されていません"
		case 5
			apstrMsg = "更新しました"
		case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
