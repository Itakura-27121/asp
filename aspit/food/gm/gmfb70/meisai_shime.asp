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
'*  ﾌｧｲﾙ名		    : meisai_shime.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴        : 2005/02/25 Ver 001 版数を001とする  by 元野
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
	Dim agintTodayUpdFlg		'当日分更新ﾌﾗｸﾞ
	Dim aglngTenpoCnt			'該当店舗数	
	Dim agstrTodayUpdFlg_Yobi	'当日分更新ﾌﾗｸﾞ（曜日毎）
	Dim agstrKirikaeTime()		'発注日切替時間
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
		document.frmMeisai.action = "meisai_shime.asp"
		document.frmMeisai.target = "fraMeisai"
	}
	else{
	//修正
		document.frmMeisai.action = "nyuryoku_shime.asp"
		document.frmMeisai.target = "fraUpdate"
	}
	
	frmMeisai.submit();

}

-->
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
	
	agintTodayUpdFlg = Request("hidTodayUpdFlg")
	agstrTodayUpdFlg_Yobi = split(Request("hidTodayUpdFlg_Yobi"),",")
	
	'検索開始レコード位置設定 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0

	select case agintUpFlg
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData_ALL
	'◆前へ・次へボタンで更新あり	
	case "1"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②明細表示
		call afGetData_ALL
	end select
	

End sub
%>

<%
Sub afGetData_ALL()
'************************************************************************
'*  関数名　　: Sub afGetData_ALL() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 発注日は'9999/99/99'固定
'*  更新履歴  : 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xIdx
Dim xJoin(2)

	xJoin(0)="INNER"
	xJoin(1)="LEFT"
	xJoin(2)="LEFT"

	agstrSQL = "SELECT 地区店舗.区分,地区店舗.企業CD,締時間.配送部門CD,締時間.配送ﾊﾟﾀｰﾝCD,"
	agstrSQL = agstrSQL & " 地区店舗.地区CD,地区店舗.店舗CD,地区店舗.名称"
	For xIdx = 1 To 7
		agstrSQL = agstrSQL & ",MAX(発注曜日" & xIdx & ") as 発注曜日" & xIdx 
	Next
	For xIdx = 1 To 7
		agstrSQL = agstrSQL & ",MAX(当日発注曜日" & xIdx & ") as 当日発注曜日" & xIdx 
	Next
	agstrSQL = agstrSQL & " FROM (SELECT 1 区分,企業CD,0 地区CD,0 店舗CD,'基本設定' 名称,0 順位"
	agstrSQL = agstrSQL & "         FROM M_企業"
	agstrSQL = agstrSQL & "        WHERE 企業CD=" & aglngKigyoCd
	agstrSQL = agstrSQL & "    UNION"
    agstrSQL = agstrSQL & "       SELECT 2 区分,M_店舗.企業CD,M_店舗.地区CD,0 店舗CD,M_地区.地区名称 名称,M_店舗.地区CD 順位"
'' chg-sta 2007/11/21
	agstrSQL = agstrSQL & "    from M_地区 inner join (select * from M_店舗 where 企業CD = " & aglngKigyoCd
	agstrSQL = agstrSQL & "    ) as M_店舗 " & xJoin(agintSetteiFlg) & " join M_配送店舗設定 "
''    agstrSQL = agstrSQL & "         FROM M_地区 INNER JOIN M_店舗 " & xJoin(agintSetteiFlg) & " JOIN M_配送店舗設定"
'' chg-end 2007/11/21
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
	agstrSQL = agstrSQL & ") 地区店舗 LEFT JOIN (SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,地区CD,店舗CD,発注日"
	For xIdx = 1 To 7
				agstrSQL = agstrSQL & ",CASE WHEN 当日納品区分=0 AND 発注曜日=" & xIdx & " THEN 発注締時間 END 発注曜日" & xIdx
	Next
	For xIdx = 1 To 7
				agstrSQL = agstrSQL & ",CASE WHEN 当日納品区分=1 AND 発注曜日=" & xIdx & " THEN 発注締時間 END 当日発注曜日" & xIdx
	Next
	agstrSQL = agstrSQL & "             FROM M_発注締時間配送"
	agstrSQL = agstrSQL & "            WHERE 企業CD=" & aglngKigyoCd
	agstrSQL = agstrSQL & "              AND 配送部門CD=" & agstrCenterCd
	agstrSQL = agstrSQL & "              AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
	agstrSQL = agstrSQL & "              AND 発注日='9999/99/99') 締時間"
    agstrSQL = agstrSQL & "        ON (地区店舗.店舗CD = 締時間.店舗CD)"
    agstrSQL = agstrSQL & "       AND (地区店舗.地区CD = 締時間.地区CD)"
    agstrSQL = agstrSQL & "       AND (地区店舗.企業CD = 締時間.企業CD)"
    agstrSQL = agstrSQL & "  GROUP BY 順位,地区店舗.区分,地区店舗.企業CD,締時間.配送部門CD,"
    agstrSQL = agstrSQL & "           締時間.配送ﾊﾟﾀｰﾝCD,地区店舗.地区CD,地区店舗.店舗CD,地区店舗.名称"
    agstrSQL = agstrSQL & "  ORDER BY 順位,地区店舗.店舗CD"

	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,aglngHyoujikensu,aglngRcdNum,agintRcdCnt,agstrData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
		call asMessageHTML(SQL_DATA_NONE)
		exit sub
	case SQL_DATA_DEL
		call asMessageHTML(SQL_DATA_DEL)
		exit sub
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'発注日切替時間取得
		if afGetControlM() = false then exit sub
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
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xIdx
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apCol	'colspn数
Dim xBtnNext
Dim xBtnBack
		
	if agstrData(0,apintI) <> "1" then
		if agintResultFlg=200 or agintResultFlg=100 then 
			apCol=3
		else	
			apCol=2
		end if
	else
		if agintResultFlg=200 or agintResultFlg=100 then 
			apCol=2
		else	
			apCol=1
		end if
	end if		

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
	<form action="meisai_shime.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="720px">
	<tr>
		<td width="25%" align="right">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
					<tr>
					<td>
					<font color="red"><b>
					発注日切替時間：<%=agstrKirikaeTime(0,0)%>
					<br>00:00～<%=agstrKirikaeTime(0,0)%>は前日扱い</b></font>
					</td>
					</tr>
				</table>
		</td>
		<td width="55%" align="center">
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
				<td><font color="red"><b>上段:通常納品<br>下段:当日納品</b></font></td></tr>
			</table></td></tr>
	</table>
	<!--見出し・明細部-->
	<table WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<!--全体ﾍｯﾀﾞｰ-->
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td width="38%" height="14" align="center" colspan="<%=apCol%>">
				<font color="white">名称</font>
			</td>
			<td width="7%" height="14px" align="center">
				<font color="white">日</font>
			</td>
			<td width="7%" height="14px" align="center">
				<font color="white">月</font>
			</td>
			<td width="7%" height="14px" align="center">
				<font color="white">火</font>
			</td>
			<td width="7%" height="14px" align="center">
				<font color="white">水</font>
			</td>
			<td width="7%" height="14px" align="center">
				<font color="white">木</font>
			</td>
			<td width="7%" height="14px" align="center">
				<font color="white">金</font>
			</td>
			<td width="7%" height="14px" align="center">
				<font color="white">土</font>
			</td>
		</tr>

	<%'明細部作成
		call asEditSentakuMeisai
	%>
	

	<input type="hidden" name="hidGyoshaCd" value="<% = aglngKigyoCd %>">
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
		<input type="hidden" name="hidKBN<%=apintI%>" value="<% = agstrData(0,apintI) %>">
		<input type="hidden" name="hidKigyoCd<%=apintI%>" value="<% = aglngKigyoCd %>">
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
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintColor
Dim apstrMeisyo
Dim apintRow
Dim apintCol


	For apintI = 0 to ubound(agstrData,2)

		Select Case agstrData(0,apintI)'区分
		'企業
		Case "1"
			apintColor = COLOR_KIGYO
			apstrMeisyo = "基本設定"
			apintCol="2"
		'地区
		Case "2"
			apintColor = MASTER_TABLE_FIELD
			apstrMeisyo = "地区"
			apintCol="1"
		'店舗
		Case "3"
			apintColor = COLOR_TENPO
			apstrMeisyo = "店舗"
			apintCol="1"
		End Select
		%>

		<tr id="trDataRow<%=apintI %>" height="14px" bgcolor="<%=apintColor%>">

			<%If agstrData(0,apintI)<>"1" Then%>
				<td width="5%" height="10px" align="Left">
					<font color="<%=COLOR_HEAD%>"><%=apstrMeisyo%></font>
				</td>
			<%End IF%>

			<!--企業名-->
			<td width="36%" height="14px" align="left" colspan="<%=apintCol%>">
			<%'If Cstr(agstrData(0,apintI))="1" AND Cstr(agintSetteiFlg)<>"0" Then%>
			<!--		<font color="<%=COLOR_HEAD%>"><%=apstrMeisyo%></font>-->
			<%'Else%>
				<a href="javascript:frmMeisai.hidIndex.value= <%=apintI%>;frmMeisai.hidUpFlg.value=1;afFrmInfo(1);"><%= agstrData(6,apintI) %>
				</a>
			<%'End If%>
			</td>			
			
			<!--納品日1-->
			<td width="7%" height="10px" align="center">
				<font id="fntNohinbi1_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(7,apintI)) %></font>
				<br>
				<font id="fntTodayNohinbi1_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(14,apintI)) %></font>
			</td>
			<!--納品日2-->
			<td width="7%" height="10px" align="center">
				<font id="fntNohinbi2_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(8,apintI)) %></font>
				<br>
				<font id="fntTodayNohinbi2_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(15,apintI)) %></font>
			</td>
			<!--納品日3-->
			<td width="7%" height="10px" align="center">
				<font id="fntNohinbi3_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(9,apintI)) %></font>
				<br>
				<font id="fntTodayNohinbi3_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(16,apintI)) %></font>
			</td>
			<!--納品日4-->
			<td width="7%" height="10px" align="center">
				<font id="fntNohinbi4_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(10,apintI)) %></font>
				<br>
				<font id="fntTodayNohinbi4_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(17,apintI)) %></font>
			</td>
			<!--納品日5-->
			<td width="7%" height="10px" align="center">
				<font id="fntNohinbi5_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(11,apintI)) %></font>
				<br>
				<font id="fntTodayNohinbi5_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(18,apintI)) %></font>
			</td>
			<!--納品日6-->
			<td width="7%" height="10px" align="center">
				<font id="fntNohinbi6_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(12,apintI)) %></font>
				<br>
				<font id="fntTodayNohinbi6_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(19,apintI)) %></font>
			</td>
			<!--納品日7-->
			<td width="7%" height="10px" align="center">
				<font id="fntNohinbi7_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(13,apintI)) %></font>
				<br>
				<font id="fntTodayNohinbi7_<%=apintI %>"><% = afSetShimeJikan(1,agstrData(20,apintI)) %></font>
			</td>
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
'*  更新履歴  : 2005/03/02 Ver 001 版数を001とする  by 元野
'******************************************************************************
Dim apobjCommand            'ｺﾏﾝﾄﾞ
Dim apintIndex				'ﾙｰﾌﾟｶｳﾝﾀ
Dim apstrMeisaiData			'更新内容(店舗)
Dim apstrShimeTime			'発注締時間
Dim apstrTodayUpdFlg
Dim apFlg
Dim xSql
Dim xData()
Dim xSysDate
Dim apstrTodayFlg
Dim xUpFlg
Dim xTmpCnt
Dim xTemp()
Dim xIdx
Dim xRow
Dim xJouiFlg

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if

	objConn.BeginTrans'ﾄﾗﾝｻﾞｸｼｮﾝ

	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	apstrTodayFlg=0 

	'****** Delete ******
	xSql = "DELETE FROM M_発注締時間配送"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
	xSql = xSql & " AND 地区CD=" & Request("hidTikuCd")
	xSql = xSql & " AND 店舗CD=" & Request("hidTenpoCd")
	xSql = xSql & " AND 発注日='9999/99/99'"
		   
	objconn.execute xSql

	if err<>0 then'異常終了
		xErrFlg = 1
		 objConn.RollbackTrans'ﾛｰﾙﾊﾞｯｸ
		call asDisplayMsg(99)
		exit function
	end if
	
	If agintUpdPhase ="2" then
		xUpFlg=0
		xJouiFlg=0
		For apFlg = 0 To 1
				
			if Request("hidTenpoCd")<>"0" then				
				xSql = "SELECT 発注曜日,発注締時間"
				xSql = xSql & " FROM M_発注締時間配送 INNER JOIN M_店舗"
				xSql = xSql & "  ON M_発注締時間配送.企業CD=M_店舗.企業CD"
				xSql = xSql & " AND M_発注締時間配送.地区CD=M_店舗.地区CD"
				xSql = xSql & " WHERE M_発注締時間配送.企業CD=" & aglngKigyoCd
				xSql = xSql & "   AND M_発注締時間配送.配送部門CD=" & agstrCenterCd
				xSql = xSql & "   AND M_発注締時間配送.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
				xSql = xSql & "   AND M_発注締時間配送.発注日='9999/99/99'"
				xSql = xSql & "   AND M_発注締時間配送.当日納品区分=" & apFlg
				xSql = xSql & "   AND M_店舗.店舗CD=" & Request("hidTenpoCd")
				xSql = xSql & " ORDER BY 発注曜日"
   				select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
				case SQL_SUCCESS	
				'正常
					xJouiFlg=1
					for xIdx=0 to xTmpCnt-1
						if xUpFlg=1 then exit for
						if apFlg=0 then
							if xTemp(1,xIdx)<>Request("selNohinbi_HH" & xIdx + 1 ) & ":" & Request("selNohinbi_NN" & xIdx + 1 ) then
								xUpFlg=1
								exit for
							end if
						else
							for xRow=0 to 6
								if cint(xTemp(0,xIdx))<>cint(xRow+1) then
									if Request("selNohinbi_HH" & xRow + 1 ) & ":" & Request("selNohinbi_NN" & xRow + 1 )<>":" then
										xUpFlg=1
										exit for
									end if
									xRow=xRow+1
								else
									exit for
								end if
							next
							if xTemp(1,xIdx)<>Request("selNohinbi_HH" & xRow + 1 ) & ":" & Request("selNohinbi_NN" & xRow + 1 ) then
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
					if xJouiFlg=1 then 
						for xIdx=0 to 6
							if Request("selTodayNohinbi_HH" & xIdx + 1 ) & ":" & Request("selTodayNohinbi_NN" & xIdx + 1 )<>":" then
								xUpFlg=1
								exit for
							end if
						next
					else
						xSql = "SELECT 発注曜日,発注締時間"
						xSql = xSql & " FROM M_発注締時間配送"
						xSql = xSql & " WHERE M_発注締時間配送.企業CD=" & aglngKigyoCd
						xSql = xSql & "   AND M_発注締時間配送.配送部門CD=" & agstrCenterCd
						xSql = xSql & "   AND M_発注締時間配送.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
						xSql = xSql & "   AND M_発注締時間配送.発注日='9999/99/99'"
						xSql = xSql & "   AND M_発注締時間配送.当日納品区分=" & apFlg
						xSql = xSql & "   AND M_発注締時間配送.地区CD=0"
						xSql = xSql & "   AND M_発注締時間配送.店舗CD=0"
						xSql = xSql & " ORDER BY 発注曜日"
						select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
						case SQL_SUCCESS	
						'正常
							for xIdx=0 to xTmpCnt-1
								if xUpFlg=1 then exit for
								if apFlg=0 then
									if xTemp(1,xIdx)<>Request("selNohinbi_HH" & xIdx + 1 ) & ":" & Request("selNohinbi_NN" & xIdx + 1 ) then
										xUpFlg=1
										exit for
									end if
								else
									for xRow=0 to 6
										if cint(xTemp(0,xIdx))<>cint(xRow+1) then
											if Request("selTodayNohinbi_HH" & xRow + 1 ) & ":" & Request("selTodayNohinbi_NN" & xRow + 1 )<>":" then
												xUpFlg=1
												exit for
											end if
											xRow=xRow+1
										else
											exit for
										end if
									next
									if xTemp(1,xIdx)<>Request("selTodayNohinbi_HH" & xRow + 1 ) & ":" & Request("selTodayNohinbi_NN" & xRow + 1 ) then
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
							for xIdx=0 to 6
								if Request("selTodayNohinbi_HH" & xIdx + 1 ) & ":" & Request("selTodayNohinbi_NN" & xIdx + 1 )<>":" then
									xUpFlg=1
									exit for
								end if
							next
						end select
					end if
				end select
			end if
				
			if Request("hidTikuCd")<>"0" then				
				xSql = "SELECT 発注曜日,発注締時間"
				xSql = xSql & " FROM M_発注締時間配送"
				xSql = xSql & " WHERE M_発注締時間配送.企業CD=" & aglngKigyoCd
				xSql = xSql & "   AND M_発注締時間配送.配送部門CD=" & agstrCenterCd
				xSql = xSql & "   AND M_発注締時間配送.配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
				xSql = xSql & "   AND M_発注締時間配送.発注日='9999/99/99'"
				xSql = xSql & "   AND M_発注締時間配送.当日納品区分=" & apFlg
				xSql = xSql & "   AND M_発注締時間配送.地区CD=0"
				xSql = xSql & "   AND M_発注締時間配送.店舗CD=0"
				xSql = xSql & " ORDER BY 発注曜日"
				select case cfMkArraySearchData(xSql,xTmpCnt,xTemp,false)
				case SQL_SUCCESS	
				'正常
					for xIdx=0 to xTmpCnt-1
						if xUpFlg=1 then exit for
						if apFlg=0 then
							if xTemp(1,xIdx)<>Request("selNohinbi_HH" & xIdx + 1 ) & ":" & Request("selNohinbi_NN" & xIdx + 1 ) then
								xUpFlg=1
								exit for
							end if
						else
							for xRow=0 to 6
								if cint(xTemp(0,xIdx))<>cint(xRow+1) then
									if Request("selTodayNohinbi_HH" & xRow + 1 ) & ":" & Request("selTodayNohinbi_NN" & xRow + 1 )<>":" then
										xUpFlg=1
										exit for
									end if
									xRow=xRow+1
								else
									exit for
								end if
							next
							if xTemp(1,xIdx)<>Request("selTodayNohinbi_HH" & xRow + 1 ) & ":" & Request("selTodayNohinbi_NN" & xRow + 1 ) then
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
					for xIdx=0 to 6
						if Request("selTodayNohinbi_HH" & xIdx + 1 ) & ":" & Request("selTodayNohinbi_NN" & xIdx + 1 )<>":" then
							xUpFlg=1
							exit for
						end if
					next
				end select
			end if			
		next
		
		if Request("hidTikuCd")="0" and Request("hidTenpoCd")="0" then
			xUpFlg=1
		end if
		
		'****** Insert ******
		if xUpFlg=1 then
			For apFlg = 0 To 1
				For apintIndex = 0 To 6
					If apFlg=1 And (Request("selTodayNohinbi_HH" & apintIndex + 1 )="") Then
					Else
						xSql = "INSERT INTO M_発注締時間配送 ("
						xSql = xSql & "企業CD," 
						xSql = xSql & "店舗CD," 
						xSql = xSql & "配送部門CD," 
						xSql = xSql & "地区CD," 
						xSql = xSql & "発注日," 
						xSql = xSql & "当日納品区分," 
						xSql = xSql & "配送ﾊﾟﾀｰﾝCD," 
						xSql = xSql & "発注曜日," 
						xSql = xSql & "発注締時間," 
						xSql = xSql & "ﾕｰｻﾞID,更新日付"
						xSql = xSql & ") VALUES ("
						xSql = xSql & aglngKigyoCd & "," 
						xSql = xSql & Request("hidTenpoCd") & ","
						xSql = xSql & agstrCenterCd & ","
						xSql = xSql & Request("hidTikuCd") & ","
						xSql = xSql & "'9999/99/99',"
						xSql = xSql & apFlg & ","
						xSql = xSql & agstrPatternCd & ","
						If apFlg = 0 Then	'納品日
							xSql = xSql & apintIndex + 1 & ","
							xSql = xSql & "'" & Request("selNohinbi_HH" & apintIndex + 1 ) & ":" & Request("selNohinbi_NN" & apintIndex + 1 ) & "'," 
						Else				'当日納品日
							xSql = xSql & agstrTodayUpdFlg_Yobi(apintIndex) & ","
							xSql = xSql & "'" & Request("selTodayNohinbi_HH" & apintIndex + 1 ) & ":" & Request("selTodayNohinbi_NN" & apintIndex + 1 ) & "'," 
						End If		
						xSql = xSql & "'" & agstrUserId & "',"
						xSql = xSql & "'" & xSysDate & "')"

						objconn.execute xSql

						if err<>0 then				'異常終了
							objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
							call asMessageHTML(SQL_NG)
							exit function
						end if

					End if	
				Next
			Next
		end if
	End If

	objConn.CommitTrans				'ｺﾐｯﾄ

	call cfCloseDatabase		'データベース接続解除
	
	afUpdate=true

exit function





	
	apstrTodayUpdFlg = agstrTodayUpdFlg_Yobi(0) & _
					   agstrTodayUpdFlg_Yobi(1) & _	 
					   agstrTodayUpdFlg_Yobi(2) & _	 
					   agstrTodayUpdFlg_Yobi(3) & _	 
					   agstrTodayUpdFlg_Yobi(4) & _	 
					   agstrTodayUpdFlg_Yobi(5) & _	 
					   agstrTodayUpdFlg_Yobi(6) 	 
	
	Select Case Request("hidKBN")
	Case "1" 'M_配送基本店舗
		'明細データセット（企業CD・店舗CD）
		apstrMeisaiData = right("00000000" & Request("selKigyo"),8) & _
						  right("0000" & Request("hidTenpoCd" & apintIndex),4) 
		apFlg = 3				  
	Case "2"'M_配送基本地区
		'明細データセット（企業CD・地区CD）
		apstrMeisaiData = right("00000000" & Request("selKigyo"),8) & _
						  right("0000" & Request("hidTikuCd" & apintIndex),4) 
		apFlg = 2				  
	Case "3"
		'明細データセット（企業CD）
		apstrMeisaiData = right("00000000" & Request("selKigyo"),8) & _
						  "0000" 
		apFlg = 1				  
	End Select

	'明細データセット（納品日）
	apstrMeisaiData = apstrMeisaiData & _ 
						  (Request("selNohinbi_HH1") & ":" & Request("selNohinbi_NN1")) & _
						  (Request("selNohinbi_HH2") & ":" & Request("selNohinbi_NN2")) & _
						  (Request("selNohinbi_HH3") & ":" & Request("selNohinbi_NN3")) & _
						  (Request("selNohinbi_HH4") & ":" & Request("selNohinbi_NN4")) & _
						  (Request("selNohinbi_HH5") & ":" & Request("selNohinbi_NN5")) & _
						  (Request("selNohinbi_HH6") & ":" & Request("selNohinbi_NN6")) & _
						  (Request("selNohinbi_HH7") & ":" & Request("selNohinbi_NN7")) 
						  
	'明細データセット（当日納品日）
'	if agintTodayUpdFlg = "0" then
'		apstrMeisaiData = apstrMeisaiData & _ 
'						  "00:00" & _
'						  "00:00" & _
'						  "00:00" & _
'						  "00:00" & _
'						  "00:00" & _
'						  "00:00" & _
'						  "00:00" 
'	else
		apstrMeisaiData = apstrMeisaiData & _ 
						  afSetShimeJikan(0,(Request("selTodayNohinbi_HH1") & ":" & Request("selTodayNohinbi_NN1"))) & _
						  afSetShimeJikan(0,(Request("selTodayNohinbi_HH2") & ":" & Request("selTodayNohinbi_NN2"))) & _
						  afSetShimeJikan(0,(Request("selTodayNohinbi_HH3") & ":" & Request("selTodayNohinbi_NN3"))) & _
						  afSetShimeJikan(0,(Request("selTodayNohinbi_HH4") & ":" & Request("selTodayNohinbi_NN4"))) & _
						  afSetShimeJikan(0,(Request("selTodayNohinbi_HH5") & ":" & Request("selTodayNohinbi_NN5"))) & _
						  afSetShimeJikan(0,(Request("selTodayNohinbi_HH6") & ":" & Request("selTodayNohinbi_NN6"))) & _
						  afSetShimeJikan(0,(Request("selTodayNohinbi_HH7") & ":" & Request("selTodayNohinbi_NN7"))) 

	'削除ﾌﾗｸﾞ
	if agintUpdPhase = "3" then
		apstrMeisaiData = apstrMeisaiData & "1"
	else
		apstrMeisaiData = apstrMeisaiData & "0"
	end if									  
'	end if

	'締時間
	apstrShimeTime = (Request("selShime_HH") & ":" & Request("selShime_NN"))

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'M_配送基本更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_発注締時間更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)							'結果戻り値
		.Parameters.Append .CreateParameter("intShiiresakiCd",3,1,,aglngGyoshaCd)		'業者CD
		.Parameters.Append .CreateParameter("intUpdFlg",3,1,,apFlg)						'更新ﾌﾗｸﾞ
		.Parameters.Append .CreateParameter("varTodayUpdFlg",200,1,7,apstrTodayUpdFlg)	'更新ﾌﾗｸﾞ（曜日毎）
		.Parameters.Append .CreateParameter("varMeisaiData",200,1,83,apstrMeisaiData)	'明細データ
		.Parameters.Append .CreateParameter("varShimeTime",200,1,5,apstrShimeTime)		'締時間
		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)				'ﾕｰｻﾞｰID
		
		Err.number = 0

		'実行
		.Execute
		If Err.number <> 0 Then
			call asMessageHTML(0)
			exit function
		End If
		
		'戻り値により画面表示
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'仕入先マスタにデータナシ
			call asMessageHTML(SQL_DATA_DEL)
			exit function

		end select
	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'DB接続解除
	call cfCloseDatabase

	afUpdate=true

end function
%>

<%
function afSetShimeJikan(apFlg,apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetShimeJikan(1,) 
'*  版数　　　: 001
'*  機能概要　: 時間をセットする
'*  引数　　　: afSetShimeJikan
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	select case Len(apintNohinbi)
	case 5
	    afSetShimeJikan = apintNohinbi
	case else
		if apFlg = 1 then
		    afSetShimeJikan = "　"
		else
		    afSetShimeJikan = "00:00"
		end if
	end select

end function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	'HTML作成
	%>
	<body onload="afRedraw_fraUpdate();">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><br><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
function afGetTenpoCnt()
'************************************************************************
'*  関数名　　: function afGetTenpoCnt() 
'*  版数　　　: 001
'*  機能概要　: 店舗件数取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL

	afGetTenpoCnt = false
	
	'M_店舗からデータ取得
	apstrSQL = "SELECT COUNT(店舗CD) FROM M_店舗" & _
			   " WHERE 企業CD=" & agstrKigyoCd 
		   
    select case cfGetSearchData(apstrSQL,aglngTenpoCnt,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asMessageHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
    end select
	
	afGetTenpoCnt = true
	
End function
%>

<%
Function afGetControlM()
'************************************************************************
'*  関数名　　: Sub afGetControlM() 
'*  版数　　　: 001
'*  機能概要　: 発注日切替時間取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	
	afGetControlM = false

	'M_企業選択からデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
		   
	select case cfMkArraySearchData(xStr,apintCnt,agstrKirikaeTime,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asMessageHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call asMessageHTML(SQL_NG)
		exit function
	end select

	afGetControlM = true
	
End Function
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
			apstrMsg = "更新に失敗しました"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case SQL_DATA_NONE
			apstrMsg = "マスタが登録されていません"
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
