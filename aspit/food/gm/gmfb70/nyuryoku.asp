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
'*  ﾌｧｲﾙ名		    : nyuryoku.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2005/02/25 Ver 001 版数を001とする  by 元野
'*  更新履歴　　	: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'************************************************************************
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

//明細更新(画面)
function afUpdMeisai()
{
	var apNohinCnt=0;
	var apTodayNohinCnt=0;

	if (frmNyuryoku.hidUpdPhase.value!='3'){
		if (frmNyuryoku.hidUpdPhase.value=='2'){
			for (var i=0; i<7; i++){
				if (document.frmNyuryoku.chkTodayNohin[i].checked == true){
					document.frmNyuryoku.hidTodayNohin[i].value = i+1;
					apTodayNohinCnt++;
				}else{
					document.frmNyuryoku.hidTodayNohin[i].value = '0';
				}
			}		

			//当日発注のみ指定されている場合は、通常発注に前日発注日をｾｯﾄ
			if (apTodayNohinCnt!=0  
				&& eval(document.frmNyuryoku.selNohinbi1.value)==0
				&& eval(document.frmNyuryoku.selNohinbi2.value)==0
				&& eval(document.frmNyuryoku.selNohinbi3.value)==0
				&& eval(document.frmNyuryoku.selNohinbi4.value)==0
				&& eval(document.frmNyuryoku.selNohinbi5.value)==0
				&& eval(document.frmNyuryoku.selNohinbi6.value)==0
				&& eval(document.frmNyuryoku.selNohinbi7.value)==0){
				document.frmNyuryoku.selNohinbi1.focus();
				alert("通常発注日が指定されていません");
				return false;
			}
		}
		
		if (confirm("更新しますか？")==false){return false;}
		}else{
		if (confirm("削除しますか？")==false){return false;}
		
	}
	frmNyuryoku.hidKensakuHoukou.value = 1; 
	frmNyuryoku.hidRcdNumber.value = parent.fraMeisai.frmMeisai.hidRcdNumber.value-parent.fraMeisai.frmMeisai.selKensu.value; 
	frmNyuryoku.txtFromCd.value = parent.fraMeisai.frmMeisai.txtFromCd.value; 
	frmNyuryoku.txtToCd.value = parent.fraMeisai.frmMeisai.txtToCd.value; 
	frmNyuryoku.txtName.value = parent.fraMeisai.frmMeisai.txtName.value; 
	document.frmNyuryoku.action = "meisaia.asp";
	document.frmNyuryoku.target = "fraMeisai";
	frmNyuryoku.submit();

}

-->
</script>
</head>

<%

dim agintChangeMeisai		'更新明細行
	
Dim aglngKigyoCd			'企業コード
Dim aglngKigyoNm			'企業名
Dim agintNohinbi(7)			'納品日1～7
Dim agintTodayNohinbi(7)	'当日納品日1～7
Dim agintPickDay			'ﾋﾟｯｷﾝｸﾞ日 → 追加
Dim agstrSentaku			'営業所・店舗選択ﾌﾗｸﾞ
Dim aglngHyoujikensu		'明細部に表示件数
Dim	aglngRcdNum
Dim	agintKensakuHoko
Dim aglngTenpoCd			'店舗CD
Dim aglngTikuCd				'営業所CD
Dim aglngKbn				'更新区分
Dim agintSetteiFlg			'配送設定(0:設定 1:未設定 2:全部）

Dim aglngCenterCd			'センターCD
Dim aglngPatternCd			'ﾊﾟﾀｰﾝCD

Dim agintI					'ﾙｰﾌﾟｶｳﾝﾀ

	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	agintChangeMeisai= Request("hidIndex")		'更新明細行
	aglngKigyoCd	= Request("hidKigyoCd" & agintChangeMeisai)		'企業コード
	aglngKigyoNm	= Request("hidKigyoNm" & agintChangeMeisai)		'企業名
	aglngKbn		= Request("hidKBN" & agintChangeMeisai)			'更新区分
	
	agintNohinbi(1) = cfSetZero(Request("hidNohin1_" & agintChangeMeisai))	'納品日1
	agintNohinbi(2) = cfSetZero(Request("hidNohin2_" & agintChangeMeisai))	'納品日2
	agintNohinbi(3) = cfSetZero(Request("hidNohin3_" & agintChangeMeisai))	'納品日3
	agintNohinbi(4) = cfSetZero(Request("hidNohin4_" & agintChangeMeisai))	'納品日4
	agintNohinbi(5) = cfSetZero(Request("hidNohin5_" & agintChangeMeisai))	'納品日5
	agintNohinbi(6) = cfSetZero(Request("hidNohin6_" & agintChangeMeisai))	'納品日6
	agintNohinbi(7) = cfSetZero(Request("hidNohin7_" & agintChangeMeisai))	'納品日7	

	agintTodayNohinbi(1) = cfSetZero(Request("hidTodayNohin1_" & agintChangeMeisai))	'当日納品日1
	agintTodayNohinbi(2) = cfSetZero(Request("hidTodayNohin2_" & agintChangeMeisai))	'当日納品日2
	agintTodayNohinbi(3) = cfSetZero(Request("hidTodayNohin3_" & agintChangeMeisai))	'当日納品日3
	agintTodayNohinbi(4) = cfSetZero(Request("hidTodayNohin4_" & agintChangeMeisai))	'当日納品日4
	agintTodayNohinbi(5) = cfSetZero(Request("hidTodayNohin5_" & agintChangeMeisai))	'当日納品日5
	agintTodayNohinbi(6) = cfSetZero(Request("hidTodayNohin6_" & agintChangeMeisai))	'当日納品日6
	agintTodayNohinbi(7) = cfSetZero(Request("hidTodayNohin7_" & agintChangeMeisai))	'当日納品日7	

	'ﾋﾟｯｷﾝｸﾞ日 → 追加
	if isnull(Request("hidPickDay" & agintChangeMeisai)) or _
		Request("hidPickDay" & agintChangeMeisai) = "　" or _
		Trim(Request("hidPickDay" & agintChangeMeisai)) = "" then
		agintPickDay = "9"
	else
		agintPickDay = Request("hidPickDay" & agintChangeMeisai)
	end if

	aglngHyoujikensu = Request("selKensu") 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
				
	agstrSentaku = Request("hidSentaku")
	
	aglngTikuCd = Request("hidTikuCd" & agintChangeMeisai)
	aglngTenpoCd = Request("hidTenpoCd" & agintChangeMeisai)
	agintSetteiFlg = Request("rdoSettei")
	aglngCenterCd = Request("selCenterList")
	aglngPatternCd = Request("selPatternList")
			
	'店舗または地区の場合、通常納品未設定時は上位の情報を取得
	if (aglngKbn = "2" or aglngKbn = "3") AND _
	   (agintNohinbi(1) = 0 AND agintNohinbi(2) = 0 AND agintNohinbi(3) = 0 AND _
	   agintNohinbi(4) = 0 AND agintNohinbi(5) = 0 AND agintNohinbi(6) = 0 AND _
	   agintNohinbi(7) = 0) or _
	   (isnull(Request("hidPickDay" & agintChangeMeisai)) or _
		Request("hidPickDay" & agintChangeMeisai) = "　" or _
		Trim(Request("hidPickDay" & agintChangeMeisai)) = "" _	   
	   ) THEN 
		if afGetDfNohin() = false then exit sub
	end if

	call asEditHTML
	
end sub
%>


<%
Sub asEditHTML
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'*  更新履歴　: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'************************************************************************
Dim apintCnt
Dim apstrMeisyo

	Select Case Request("hidKBN" & agintChangeMeisai)
	'企業
	Case 1
		apstrMeisyo = "基本設定"
	'地区
	Case 2
		apstrMeisyo = "地区名"
	'店舗
	Case else
		apstrMeisyo = "店舗名"
	End Select

%>
	
	<body onload="frmNyuryoku.selNohinbi1.focus();">
	<form action="nyuryoku.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	<center>
	<!--見出し・明細部-->
	<table WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td width="32%" height="14px" align="center">
				<font color="white"><%=apstrMeisyo%></font>
			</td>

			<td width="9%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">納品曜日</font></td>			

			<td width="6%" align="center">
				<font color="white">日</font>
			</td>
			<td width="6%" align="center">
				<font color="white">月</font>
			</td>
			<td width="6%" align="center">
				<font color="white">火</font>
			</td>
			<td width="6%" align="center">
				<font color="white">水</font>
			</td>
			<td width="6%" align="center">
				<font color="white">木</font>
			</td>
			<td width="6%" align="center">
				<font color="white">金</font>
			</td>
			<td width="6%" align="center">
				<font color="white">土</font>
			</td>
			<td width="9%" align="center">
				<font color="white">ﾋﾟｯｷﾝｸﾞ日</font>
			</td>
			<td width="8%" align="center">
				<font color="white">更新</font>
			</td>
		</tr>
		

		<tr height="10px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--企業名-->
			<td width="32%" align="left" rowspan="2"><% = aglngKigyoNm %></td>			

			<td width="9%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注曜日</font></td>			

			
			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<td width="6%" align="center">
				<select name="selNohinbi<%=agintI%>" style="WIDTH: 40px">
				<% for apintCnt = 0 to 7 %>
					<% if (apintCnt = cint(agintNohinbi(agintI))) then %>
						<option value="<%=apintCnt%>" selected><%=afSetNohinbi(apintCnt)%></option>
					<% else %>
						<option value="<%=apintCnt%>"><%=afSetNohinbi(apintCnt)%></option>
					<% end if %>
				<% next %>
				</select>

			</td>
			<% next %>			
			
			<!--ﾋﾟｯｷﾝｸﾞ日-->
			<td width="9%" align="center">
				<select name="selPickDay" style="WIDTH: 40px">
				<% if agintPickDay="9" then %>
					<option value="9" selected></option>
					<% for apintCnt = 0 to 7 %>
						<option value="<%=apintCnt%>"><%=apintCnt%></option>
					<% next %>
				<% else %>
					<option value="9"></option>
					<% for apintCnt = 0 to 7 %>
						<% if (apintCnt = cint(agintPickDay)) then %>
							<option value="<%=apintCnt%>" selected><%=apintCnt%></option>
						<% else %>
							<option value="<%=apintCnt%>"><%=apintCnt%></option>
						<% end if %>
					<% next %>
				<% end if %>
				</select>
			</td>

			<td width="8%" align="center" rowspan="2">
				<input type="button" value="更新" name="btnTenpo" align="center" style="WIDTH: 45px; height:20px" width="45px" onclick="{frmNyuryoku.hidUpdPhase.value='2';afUpdMeisai();}">
				<input type="button" value="削除" name="btnTenpo" align="center" style="WIDTH: 45px; height:20px" width="45px" onclick="{frmNyuryoku.hidUpdPhase.value='3';afUpdMeisai();}">
			</td>
		</tr>

		<tr height="10px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<td width="9%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">当日納品</font></td>			
			
			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<td width="6%" align="center">
				<%if cint(agintTodayNohinbi(agintI)) <> 0 then%>
					<input type="checkbox" name="chkTodayNohin" value="<%=agintI%>" checked>
				<%else%>
					<input type="checkbox" name="chkTodayNohin" value="<%=agintI%>">
				<%end if%>
				<input type="hidden" name="hidTodayNohin" value="0">
			</td>
			<% next %>
			<td width="9%" align="center">&nbsp;
			</td>
		</tr>
	</table>
	<input type="hidden" name="hidUpFlg" value="1">
	<input type="hidden" name="hidUpdPhase" value>
	
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="selCenterList" value="<%=aglngCenterCd%>">
	<input type="hidden" name="selPatternList" value="<%=aglngPatternCd%>">
	<input type="hidden" name="hidTikuCd" value="<% = aglngTikuCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="rdoSettei" value="<% = agintSetteiFlg %>">
	<input type="hidden" name="selKensu" value="<%=aglngHyoujikensu%>">
	<input type="hidden" name="hidSentaku" value="<%=agstrSentaku %>">
	<input type="hidden" name="hidKensakuHoukou" value="<%=agintKensakuHoko%>">
	<input type="hidden" name="hidRcdNumber" value="<%= aglngRcdNum %>">
	<input type="hidden" name="hidKBN" value="<% = aglngKbn %>">
	<input type="hidden" name="txtName">
	<input type="hidden" name="txtToCd">
	<input type="hidden" name="txtFromCd">
	</form>
	</center>
	
	</body>
	</html>

<%

End Sub
%>

<%function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************

	select case apintNohinbi
	case "0"
	    afSetNohinbi = ""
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
	end select

end function%>

<%
function afGetDfNohin()
'************************************************************************
'*  関数名　　: function afGetDfNohin() 
'*  版数　　　: 001
'*  機能概要　: 上位の通常発注データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'*  更新履歴　: 2005/12/13 Ver 002 ピッキング日追加  by toho大森
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apintArray()
	Dim apstrSQL
	Dim xIntCnt
	Dim xIntCnt2
	Dim xWhere

	Dim xPickDay

	afGetDfNohin = false

'	apstrSQL = "PM_通常発注情報取得 " _
'	         & aglngKigyoCd & "," & Session("wk_ComCD") & "," & aglngTenpoCd & "," & aglngKbn

	Select Case aglngKbn
	Case "2"	'地区
		xWhere=" UNION SELECT 2 区分,M_店舗.企業CD,M_店舗.地区CD,0 店舗CD,M_地区.地区名称 名称,M_店舗.地区CD 順位"
		xWhere = xWhere & " FROM M_地区 INNER JOIN M_店舗"
'		xWhere = xWhere & "             INNER JOIN M_配送店舗設定"
		xWhere = xWhere & "             LEFT JOIN (SELECT * FROM M_配送店舗設定"
		xWhere = xWhere & "        WHERE M_配送店舗設定.配送部門CD=" & aglngCenterCd
		xWhere = xWhere & "          AND M_配送店舗設定.企業CD=" & aglngKigyoCd & ") M_配送店舗設定"
		xWhere = xWhere & "           ON M_店舗.店舗CD=M_配送店舗設定.店舗CD AND M_店舗.企業CD=M_配送店舗設定.企業CD"
		xWhere = xWhere & "           ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
		xWhere = xWhere & "        WHERE M_地区.企業CD=" & aglngKigyoCd 
		xWhere = xWhere & "          AND M_地区.地区CD=" & aglngTikuCd	
		xWhere = xWhere & "     GROUP BY M_店舗.企業CD,M_店舗.地区CD,M_地区.地区名称"
	Case "3"	'店舗
		xWhere=" UNION SELECT 2 区分,M_店舗.企業CD,M_店舗.地区CD,0 店舗CD,M_地区.地区名称 名称,M_店舗.地区CD 順位"
		xWhere = xWhere & " FROM M_地区 INNER JOIN (select * from M_店舗 Where 企業CD=" & aglngKigyoCd & " and 店舗cd=" & aglngTenpoCd & ")M_店舗"
		xWhere = xWhere & "           ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
		xWhere = xWhere & "        WHERE M_店舗.企業CD=" & aglngKigyoCd	
		xWhere = xWhere & "     GROUP BY M_店舗.企業CD,M_店舗.地区CD,M_地区.地区名称"
		xWhere = xWhere & " UNION SELECT 3 区分,M_店舗.企業CD,0 地区CD,M_店舗.店舗CD,M_店舗.店舗名称 名称,M_店舗.地区CD 順位"
		xWhere = xWhere & "         FROM M_地区 INNER JOIN M_店舗"
'		xWhere = xWhere & "                     LEFT JOIN M_配送店舗設定"
		xWhere = xWhere & "                     LEFT JOIN (SELECT * FROM M_配送店舗設定"
		xWhere = xWhere & "        WHERE M_配送店舗設定.配送部門CD=" & aglngCenterCd
		xWhere = xWhere & "          AND M_配送店舗設定.企業CD=" & aglngKigyoCd & ") M_配送店舗設定"
		xWhere = xWhere & "           ON M_店舗.店舗CD=M_配送店舗設定.店舗CD AND M_店舗.企業CD=M_配送店舗設定.企業CD"
		xWhere = xWhere & "           ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
		xWhere = xWhere & "        WHERE M_店舗.企業CD=" & aglngKigyoCd 
'		xWhere = xWhere & "          AND M_配送店舗設定.店舗CD=" & aglngTenpoCd 
		xWhere = xWhere & "          AND M_店舗.店舗CD=" & aglngTenpoCd 
	End select
	
	apstrSQL = " SELECT 地区店舗.区分,地区店舗.企業CD,ﾊﾟﾀｰﾝ設定.配送部門CD,ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD,"
	apstrSQL = apstrSQL & " 地区店舗.地区CD,地区店舗.店舗CD,地区店舗.名称,"
	apstrSQL = apstrSQL & " ﾊﾟﾀｰﾝ設定.納品日1,ﾊﾟﾀｰﾝ設定.納品日2,ﾊﾟﾀｰﾝ設定.納品日3,ﾊﾟﾀｰﾝ設定.納品日4,"
	apstrSQL = apstrSQL & " ﾊﾟﾀｰﾝ設定.納品日5,ﾊﾟﾀｰﾝ設定.納品日6,ﾊﾟﾀｰﾝ設定.納品日7,"
	apstrSQL = apstrSQL & " ﾊﾟﾀｰﾝ設定.当日納品日1,ﾊﾟﾀｰﾝ設定.当日納品日2,ﾊﾟﾀｰﾝ設定.当日納品日3,ﾊﾟﾀｰﾝ設定.当日納品日4,"
	apstrSQL = apstrSQL & " ﾊﾟﾀｰﾝ設定.当日納品日5,ﾊﾟﾀｰﾝ設定.当日納品日6,ﾊﾟﾀｰﾝ設定.当日納品日7"
	apstrSQL = apstrSQL & " ,ISNULL(M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日,9)"	'追加
	apstrSQL = apstrSQL & " FROM (SELECT 1 区分,企業CD,0 地区CD,0 店舗CD,'基本設定' 名称,0 順位"
	apstrSQL = apstrSQL & "         FROM M_企業"
	apstrSQL = apstrSQL & "        WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & xWhere
	apstrSQL = apstrSQL & " ) 地区店舗 LEFT JOIN (SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,地区CD,店舗CD ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=0 THEN 納品日1 ELSE 0 END) 納品日1 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=0 THEN 納品日2 ELSE 0 END) 納品日2 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=0 THEN 納品日3 ELSE 0 END) 納品日3 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=0 THEN 納品日4 ELSE 0 END) 納品日4 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=0 THEN 納品日5 ELSE 0 END) 納品日5 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=0 THEN 納品日6 ELSE 0 END) 納品日6 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=0 THEN 納品日7 ELSE 0 END) 納品日7 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=1 THEN 納品日1 ELSE 0 END) 当日納品日1 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=1 THEN 納品日2 ELSE 0 END) 当日納品日2 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=1 THEN 納品日3 ELSE 0 END) 当日納品日3 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=1 THEN 納品日4 ELSE 0 END) 当日納品日4 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=1 THEN 納品日5 ELSE 0 END) 当日納品日5 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=1 THEN 納品日6 ELSE 0 END) 当日納品日6 ,"
	apstrSQL = apstrSQL & "                   SUM(CASE WHEN 当日納品区分=1 THEN 納品日7 ELSE 0 END) 当日納品日7   "
	apstrSQL = apstrSQL & "              FROM M_配送ﾊﾟﾀｰﾝ設定    "
	apstrSQL = apstrSQL & "             WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & "               AND 配送部門CD=" & aglngCenterCd
	apstrSQL = apstrSQL & "               AND 配送ﾊﾟﾀｰﾝCD=" & aglngPatternCd
	apstrSQL = apstrSQL & "          GROUP BY 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,地区CD,店舗CD) ﾊﾟﾀｰﾝ設定"
	apstrSQL = apstrSQL & "       ON (地区店舗.店舗CD = ﾊﾟﾀｰﾝ設定.店舗CD)"
	apstrSQL = apstrSQL & "      AND (地区店舗.地区CD = ﾊﾟﾀｰﾝ設定.地区CD)"
	apstrSQL = apstrSQL & "      AND (地区店舗.企業CD = ﾊﾟﾀｰﾝ設定.企業CD)"

	'追加
    apstrSQL = apstrSQL & " LEFT JOIN M_配送ﾋﾟｯｷﾝｸﾞ日 "
	apstrSQL = apstrSQL & "        ON (地区店舗.店舗CD = M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD)"
	apstrSQL = apstrSQL & "       AND (地区店舗.地区CD = M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD)"
	apstrSQL = apstrSQL & "       AND (地区店舗.企業CD = M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD)"
    apstrSQL = apstrSQL & "       AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD=" & aglngCenterCd
    apstrSQL = apstrSQL & "       AND M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD=" & aglngPatternCd

	apstrSQL = apstrSQL & " ORDER BY 区分 desc"

	'検索データの取得
	select case cfMkArraySearchData(apstrSQL,apintCnt,apintArray,True)
	case SQL_DATA_NONE
		call asMessageHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
	case else
		xPickDay=0
		For xIntCnt=0 to apintCnt -1
			'※ピッキング日のみ登録データがある場合の対処
			'ピッキング日未セットで且つ当該レコードのピッキング日が未設定：9の場合、レコード値を採択
			if xPickDay=0 and apintArray(21,xIntCnt)<>"9" then
				xPickDay=1
				agintPickDay= apintArray(21,xIntCnt)			'ﾋﾟｯｷﾝｸﾞ日 → 追加
			end if

			If clng(cfSetZero(apintArray(2,xIntCnt)))<>0 or Clng(cfSetZero(apintArray(3,xIntCnt)))<>0 Then
				agintNohinbi(1) = apintArray(7,xIntCnt)			'納品日1
				agintNohinbi(2) = apintArray(8,xIntCnt)			'納品日2
				agintNohinbi(3) = apintArray(9,xIntCnt)			'納品日3
				agintNohinbi(4) = apintArray(10,xIntCnt)		'納品日4
				agintNohinbi(5) = apintArray(11,xIntCnt)		'納品日5
				agintNohinbi(6) = apintArray(12,xIntCnt)		'納品日6
				agintNohinbi(7) = apintArray(13,xIntCnt)		'納品日7	
				agintTodayNohinbi(1)= apintArray(14,xIntCnt)	'当日納品日1
				agintTodayNohinbi(2)= apintArray(15,xIntCnt)	'当日納品日2
				agintTodayNohinbi(3)= apintArray(16,xIntCnt)	'当日納品日3
				agintTodayNohinbi(4)= apintArray(17,xIntCnt)	'当日納品日4
				agintTodayNohinbi(5)= apintArray(18,xIntCnt)	'当日納品日5
				agintTodayNohinbi(6)= apintArray(19,xIntCnt)	'当日納品日6
				agintTodayNohinbi(7)= apintArray(20,xIntCnt)	'当日納品日7

				'※発注曜日のみ登録データがある場合の対処
				'ピッキング日未セットで且つ次レコード存在の場合、次レコード値を採択
				if xPickDay=0 then
					'件数 － カレントレコード数
'					for xIntCnt2=0 to apintCnt - 1
'						if apintArray(21,xIntCnt + xIntCnt2) <> "9" then
					for xIntCnt2=1 to apintCnt - 1
						if apintArray(21,xIntCnt2) <> "9" then
'							agintPickDay= apintArray(21,xIntCnt + xIntCnt2)	'ﾋﾟｯｷﾝｸﾞ日 → 追加
							agintPickDay= apintArray(21,xIntCnt2)	'ﾋﾟｯｷﾝｸﾞ日 → 追加
							Exit For
						end if
					next
				end if
				Exit For
			End If
		Next
	end select	
	
	afGetDfNohin = true
	
End function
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
		case SQL_DATA_NONE
			apstrMsg = "通常発注情報が設定されていません"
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
