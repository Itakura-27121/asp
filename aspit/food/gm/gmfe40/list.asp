<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 検索画面（左上）を表示
'*  備考            :
'*  更新履歴        : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>摘要管理マスタ</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
'グローバル定数定義
Const TABLE_WIDTH = "278px"

'グローバルRequest変数定義
Dim agPageHoukou		'検索方向
Dim agintHyoujiKensu	'表示件数
Dim aglngCodeFrom		'検索条件：企業コードFrom
Dim aglngCodeTo			'検索条件：企業コードTo
Dim agstrName			'検索条件：企業名称
Dim agstrTekiyou    	'検索条件：摘要
Dim agRcdNumber			'レコードナンバー

'グローバル変数定義
Dim agResultTbl()	'検索結果格納配列(OUT)
Dim agRcdCount		'検索結果レコード数(OUT)
Dim agResultValue	'検索結果戻り値
	
	Call asTimerHtmlCommentStart
	Call asMain()
	Call asTimerHtmlCommentEnd
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'************************************************************************
Dim xSql			'SQL文
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	asTimeCheckPoint("セッションチェック後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	agPageHoukou = Request("hidKensakuHoukou")
	agintHyoujiKensu = Request("selHyoujiKensuList")
	If Not(IsNumeric(agintHyoujiKensu)) or agintHyoujiKensu < 5 Then
		agintHyoujiKensu = 5
	Else
		agintHyoujiKensu = CInt(agintHyoujiKensu)
	End If
	If Err.Number <> 0 Then
		Call asDisplayMsg(Err.Number)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．再検索時、検索画面表示
	If agPageHoukou = "" Then
		Call asMakeKensakuHTML
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．企業CD、企業略称、摘要と設定有無検索
	'Request変数取得（検索条件）
	If Request("txtCodeFrom")="" Then
		aglngCodeFrom = 0
	Else
		aglngCodeFrom = Request("txtCodeFrom")
	End If
	If Request("txtCodeTo")="" Then
		aglngCodeTo = 99999999
	Else
		aglngCodeTo = Request("txtCodeTo")
	End If
	If Request("txtName")="" Then
		agstrName = ""
	Else
		agstrName = Request("txtName")
	End If
	If Request("rdoTekiyou")="" Then
		agstrTekiyou = "99999999"
	Else
		agstrTekiyou = Request("rdoTekiyou")
	End If
	
	If  Request("hidComType") = 2 Then
	'仕入先にて
		xSql = "SELECT 企業CD,企業略称,摘要名称 FROM "
		xSql = xSql & "(SELECT M_企業選択.企業CD 企業CD"
		xSql = xSql & ",M_企業.企業略称 企業略称"
		xSql = xSql & ",CASE WHEN M_摘要管理.摘要区分 IS NULL THEN '　' "
		xSql = xSql & " ELSE CASE WHEN M_摘要管理.摘要区分 = 1 THEN 'CD' "
		xSql = xSql & "      ELSE CASE WHEN M_摘要管理.摘要区分 = 2 THEN '文' "
		xSql = xSql & "           ELSE CASE WHEN M_摘要管理.摘要区分 = 3 THEN 'CD+文' ELSE '　' END"
		xSql = xSql & "           END "
		xSql = xSql & "      END "
		xSql = xSql & " END 摘要名称"
		xSql = xSql & " ,ISNULL(M_摘要管理.摘要区分,9) 摘要区分 "
		xSql = xSql & " FROM M_企業選択"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & " ON M_企業.企業CD = M_企業選択.企業CD"
		xSql = xSql & " LEFT JOIN M_摘要管理"
		xSql = xSql & " ON M_摘要管理.企業CD = M_企業選択.企業CD AND M_摘要管理.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " "
		xSql = xSql & "WHERE M_企業選択.仕入先CD=" & Session("WK_ComCD")
		xSql = xSql & " AND M_企業選択.企業CD BETWEEN " & aglngCodeFrom & " AND " & aglngCodeTo
		If agstrName <> "" Then
			xSql = xSql & " AND M_企業.企業略称 LIKE '%" & agstrName & "%'"
		End If
		xSql = xSql & ")T_摘要 "
		If agstrTekiyou <> "99999999" Then
			xSql = xSql & " WHERE 摘要区分 = " & agstrTekiyou
			'適用区分"0:指定なし"で検索した場合、M_摘要管理にデータがないものも対象
			'ここでは、データないもの=9とする
			If agstrTekiyou = "0" Then
				xSql = xSql & " OR 摘要区分 = 9 "
			End If
		End If
		xSql = xSql & " ORDER BY 企業CD"
		
	Else
	'企業にて
		xSql = "SELECT 仕入先CD,仕入先略称,摘要名称 FROM "
		xSql = xSql & "(SELECT M_企業選択.仕入先CD 仕入先CD"
		xSql = xSql & ",M_仕入先.仕入先略称 仕入先略称"
		xSql = xSql & ",CASE WHEN M_摘要管理.摘要区分 IS NULL THEN '　' "
		xSql = xSql & " ELSE CASE WHEN M_摘要管理.摘要区分 = 1 THEN 'CD' "
		xSql = xSql & "      ELSE CASE WHEN M_摘要管理.摘要区分 = 2 THEN '文' "
		xSql = xSql & "           ELSE CASE WHEN M_摘要管理.摘要区分 = 3 THEN 'CD+文' ELSE '　' END"
		xSql = xSql & "           END "
		xSql = xSql & "      END "
		xSql = xSql & " END 摘要名称"
		xSql = xSql & " ,ISNULL(M_摘要管理.摘要区分,9) 摘要区分 "
		xSql = xSql & " FROM M_企業選択"
		xSql = xSql & " LEFT JOIN M_仕入先"
		xSql = xSql & " ON M_仕入先.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " LEFT JOIN M_摘要管理"
		xSql = xSql & " ON M_摘要管理.企業CD = M_企業選択.企業CD AND M_摘要管理.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " "
		xSql = xSql & "WHERE M_企業選択.企業CD=" & Session("WK_ComCD")
		xSql = xSql & " AND M_企業選択.仕入先CD BETWEEN " & aglngCodeFrom & " AND " & aglngCodeTo
		If agstrName <> "" Then
			xSql = xSql & " AND M_仕入先.仕入先略称 LIKE '%" & agstrName & "%'"
		End If
		xSql = xSql & ")T_摘要 "
		If agstrTekiyou <> "99999999" Then
			xSql = xSql & " WHERE 摘要区分 = " & agstrTekiyou
			'適用区分"0:指定なし"で検索した場合、M_摘要管理にデータがないものも対象
			'ここでは、データないもの=9とする
			If agstrTekiyou = "0" Then
				xSql = xSql & " OR 摘要区分 = 9 "
			End If
		End If
		xSql = xSql & " ORDER BY 仕入先CD"
	
	End If
	
	'検索開始レコード位置設定
	agRcdNumber = Request("hidRcdNumber")
	'検索データの取得
	agResultValue = cfMkSearchTbl(xSql, agPageHoukou, agintHyoujiKensu, agRcdNumber, agRcdCount, agResultTbl, True)
	asTimeCheckPoint("データ検索後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Select Case agResultValue
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe40")
		Call asDisplayMsg(1001)
	Case SQL_DATA_NONE
	'データ無し処理
		asHTMLDEBUGComment(xSql)
		Call asDisplayMsg(2001)
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		asHTMLDEBUGComment(xSql)
		Call asDisplayMsg(3001)
	Case Else
	'HTML文作成
		Call asMakeHTML
	End Select
	asTimeCheckPoint("画面出力後")
	
End Sub


Sub asMakeKensakuHTML
'************************************************************************
'*  関数名      : Sub asMakeKensakuHTML()
'*  版数        : 001
'*  機能概要    : 検索画面HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
Dim xIdx				'一時INDEX
%>
<script Language="JavaScript">
<!--
//初期化処理
function afInitialize()
{
	document.frmSearch.txtCodeFrom.focus();
}
//検索内容のチェック
function afChkSearch()
{	
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "document.frmSearch.txtCodeFrom" %>
	//数値チェック(txtCodeFrom)
	<% csIsNumeric "document.frmSearch.txtCodeFrom" %>
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "document.frmSearch.txtCodeTo" %>
	//数値チェック(txtCodeTo)
	<% csIsNumeric "document.frmSearch.txtCodeTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtCodeFrom","document.frmSearch.txtCodeTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtName" %>
	return true;
}
//検索処理
function afKensaku()
{
	if (afChkSearch()) {
		parent.fraCommand.asSetCookie(frmSearch.selHyoujiKensuList.value);
		frmSearch.submit();
	}
}
-->
</script>
<body onload="afInitialize()">
	<center>
	<form name="frmSearch" method="post" action="list.asp?hidComType=<%=Request("hidComType")%>" target="fraList" onsubmit="return false">
	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="left" WIDTH="65px"></colgroup>
	<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="left"></colgroup>
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>" height="25px">
		<td colspan="2" ALIGN="center">
			<font color="white">検索条件</font>
		</td>
	</tr>
	<tr height="25px">
		<td NOWRAP>
			<font color="white">表示件数</font>
		</td>
		<td>
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%
	For xIdx = 5 To 25 Step 5
		Response.Write vbTab & vbTab & vbTab & vbTab
		If xIdx = agintHyoujiKensu Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>件
		</td>
		</td>
	</tr>
	<tr height="25px">
		<td NOWRAP>
			<font color="white">コード</font>
		</td>
		<td>
			<INPUT type="text" name="txtCodeFrom" maxlength="8" style="HEIGHT: 22px; WIDTH: 63px; text-align:right">
			～
			<INPUT type="text" name="txtCodeTo" maxlength="8" style="HEIGHT: 22px; WIDTH: 63px; text-align:right">
		</td>
	</tr>
	<tr height="25px">
		<td NOWRAP>
			<font color="white">名称</font>
		</td>
		<td>
			＊<INPUT type="text" name="txtName" maxlength="30" style="HEIGHT: 22px; WIDTH: 135px">＊
		</td>
	</tr>
	<tr height="25px">
		<td NOWRAP>
			<font color="white">摘要</font>
		</td>
		<td>
			<input type="radio" value="99999999" name="rdoTekiyou" onclick="" checked>全て
			<input type="radio" value="0" name="rdoTekiyou" onclick="">使用不可
			<input type="radio" value="1" name="rdoTekiyou" onclick="">CDのみ
			<input type="radio" value="2" name="rdoTekiyou" onclick="">文言のみ
			<input type="radio" value="3" name="rdoTekiyou" onclick="">CD+文言
		</td>
	</tr>	
	</table>
	<INPUT type="hidden" name="hidKensakuHoukou" value="0">
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<P>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" id="btnKensaku" name="btnKensaku" onclick="afKensaku()">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="btnReset" name="btnReset">
	</form>
	</center>
</body>
</html>
<%
End Sub


Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xIdx			'一時INDEX
Dim xTempURL		'一時文字列
	
	' 現在ページ
	xPage = agRcdNumber/CInt(agintHyoujiKensu)+1
	asHTMLDEBUGComment(agRcdNumber)
	asHTMLDEBUGComment(agintHyoujiKensu)
	asHTMLDEBUGComment(xPage)
	' 総ページ数
	xPageMax = (agRcdCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	asHTMLDEBUGComment(agRcdCount)
	asHTMLDEBUGComment(xPageMax)
%>
<script Language="JavaScript">
<!--
//明細表示用
function showMeisai(xKigyoCd)
{
	frmMeisai.hidSelectCd.value = xKigyoCd;
	frmMeisai.submit();
}
//前のデータ
function movePrev() {
	frmPageMove.hidKensakuHoukou.value=2;
	frmPageMove.submit();
}
//次のデータ
function moveNext() {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmPageMove.submit();
}
-->
</script>
<body>
	<center>
<%
	If agResultValue <> BUTTON_NONE Then
%>	<!-- ページ遷移 -->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="前のデータ" name="button1"
			 onclick="movePrev();" <% = afIIf(agResultValue=BUTTON_NEXT,"disabled","") %>>
		</td>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="次のデータ" name="button1"
			 onclick="moveNext();" <% = afIIf(agResultValue=BUTTON_BACK,"disabled","") %>>
		</td>
	</tr>
	</table>
<%
	End If
%>	<!-- 件数 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center">
			<font color="white">
				件数：<strong><% = agRcdCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
<%
	For xIdx = 1 To xPageMax
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = xPage Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select> / <% = xPageMax %>ページ）
			</font>
		</td>
	</tr>
	</table>
	<!-- リスト -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="right" WIDTH="60px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="center" WIDTH="40px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">名称</font>
		</td>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">摘要</font>
		</td>
	</tr>
<%
	For xIdx = 0 To UBound(agResultTbl,2)
		xTempURL = "javascript:showMeisai(" & agResultTbl(0,xIdx) & ");"
%>	<tr>
		<td>
			<a href="<% =xTempURL %>"><% =agResultTbl(0,xIdx) %></a>
		</td>
		<td>
			<a href="<% =xTempURL %>"><% =agResultTbl(1,xIdx) %></a>
		</td>
		<td>
			<% =agResultTbl(2,xIdx) %>
		</td>
	</tr>
<%
	Next
%>	</table>
	<!--ページ遷移ボタン用フォーム-->
	<form name="frmPageMove" method="post" action="list.asp?hidComType=<%=Request("hidComType")%>" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
		<input type="hidden" name="txtCodeFrom" value="<% =aglngCodeFrom %>">
		<input type="hidden" name="txtCodeTo" value="<% =aglngCodeTo %>">
		<input type="hidden" name="txtName" value="<% =agstrName %>">
		<input type="hidden" name="rdoTekiyou" value="<% =agstrTekiyou %>">
		<input type="hidden" name="hidRcdNumber" value="<% =agRcdNumber %>">
		<input type="hidden" name="hidKensakuHoukou">
	</form>
	<!--明細画面遷移用フォーム-->
	<form name="frmMeisai" method="post" action="meisai.asp?hidComType=<%=Request("hidComType")%>" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidSelectCd">
		<input type="hidden" name="hidPhase" value="0">
	</form>
	</center>
</body>
</html>
<%
End Sub


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<body>
	<center>
		<p ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</p>
		<p ALIGN="center">
			<form action="list.asp?hidComType=<%=Request("hidComType")%>" method="post" name="frmMeisai" target="fraList">
				<input type="hidden" name="hidKensakuHoukou" value="">
				<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
				<input type="submit" value="検索画面に戻る" id="btnBack" name="btnBack">
			</form>
		</p>
	</center>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>

