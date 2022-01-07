<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索結果表示
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GO_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
Const FTABLE_WIDTH = "818px"
Const DIV_WIDTH = "808px"
Const TABLE_WIDTH = "800px"
Const IDX_SEIKYUKIGYOCD	= 0	'請求先企業CD
Const IDX_SEIKYUKIGYONM	= 1	'請求先企業名称
Const IDX_TENPOKENSUU	= 2	'店舗件数
Const IDX_SEIKYUGAKU	= 3	'請求額
Const IDX_FLG_KAIKAKE	= 4	'買掛締ﾌﾗｸﾞ
Const IDX_FLG_SHORI		= 5	'処理対象ﾌﾗｸﾞ
Const IDX_SEIKYUSHONO	= 6	'請求書番号
Const IDX_SHIMEKUBUN	= 7	'締区分
Const IDX_SEIKYUHAKKOU	= 8	'請求書発行

'Request変数
Dim agintHyoujiKensu	'表示件数
Dim agstrSysDateTime	'システム日時
Dim agstrYYYYMM			'請求年月
Dim agintPhase			'フェイズ
'再発行情報検索用
Dim agSeikyuResult		'請求処理データ検索結果戻り値
Dim agSeikyuCount		'請求処理データレコード数(OUT)
Dim agSeikyuTbl()		'請求処理データ格納テーブル(OUT)
Dim agRcdNumber			'検索開始レコード位置(IN/OUT)
	
	Call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' Request変数取得
	agintHyoujiKensu = afGetRequestInt("selHyoujiKensuList", 5, 25)
	agstrSysDateTime = Request("hidDateTime")
	If agstrSysDateTime = "" Then
		agstrSysDateTime = cfSetDatetime()
	End If
	agstrYYYYMM = Request("selYear") & "/" & Right("00" & Request("selMonth"),2)
	agintPhase = Request("hidPhase")
	If Err.Number <> 0 Then
		Call asDisplayMsg(Err.Number)
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_H()
		apcntStatus = 20
	End If
'☆☆☆　Satus表示　☆☆☆☆
	
	' DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_Bar(1)
	End If
'☆☆☆　Satus表示　☆☆☆☆
	
	If agintPhase = "0" Then
		' 別ユーザが処理中の場合中断
		If Not(afCheckUseAnotherUser) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_Bar(1)
	End If
'☆☆☆　Satus表示　☆☆☆☆
	
	Select Case agintPhase
	Case "0"
		' 初回呼び出し時にワーク作成
		If Not(afCreateWkData) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case "1", "2", "9"
		' ワーク更新
		If Not(afUpdateWkData) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_Bar(1)
	End If
'☆☆☆　Satus表示　☆☆☆☆
	
	Select Case agintPhase
	Case "1"
		' ページ遷移
	Case "2"
		' 実行ボタン押下時の処理：請求データ作成
		If Not(afExecSeikyushori) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		' 処理中データ取得待ち
		Call asWaitGetShoridata
		Call cfCloseDatabase
		Exit Sub
	Case "3"
		' 請求処理実行後、処理中データ取得待ち
		Call asWaitGetShoridata
		Call cfCloseDatabase
		Exit Sub
	'Case "4"
	'	' 請求データ削除…は実装しない
	'Case "5"
	'	' 請求確定処理強制解除…は実装しない
	Case "9"
		' 確定ボタン押下時の処理：請求確定処理
		If Not(afExecKakuteishori) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		Call cfCloseDatabase
		Exit Sub
	End Select
	
	
'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_Bar(1)
	End If
'☆☆☆　Satus表示　☆☆☆☆
	
	' 表示用にワークデータ取得
	If Not(afGetWkData) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_Bar(1)
	End If
'☆☆☆　Satus表示　☆☆☆☆
	
	' DB接続解除
	Call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()
	End If
'☆☆☆　Satus表示　☆☆☆☆
	
	Call asMakeHTML
	
End Sub


Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xVisibleBtnPrev	'前のデータ可視スタイル
Dim xVisibleBtnNext	'前のデータ可視スタイル
Dim xIdx			'一時INDEX
Dim xSeikyushoNo	'一時請求書番号
Dim xSeikyuGaku		'一時請求予定額
Dim xTempStr		'一時文字列
Dim xTempValue		'一時文字列
Dim xTempPopUrl		'一時文字列
Dim xColor			'一時文字列
Dim xChecked		'一時文字列
	
	' 現在ページ
	xPage = agRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (agSeikyuCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	If agSeikyuResult=BUTTON_NEXT Or agSeikyuResult=BUTTON_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If agSeikyuResult=BUTTON_BACK Or agSeikyuResult=BUTTON_NONE Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
%>
<script Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	parent.fraCommand.asEnableButtons();
}

//前のデータ
function movePrev() {
	frmMeisai.hidKensakuHoukou.value=2;
	frmMeisai.submit();
}
//次のデータ
function moveNext() {
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmMeisai.submit();
}

// 項目設定ウィンドウオブジェクト
var subWin;
// 項目設定ウィンドウをポップアップで開く
function afOpenSubWin(xSeikyushoNo)
{
	afCloseSubWin();
	var url;
	var name;
	var style;
	
	url = 'pop.asp?hidSeikyushoNo=' + xSeikyushoNo;
	url = url + '&hidKoumokuPhase=0';
	url = url + '&selYear=<% =Request("selYear") %>';
	url = url + '&selMonth=<% =Request("selMonth") %>';
	
	name = 'SeikyuFrame';
	
	style = 'width=750,height=550';
	style = style + ',toolbar=no,menubar=no,';
	style = style + ',status=no,location=no,resizable=yes';
	
	subWin = window.open(url, name, style);
}
// 項目設定ウィンドウを閉じる
function afCloseSubWin()
{
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}
}
-->
</script>
<body onload="afOnloadFunction()" onunload="afCloseSubWin()">
	<center>
	<form name="frmMeisai" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table WIDTH="<% = FTABLE_WIDTH %>" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td>
		<div id="Layer_Top" style="position:relative; width:<% = DIV_WIDTH %>; height:100%; z-index:2;top: 0px;left:0px;">
		<!-- ボタン群 -->
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td NOWRAP>
				<input type="button" value="前のデータ" name="btnPrev"
				 onclick="movePrev();" style="HEIGHT: 23px; WIDTH: 80px; visibility:<% =xVisibleBtnPrev %>">
			</td>
			<td NOWRAP>
				<table WIDTH="250px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
				 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
				 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
				 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td ALIGN="center" BGCOLOR="<% = GO_TABLE_TITLE %>">
						<font color="white">
							件数：<strong><% =agSeikyuCount %></strong>件（
							<select size="1" name="selPage" onchange="movePage(this.value);">
								<%
	For xIdx = 1 To xPageMax
		If xIdx = xPage Then
			%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
		Else
			%><option value="<% = xIdx %>"><% = xIdx %></option><%
		End If
	Next
%>
							</select>
							 / <% = xPageMax %>ページ）
						</font>
					</td>
				</tr>
				</table>
			</td>
			<td NOWRAP>
				<input type="button" value="次のデータ" name="btnNext"
				 onclick="moveNext();" style="HEIGHT: 23px; WIDTH: 80px; visibility:<% =xVisibleBtnNext %>">
			</td>
		</tr>
		</table>
		</td>
	</tr>
	<tr>
		<td>
		<!-- 請求処理データ -->
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = GO_TABLE_TITLE %>">
			<td ALIGN="center" WIDTH="30px">
				<font color="white">発行</font>
			</td>
			<td ALIGN="center" WIDTH="30px">
				<font color="white">処理</font>
			</td>
			<td ALIGN="center" WIDTH="75px">
				<font color="white">請求書番号</font>
			</td>
			<td ALIGN="center" WIDTH="75px">
				<font color="white">企業ｺｰﾄﾞ</font>
			</td>
			<td ALIGN="center">
				<font color="white">名称</font>
			</td>
			<td ALIGN="center" WIDTH="75px">
				<font color="white">店舗数</font>
			</td>
			<td ALIGN="center" WIDTH="100px">
				<font color="white">請求予定額</font>
			</td>
			<td ALIGN="center" WIDTH="45px">
				<font color="white">買掛締</font>
			</td>
		</tr>
		</table>
		</div>
		</td>
	</tr>
	<tr>
		<td>
		<div id="Layer_Bottom" style="position:relative; width:100%; height:100%; overflow: auto;z-index:1; top:0px; left:0px;">
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
		<colgroup>
    		<col ALIGN="center"></col>
    		<col ALIGN="center"></col>
    		<col ALIGN="right"></col>
    		<col ALIGN="right"></col>
    		<col ALIGN="left"></col>
    		<col ALIGN="right"></col>
    		<col ALIGN="right"></col>
    		<col ALIGN="center"></col>
		</colgroup>
<%
	For xIdx = 0 To UBound(agSeikyuTbl,2)
		xSeikyushoNo = Trim(agSeikyuTbl(IDX_SEIKYUSHONO, xIdx))
		xSeikyuGaku = agSeikyuTbl(IDX_SEIKYUGAKU, xIdx)
		If xSeikyushoNo <> 0 And xSeikyuGaku <> "" _
				And agSeikyuTbl(IDX_SHIMEKUBUN, xIdx) = "0" Then
			'未確定の場合
			xTempPopUrl = "Javascript:afOpenSubWin(" & xSeikyushoNo & ")"
			xColor = GO_TABLE_FIELD
		Else
			xTempPopUrl = ""
			xColor = GO_TABLE_SUBFIELD
		End If
%>		<tr height="23px" BGCOLOR="<% = xColor %>">
			<td WIDTH="30px"><!--発行-->
				<%
		If agSeikyuTbl(IDX_SEIKYUHAKKOU, xIdx) = "1" Then
			Response.Write "済"	'発行済み
		Else
			Response.Write "&nbsp;"
		End If
				%>
			</td>
			<td WIDTH="30px"><!--処理-->
				<%
		If agSeikyuTbl(IDX_SHIMEKUBUN, xIdx) = "1" Then
			xTempStr = "済"		'確定済み
		Else
			If agSeikyuTbl(IDX_FLG_KAIKAKE, xIdx) = "1" Then
				'買掛締済み
				If agSeikyuTbl(IDX_FLG_SHORI,xIdx) = "1" Then
					xChecked=" checked"
				Else
					xChecked=""
				End If
				xTempValue = Right("00000000" & agSeikyuTbl(IDX_SEIKYUKIGYOCD, xIdx), 8) & "." & xSeikyushoNo
				xTempStr = "<input type=""checkbox"" name=""chkSeikyu"" value=""" & xTempValue & """" & xChecked & ">"
			Else
				xTempStr = "　"
			End If
		End If
		Response.Write xTempStr
				%>
			</td>
			<td WIDTH="75px"><!--請求書番号-->
				<%
		If xSeikyushoNo = 0 Then
			xTempStr = "<input type=""hidden"" name=""hidSeikyu"" value=""0"">"
		Else
			If xTempPopUrl = "" Then
				xTempStr = xSeikyushoNo & "<input type=""hidden"" name=""hidSeikyu"" value=""" & xSeikyushoNo &  """>"
			Else
				xTempStr = "<a href=""" & xTempPopUrl &  """>" & xSeikyushoNo & "</a>"
				xTempStr = xTempStr & "<input type=""hidden"" name=""hidSeikyu"" value=""" & xSeikyushoNo &  """>"
			End If
		End If
		Response.Write xTempStr
				%>
			</td>
			<td WIDTH="75px"><!--企業ｺｰﾄﾞ-->
				<% =agSeikyuTbl(IDX_SEIKYUKIGYOCD, xIdx) %>
				<input type="hidden" name="hidKigyo" value="<%=agSeikyuTbl(IDX_SEIKYUKIGYOCD, xIdx)%>">
			</td>
			<td><!--名称-->
				<% =agSeikyuTbl(IDX_SEIKYUKIGYONM, xIdx) %>
			</td>
			<td WIDTH="75px"><!--店舗数-->
				<% =agSeikyuTbl(IDX_TENPOKENSUU, xIdx) %>
			</td>
			<td WIDTH="100px"><!--請求予定額-->
				<%
		If xSeikyuGaku = "" Then
			xTempStr = "&nbsp;"
		Else
			If xTempPopUrl = "" Then
				xTempStr = FormatNumber(xSeikyuGaku,0,True,False,True)
			Else
				xTempStr = "<a href=""" & xTempPopUrl &  """>" & FormatNumber(xSeikyuGaku,0,True,False,True) & "</a>"
			End If
		End If
		Response.Write xTempStr
				%>
			</td>
			<td WIDTH="45px"><!--買掛締-->
				<%
		If agSeikyuTbl(IDX_FLG_KAIKAKE, xIdx) = "1" Then
			Response.Write "済"
		Else
			Response.Write "&nbsp;"
		End If
				%>
			</td>
		</tr>
<%
	Next
%>		</table>
		</div>
		</td>
	</tr>
	</table>
	<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
	<input type="hidden" name="hidDateTime" value="<% =agstrSysDateTime %>">
	<input type="hidden" name="hidKensakuHoukou">
	<input type="hidden" name="hidRcdNumber" value="<% =agRcdNumber %>">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="selYear" value="<% =Request("selYear") %>">
	<input type="hidden" name="selMonth" value="<% =Request("selMonth") %>">
	</form>
	</center>
</body>
</html>
<%
End Sub


Function afCheckUseAnotherUser
'************************************************************************
'*  関数名      : Sub afCheckUseAnotherUser()
'*  版数        : 001
'*  機能概要    : 別ユーザが処理中かどうかチェックする
'*  引数        : 無し
'*  戻り値      : True:問題なし、False:処理続行不可
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
	Dim xSql			'SQL文
	Dim xResultValue	'検索結果戻り値
	Dim xRcdCount		'検索結果件数
	Dim xResultTbl()	'検索結果テーブル
	Dim xLastHour
	
	afCheckUseAnotherUser = False
	
	xLastHour = DateAdd("h", -1, Now)
	'SQL文
	xSql = "SELECT 請求先企業CD FROM WO_FC請求処理"
	xSql = xSql & " WHERE 処理ｽﾃｰﾀｽ IN (1,0)"
	xSql = xSql & " AND 処理対象ﾌﾗｸﾞ=1"
	xSql = xSql & " AND 請求元企業CD=" & Session("WK_ComCD")
	xSql = xSql & " AND 作成日時>='" & DatePart("yyyy",xLastHour)
	xSql = xSql & "/" & Right("0" & DatePart("m",xLastHour),2)
	xSql = xSql & "/" & Right("0" & DatePart("d",xLastHour),2)
	xSql = xSql & " " & Right("0" & DatePart("h",xLastHour),2)
	xSql = xSql & ":" & Right("0" & DatePart("n",xLastHour),2)
	xSql = xSql & ":" & Right("0" & DatePart("s",xLastHour),2) & "'"
	
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,False)
	Select Case xResultValue
	Case SQL_SUCCESS
	'データ有り
		' 他ユーザが請求処理実行中
		Call asDisplayMsg(1)
		Exit Function
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1001)
		call csOutputLogTxt(err.number, "afCheckUseAnotherUser(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し→問題なし
	End Select
	
	afCheckUseAnotherUser = True
	
End Function


Function afCreateWkData
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : 請求処理のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*  更新履歴    : 2008/07/23 Ver 8.7.23 閉店店舗非表示対応 by 大庭
'************************************************************************
	'Request変数
	Dim aplngKigyoCdFrom	'企業ｺｰﾄﾞFrom
	Dim aplngKigyoCdTo		'企業ｺｰﾄﾞTo
	Dim apstrKigyoNm		'企業名称
	Dim apintSyori			'処理（0:未、1:済、2:全て）
	Dim xSql			'SQL文
	Dim xRecCont		'処理レコード数
	Dim xstrYYYYMM2		'一時年月
	
	afCreateWkData = False
	
	' Request変数取得
	aplngKigyoCdFrom = Request("txtKigyoCdFrom")
	If Not(IsNumeric(aplngKigyoCdFrom)) Then
		aplngKigyoCdFrom = 0
	End If
	aplngKigyoCdTo = Request("txtKigyoCdTo")
	If Not(IsNumeric(aplngKigyoCdTo)) Then
		aplngKigyoCdTo = 99999999
	End If
	apstrKigyoNm = Request("txtKigyoNm")
	apintSyori = afGetRequestInt("rdoSyori", 0, 2)
	
	xstrYYYYMM2 = Left(DateAdd("m", -1, agstrYYYYMM),7)
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ M_FC管理、O_FC請求書、M_企業、M_店舗を元にWO_FC請求処理作成
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO WO_FC請求処理 "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & agstrSysDateTime & "'"
	xSql = xSql & "     , " & Session("WK_ComCD")	'請求元企業CD
	xSql = xSql & "     , '" & agstrYYYYMM & "'"	'請求年月
	xSql = xSql & "     , CASE WHEN 締日 = 99"
	xSql = xSql & "            THEN '" & agstrYYYYMM & "' + '/01'"
	xSql = xSql & "            ELSE '" & xstrYYYYMM2 & "' + '/' + CONVERT(varchar,締日+1)"
	xSql = xSql & "         END "					'請求対象年月日F
	xSql = xSql & "     , '" & agstrYYYYMM & "' + '/' + CONVERT(varchar,締日)"	'請求対象年月日T
	xSql = xSql & "     , M_FC管理.FCｵｰﾅｰ企業CD"	'請求先企業CD
	xSql = xSql & "     , CASE WHEN 請求書名称 = ''"
	xSql = xSql & "            THEN 企業名称"
	xSql = xSql & "            ELSE 請求書名称"
	xSql = xSql & "        END "					'請求先企業名称
	xSql = xSql & "     , IsNull(店舗数1,0) + IsNull(店舗数2,0)"	'店舗件数
	xSql = xSql & "     , IsNull(今回請求金額,0) + IsNull(今回請求消費税額,0)"	'請求額
	xSql = xSql & "     , 0"	'買掛締ﾌﾗｸﾞ"(1:締済)
	xSql = xSql & "     , 9"	'処理ｽﾃｰﾀｽ(0:処理対象, 1:処理中, 3:例外エラー, 9:処理済(処理対象外))
	xSql = xSql & "     , 0"	'処理対象ﾌﾗｸﾞ"(0:処理対象外, 1:処理対象)
	xSql = xSql & "     , IsNull(請求書番号, 0)"	'請求書番号
	xSql = xSql & "     , CASE WHEN W_FC最新請求.請求締日>'" & agstrYYYYMM & "'+'/'+CONVERT(varchar,締日)"
	xSql = xSql & "            THEN 1 ELSE IsNull(締区分,0)"
	xSql = xSql & "        END "	'締区分
	xSql = xSql & "     , IsNull(発行区分,0)"	'請求書発行
	xSql = xSql & "  FROM M_FC管理"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,FCｵｰﾅｰ企業CD,請求書番号,今回請求金額,今回請求消費税額,締区分,発行区分"
	xSql = xSql & "          FROM O_FC請求書"
	xSql = xSql & "         WHERE LEFT(請求締日,7) = '" & agstrYYYYMM & "'"
	xSql = xSql & "       ) AS W_FC請求書"
	xSql = xSql & "    ON W_FC請求書.企業CD = M_FC管理.企業CD"
	xSql = xSql & "   AND W_FC請求書.FCｵｰﾅｰ企業CD = M_FC管理.FCｵｰﾅｰ企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,FCｵｰﾅｰ企業CD,MAX(請求締日) AS 請求締日"
	xSql = xSql & "          FROM O_FC請求書"
	xSql = xSql & "         GROUP BY 企業CD,FCｵｰﾅｰ企業CD"
	xSql = xSql & "       ) AS W_FC最新請求"
	xSql = xSql & "    ON W_FC最新請求.企業CD = M_FC管理.企業CD"
	xSql = xSql & "   AND W_FC最新請求.FCｵｰﾅｰ企業CD = M_FC管理.FCｵｰﾅｰ企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,企業名称 FROM M_企業"
	xSql = xSql & "       ) AS W_請求先企業"
	xSql = xSql & "    ON W_請求先企業.企業CD = M_FC管理.FCｵｰﾅｰ企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT M_店舗.企業CD,M_店舗.FCｵｰﾅｰ企業CD,COUNT(M_店舗.店舗CD) AS 店舗数1"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "          left join M_FC管理"
	xSql = xSql & "            on M_店舗.企業CD=M_FC管理.企業CD "
	xSql = xSql & "           and M_店舗.FCｵｰﾅｰ企業CD=M_FC管理.FCｵｰﾅｰ企業CD "	
	xSql = xSql & "          left join M_企業修正"
	xSql = xSql & "            on M_店舗.企業CD=M_企業修正.企業CD"
	xSql = xSql & "          left join M_店舗詳細 "
	xSql = xSql & "            on M_店舗.企業CD=M_店舗詳細.企業CD "
	xSql = xSql & "           and M_店舗.店舗CD=M_店舗詳細.店舗CD "	
	xSql = xSql & "         where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "                     then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "                     else '9999/99/99' end) >="
	xSql = xSql & "               (CASE 締日 WHEN 99 THEN '" & agstrYYYYMM & "' + '/01'"
	xSql = xSql & "                           ELSE '" & xstrYYYYMM2 & "' + '/' + CONVERT(varchar,締日+1) END)"	
	xSql = xSql & "         GROUP BY M_店舗.企業CD,M_店舗.FCｵｰﾅｰ企業CD"
	xSql = xSql & "       ) AS W_店舗1"
	xSql = xSql & "    ON W_店舗1.企業CD = M_FC管理.企業CD AND W_店舗1.FCｵｰﾅｰ企業CD = M_FC管理.FCｵｰﾅｰ企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT M_店舗.企業CD,M_店舗.FCｻﾞｰ企業CD,COUNT(M_店舗.店舗CD) AS 店舗数2"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "          left join M_FC管理"
	xSql = xSql & "            on M_店舗.FCｻﾞｰ企業CD=M_FC管理.企業CD "
	xSql = xSql & "           and M_店舗.企業CD=M_FC管理.FCｵｰﾅｰ企業CD "		
	xSql = xSql & "          left join M_企業修正"
	xSql = xSql & "            on M_店舗.企業CD=M_企業修正.企業CD"
	xSql = xSql & "          left join M_店舗詳細 "
	xSql = xSql & "            on M_店舗.企業CD=M_店舗詳細.企業CD "
	xSql = xSql & "           and M_店舗.店舗CD=M_店舗詳細.店舗CD "	
	xSql = xSql & "         where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "                     then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "                     else '9999/99/99' end) >="
	xSql = xSql & "               (CASE 締日 WHEN 99 THEN '" & agstrYYYYMM & "' + '/01'"
	xSql = xSql & "                          ELSE '" & xstrYYYYMM2 & "' + '/' + CONVERT(varchar,締日+1) END)"	
	xSql = xSql & "         GROUP BY M_店舗.企業CD,M_店舗.FCｻﾞｰ企業CD"
	xSql = xSql & "       ) AS W_店舗2"
	xSql = xSql & "    ON W_店舗2.FCｻﾞｰ企業CD = M_FC管理.企業CD"
	xSql = xSql & "   AND W_店舗2.企業CD = M_FC管理.FCｵｰﾅｰ企業CD"	
	xSql = xSql & " WHERE M_FC管理.企業CD = " & Session("WK_ComCD")
	xSql = xSql & "   AND M_FC管理.FCｵｰﾅｰ企業CD >= " & aplngKigyoCdFrom
	xSql = xSql & "   AND M_FC管理.FCｵｰﾅｰ企業CD <= " & aplngKigyoCdTo
	If apstrKigyoNm <> "" Then
		xSql = xSql & "   AND W_請求先企業.企業名称 Like '%" & apstrKigyoNm & "%'"
	End If
	Select Case CInt(apintSyori)
	Case 0	'未処理分
		xSql = xSql & "   AND W_FC請求書.企業CD IS NULL"
	Case 1	'処理済
		xSql = xSql & "   AND W_FC請求書.企業CD IS NOT NULL"
	End Select
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1002)
		call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	If xRecCont=0 Then
		'asHTMLComment(xSql)
		Call asDisplayMsg(2002)
		Exit Function
	End If
	
	'買掛締のチェック処理
	If Not(afCheckKaikakeShime) Then
		Exit Function
	End If
	
	'正常終了
	afCreateWkData = True
	
End Function


Function afCheckKaikakeShime
'************************************************************************
'*  関数名      : Function afCheckKaikakeShime()
'*  版数        : 001
'*  機能概要    : 買掛締のチェック処理（請求処理のワーク作成サブルーチン）
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
	Dim xSql			'SQL文
	Dim xRecCont		'処理レコード数
	Dim xTempTbl1()		'検索結果テーブル
	Dim xTempTbl2()		'検索結果テーブル
	Dim xTempTbl3()		'検索結果テーブル
	Dim xIdx1			'一時INDEX
	Dim xIdx2			'一時INDEX
	Dim xFCZerCd		'一時請求元企業CD(FCザー)
	Dim xFCZeeCd		'一時請求元企業CD(FCジー)
	Dim xSeikyuYM		'一時請求年月
	Dim xShimeYMD		'一時請求締年月日
	Dim xKigyoCd		'一時企業CD
	Dim xFlgNever		'一時未締フラグ
	Dim xShiiresakiCd	'一時仕入先CD
	Dim xFlgNext		'一時フラグ
	Dim xintSyori
	
	afCheckKaikakeShime = False

	xintSyori = afGetRequestInt("rdoSyori", 0, 2)
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．FCザー：FCｻﾞｰ企業、FCジー：店舗の企業
	xSql = ""
	xSql = xSql & "SELECT 請求元企業CD, 請求年月, 請求対象年月日T, 請求先企業CD, 仕入請求率"
	xSql = xSql & "  FROM WO_FC請求処理"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_FC管理"
	xSql = xSql & "    ON M_FC管理.企業CD = WO_FC請求処理.請求元企業CD"
	xSql = xSql & "   AND M_FC管理.FCｵｰﾅｰ企業CD = WO_FC請求処理.請求先企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗.FCｻﾞｰ企業CD = WO_FC請求処理.請求元企業CD"
	xSql = xSql & "   AND M_店舗.企業CD = WO_FC請求処理.請求先企業CD"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSysDateTime & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       請求元企業CD, 請求年月, 請求対象年月日T, 請求先企業CD, 仕入請求率"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xRecCont, xTempTbl1, False)
		Case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1003)
			call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		Case SQL_SUCCESS	'FCジー主体型のFCジー企業ありの場合
			'▼▼▼▼▼▼ 企業毎ループ処理 ▼▼▼▼▼▼
			For xIdx1 = 0 To UBound(xTempTbl1,2)
				'☆☆☆　Satus表示　☆☆☆☆
				If agintPhase <> "3" Then
					Call csSetPGSTATUS_Bar(1)
				End If
				'☆☆☆　Satus表示　☆☆☆☆
				xFCZerCd  = xTempTbl1(0, xIdx1)
				xSeikyuYM = xTempTbl1(1, xIdx1)
				xShimeYMD = xTempTbl1(2, xIdx1)
				xFCZeeCd  = xTempTbl1(3, xIdx1)
				xFlgNever = False
				If CLng(xTempTbl1(4, xIdx1)) > 0 Then
					'@@@@@@@@@@@@@@@@@@@@@@@@@@ 1-1．S_買掛締Fのチェック
					xSql = ""
					xSql = xSql & "SELECT M_店舗仕入先選択.仕入先CD, MAX(買掛締年月日), COUNT(企業伝票番号)"
					xSql = xSql & "  FROM M_店舗仕入先選択"
					xSql = xSql & " INNER JOIN"
					xSql = xSql & "       M_企業仕入先"
					xSql = xSql & "    ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSql = xSql & " INNER JOIN"
					xSql = xSql & "       M_店舗"
					xSql = xSql & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       S_買掛締F"
					xSql = xSql & "    ON S_買掛締F.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND S_買掛締F.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       S_仕入伝票HF"
					xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND S_仕入伝票HF.店舗CD = M_店舗仕入先選択.店舗CD"
					xSql = xSql & "   AND S_仕入伝票HF.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       M_FC課金対象外仕入先"
					xSql = xSql & "    ON M_店舗.企業CD = M_FC課金対象外仕入先.FCｵｰﾅｰ企業CD"
					xSql = xSql & "   AND M_店舗.FCｻﾞｰ企業CD = M_FC課金対象外仕入先.企業CD"
					xSql = xSql & "   AND S_仕入伝票HF.仕入先CD = M_FC課金対象外仕入先.仕入先CD"
					xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & xFCZeeCd
					xSql = xSql & "   AND M_店舗.FCｻﾞｰ企業CD = " & xFCZerCd
					xSql = xSql & "   AND S_仕入伝票HF.精算仕入日 <= '" & xSeikyuYM & "/'+CONVERT(varchar,M_企業仕入先.締日)"
					xSql = xSql & "   AND S_仕入伝票HF.伝票区分 <> 2"
					xSql = xSql & "   AND S_仕入伝票HF.支払区分 = 0"
					xSql = xSql & "   AND M_FC課金対象外仕入先.企業CD Is Null"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       M_店舗仕入先選択.仕入先CD"
					'SQL実行
					Select Case cfMkArraySearchData(xSql, xRecCont, xTempTbl2, False)
						Case SQL_NG
							asHTMLComment(xSql)
							Call asDisplayMsg(1004)
							call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
							Exit Function
						Case SQL_SUCCESS
							'▽▽▽▽▽▽ 仕入先毎ループ処理 ▽▽▽▽▽▽
							For xIdx2 = 0 To UBound(xTempTbl2,2)
								xShiiresakiCd = xTempTbl2(0, xIdx2)
								xFlgNext = False
								If IsNull(xTempTbl2(1, xIdx2)) Then
									'締データ存在せず
									If CLng(xTempTbl2(2, xIdx2)) = 0 Then
										'取引無し⇒締扱い
									Else
										'取引後の締が存在しない⇒未締？
										xFlgNext = True
									End If
								Else
									If xSeikyuYM <= Left(xTempTbl2(1, xIdx2),7) Then
										'請求年月以降の買掛締あり⇒この仕入先は締済
									Else
										'請求年月以降の買掛締なし⇒未確定期間があるので未締？
										xFlgNext = True
									End If
								End If
								'@@@@@@@@@@@@@@@@@@@@@@@@@@ 1-2．S_FC買掛締Fのチェック
								If xFlgNext Then
									'FCジー主体型はS_FC買掛締Fチェックあり
									xSql = "SELECT MAX(買掛締年月日) FROM S_FC買掛締F"
									xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & xFCZeeCd
									xSql = xSql & " AND 企業CD=" & xFCZerCd
									xSql = xSql & " AND 仕入先CD=" & xShiiresakiCd
									'SQL実行
									Select Case cfMkArraySearchData(xSql, xRecCont, xTempTbl3, False)
										Case SQL_SUCCESS
											If IsNull(xTempTbl3(0, 0)) Then
												'取引後の締が存在しない⇒未締
												xFlgNever = True
												Exit For
											Else
												If xShimeYMD <= xTempTbl3(0, 0) Then
													'請求締日以降の買掛締あり⇒この仕入先は締済
												Else
													'請求締日以降の買掛締なし⇒未確定期間があるので未締
													xFlgNever = True
													Exit For
												End If
											End If
										Case Else
											asHTMLComment(xSql)
											Call asDisplayMsg(1005)
											call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
											Exit Function
									End Select
								End If
							Next
							'△△△△△△ 仕入先毎ループ処理 △△△△△△
					End Select
				End If
				
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 1-3．買掛締ﾌﾗｸﾞ更新
				xSql = ""
				xSql = xSql & "UPDATE WO_FC請求処理 "
				If Not(xFlgNever) Then
					'全ての仕入先が締済
					xSql = xSql & "   SET 買掛締ﾌﾗｸﾞ = 買掛締ﾌﾗｸﾞ + 1"
				Else
					xSql = xSql & "   SET 買掛締ﾌﾗｸﾞ = 買掛締ﾌﾗｸﾞ - 1"
				End If
				xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
				xSql = xSql & "   AND 作成日時     = '" & agstrSysDateTime & "'"
				xSql = xSql & "   AND 請求年月     = '" & xSeikyuYM  & "'"
				xSql = xSql & "   AND 請求元企業CD = " & xFCZerCd
				xSql = xSql & "   AND 請求先企業CD = " & xFCZeeCd
				On Error Resume Next
				'SQL実行
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					Call asDisplayMsg(1006)
					call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
					Exit Function
				End If
				
			Next
			'▲▲▲▲▲▲ 企業毎ループ処理 ▲▲▲▲▲▲
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．FCザー：店舗の企業、FCジー：FCｵｰﾅｰ企業
	xSql = ""
	xSql = xSql & "SELECT 請求元企業CD, 請求年月, 請求対象年月日T, 請求先企業CD, 仕入請求率"
	xSql = xSql & "  FROM WO_FC請求処理"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_FC管理"
	xSql = xSql & "    ON M_FC管理.企業CD = WO_FC請求処理.請求元企業CD"
	xSql = xSql & "   AND M_FC管理.FCｵｰﾅｰ企業CD = WO_FC請求処理.請求先企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗.企業CD = WO_FC請求処理.請求元企業CD"
	xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = WO_FC請求処理.請求先企業CD"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSysDateTime & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       請求元企業CD, 請求年月, 請求対象年月日T, 請求先企業CD, M_店舗.企業CD, 仕入請求率"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xRecCont, xTempTbl1, False)
		Case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1007)
			call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		Case SQL_SUCCESS	'FCザー主体型のFCジー企業あり
			'▼▼▼▼▼▼ 企業毎ループ処理 ▼▼▼▼▼▼
			For xIdx1 = 0 To UBound(xTempTbl1,2)
				'☆☆☆　Satus表示　☆☆☆☆
				If agintPhase <> "3" Then
					Call csSetPGSTATUS_Bar(1)
				End If
				'☆☆☆　Satus表示　☆☆☆☆
				xFCZerCd  = xTempTbl1(0, xIdx1)
				xSeikyuYM = xTempTbl1(1, xIdx1)
				xShimeYMD = xTempTbl1(2, xIdx1)
				xFCZeeCd  = xTempTbl1(3, xIdx1)
				xFlgNever = False
				If CLng(xTempTbl1(4, xIdx1)) > 0 Then
					'@@@@@@@@@@@@@@@@@@@@@@@@@@ 2-1．S_買掛締Fのチェック
					xSql = ""
					xSql = xSql & "SELECT M_店舗仕入先選択.仕入先CD, MAX(買掛締年月日), COUNT(企業伝票番号)"
					xSql = xSql & "  FROM M_店舗仕入先選択"
					xSql = xSql & " INNER JOIN"
					xSql = xSql & "       M_企業仕入先"
					xSql = xSql & "    ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSql = xSql & " INNER JOIN"
					xSql = xSql & "       M_店舗"
					xSql = xSql & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       S_買掛締F"
					xSql = xSql & "    ON S_買掛締F.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND S_買掛締F.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       S_仕入伝票HF"
					xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_店舗仕入先選択.企業CD"
					xSql = xSql & "   AND S_仕入伝票HF.店舗CD = M_店舗仕入先選択.店舗CD"
					xSql = xSql & "   AND S_仕入伝票HF.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       M_FC課金対象外仕入先"
					xSql = xSql & "    ON M_店舗.企業CD = M_FC課金対象外仕入先.企業CD"
					xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = M_FC課金対象外仕入先.FCｵｰﾅｰ企業CD"
					xSql = xSql & "   AND S_仕入伝票HF.仕入先CD = M_FC課金対象外仕入先.仕入先CD"
					xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & xFCZerCd
					xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & xFCZeeCd
					xSql = xSql & "   AND S_仕入伝票HF.精算仕入日 <= '" & xSeikyuYM & "/'+CONVERT(varchar,M_企業仕入先.締日)"
					xSql = xSql & "   AND S_仕入伝票HF.伝票区分 <> 2"
					xSql = xSql & "   AND S_仕入伝票HF.支払区分 = 0"
					xSql = xSql & "   AND M_FC課金対象外仕入先.企業CD Is Null"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       M_店舗仕入先選択.仕入先CD"
					'SQL実行
					Select Case cfMkArraySearchData(xSql, xRecCont, xTempTbl2, False)
						Case SQL_NG
							asHTMLComment(xSql)
							Call asDisplayMsg(1008)
							call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
							Exit Function
						Case SQL_SUCCESS
							'▽▽▽▽▽▽ 仕入先毎ループ処理 ▽▽▽▽▽▽
							For xIdx2 = 0 To UBound(xTempTbl2,2)
								xShiiresakiCd = xTempTbl2(0, xIdx2)
								xFlgNext = False
								If IsNull(xTempTbl2(1, xIdx2)) Then
									'締データ存在せず
									If CLng(xTempTbl2(2, xIdx2)) = 0 Then
										'取引無し⇒締扱い
									Else
										'取引後の締が存在しない⇒未締？
										xFlgNext = True
									End If
								Else
									If xSeikyuYM <= Left(xTempTbl2(1, xIdx2),7) Then
										'請求年月以降の買掛締あり⇒この仕入先は締済
									Else
										'請求年月以降の買掛締なし⇒未確定期間があるので未締？
										xFlgNext = True
									End If
								End If
								'@@@@@@@@@@@@@@@@@@@@@@@@@@ 2-2．S_FC買掛締Fのチェック
								If xFlgNext Then
									'FCザー主体型はS_FC買掛締Fチェックあり
									xSql = "SELECT MAX(買掛締年月日) FROM S_FC買掛締F"
									xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & xFCZeeCd
									xSql = xSql & " AND 企業CD=" & xFCZerCd
									xSql = xSql & " AND 仕入先CD=" & xShiiresakiCd
									'SQL実行
									Select Case cfMkArraySearchData(xSql,xRecCont,xTempTbl3,False)
										Case SQL_SUCCESS
											If IsNull(xTempTbl3(0, 0)) Then
												'取引後の締が存在しない⇒未締
												xFlgNever = True
												Exit For
											Else
												If xShimeYMD <= xTempTbl3(0, 0) Then
													'請求締日以降の買掛締あり⇒この仕入先は締済
												Else
													'請求締日以降の買掛締なし⇒未確定期間があるので未締
													xFlgNever = True
													Exit For
												End If
											End If
										Case Else
											asHTMLComment(xSql)
											Call asDisplayMsg(1009)
											call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
											Exit Function
									End Select
								End If
							Next
							'△△△△△△ 仕入先毎ループ処理 △△△△△△
					End Select
				End If
				
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 2-3．買掛締ﾌﾗｸﾞ更新
				xSql = ""
				xSql = xSql & "UPDATE WO_FC請求処理"
				If Not(xFlgNever) Then
					'全ての仕入先が締済
					xSql = xSql & "   SET 買掛締ﾌﾗｸﾞ = 買掛締ﾌﾗｸﾞ + 1"
				Else
					xSql = xSql & "   SET 買掛締ﾌﾗｸﾞ = 買掛締ﾌﾗｸﾞ - 1"
				End If
				xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
				xSql = xSql & "   AND 作成日時     = '" & agstrSysDateTime & "'"
				xSql = xSql & "   AND 請求年月     = '" & xSeikyuYM  & "'"
				xSql = xSql & "   AND 請求元企業CD = " & xFCZerCd
				xSql = xSql & "   AND 請求先企業CD = " & xFCZeeCd
				On Error Resume Next
				'SQL実行
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					Call asDisplayMsg(1010)
					call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
					Exit Function
				End If
				
			Next
			'▲▲▲▲▲▲ 企業毎ループ処理 ▲▲▲▲▲▲
	End Select
	
	'買掛締フラグ更新(締フラグ=0分)
	xSql = ""
	xSql = xSql & "UPDATE WO_FC請求処理"
	xSql = xSql & "   SET 買掛締ﾌﾗｸﾞ = 0"
	xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時     = '" & agstrSysDateTime & "'"
	xSql = xSql & "   AND 請求年月     = '" & xSeikyuYM  & "'"
	xSql = xSql & "   AND 買掛締ﾌﾗｸﾞ   < 1"
	On Error Resume Next
	'SQL実行
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1010)
		call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	
	'買掛締フラグ更新(締フラグ=1分)
	xSql = ""
	xSql = xSql & "UPDATE WO_FC請求処理"
	xSql = xSql & "   SET 買掛締ﾌﾗｸﾞ = 1"
	If CInt(xintSyori) = 0 Then	'買掛締済みかつ未処理分の場合、検索時処理ﾌﾗｸﾞ=1
		xSql = xSql & "     , 処理対象ﾌﾗｸﾞ = 1"
	End If
	xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時     = '" & agstrSysDateTime & "'"
	xSql = xSql & "   AND 請求年月     = '" & xSeikyuYM  & "'"
	xSql = xSql & "   AND 買掛締ﾌﾗｸﾞ   >= 1"
	On Error Resume Next
	'SQL実行
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1010)
		call csOutputLogTxt(err.number, "afCheckKaikakeShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	
	'正常終了
	afCheckKaikakeShime = True
	
End Function


Function afUpdateWkData
'************************************************************************
'*  関数名      : Function afUpdateWkData()
'*  版数        : 001
'*  機能概要    : 請求処理のワーク更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xChecked	'チェックされた項目
Dim xKigyoCd	'企業CD
Dim xSeikyuNo	'請求書番号
Dim xFlgShori	'処理対象ﾌﾗｸﾞ
Dim xTempStr	'一時文字列
	
	afUpdateWkData = False
	
	'チェックされた項目を配列に格納
	xChecked = Split(Request("chkSeikyu"), ",")
	'請求書番号を配列に格納
	xSeikyuNo = Split(Request("hidSeikyu"), ",")
	'企業CDを配列に格納
	xKigyoCd = Split(Request("hidKigyo"), ",")
	
	' チェックされた項目の処理対象ﾌﾗｸﾞをオンにしてそれ以外はオフに設定
	For xIdx=0 To UBound(xKigyoCd)
		xFlgShori = 0
		For xIdx2=0 To UBound(xChecked)
			xTempStr = Left(Trim(xChecked(xIdx2)),8)
			If IsNumeric(xTempStr) Then
				If CLng(xKigyoCd(xIdx)) = CLng(xTempStr) Then
					xFlgShori = 1
					Exit For
				End If
			End If
		Next
		
		xSql = "UPDATE WO_FC請求処理 SET 処理対象ﾌﾗｸﾞ=" & xFlgShori
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrSysDateTime & "'"
		xSql = xSql & " AND 請求元企業CD=" & Session("WK_ComCD")
		xSql = xSql & " AND 請求先企業CD=" & Trim(xKigyoCd(xIdx))
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1011)
			call csOutputLogTxt(err.number, "afUpdateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
	Next
	
	afUpdateWkData = True
	
End Function


Function afExecSeikyushori
'************************************************************************
'*  関数名      : Function afExecSeikyushori()
'*  版数        : 001
'*  機能概要    : 請求処理の実行
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xTempTbl()		'検索結果テーブル
Dim xIdx			'一時INDEX
Dim xHikisu			'引数
Dim wshShell
	
	afExecSeikyushori = False
	
	xSql = "UPDATE WO_FC請求処理 SET 処理ｽﾃｰﾀｽ=0"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrSysDateTime & "'"
	xSql = xSql & " AND 請求元企業CD=" & Session("WK_ComCD")
	xSql = xSql & " AND 処理対象ﾌﾗｸﾞ=1"
	
	objConn.execute xSql
	If Err<>0 Then
		Call asDisplayMsg(1012)
		call csOutputLogTxt(err.number, "afExecSeikyushori(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ 未確定請求データの検索⇒強制確定処理
	xSql = "SELECT O_FC請求書.請求書番号 FROM O_FC請求書"
	xSql = xSql & " INNER JOIN WO_FC請求処理"
	xSql = xSql & " ON 企業CD=請求元企業CD AND FCｵｰﾅｰ企業CD=請求先企業CD"
	xSql = xSql & " AND LEFT(O_FC請求書.請求締日,7)<WO_FC請求処理.請求年月"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrSysDateTime & "'"
	xSql = xSql & " AND 請求元企業CD=" & Session("WK_ComCD")
	xSql = xSql & " AND 処理対象ﾌﾗｸﾞ=1"
'DEBUG用
'Response.Write vbCRLF & "未確定請求データの検索<textarea name=""xSql"" cols=""120"" rows=""15"">" & xSql & "</textarea>"
'Response.End
	Select Case cfMkArraySearchData(xSql,xRecCont,xTempTbl,false)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1013)
		call csOutputLogTxt(err.number, "afExecSeikyushori(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
	Case SQL_SUCCESS
		'O_FC請求書.締区分 ⇒ 1:締済
		xSql = ""
		xSql = xSql & "UPDATE O_FC請求書"
		xSql = xSql & "   SET 締区分 = 1"
		xSql = xSql & "     , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xSql = xSql & "     , 更新日付 = '" & cfSetDatetime() & "'"
		xSql = xSql & " WHERE 企業CD = " & Session("WK_ComCD")
		xSql = xSql & " AND ("
		For xIdx = 0 To UBound(xTempTbl,2)
			If xIdx = 0 Then
				xSql = xSql & "請求書番号=" & xTempTbl(0,xIdx)
			Else
				xSql = xSql & " OR 請求書番号=" & xTempTbl(0,xIdx)
			End If
		Next
		xSql = xSql & ")"
		
		objConn.execute xSql
		If Err<>0 Then
			Call asDisplayMsg(1014)
			call csOutputLogTxt(err.number, "afExecSeikyushori(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
	End Select
	
	'請求締EXE実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	xHikisu = Left(Session.SessionID & "                    ", 20)
	xHikisu = xHikisu & Left(agstrSysDateTime & "                   ", 19)
	xHikisu = xHikisu & Left(Session("WK_ComCD") & "        ", 8) & Session("LogonID")
	wshShell.Run SERVER_EXEPATH & "gop030.exe " & xHikisu & ASPIT_TYPE
	Set wshShell = Nothing
	
	afExecSeikyushori = True
	
End Function

Sub asWaitGetShoridata()
'************************************************************************
'*  関数名      : asWaitGetShoridata()
'*  版数        : 001
'*  機能概要    : 請求処理中データ取得待ち
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xTemp()			'検索結果テーブル
Dim xSeikyuKigyo	'請求処理中企業
Dim xRate			'進行比率（小数切捨て）
Dim xContentUrl		'リロードURL
	
	'SQL文
	xSql = " SELECT 請求先企業CD,請求先企業名称,W_FC請求処理件数.件数"
	xSql = xSql & " FROM WO_FC請求処理"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "SELECT SESSIONID,作成日時,請求元企業CD,COUNT(請求先企業CD) AS 件数 FROM WO_FC請求処理"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrSysDateTime & "'"
	xSql = xSql & " AND 請求元企業CD=" & Session("WK_ComCD")
	xSql = xSql & " AND 処理対象ﾌﾗｸﾞ=1 GROUP BY SESSIONID,作成日時,請求元企業CD"
	xSql = xSql & ") AS W_FC請求処理件数"
	xSql = xSql & " ON WO_FC請求処理.SESSIONID=W_FC請求処理件数.SESSIONID"
	xSql = xSql & " AND WO_FC請求処理.作成日時=W_FC請求処理件数.作成日時"
	xSql = xSql & " AND WO_FC請求処理.請求元企業CD=W_FC請求処理件数.請求元企業CD"
	xSql = xSql & " "
	xSql = xSql & "WHERE WO_FC請求処理.SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND WO_FC請求処理.作成日時='" & agstrSysDateTime & "'"
	xSql = xSql & " AND WO_FC請求処理.請求元企業CD=" & Session("WK_ComCD")
	xSql = xSql & " AND 処理ｽﾃｰﾀｽ IN (1,0)"
	xSql = xSql & " AND 処理対象ﾌﾗｸﾞ=1"
	xSql = xSql & " ORDER BY 処理ｽﾃｰﾀｽ DESC,請求先企業CD"
	
	Select Case cfMkArraySearchData(xSql,xRecCont,xTemp,false)
	Case SQL_DATA_NONE
		'データ無し処理
		If agintPhase="2" Then
			'即時件数なしは異常
			Call asDisplayMsg(15)
		Else
			'完了メッセージ表示
			Call asDisplayMsg(16)
		End If
		Exit Sub
	Case SQL_NG
		'DBエラー
		asHTMLComment(xSql)
		Call asDisplayMsg(1016)
		call csOutputLogTxt(err.number, "asWaitGetShoridata(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Sub
	End Select
	
	'請求処理中企業
	xSeikyuKigyo = xTemp(0,0) & "]　" & xTemp(1,0) & "　処理中"
	
	'進行比率（小数切捨て）
	xRate = Int(100 - ((CInt(xRecCont)/CInt(xTemp(2,0))) * 100))
	
	'リロードURL
	xContentUrl = "meisai.asp?hidPhase=3"
	xContentUrl = xContentUrl & "&selHyoujiKensuList=" & agintHyoujiKensu
	xContentUrl = xContentUrl & "&hidDateTime=" & agstrSysDateTime
	xContentUrl = xContentUrl & "&selYear=" & Request("selYear")
	xContentUrl = xContentUrl & "&selMonth=" & Request("selMonth")

'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()
	End If
'☆☆☆　Satus表示　☆☆☆☆

%>
<body>
	<META HTTP-EQUIV="Refresh" CONTENT="5;URL=<% =xContentUrl %>">
	<table WIDTH="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="100%" valign="middle">
		<td WIDTH="100%" align="center">
		<form name="frmMeisai" action="meisai.asp" target="_self" method="post">
		<font color="red"><b>5秒毎に画面は更新されます(終了まで画面は閉じないでください)</b></font>
		<table WIDTH="500px" height="60px" BORDER="1" CELLSPACING="1" CELLPADDING="1">
		<tr height="50%" bgcolor="<% = GO_TABLE_FIELD %>">
			<td WIDTH="100%" colspan="2">
				<marquee><b>[<% =xSeikyuKigyo %></b></marquee>
			</td>
		</tr>
		<tr height="50%">
<%
	If cint(xRate)=0 Then
%>			<td WIDTH="*"></td>
<%	Else
%>			<td WIDTH="<% =xRate %>%" bgcolor="<% =GO_TABLE_TITLE %>" align="center">
				<font color="white"><% =xRate %>%</font>
			</td>
			<td WIDTH="*"></td>
<%	End If
%>		</tr>
		</table>
		</form>
		</td>
	</tr>
	</table>
</body>
<%
End Sub


Function afExecKakuteishori()
'************************************************************************
'*  関数名      : Function afExecKakuteishori()
'*  版数        : 001
'*  機能概要    : 請求確定処理の実行
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xTempTbl()		'検索結果テーブル
Dim xIdx			'一時INDEX
	
	afExecKakuteishori = False
	
	xSql = "SELECT 請求書番号,請求先企業名称 FROM WO_FC請求処理"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrSysDateTime & "'"
	xSql = xSql & " AND 請求元企業CD=" & Session("WK_ComCD")
	xSql = xSql & " AND 処理対象ﾌﾗｸﾞ=1"
	xSql = xSql & " AND 請求書番号<>0"
	Select Case cfMkArraySearchData(xSql,xRecCont,xTempTbl,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1017)
		call csOutputLogTxt(err.number, "afExecKakuteishori(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		Call asDisplayMsg(17)
		Exit Function
	End Select
	
	'O_FC請求書.締区分 ⇒ 1:締済
	xSql = ""
	xSql = xSql & "UPDATE O_FC請求書"
	xSql = xSql & "   SET 締区分 = 1"
	xSql = xSql & "     , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & "     , 更新日付 = '" & cfSetDatetime() & "'"
	xSql = xSql & " WHERE 企業CD = " & Session("WK_ComCD")
	xSql = xSql & " AND ("
	For xIdx = 0 To UBound(xTempTbl,2)
		If xIdx = 0 Then
			xSql = xSql & "請求書番号=" & xTempTbl(0,xIdx)
		Else
			xSql = xSql & " OR 請求書番号=" & xTempTbl(0,xIdx)
		End If
	Next
	xSql = xSql & ")"
	
	objConn.execute xSql
	If Err<>0 Then
		Call asDisplayMsg(1018)
		call csOutputLogTxt(err.number, "afExecKakuteishori(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	
	'請求確定処理正常終了
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<script Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	parent.fraCommand.asEnableKensakuButton();
}
-->
</script>
<body onload="afOnloadFunction()">
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong>請求確定処理が終了しました。</strong></font>
			<p>
				<table WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
				 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
				 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
				 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
				<colgroup ALIGN="right" WIDTH="75px"></colgroup>
				<colgroup ALIGN="left"></colgroup>
				<tr height="23px" BGCOLOR="<% = GO_TABLE_TITLE %>">
					<td ALIGN="center" WIDTH="75px">
						<font color="white">請求書番号</font>
					</td>
					<td ALIGN="center">
						<font color="white">請求先企業名称</font>
					</td>
				</tr>
<%
	For xIdx = 0 To UBound(xTempTbl,2)
%>				<tr height="23px" BGCOLOR="<% = GO_TABLE_FIELD %>">
					<td><!--請求書番号-->
						<% =xTempTbl(0,xIdx) %>
					</td>
					<td><!--名称-->
						<% =xTempTbl(1,xIdx) %>
					</td>
				</tr>
<%
	Next
%>				</table>
			</p>
		</td>
	</tr>
	</table>
</body>
</html>
<%
	afExecKakuteishori = True
	
End Function


Function afGetWkData
'************************************************************************
'*  関数名      : Function afGetWkData()
'*  版数        : 001
'*  機能概要    : 請求処理のワークデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
	Dim xSql			'SQL文
	Dim xPageHoukou		'ページ遷移方向
	
	afGetWkData = False
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	agRcdNumber = Request("hidRcdNumber")
	
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT 請求先企業CD"
	xSql = xSql & "     , 請求先企業名称"
	xSql = xSql & "     , 店舗件数"
	xSql = xSql & "     , 請求額"
	xSql = xSql & "     , 買掛締ﾌﾗｸﾞ"
	xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 請求書番号"
	xSql = xSql & "     , 締区分"
	xSql = xSql & "     , 請求書発行"
	xSql = xSql & "  FROM WO_FC請求処理"
	xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時     = '" & agstrSysDateTime & "'"
	xSql = xSql & "   AND 請求元企業CD = " & Session("WK_ComCD")
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       請求先企業CD, 請求書番号"
	'SQL実行
	agSeikyuResult = cfMkSearchTbl(xSql, xPageHoukou, CInt(agintHyoujiKensu), agRcdNumber, agSeikyuCount, agSeikyuTbl, False)
	Select Case agSeikyuResult
		Case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1019)
			call csOutputLogTxt(err.number, "afGetWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		Case SQL_DATA_NONE
			Call asDisplayMsg(2019)
			Exit Function
		Case SQL_DATA_DEL
			Call asDisplayMsg(3019)
			Exit Function
	End Select
	
	'正常終了
	afGetWkData = True
	
End Function


Function afGetRequestInt(xRequestKey, xMinInt, xMaxInt)
'************************************************************************
'*  関数名      : afGetRequestInt()
'*  版数        : 001
'*  機能概要    : RequestからのInt値返却
'*  引数        : xRequestKey:キー
'*              : xMinInt:最小値
'*              : xMaxInt:最大値
'*  戻り値      : RequestのInt値
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xInt
	If IsNumeric(Request(xRequestKey)) Then
		xInt = CInt(Request(xRequestKey))
		If IsNumeric(Request(xMinInt)) Then
			If xInt < xMinInt Then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			End If
		End If
		If IsNumeric(Request(xMaxInt)) Then
			If xInt > xMaxInt Then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			End If
		End If
		afGetRequestInt = xInt
	Else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	End If
End Function

Function afGetRequestLng(xRequestKey)
	If IsNumeric(Request(xRequestKey)) Then
		afGetRequestLng = CLng(Request(xRequestKey))
	Else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	End If
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim apstrMsg

'☆☆☆　Satus表示　☆☆☆☆
	If agintPhase <> "3" Then
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()
	End If
'☆☆☆　Satus表示　☆☆☆☆

	Select Case apintMsgCd
	Case 1
		apstrMsg = "現在、他のユーザが請求締処理実行中です。終了までお待ちください<br>"
		apstrMsg = apstrMsg & "長時間終了しない場合は管理者にご連絡ください"
	Case 15
		apstrMsg = "請求処理対象が選択されていません"
	Case 16
		apstrMsg = "請求データが作成されました。請求金額の追加修正等ある場合は検索後入力してください"
	Case 17
		apstrMsg = "確定処理対象が選択されていません。"
	Case 60
		apstrMsg = "正常に登録が完了しました。"
	Case 99
		apstrMsg = "不正データです。"
	Case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	Case Else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			apstrMsg = "検索結果がありませんでした。"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
	
%>
<script Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	parent.fraCommand.asEnableKensakuButton();
}
-->
</script>
<body onload="afOnloadFunction()">
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub


Sub asHTMLComment(xMsg)
	Response.Write vbCRLF & "<!--" & xMsg & "-->"
End Sub
%>

