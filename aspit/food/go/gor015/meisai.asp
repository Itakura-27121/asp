<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索結果表示
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'*              : 2025/07/07 Ver 25.7.7 V2A9-1188 FC請求書への印影登録（s-1403）by 戸田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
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
Const TABLE_WIDTH = "800px"
'Request変数
Dim agintHyoujiKensu	'表示件数
Dim agstrSysDateTime	'システム日時
Dim agintPhase			'フェイズ
'再発行情報検索用
Dim agSeikyushoResult	'請求書データ検索結果戻り値
Dim agSeikyushoCount	'請求書データレコード数(OUT)
Dim agSeikyushoTbl()	'請求書データ格納テーブル(OUT)
Dim agRcdNumber			'検索開始レコード位置(IN/OUT)
Dim apIntTenpoExist     'M_FC管理2023に請求書出力単位が店舗単位のレコードが存在するか
	
	call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' Request変数取得
	agintHyoujiKensu = afGetRequestInt("selHyoujiKensuList", 5, 25)
	agstrSysDateTime = Request("hidDateTime")
    apIntTenpoExist = CInt(Request("hidTenpoExist"))
	if agstrSysDateTime = "" then
		agstrSysDateTime = cfSetDatetime()
	end if
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if

	agintPhase = Request("hidPhase")
	select case agintPhase
	case "1", "2"
		' 再発行リストのワーク更新
		if Not(afUpdateWkData) then
			call cfCloseDatabase
			exit sub
		end if
	case "9"
		' 発行リストのワーク作成
		if Not(afCreateWkData) then
			call cfCloseDatabase
			exit sub
		end if
	case else
		' 初回呼び出し時に再発行リストのワーク作成
		if Not(afCreateWkData) then
			call cfCloseDatabase
			exit sub
		end if
	end select
	
	' 再発行リストのワークデータ取得
	if Not(afGetWkData) then
		call cfCloseDatabase
		exit sub
	end if
	
	' DB接続解除
	call cfCloseDatabase
	
	if agintPhase = "9" then
		' 発行時はプレビューウィンドウ作成
		call asOpenSubWin
	else
		call asMakeHTML
	end if
	
End Sub


Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'************************************************************************
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xVisibleBtnPrev	'前のデータ可視スタイル
Dim xVisibleBtnNext	'前のデータ可視スタイル
Dim xIdx			'一時INDEX
	
	' 現在ページ
	xPage = agRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (agSeikyushoCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	if agSeikyushoResult=BUTTON_NEXT or agSeikyushoResult=BUTTON_NONE then
		xVisibleBtnPrev = "hidden"
	else
		xVisibleBtnPrev = "visible"
	end if
	if agSeikyushoResult=BUTTON_BACK or agSeikyushoResult=BUTTON_NONE then
		xVisibleBtnNext = "hidden"
	else
		xVisibleBtnNext = "visible"
	end if
%>
<script Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	parent.fraCommand.asEnableButtons();
<%	if Request("hidPhase") = "2" then
%>	parent.fraKensaku.afOpenSubWin(1, '<% =agstrSysDateTime %>');
<%	end if
%>}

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
//プレビュー
function preview() {
	frmMeisai.hidPhase.value=2;
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidRcdNumber.value=<% =agintHyoujiKensu %> * (frmMeisai.selPage.value - 2);
	frmMeisai.submit();
}
//全選択
function allSelect() {
    var maxIndex = +document.getElementById("maxIndex").value;
    for (var xIdx = 0; xIdx <= maxIndex; xIdx++) {
        document.getElementById("chkSelect_" + xIdx).checked = true;
    }
}
//選択解除
function allClear() {
    var maxIndex = +document.getElementById("maxIndex").value;
    for (var xIdx = 0; xIdx <= maxIndex; xIdx++) {
        document.getElementById("chkSelect_" + xIdx).checked = false;
    }
}
-->
</script>
<body onload="afOnloadFunction()">
	<center>
	<form name="frmMeisai" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<!-- ボタン群 -->
	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td NOWRAP>
				<input type="button" value="プレビュー" name="btnView"
				 onclick="preview();" style="HEIGHT: 23px; WIDTH: 80px">
			</td>
			<td NOWRAP>
				<input type="button" value="全選択" name="btnSelect"
				 onclick="allSelect();" style="HEIGHT: 23px; WIDTH: 80px">
			</td>
			<td NOWRAP>
				<input type="button" value="選択解除" name="btnClear"
				 onclick="allClear();" style="HEIGHT: 23px; WIDTH: 80px">
			</td>
		</tr>
		</table>
		</td>
		<td NOWRAP>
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
							件数：<strong><% =agSeikyushoCount %></strong>件（
							<select size="1" name="selPage" onchange="movePage(this.value);">
								<%
				for xIdx = 1 to xPageMax
					if xIdx = xPage then
						%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
					else
						%><option value="<% = xIdx %>"><% = xIdx %></option><%
					end if
				next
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
	</table>
	<!-- 請求書データ -->
	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
    <colgroup ALIGN="left" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>

<%
    If apIntTenpoExist = 1 Then
    'M_FC管理2023に請求書出力単位が店舗単位のレコードが存在する場合のみ店舗ｺｰﾄﾞ・店舗名称を表示
%>
	    <colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	    <colgroup ALIGN="right" WIDTH="100px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
<%
    End If
%>

	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="100px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<tr BGCOLOR="<% = GO_TABLE_TITLE %>">
        <td ALIGN="center">
			<font color="white">出力</font>
		</td>
        <td ALIGN="center">
			<font color="white">企業ｺｰﾄﾞ</font>
		</td>
        <td ALIGN="center">
			<font color="white">名称</font>
		</td>
<%
        If apIntTenpoExist = 1 Then
%>
            <td ALIGN="center">
			    <font color="white">店舗ｺｰﾄﾞ</font>
		    </td>
            <td ALIGN="center">
			    <font color="white">店舗名称</font>
		    </td>
<%
        End If
%>
        <td ALIGN="center">
			<font color="white">締年月</font>
		</td>
        <td ALIGN="center">
			<font color="white">請求書区分</font>
		</td>
		<td ALIGN="center">
			<font color="white">請求書番号</font>
		</td>
		<td ALIGN="center">
			<font color="white">請求金額</font>
		</td>
	</tr>
<%
    '明細行のHTML作成
	For xIdx = 0 to UBound(agSeikyushoTbl,2)
%>	<tr>        
		<td><!--出力-->
<%      
		If agSeikyushoTbl(7,xIdx) = "1" then
%>			<input type="checkbox" name="chkSelect" id="chkSelect_<%=xIdx%>" value="<% = agSeikyushoTbl(5,xIdx) %>" checked>
<%
		Else
%>			<input type="checkbox" name="chkSelect" id="chkSelect_<%=xIdx%>" value="<% = agSeikyushoTbl(5,xIdx) %>">
<%
		End If

%>		    <input type="hidden" name="hidAllSelect" value="<% = agSeikyushoTbl(5,xIdx) %>">
		</td>
		<td><!--企業ｺｰﾄﾞ-->
		    <% = agSeikyushoTbl(3,xIdx) %> 
		</td>

        <!--名称-->
		<td>
		    <% = agSeikyushoTbl(4,xIdx) %>
		</td>
<%
        If apIntTenpoExist = 1 Then
%>
            <td><!--店舗ｺｰﾄﾞ-->
<%
            If CInt(agSeikyushoTbl(10,xIdx)) = 0 Then
%>
                <% = "" %> 
<%
            Else
%>
                <% = agSeikyushoTbl(10,xIdx) %> 
<%
            End If
%>
		    </td>

            <td><!--店舗名称-->
                <% = agSeikyushoTbl(11,xIdx) %>
		    </td>
<%
        End If
%>
		<td><!--締年月-->
		    <% = agSeikyushoTbl(2,xIdx) %>
		</td>

        <td><!--請求書区分-->
<%
            Select Case agSeikyushoTbl(9,xIdx)
            Case 1
                Response.Write "一括"
            Case 2
                Response.Write "仕入分"
            Case 3
                Response.Write "その他"
            End Select
%>	
		</td>
		<td><!--請求書番号-->
			<% = agSeikyushoTbl(5,xIdx) %>
		</td>
		<td><!--請求金額-->
			<% = FormatNumber(agSeikyushoTbl(6,xIdx),vbFalse,vbTrue,vbFalse,vbTrue) %>
		</td>
	</tr>
<%
	Next
%>	</table>
	<input type="hidden" id="maxIndex" value="<% =UBound(agSeikyushoTbl,2) %>">
	<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
	<input type="hidden" name="hidDateTime" value="<% =agstrSysDateTime %>">
	<input type="hidden" name="hidKensakuHoukou">
	<input type="hidden" name="hidRcdNumber" value="<% =agRcdNumber %>">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidRequestchkSelect" value="<% =Request("chkSelect") %>">
	<input type="hidden" name="hidRequestAllSelect" value="<% =Request("hidAllSelect") %>">
    <input type="hidden" name="hidTenpoExist" value="<% =apIntTenpoExist %>">
	</form>
	</center>
</body>
</html>
<%
end sub


sub asOpenSubWin
'************************************************************************
'*  関数名      : Sub asOpenSubWin()
'*  版数        : 001
'*  機能概要    : プレビューウィンドウ作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
%>
<script Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	parent.fraKensaku.afOpenSubWin(0, '<% =agstrSysDateTime %>');
}
-->
</script>
<body onload="afOnloadFunction()">

</body>
</html>
<%
end sub


function afCreateWkData
'************************************************************************
'*  関数名      : function afCreateWkData()
'*  版数        : 001
'*  機能概要    : 再発行リストのワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'************************************************************************
'Request変数
Dim apstrYYYYMMFrom		'請求年月From
Dim apstrYYYYMMTo		'請求年月To
Dim aplngKigyoCdFrom	'企業ｺｰﾄﾞFrom
Dim aplngKigyoCdTo		'企業ｺｰﾄﾞTo

Dim apstrTenpoNm		'店舗名称
Dim aplngTenpoCdFrom	'店舗ｺｰﾄﾞFrom
Dim aplngTenpoCdTo		'店舗ｺｰﾄﾞTo

Dim apstrKigyoNm		'企業名称
Dim aplngSeikyuCdFrom	'請求書番号From
Dim aplngSeikyuCdTo		'請求書番号To
Dim apstrPreview        '発行日

Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xAllSearch      '店舗ｺｰﾄﾞ・店舗名称に検索条件が入っているか
	
	afCreateWkData = false
	
	on error resume next
	
	' Request変数取得
	apstrYYYYMMFrom = Request("hidYYYYMMFrom")
	if apstrYYYYMMFrom = "" then
		apstrYYYYMMFrom = Request("selYearFrom") & "/" & Right("00" & Request("selMonthFrom"),2)
	end if
	apstrYYYYMMTo = Request("hidYYYYMMTo")
	if apstrYYYYMMTo = "" then
		apstrYYYYMMTo = Request("selYearTo") & "/" & Right("00" & Request("selMonthTo"),2)
	end if
	aplngKigyoCdFrom = Request("txtKigyoCdFrom")
	if Not(IsNumeric(aplngKigyoCdFrom)) then
		aplngKigyoCdFrom = 0
	end if
	aplngKigyoCdTo = Request("txtKigyoCdTo")
	if Not(IsNumeric(aplngKigyoCdTo)) then
		aplngKigyoCdTo = 99999999
	end if
	apstrKigyoNm = Request("txtKigyoNm")

    
    If apIntTenpoExist = 1 Then
    'M_FC管理2023_店舗単位にデータが存在する
        aplngTenpoCdFrom = Request("txtTenpoCdFrom")
        aplngTenpoCdTo = Request("txtTenpoCdTo")
        apstrTenpoNm = Request("txtTenpoNm")

        If aplngTenpoCdFrom = "" And aplngTenpoCdTo = "" And apstrTenpoNm = ""  Then
            xAllSearch = True
        End If

	    if Not(IsNumeric(aplngTenpoCdFrom)) then
		    aplngTenpoCdFrom = 1
	    end if
        If aplngTenpoCdFrom = 0 Then
            aplngTenpoCdFrom = 1
        End If
	    if Not(IsNumeric(aplngTenpoCdTo)) then
		    aplngTenpoCdTo = 9999
	    end if
    End If

	aplngSeikyuCdFrom = Request("txtSeikyuCdFrom")
	if Not(IsNumeric(aplngSeikyuCdFrom)) then
		aplngSeikyuCdFrom = 0
	end if
	aplngSeikyuCdTo = Request("txtSeikyuCdTo")
	if Not(IsNumeric(aplngSeikyuCdTo)) then
		aplngSeikyuCdTo = 999999
	end if

	if apstrPreview = "" then
		apstrPreview = Request("selPreviewYear") & "/" & Right("00" & Request("selPreviewMonth"),2) & "/" & Right("00" & Request("selPreviewDay"),2)
	end if

	'SQL文
	xSql = "INSERT INTO SVO_FC請求書再発行2023 "
	xSql = xSql & "(SESSIONID"
    xSql = xSql & " ,作成日時"
    xSql = xSql & " ,請求年月"
    xSql = xSql & " ,FCｼﾞｰ企業CD"
    xSql = xSql & " ,請求書名称"
    xSql = xSql & " ,請求書番号"
    xSql = xSql & " ,請求金額"
    xSql = xSql & " ,出力区分"
    xSql = xSql & " ,発行日"
	xSql = xSql & " ,請求書区分"

    If apIntTenpoExist = 1 Then
        xSql = xSql & " ,店舗CD"
        xSql = xSql & " ,店舗名称"
    End If

    xSql = xSql & " ,印影画像ﾌｧｲﾙﾊﾟｽ"

    xSql = xSql & " ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "' AS SESSIONID"
	xSql = xSql & ", '" & agstrSysDateTime & "' AS 作成日時"
	xSql = xSql & ", LEFT(請求締日, 7) AS 請求年月"
	xSql = xSql & ", O_FC請求書2023.[FCｵｰﾅｰ企業CD] AS [FCｼﾞｰ企業CD]"
   
    If apIntTenpoExist = 1 Then
        xSql = xSql & ", CASE 請求書情報設定使用区分"
        xSql = xSql & "   WHEN 1 THEN W_FC管理_店舗単位.店舗請求書名称 "
        xSql = xSql & "   ELSE ISNULL(W_FC管理.請求書名称, W_企業.企業名称) "
        xSql = xSql & "  END AS 請求書名称"
    Else
        xSql = xSql & ", ISNULL(W_FC管理.請求書名称, W_企業.企業名称) AS 請求書名称"
    End If

	xSql = xSql & ", 請求書番号"
	xSql = xSql & ", 今回請求金額 + 今回請求消費税額 AS 請求金額"
	if agintPhase = "9" then
		xSql = xSql & ", 1 AS 出力区分"
	else
		xSql = xSql & ", 0 AS 出力区分"
	end if
	xSql = xSql & ",'" & apstrPreview & "' AS 発行日"
    xSql = xSql & ", O_FC請求書2023.請求書区分"

    If apIntTenpoExist = 1 Then
        xSql = xSql & " ,O_FC請求書2023.店舗CD"
        xSql = xSql & " ,M_店舗.店舗名称"
    End If
    ' TODO　ここに印影画像ﾌｧｲﾙﾊﾟｽを記入する
    xSql = xSql & " ,'" & afGetsealImpressionPath & "' AS 印影画像ﾌｧｲﾙﾊﾟｽ"

	xSql = xSql & " FROM O_FC請求書2023"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業名称 FROM M_企業) W_企業"
	xSql = xSql & " ON O_FC請求書2023.[FCｵｰﾅｰ企業CD] = W_企業.企業CD"
	xSql = xSql & " LEFT JOIN (SELECT [FCｵｰﾅｰ企業CD]"
    xSql = xSql & "  ,CASE 請求書名称 WHEN '' THEN NULL ELSE 請求書名称 END AS 請求書名称"
    xSql = xSql & " FROM M_FC管理2023 WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & ") W_FC管理"
	xSql = xSql & " ON O_FC請求書2023.[FCｵｰﾅｰ企業CD] = W_FC管理.[FCｵｰﾅｰ企業CD]"
    
    If apIntTenpoExist = 1 Then
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "       企業CD"
        xSql = xSql & "     , FCｵｰﾅｰ企業CD"
        xSql = xSql & "     , 店舗CD"
        xSql = xSql & "     , 請求書名称 AS 店舗請求書名称 "
        xSql = xSql & "     , 請求書情報設定使用区分 "
        xSql = xSql & "    FROM M_FC管理2023_店舗単位"
        xSql = xSql & "    WHERE 請求書情報設定使用区分 = 1 "
        xSql = xSql & " ) W_FC管理_店舗単位 "
        xSql = xSql & " ON O_FC請求書2023.企業CD = W_FC管理_店舗単位.企業CD "
        xSql = xSql & " AND O_FC請求書2023.FCｵｰﾅｰ企業CD = W_FC管理_店舗単位.FCｵｰﾅｰ企業CD "
        xSql = xSql & " AND O_FC請求書2023.店舗CD = W_FC管理_店舗単位.店舗CD"

        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "       企業CD"
        xSql = xSql & "     , FCｵｰﾅｰ企業CD"
        xSql = xSql & "     , 店舗CD"
        xSql = xSql & "     , 店舗名称 "
        xSql = xSql & "    FROM M_店舗"
        xSql = xSql & "    WHERE 企業CD = " & Session("wk_ComCD")
        xSql = xSql & "    UNION"
        xSql = xSql & "    SELECT"
        xSql = xSql & "       FCｻﾞｰ企業CD AS 企業CD"
        xSql = xSql & "     , 企業CD AS FCｵｰﾅｰ企業CD"
        xSql = xSql & "     , 店舗CD"
        xSql = xSql & "     , 店舗名称"
        xSql = xSql & "    FROM M_店舗"
        xSql = xSql & "    WHERE FCｻﾞｰ企業CD = " & Session("wk_ComCD")
        xSql = xSql & " ) M_店舗 "
        xSql = xSql & "   ON O_FC請求書2023.企業CD = M_店舗.企業CD"
        xSql = xSql & "   AND O_FC請求書2023.FCｵｰﾅｰ企業CD = M_店舗.FCｵｰﾅｰ企業CD"
        xSql = xSql & "   AND O_FC請求書2023.店舗CD = M_店舗.店舗CD"      
    End If

	xSql = xSql & " WHERE O_FC請求書2023.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND LEFT(請求締日, 7) >= '" & apstrYYYYMMFrom & "'"
	xSql = xSql & " AND LEFT(請求締日, 7) <= '" & apstrYYYYMMTo & "'"
	xSql = xSql & " AND O_FC請求書2023.[FCｵｰﾅｰ企業CD] >= " & aplngKigyoCdFrom
	xSql = xSql & " AND O_FC請求書2023.[FCｵｰﾅｰ企業CD] <= " & aplngKigyoCdTo
	if apstrKigyoNm <> "" then
		xSql = xSql & " AND (ISNULL(W_FC管理.請求書名称,'')='' AND 企業名称 LIKE '%" & apstrKigyoNm & "%'"
		xSql = xSql & " OR ISNULL(W_FC管理.請求書名称,'')<>''"
        xSql = xSql & "     AND W_FC管理.請求書名称 LIKE '%" & apstrKigyoNm & "%'"
        If apIntTenpoExist = 1 Then
            xSql = xSql & " AND ISNULL(W_FC管理_店舗単位.請求書情報設定使用区分,'') = ''"
            xSql = xSql & " OR (ISNULL(W_FC管理_店舗単位.店舗請求書名称,'')<>'' AND W_FC管理_店舗単位.店舗請求書名称 LIKE '%" & apstrKigyoNm & "%')"
        End If
        xSql = xSql & ")"
	end if
	xSql = xSql & " AND 請求書番号 >= " & aplngSeikyuCdFrom
	xSql = xSql & " AND 請求書番号 <= " & aplngSeikyuCdTo
	if agintPhase = "9" then
		xSql = xSql & " AND 発行区分 = 0"
	else
		xSql = xSql & " AND 発行区分 = 1"
	end if

    If apIntTenpoExist = 1 Then
        If xAllSearch Then
            '店舗名称、店舗CDに検索条件が無い場合、全ての店舗CDの請求書を検索対象とする
            xSql = xSql & " AND O_FC請求書2023.店舗CD >= 0"
        Else 
            xSql = xSql & " AND O_FC請求書2023.店舗CD >= " & aplngTenpoCdFrom
        End If     
        xSql = xSql & " AND O_FC請求書2023.店舗CD <= " & aplngTenpoCdTo
        If apstrTenpoNm <> "" then
		    xSql = xSql & " AND M_店舗.店舗名称 LIKE '%" & apstrTenpoNm & "%'"
	    End If
    End If
	
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		call asDisplayMsg(1001)
		call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	end if
	
	afCreateWkData = true
	
end function


function afUpdateWkData
'************************************************************************
'*  関数名      : function afUpdateWkData()
'*  版数        : 001
'*  機能概要    : 再発行リストのワーク更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSelectList		'チェック対象リスト
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xIdx			'一時INDEX
	
	afUpdateWkData = false
	
	on error resume next
	
	xSelectList = Split(Replace(Request("chkSelect")," ",""),",")
	
	'SQL文
	xSql = "UPDATE SVO_FC請求書再発行2023 SET 出力区分=0"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrSysDateTime & "'"
	xSql = xSql & " AND 請求書番号 IN (" & Request("hidAllSelect") & ")"
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		call asDisplayMsg(1002)
		call csOutputLogTxt(err.number, "afUpdateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	end if
	
	for xIdx=0 to UBound(xSelectList)
		xSql = "UPDATE SVO_FC請求書再発行2023 SET 出力区分=1"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrSysDateTime & "'"
		xSql = xSql & " AND 請求書番号='" & xSelectList(xIdx) & "'"
		objConn.EXECUTE xSql,xRecCont
		if err<>0 then
			asHTMLComment(xSql)
			call asDisplayMsg(1002)
			call csOutputLogTxt(err.number, "afUpdateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			exit function
		end if
	next
	
	afUpdateWkData = true
	
end function


function afGetWkData
'************************************************************************
'*  関数名      : function afGetWkData()
'*  版数        : 001
'*  機能概要    : 再発行リストのワークデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql			'SQL文
Dim xPageHoukou		'ページ遷移方向
	
	afGetWkData = false
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	agRcdNumber = Request("hidRcdNumber")
	
	'SQL文
	xSql = "SELECT * FROM SVO_FC請求書再発行2023"
	xSql = xSql & " WHERE (SESSIONID = '" & Session.SessionID & "')"
	xSql = xSql & " AND (作成日時 = '" & agstrSysDateTime & "')"
    xSql = xSql & " ORDER BY FCｼﾞｰ企業CD,請求年月,請求書区分"
	
	'検索データの取得
	agSeikyushoResult = cfMkSearchTbl(xSql,xPageHoukou,CInt(agintHyoujiKensu),agRcdNumber,agSeikyushoCount,agSeikyushoTbl,False)
	select case agSeikyushoResult
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1003)
		call csOutputLogTxt(err.number, "afUpdateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2003)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'asHTMLComment(xSql)
		call asDisplayMsg(3003)
		exit function
	end select
	
	afGetWkData = true
	
end function


function afGetRequestInt(xRequestKey, xMinInt, xMaxInt)
'************************************************************************
'*  関数名      : afGetRequestInt()
'*  版数        : 001
'*  機能概要    : RequestからのInt値返却
'*  引数        : xRequestKey:キー
'*              : xMinInt:最小値
'*              : xMaxInt:最大値
'*  戻り値      : RequestのInt値
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xInt
	if IsNumeric(Request(xRequestKey)) then
		xInt = CInt(Request(xRequestKey))
		if IsNumeric(Request(xMinInt)) then
			if xInt < xMinInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		if IsNumeric(Request(xMaxInt)) then
			if xInt > xMaxInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		afGetRequestInt = xInt
	else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	end if
end function

function afGetRequestLng(xRequestKey)
	if IsNumeric(Request(xRequestKey)) then
		afGetRequestLng = CLng(Request(xRequestKey))
	else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	end if
end function

function afGetsealImpressionPath
'************************************************************************
'*  関数名      : function afGetsealImpressionPath()
'*  版数        : 001
'*  機能概要    : 再発行リストのワークデータ取得
'*  引数        : 無し
'*  戻り値      : True:ﾌｧｲﾙﾊﾟｽ、False:空文字
'*  備考        :
'*  更新履歴    : 2025/07/07 Ver 25.7.7 V2A9-1188 FC請求書への印影登録（s-1403） by 戸田
'************************************************************************
Dim fso
Dim sealPath
    Set fso = Server.CreateObject("Scripting.FileSystemObject")
    sealPath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\TMFD50\" & Session("wk_ComCD") & "\sealImpression.png"
    If fso.FileExists(sealPath) Then
    afGetsealImpressionPath = sealPath
    Else
    afGetsealImpressionPath = ""
    End If
    Set fso = Nothing
end function

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 99
		apstrMsg = "不正データです。"
	case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	case else
		if (apintMsgCd >= 1000 and apintMsgCd < 2000) then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		elseif  (apintMsgCd >= 2000 and apintMsgCd < 3000) then
			apstrMsg = "検索結果がありませんでした。"
		elseif  (apintMsgCd >= 3000 and apintMsgCd < 4000) then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		end if
	end select
	
%>
<script Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	parent.fraCommand.asEnableButtons();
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
End sub


Sub asHTMLComment(xMsg)
	Response.Write vbCRLF & "<!--" & xMsg & "-->"
End sub
%>

