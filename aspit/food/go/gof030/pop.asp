<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : pop.asp
'*  機能概要    : 項目設定ウィンドウの表示
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : 2008/07/23 Ver 8.7.23 ﾛｲﾔﾘﾃｨ計算機能追加 by 大庭
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.26  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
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
<%
'デバッグログ用
agblnDebugMode = False
'agblnDebugMode = True
agstrLogName = "gof030"
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GO_STYLESHEET %>">
<title>請求項目設定</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
Const FTABLE_WIDTH = "718px"
Const DIV_WIDTH = "708px"
Const TABLE_WIDTH = "700px"
Const DELETABLE = True
'agWorkData用のINDEX
Const IDX_SESSIONID		= 0		'SESSIONID
Const IDX_CREATEDATE	= 1		'作成日時
Const IDX_SEIKYUSHONO	= 2		'請求書番号
Const IDX_ZEEKIGYOCD	= 3		'請求先企業CD
Const IDX_ZEEKIGYONM	= 4		'請求先企業名称
Const IDX_SEIKYUNAME	= 5		'正式名称
Const IDX_KINGAKU		= 6		'請求額
Const IDX_ZEIGAKU		= 7		'消費税額
Const IDX_ZEIKOMIGAKU	= 8		'請求額合計
Const IDX_FCSIMEBI		= 9		'FC請求締日
Const IDX_GYONO			= 10	'行番号
Const IDX_TENPOKIGYOCD	= 11	'対象店舗企業CD
Const IDX_TENPOCD		= 12    '店舗CD
Const IDX_TENPONM		= 13	'店舗名称
Const IDX_SHIIRECD		= 14	'仕入先CD
Const IDX_HIDUKE		= 15	'日付
Const IDX_GOKEIKUBUN	= 16	'合計区分
Const IDX_SEIKYUKUBUN	= 17	'請求区分
Const IDX_KOUMOKU		= 18	'請求項目
Const IDX_MEISAIKINGAKU	= 19	'請求明細金額
Const IDX_MEISAIZEIGAKU	= 20	'明細消費税
Const IDX_MEISAIKUBUN	= 21	'明細区分
Const IDX_TAXRATEKUBUN	= 22	'税率区分
Const IDX_OLDRATE_FLAG	= 23	'旧税率ﾌﾗｸﾞ

'Request変数
Dim agstrSystemDate		'システム日時
Dim agintSeikyushoNo	'請求書番号
Dim agintFCZeeCd		'請求先企業CD
Dim agintKoumokuPhase	'フェイズ
Dim agstrDateSeikyuSime	'O_FC請求締日

'変数
Dim agWorkData()		'ワークテーブルデータ(OUT)
Dim agsngZeiritsuOld		'旧消費税率
Dim agsngZeiritsuNew		'新消費税率
Dim agstrDateZeiNew			'新消費税開始日
Dim agsngReducedZeiritsuOld	'旧軽減税率
Dim agsngReducedZeiritsuNew	'新軽減税率
Dim agstrDateReducedZei		'軽減税率開始日

Dim agintFcSeikyuZeiTani	'FC請求消費税単位
Dim agintFcGokeiHasuuKeta	'FC合計端数桁数
Dim agintFcGokeiHasuuKbn	'FC合計端数処理区分
Dim agintFcZeiHasuuKeta		'FC消費税端数桁数
Dim agintFcZeiHasuuKbn		'FC消費税端数処理区分
	
	Call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	agintSeikyushoNo = Request("hidSeikyushoNo")
	agstrSystemDate = Request("hidSystemDate")
	agintFCZeeCd = Request("hidFCZeeCd")
	agintKoumokuPhase = Request("hidKoumokuPhase")
    agstrDateSeikyuSime = Request("hidDateSeikyuSime")
	If agstrSystemDate = "" Then
		'システム日付
		agstrSystemDate = cfSetDatetime()
	End If
	If Err.Number <> 0 Then
		Call asDisplayMsg(Err.Number)
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．コントロールマスタ情報取得処理
	If Not(afGetMControlSetting) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．ワーク作成or更新、またはワークデータ⇒請求書テーブルへの更新
	Select Case agintKoumokuPhase
	Case "0"
		'ワーク作成
		If Not(afCreateWkData) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case "1"
		'項目挿入
		If Not(afInsertWkData) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case "2"
		'項目更新
		If Not(afUpdateWkData) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case "3"
		'項目削除
		If Not(afDeleteWkData) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case "9"
		'更新実行
		If Not(afUpdateSeikyuMeisai) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		Call cfCloseDatabase
		Call asDisplayMsg(60)
		'更新終了
		Exit Sub
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．ワーク取得
	If Not(afGetWkData) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．DB接続解除
	Call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．画面出力
	Call asMakeHTML
	
End Sub


Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.26  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************
Dim xIdx				'一時INDEX
Dim xGyoNo				'行番号
Dim xColspan			'colspan用の値
Dim xTempPopUrl			'ポップアップURL
	If DELETABLE Then
		xColspan = 6
	Else
		xColspan = 5
	End If
    If agstrDateSeikyuSime >= agstrDateReducedZei Then '軽減税率対応後は税率区分を表示
        xColspan = xColspan + 1
    End If
%>
<script Language="JavaScript">
<!--
// 請求項目詳細ウィンドウオブジェクト
var subWin2;
// 請求項目詳細ウィンドウをポップアップで開く
function afOpenSubWin(xGyoNo)
{
	afCloseSubWin();
	var url;
	var name;
	var style;
	
	url = 'pop2.asp?hidSystemDate=<% =agstrSystemDate %>';
	url = url + '&hidSeikyushoNo=<% =agintSeikyushoNo %>';
	url = url + '&hidGyoNo=' + xGyoNo;
	url = url + '&hidFCZeeCd=<% = agintFCZeeCd %>';
	url = url + '&hidFCSimebi=<% = agWorkData(IDX_FCSIMEBI,0) %>';
	url = url + '&selYear=<% =Request("selYear") %>';
	url = url + '&selMonth=<% =Request("selMonth") %>';
	url = url + '&hidDateReducedZei=<% = agstrDateReducedZei %>';
	url = url + '&hidDateSeikyuSime=<% = agstrDateSeikyuSime %>';
	
	name = 'Seikyu2Frame';
	
	style = 'width=560,height=250';
	style = style + ',toolbar=no,menubar=no,';
	style = style + ',status=no,location=no,resizable=yes';
	
	subWin2 = window.open(url, name, style);
}
// 請求項目詳細ウィンドウを閉じる
function afCloseSubWin()
{
	if (subWin2!=null) {
		if (!subWin2.closed) {
			subWin2.close();
		}
		subWin2 = null;
	}
}
function afUpdate()
{
	frmUpdate.submit();
}
<%
	If DELETABLE Then
%>
function afDelete(xGyoNo)
{
	frmDelete.hidGyoNo.value=xGyoNo;
	frmDelete.submit();
}
<%
	End If
%>
-->
</script>
<body onunload="afCloseSubWin()">
	<center>
	<table WIDTH="<% = FTABLE_WIDTH %>" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td>
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
		<colgroup ALIGN="left" BGCOLOR="<% = GO_TABLE_TITLE %>" WIDTH="90px"></colgroup>
		<colgroup ALIGN="left" BGCOLOR="<% = GO_TABLE_FIELD %>" WIDTH="230px"></colgroup>
		<colgroup ALIGN="left" BGCOLOR="<% = GO_TABLE_TITLE %>" WIDTH="120px"></colgroup>
		<colgroup ALIGN="left" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
		<tr>
			<td nowrap>
				<font color="white">請求書番号</font>
			</td>
			<td nowrap>
				<% = agWorkData(IDX_SEIKYUSHONO,0) %>
			</td>
			<td nowrap>
				<font color="white">請求先企業コード</font>
			</td>
			<td nowrap>
				<% = agWorkData(IDX_ZEEKIGYOCD,0) %>
			</td>
		</tr>
		<tr>
			<td nowrap>
				<font color="white">請求先企業名</font>
			</td>
			<td colspan="3">
				<% = agWorkData(IDX_ZEEKIGYONM,0) %>
			</td>
		</tr>
		<tr>
			<td nowrap>
				<font color="white">（請求書名）</font>
			</td>
			<td colspan="3">
				<%
					If agWorkData(IDX_SEIKYUNAME,0)="" Then
						Response.Write "&nbsp;"
					Else
						Response.Write agWorkData(IDX_SEIKYUNAME,0)
					End If
				%>
			</td>
		</tr>
		<tr>
			<td nowrap>
				<font color="white">請求額</font>
			</td>
			<td nowrap>
				<% = FormatNumber(agWorkData(IDX_KINGAKU,0),0,True,False,True) %>
			</td>
			<td nowrap>
				<font color="white">消費税額</font>
			</td>
			<td nowrap>
				<% = FormatNumber(agWorkData(IDX_ZEIGAKU,0),0,True,False,True) %>
			</td>
		</tr>
		<tr>
			<td nowrap>
				<font color="white">税込請求額</font>
			</td>
			<td colspan="3">
				<% = FormatNumber(agWorkData(IDX_ZEIKOMIGAKU,0),0,True,False,True) %>
			</td>
		</tr>
		</table>
		</td>
	</tr>
	<tr>
		<td>
			&nbsp;
		</td>
	</tr>
	<tr>
		<td>
		<div id="Layer_Top"
		 style="position:relative; width:<% = DIV_WIDTH %>; height:100%; z-index:2;top: 0px;left:0px;overflow: hidden;">
		<!-- 請求処理データ -->
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = GO_TABLE_TITLE %>">
			<td ALIGN="center" colspan="<% = xColspan %>">
				<font color="white">請求項目</font>
			</td>
		</tr>
		<tr BGCOLOR="<% = GO_TABLE_TITLE %>">
			<td ALIGN="center">
				<font color="white">請求項目</font>
			</td>
			<td ALIGN="center" WIDTH="75px">
				<font color="white">請求金額</font>
			</td>
			<td ALIGN="center" WIDTH="75px">
				<font color="white">日付</font>
			</td>
			<td ALIGN="center" WIDTH="180px">
				<font color="white">店舗名</font>
			</td>
			<td ALIGN="center" WIDTH="30px">
				<font color="white">区分</font>
			</td>
<%
    If agstrDateSeikyuSime >= agstrDateReducedZei Then '軽減税率対応後は税率区分を表示
%>
            <td ALIGN="center" WIDTH="60px">
                <font color="white">税率区分</font>
            </td>
<%
	End If
	If DELETABLE Then
%>			<td ALIGN="center" WIDTH="50px">
				<font color="white">処理</font>
			</td>
<%
	End If
%>		</tr>
		</table>
		</div>
		</td>
	</tr>
	<tr>
		<td>
		<div id="Layer_Bottom"
		 style="position:static; width:100%; height:291px; z-index:1; top:0px; left:0px;overflow: auto;">
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
<%
	For xIdx = 0 to UBound(agWorkData,2)
		If agWorkData(IDX_GOKEIKUBUN,xIdx) = "0" and agWorkData(IDX_SEIKYUKUBUN,xIdx) <> "0" Then
			'合計区分：0（明細）の項目のみ
			xGyoNo = agWorkData(IDX_GYONO,xIdx)
			xTempPopUrl = "Javascript:afOpenSubWin(" & xGyoNo & ")"
%>		<tr height="23px" BGCOLOR="<% = GO_TABLE_FIELD %>">
			<td><!--請求項目-->
				<a href="<% = xTempPopUrl %>" style="margin: auto 2px;"><% = agWorkData(IDX_KOUMOKU,xIdx) %></a>
			</td>
			<td WIDTH="75px" align="right"><!--請求金額-->
				<a href="<% = xTempPopUrl %>" style="margin: auto 2px;"><% = FormatNumber(agWorkData(IDX_MEISAIKINGAKU,xIdx),0,True,False,True) %></a>
			</td>
			<td WIDTH="75px"><!--日付-->
				<%
					If Right(agWorkData(IDX_HIDUKE,xIdx),2)="99" Then
						Response.Write Left(agWorkData(IDX_HIDUKE,xIdx),7)
					Else
						Response.Write agWorkData(IDX_HIDUKE,xIdx)
					End If
				%>
			</td>
			<td WIDTH="180px"><!--店舗名-->
				<%
					If agWorkData(IDX_TENPONM,xIdx)="" Then
						Response.Write "&nbsp;"
					Else
						Response.Write agWorkData(IDX_TENPONM,xIdx)
					End If
				%>
			</td>
			<td WIDTH="30px"><!--区分-->
                <%
                Dim xMeisaiKubunName
                Select Case CInt(agWorkData(IDX_MEISAIKUBUN,xIdx))
                Case 1
                    xMeisaiKubunName = "値引"
                Case 2
                    xMeisaiKubunName = "端数"
                Case Else
                    xMeisaiKubunName = "&nbsp;"
                End Select
                Response.Write xMeisaiKubunName
                %>
			</td>
<%
            If agstrDateSeikyuSime >= agstrDateReducedZei Then '軽減税率対応後は税率区分を表示
%>
            <td WIDTH="60px"><!--税率区分-->
                <%
                Dim xTaxRateKubunName
                If CInt(agWorkData(IDX_OLDRATE_FLAG,xIdx)) = 1 Then
                    xTaxRateKubunName = "旧税率"
                Else
                    Select Case CInt(agWorkData(IDX_TAXRATEKUBUN,xIdx))
                    Case 1
                        xTaxRateKubunName = "標準税率"
                    Case 2
                        xTaxRateKubunName = "軽減税率"
                    Case Else
                        xTaxRateKubunName = "&nbsp;"
                    End Select
                End If
                Response.Write xTaxRateKubunName
                %>
            </td>
<%          End If 
			If DELETABLE Then
%>			<td WIDTH="50px" align="center">
 				<input type="button" value="削除" onclick="afDelete(<% = xGyoNo %>);" id="btnDelete" name="btnDelete">
			</td>
<%
			End If
%>		</tr>
<%
		End If
	Next
%>		</table>
		</div>
		</td>
	</tr>
	<tr>
		<td>
			&nbsp;
		</td>
	</tr>
	<tr>
		<td align="center">
			<input type="button" value="請求項目追加" style="HEIGHT: 23px; WIDTH: 85px"
				onclick="afOpenSubWin(0);" id="btnTuika" name="btnTuika">
		</td>
	</tr>
	<tr>
		<td>
			&nbsp;
		</td>
	</tr>
	<tr>
		<td align="center">
		<table>
		<tr>
			<td width="20%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afUpdate();" id="btnUpdate" name="btnUpdate">
			</td>
			<td width="30%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="閉じる" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="window.opener.parent.fraMeisai.afCloseSubWin();" id="btnClose" name="btnClose">
			</td>
			<td width="20%">&nbsp;</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
	<form name="frmUpdate" method="post" action="pop.asp" target="SeikyuFrame" onsubmit="return false">
		<input type="hidden" name="hidSeikyushoNo" value="<% =agintSeikyushoNo %>">
		<input type="hidden" name="hidSystemDate" value="<% =agstrSystemDate %>">
		<input type="hidden" name="hidFCZeeCd" value="<% =agintFCZeeCd %>">
		<input type="hidden" name="selYear" value="<% =Request("selYear") %>">
		<input type="hidden" name="selMonth" value="<% =Request("selMonth") %>">
		<input type="hidden" name="hidKoumokuPhase" value="9">
        <input type="hidden" name="hidDateSeikyuSime" value="<%=agstrDateSeikyuSime %>">
	</form>
<%
	If DELETABLE Then
%>	<form name="frmDelete" method="post" action="pop.asp" target="SeikyuFrame" onsubmit="return false">
		<input type="hidden" name="hidSeikyushoNo" value="<% =agintSeikyushoNo %>">
		<input type="hidden" name="hidSystemDate" value="<% =agstrSystemDate %>">
		<input type="hidden" name="hidFCZeeCd" value="<% =agintFCZeeCd %>">
		<input type="hidden" name="selYear" value="<% =Request("selYear") %>">
		<input type="hidden" name="selMonth" value="<% =Request("selMonth") %>">
		<input type="hidden" name="hidKoumokuPhase" value="3">
		<input type="hidden" name="hidGyoNo">
        <input type="hidden" name="hidDateSeikyuSime" value="<%=agstrDateSeikyuSime %>">
	</form>
<%
	End If
%>
	</center>
</body>
</html>
<%
End Sub


Function afGetFCSeikyushoData(ByRef apFCSeikyushoData())
'************************************************************************
'*  関数名      : Function afGetFCSeikyushoData()
'*  機能概要    : FC請求書情報を取得
'*  引数        : ByRef apFCSeikyushoData() : FC請求書 情報格納テーブル
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetFCSeikyushoData = False
	
	'SQL文
	xSql = "SELECT O_FC請求書.FCｵｰﾅｰ企業CD,企業名称,請求書名称,今回請求金額,今回請求消費税額,今回請求額合計,M_FC管理.締日"
	xSql = xSql & ",O_FC請求書.請求締日"
	xSql = xSql & " FROM O_FC請求書"
	xSql = xSql & " LEFT JOIN M_企業 ON O_FC請求書.FCｵｰﾅｰ企業CD=M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_FC管理 ON O_FC請求書.企業CD=M_FC管理.企業CD AND O_FC請求書.FCｵｰﾅｰ企業CD=M_FC管理.FCｵｰﾅｰ企業CD"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 請求書番号=" & agintSeikyushoNo
    Call csWriteDebugLog("afGetFCSeikyushoData(pop.asp)", "【SQL】" & xSql)
	
	Select Case cfMkArraySearchData(xSql,xRecCont,apFCSeikyushoData,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1021)
		call csOutputLogTxt(err.number, "afGetFCSeikyushoData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		Call asDisplayMsg(2021)
		Exit Function
	End Select
	agintFCZeeCd = apFCSeikyushoData(0,0)
    agstrDateSeikyuSime = apFCSeikyushoData(7,0)    'O_FC請求書.請求締日
	
	afGetFCSeikyushoData = True
	
End Function


Function afGetFCMeisaiData(ByRef apFCMeisaiData(), ByRef apFCMeisaiCount)
'************************************************************************
'*  関数名      : Function afGetFCMeisaiData()
'*  版数        : 001
'*  機能概要    : FC請求書明細情報を取得
'*  引数        : ByRef apFCMeisaiData() : FC請求書 情報格納テーブル
'*              : ByRef apFCMeisaiCount  : FC請求書明細 データ件数
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql		'SQL文
	
	afGetFCMeisaiData = False
	
	'SQL文
	xSql = "SELECT 行番号,O_FC請求書明細.店舗CD,店舗名称,仕入先CD,日付,合計区分,請求区分,請求項目,請求金額,消費税,明細区分,O_FC請求書明細.対象店舗企業CD"
	xSql = xSql & " FROM O_FC請求書明細"

	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "  SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & "  WHERE 企業CD=" & Session("wk_ComCD") & " AND FCｵｰﾅｰ企業CD = " & agintFCZeeCd
	xSql = xSql & "  UNION"
	xSql = xSql & "  SELECT FCｻﾞｰ企業CD AS 企業CD,店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & "  WHERE FCｻﾞｰ企業CD=" & Session("wk_ComCD") & " AND 企業CD = " & agintFCZeeCd
	xSql = xSql & ") AS W_対象店舗"
	xSql = xSql & " ON W_対象店舗.企業CD=O_FC請求書明細.企業CD"
	xSql = xSql & " AND W_対象店舗.店舗CD = (CASE WHEN O_FC請求書明細.店舗CD > 9999 THEN 0 ELSE O_FC請求書明細.店舗CD END)"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書明細.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND O_FC請求書明細.FCｵｰﾅｰ企業CD=" & agintFCZeeCd
	xSql = xSql & " AND 請求書番号=" & agintSeikyushoNo
	
	Select Case cfMkArraySearchData(xSql,apFCMeisaiCount,apFCMeisaiData,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call csOutputLogTxt(err.number, "afGetFCMeisaiData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Call asDisplayMsg(1022)
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		apFCMeisaiCount = 0
		'asHTMLComment(xSql)
		'Call asDisplayMsg(2022)
		'Exit Function
	End Select
	
	afGetFCMeisaiData = True
	
End Function


Function afGetMControlSetting()
'************************************************************************
'*  関数名      : Function afGetMControlSetting()
'*  機能概要    : コントロールマスタ情報取得処理
'*  引数        : なし
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : Rev 19.9.26で「afGetZeiHasuuSetting()」から分離
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
Dim xTemp()		'一時テーブル
	
	afGetMControlSetting = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 旧消費税率"
	xSql = xSql & ",新消費税率"
	xSql = xSql & ",新消費税開始日"
	xSql = xSql & ",軽減税率開始日"
	xSql = xSql & ",旧軽減税率"
	xSql = xSql & ",新軽減税率"
	xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
	xSql = xSql & " WHERE ID=1"
    Call csWriteDebugLog("afGetMControlSetting(pop.asp)", "【SQL】" & xSql)
    
	Select Case cfMkArraySearchData(xSql,xRecCont,xTemp,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1023)
		call csOutputLogTxt(err.number, "afGetMControlSetting(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		Call asDisplayMsg(2023)
		Exit Function
	End Select
	agsngZeiritsuOld = ccur(xTemp(0, 0)) / 100
	agsngZeiritsuNew = ccur(xTemp(1, 0)) / 100
	agstrDateZeiNew = CStr(xTemp(2, 0))
    agsngReducedZeiritsuOld = ccur(xTemp(4, 0)) / 100   '旧軽減税率
    agsngReducedZeiritsuNew = ccur(xTemp(5, 0)) / 100   '新軽減税率
    agstrDateReducedZei = CStr(xTemp(3, 0))             '軽減税率開始日
	
	afGetMControlSetting = True
	
End Function


Function afGetZeiHasuuSetting()
'************************************************************************
'*  関数名      : Function afGetZeiHasuuSetting()
'*  機能概要    : M_FC管理より情報を取得（消費税設定・端数処理設定情報を取得）
'*  引数        : なし
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : Rev 19.9.26で「afGetMControlSetting()」を分離
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
Dim xTemp()		'一時テーブル
	
	afGetZeiHasuuSetting = False
	
	xSql = "SELECT 請求消費税単位,合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分 FROM M_FC管理"
	xSql = xSql & " WHERE 企業CD=" & Session("wk_ComCD")
	xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & agintFCZeeCd
    Call csWriteDebugLog("afGetZeiHasuuSetting(pop.asp)", "【SQL】" & xSql)
	Select Case cfMkArraySearchData(xSql,xRecCont,xTemp,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1024)
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		Call asDisplayMsg(2024)
		Exit Function
	End Select
	agintFcSeikyuZeiTani = CInt(xTemp(0, 0))
	agintFcGokeiHasuuKeta = CInt(xTemp(1, 0))
	agintFcGokeiHasuuKbn = CInt(xTemp(2, 0))
	agintFcZeiHasuuKeta = CInt(xTemp(3, 0))
	agintFcZeiHasuuKbn = CInt(xTemp(4, 0))
	
	afGetZeiHasuuSetting = True
	
End Function


Function afCreateWkData()
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  機能概要    : ワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim apFCSeikyushoData()	'FC請求書 情報格納テーブル(OUT)
Dim apFCMeisaiData()	'FC請求書明細 情報格納テーブル(OUT)
Dim apFCMeisaiCount		'FC請求書明細 データ件数
Dim xCommonSql		'SQL文
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xIdx			'一時INDEX
	
	afCreateWkData = False
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．FC請求書情報を取得
	'（請求先企業CD,請求先企業名称,正式名称,請求額,消費税額,請求額合計,FC請求締日）
	If Not(afGetFCSeikyushoData(apFCSeikyushoData)) Then
		Exit Function
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
    If agstrDateSeikyuSime >= agstrDateReducedZei Then
        '軽減税率対応後は『INSERT INTO SELECT』で一括登録
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．ワークに先頭行を格納
        xSql = ""
        xSql = xSql & "INSERT INTO [WO_FC請求書明細] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ",[請求先企業CD]"
        xSql = xSql & ",[請求先企業名称]"
        xSql = xSql & ",[正式名称]"
        xSql = xSql & ",[請求額]"
        xSql = xSql & ",[消費税額]"
        xSql = xSql & ",[請求額合計]"
        xSql = xSql & ",[FC請求締日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[対象店舗企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名称]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[日付]"
        xSql = xSql & ",[合計区分]"
        xSql = xSql & ",[請求区分]"
        xSql = xSql & ",[請求項目]"
        xSql = xSql & ",[請求明細金額]"
        xSql = xSql & ",[明細消費税]"
        xSql = xSql & ",[旧税率対象金額]"
        xSql = xSql & ",[旧税率消費税]"
        xSql = xSql & ",[標準税率対象金額]"
        xSql = xSql & ",[標準税率消費税]"
        xSql = xSql & ",[軽減税率対象金額]"
        xSql = xSql & ",[軽減税率消費税]"
        xSql = xSql & ",[非課税対象金額]"
        xSql = xSql & ",[明細区分]"
        xSql = xSql & ",[税率区分]"
        xSql = xSql & ",[旧税率ﾌﾗｸﾞ]"
        xSql = xSql & ") VALUES "
        xSql = xSql & "('" & Session.SessionID & "'"        '<SESSIONID, varchar(20),>
        xSql = xSql & ",'" & agstrSystemDate & "'"          '<作成日時, varchar(19),>
        xSql = xSql & "," & agintSeikyushoNo                '<請求書番号, numeric(6,0),>
        xSql = xSql & "," & apFCSeikyushoData(0,0)          '<請求先企業CD, numeric(8,0),>
        xSql = xSql & ",'" & apFCSeikyushoData(1,0) & "'"   '<請求先企業名称, varchar(50),>
        xSql = xSql & ",'" & apFCSeikyushoData(2,0) & "'"   '<正式名称, varchar(50),>
        xSql = xSql & "," & apFCSeikyushoData(3,0)          '<請求額, numeric(10,0),>
        xSql = xSql & "," & apFCSeikyushoData(4,0)          '<消費税額, numeric(8,0),>
        xSql = xSql & "," & apFCSeikyushoData(5,0)          '<請求額合計, numeric(10,0),>
        xSql = xSql & "," & apFCSeikyushoData(6,0)          '<FC請求締日, numeric(2,0),>
        xSql = xSql & ",0"      '<行番号, numeric(5,0),>
        xSql = xSql & ",0"      '<対象店舗企業CD, numeric(8,0),>
        xSql = xSql & ",0"      '<店舗CD, numeric(5,0),>
        xSql = xSql & ",''"     '<店舗名称, varchar(50),>
        xSql = xSql & ",0"      '<仕入先CD, numeric(8,0),>
        xSql = xSql & ",''"     '<日付, varchar(10),>
        xSql = xSql & ",9"      '<合計区分, numeric(1,0),>
        xSql = xSql & ",9"      '<請求区分, numeric(1,0),>
        xSql = xSql & ",''"     '<請求項目, varchar(50),>
        xSql = xSql & ",0"      '<請求明細金額, numeric(10,0),>
        xSql = xSql & ",0"      '<明細消費税, numeric(8,0),>
        xSql = xSql & ",0"      '<旧税率対象金額, numeric(10,0),>
        xSql = xSql & ",0"      '<旧税率消費税, numeric(10,0),>
        xSql = xSql & ",0"      '<標準税率対象金額, numeric(10,0),>
        xSql = xSql & ",0"      '<標準税率消費税, numeric(10,0),>
        xSql = xSql & ",0"      '<軽減税率対象金額, numeric(10,0),>
        xSql = xSql & ",0"      '<軽減税率消費税, numeric(10,0),>
        xSql = xSql & ",0"      '<非課税対象金額, numeric(10,0),>
        xSql = xSql & ",9"      '<明細区分, numeric(1,0),>
        xSql = xSql & ",NULL"   '<税率区分, numeric(1,0),>
        xSql = xSql & ",NULL"   '<旧税率ﾌﾗｸﾞ, numeric(1,0),>
        xSql = xSql & ")"
        Call csWriteDebugLog("afCreateWkData(pop.asp)", "【SQL】" & xSql)
        
        If Not cfExecSql(xSql) Then
            asHTMLComment(xSql)
            Call asDisplayMsg(1027)
            call csOutputLogTxt(err.number, "afCreateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
            Exit Function
        End If
        '☆☆☆　Satus表示　☆☆☆☆
        Call csSetPGSTATUS_Bar(1)
        '☆☆☆　Satus表示　☆☆☆☆
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．ワークに明細情報を格納
        xSql = ""
        xSql = xSql & "INSERT INTO [WO_FC請求書明細] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ",[請求先企業CD]"
        xSql = xSql & ",[請求先企業名称]"
        xSql = xSql & ",[正式名称]"
        xSql = xSql & ",[請求額]"
        xSql = xSql & ",[消費税額]"
        xSql = xSql & ",[請求額合計]"
        xSql = xSql & ",[FC請求締日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[対象店舗企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名称]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[日付]"
        xSql = xSql & ",[合計区分]"
        xSql = xSql & ",[請求区分]"
        xSql = xSql & ",[請求項目]"
        xSql = xSql & ",[請求明細金額]"
        xSql = xSql & ",[明細消費税]"
        xSql = xSql & ",[旧税率対象金額]"
        xSql = xSql & ",[旧税率消費税]"
        xSql = xSql & ",[標準税率対象金額]"
        xSql = xSql & ",[標準税率消費税]"
        xSql = xSql & ",[軽減税率対象金額]"
        xSql = xSql & ",[軽減税率消費税]"
        xSql = xSql & ",[非課税対象金額]"
        xSql = xSql & ",[明細区分]"
        xSql = xSql & ",[税率区分]"
        xSql = xSql & ",[旧税率ﾌﾗｸﾞ]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " 先頭行.[SESSIONID]"
        xSql = xSql & ",先頭行.[作成日時]"
        xSql = xSql & ",先頭行.[請求書番号]"
        xSql = xSql & ",先頭行.[請求先企業CD]"
        xSql = xSql & ",先頭行.[請求先企業名称]"
        xSql = xSql & ",先頭行.[正式名称]"
        xSql = xSql & ",先頭行.[請求額]"
        xSql = xSql & ",先頭行.[消費税額]"
        xSql = xSql & ",先頭行.[請求額合計]"
        xSql = xSql & ",先頭行.[FC請求締日]"
        xSql = xSql & ",[O_FC請求書明細].[行番号]"
        xSql = xSql & ",[O_FC請求書明細].[対象店舗企業CD]"
        xSql = xSql & ",[O_FC請求書明細].[店舗CD]"
        xSql = xSql & ",ISNULL(対象店舗.[店舗名称], '') AS [店舗名称]"
        xSql = xSql & ",[O_FC請求書明細].[仕入先CD]"
        xSql = xSql & ",[O_FC請求書明細].[日付]"
        xSql = xSql & ",[O_FC請求書明細].[合計区分]"
        xSql = xSql & ",[O_FC請求書明細].[請求区分]"
        xSql = xSql & ",[O_FC請求書明細].[請求項目]"
        xSql = xSql & ",[O_FC請求書明細].[請求金額] AS [請求明細金額]"
        xSql = xSql & ",[O_FC請求書明細].[消費税] AS [明細消費税]"
        xSql = xSql & ",[O_FC請求書明細].[旧税率対象金額]"
        xSql = xSql & ",[O_FC請求書明細].[旧税率消費税]"
        xSql = xSql & ",[O_FC請求書明細].[標準税率対象金額]"
        xSql = xSql & ",[O_FC請求書明細].[標準税率消費税]"
        xSql = xSql & ",[O_FC請求書明細].[軽減税率対象金額]"
        xSql = xSql & ",[O_FC請求書明細].[軽減税率消費税]"
        xSql = xSql & ",[O_FC請求書明細].[非課税対象金額]"
        xSql = xSql & ",[O_FC請求書明細].[明細区分]"
        xSql = xSql & ",[O_FC請求書明細].[税率区分]"
        xSql = xSql & ",[O_FC請求書明細].[旧税率ﾌﾗｸﾞ]"
        xSql = xSql & " FROM [WO_FC請求書明細] AS 先頭行 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [O_FC請求書明細] WITH(NOLOCK)"
        xSql = xSql & " ON [O_FC請求書明細].[企業CD] = " & Session("wk_ComCD")
        xSql = xSql & " AND [O_FC請求書明細].[FCｵｰﾅｰ企業CD] = " & agintFCZeeCd
        xSql = xSql & " AND [O_FC請求書明細].[請求書番号] = 先頭行.[請求書番号]"
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名称]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = " & Session("wk_ComCD")
        xSql = xSql & " AND [FCｵｰﾅｰ企業CD] = " & agintFCZeeCd
        xSql = xSql & " UNION"
        xSql = xSql & " SELECT"
        xSql = xSql & " [FCｻﾞｰ企業CD] AS [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名称]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [FCｻﾞｰ企業CD] = " & Session("wk_ComCD")
        xSql = xSql & " AND [企業CD] = " & agintFCZeeCd
        xSql = xSql & ") AS 対象店舗"
        xSql = xSql & " ON 対象店舗.[企業CD] = [O_FC請求書明細].[企業CD]"
        xSql = xSql & " AND 対象店舗.[店舗CD] = (CASE WHEN [O_FC請求書明細].[店舗CD] > 9999 THEN 0 ELSE [O_FC請求書明細].[店舗CD] END)"
        xSql = xSql & " WHERE 先頭行.[SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND 先頭行.[作成日時] = '" & agstrSystemDate & "'"
        xSql = xSql & " AND 先頭行.[請求書番号] = " & agintSeikyushoNo
        xSql = xSql & " AND 先頭行.[行番号] = 0"
        Call csWriteDebugLog("afCreateWkData(pop.asp)", "【SQL】" & xSql)
        
        If Not cfExecSql(xSql) Then
            asHTMLComment(xSql)
            Call asDisplayMsg(1028)
            call csOutputLogTxt(err.number, "afCreateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
            Exit Function
        End If
        '☆☆☆　Satus表示　☆☆☆☆
        Call csSetPGSTATUS_Bar(1)
        '☆☆☆　Satus表示　☆☆☆☆
    Else
        '軽減税率対応前は旧ロジックのままループで登録
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．FC請求書明細情報を取得
		'（行番号,店舗CD,店舗名称,仕入先CD,日付,合計区分,請求区分,請求項目,請求明細金額,明細消費税,明細区分）
		If Not(afGetFCMeisaiData(apFCMeisaiData, apFCMeisaiCount)) Then
			Exit Function
		End If
		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．ワークに明細情報を格納
		xCommonSql = ""
		xCommonSql = xCommonSql & "INSERT INTO [WO_FC請求書明細] "
		xCommonSql = xCommonSql & "([SESSIONID]"
		xCommonSql = xCommonSql & ",[作成日時]"
		xCommonSql = xCommonSql & ",[請求書番号]"
		xCommonSql = xCommonSql & ",[請求先企業CD]"
		xCommonSql = xCommonSql & ",[請求先企業名称]"
		xCommonSql = xCommonSql & ",[正式名称]"
		xCommonSql = xCommonSql & ",[請求額]"
		xCommonSql = xCommonSql & ",[消費税額]"
		xCommonSql = xCommonSql & ",[請求額合計]"
		xCommonSql = xCommonSql & ",[FC請求締日]"
		xCommonSql = xCommonSql & ",[行番号]"
		xCommonSql = xCommonSql & ",[対象店舗企業CD]"
		xCommonSql = xCommonSql & ",[店舗CD]"
		xCommonSql = xCommonSql & ",[店舗名称]"
		xCommonSql = xCommonSql & ",[仕入先CD]"
		xCommonSql = xCommonSql & ",[日付]"
		xCommonSql = xCommonSql & ",[合計区分]"
		xCommonSql = xCommonSql & ",[請求区分]"
		xCommonSql = xCommonSql & ",[請求項目]"
		xCommonSql = xCommonSql & ",[請求明細金額]"
		xCommonSql = xCommonSql & ",[明細消費税]"
		xCommonSql = xCommonSql & ",[明細区分]"
		xCommonSql = xCommonSql & ") VALUES "
		xCommonSql = xCommonSql & "('" & CStr(Session.SessionID) & "'"	'SESSIONID
		xCommonSql = xCommonSql & ",'" & agstrSystemDate & "'"			'作成日時
		xCommonSql = xCommonSql & "," & agintSeikyushoNo				'請求書番号
		xCommonSql = xCommonSql & "," & apFCSeikyushoData(0,0)			'請求先企業CD
		xCommonSql = xCommonSql & ",'" & apFCSeikyushoData(1,0) & "'"	'請求先企業名称
		xCommonSql = xCommonSql & ",'" & apFCSeikyushoData(2,0) & "'"	'正式名称
		xCommonSql = xCommonSql & "," & apFCSeikyushoData(3,0)			'請求額
		xCommonSql = xCommonSql & "," & apFCSeikyushoData(4,0)			'消費税額
		xCommonSql = xCommonSql & "," & apFCSeikyushoData(5,0)			'請求額合計
		xCommonSql = xCommonSql & "," & apFCSeikyushoData(6,0)			'FC請求締日
		' SQL文
		xSql = xCommonSql	'INSERT INTO WO_FC請求書明細 VALUES 後のSESSIONID～FC請求締日
		xSql = xSql & ",0"	'行番号
		xSql = xSql & ",0"	'対象店舗企業CD
		xSql = xSql & ",0"	'店舗CD
		xSql = xSql & ",''"	'店舗名称
		xSql = xSql & ",0"	'仕入先CD
		xSql = xSql & ",''"	'日付
		xSql = xSql & ",9"	'合計区分
		xSql = xSql & ",9"	'請求区分
		xSql = xSql & ",''"	'請求項目
		xSql = xSql & ",0"	'請求明細金額
		xSql = xSql & ",0"	'明細消費税
		xSql = xSql & ",9"	'明細区分
		xSql = xSql & ")"
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1025)
			call csOutputLogTxt(err.number, "afCreateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
		
		If apFCMeisaiCount > 0 Then
			For xIdx = 0 to UBound(apFCMeisaiData,2)
				' SQL文
				xSql = xCommonSql	'INSERT INTO WO_FC請求書明細 VALUES 後のSESSIONID～FC請求締日
				xSql = xSql & "," & apFCMeisaiData(0,xIdx)			'行番号
				xSql = xSql & "," & apFCMeisaiData(11,xIdx)			'対象店舗企業CD
				xSql = xSql & "," & apFCMeisaiData(1,xIdx)			'店舗CD
				xSql = xSql & ",'" & apFCMeisaiData(2,xIdx) & "'"	'店舗名称
				xSql = xSql & "," & apFCMeisaiData(3,xIdx)			'仕入先CD
				xSql = xSql & ",'" & apFCMeisaiData(4,xIdx) & "'"	'日付
				xSql = xSql & "," & apFCMeisaiData(5,xIdx)			'合計区分
				xSql = xSql & "," & apFCMeisaiData(6,xIdx)			'請求区分
				xSql = xSql & ",'" & apFCMeisaiData(7,xIdx) & "'"	'請求項目
				xSql = xSql & "," & apFCMeisaiData(8,xIdx)			'請求明細金額
				xSql = xSql & "," & apFCMeisaiData(9,xIdx)			'明細消費税
				xSql = xSql & "," & apFCMeisaiData(10,xIdx)			'明細区分
				xSql = xSql & ")"
				
				On Error Resume Next
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					Call asDisplayMsg(1025)
					call csOutputLogTxt(err.number, "afCreateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
					Exit Function
				End If
				On Error Goto 0
			Next
		End If
		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
    End If
	
	afCreateWkData = True
	
End Function


Function afInsertWkData()
'************************************************************************
'*  関数名      : Function afInsertWkData()
'*  機能概要    : ワークに項目挿入
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'************************************************************************
Dim aplngKingaku		'請求額
Dim aplngZeigaku		'消費税額
Dim aplngZeikomiGaku	'請求額合計
Dim apstrTenpoKigyoCd	'対象店舗企業CD
Dim apstrTenpoCd		'店舗CD
Dim apstrHiduke			'日付
Dim aplngMeisaiKingaku	'金額
Dim aplngMeisaiZeigaku	'消費税
Dim apintMeisaiKubun	'明細区分
Dim xCommonSql		'SQL文
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xIdx			'一時INDEX
Dim xlngGyoNo		'行番号
Dim xlngGokei		'一時値
Dim xlngOldkei		'一時値
Dim xFlgZeiRecord	'一時Flg
Dim xOldZeiRecord	'一時Flg
Dim xlngZeiGaku		'一時値
	
    If agstrDateSeikyuSime >= agstrDateReducedZei Then
        '軽減税率開始後
        afInsertWkData = afInsertWkData_AfterReduced()
        Exit Function
    End If
	
	afInsertWkData = False
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．消費税設定・端数処理設定情報を取得
	'（請求消費税単位,合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分）
	If Not(afGetZeiHasuuSetting()) Then
		Exit Function
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．挿入用の行番号を取得
	xSql = "SELECT IsNull(MAX(行番号),1)+1 FROM WO_FC請求書明細"
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	
	Select Case cfGetSearchData(xSql, xlngGyoNo, False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1030)
		call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		Call asDisplayMsg(2030)
		Exit Function
	End Select
	xlngGyoNo = CLng(xlngGyoNo)
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．ワーク取得
	If Not(afGetWkData) Then
		Exit Function
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．金額など計算
	aplngKingaku = CCur(agWorkData(IDX_KINGAKU,0))
	if Request("selTenpo") = "99999" then
		apstrTenpoKigyoCd = 0
		apstrTenpoCd = 99999
	else
		apstrTenpoKigyoCd = ccur(left(Request("selTenpo"),8))
		apstrTenpoCd = ccur(right(Request("selTenpo"),4))
	end if
	apstrHiduke = Request("selHiduke")
	aplngMeisaiKingaku = CCur(Request("txtKingaku"))
	apintMeisaiKubun = CInt(Request("rdoMeisaiKbn"))
	If agintFcSeikyuZeiTani = 0 Then	'FC請求消費税単位 ： 明細
		aplngZeigaku = CCur(agWorkData(IDX_ZEIGAKU,0))
		Call asGetGokeiShohizei(aplngMeisaiKingaku, aplngMeisaiZeigaku, apstrHiduke)
		If apintMeisaiKubun = 1 Then
			aplngKingaku = aplngKingaku - aplngMeisaiKingaku
			aplngZeigaku = aplngZeigaku - aplngMeisaiZeigaku
		Else
			aplngKingaku = aplngKingaku + aplngMeisaiKingaku
			aplngZeigaku = aplngZeigaku + aplngMeisaiZeigaku
		End If
		aplngZeikomiGaku = aplngKingaku + aplngZeigaku
	Else
		aplngMeisaiZeigaku = 0
		'FC請求消費税単位について、以下のような処理
		' xlngGokei = SUM(CCur(agWorkData(IDX_MEISAIKINGAKU,xIdx))
		'	(金額計）
		' aplngZeigaku = SUM(CCur(agWorkData(IDX_MEISAIZEIGAKU,xIdx))) ※ただし、該当消費税レコード除く
		'	(消費税レコードの消費税合計）
		' If IsExist("消費税") Then xFlgZeiRecord = True Else xFlgZeiRecord = False End If
		'	(対応する消費税レコードの存在判定）
		Call asCalculateGokeiZeikei(CStr(apstrTenpoCd), apstrHiduke, "", "", _
				xlngGokei, xlngOldkei, aplngZeigaku, xFlgZeiRecord, xOldZeiRecord, False)		

		xSql = "SELECT isnull(請求明細金額,0) from WO_FC請求書明細"
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='消費税'"
		Select Case agintFcSeikyuZeiTani
		Case 1	'FC請求消費税単位 ： 店舗/日
			xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
			xSql = xSql & " AND 日付='" & apstrHiduke & "'"
		Case 2	'FC請求消費税単位 ： 日
			xSql = xSql & " AND 日付='" & apstrHiduke & "'"
		Case 3	'FC請求消費税単位 ： 店舗/月
			xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
		Case 4	'FC請求消費税単位 ： 月
		End Select
	
		Dim xMotoKingaku 
		Select Case cfGetSearchData(xSql, xMotoKingaku, False)
		case SQL_SUCCESS
		case SQL_DATA_NONE
			xMotoKingaku = 0
		case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1051)	
			call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		end select				
		
		'請求額と金額計に加算
		If apintMeisaiKubun = 1 Then
			xlngGokei = xlngGokei - aplngMeisaiKingaku
		Else		
			xlngGokei = xlngGokei + aplngMeisaiKingaku
		End If
		'金額計、消費税の算出
		Call asGetGokeiShohizei(xlngGokei, xlngZeiGaku, apstrHiduke)
		aplngKingaku = aplngKingaku + xlngGokei-ccur(xMotoKingaku)		
		
		'金額計、消費税の算出
'		Call asGetGokeiShohizei(xlngGokei, xlngZeiGaku, apstrHiduke)
		'消費税額、請求額合計の算出
		aplngZeigaku = aplngZeigaku + xlngZeiGaku
		aplngZeikomiGaku = aplngKingaku + aplngZeigaku
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'◆◇ トランザクション開始 ◇◆
	objConn.BeginTrans
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．行追加
    xCommonSql = ""
    xCommonSql = xCommonSql & "INSERT INTO [WO_FC請求書明細] "
    xCommonSql = xCommonSql & "([SESSIONID]"
    xCommonSql = xCommonSql & ",[作成日時]"
    xCommonSql = xCommonSql & ",[請求書番号]"
    xCommonSql = xCommonSql & ",[請求先企業CD]"
    xCommonSql = xCommonSql & ",[請求先企業名称]"
    xCommonSql = xCommonSql & ",[正式名称]"
    xCommonSql = xCommonSql & ",[請求額]"
    xCommonSql = xCommonSql & ",[消費税額]"
    xCommonSql = xCommonSql & ",[請求額合計]"
    xCommonSql = xCommonSql & ",[FC請求締日]"
    xCommonSql = xCommonSql & ",[行番号]"
    xCommonSql = xCommonSql & ",[対象店舗企業CD]"
    xCommonSql = xCommonSql & ",[店舗CD]"
    xCommonSql = xCommonSql & ",[店舗名称]"
    xCommonSql = xCommonSql & ",[仕入先CD]"
    xCommonSql = xCommonSql & ",[日付]"
    xCommonSql = xCommonSql & ",[合計区分]"
    xCommonSql = xCommonSql & ",[請求区分]"
    xCommonSql = xCommonSql & ",[請求項目]"
    xCommonSql = xCommonSql & ",[請求明細金額]"
    xCommonSql = xCommonSql & ",[明細消費税]"
    xCommonSql = xCommonSql & ",[明細区分]"
    xCommonSql = xCommonSql & ") VALUES "
	xCommonSql = xCommonSql & "('" & CStr(Session.SessionID) & "'"		'SESSIONID
	xCommonSql = xCommonSql & ",'" & agstrSystemDate & "'"				'作成日時
	xCommonSql = xCommonSql & "," & agintSeikyushoNo					'請求書番号
	xCommonSql = xCommonSql & "," & agWorkData(IDX_ZEEKIGYOCD,0)		'請求先企業CD
	xCommonSql = xCommonSql & ",'" & agWorkData(IDX_ZEEKIGYONM,0) & "'"	'請求先企業名称
	xCommonSql = xCommonSql & ",'" & agWorkData(IDX_SEIKYUNAME,0) & "'"	'正式名称
	xCommonSql = xCommonSql & "," & aplngKingaku						'請求額
	xCommonSql = xCommonSql & "," & aplngZeigaku						'消費税額
	xCommonSql = xCommonSql & "," & aplngZeikomiGaku					'請求額合計
	xCommonSql = xCommonSql & "," & agWorkData(IDX_FCSIMEBI,0)			'FC請求締日
	xSql = xCommonSql
	xSql = xSql & "," & xlngGyoNo						'行番号
	xSql = xSql & "," & apstrTenpoKigyoCd				'対象店舗企業CD
	xSql = xSql & "," & apstrTenpoCd					'店舗CD
	xSql = xSql & ",'" & Request("hidTenpoNm") & "'"	'店舗名称
	xSql = xSql & ",0"									'仕入先CD
	xSql = xSql & ",'" & apstrHiduke & "'"				'日付
	xSql = xSql & ",0"									'合計区分：0（明細）
	xSql = xSql & ",1"									'請求区分：1（入力）
	xSql = xSql & ",'" & Request("txtKoumoku") & "'"	'請求項目
	xSql = xSql & "," & aplngMeisaiKingaku				'請求明細金額
	xSql = xSql & "," & aplngMeisaiZeigaku				'明細消費税
	xSql = xSql & "," & apintMeisaiKubun				'明細区分
	xSql = xSql & ")"
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1031)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	If agintFcSeikyuZeiTani <> 0 Then
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．消費税レコードの追加/更新
		If xFlgZeiRecord Then
			xSql = "UPDATE WO_FC請求書明細 SET"
			xSql = xSql & " 請求明細金額=" & xlngGokei
			xSql = xSql & ",明細消費税=" & xlngZeiGaku
			xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
			xSql = xSql & " AND 合計区分=1"
			xSql = xSql & " AND 請求区分=1"
			xSql = xSql & " AND 請求項目='消費税'"
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
				xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
				xSql = xSql & " AND 日付='" & apstrHiduke & "'"
			Case 2	'FC請求消費税単位 ： 日
				xSql = xSql & " AND 日付='" & apstrHiduke & "'"
			Case 3	'FC請求消費税単位 ： 店舗/月
				xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
			Case 4	'FC請求消費税単位 ： 月
			End Select
		Else
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
			Case 2	'FC請求消費税単位 ： 日
				apstrTenpoCd = 99999
			Case 3	'FC請求消費税単位 ： 店舗/月
				apstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			Case 4	'FC請求消費税単位 ： 月
				apstrTenpoCd = 99999
				apstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			End Select
			xlngGyoNo = xlngGyoNo + 1
			xSql = xCommonSql	'INSERT INTO WO_FC請求書明細 VALUES 後のSESSIONID～FC請求締日
			xSql = xSql & "," & xlngGyoNo						'行番号
			xSql = xSql & "," & apstrTenpoKigyoCd				'対象店舗企業CD
			xSql = xSql & "," & apstrTenpoCd					'店舗CD
			xSql = xSql & ",''"									'店舗名称
			xSql = xSql & ",0"									'仕入先CD
			xSql = xSql & ",'" & apstrHiduke & "'"				'日付
			xSql = xSql & ",1"									'合計区分：1（合計）
			xSql = xSql & ",1"									'請求区分：1（入力）
			xSql = xSql & ",'消費税'"							'請求項目
			xSql = xSql & "," & xlngGokei						'請求明細金額
			xSql = xSql & "," & xlngZeiGaku						'明細消費税
			xSql = xSql & ",0"									'明細区分
			xSql = xSql & ")"
		End If
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1032)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆


	Dim xRoyZei 
	If agintFcSeikyuZeiTani <> 0 Then	'FC請求消費税単位 ： 明細でないとき
		xSql ="SELECT isnull(明細消費税,0) FROM WO_FC請求書明細 "
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【ロイヤリティ合計】'"
 
		Select Case cfGetSearchData(xSql, xRoyZei, False)
		case SQL_DATA_NONE
			xRoyZei = 0
		case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1054)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function	
		end select
	else
		xRoyZei = 0
	end if
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．ヘッダ項目更新
	xSql = "UPDATE WO_FC請求書明細 SET"
	xSql = xSql & " 請求額=" & aplngKingaku
	xSql = xSql & ",消費税額=" & aplngZeigaku + cint(xRoyZei)
	xSql = xSql & ",請求額合計=" & aplngZeikomiGaku
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1033)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（1.【その他請求額合計】）
	If apintMeisaiKubun <> 1 Then
		xSql = "UPDATE WO_FC請求書明細 SET"
		xSql = xSql & " 請求明細金額=請求明細金額+" & aplngMeisaiKingaku
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【その他請求額合計】'"
		
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1034)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（2.【値引合計】）
	If apintMeisaiKubun = 1 Then
		xSql = "UPDATE WO_FC請求書明細 SET"
		xSql = xSql & " 請求明細金額=請求明細金額+" & aplngMeisaiKingaku
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【値引合計】'"
		
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1035)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（3.【御請求合計】）
	xSql = "UPDATE WO_FC請求書明細 SET"
	xSql = xSql & " 請求明細金額=" & aplngKingaku
	xSql = xSql & ",明細消費税=" & aplngZeigaku + ccur(xRoyZei)
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	xSql = xSql & " AND 合計区分=1"
	xSql = xSql & " AND 請求区分=1"
	xSql = xSql & " AND 請求項目='【御請求合計】'"
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1036)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afInsertWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'◆◇ トランザクションコミット ◇◆
	objConn.CommitTrans
	
	afInsertWkData = True
	
End Function


Function afUpdateWkData()
'************************************************************************
'*  関数名      : Function afUpdateWkData()
'*  機能概要    : ワークの既存項目更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'************************************************************************
Dim aplngKingaku		'請求額
Dim aplngZeigaku		'消費税額
Dim aplngZeikomiGaku	'請求額合計
Dim apstrTenpoKigyoCd	'対象店舗企業CD
Dim apstrTenpoCd		'店舗CD
Dim apstrHiduke			'日付
Dim aplngMeisaiKingaku	'金額
Dim aplngMeisaiZeigaku	'消費税
Dim apintMeisaiKubun	'明細区分
Dim xOldstrTenpoKigyoCd		'対象店舗企業CD
Dim xOldstrTenpoCd			'旧店舗CD
Dim xOldstrHiduke			'旧日付
Dim xOldlngMeisaiKingaku	'旧金額
Dim xOldlngMeisaiZeigaku	'旧消費税
Dim xOldintMeisaiKubun		'旧明細区分
Dim xCommonSql		'SQL文
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xIdx			'一時INDEX
Dim xlngGyoNo		'行番号
Dim xlngGokei		'一時値
Dim xlngOldkei		'一時値
Dim xFlgZeiRecord	'一時Flg
Dim xOldZeiRecord	'一時Flg
Dim xFlgEqual		'一時値
Dim xlngZeiGaku		'一時値
Dim xlngOldZeiGaku	'一時値
	
    If agstrDateSeikyuSime >= agstrDateReducedZei Then
        '軽減税率開始後
        afUpdateWkData = afUpdateWkData_AfterReduced()
        Exit Function
    End If
	
	afUpdateWkData = False
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．消費税設定・端数処理設定情報を取得
	'（請求消費税単位,合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分）
	If Not(afGetZeiHasuuSetting()) Then
		Exit Function
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．ワーク取得
	If Not(afGetWkData) Then
		Exit Function
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．更新前データ取得
	xlngGyoNo = CLng(Request("hidGyoNo"))
	For xIdx = 0 to UBound(agWorkData,2)
		If CLng(agWorkData(IDX_GYONO,xIdx)) = xlngGyoNo Then
			xOldstrTenpoKigyoCd = agWorkData(IDX_TENPOKIGYOCD,xIdx)
			xOldstrTenpoCd = agWorkData(IDX_TENPOCD,xIdx)
			xOldstrHiduke = agWorkData(IDX_HIDUKE,xIdx)
			xOldlngMeisaiKingaku = CCur(agWorkData(IDX_MEISAIKINGAKU,xIdx))
			xOldlngMeisaiZeigaku = CCur(agWorkData(IDX_MEISAIZEIGAKU,xIdx))
			xOldintMeisaiKubun = CInt(agWorkData(IDX_MEISAIKUBUN,xIdx))
			Exit For
		End If
	Next
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．金額など計算
	aplngKingaku = CCur(agWorkData(IDX_KINGAKU,0))
	if Request("selTenpo") = "99999" then
		apstrTenpoKigyoCd = 0
		apstrTenpoCd = 99999
	else
		apstrTenpoKigyoCd = ccur(left(Request("selTenpo"),8))
		apstrTenpoCd = ccur(right(Request("selTenpo"),4))
	end if
	apstrHiduke = Request("selHiduke")
	aplngMeisaiKingaku = CCur(Request("txtKingaku"))
	apintMeisaiKubun = CInt(Request("rdoMeisaiKbn"))
	If agintFcSeikyuZeiTani = 0 Then	'FC請求消費税単位 ： 明細
		aplngZeigaku = CCur(agWorkData(IDX_ZEIGAKU,0))
		If xOldintMeisaiKubun = 1 Then
			aplngKingaku = aplngKingaku + xOldlngMeisaiKingaku
			aplngZeigaku = aplngZeigaku + xOldlngMeisaiZeigaku
		Else
			aplngKingaku = aplngKingaku - xOldlngMeisaiKingaku
			aplngZeigaku = aplngZeigaku - xOldlngMeisaiZeigaku
		End If
		Call asGetGokeiShohizei(aplngMeisaiKingaku, aplngMeisaiZeigaku, apstrHiduke)
		If apintMeisaiKubun = 1 Then
			aplngKingaku = aplngKingaku - aplngMeisaiKingaku
			aplngZeigaku = aplngZeigaku - aplngMeisaiZeigaku
		Else
			aplngKingaku = aplngKingaku + aplngMeisaiKingaku
			aplngZeigaku = aplngZeigaku + aplngMeisaiZeigaku
		End If
		aplngZeikomiGaku = aplngKingaku + aplngZeigaku
	Else
		aplngMeisaiZeigaku = 0
		'FC請求消費税単位について、以下のような処理
		' xlngGokei = SUM(CCur(agWorkData(IDX_MEISAIKINGAKU,xIdx))
		' xlngOldkei = SUM(CCur(agWorkData(IDX_MEISAIKINGAKU,xIdx))
		'	(金額計）
		' aplngZeigaku = SUM(CCur(agWorkData(IDX_MEISAIZEIGAKU,xIdx))) ※ただし、該当消費税レコード除く
		'	(消費税レコードの消費税合計）
		' If IsExist("消費税") Then xFlgZeiRecord = True Else xFlgZeiRecord = False End If
		'	(対応する消費税レコードの存在判定）
		' If IsExist("旧消費税") Then xOldZeiRecord = True Else xOldZeiRecord = False End If
		'	(対応する旧消費税レコードの存在判定）
		' If oldZeiHasseiKubun = newZeiHasseiKubun Then xFlgEqual = True Else xFlgEqual = False End If
		'	(更新前後での消費税発生単位が同一か否か）
		Call asCalculateGokeiZeikei(CStr(apstrTenpoCd), apstrHiduke, CStr(xOldstrTenpoCd), xOldstrHiduke, _
				xlngGokei, xlngOldkei, aplngZeigaku, xFlgZeiRecord, xOldZeiRecord, xFlgEqual)

		xSql = "SELECT isnull(請求明細金額,0) from WO_FC請求書明細"
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='消費税'"
		Select Case agintFcSeikyuZeiTani
		Case 1	'FC請求消費税単位 ： 店舗/日
			xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
			xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
		Case 2	'FC請求消費税単位 ： 日
			xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
		Case 3	'FC請求消費税単位 ： 店舗/月
			xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
		Case 4	'FC請求消費税単位 ： 月
		End Select
	
		Dim xMotoKingaku 
		Select Case cfGetSearchData(xSql, xMotoKingaku, False)
		case SQL_SUCCESS
		case SQL_DATA_NONE
			xMotoKingaku = 0
		case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1051)	
			call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		end select		
		
		'請求額と金額計に加算
		If xFlgEqual Then			
			If apintMeisaiKubun = 1 Then
				xlngGokei = xlngGokei + xOldlngMeisaiKingaku - aplngMeisaiKingaku
			Else
				xlngGokei = xlngGokei - xOldlngMeisaiKingaku + aplngMeisaiKingaku
			End If
			Call asGetGokeiShohizei(xlngGokei, xlngZeiGaku, apstrHiduke)
'			aplngKingaku = aplngKingaku + ccur(xMotoKingaku) - xlngGokei			
			aplngKingaku = aplngKingaku + xlngGokei-ccur(xMotoKingaku)		
		Else
			'変更後の単位のもともとの合計金額取得
			xSql = "SELECT isnull(請求明細金額,0) from WO_FC請求書明細"
			xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
			xSql = xSql & " AND 合計区分=1"
			xSql = xSql & " AND 請求区分=1"
			xSql = xSql & " AND 請求項目='消費税'"
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
				xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
				xSql = xSql & " AND 日付='" & apstrHiduke & "'"
			Case 2	'FC請求消費税単位 ： 日
				xSql = xSql & " AND 日付='" & apstrHiduke & "'"
			Case 3	'FC請求消費税単位 ： 店舗/月
				xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
			Case 4	'FC請求消費税単位 ： 月
			End Select
	
			Dim xMotoKingakuNew
			Select Case cfGetSearchData(xSql, xMotoKingakuNew, False)
			case SQL_SUCCESS
			case SQL_DATA_NONE
				xMotoKingakuNew = 0
			case SQL_NG
				asHTMLComment(xSql)
				Call asDisplayMsg(1051)	
				call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
				Exit Function
			end select	

			If xOldintMeisaiKubun = 1 Then
				xlngOldkei = xlngOldkei + xOldlngMeisaiKingaku
			Else
				xlngOldkei = xlngOldkei - xOldlngMeisaiKingaku
			End If
			Call asGetGokeiShohizei(xlngOldkei, xlngOldZeiGaku, xOldstrHiduke)
			aplngKingaku = aplngKingaku - ccur(xMotoKingaku) + xlngOldkei			
			If apintMeisaiKubun = 1 Then
				xlngGokei = xlngGokei - aplngMeisaiKingaku
			Else
				xlngGokei = xlngGokei + aplngMeisaiKingaku
			End If
			Call asGetGokeiShohizei(xlngGokei, xlngZeiGaku, apstrHiduke)
			aplngKingaku = aplngKingaku + xlngGokei - ccur(xMotoKingakuNew)
		End If
		'金額計、消費税の算出
'		If Not(xFlgEqual) Then
'			Call asGetGokeiShohizei(xlngOldkei, xlngOldZeiGaku, xOldstrHiduke)
'		End If
		'Call asGetGokeiShohizei(xlngGokei, xlngZeiGaku, apstrHiduke)
		'消費税額、請求額合計の算出
		If xFlgEqual Then
			aplngZeigaku = aplngZeigaku + xlngZeiGaku
		Else
			aplngZeigaku = aplngZeigaku + xlngOldZeiGaku + xlngZeiGaku
		End If
		aplngZeikomiGaku = aplngKingaku + aplngZeigaku
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'◆◇ トランザクション開始 ◇◆
	objConn.BeginTrans
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．行更新
	xSql = "UPDATE WO_FC請求書明細 SET"
	xSql = xSql & " 請求項目='" & Request("txtKoumoku") & "'"
	xSql = xSql & ",日付='" & apstrHiduke & "'"
	xSql = xSql & ",対象店舗企業CD=" & apstrTenpoKigyoCd
	xSql = xSql & ",店舗CD=" & apstrTenpoCd
	xSql = xSql & ",店舗名称='" & Request("hidTenpoNm") & "'"
	xSql = xSql & ",請求明細金額=" & aplngMeisaiKingaku
	xSql = xSql & ",明細消費税=" & aplngMeisaiZeigaku
	xSql = xSql & ",明細区分=" & apintMeisaiKubun
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	xSql = xSql & " AND 行番号=" & xlngGyoNo
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1041)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	If agintFcSeikyuZeiTani <> 0 Then
        xCommonSql = ""
        xCommonSql = xCommonSql & "INSERT INTO [WO_FC請求書明細] "
        xCommonSql = xCommonSql & "([SESSIONID]"
        xCommonSql = xCommonSql & ",[作成日時]"
        xCommonSql = xCommonSql & ",[請求書番号]"
        xCommonSql = xCommonSql & ",[請求先企業CD]"
        xCommonSql = xCommonSql & ",[請求先企業名称]"
        xCommonSql = xCommonSql & ",[正式名称]"
        xCommonSql = xCommonSql & ",[請求額]"
        xCommonSql = xCommonSql & ",[消費税額]"
        xCommonSql = xCommonSql & ",[請求額合計]"
        xCommonSql = xCommonSql & ",[FC請求締日]"
        xCommonSql = xCommonSql & ",[行番号]"
        xCommonSql = xCommonSql & ",[対象店舗企業CD]"
        xCommonSql = xCommonSql & ",[店舗CD]"
        xCommonSql = xCommonSql & ",[店舗名称]"
        xCommonSql = xCommonSql & ",[仕入先CD]"
        xCommonSql = xCommonSql & ",[日付]"
        xCommonSql = xCommonSql & ",[合計区分]"
        xCommonSql = xCommonSql & ",[請求区分]"
        xCommonSql = xCommonSql & ",[請求項目]"
        xCommonSql = xCommonSql & ",[請求明細金額]"
        xCommonSql = xCommonSql & ",[明細消費税]"
        xCommonSql = xCommonSql & ",[明細区分]"
        xCommonSql = xCommonSql & ") VALUES "
		xCommonSql = xCommonSql & "('" & CStr(Session.SessionID) & "'"		'SESSIONID
		xCommonSql = xCommonSql & ",'" & agstrSystemDate & "'"				'作成日時
		xCommonSql = xCommonSql & "," & agintSeikyushoNo					'請求書番号
		xCommonSql = xCommonSql & "," & agWorkData(IDX_ZEEKIGYOCD,0)		'請求先企業CD
		xCommonSql = xCommonSql & ",'" & agWorkData(IDX_ZEEKIGYONM,0) & "'"	'請求先企業名称
		xCommonSql = xCommonSql & ",'" & agWorkData(IDX_SEIKYUNAME,0) & "'"	'正式名称
		xCommonSql = xCommonSql & "," & aplngKingaku						'請求額
		xCommonSql = xCommonSql & "," & aplngZeigaku						'消費税額
		xCommonSql = xCommonSql & "," & aplngZeikomiGaku					'請求額合計
		xCommonSql = xCommonSql & "," & agWorkData(IDX_FCSIMEBI,0)			'FC請求締日
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．消費税レコードの追加/更新（更新後の店/日付）
		If xFlgZeiRecord Then
			xSql = "UPDATE WO_FC請求書明細 SET"
			xSql = xSql & " 請求明細金額=" & xlngGokei
			xSql = xSql & ",明細消費税=" & xlngZeiGaku
			xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
			xSql = xSql & " AND 合計区分=1"
			xSql = xSql & " AND 請求区分=1"
			xSql = xSql & " AND 請求項目='消費税'"
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
				xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
				xSql = xSql & " AND 日付='" & apstrHiduke & "'"
			Case 2	'FC請求消費税単位 ： 日
				xSql = xSql & " AND 日付='" & apstrHiduke & "'"
			Case 3	'FC請求消費税単位 ： 店舗/月
				xSql = xSql & " AND 店舗CD='" & apstrTenpoCd & "'"
			Case 4	'FC請求消費税単位 ： 月
			End Select
		Else
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
			Case 2	'FC請求消費税単位 ： 日
				apstrTenpoCd = 99999
			Case 3	'FC請求消費税単位 ： 店舗/月
				apstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			Case 4	'FC請求消費税単位 ： 月
				apstrTenpoCd = 99999
				apstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			End Select
			'xlngGyoNo = xlngGyoNo + 1
			
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．挿入用の行番号を取得
			xSql = "SELECT IsNull(MAX(行番号),1)+1 FROM WO_FC請求書明細"
			xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	
			Select Case cfGetSearchData(xSql, xlngGyoNo, False)
			Case SQL_NG
			'エラー時の処理
				asHTMLComment(xSql)
				Call asDisplayMsg(1030)
				call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
				Exit Function
			Case SQL_DATA_NONE
			'データ無し処理
				'asHTMLComment(xSql)
				Call asDisplayMsg(2030)
				Exit Function
			End Select
			xlngGyoNo = CLng(xlngGyoNo)
			
			xSql = xCommonSql	'INSERT INTO WO_FC請求書明細 VALUES 後のSESSIONID～FC請求締日
			xSql = xSql & "," & xlngGyoNo						'行番号
			xSql = xSql & "," & apstrTenpoKigyoCd				'対象店舗企業CD
			xSql = xSql & "," & apstrTenpoCd					'店舗CD
			xSql = xSql & ",''"									'店舗名称
			xSql = xSql & ",0"									'仕入先CD
			xSql = xSql & ",'" & apstrHiduke & "'"				'日付
			xSql = xSql & ",1"									'合計区分：1（合計）
			xSql = xSql & ",1"									'請求区分：1（入力）
			xSql = xSql & ",'消費税'"							'請求項目
			xSql = xSql & "," & xlngGokei						'請求明細金額
			xSql = xSql & "," & xlngZeiGaku						'明細消費税
			xSql = xSql & ",0"									'明細区分
			xSql = xSql & ")"
		End If
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1042)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	If agintFcSeikyuZeiTani <> 0 AND Not(xFlgEqual) Then
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．消費税レコードの追加/更新（更新前の店/日付）
		If xOldZeiRecord Then
			xSql = "UPDATE WO_FC請求書明細 SET"
			xSql = xSql & " 請求明細金額=" & xlngOldkei
			xSql = xSql & ",明細消費税=" & xlngOldZeiGaku
			xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
			xSql = xSql & " AND 合計区分=1"
			xSql = xSql & " AND 請求区分=1"
			xSql = xSql & " AND 請求項目='消費税'"
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
				xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
				xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
			Case 2	'FC請求消費税単位 ： 日
				xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
			Case 3	'FC請求消費税単位 ： 店舗/月
				xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
			Case 4	'FC請求消費税単位 ： 月
			End Select
		Else
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
			Case 2	'FC請求消費税単位 ： 日
				xOldstrTenpoCd = 99999
			Case 3	'FC請求消費税単位 ： 店舗/月
				xOldstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			Case 4	'FC請求消費税単位 ： 月
				xOldstrTenpoCd = 99999
				xOldstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			End Select
			xlngGyoNo = xlngGyoNo + 1
			xSql = xCommonSql	'INSERT INTO WO_FC請求書明細 VALUES 後のSESSIONID～FC請求締日
			xSql = xSql & "," & xlngGyoNo						'行番号
			xSql = xSql & "," & xOldstrTenpoKigyoCd				'対象店舗企業CD
			xSql = xSql & "," & xOldstrTenpoCd					'店舗CD
			xSql = xSql & ",''"									'店舗名称
			xSql = xSql & ",0"									'仕入先CD
			xSql = xSql & ",'" & xOldstrHiduke & "'"			'日付
			xSql = xSql & ",1"									'合計区分：1（合計）
			xSql = xSql & ",1"									'請求区分：1（入力）
			xSql = xSql & ",'消費税'"							'請求項目
			xSql = xSql & "," & xlngOldkei						'請求明細金額
			xSql = xSql & "," & xlngOldZeiGaku					'明細消費税
			xSql = xSql & ",0"									'明細区分
			xSql = xSql & ")"
		End If
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1042)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	Dim xRoyZei 
	If agintFcSeikyuZeiTani <> 0 Then	'FC請求消費税単位 ： 明細でないとき

		xSql ="SELECT isnull(明細消費税,0) FROM WO_FC請求書明細 "
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【ロイヤリティ合計】'"
		 
		Select Case cfGetSearchData(xSql, xRoyZei, False)
		case SQL_DATA_NONE
			xRoyZei = 0
		case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1054)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function	
		end select
	else
		xRoyZei = 0
	end if	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．ヘッダ項目更新
	xSql = "UPDATE WO_FC請求書明細 SET"
	xSql = xSql & " 請求額=" & aplngKingaku
	xSql = xSql & ",消費税額=" & aplngZeigaku + ccur(xRoyZei)
	xSql = xSql & ",請求額合計=" & aplngZeikomiGaku
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1043)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（1.【その他請求額合計】）
	If apintMeisaiKubun <> 1 or xOldintMeisaiKubun <> 1 Then
		xSql = "UPDATE WO_FC請求書明細 SET"
		xSql = xSql & " 請求明細金額=請求明細金額"
		If apintMeisaiKubun <> 1 Then
			xSql = xSql & "+" & aplngMeisaiKingaku
		End If
		If xOldintMeisaiKubun <> 1 Then
			xSql = xSql & "-(" & xOldlngMeisaiKingaku & ")"
		End If
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【その他請求額合計】'"
		
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1044)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（2.【値引合計】）
	If apintMeisaiKubun = 1 or xOldintMeisaiKubun = 1 Then
		xSql = "UPDATE WO_FC請求書明細 SET"
		xSql = xSql & " 請求明細金額=請求明細金額"
		If apintMeisaiKubun = 1 Then
			xSql = xSql & "+" & aplngMeisaiKingaku
		End If
		If xOldintMeisaiKubun = 1 Then
			'xSql = xSql & "-" & xOldlngMeisaiKingaku
			xSql = xSql & "-(" & xOldlngMeisaiKingaku & ")"
		End If
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【値引合計】'"
		
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1045)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（3.【御請求合計】）
	xSql = "UPDATE WO_FC請求書明細 SET"
	xSql = xSql & " 請求明細金額=" & aplngKingaku
	xSql = xSql & ",明細消費税=" & aplngZeigaku + ccur(xRoyZei)
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	xSql = xSql & " AND 合計区分=1"
	xSql = xSql & " AND 請求区分=1"
	xSql = xSql & " AND 請求項目='【御請求合計】'"
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1046)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afUpdateWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'◆◇ トランザクションコミット ◇◆
	objConn.CommitTrans
	
	afUpdateWkData = True
	
End Function


Function afDeleteWkData()
'************************************************************************
'*  関数名      : Function afDeleteWkData()
'*  機能概要    : ワークの既存項目削除
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'************************************************************************
Dim aplngKingaku		'請求額
Dim aplngZeigaku		'消費税額
Dim aplngZeikomiGaku	'請求額合計
Dim xOldstrTenpoKigyoCd		'旧対象店舗企業CD
Dim xOldstrTenpoCd			'旧店舗CD
Dim xOldstrHiduke			'旧日付
Dim xOldlngMeisaiKingaku	'旧金額
Dim xOldlngMeisaiZeigaku	'旧消費税
Dim xOldintMeisaiKubun		'旧明細区分
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xIdx			'一時INDEX
Dim xlngGyoNo		'行番号
Dim xlngGokei		'一時値
Dim xlngOldkei		'一時値
Dim xFlgZeiRecord	'一時Flg
Dim xOldZeiRecord	'一時Flg
Dim xlngOldZeiGaku	'一時値
	
    If agstrDateSeikyuSime >= agstrDateReducedZei Then
        '軽減税率開始後
        afDeleteWkData = afDeleteWkData_AfterReduced()
        Exit Function
    End If
	
	afDeleteWkData = False
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．消費税設定・端数処理設定情報を取得
	'（請求消費税単位,合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分）
	If Not(afGetZeiHasuuSetting()) Then
		Exit Function
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．ワーク取得
	If Not(afGetWkData) Then
		Exit Function
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．更新前データ取得
	xlngGyoNo = CLng(Request("hidGyoNo"))
	For xIdx = 0 to UBound(agWorkData,2)
		If CLng(agWorkData(IDX_GYONO,xIdx)) = xlngGyoNo Then
			xOldstrTenpoKigyoCd = agWorkData(IDX_TENPOKIGYOCD,xIdx)
			xOldstrTenpoCd = agWorkData(IDX_TENPOCD,xIdx)
			xOldstrHiduke = agWorkData(IDX_HIDUKE,xIdx)
			xOldlngMeisaiKingaku = CCur(agWorkData(IDX_MEISAIKINGAKU,xIdx))
			xOldlngMeisaiZeigaku = CCur(agWorkData(IDX_MEISAIZEIGAKU,xIdx))
			xOldintMeisaiKubun = CInt(agWorkData(IDX_MEISAIKUBUN,xIdx))
			Exit For
		End If
	Next
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．金額など計算
	aplngKingaku = CCur(agWorkData(IDX_KINGAKU,0))
	If agintFcSeikyuZeiTani = 0 Then	'FC請求消費税単位 ： 明細
		aplngZeigaku = CCur(agWorkData(IDX_ZEIGAKU,0))
		If xOldintMeisaiKubun = 1 Then
			aplngKingaku = aplngKingaku + xOldlngMeisaiKingaku
			aplngZeigaku = aplngZeigaku + xOldlngMeisaiZeigaku
		Else
			aplngKingaku = aplngKingaku - xOldlngMeisaiKingaku
			aplngZeigaku = aplngZeigaku - xOldlngMeisaiZeigaku
		End If
		aplngZeikomiGaku = aplngKingaku + aplngZeigaku
	Else
		'FC請求消費税単位について、以下のような処理
		' xlngOldkei = SUM(CCur(agWorkData(IDX_MEISAIKINGAKU,xIdx))
		'	(金額計）
		' aplngZeigaku = SUM(CCur(agWorkData(IDX_MEISAIZEIGAKU,xIdx))) ※ただし、該当消費税レコード除く
		'	(消費税レコードの消費税合計）
		' If IsExist("旧消費税") Then xOldZeiRecord = True Else xOldZeiRecord = False End If
		'	(対応する旧消費税レコードの存在判定）
		Call asCalculateGokeiZeikei("", "", CStr(xOldstrTenpoCd), xOldstrHiduke, _
				xlngGokei, xlngOldkei, aplngZeigaku, xFlgZeiRecord, xOldZeiRecord, False)
		
		xSql = "SELECT isnull(請求明細金額,0) from WO_FC請求書明細"
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='消費税'"
		Select Case agintFcSeikyuZeiTani
		Case 1	'FC請求消費税単位 ： 店舗/日
			xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
			xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
		Case 2	'FC請求消費税単位 ： 日
			xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
		Case 3	'FC請求消費税単位 ： 店舗/月
			xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
		Case 4	'FC請求消費税単位 ： 月
		End Select

		Dim xMotoKingaku  
		Select Case cfGetSearchData(xSql, xMotoKingaku, False)
		case SQL_SUCCESS
		case SQL_DATA_NONE
			xMotoKingaku = 0
		case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1051)	
			call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		end select

		'請求額と金額計に加算
		If xOldintMeisaiKubun = 1 Then
			xlngOldkei = xlngOldkei + xOldlngMeisaiKingaku
		Else
			xlngOldkei = xlngOldkei - xOldlngMeisaiKingaku
		End If
		
		'金額計、消費税の算出
		Call asGetGokeiShohizei(xlngOldkei, xlngOldZeiGaku, xOldstrHiduke)
		aplngKingaku = aplngKingaku - (ccur(xMotoKingaku) - xlngOldkei)
		
		'消費税額、請求額合計の算出
		aplngZeigaku = aplngZeigaku + xlngOldZeiGaku
		aplngZeikomiGaku = aplngKingaku + aplngZeigaku
	End If
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'◆◇ トランザクション開始 ◇◆
	objConn.BeginTrans
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．行削除
	xSql = "DELETE WO_FC請求書明細 WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	xSql = xSql & " AND 行番号=" & xlngGyoNo
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1051)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	If agintFcSeikyuZeiTani <> 0 Then
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．消費税レコードの更新
		If xOldZeiRecord Then
			xSql = "UPDATE WO_FC請求書明細 SET"
			xSql = xSql & " 請求明細金額=" & xlngOldkei
			xSql = xSql & ",明細消費税=" & xlngOldZeiGaku
			xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
			xSql = xSql & " AND 合計区分=1"
			xSql = xSql & " AND 請求区分=1"
			xSql = xSql & " AND 請求項目='消費税'"
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
				xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
				xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
			Case 2	'FC請求消費税単位 ： 日
				xSql = xSql & " AND 日付='" & xOldstrHiduke & "'"
			Case 3	'FC請求消費税単位 ： 店舗/月
				xSql = xSql & " AND 店舗CD='" & xOldstrTenpoCd & "'"
			Case 4	'FC請求消費税単位 ： 月
			End Select
		Else
			Select Case agintFcSeikyuZeiTani
			Case 1	'FC請求消費税単位 ： 店舗/日
			Case 2	'FC請求消費税単位 ： 日
				xOldstrTenpoCd = 99999
			Case 3	'FC請求消費税単位 ： 店舗/月
				xOldstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			Case 4	'FC請求消費税単位 ： 月
				xOldstrTenpoCd = 99999
				xOldstrHiduke = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
			End Select
			xlngGyoNo = xlngGyoNo + 1
            xSql = ""
            xSql = xSql & "INSERT INTO [WO_FC請求書明細] "
            xSql = xSql & "([SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[請求書番号]"
            xSql = xSql & ",[請求先企業CD]"
            xSql = xSql & ",[請求先企業名称]"
            xSql = xSql & ",[正式名称]"
            xSql = xSql & ",[請求額]"
            xSql = xSql & ",[消費税額]"
            xSql = xSql & ",[請求額合計]"
            xSql = xSql & ",[FC請求締日]"
            xSql = xSql & ",[行番号]"
            xSql = xSql & ",[対象店舗企業CD]"
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[店舗名称]"
            xSql = xSql & ",[仕入先CD]"
            xSql = xSql & ",[日付]"
            xSql = xSql & ",[合計区分]"
            xSql = xSql & ",[請求区分]"
            xSql = xSql & ",[請求項目]"
            xSql = xSql & ",[請求明細金額]"
            xSql = xSql & ",[明細消費税]"
            xSql = xSql & ",[明細区分]"
            xSql = xSql & ") VALUES "
			xSql = xSql & "('" & CStr(Session.SessionID) & "'"		'SESSIONID
			xSql = xSql & ",'" & agstrSystemDate & "'"				'作成日時
			xSql = xSql & "," & agintSeikyushoNo					'請求書番号
			xSql = xSql & "," & agWorkData(IDX_ZEEKIGYOCD,0)		'請求先企業CD
			xSql = xSql & ",'" & agWorkData(IDX_ZEEKIGYONM,0) & "'"	'請求先企業名称
			xSql = xSql & ",'" & agWorkData(IDX_SEIKYUNAME,0) & "'"	'正式名称
			xSql = xSql & "," & aplngKingaku						'請求額
			xSql = xSql & "," & aplngZeigaku						'消費税額
			xSql = xSql & "," & aplngZeikomiGaku					'請求額合計
			xSql = xSql & "," & agWorkData(IDX_FCSIMEBI,0)			'FC請求締日
			xSql = xSql & "," & xlngGyoNo						'行番号
			xSql = xSql & "," & xOldstrTenpoKigyoCd				'対象店舗企業CD
			xSql = xSql & "," & xOldstrTenpoCd					'店舗CD
			xSql = xSql & ",''"									'店舗名称
			xSql = xSql & ",0"									'仕入先CD
			xSql = xSql & ",'" & xOldstrHiduke & "'"			'日付
			xSql = xSql & ",1"									'合計区分：1（合計）
			xSql = xSql & ",1"									'請求区分：1（入力）
			xSql = xSql & ",'消費税'"							'請求項目
			xSql = xSql & "," & xlngOldkei						'請求明細金額
			xSql = xSql & "," & xlngOldZeiGaku					'明細消費税
			xSql = xSql & ",0"									'明細区分
			xSql = xSql & ")"
		End If
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1052)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆

	Dim xRoyZei 
	If agintFcSeikyuZeiTani <> 0 Then	'FC請求消費税単位 ： 明細でないとき

		xSql ="SELECT isnull(明細消費税,0) FROM WO_FC請求書明細 "
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【ロイヤリティ合計】'"
		
		Select Case cfGetSearchData(xSql, xRoyZei, False)
		case SQL_DATA_NONE
			xRoyZei = 0
		case SQL_NG
			asHTMLComment(xSql)
			Call asDisplayMsg(1054)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function	
		end select
	else
		xRoyZei = 0
	end if		
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．ヘッダ項目更新
	xSql = "UPDATE WO_FC請求書明細 SET"
	xSql = xSql & " 請求額=" & aplngKingaku
	xSql = xSql & ",消費税額=" & aplngZeigaku + ccur(xRoyZei)
	xSql = xSql & ",請求額合計=" & aplngZeikomiGaku
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1053)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（1.【その他請求額合計】）
	If xOldintMeisaiKubun <> 1 Then
		xSql = "UPDATE WO_FC請求書明細 SET"
		xSql = xSql & " 請求明細金額=請求明細金額-" & xOldlngMeisaiKingaku
		xSql = xSql & ",明細消費税=明細消費税-" & xOldlngMeisaiZeigaku
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【その他請求額合計】'"
		
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1054)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
		
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（2.【値引合計】）
	If xOldintMeisaiKubun = 1 Then
		xSql = "UPDATE WO_FC請求書明細 SET"
		xSql = xSql & " 請求明細金額=請求明細金額-" & xOldlngMeisaiKingaku
		xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
		xSql = xSql & " AND 合計区分=1"
		xSql = xSql & " AND 請求区分=1"
		xSql = xSql & " AND 請求項目='【値引合計】'"
		
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1055)
			objConn.RollbackTrans      'ロールバック
			call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．最終計項目更新（3.【御請求合計】）
	xSql = "UPDATE WO_FC請求書明細 SET"
	xSql = xSql & " 請求明細金額=" & aplngKingaku
	xSql = xSql & ",明細消費税=" & aplngZeigaku + ccur(xRoyZei)
	xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
	xSql = xSql & " AND 合計区分=1"
	xSql = xSql & " AND 請求区分=1"
	xSql = xSql & " AND 請求項目='【御請求合計】'"
	
	On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(1056)
		objConn.RollbackTrans      'ロールバック
		call csOutputLogTxt(err.number, "afDeleteWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	End If
	On Error Goto 0
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'◆◇ トランザクションコミット ◇◆
	objConn.CommitTrans
	
	afDeleteWkData = True
	
End Function


Function afInsertWkData_AfterReduced()
'************************************************************************
'*  関数名      : Function afInsertWkData_AfterReduced()
'*  機能概要    : ワークに項目挿入（※軽減税率開始後）
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : メモ：既存に合わせてトランザクションにしているが本来要らない
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
'挿入用項目
Dim xlngRowNumber   '行番号
Dim xlngKigyoCode   '対象店舗企業CD
Dim xlngTenpoCode   '店舗CD
Dim xlngTenpoName   '店舗名称
Dim xstrDate        '日付
Dim xstrKoumoku     '請求項目
Dim xlngKingaku     '請求明細金額
Dim xlngTax         '明細消費税
Dim xintMeisaiKubun '明細区分
Dim xintRateKubun   '税率区分
Dim xintOldRate     '旧税率ﾌﾗｸﾞ
Dim xlngOldRate_Kingaku  '旧税率対象金額
Dim xlngOldRate_Tax      '旧税率消費税
Dim xlngStandard_Kingaku '標準税率対象金額
Dim xlngStandard_Tax     '標準税率消費税
Dim xlngReduced_Kingaku  '軽減税率対象金額
Dim xlngReduced_Tax      '軽減税率消費税
'一時変数
Dim xSql
    
    afInsertWkData_AfterReduced = False
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ １．消費税設定・端数処理設定情報を取得
    '（請求消費税単位,合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分）
    If Not(afGetZeiHasuuSetting()) Then
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．挿入用の行番号を取得
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(MAX(行番号),1) + 1"
    xSql = xSql & " FROM WO_FC請求書明細 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
    xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
    xSql = xSql & " AND 請求書番号='" & agintSeikyushoNo & "'"
    Call csWriteDebugLog("afInsertWkData_AfterReduced(pop.asp)", "【SQL】" & xSql)
    
    Select Case cfGetSearchData(xSql, xlngRowNumber, False)
    Case SQL_SUCCESS
        xlngRowNumber = CLng(xlngRowNumber)
    Case SQL_DATA_NONE
        Call asDisplayMsg(2037)
        Exit Function
    Case Else
        'SQL_NG
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1037)
        Call csOutputLogTxt(err.number, "afInsertWkData_AfterReduced(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        Exit Function
    End Select
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．挿入用の変数を整理
    xlngKingaku          = 0
    xlngTax              = 0
    xlngOldRate_Kingaku  = 0
    xlngOldRate_Tax      = 0
    xlngStandard_Kingaku = 0
    xlngStandard_Tax     = 0
    xlngReduced_Kingaku  = 0
    xlngReduced_Tax      = 0
    If Request("selTenpo") = "99999" Then
        xlngKigyoCode = 0
        xlngTenpoCode = 99999
        xlngTenpoName = ""
    Else
        xlngKigyoCode = CLng(Left(Request("selTenpo"), 8))
        xlngTenpoCode = CLng(Right(Request("selTenpo"), 4))
        xlngTenpoName = Request("hidTenpoNm")
    End If
    xstrDate = CStr(Request("selHiduke"))
    xstrKoumoku = CStr(Request("txtKoumoku"))
    xlngKingaku = CLng(Request("txtKingaku"))
    xintMeisaiKubun = CInt(Request("rdoMeisaiKbn"))
    xintRateKubun = CInt(Request("rdoTaxRateKbn"))
    If xstrDate >= agstrDateReducedZei Then
        xintOldRate = 0
    Else
        xintOldRate = 1
    End If
    
    If agintFcSeikyuZeiTani = 0 Then
        'FC請求消費税単位：明細の場合、挿入行に消費税を登録
        '金額の端数処理
        xlngKingaku = afCaluculateHasu(xlngKingaku)
        '税額の算出処理
        xlngTax = afCaluculateTax(xlngKingaku, xintOldRate, xintRateKubun, xstrDate)
        
        If xintOldRate = 1 Then
            '旧税率
            xlngOldRate_Tax = xlngTax
        Else
            If xintRateKubun = 2 Then
                '軽減税率
                xlngReduced_Tax = xlngTax
            Else
                '標準税率
                xlngStandard_Tax = xlngTax
            End If
        End If
    End If
    If xintOldRate = 1 Then
        '旧税率
        xlngOldRate_Kingaku = xlngKingaku
    Else
        If xintRateKubun = 2 Then
            '軽減税率
            xlngReduced_Kingaku = xlngKingaku
        Else
            '標準税率
            xlngStandard_Kingaku = xlngKingaku
        End If
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '◆◇ トランザクション開始 ◇◆
    objConn.BeginTrans
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．行追加
    xSql = ""
    xSql = xSql & "INSERT INTO [WO_FC請求書明細] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[請求書番号]"
    xSql = xSql & ",[請求先企業CD]"
    xSql = xSql & ",[請求先企業名称]"
    xSql = xSql & ",[正式名称]"
    xSql = xSql & ",[請求額]"
    xSql = xSql & ",[消費税額]"
    xSql = xSql & ",[請求額合計]"
    xSql = xSql & ",[FC請求締日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[対象店舗企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[日付]"
    xSql = xSql & ",[合計区分]"
    xSql = xSql & ",[請求区分]"
    xSql = xSql & ",[請求項目]"
    xSql = xSql & ",[請求明細金額]"
    xSql = xSql & ",[明細消費税]"
    xSql = xSql & ",[旧税率対象金額]"
    xSql = xSql & ",[旧税率消費税]"
    xSql = xSql & ",[標準税率対象金額]"
    xSql = xSql & ",[標準税率消費税]"
    xSql = xSql & ",[軽減税率対象金額]"
    xSql = xSql & ",[軽減税率消費税]"
    xSql = xSql & ",[非課税対象金額]"
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[税率区分]"
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " 先頭行.[SESSIONID]"
    xSql = xSql & ",先頭行.[作成日時]"
    xSql = xSql & ",先頭行.[請求書番号]"
    xSql = xSql & ",先頭行.[請求先企業CD]"
    xSql = xSql & ",先頭行.[請求先企業名称]"
    xSql = xSql & ",先頭行.[正式名称]"
    xSql = xSql & ",先頭行.[請求額]"
    xSql = xSql & ",先頭行.[消費税額]"
    xSql = xSql & ",先頭行.[請求額合計]"
    xSql = xSql & ",先頭行.[FC請求締日]"
    xSql = xSql & "," & xlngRowNumber & " AS [行番号]"
    xSql = xSql & "," & xlngKigyoCode & " AS [対象店舗企業CD]"
    xSql = xSql & "," & xlngTenpoCode & " AS [店舗CD]"
    xSql = xSql & ",'" & xlngTenpoName & "' AS [店舗名称]"
    xSql = xSql & ",0 AS [仕入先CD]"
    xSql = xSql & ",'" & xstrDate & "' AS [日付]"
    xSql = xSql & ",0 AS [合計区分]"    '合計区分：0（明細）
    xSql = xSql & ",1 AS [請求区分]"    '請求区分：1（入力）
    xSql = xSql & ",'" & xstrKoumoku & "' AS [請求項目]"
    xSql = xSql & "," & xlngKingaku & " AS [請求明細金額]"
    xSql = xSql & "," & xlngTax & " AS [明細消費税]"
    xSql = xSql & "," & xlngOldRate_Kingaku & " AS [旧税率対象金額]"
    xSql = xSql & "," & xlngOldRate_Tax & " AS [旧税率消費税]"
    xSql = xSql & "," & xlngStandard_Kingaku & " AS [標準税率対象金額]"
    xSql = xSql & "," & xlngStandard_Tax & " AS [標準税率消費税]"
    xSql = xSql & "," & xlngReduced_Kingaku & " AS [軽減税率対象金額]"
    xSql = xSql & "," & xlngReduced_Tax & " AS [軽減税率消費税]"
    xSql = xSql & ",0 AS [非課税対象金額]"
    xSql = xSql & "," & xintMeisaiKubun & " AS [明細区分]"
    xSql = xSql & "," & xintRateKubun & " AS [税率区分]"
    If xintOldRate = 1 Then
        xSql = xSql & ",1 AS [旧税率ﾌﾗｸﾞ]"
    Else
        xSql = xSql & ",NULL AS [旧税率ﾌﾗｸﾞ]"
    End If
    xSql = xSql & " FROM [WO_FC請求書明細] AS 先頭行 WITH(NOLOCK)"
    xSql = xSql & " WHERE 先頭行.[SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND 先頭行.[作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND 先頭行.[請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND 先頭行.[行番号] = 0"
    Call csWriteDebugLog("afInsertWkData_AfterReduced(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1038)
        Call csOutputLogTxt(err.number, "afInsertWkData_AfterReduced(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    If agintFcSeikyuZeiTani <> 0 Then
        'FC請求消費税単位 が明細以外の場合
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．消費税レコードの追加/更新
        If Not afMergeWkData_TaxRow(xlngKigyoCode, xlngTenpoCode, xstrDate) Then
            objConn.RollbackTrans      'ロールバック
            Exit Function
        End If
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．請求・値引集計行更新
    If Not afUpdateWkData_SummaryRow(xintMeisaiKubun) Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．税率別集計行更新
    If Not afUpdateWkData_TaxRateSummaryRow(xintOldRate, xintRateKubun) Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．【御請求合計】行更新
    If Not afUpdateWkData_TotalRow() Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ９．ヘッダ項目(請求額・消費税額・請求額合計)更新
    If Not afUpdateWkData_HeaderColumn() Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '◆◇ トランザクションコミット ◇◆
    objConn.CommitTrans
    
    afInsertWkData_AfterReduced = True
    
End Function


Function afUpdateWkData_AfterReduced()
'************************************************************************
'*  関数名      : Function afUpdateWkData_AfterReduced()
'*  機能概要    : ワークの既存項目更新（※軽減税率開始後）
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : メモ：既存に合わせてトランザクションにしているが本来要らない
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
'更新用項目
Dim xlngRowNumber   '行番号
Dim xlngKigyoCode   '対象店舗企業CD
Dim xlngTenpoCode   '店舗CD
Dim xlngTenpoName   '店舗名称
Dim xstrDate        '日付
Dim xstrKoumoku     '請求項目
Dim xlngKingaku     '請求明細金額
Dim xlngTax         '明細消費税
Dim xintMeisaiKubun '明細区分
Dim xintRateKubun   '税率区分
Dim xintOldRate     '旧税率ﾌﾗｸﾞ
Dim xlngOldRate_Kingaku  '旧税率対象金額
Dim xlngOldRate_Tax      '旧税率消費税
Dim xlngStandard_Kingaku '標準税率対象金額
Dim xlngStandard_Tax     '標準税率消費税
Dim xlngReduced_Kingaku  '軽減税率対象金額
Dim xlngReduced_Tax      '軽減税率消費税
'消費税レコードの更新用項目
Dim xlngBefore_KigyoCode   '対象店舗企業CD
Dim xlngBefore_TenpoCode   '店舗CD
Dim xstrBefore_Date        '日付
Dim xintBefore_MeisaiKubun '明細区分
Dim xintBefore_RateKubun   '税率区分
Dim xintBefore_OldRate     '旧税率ﾌﾗｸﾞ
'一時変数
Dim xSql
Dim xRecordCount
Dim xRecordData()
Dim xIsDifferent
    
    afUpdateWkData_AfterReduced = False
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ １．消費税設定・端数処理設定情報を取得
    '（請求消費税単位,合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分）
    If Not(afGetZeiHasuuSetting()) Then
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．更新前データを取得
    xlngRowNumber = CLng(Request("hidGyoNo"))
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [行番号]"
    xSql = xSql & ",[対象店舗企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[日付]"
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[税率区分]"
    xSql = xSql & ",ISNULL([旧税率ﾌﾗｸﾞ], 0) AS [旧税率ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND [行番号] = " & xlngRowNumber
    Call csWriteDebugLog("afUpdateWkData_AfterReduced(pop.asp)", "【SQL】" & xSql)
    
    Select Case cfMkArraySearchData(xSql, xRecordCount, xRecordData, False)
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        Call asDisplayMsg(2047)
        Exit Function
    Case Else
        'SQL_NG
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1047)
        Call csOutputLogTxt(err.number, "afUpdateWkData_AfterReduced(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        Exit Function
    End Select
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．更新用の変数を整理
    xlngBefore_KigyoCode   = CLng(xRecordData(1, 0))
    xlngBefore_TenpoCode   = CLng(xRecordData(2, 0))
    xstrBefore_Date        = CStr(xRecordData(3, 0))
    xintBefore_MeisaiKubun = CInt(xRecordData(4, 0))
    xintBefore_RateKubun   = CInt(xRecordData(5, 0))
    xintBefore_OldRate     = CInt(xRecordData(6, 0))
    xlngKingaku          = 0
    xlngTax              = 0
    xlngOldRate_Kingaku  = 0
    xlngOldRate_Tax      = 0
    xlngStandard_Kingaku = 0
    xlngStandard_Tax     = 0
    xlngReduced_Kingaku  = 0
    xlngReduced_Tax      = 0
    If Request("selTenpo") = "99999" Then
        xlngKigyoCode = 0
        xlngTenpoCode = 99999
        xlngTenpoName = ""
    Else
        xlngKigyoCode = CLng(Left(Request("selTenpo"), 8))
        xlngTenpoCode = CLng(Right(Request("selTenpo"), 4))
        xlngTenpoName = Request("hidTenpoNm")
    End If
    xstrDate = CStr(Request("selHiduke"))
    xstrKoumoku = CStr(Request("txtKoumoku"))
    xlngKingaku = CLng(Request("txtKingaku"))
    xintMeisaiKubun = CInt(Request("rdoMeisaiKbn"))
    xintRateKubun = CInt(Request("rdoTaxRateKbn"))
    If xstrDate >= agstrDateReducedZei Then
        xintOldRate = 0
    Else
        xintOldRate = 1
    End If
    
    If agintFcSeikyuZeiTani = 0 Then
        'FC請求消費税単位：明細の場合、挿入行に消費税を登録
        '金額の端数処理
        xlngKingaku = afCaluculateHasu(xlngKingaku)
        '税額の算出処理
        xlngTax = afCaluculateTax(xlngKingaku, xintOldRate, xintRateKubun, xstrDate)
        
        If xintOldRate = 1 Then
            '旧税率
            xlngOldRate_Tax = xlngTax
        Else
            If xintRateKubun = 2 Then
                '軽減税率
                xlngReduced_Tax = xlngTax
            Else
                '標準税率
                xlngStandard_Tax = xlngTax
            End If
        End If
    End If
    If xintOldRate = 1 Then
        '旧税率
        xlngOldRate_Kingaku = xlngKingaku
    Else
        If xintRateKubun = 2 Then
            '軽減税率
            xlngReduced_Kingaku = xlngKingaku
        Else
            '標準税率
            xlngStandard_Kingaku = xlngKingaku
        End If
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '◆◇ トランザクション開始 ◇◆
    objConn.BeginTrans
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．行更新
    xSql = ""
    xSql = xSql & "UPDATE [dbo].[WO_FC請求書明細] SET"
    xSql = xSql & " [対象店舗企業CD] = " & xlngKigyoCode
    xSql = xSql & ",[店舗CD] = " & xlngTenpoCode
    xSql = xSql & ",[店舗名称] = '" & xlngTenpoName & "'"
    xSql = xSql & ",[日付] = '" & xstrDate & "'"
    xSql = xSql & ",[請求項目] = '" & xstrKoumoku & "'"
    xSql = xSql & ",[請求明細金額] = " & xlngKingaku
    xSql = xSql & ",[明細消費税] = " & xlngTax
    xSql = xSql & ",[旧税率対象金額] = " & xlngOldRate_Kingaku
    xSql = xSql & ",[旧税率消費税] = " & xlngOldRate_Tax
    xSql = xSql & ",[標準税率対象金額] = " & xlngStandard_Kingaku
    xSql = xSql & ",[標準税率消費税] = " & xlngStandard_Tax
    xSql = xSql & ",[軽減税率対象金額] = " & xlngReduced_Kingaku
    xSql = xSql & ",[軽減税率消費税] = " & xlngReduced_Tax
    xSql = xSql & ",[明細区分] = " & xintMeisaiKubun
    If xintOldRate = 1 Then
        xSql = xSql & ",[旧税率ﾌﾗｸﾞ] = 1"
    Else
        xSql = xSql & ",[旧税率ﾌﾗｸﾞ] = NULL"
    End If
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND [行番号] = " & xlngRowNumber
    Call csWriteDebugLog("afUpdateWkData_AfterReduced(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1048)
        Call csOutputLogTxt(err.number, "afUpdateWkData_AfterReduced(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    If agintFcSeikyuZeiTani <> 0 Then
        'FC請求消費税単位 が明細以外の場合
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．消費税レコードの追加/更新
        If Not afMergeWkData_TaxRow(xlngKigyoCode, xlngTenpoCode, xstrDate) Then
            objConn.RollbackTrans      'ロールバック
            Exit Function
        End If
        
        Select Case agintFcSeikyuZeiTani
        Case 1  'FC請求消費税単位 ： 店舗/日
            If xlngTenpoCode = xlngBefore_TenpoCode And xstrDate = xstrBefore_Date Then
                xIsDifferent = False
            Else
                xIsDifferent = True
            End If
        Case 2  'FC請求消費税単位 ： 日
            If xstrDate = xstrBefore_Date Then
                xIsDifferent = False
            Else
                xIsDifferent = True
            End If
        Case 3  'FC請求消費税単位 ： 店舗/月
            If xlngTenpoCode = xlngBefore_TenpoCode Then
                xIsDifferent = False
            Else
                xIsDifferent = True
            End If
        Case 4  'FC請求消費税単位 ： 月
            xIsDifferent = False
        End Select
        
        If xIsDifferent Then
            '更新前レコードに対応する消費税レコードも更新
            If Not afMergeWkData_TaxRow(xlngBefore_KigyoCode, xlngBefore_TenpoCode, xstrBefore_Date) Then
                objConn.RollbackTrans      'ロールバック
                Exit Function
            End If
        End If
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．請求・値引集計行更新
    If Not afUpdateWkData_SummaryRow(xintMeisaiKubun) Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    If xintMeisaiKubun <> xintBefore_MeisaiKubun Then
        '更新前レコードに対応する請求・値引集計行も更新（※既存互換で用意したが、実際には明細区分の変更はできない）
        If Not afUpdateWkData_SummaryRow(xintBefore_MeisaiKubun) Then
            objConn.RollbackTrans      'ロールバック
            Exit Function
        End If
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．税率別集計行更新
    If Not afUpdateWkData_TaxRateSummaryRow(xintOldRate, xintRateKubun) Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    If xintOldRate = xintBefore_OldRate Then
        If xintOldRate = 1 Then
            xIsDifferent = False
        Else
            If xintRateKubun = xintBefore_RateKubun Then
                xIsDifferent = False
            Else
                xIsDifferent = True
            End If
        End If
    Else
        xIsDifferent = True
    End If
    If xIsDifferent Then
        '更新前レコードに対応する税率別集計行も更新（※日付変更による旧税率フラグ変更があるかないかくらい）
        If Not afUpdateWkData_TaxRateSummaryRow(xintBefore_OldRate, xintBefore_RateKubun) Then
            objConn.RollbackTrans      'ロールバック
            Exit Function
        End If
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．【御請求合計】行更新
    If Not afUpdateWkData_TotalRow() Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ９．ヘッダ項目(請求額・消費税額・請求額合計)更新
    If Not afUpdateWkData_HeaderColumn() Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '◆◇ トランザクションコミット ◇◆
    objConn.CommitTrans
    
    afUpdateWkData_AfterReduced = True
    
End Function


Function afDeleteWkData_AfterReduced()
'************************************************************************
'*  関数名      : Function afDeleteWkData_AfterReduced()
'*  機能概要    : ワークの既存項目削除（※軽減税率開始後）
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : メモ：既存に合わせてトランザクションにしているが本来要らない
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
'削除用項目
Dim xlngRowNumber   '行番号
Dim xlngKigyoCode   '対象店舗企業CD
Dim xlngTenpoCode   '店舗CD
Dim xstrDate        '日付
Dim xintMeisaiKubun '明細区分
Dim xintRateKubun   '税率区分
Dim xintOldRate     '旧税率ﾌﾗｸﾞ
'一時変数
Dim xSql
Dim xRecordCount
Dim xRecordData()
    
    afDeleteWkData_AfterReduced = False
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ １．消費税設定・端数処理設定情報を取得
    '（請求消費税単位,合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分）
    If Not(afGetZeiHasuuSetting()) Then
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．削除前データを取得
    xlngRowNumber = CLng(Request("hidGyoNo"))
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [行番号]"
    xSql = xSql & ",[対象店舗企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[日付]"
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[税率区分]"
    xSql = xSql & ",ISNULL([旧税率ﾌﾗｸﾞ], 0) AS [旧税率ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND [行番号] = " & xlngRowNumber
    Call csWriteDebugLog("afDeleteWkData_AfterReduced(pop.asp)", "【SQL】" & xSql)
    
    Select Case cfMkArraySearchData(xSql, xRecordCount, xRecordData, False)
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        Call asDisplayMsg(2057)
        Exit Function
    Case Else
        'SQL_NG
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1057)
        Call csOutputLogTxt(err.number, "afDeleteWkData_AfterReduced(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        Exit Function
    End Select
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．消費税レコードの更新用の変数を整理
    xlngKigyoCode   = CLng(xRecordData(1, 0))
    xlngTenpoCode   = CLng(xRecordData(2, 0))
    xstrDate        = CStr(xRecordData(3, 0))
    xintMeisaiKubun = CInt(xRecordData(4, 0))
    xintRateKubun   = CInt(xRecordData(5, 0))
    xintOldRate     = CInt(xRecordData(6, 0))
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '◆◇ トランザクション開始 ◇◆
    objConn.BeginTrans
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．行削除
    xSql = ""
    xSql = xSql & "DELETE FROM [WO_FC請求書明細]"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND [行番号] = " & xlngRowNumber
    Call csWriteDebugLog("afDeleteWkData_AfterReduced(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1058)
        Call csOutputLogTxt(err.number, "afDeleteWkData_AfterReduced(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    If agintFcSeikyuZeiTani <> 0 Then
        'FC請求消費税単位 が明細以外の場合
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．消費税レコードの更新
        If Not afMergeWkData_TaxRow(xlngKigyoCode, xlngTenpoCode, xstrDate) Then
            objConn.RollbackTrans      'ロールバック
            Exit Function
        End If
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．請求・値引集計行更新
    If Not afUpdateWkData_SummaryRow(xintMeisaiKubun) Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．税率別集計行更新
    If Not afUpdateWkData_TaxRateSummaryRow(xintOldRate, xintRateKubun) Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．【御請求合計】行更新
    If Not afUpdateWkData_TotalRow() Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ９．ヘッダ項目(請求額・消費税額・請求額合計)更新
    If Not afUpdateWkData_HeaderColumn() Then
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    '☆☆☆　Satus表示　☆☆☆☆
    Call csSetPGSTATUS_Bar(1)
    '☆☆☆　Satus表示　☆☆☆☆
    
    '◆◇ トランザクションコミット ◇◆
    objConn.CommitTrans
    
    afDeleteWkData_AfterReduced = True
    
End Function


Function afMergeWkData_TaxRow(ByVal vlngKigyoCode, ByVal vlngTenpoCode, ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afMergeWkData_TaxRow()
'*  機能概要    : 消費税レコードの追加/更新処理
'*  引数        : ByVal vlngKigyoCode : 対象店舗企業CD
'*              : ByVal vlngTenpoCode : 店舗CD
'*              : ByVal vstrDate      : 日付
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xlngTenpoCode        '店舗CD
Dim xstrDate             '日付
Dim xlngKingaku          '請求明細金額
Dim xlngTax              '明細消費税
Dim xlngOldRate_Kingaku  '旧税率対象金額
Dim xlngOldRate_Tax      '旧税率消費税
Dim xlngStandard_Kingaku '標準税率対象金額
Dim xlngStandard_Tax     '標準税率消費税
Dim xlngReduced_Kingaku  '軽減税率対象金額
Dim xlngReduced_Tax      '軽減税率消費税
Dim xlngHikazei_Kingaku  '軽減税率対象金額
'一時変数
Dim xSql
Dim xRecordCount
Dim xRecordData()
    
    afMergeWkData_TaxRow = False
    
    Select Case agintFcSeikyuZeiTani
    Case 1  'FC請求消費税単位 ： 店舗/日
        xlngTenpoCode = vlngTenpoCode
        xstrDate      = vstrDate
    Case 2  'FC請求消費税単位 ： 日
        xlngTenpoCode = 99999
        xstrDate      = vstrDate
    Case 3  'FC請求消費税単位 ： 店舗/月
        xlngTenpoCode = vlngTenpoCode
        xstrDate      = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
    Case 4  'FC請求消費税単位 ： 月
        xlngTenpoCode = 99999
        xstrDate      = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/99"
    End Select
    
    '@@@@@ １．税率別の対象金額を集計する
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [請求明細金額]), 0) AS [請求明細金額]"
    xSql = xSql & ",ISNULL(SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [旧税率対象金額]), 0) AS [旧税率対象金額]"
    xSql = xSql & ",ISNULL(SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [標準税率対象金額]), 0) AS [標準税率対象金額]"
    xSql = xSql & ",ISNULL(SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [軽減税率対象金額]), 0) AS [軽減税率対象金額]"
    xSql = xSql & ",ISNULL(SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [非課税対象金額]), 0) AS [非課税対象金額]"
    xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND [合計区分] = 0"
    xSql = xSql & " AND [請求区分] = 1"
    Select Case agintFcSeikyuZeiTani
    Case 1  'FC請求消費税単位 ： 店舗/日
        xSql = xSql & " AND [店舗CD] = " & vlngTenpoCode
        xSql = xSql & " AND [日付] = '" & vstrDate & "'"
    Case 2  'FC請求消費税単位 ： 日
        xSql = xSql & " AND [日付] = '" & vstrDate & "'"
    Case 3  'FC請求消費税単位 ： 店舗/月
        xSql = xSql & " AND [店舗CD] = " & vlngTenpoCode
    Case 4  'FC請求消費税単位 ： 月
    End Select
    Call csWriteDebugLog("afMergeWkData_TaxRow(pop.asp)", "【SQL】" & xSql)
    
    Select Case cfMkArraySearchData(xSql, xRecordCount, xRecordData, False)
    Case SQL_SUCCESS
        xlngOldRate_Kingaku  = CLng(xRecordData(1, 0))
        xlngStandard_Kingaku = CLng(xRecordData(2, 0))
        xlngReduced_Kingaku  = CLng(xRecordData(3, 0))
        xlngHikazei_Kingaku  = CLng(xRecordData(4, 0))
        '金額の端数処理
        xlngOldRate_Kingaku = afCaluculateHasu(xlngOldRate_Kingaku)
        xlngStandard_Kingaku = afCaluculateHasu(xlngStandard_Kingaku)
        xlngReduced_Kingaku = afCaluculateHasu(xlngReduced_Kingaku)
        xlngHikazei_Kingaku = afCaluculateHasu(xlngHikazei_Kingaku)
        xlngKingaku = xlngOldRate_Kingaku + xlngStandard_Kingaku + xlngReduced_Kingaku + xlngHikazei_Kingaku
        '税額の算出処理
        xlngOldRate_Tax = afCaluculateTax(xlngOldRate_Kingaku, 1, 1, xstrDate)
        xlngStandard_Tax = afCaluculateTax(xlngStandard_Kingaku, 0, 1, xstrDate)
        xlngReduced_Tax = afCaluculateTax(xlngReduced_Kingaku, 0, 2, xstrDate)
        xlngTax = xlngOldRate_Tax + xlngStandard_Tax + xlngReduced_Tax
    Case Else
        'SQL_NG,SQL_DATA_NONE
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1071)
        Call csOutputLogTxt(err.number, "afMergeWkData_TaxRow(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        Exit Function
    End Select
    
    '@@@@@ ２．消費税レコードの追加/更新
    xSql = ""
    xSql = xSql & "MERGE INTO [WO_FC請求書明細] USING "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 先頭行.[SESSIONID]"
    xSql = xSql & ",先頭行.[作成日時]"
    xSql = xSql & ",先頭行.[請求書番号]"
    xSql = xSql & ",先頭行.[請求先企業CD]"
    xSql = xSql & ",先頭行.[請求先企業名称]"
    xSql = xSql & ",先頭行.[正式名称]"
    xSql = xSql & ",先頭行.[請求額]"
    xSql = xSql & ",先頭行.[消費税額]"
    xSql = xSql & ",先頭行.[請求額合計]"
    xSql = xSql & ",先頭行.[FC請求締日]"
    xSql = xSql & ",(SELECT MAX([行番号]) + 1 FROM [WO_FC請求書明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    xSql = xSql & ") AS [行番号]"
    xSql = xSql & "," & vlngKigyoCode & " AS [対象店舗企業CD]"
    xSql = xSql & "," & xlngTenpoCode & " AS [店舗CD]"
    xSql = xSql & ",'" & xstrDate & "' AS [日付]"
    xSql = xSql & ",1 AS [合計区分]"  '合計区分：1（合計）
    xSql = xSql & ",1 AS [請求区分]"  '請求区分：1（入力）
    xSql = xSql & ",'消費税' AS [請求項目]"
    xSql = xSql & "," & xlngKingaku & " AS [請求明細金額]"
    xSql = xSql & "," & xlngTax & " AS [明細消費税]"
    xSql = xSql & "," & xlngOldRate_Kingaku & " AS [旧税率対象金額]"
    xSql = xSql & "," & xlngOldRate_Tax & " AS [旧税率消費税]"
    xSql = xSql & "," & xlngStandard_Kingaku & " AS [標準税率対象金額]"
    xSql = xSql & "," & xlngStandard_Tax & " AS [標準税率消費税]"
    xSql = xSql & "," & xlngReduced_Kingaku & " AS [軽減税率対象金額]"
    xSql = xSql & "," & xlngReduced_Tax & " AS [軽減税率消費税]"
    xSql = xSql & "," & xlngHikazei_Kingaku & " AS [非課税対象金額]"
    xSql = xSql & " FROM [WO_FC請求書明細] AS 先頭行 WITH(NOLOCK)"
    xSql = xSql & " WHERE 先頭行.[SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND 先頭行.[作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND 先頭行.[請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND 先頭行.[行番号] = 0"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " ON TMP.[SESSIONID] = [WO_FC請求書明細].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WO_FC請求書明細].[作成日時]"
    xSql = xSql & " AND TMP.[請求書番号] = [WO_FC請求書明細].[請求書番号]"
    xSql = xSql & " AND TMP.[店舗CD] = [WO_FC請求書明細].[店舗CD]"
    xSql = xSql & " AND TMP.[日付] = [WO_FC請求書明細].[日付]"
    xSql = xSql & " AND TMP.[合計区分] = [WO_FC請求書明細].[合計区分]"
    xSql = xSql & " AND TMP.[請求区分] = [WO_FC請求書明細].[請求区分]"
    xSql = xSql & " AND TMP.[請求項目] = [WO_FC請求書明細].[請求項目]"
    xSql = xSql & " WHEN MATCHED THEN"
    xSql = xSql & " UPDATE SET"
    xSql = xSql & " [請求明細金額] = TMP.[請求明細金額]"
    xSql = xSql & ",[明細消費税] = TMP.[明細消費税]"
    xSql = xSql & ",[旧税率対象金額] = TMP.[旧税率対象金額]"
    xSql = xSql & ",[旧税率消費税] = TMP.[旧税率消費税]"
    xSql = xSql & ",[標準税率対象金額] = TMP.[標準税率対象金額]"
    xSql = xSql & ",[標準税率消費税] = TMP.[標準税率消費税]"
    xSql = xSql & ",[軽減税率対象金額] = TMP.[軽減税率対象金額]"
    xSql = xSql & ",[軽減税率消費税] = TMP.[軽減税率消費税]"
    xSql = xSql & " WHEN NOT MATCHED THEN"
    xSql = xSql & " INSERT "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[請求書番号]"
    xSql = xSql & ",[請求先企業CD]"
    xSql = xSql & ",[請求先企業名称]"
    xSql = xSql & ",[正式名称]"
    xSql = xSql & ",[請求額]"
    xSql = xSql & ",[消費税額]"
    xSql = xSql & ",[請求額合計]"
    xSql = xSql & ",[FC請求締日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[対象店舗企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[日付]"
    xSql = xSql & ",[合計区分]"
    xSql = xSql & ",[請求区分]"
    xSql = xSql & ",[請求項目]"
    xSql = xSql & ",[請求明細金額]"
    xSql = xSql & ",[明細消費税]"
    xSql = xSql & ",[旧税率対象金額]"
    xSql = xSql & ",[旧税率消費税]"
    xSql = xSql & ",[標準税率対象金額]"
    xSql = xSql & ",[標準税率消費税]"
    xSql = xSql & ",[軽減税率対象金額]"
    xSql = xSql & ",[軽減税率消費税]"
    xSql = xSql & ",[非課税対象金額]"
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[税率区分]"
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(TMP.[SESSIONID]"
    xSql = xSql & ",TMP.[作成日時]"
    xSql = xSql & ",TMP.[請求書番号]"
    xSql = xSql & ",TMP.[請求先企業CD]"
    xSql = xSql & ",TMP.[請求先企業名称]"
    xSql = xSql & ",TMP.[正式名称]"
    xSql = xSql & ",TMP.[請求額]"
    xSql = xSql & ",TMP.[消費税額]"
    xSql = xSql & ",TMP.[請求額合計]"
    xSql = xSql & ",TMP.[FC請求締日]"
    xSql = xSql & ",TMP.[行番号]"
    xSql = xSql & ",TMP.[対象店舗企業CD]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",TMP.[日付]"
    xSql = xSql & ",TMP.[合計区分]"
    xSql = xSql & ",TMP.[請求区分]"
    xSql = xSql & ",TMP.[請求項目]"
    xSql = xSql & ",TMP.[請求明細金額]"
    xSql = xSql & ",TMP.[明細消費税]"
    xSql = xSql & ",TMP.[旧税率対象金額]"
    xSql = xSql & ",TMP.[旧税率消費税]"
    xSql = xSql & ",TMP.[標準税率対象金額]"
    xSql = xSql & ",TMP.[標準税率消費税]"
    xSql = xSql & ",TMP.[軽減税率対象金額]"
    xSql = xSql & ",TMP.[軽減税率消費税]"
    xSql = xSql & ",TMP.[非課税対象金額]"
    xSql = xSql & ",0"  '明細区分：0（通常）
    xSql = xSql & ",NULL"
    xSql = xSql & ",NULL"
    xSql = xSql & ");"
    Call csWriteDebugLog("afMergeWkData_TaxRow(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1072)
        Call csOutputLogTxt(err.number, "afMergeWkData_TaxRow(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    
    afMergeWkData_TaxRow = True
    
End Function


Function afUpdateWkData_SummaryRow(ByVal vintMeisaiKubun)
'************************************************************************
'*  関数名      : Function afUpdateWkData_SummaryRow()
'*  機能概要    : 請求・値引集計行更新処理
'*  引数        : ByVal vintMeisaiKubun : 明細区分（0:通常, 1:値引, 2:調整）
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 以下のいずれかの行を更新する
'*              : ・【その他請求額合計】
'*              : ・【値引合計】
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql
    
    afUpdateWkData_SummaryRow = False
    
    xSql = ""
    If vintMeisaiKubun = 1 Then
        '【値引合計】の更新
        xSql = xSql & "UPDATE [WO_FC請求書明細] SET"
        xSql = xSql & " [請求明細金額] = TMP.[請求明細金額]"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN [請求明細金額] ELSE 0 END) AS [請求明細金額]"
        xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
        xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
        xSql = xSql & " AND [合計区分] = 0"
        xSql = xSql & " AND [請求区分] = 1"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ") AS TMP"
        xSql = xSql & " WHERE [WO_FC請求書明細].[SESSIONID] = TMP.[SESSIONID]"
        xSql = xSql & " AND [WO_FC請求書明細].[作成日時] = TMP.[作成日時]"
        xSql = xSql & " AND [WO_FC請求書明細].[請求書番号] = TMP.[請求書番号]"
        xSql = xSql & " AND [WO_FC請求書明細].[請求項目] = '【値引合計】'"
    Else
        '【その他請求額合計】の更新
        xSql = xSql & "UPDATE [WO_FC請求書明細] SET"
        xSql = xSql & " [請求明細金額] = TMP.[請求明細金額]"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN 0 ELSE [請求明細金額] END) AS [請求明細金額]"
        xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
        xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
        xSql = xSql & " AND [合計区分] = 0"
        xSql = xSql & " AND [請求区分] = 1"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ") AS TMP"
        xSql = xSql & " WHERE [WO_FC請求書明細].[SESSIONID] = TMP.[SESSIONID]"
        xSql = xSql & " AND [WO_FC請求書明細].[作成日時] = TMP.[作成日時]"
        xSql = xSql & " AND [WO_FC請求書明細].[請求書番号] = TMP.[請求書番号]"
        xSql = xSql & " AND [WO_FC請求書明細].[請求項目] = '【その他請求額合計】'"
    End If
    Call csWriteDebugLog("afUpdateWkData_SummaryRow(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1073)
        Call csOutputLogTxt(err.number, "afUpdateWkData_SummaryRow(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    
    afUpdateWkData_SummaryRow = True
    
End Function


Function afUpdateWkData_TaxRateSummaryRow(ByVal vintOldRate, ByVal vintRateKubun)
'************************************************************************
'*  関数名      : Function afUpdateWkData_TaxRateSummaryRow()
'*  機能概要    : 税率別集計行更新処理
'*  引数        : ByVal vintOldRate   : 旧税率フラグ（1:旧税率）
'*              : ByVal vintRateKubun : 税率区分（1:標準税率、2:軽減税率）
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 以下のいずれかの行を更新する
'*              : ・【旧税率対象合計】
'*              : ・【10%対象合計】
'*              : ・【8%対象合計】
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql
    
    afUpdateWkData_TaxRateSummaryRow = False
    
    xSql = ""
    If vintOldRate = 1 Then
        '【旧税率対象合計】の更新
        xSql = xSql & "UPDATE [WO_FC請求書明細] SET"
        xSql = xSql & " [請求明細金額] = TMP.[旧税率対象金額]"
        xSql = xSql & ",[明細消費税] = TMP.[旧税率消費税]"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * CASE WHEN [請求項目] = '【ロイヤリティ合計】' THEN [請求明細金額] ELSE [旧税率対象金額] END) AS [旧税率対象金額]"
        xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * CASE WHEN [請求項目] = '【ロイヤリティ合計】' THEN [明細消費税] ELSE [旧税率消費税] END) AS [旧税率消費税]"
        xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
        xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
        xSql = xSql & " AND "
        xSql = xSql & "("
        If agintFcSeikyuZeiTani = 0 Then
            'FC請求消費税単位 が明細の場合
            xSql = xSql & "([合計区分] = 0 AND [請求区分] = 1)"
        Else
            xSql = xSql & "([請求項目] = '消費税')"
        End If
        xSql = xSql & " OR "
        xSql = xSql & "([合計区分] = 1 AND [請求区分] = 0)" '【仕入額】
        xSql = xSql & " OR "
        xSql = xSql & "([請求項目] = '【ロイヤリティ合計】' AND [旧税率ﾌﾗｸﾞ] = 1)"
        xSql = xSql & ")"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ") AS TMP"
        xSql = xSql & " WHERE [WO_FC請求書明細].[SESSIONID] = TMP.[SESSIONID]"
        xSql = xSql & " AND [WO_FC請求書明細].[作成日時] = TMP.[作成日時]"
        xSql = xSql & " AND [WO_FC請求書明細].[請求書番号] = TMP.[請求書番号]"
        xSql = xSql & " AND [WO_FC請求書明細].[請求項目] = '【旧税率対象合計】'"
    Else
        If vintRateKubun = 2 Then
            '【8%対象合計】の更新
            xSql = xSql & "UPDATE [WO_FC請求書明細] SET"
            xSql = xSql & " [請求明細金額] = TMP.[軽減税率対象金額]"
            xSql = xSql & ",[明細消費税] = TMP.[軽減税率消費税]"
            xSql = xSql & " FROM "
            xSql = xSql & "(SELECT"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[請求書番号]"
            xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [軽減税率対象金額]) AS [軽減税率対象金額]"
            xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [軽減税率消費税]) AS [軽減税率消費税]"
            xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
            xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
            xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
            xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
            xSql = xSql & " AND "
            xSql = xSql & "("
            If agintFcSeikyuZeiTani = 0 Then
                'FC請求消費税単位 が明細の場合
                xSql = xSql & "([合計区分] = 0 AND [請求区分] = 1)"
            Else
                xSql = xSql & "([請求項目] = '消費税')"
            End If
            xSql = xSql & " OR "
            xSql = xSql & "([合計区分] = 1 AND [請求区分] = 0)" '【仕入額】
            xSql = xSql & ")"
            xSql = xSql & " GROUP BY"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[請求書番号]"
            xSql = xSql & ") AS TMP"
            xSql = xSql & " WHERE [WO_FC請求書明細].[SESSIONID] = TMP.[SESSIONID]"
            xSql = xSql & " AND [WO_FC請求書明細].[作成日時] = TMP.[作成日時]"
            xSql = xSql & " AND [WO_FC請求書明細].[請求書番号] = TMP.[請求書番号]"
            xSql = xSql & " AND [WO_FC請求書明細].[請求項目] = '【8%対象合計】'"
        Else
            '【10%対象合計】の更新
            xSql = xSql & "UPDATE [WO_FC請求書明細] SET"
            xSql = xSql & " [請求明細金額] = TMP.[標準税率対象金額]"
            xSql = xSql & ",[明細消費税] = TMP.[標準税率消費税]"
            xSql = xSql & " FROM "
            xSql = xSql & "(SELECT"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[請求書番号]"
            xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * CASE WHEN [請求項目] = '【ロイヤリティ合計】' THEN [請求明細金額] ELSE [標準税率対象金額] END) AS [標準税率対象金額]"
            xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * CASE WHEN [請求項目] = '【ロイヤリティ合計】' THEN [明細消費税] ELSE [標準税率消費税] END) AS [標準税率消費税]"
            xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
            xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
            xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
            xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
            xSql = xSql & " AND "
            xSql = xSql & "("
            If agintFcSeikyuZeiTani = 0 Then
                'FC請求消費税単位 が明細の場合
                xSql = xSql & "([合計区分] = 0 AND [請求区分] = 1)"
            Else
                xSql = xSql & "([請求項目] = '消費税')"
            End If
            xSql = xSql & " OR "
            xSql = xSql & "([合計区分] = 1 AND [請求区分] = 0)" '【仕入額】
            xSql = xSql & " OR "
            xSql = xSql & "([請求項目] = '【ロイヤリティ合計】' AND ISNULL([旧税率ﾌﾗｸﾞ], 0) = 0)"
            xSql = xSql & ")"
            xSql = xSql & " GROUP BY"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[請求書番号]"
            xSql = xSql & ") AS TMP"
            xSql = xSql & " WHERE [WO_FC請求書明細].[SESSIONID] = TMP.[SESSIONID]"
            xSql = xSql & " AND [WO_FC請求書明細].[作成日時] = TMP.[作成日時]"
            xSql = xSql & " AND [WO_FC請求書明細].[請求書番号] = TMP.[請求書番号]"
            xSql = xSql & " AND [WO_FC請求書明細].[請求項目] = '【10%対象合計】'"
        End If
    End If
    Call csWriteDebugLog("afUpdateWkData_TaxRateSummaryRow(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1074)
        Call csOutputLogTxt(err.number, "afUpdateWkData_TaxRateSummaryRow(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    
    afUpdateWkData_TaxRateSummaryRow = True
    
End Function


Function afUpdateWkData_TotalRow()
'************************************************************************
'*  関数名      : Function afUpdateWkData_TotalRow()
'*  機能概要    : 【御請求合計】行更新処理
'*  引数        : なし
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql
    
    afUpdateWkData_TotalRow = False
    
    xSql = ""
    xSql = xSql & "UPDATE [WO_FC請求書明細] SET"
    xSql = xSql & " [請求明細金額] = TMP.[請求明細金額]"
    xSql = xSql & ",[明細消費税] = TMP.[明細消費税]"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[請求書番号]"
    xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [請求明細金額]) AS [請求明細金額]"
    xSql = xSql & ",SUM(CASE WHEN [明細区分] = 1 THEN -1 ELSE 1 END * [明細消費税]) AS [明細消費税]"
    xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    If agintFcSeikyuZeiTani = 0 Then
        'FC請求消費税単位 が明細の場合
        xSql = xSql & " AND (([合計区分] = 0 AND [請求区分] = 1) OR [請求項目] IN ('【仕入額合計】', '【ロイヤリティ合計】'))"
    Else
        xSql = xSql & " AND [請求項目] IN ('消費税', '【仕入額合計】', '【ロイヤリティ合計】')"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[請求書番号]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WO_FC請求書明細].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WO_FC請求書明細].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WO_FC請求書明細].[請求書番号] = TMP.[請求書番号]"
    xSql = xSql & " AND [WO_FC請求書明細].[請求項目] = '【御請求合計】'"
    Call csWriteDebugLog("afUpdateWkData_TotalRow(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1075)
        Call csOutputLogTxt(err.number, "afUpdateWkData_TotalRow(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    
    afUpdateWkData_TotalRow = True
    
End Function


Function afUpdateWkData_HeaderColumn()
'************************************************************************
'*  関数名      : Function afUpdateWkData_HeaderColumn()
'*  機能概要    : ヘッダ項目(請求額・消費税額・請求額合計)更新処理
'*  引数        : なし
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql
    
    afUpdateWkData_HeaderColumn = False
    
    xSql = ""
    xSql = xSql & "UPDATE [WO_FC請求書明細] SET"
    xSql = xSql & " [請求額] = TMP.[請求明細金額]"
    xSql = xSql & ",[消費税額] = TMP.[明細消費税]"
    xSql = xSql & ",[請求額合計] = TMP.[請求明細金額] + TMP.[明細消費税]"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[請求書番号]"
    xSql = xSql & ",[請求明細金額]"
    xSql = xSql & ",[明細消費税]"
    xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
    xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
    xSql = xSql & " AND [請求項目] = '【御請求合計】'"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WO_FC請求書明細].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WO_FC請求書明細].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WO_FC請求書明細].[請求書番号] = TMP.[請求書番号]"
    Call csWriteDebugLog("afUpdateWkData_HeaderColumn(pop.asp)", "【SQL】" & xSql)
    
    If Not cfExecSql(xSql) Then
        Call asHTMLComment(xSql)
        Call asDisplayMsg(1076)
        Call csOutputLogTxt(err.number, "afUpdateWkData_HeaderColumn(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
        objConn.RollbackTrans      'ロールバック
        Exit Function
    End If
    
    afUpdateWkData_HeaderColumn = True
    
End Function


Function afCaluculateHasu(ByVal vlngKingaku)
'************************************************************************
'*  関数名      : Function afCaluculateHasu()
'*  機能概要    : 金額の端数処理
'*  引数        : ByVal vlngKingaku : 端数処理対象の金額
'*  戻り値      : 端数処理後の金額
'*  備考        : 「asGetGokeiShohizei()」から端数処理だけを取り出し
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xTemp
Dim xTempKingaku
    
    Select Case agintFcGokeiHasuuKeta   'FC合計端数桁数
    Case 1  '1円
        xTemp = 1
    Case 2  '10円
        xTemp = 10
    Case 3  '100円
        xTemp = 100
    End Select
    
    xTempKingaku = abs(vlngKingaku)
    
    If vlngKingaku <> 0 Then
        Select Case cint(agintFcGokeiHasuuKbn)  'FC消費税端数処理区分
        Case 0  '切捨て
            xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) - 0.4999,0) * xTemp
        Case 1  '四捨五入
            xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) ,0) * xTemp
        Case 2  '切上げ
            xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) + 0.4999,0) * xTemp
        End Select
    End If 
    
    If vlngKingaku < 0 Then
        afCaluculateHasu = xTempKingaku * (-1)
    Else
        afCaluculateHasu = xTempKingaku
    End If
    
End Function


Function afCaluculateTax(ByVal vlngKingaku, ByVal vintOldRate, ByVal vintRateKubun, ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afCaluculateTax()
'*  機能概要    : 税額の算出処理
'*  引数        : ByVal vlngKingaku   : 金額（※端数処理後が前提）
'*              : ByVal vintOldRate   : 旧税率フラグ（1:旧税率）
'*              : ByVal vintRateKubun : 税率区分（1:標準税率、2:軽減税率）
'*              : ByVal vstrDate      : 日付
'*  戻り値      : 消費税額
'*  備考        : 「asGetGokeiShohizei()」から税額の算出処理だけを取り出し
'*  更新履歴    : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xTaxRate
Dim xTemp
Dim xTempTax
    
    If vlngKingaku <> 0 Then
        '消費税率の取得
        If vintOldRate = 1 Then
            '旧税率
            xTaxRate = 0.08 '固定で８％
        Else
            If vintRateKubun = 2 Then
                '軽減税率
                If vstrDate < agstrDateReducedZei Then
                    xTaxRate = agsngReducedZeiritsuOld
                Else
                    xTaxRate = agsngReducedZeiritsuNew
                End If
            Else
                '標準税率
                If vstrDate < agstrDateZeiNew Then
                    xTaxRate = agsngZeiritsuOld
                Else
                    xTaxRate = agsngZeiritsuNew
                End If
            End If
        End If
        
        Select Case agintFcZeiHasuuKeta 'FC消費税端数桁数
        Case 1  '1円
            xTemp = 1
        Case 2  '10円
            xTemp = 10
        Case 3  '100円
            xTemp = 100
        End Select
        
        '消費税計算
        xTempTax = abs(CCur(vlngKingaku) * CCur(xTaxRate))
        
        Select Case cint(agintFcZeiHasuuKbn)    'FC消費税端数処理区分
        Case 0  '切捨て
            xTempTax = formatnumber(ccur(xTempTax/xTemp) - 0.4999,0) * xTemp
        Case 1  '四捨五入
            xTempTax = formatnumber(ccur(xTempTax/xTemp) ,0) * xTemp
        Case 2  '切上げ
            xTempTax = formatnumber(ccur(xTempTax/xTemp) + 0.4999,0) * xTemp
        End Select
        
        If vlngKingaku < 0 Then
            afCaluculateTax = xTempTax * (-1)
        Else
            afCaluculateTax = xTempTax
        End If
    Else
        afCaluculateTax = 0
    End If
    
End Function


Function afUpdateSeikyuMeisai()
'************************************************************************
'*  関数名      : Function afUpdateSeikyuMeisai()
'*  機能概要    : O_FC請求書、O_FC請求書明細の更新実行
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim apstrUpdateTime		'更新日付
Dim aplngKingakukei		'今回請求金額
Dim aplngShohizeikei	'今回請求消費税額
Dim aplngSeikyuKei		'今回請求額合計
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xIdx			'一時INDEX
	
	afUpdateSeikyuMeisai = False
	
    If agstrDateSeikyuSime >= agstrDateReducedZei Then
        '軽減税率対応後は『INSERT INTO SELECT』で一括登録
        
        '◆◇ トランザクション開始 ◇◆
        objConn.BeginTrans
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ １．[O_FC請求書明細]の事前削除
        xSql = ""
        xSql = xSql & "DELETE FROM [O_FC請求書明細]"
        xSql = xSql & " WHERE [企業CD] = " & Session("wk_ComCD")
        xSql = xSql & " AND [請求書番号] = " & agintSeikyushoNo
        Call csWriteDebugLog("afUpdateSeikyuMeisai(pop.asp)", "【SQL】" & xSql)
        
        If Not cfExecSql(xSql) Then
            asHTMLComment(xSql)
            Call asDisplayMsg(1065)
            Call csOutputLogTxt(err.number, "afUpdateSeikyuMeisai(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
            objConn.RollbackTrans
            Exit Function
        End If
        '☆☆☆　Satus表示　☆☆☆☆
        Call csSetPGSTATUS_Bar(1)
        '☆☆☆　Satus表示　☆☆☆☆
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．[WO_FC請求書明細]の先頭行以外の全レコードを[O_FC請求書明細]に格納
        xSql = ""
        xSql = xSql & "INSERT INTO [O_FC請求書明細] "
        xSql = xSql & "([企業CD]"
        xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[日付]"
        xSql = xSql & ",[対象店舗企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[合計区分]"
        xSql = xSql & ",[請求区分]"
        xSql = xSql & ",[請求項目]"
        xSql = xSql & ",[請求金額]"
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[旧税率対象金額]"
        xSql = xSql & ",[旧税率消費税]"
        xSql = xSql & ",[標準税率対象金額]"
        xSql = xSql & ",[標準税率消費税]"
        xSql = xSql & ",[軽減税率対象金額]"
        xSql = xSql & ",[軽減税率消費税]"
        xSql = xSql & ",[非課税対象金額]"
        xSql = xSql & ",[明細区分]"
        xSql = xSql & ",[税率区分]"
        xSql = xSql & ",[旧税率ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾕｰｻﾞID]"
        xSql = xSql & ",[更新日付]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " " & Session("wk_ComCD") & " AS [企業CD]"
        xSql = xSql & ",[請求先企業CD] AS [FCｵｰﾅｰ企業CD]"
        xSql = xSql & ",[請求書番号]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[日付]"
        xSql = xSql & ",[対象店舗企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[合計区分]"
        xSql = xSql & ",[請求区分]"
        xSql = xSql & ",[請求項目]"
        xSql = xSql & ",[請求明細金額] AS [請求金額]"
        xSql = xSql & ",[明細消費税] AS [消費税]"
        xSql = xSql & ",[旧税率対象金額]"
        xSql = xSql & ",[旧税率消費税]"
        xSql = xSql & ",[標準税率対象金額]"
        xSql = xSql & ",[標準税率消費税]"
        xSql = xSql & ",[軽減税率対象金額]"
        xSql = xSql & ",[軽減税率消費税]"
        xSql = xSql & ",[非課税対象金額]"
        xSql = xSql & ",[明細区分]"
        xSql = xSql & ",[税率区分]"
        xSql = xSql & ",[旧税率ﾌﾗｸﾞ]"
        xSql = xSql & ",'" & SESSION("LogonID") & "' AS [ﾕｰｻﾞID]"
        xSql = xSql & ",'" & apstrUpdateTime & "' AS [更新日付]"
        xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
        xSql = xSql & " AND [行番号] > 0"
        Call csWriteDebugLog("afUpdateSeikyuMeisai(pop.asp)", "【SQL】" & xSql)
        
        If Not cfExecSql(xSql) Then
            asHTMLComment(xSql)
            Call asDisplayMsg(1066)
            Call csOutputLogTxt(err.number, "afUpdateSeikyuMeisai(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
            objConn.RollbackTrans
            Exit Function
        End If
        '☆☆☆　Satus表示　☆☆☆☆
        Call csSetPGSTATUS_Bar(1)
        '☆☆☆　Satus表示　☆☆☆☆
        
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．[O_FC請求書]の更新
        xSql = ""
        xSql = xSql & "UPDATE [O_FC請求書] SET"
        xSql = xSql & " [今回請求金額] = TMP.[請求額]"
        xSql = xSql & ",[今回請求消費税額] = TMP.[消費税額]"
        xSql = xSql & ",[今回請求額合計] = TMP.[請求額] + TMP.[消費税額]"
        xSql = xSql & ",[発行区分] = 0" '0:未発行
        xSql = xSql & ",[ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
        xSql = xSql & ",[更新日付] = '" & apstrUpdateTime & "'"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [請求額]"
        xSql = xSql & ",[消費税額]"
        xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & agstrSystemDate & "'"
        xSql = xSql & " AND [行番号] = 0"
        xSql = xSql & ") AS TMP"
        xSql = xSql & " WHERE [O_FC請求書].[企業CD] = " & Session("wk_ComCD")
        xSql = xSql & " AND [O_FC請求書].[請求書番号] = " & agintSeikyushoNo
        Call csWriteDebugLog("afUpdateSeikyuMeisai(pop.asp)", "【SQL】" & xSql)
        
        If Not cfExecSql(xSql) Then
            asHTMLComment(xSql)
            Call asDisplayMsg(1067)
            Call csOutputLogTxt(err.number, "afUpdateSeikyuMeisai(pop.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrLogName)
            objConn.RollbackTrans
            Exit Function
        End If
        '☆☆☆　Satus表示　☆☆☆☆
        Call csSetPGSTATUS_Bar(1)
        '☆☆☆　Satus表示　☆☆☆☆
        
        '◆◇ トランザクションコミット ◇◆
        objConn.CommitTrans
    Else
        '軽減税率対応前は旧ロジックのままループで登録
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．ワーク取得
		If Not(afGetWkData) Then
			Exit Function
		End If
		apstrUpdateTime = cfSetDatetime()
		aplngKingakukei = CCur(agWorkData(IDX_KINGAKU,0))
		aplngShohizeikei = CCur(agWorkData(IDX_ZEIGAKU,0))
		aplngSeikyuKei = aplngKingakukei + aplngShohizeikei
		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
		
		'◆◇ トランザクション開始 ◇◆
		objConn.BeginTrans
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．O_FC請求書明細の行削除
		'SQL文
		xSql = "DELETE FROM O_FC請求書明細 WHERE 企業CD=" & Session("wk_ComCD") & " AND 請求書番号=" & agintSeikyushoNo
		'SQL実行
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1061)
			objConn.RollbackTrans
			Exit Function
		End If
		On Error Goto 0
		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．WO_FC請求書明細の全レコードをO_FC請求書明細に格納
		
		For xIdx = 0 to UBound(agWorkData,2)
			If CLng(agWorkData(IDX_GYONO,xIdx)) > 0 Then
				'SQL文
				xSql = ""
				xSql = xSql & "INSERT INTO [O_FC請求書明細] "
				xSql = xSql & "([企業CD]"
				xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
				xSql = xSql & ",[請求書番号]"
				xSql = xSql & ",[行番号]"
				xSql = xSql & ",[日付]"
				xSql = xSql & ",[対象店舗企業CD]"
				xSql = xSql & ",[店舗CD]"
				xSql = xSql & ",[仕入先CD]"
				xSql = xSql & ",[合計区分]"
				xSql = xSql & ",[請求区分]"
				xSql = xSql & ",[請求項目]"
				xSql = xSql & ",[請求金額]"
				xSql = xSql & ",[消費税]"
				xSql = xSql & ",[明細区分]"
				xSql = xSql & ",[ﾕｰｻﾞID]"
				xSql = xSql & ",[更新日付]"
				xSql = xSql & ") VALUES "
				xSql = xSql & "(" & Session("wk_ComCD")					'企業CD
				xSql = xSql & "," & agWorkData(IDX_ZEEKIGYOCD,xIdx)		'FCｵｰﾅｰ企業CD
				xSql = xSql & "," & agintSeikyushoNo					'請求書番号
				xSql = xSql & "," & agWorkData(IDX_GYONO,xIdx)			'行番号
				xSql = xSql & ",'" & agWorkData(IDX_HIDUKE,xIdx) & "'"	'日付
				xSql = xSql & "," & agWorkData(IDX_TENPOKIGYOCD,xIdx)	'対象店舗企業CD	
				xSql = xSql & "," & agWorkData(IDX_TENPOCD,xIdx)		'店舗CD
				xSql = xSql & "," & agWorkData(IDX_SHIIRECD,xIdx)		'仕入先CD
				xSql = xSql & "," & agWorkData(IDX_GOKEIKUBUN,xIdx)		'合計区分
				xSql = xSql & "," & agWorkData(IDX_SEIKYUKUBUN,xIdx)	'請求区分
				xSql = xSql & ",'" & agWorkData(IDX_KOUMOKU,xIdx) & "'"	'請求項目
				xSql = xSql & "," & agWorkData(IDX_MEISAIKINGAKU,xIdx)	'請求明細金額
				xSql = xSql & "," & agWorkData(IDX_MEISAIZEIGAKU,xIdx)	'明細消費税
				xSql = xSql & "," & agWorkData(IDX_MEISAIKUBUN,xIdx)	'明細区分
				xSql = xSql & ",'" & SESSION("LogonID") & "'"			'ﾕｰｻﾞID
				xSql = xSql & ",'" & apstrUpdateTime & "'"				'更新日付
				xSql = xSql & ")"
				'SQL実行
				On Error Resume Next
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					Call asDisplayMsg(1062)
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "afUpdateSeikyuMeisai(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
					Exit Function
				End If
				On Error Goto 0
			End If
		Next
		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．O_FC請求書の更新
		'SQL文
		xSql = "UPDATE O_FC請求書 SET"
		xSql = xSql & " 今回請求金額=" & aplngKingakukei
		xSql = xSql & ",今回請求消費税額=" & aplngShohizeikei
		xSql = xSql & ",今回請求額合計=" & aplngSeikyuKei
		xSql = xSql & ",発行区分=0"
		xSql = xSql & ",ﾕｰｻﾞID='" & SESSION("LogonID") & "'"
		xSql = xSql & ",更新日付='" & apstrUpdateTime & "'"
		xSql = xSql & " "
		xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD")
		xSql = xSql & " AND 請求書番号=" & agintSeikyushoNo
		'SQL実行
		On Error Resume Next
		objConn.EXECUTE xSql,xRecCont
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1063)
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afUpdateSeikyuMeisai(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
			Exit Function
		End If
		On Error Goto 0
		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
		
		'◆◇ トランザクションコミット ◇◆
		objConn.CommitTrans
	End If
	
	afUpdateSeikyuMeisai = True
	
End Function


Function afGetWkData
'************************************************************************
'*  関数名      : Function afGetWkData()
'*  機能概要    : ワーク取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetWkData = False
	
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"        '0  IDX_SESSIONID
    xSql = xSql & ",[作成日時]"         '1  IDX_CREATEDATE
    xSql = xSql & ",[請求書番号]"       '2  IDX_SEIKYUSHONO
    xSql = xSql & ",[請求先企業CD]"     '3  IDX_ZEEKIGYOCD
    xSql = xSql & ",[請求先企業名称]"   '4  IDX_ZEEKIGYONM
    xSql = xSql & ",[正式名称]"         '5  IDX_SEIKYUNAME
    xSql = xSql & ",[請求額]"           '6  IDX_KINGAKU
    xSql = xSql & ",[消費税額]"         '7  IDX_ZEIGAKU
    xSql = xSql & ",[請求額合計]"       '8  IDX_ZEIKOMIGAKU
    xSql = xSql & ",[FC請求締日]"       '9  IDX_FCSIMEBI
    xSql = xSql & ",[行番号]"           '10 IDX_GYONO
    xSql = xSql & ",[対象店舗企業CD]"   '11 IDX_TENPOKIGYOCD
    xSql = xSql & ",[店舗CD]"           '12 IDX_TENPOCD
    xSql = xSql & ",[店舗名称]"         '13 IDX_TENPONM
    xSql = xSql & ",[仕入先CD]"         '14 IDX_SHIIRECD
    xSql = xSql & ",[日付]"             '15 IDX_HIDUKE
    xSql = xSql & ",[合計区分]"         '16 IDX_GOKEIKUBUN
    xSql = xSql & ",[請求区分]"         '17 IDX_SEIKYUKUBUN
    xSql = xSql & ",[請求項目]"         '18 IDX_KOUMOKU
    xSql = xSql & ",[請求明細金額]"     '19 IDX_MEISAIKINGAKU
    xSql = xSql & ",[明細消費税]"       '20 IDX_MEISAIZEIGAKU
    xSql = xSql & ",[明細区分]"         '21 IDX_MEISAIKUBUN
    If agstrDateSeikyuSime >= agstrDateReducedZei Then
        '軽減税率対応の追加項目
        xSql = xSql & ",ISNULL([税率区分], 0) AS [税率区分]"     '22 IDX_TAXRATEKUBUN
        xSql = xSql & ",ISNULL([旧税率ﾌﾗｸﾞ], 0) AS [旧税率ﾌﾗｸﾞ]" '23 IDX_OLDRATE_FLAG
        'xSql = xSql & ",[旧税率対象金額]"   '24 
        'xSql = xSql & ",[旧税率消費税]"     '25 
        'xSql = xSql & ",[標準税率対象金額]" '26 
        'xSql = xSql & ",[標準税率消費税]"   '27 
        'xSql = xSql & ",[軽減税率対象金額]" '28 
        'xSql = xSql & ",[軽減税率消費税]"   '29 
        'xSql = xSql & ",[非課税対象金額]"   '30 
    End If
    xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
    Call csWriteDebugLog("afGetWkData(pop.asp)", "【SQL】" & xSql)
	
	Select Case cfMkArraySearchData(xSql,xRecCont,agWorkData,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1070)
		call csOutputLogTxt(err.number, "afGetWkData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		Call asDisplayMsg(2070)
		Exit Function
	End Select
	
	afGetWkData = True
	
End Function


Sub asGetGokeiShohizei(ByRef xGokei, ByRef xShohizei, xstrHiduke)
'************************************************************************
'*  関数名      ：Sub asGetGokeiShohizei()
'*  版数        ：001
'*  機能概要    ：合計を元に、端数処理を行って消費税とともに返却する
'*  引数        ：ByRef xGokei      : 合計値（IN/OUT）
'*              ：ByRef xShohizei   : 消費税（OUT）
'*              ：xstrHiduke        : 消費税発生日付（IN）
'*  戻り値      ：True : 成功  False : 失敗
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'************************************************************************
Dim xTemp
Dim xTempKingaku

	Select Case agintFcGokeiHasuuKeta	'FC合計端数桁数
	Case 1	'1円
		xTemp = 1
	Case 2	'10円
		xTemp = 10
	Case 3	'100円
		xTemp = 100
	End Select
	
'	Select Case agintFcGokeiHasuuKbn	'FC合計端数処理区分
'	Case 0	'切捨て
'		xGokei = Round(xGokei/xTemp - 0.5) * xTemp
'	Case 1	'四捨五入
'		xGokei = Round(xGokei/xTemp) * xTemp
'	Case 2	'切上げ
'		xGokei = Round(xGokei/xTemp + 0.49999) * xTemp
'	End Select
	
	xTempKingaku=abs(xGokei)
	
	if xGokei <> 0 then
		Select Case cint(agintFcGokeiHasuuKbn)	'FC消費税端数処理区分
		Case 0	'切捨て
			xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) - 0.4999,0) * xTemp
		Case 1	'四捨五入
			xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) ,0) * xTemp
		Case 2	'切上げ
			xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) + 0.4999,0) * xTemp
		End Select	

	end if 
	if xGokei<0 then
		xGokei=xTempKingaku*(-1)
	else
		xGokei=xTempKingaku
	end if
	
	if xGokei <> 0 then	
		'消費税計算
		If xstrHiduke < agstrDateZeiNew Then
			xShohizei = ccur(xGokei) * ccur(agsngZeiritsuOld)
		Else
			xShohizei = ccur(xGokei) * ccur(agsngZeiritsuNew)
		End If
		
		Select Case agintFcZeiHasuuKeta	'FC消費税端数桁数
		Case 1	'1円
			xTemp = 1
		Case 2	'10円
			xTemp = 10
		Case 3	'100円
			xTemp = 100
		End Select
		
	'	Select Case agintFcZeiHasuuKbn	'FC消費税端数処理区分
	'	Case 0	'切捨て
	'		xShohizei = Round(xShohizei/xTemp - 0.5) * xTemp
	'	Case 1	'四捨五入
	'		xShohizei = Round(xShohizei/xTemp) * xTemp
	'	Case 2	'切上げ
	'		xShohizei = Round(xShohizei/xTemp + 0.49999) * xTemp
	'	End Select
		
		xTempKingaku=abs(xShohizei)
		Select Case cint(agintFcZeiHasuuKbn)	'FC消費税端数処理区分
		Case 0	'切捨て
			xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) - 0.4999,0) * xTemp
		Case 1	'四捨五入
			xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) ,0) * xTemp
		Case 2	'切上げ
			xTempKingaku = formatnumber(ccur(xTempKingaku/xTemp) + 0.4999,0) * xTemp
		End Select
		if xShohizei<0 then
			xShohizei=xTempKingaku*(-1)
		else
			xShohizei=xTempKingaku
		end if
	
	else 
		xShohizei = 0
	end if
	
End Sub


Sub asCalculateGokeiZeikei(apstrTenpoCd, apstrHiduke, xOldstrTenpoCd, xOldstrHiduke, _
	ByRef xOutGokei, ByRef xOutOldkei, ByRef xOutZeiKei, ByRef xOutFlgZei, ByRef xOutOldZei, ByRef xOutFlgEq)
'************************************************************************
'*  関数名      ：Sub asGetGokeiShohizei()
'*  版数        ：001
'*  機能概要    ：FC請求消費税単位に金額合計算出、消費税合計算出、存在判定、同一性判定
'*  引数        ：apstrTenpoCd      : 店舗CD（IN）
'*              ：apstrHiduke       : 日付（IN）
'*              ：xOldstrTenpoCd    : 旧店舗CD（IN）
'*              ：xOldstrHiduke     : 旧日付（IN）
'*              ：ByRef xOutGokei   : 金額合計（OUT）
'*              ：ByRef xOutOldkei  : 旧金額合計（OUT）
'*              ：ByRef xOutZeiKei  : 消費税合計（OUT）
'*              ：ByRef xOutFlgZei  : 存在判定フラグ（OUT）
'*              ：ByRef xOutOldZei  : 存在判定フラグ（OUT）
'*              ：ByRef xOutFlgEq   : 同一性判定フラグ（OUT）
'*  戻り値      ：
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'************************************************************************
Dim xIdx			'一時INDEX
Dim xTenpoCd		'一時店舗CD
Dim xHiduke			'一時日付
Dim xMeisaiKingaku	'一時明細金額
Dim xMeisaiZeigaku	'一時明細消費税
Dim xTempFlg		'一時符号（明細区分=1(値引)なら-1）
	xOutGokei = 0
	xOutOldkei = 0
	xOutZeiKei = 0
	xOutFlgZei = False
	xOutOldZei = False
	xOutFlgEq = False
	Select Case agintFcSeikyuZeiTani
	Case 1	'FC請求消費税単位 ： 店舗/日
		If apstrTenpoCd = xOldstrTenpoCd And apstrHiduke = xOldstrHiduke Then
			xOutFlgEq = True
		End If
	Case 2	'FC請求消費税単位 ： 日
		If apstrHiduke = xOldstrHiduke Then
			xOutFlgEq = True
		End If
	Case 3	'FC請求消費税単位 ： 店舗/月
		If apstrTenpoCd = xOldstrTenpoCd Then
			xOutFlgEq = True
		End If
	Case 4	'FC請求消費税単位 ： 月
		xOutFlgEq = True
	End Select
	For xIdx = 0 to UBound(agWorkData,2)
		If CLng(agWorkData(IDX_GYONO,xIdx)) > 0 Then
			xTenpoCd = CStr(agWorkData(IDX_TENPOCD,xIdx))
			xHiduke = agWorkData(IDX_HIDUKE,xIdx)
			xMeisaiKingaku = CCur(agWorkData(IDX_MEISAIKINGAKU,xIdx))
			xMeisaiZeigaku = CCur(agWorkData(IDX_MEISAIZEIGAKU,xIdx))
			If CInt(agWorkData(IDX_MEISAIKUBUN,xIdx)) = 1 Then
				xTempFlg = -1
			Else
				xTempFlg = 1
			End If
			
			If agWorkData(IDX_GOKEIKUBUN,xIdx) = "0" and agWorkData(IDX_SEIKYUKUBUN,xIdx) <> "0" Then
				'合計区分：0（明細）
				Select Case agintFcSeikyuZeiTani
				Case 1	'FC請求消費税単位 ： 店舗/日
					If xTenpoCd = apstrTenpoCd And xHiduke = apstrHiduke Then
						xOutGokei = xOutGokei + (xTempFlg * xMeisaiKingaku)
					End If
					If xTenpoCd = xOldstrTenpoCd And xHiduke = xOldstrHiduke Then
						xOutOldkei = xOutOldkei + (xTempFlg * xMeisaiKingaku)
					End If
				Case 2	'FC請求消費税単位 ： 日
					If xHiduke = apstrHiduke Then
						xOutGokei = xOutGokei + (xTempFlg * xMeisaiKingaku)
					End If
					If xHiduke = xOldstrHiduke Then
						xOutOldkei = xOutOldkei + (xTempFlg * xMeisaiKingaku)
					End If
				Case 3	'FC請求消費税単位 ： 店舗/月
					If xTenpoCd = apstrTenpoCd Then
						xOutGokei = xOutGokei + (xTempFlg * xMeisaiKingaku)
					End If
					If xTenpoCd = xOldstrTenpoCd Then
						xOutOldkei = xOutOldkei + (xTempFlg * xMeisaiKingaku)
					End If
				Case 4	'FC請求消費税単位 ： 月
					xOutGokei = xOutGokei + (xTempFlg * xMeisaiKingaku)
					xOutOldkei = xOutOldkei + (xTempFlg * xMeisaiKingaku)
				End Select
			Else
				'合計区分：1（合計）
				If agWorkData(IDX_SEIKYUKUBUN,xIdx) = "0" Then
					'請求区分：0（仕入）⇒仕入消費税
					xOutZeiKei = xOutZeiKei + (xTempFlg * xMeisaiZeigaku)	'指定外消費税合計に加算
				Else
					'請求区分：1（入力）⇒請求消費税＋最終合計
					If agWorkData(IDX_KOUMOKU,xIdx) = "消費税" Then
						'請求消費税
						Select Case agintFcSeikyuZeiTani
						Case 1	'FC請求消費税単位 ： 店舗/日
							If xTenpoCd = apstrTenpoCd And xHiduke = apstrHiduke Then
								xOutFlgZei = True
								If xTenpoCd = xOldstrTenpoCd And xHiduke = xOldstrHiduke Then
									xOutOldZei = True
								End If
							Else
								If xTenpoCd = xOldstrTenpoCd And xHiduke = xOldstrHiduke Then
									xOutOldZei = True
								Else
									xOutZeiKei = xOutZeiKei + (xTempFlg * xMeisaiZeigaku)	'指定外消費税合計に加算
								End If
							End If
						Case 2	'FC請求消費税単位 ： 日
							If xHiduke = apstrHiduke Then
								xOutFlgZei = True
								If xHiduke = xOldstrHiduke Then
									xOutOldZei = True
								End If
							Else
								If xHiduke = xOldstrHiduke Then
									xOutOldZei = True
								Else
									xOutZeiKei = xOutZeiKei + (xTempFlg * xMeisaiZeigaku)	'指定外消費税合計に加算
								End If
							End If
						Case 3	'FC請求消費税単位 ： 店舗/月
							If xTenpoCd = apstrTenpoCd Then
								xOutFlgZei = True
								If xTenpoCd = xOldstrTenpoCd Then
									xOutOldZei = True
								End If
							Else
								If xTenpoCd = xOldstrTenpoCd Then
									xOutOldZei = True
								Else
									xOutZeiKei = xOutZeiKei + (xTempFlg * xMeisaiZeigaku)	'指定外消費税合計に加算
								End If
							End If
						Case 4	'FC請求消費税単位 ： 月
							xOutFlgZei = True
							xOutOldZei = True
						End Select
					End If
				End If
			End If
		End If
	Next
End Sub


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
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	Select Case apintMsgCd
	Case 1
		apstrMsg = "現在、他のユーザが請求締処理実行中です。終了までお待ちください<br>"
		apstrMsg = apstrMsg & "長時間終了しない場合は管理者にご連絡ください"
	Case 5
		apstrMsg = "請求処理対象が選択されていません"
	Case 6
		apstrMsg = "請求データが作成されました。請求金額の追加修正等ある場合は検索後入力してください"
	Case 7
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
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
			<br>
			<input type=button value="閉じる" style="WIDTH: 90px" onclick="parent.close()">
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

