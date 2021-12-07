<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 出荷単価変更対象の一覧表示
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'*              : 2018/09/27 食材情報ラベル名修正  by 石川
'*              : Rev 18.12.18  【保守対応】業者条件追加(help-3511) by tamura
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>食材別出荷入力</title>
</head>

<script Language="JavaScript">
<!--

history.forward(); 

//更新実行中のコマンド画面の変更処理(検索データ有り) → 検索・更新ボタン使用不可
function CommandWait()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
}
//検索実行後のコマンド画面の変更処理(検索データ有り) → 検索・更新ボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し) → 検索ボタン使用可能・更新ボタン使用不可
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraTitle.document.frmKensaku.hidTanChgFlg.value = 0
}
//-->
</script>

<%
Const USE_TIMER = False	'性能調査有効フラグ
'グローバル定数定義
Const STATE_UPDATE_END	= 0		'正常終了
Const STATE_UPDATE_NONE	= 1		'正常終了(対象なし)
Const STATE_UPDATE_END2	= 2		'正常終了(更新対象外データあり)
Const STATE_UPDATE_WAIT	= 10	'処理実行中
Const STATE_UPDATE_ERR	= 99	'異常終了

'グローバルSession変数定義
Dim agstrUserId			'ユーザID

'グローバルRequest変数定義
Dim agintKigyoCd		'企業CD(me)
Dim agintEigyosyoCd		'店舗CD(me)
Dim agintHyoujiKensu	'表示件数
Dim aglngSelectKigyo	'選択企業CD
dim aglngHaisoG
dim aglngHaisoR

'グローバル変数定義
Dim agintDenpyoSeigyoKubun	'伝票制御区分
Dim agstrSystemDate		'システム日付
Dim agstrCreateDateTime	'ワーク作成日時（検索用キー）
Dim agstrDate			'納品日
Dim agintTaisyou		'対象(相場品一覧 or 食材単品)
Dim aglngShokuzaiCd		'食材CD
Dim agintKensu			'表示中ページの明細件数
Dim agRcdNumber			'検索開始レコード位置(IN/OUT)
Dim agintPhase			'フェイズ

Dim agWorkResult		'ワークデータ検索結果戻り値
Dim agWorkCount			'ワークデータレコード数(OUT)
Dim agWorkData()		'検索結果
Dim agintSyoriResult	'更新処理ステータス
	
	'メイン
	Call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	'システム日付
	agstrSystemDate = cfSetDatetime()
	'ユーザID
	agstrUserId = Session("LogonID")
	'企業CDセット(仕入先CD)
	agintKigyoCd = Request("hidKigyoCd")
	'店舗CDセット(仕入先営業所CD)
	agintEigyosyoCd = Request("hidEigyosyoCd")
	'表示件数
	agintHyoujiKensu = Request("selKensu")
	'出荷先企業CDセット
	aglngSelectKigyo = Request("hidselKigyo")
	'納品日セット
	agstrDate = Request("hidDate")
	'対象(相場品一覧 or 食材単品)
	agintTaisyou = Request("hidTaisyou")
	'食材検索にて選択した食材CD
	aglngShokuzaiCd = Request("hidShokuzaiCd")
	
	'配送
	aglngHaisoG = Request("hidHaisoG")		'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
	aglngHaisoR = Request("hidHaisoR")		'配送ﾙｰﾄCD	
	
	'表示中ページの明細件数
	agintKensu = Request("hidKensu")
	'ワーク作成日時（検索用キー：初回のワーク作成時以外はPOSTデータから取得）
	agstrCreateDateTime = Request("hidNowYMDHNS")
	If agstrCreateDateTime="" Then
		agstrCreateDateTime = cfSetDatetime()
	End If
	'フェイズ
	agintPhase  = CInt(Request("hidPhase"))
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．フェーズ毎の処理分岐
	Select Case agintPhase
	Case 0
		'@@@@@@@@@@@@@@@@@@@@@@ 初回時(検索実行)
		' WJ_出荷単価一括更新のSELECT
		If Not(afGetWkData) Then
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False,agstrSystemDate)
			End If
			Call cfCloseDatabase
			Exit Sub
		End If

	End Select

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．HTML文作成
	Select Case agintPhase
	Case 0,1	'初回時(検索実行),改ページ時
		Call asEditHTML

	End Select

	
End Sub


Function afGetWkData
'************************************************************************
'*  関数名      : Function afGetWkData()
'*  版数        : 001
'*  機能概要    : ワークテーブルWJ_出荷単価一括更新のデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴　  : 2009/02/24 Ver 001 版数を001とする  by 片平
'*              : Rev 18.12.18  【保守対応】業者条件追加(help-3511) by tamura
'************************************************************************
Dim xSql			'SQL文
Dim xPageHoukou		'ページ遷移方向
	
	afGetWkData = False
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	If xPageHoukou = "" Then
		xPageHoukou = 0	'初回
	End If
	'検索開始レコード位置設定
	agRcdNumber = Request("hidRcdNumber")
	
	'SQL文
	xSql = "SELECT M_業者企業食材.業者食材CD,M_業者企業食材.業者食材名称,M_業者企業食材.規格,M_発注単位.単位名称,M_業者企業食材.発注入数,M_在庫単位.単位名称"
	xSql = xSql & ",M_業者企業食材.業者食材CD,M_業者企業食材.食材ID,M_業者企業食材.業者CD "
	xSql = xSql & " FROM M_業者企業食材 WITH(NOLOCK) "
	xSql = xSql & " LEFT JOIN M_単位 M_発注単位 WITH(NOLOCK) "
	xSql = xSql & " ON M_業者企業食材.発注単位=M_発注単位.単位CD "
	xSql = xSql & " LEFT JOIN M_単位 M_在庫単位 WITH(NOLOCK) "
	xSql = xSql & " ON M_業者企業食材.単価単位=M_在庫単位.単位CD "	
	xSql = xSql & " WHERE 業者CD = " & Session("wk_ComCD") 
	if aglngSelectKigyo = "NOSELECT" then
		xSql = xSql & " AND M_業者企業食材.取扱終了日 > '0000/00/00' and M_業者企業食材.二次店仕入先CD = '0' and M_業者企業食材.業者食材CD = '" & aglngShokuzaiCd & "' "
	else
		xSql = xSql & " AND M_業者企業食材.企業CD = '" & aglngSelectKigyo & "' and M_業者企業食材.取扱終了日 > '0000/00/00' and M_業者企業食材.二次店仕入先CD = '0' and M_業者企業食材.業者食材CD = '" & aglngShokuzaiCd & "' "
	end if


	
	'検索実行
	agWorkResult = cfMkSearchTbl(xSql,xPageHoukou,CInt(agintHyoujiKensu),agRcdNumber,agWorkCount,agWorkData,False)
	Select Case agWorkResult
	Case SQL_NG
	'エラー時の処理
		Response.Write vbCRLF & "<!--" & xSql & "-->"
		Call asDisplayMsg(1001)
		Exit Function
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理,他ユーザからのデータ削除時の処理
		'検索データ総数設定
		Call asDisplayMsg(2001)
		Exit Function
	End Select
	
	afGetWkData = True
	
End Function


Sub asEditHTML()
'************************************************************************
'*  関数名      : asEditHTML()
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'*              : 2018/09/27 食材情報ラベル名修正  by 石川
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータ可視スタイル
Dim xVisibleBtnNext		'前のデータ可視スタイル
Dim xIdx				'一時INDEX
Dim xstrSoubahinKbn		'一時値（相場品区分）
Dim xstrZenTankaColor	'文字色（前回単価用）
Dim xstrZenTankaValue	'一時値（前回単価用）
Dim xstrKonTankaColor	'文字色（今回単価用）
Dim xstrKonTankaValue	'一時値（今回単価用）
	
	' 現在ページ
	xPage = agRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (agWorkCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	If agWorkResult=BUTTON_NEXT Or agWorkResult=BUTTON_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If agWorkResult=BUTTON_BACK Or agWorkResult=BUTTON_NONE Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
%>
<script Language="JavaScript">
<!--
//前のデータ
function movePrev() {
	if (parent.fraCommand.KousinChk()==false) {
		return false;
	}
	frmList.hidPhase.value=1;
	frmList.hidKensakuHoukou.value=2;
	frmList.submit();
}
//次のデータ
function moveNext() {
	if (parent.fraCommand.KousinChk()==false) {
		return false;
	}
	frmList.hidPhase.value=1;
	frmList.hidKensakuHoukou.value=1;
	frmList.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmList.hidPhase.value=1;
	frmList.hidKensakuHoukou.value=1;
	frmList.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmList.submit();
}
-->
</script>
<body onload="CommandRedrawOK();frmMeisai.submit();">
	
	<table WIDTH="827px" ALIGN="center">
	<tr><td style="color: #0033CC; font-weight: bold;">&lt;&lt;食材情報&gt;&gt;</td></tr>
	</table>
	<table WIDTH="827px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0"
	 BORDERCOLOR="<% = REFER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = REFER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="24px">
		<td WIDTH="" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">食材ｺｰﾄﾞ</font></td>
		<td WIDTH="230px" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">食材名称</font></td>
		<td WIDTH="230px" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">規格</font></td>
		<td WIDTH="70px" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">発注単位</font></td>
		<td WIDTH="70px" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">発注入数</font></td>
		<td WIDTH="70px" ALIGN="center" BGCOLOR="<% = REFER_TABLE_TITLE %>"><font color="white">単価単位</font></td>		
	</tr>
	<!--  **** 下フレームにsubmit ***** <form action="list.asp" method="post" name="frmList" target="fraList" onsubmit="return false">-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
<%
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	'取得レコード分のHTML出力
	For xIdx = 0 To 0	
		'相場品区分名の取得
		Select Case agWorkData(3,xIdx)
		Case "2"
			xstrSoubahinKbn = "相場品"
		Case Else
			xstrSoubahinKbn = "&nbsp;"
		End Select


%>	<tr BGCOLOR="<% = REFER_TABLE_FIELD %>" HEIGHT="24px">
		<!--業者食材CD-->
		<td align="center">
			<% = agWorkData(0,xIdx) %>
			<input type="hidden" name="hidGSyokuCD<%=xIdx%>" value ="<% = agWorkData(0,xIdx) %>">
		</td>
		<!--業者食材名-->
		<td align="center">
			<% =agWorkData(1,xIdx) %>&nbsp;
		</td>
		<!--規格-->
		<td align="center">
			<% =agWorkData(2,xIdx) %>&nbsp;
		</td>
		<!--発注単位-->
		<td align="center">
			<font color="<% =xstrZenTankaColor %>"><% =agWorkData(3,xIdx) %></font>
		</td>
		<!--発注入数-->
		<td align="center">
			<font color="<% =xstrKonTankaColor %>"><% =agWorkData(4,xIdx) %></font>
		</td>
		<!--単価単位-->
		<td align="center">
			<font color="<% =xstrZenTankaColor %>"><% =agWorkData(5,xIdx) %></font>
		</td>

		<input type="hidden" name="hidWKKigyoCd<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKShiireCd<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidKSyokuCD<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKHKTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKHSTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKZHKTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKZHSTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKGHKTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKGHSTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKGZHKTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKGZHSTanka<%=xIdx%>" value="<%=agWorkData(8,xIdx)%>">
		
	</tr>
<%
	Next
	Call cfCloseDatabase
%>	<input type="hidden" name="selKensu" value="<%=request("selKensu")%>">
	<input type="hidden" name="hidKensu" value="<%=xIdx%>">
	<input type="hidden" name="hidNowYMDHNS" value="<% =agstrCreateDateTime %>">
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou") %>">
	<input type="hidden" name="hidRcdNumber" value="<% =agRcdNumber %>">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidKigyoCd" value="<%=agintKigyoCd%>">
	<input type="hidden" name="hidEigyosyoCd" value="<%=agintEigyosyoCd%>">
	<input type="hidden" name="hidselKigyo" value="<%=aglngSelectKigyo%>">
	<input type="hidden" name="hidHaisoG" value="<%=aglngHaisoG%>">	
	<input type="hidden" name="hidHaisoR" value="<%=aglngHaisoR%>">
	<input type="hidden" name="hidDate" value="<%=agstrDate%>">
	<input type="hidden" name="hidShokuzaiCd" value="<%=aglngShokuzaiCd%>">
	
	</form>
	</table>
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
'*  更新履歴　  : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim apstrMsg
Dim apstrInitialize

	Select Case apintMsgCd
	Case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	Case Else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			apstrMsg = "検索データはありませんでした"
		Else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
	
%>
<body onload="CommandRedrawNone()">
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
<%
	'未使用かもしれないが、既存互換で処理を残す
	If (apintMsgCd >= 0 And apintMsgCd < 1000) Then
%>	<form name="frmState" action="list.asp" target="fraList" method="post">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidNowYMDHNS" value="<%=agstrCreateDateTime%>">
	</form>
<%
	End if
%></body>
</html>
<%
End Sub
%>

