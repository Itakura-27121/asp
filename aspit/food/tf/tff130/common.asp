<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tff130/const.asp"-->
<!--#INCLUDE FILE="../tff130/command_js.asp"-->
<!--#INCLUDE FILE="../tff130/common_js.asp"-->
<!--#INCLUDE FILE="../tff130/kensaku.asp"-->
<!--#INCLUDE FILE="../tff130/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tff130/title_js.asp"-->
<!--#INCLUDE FILE="../tff130/update.asp"-->
<!--#INCLUDE FILE="../tff130/update_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 共通初期処理
'*  備考        : 
'*  更新履歴    : Rev 12.12.6 新規作成 by 神田
'*              : Rev 14.9.9  デバイス判別修正 by 吉村
'*              : Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%

	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()
%>


<%
Sub asMain()


	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

	'ｴﾗｰｺｰﾄﾞの設定
	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'タイトル決定
	Select Case apstrPhase
		Case P_CON_PHASE_NEW, P_CON_PHASE_UPDATE
			apstrTitle = P_CON_TITLE_2
		Case Else
			apstrTitle = P_CON_TITLE_1
	End Select

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = 99
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(common.asp):" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If

	'検索部ﾃﾞｰﾀ取得
	If Not afMain_Kensaku() Then
		'DB接続解除
		Call cfCloseDatabase()
		Exit Sub
	End If
	Select Case apstrPhase
		Case P_CON_PHASE_NEW, P_CON_PHASE_UPDATE
			'新規画面・更新画面用データ取得
			If Not afMain_Update() Then
				'DB接続解除
				Call cfCloseDatabase()
				Exit Sub
			End If
	End Select

	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名      : Sub asCreateDefaultHtml()
'*  機能概要    : 初期表示画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.12.6 新規作成 by 神田
'*              : Rev 14.9.9  デバイス判別修正 by 吉村
'*              : Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xWidthStyle
Dim xWidthStyle2
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'スマートフォン
        xWidthStyle  = "width:93%;"
        xWidthStyle2 = "width:95%;"
    Else
        'PC・タブレット
        xWidthStyle  = "width:600px;"
        xWidthStyle2 = "width:800px;"
    End If
    If cfEqDeviceType(G_CON_DEVICE_VX_100) Then
        'VX-100
        xWidthStyle  = "width:600px;"
        xWidthStyle2 = "width:600px;"
    End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<!-- SmartPhone -->
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%End If%>
<%
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()

'* 共通関数Include *
Call csGetCookie
Call csSetCookie
%>

<%
'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asJavaScript_Command()
	Call asJavaScript_Common()
	Call asJavaScript_Title()
	Select Case apstrPhase
		Case P_CON_PHASE_NEW, P_CON_PHASE_UPDATE
			Call asJavaScript_Update()
		Case Else
			Call asJavaScript_Kensaku()
	End Select
End If
%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script language="javascript">
<!--
	history.forward(); 
//-->
</script>
<link rel="StyleSheet" type="text/css" href="<%= TF_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tff130/tff130.css">
<title><%= apstrTitle %></title>
</head>


<body>

<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tff130/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="<%=xWidthStyle%>">
		<!--#INCLUDE FILE="../tff130/title.asp"-->
	</div>

</div>


<div class="divMain" id="divKensakuMeisai">
<%	If apintErrCd = 0 Then%>

<%		Select Case apstrPhase
			Case P_CON_PHASE_NEW, P_CON_PHASE_UPDATE
			'更新画面%>
			<%'更新部(登録処理用)%>
			<div id="divKoushinForTouroku" class="nodisp" style="width:100%;"></div>
			<%'更新部(画面用)%>
			<div id="divUpdateFrame" style="<%=xWidthStyle2%>height:auto;">
<%				Call asMakeHtml_Update()%>
			</div>
<%			Case Else
			'検索部%>
			<div id="divKensakuFrame" class="divKensakuFrame" style="<%=xWidthStyle%>height:auto;">
<%				Call asMakeHtml_Kensaku()%>
			</div>
<%		End Select
	Else
	'ｴﾗｰ時
		Call asMakeErrorHtml()
	End If%>

	<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	<div id="divMeisaiForPDF" class="nodisp" style="<%=xWidthStyle2%>"></div>

	<%'明細部%>
	<div id="divMeisai_jouken" style="<%=xWidthStyle2%>height:auto;"></div>
	<div id="divMeisai_meisai" style="<%=xWidthStyle2%>height:auto;"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>

<%
Call csCommonDivHtml()			'共通使用div読込み用
If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	Call csCreateTenpoSearchHtml()			'【POPUP】店舗検索画面(PC・タブレット)
Else
	Call csCreateTenpoSearchHtml_NoFrame()	'【POPUP】店舗検索画面(スマホ)
End If
%>

</div>

<%'hidden項目%>
<form name="frmCommon" action="default.asp" method="post" onsubmit="return false();">
	<input type="hidden" name="processing">
	<%'現在のフェーズ%>
	<input type="hidden" id="idNowPhase" value="<%=CStr(Trim(Request("processing")))%>">
	<%'選択伝票情報%>
	<input type="hidden" name="hidUpdKigyoCode"  value="<%=CStr(Trim(Request("hidUpdKigyoCode")))%>">
	<input type="hidden" name="hidUpdTenpoCode"  value="<%=CStr(Trim(Request("hidUpdTenpoCode")))%>">
	<input type="hidden" name="hidUpdDenpyoCode" value="<%=CStr(Trim(Request("hidUpdDenpyoCode")))%>">
	<input type="hidden" name="hidUpdKounyuDate" value="<%=CStr(Trim(Request("hidUpdKounyuDate")))%>">
	<%'引継検索条件情報%>
	<input type="hidden" name="hidKenDateFrom" value="<%=CStr(Trim(Request("hidKenDateFrom")))%>">
	<input type="hidden" name="hidKenDateTo"   value="<%=CStr(Trim(Request("hidKenDateTo")))%>">
	<input type="hidden" name="hidKenKigyoCd"  value="<%=CStr(Trim(Request("hidKenKigyoCd")))%>">
	<input type="hidden" name="hidKenTenpoIdx" value="<%=CStr(Trim(Request("hidKenTenpoIdx")))%>">
	<input type="hidden" name="hidKenName"     value="<%=CStr(Trim(Request("hidKenName")))%>">
	<input type="hidden" name="hidKenNumFrom"  value="<%=CStr(Trim(Request("hidKenNumFrom")))%>">
	<input type="hidden" name="hidKenNumTo"    value="<%=CStr(Trim(Request("hidKenNumTo")))%>">
	<input type="hidden" name="hidKenKakunin"  value="<%=CStr(Trim(Request("hidKenKakunin")))%>">
	<input type="hidden" name="hidKenJigyosha"  value="<%=CStr(Trim(Request("hidKenJigyosha")))%>">
	<%'引継明細条件情報%>
	<input type="hidden" name="hidMeiSelectBox" value="<%=CStr(Trim(Request("hidMeiSelectBox")))%>">
	<%'戻るボタン表示フラグ%>
	<input type="hidden" name="hidBackFlag"     value="<%=cfIIf(CStr(Trim(Request("hidBackFlag")))="", False, CStr(Trim(Request("hidBackFlag"))) )%>">
	<%'明細変更チェックフラグ%>
	<input type="hidden" name="hidHenkouFlag">
	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>

</body>
</html>
<%
End Sub
%>
