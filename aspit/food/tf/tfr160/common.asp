<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->

<!--#INCLUDE FILE="../tfr160/command_js.asp"-->
<!--#INCLUDE FILE="../tfr160/common_js.asp"-->
<!--#INCLUDE FILE="../tfr160/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tfr160/title_js.asp"-->
<!--#INCLUDE FILE="../tfr160/error.asp"-->


<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "小口現金出納帳"

Const P_CON_HONBU = "TFR160" 'プログラムID(本部、店舗)
Const P_CON_SEE   = "TFR161" 'プログラムID(ジー)
Const P_CON_SOR   = "TFR162" 'プログラムID(ザー)
Const P_CON_SVR   = "TFR163" 'プログラムID(SVR)

'Phaseの定数
Const P_CON_PHASE_DEFAULT    = "0"	'初期表示
Const P_CON_PHASE_PREVIEW    = "1"	'プレビュー
Const P_CON_PHASE_DOWNLOAD   = "2"	'ダウンロード
Const P_CON_PHASE_SEARCH     = "3"	'検索実行
Const P_CON_PHASE_CHANGEPAGE = "4"	'ページ遷移
Const P_CON_PHASE_PDFALL     = "5"	'全店舗PDF出力
Const P_CON_PHASE_PDFSELECT  = "6"	'選択店舗PDF出力

Dim apintPhase			'Phase

Dim apintErrCd
Dim apstrDownloadFileName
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


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	apintPhase        = P_CON_PHASE_DEFAULT

	'検索部ﾃﾞｰﾀ取得
	If Not afKensakuMain() Then Exit Sub

End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名　　　: Sub asCreateDefaultHtml()
'*  機能概要　　: 初期表示画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()
'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 共通関数Include *
Call csGetCookie
Call csSetCookie
%>

<%
'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asCommandJavaScript()
	Call asCommonJavaScript()
	Call asKensakuJavaScript()
	Call asTitleJavaScript()
End If
%>

<link rel="StyleSheet" type="text/css" href="<%= TF_CSS %>">
<title><%= P_CON_TITLE %></title>
</head>

<body>
<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tfr160/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:520px;">
		<!--#INCLUDE FILE="../tfr160/title.asp"-->
	</div>

</div>

<div class="divMain" id="divKensakuMeisai">

<%If apintErrCd = 0 Then%>
	<%'検索部%>
	<div id="divKensaku" style="width:520px;">
		<div id="divKensakuFrame" class="divKensakuFrame">
			<%Call asMakeKensakuHtml()%>
		</div>
	</div>
<%End If%>

	<div id="divError" class="nodisp" style="width:100%;">
<%If apintErrCd <> 0 Then
  'ｴﾗｰ時
		Call asMakeErrorHtml()
End If%>
	</div>

	<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	<div id="divMeisaiForPDF" class="nodisp" style="width:100%;"></div>

	<%'明細部(ダウンロード用)%>
	<div id="divMeisaiDownload" class="nodisp" style="width:100%;"></div>

	<%'明細部%>
	<div id="divMeisai_jouken"></div>
	<div id="divMeisai_meisai"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>

<%
Call csCommonDivHtml()			'共通使用div読込み用
Call csCreateTenpoSearchHtml	'【POPUP】店舗検索画面
%>

</div>
</body>
</html>
<%
End Sub
%>
