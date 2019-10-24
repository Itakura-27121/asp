<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->

<!--#INCLUDE FILE="../tar280/default_js.asp"-->
<!--#INCLUDE FILE="../tar280/error.asp"-->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 共通処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.11 新規作成 by 神田
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "店舗別日次予実表"

Const P_CON_HONBU = "TAR280" 'プログラムID(本部、店舗)
Const P_CON_SEE   = "TAR281" 'プログラムID(ジー)
Const P_CON_SOR   = "TAR282" 'プログラムID(ザー)
Const P_CON_SVR   = "TAR283" 'プログラムID(SVR)

'Phaseの定数
Const P_CON_PHASE_PREVIEW    = "1"	'プレビュー
Const P_CON_PHASE_SEARCH     = "3"	'検索実行
Const P_CON_PHASE_CHANGEPAGE = "4"	'ページ遷移
Const P_CON_PHASE_PDFALL     = "5"	'全店舗PDF出力
Const P_CON_PHASE_PDFSELECT  = "6"	'選択店舗PDF出力

'【タイトル】
Dim apstrTitle
	

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 1003
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'対象期間区分値
Const P_CON_KIKANSHITEI_GATSUDO = 1       '月度
Const P_CON_KIKANSHITEI_RANGE   = 2       '日付範囲指定

'前年対比区分値
Const P_CON_ZENNENNTAIHI_DATE       = 1   '同日
Const P_CON_ZENNENNTAIHI_YOUBI      = 2   '同曜日

'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR

Dim apintErrCd
Dim apintShoriMode

'■変数宣言(デバッグモード)
Dim apblnDebugMode			'デバッグモード
'デバッグモード設定
	apblnDebugMode = False
	apblnDebugMode = (Request.ServerVariables("SERVER_NAME") = "cos100" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev2008"))
'	apblnDebugMode = True	'リリース前にはこの行コメントアウト

'【ログ出力用名称】
Dim apstrLogName

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType

Sub asMain()


	'セッションの値設定
	Call cfSessionSet

	'詳細分析ボタン用共通処理
	Call asMakeMain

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
    apintTenpoKbn	  = 0
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	If apblnDebugMode Then
	    apstrLogName = SESSION("PROCID") & "_DebugMode"
    Else
	    apstrLogName = SESSION("PROCID")
    End If
	
	'DB接続
	If cfConnectDatabase Then
	    '表示タイトル設定
	    apstrTitle = P_CON_TITLE
	    apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnDebugMode)
	Else
        apintErrCd = 99
    End If
    
    'DB接続解除
	Call cfCloseDatabase
    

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
'*  更新履歴　　: Rev 11.8.11 新規作成 by 神田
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
'JavaScript定義は</body>の下に移動
'* 共通CSSインクルードを行うHTMLヘッダ文を作成 *
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<title><%= P_CON_TITLE %></title>
</head>


<body>
<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tar280/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:840px;">
		<!--#INCLUDE FILE="../tar280/title.asp"-->
	</div>

</div>

<div class="divMain">

<%If apintErrCd = 0 Or apintErrCd = 4 Then%>
	<%'検索部%>
	<div id="divKensaku" style="width:840px;">
		<div id="divKensakuFrame" class="divKensakuFrame">
			<%Call asMakeKensakuHtml()%>
		</div>
	</div>
<%End If%>

<%If apintErrCd <> 0 Then
  'ｴﾗｰ時
		Call asMakeErrorHtml()
  Else%>

	<%'明細部%>
	<div id="divMeisai">
		<div id="divMeisai_jouken" style="width:840px;"></div>
		<div id="divMeisai_meisai"></div>
	</div>

	<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	<div id="divMeisaiForPDF" style="width:100%;"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

<%End If%>

</div>

<%
Call csDetailAnalyzeDivHtml()	'詳細分析

Call csCommonDivHtml()			'共通使用div読込み用
Call csCreateTenpoSearchHtml	'【POPUP】店舗検索画面

%>

</div>
</body>
<%
'JavaScript定義
'* 共通処理Include *
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
'* TA共通処理Include *
Call csIncludeCommonJavascript_Ta()

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()
'* 詳細分析Include *
Call csIncludeDetailAnalyzeJavascriptHtmlHeader()
'* 共通関数Include *
Call csFixKeyCookie
Call csSetFixKeyCookieDdown
'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asTar280JavaScript()
End If

%>
</html>
<%
End Sub

Sub asOutputDebugModeSqlLogTxt(ByVal vPlaceName, ByVal vSql)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*					: vSql：SQL
'************************************************************************
	If apblnDebugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & vSql, "Debug", SESSION("PROCID"))
	End If
End Sub
%>
