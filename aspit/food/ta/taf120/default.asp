<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 23.2.28-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->

<!--#INCLUDE FILE="../taf120/kensaku.asp"-->
<!--#INCLUDE FILE="../taf120/meisai.asp"-->
<!--#INCLUDE FILE="../taf120/kensaku_js.asp"-->
<!--#INCLUDE FILE="../taf120/meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.20  新規作成 by 神田
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 15.8.26  内税消費税の減算を削除  by 樋野
'*                : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*                : Rev 23.1.20  V2A9-428 NECﾓﾊﾞｲﾙの時間別売上ｴﾗｰの対応（s-1193）by メーダーヴィ
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
	Response.Charset = "Shift_JIS"
	SESSION("PROCID") = "TAF120"

'◆◆定数宣言◆◆
Const P_CON_TITLE = "売上時間別入力"
Const P_CON_URL   = "../TAF110/default.asp"

'◆◆変数宣言◆◆
Dim apStrStartMode		'開始モード
Dim apintErrCd			'エラーコード
Dim apintKensakuFlg		'検索画面表示ﾌﾗｸﾞ(0:表示 1:非表示)
Dim apintFcMode			'FCモード (0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apintShoriMode		'処理モード (0:初期表示時 / 1:『検索実行』押下時 / 2:『更新』押下時)

'SESSION情報
Dim aplngKigyoCd		'ﾛｸﾞｲﾝ企業CD
Dim aplngTenpoCd		'ﾛｸﾞｲﾝ店舗コード
Dim apstrLogonUserId	'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apstrSysDate		'ｼｽﾃﾑ日付取得(yyyy/mm/dd)

'☆☆ 画面遷移用変数 ☆☆
Dim apstrCookieCount	'Cookie特定用カウント
Dim apstrDispCount		'画面遷移数特定用カウント
Dim apstrKensakuOn		'検索実行確認ﾌﾗｸﾞ(自画面用)
Dim apstrSeniMotoURL	'遷移元URL
'Cookie取得変数
Dim apstrCookieURL		'Cookie遷移元URL
Dim apstrNextSearchExecuteFlg	'検索実行確認ﾌﾗｸﾞ(画面遷移用)

'検索部取得変数
Dim apstrKitenDay		'基点日
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintNendoFlg		'年度ﾌﾗｸﾞ
Dim apingGetsudoFlg		'月度ﾌﾗｸﾞ
Dim apstrKessanMonth	'決算月
Dim apstrKessanDate		'決算日
Dim apstrDateGetsudoFrom'対象期間月度FROM
Dim apstrDateGetsudoTo	'対象期間月度TO
Dim apstrDatePastFrom	'対象期間先月度FROM
Dim apstrDatePastTo		'対象期間先月度TO

'引継変数
Dim aplngSelTenpo		'選択店舗CD
Dim aplngSelIndx		'選択店舗Index
Dim apstrSelTenpoName	'選択店舗名称
Dim apstrSelUriage		'選択売上日
Dim aplngResetTenpoIdx	'Reset用店舗Index
Dim apstrResetUriage	'Reset用売上日

'明細表示変数
Dim apstrUriKihonData()	'売上基本ﾃﾞｰﾀ配列
Dim apstrTimeData()		'時間売上ﾃﾞｰﾀ配列
Dim aplngSouUriage		'A_日別売上F(総売上)
Dim aplngJunUriage		'A_日別売上F(純売上)
Dim aplngHibetsuSum		'A_日別売上F(合計)
Dim aplngHibetsuKumi	'A_日別売上F(組数)
Dim aplngHibetsuKyaku	'A_日別売上F(客数)
Dim apblnIsInputable	'入力可能ﾌﾗｸﾞ(True:入力可 False:入力不可)
Dim apintDataExistFlg	'日報ﾃﾞｰﾀ存在ﾌﾗｸﾞ(0:ﾃﾞｰﾀ無し 1:ﾃﾞｰﾀ有り)

'登録変数
Dim aplngKoushin()		'更新ﾃﾞｰﾀ配列
Dim apintTimeCnt		'時間帯数
Dim apstrTourokuSysDate	'更新日付

%>

<%


	'ﾃﾞｰﾀ取得
	Call asGetDataMain()

	'DB接続解除
	Call cfCloseDatabase

	'画面表示
	Call asCreateDefaultHtml()

%>

<%
Sub asGetDataMain()
'************************************************************************
'*  関数名　　　: asGetDataMain()
'*  機能概要　　: ﾒｲﾝ処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xBackFlg
Dim xKensakuArray


	'---------------------
	'--- ｾｯｼｮﾝﾁｪｯｸ処理 ---
	'---------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))


	'------------------
	'--- 変数の設定 ---
	'------------------
	'共通変数の設定・初期化
	apStrStartMode = CStr(Request("hidStartMode"))
	apintErrCd     = 0
	apintShoriMode = 0
	apintFcMode    = CInt(Right(Session("PROCID") ,1))
	apintTenpoKbn  = 0
	apintShoriMode = Request("hidShoriMode")
	If Cstr(apintShoriMode) = "" Then
		apintShoriMode = 0
	End If

	'SESSION情報
	aplngKigyoCd = Session("wk_ComCD")		'ﾛｸﾞｵﾝ企業CD
	aplngTenpoCd = Session("wk_BrcCD")		'ﾛｸﾞｵﾝ店舗CD
	apstrLogonUserId = Session("LogonId")	'ﾛｸﾞｵﾝﾕｰｻﾞID
	
	apstrSysDate = Left(cfSetDatetime(),10)	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrTourokuSysDate = cfSetdatetime()

	'引継項目のｾｯﾄ
	aplngSelIndx   = Request("selTenpo")
	apstrSelUriage = Request("Taisyo_Year") & "/" & Request("Taisyo_Month") & "/" & Request("Taisyo_Day")
	aplngSelTenpo  = Request("hidSelTenpoCd")		'引継店舗CD
	apstrSelTenpoName = Request("hidSelTenpoName")	'引継店舗名称
	If Cstr(aplngSelIndx) = "" Then
		'初期値
		aplngSelIndx = 0
	End If
	If Request("Taisyo_Year") = "" Or Request("Taisyo_Month") = "" Or Request("Taisyo_Day") = "" Then
		'初期値はｼｽﾃﾑ日付
		apstrSelUriage = apstrSysDate
	End If
	apintDataExistFlg = 0


	'------------------------------
	'☆☆ 画面遷移時変数を取得 ☆☆
	'------------------------------
	'ｶｳﾝﾄ取得関数実行（画面遷移処理）
	Call cfMoveCount(apstrCookieCount,apstrDispCount)
	'戻りﾌﾗｸﾞ取得
	If Cstr(Request("hidBackflg")) <> "" Then
	    xBackFlg = Request("hidBackflg")
	Else
	    xBackFlg = 0
	End If
	'検索実行ﾌﾗｸﾞ(自画面用)取得
	If Request("hidKensakuOn") <> "" Then
	    apstrKensakuOn = Request("hidKensakuOn")
	Else
	    apstrKensakuOn = 0
	End If
	'初期値
	apstrNextSearchExecuteFlg = 0
	'遷移回数が1回以上(遷移している)場合、検索用Cookieから設定値を取得
	If Cstr(Request("hidDispCount")) <> "" Then

		'Cookieより検索条件・各設定値を取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xKensakuArray)

		apstrCookieURL = xKensakuArray("hidSeniMot")	'遷移元URL

		'初期表示時、検索実行確認ﾌﾗｸﾞ・検索条件を取得
		If CStr(Request("hidShoriMode")) = "" Then

			If Cstr(xKensakuArray("nextSearchExecuteFlg")) <> "" then 
				apstrNextSearchExecuteFlg = xKensakuArray("nextSearchExecuteFlg")	'検索実行確認ﾌﾗｸﾞ(画面遷移用)
			End If

			If Cstr(xKensakuArray("MeisaiselTenpo")) <> "" Then
				aplngSelIndx   = xKensakuArray("MeisaiselTenpo")'選択店舗CD
				aplngSelIndx   = cfGetLogonTenpoIndex(apintFcMode, aplngKigyoCd, aplngSelIndx, apstrLogonUserId, true)	'選択店舗Index
			End If
			If Cstr(xKensakuArray("selFromYear")) <> "" And Cstr(xKensakuArray("selFromMonth")) <> "" And Cstr(xKensakuArray("selFromDay")) <> "" Then
				apstrSelUriage = xKensakuArray("selFromYear") & "/" & cfZeroFmt(xKensakuArray("selFromMonth"),2) & "/" & cfZeroFmt(xKensakuArray("selFromDay"),2)
			End If
		End If
	End If
	'遷移元URLの取得
	Call csSetBackURL(apstrKensakuOn , xBackFlg , apstrCookieURL , P_CON_URL , apstrSeniMotoURL)
	'前画面からの遷移時
	If Cstr(apstrNextSearchExecuteFlg) = "1" Then
		'検索したものと見なし、ﾌﾗｸﾞを立てる
		apintShoriMode = 1
		apstrKensakuOn = 1
	End If

	'Resetﾎﾞﾀﾝ押下用変数
	aplngResetTenpoIdx = Request("hidResetTenpoIdx")	'Reset用店舗Index
	apstrResetUriage   = Request("hidResetUriage")		'Reset用売上日
	If Cstr(aplngResetTenpoIdx) = "" Then
		aplngResetTenpoIdx = aplngSelIndx
	End If
	If Cstr(apstrResetUriage) = "" Then
		apstrResetUriage   = apstrSelUriage
	End If


	'--------------
	'--- DB接続 ---
	'--------------
	If cfConnectDatabase = False Then
		apintErrCd = 99
		Exit Sub
	End If


	'------------------------
	'--- 検索部のﾃﾞｰﾀ取得 ---
	'------------------------
	If Not afKensakuMain() Then Exit Sub


	'----------------------------------------------------
	'--- 他画面から遷移時、検索条件の範囲が妥当かﾁｪｯｸ ---
	'----------------------------------------------------
	If Cstr(apstrNextSearchExecuteFlg) = "1" Then
		'①売上日の妥当性ﾁｪｯｸ
		If apstrSysDate < apstrSelUriage Then
			apintErrCd = 3
			Exit Sub
		End If
		If Cstr(Session("ComType")) <> CON_ASPIT Then
			'管理者以外で他画面から遷移時
			If Cint(xKensakuArray("selFromYear")) < Cint(Left(apstrDateGetsudoFrom,4)) - URIAGE_YEARRANGE_INPUT Or _
			   Cint(Left(apstrDateGetsudoTo,4)) < Cint(xKensakuArray("selFromYear")) Then
				apintErrCd = 3
				Exit Sub
			End If
		End If

		'②店舗の妥当性ﾁｪｯｸ
		Select Case cfJudgeHeitenTenpo(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, aplngSelIndx, False)
			Case SQL_NG
				'ｴﾗｰ
				apintErrCd = 99
				Exit Sub
			Case SQL_DATA_NONE
				'閉店店舗
				apintErrCd = 6
				Exit Sub
			Case SQL_SUCCESS
				'閉店店舗でない
		End Select
	End If


	'------------------------
	'--- 明細部のﾃﾞｰﾀ取得 ---
	'------------------------
	If Cstr(apintShoriMode) = "1" Then
		If Not afMeisaiMain() Then Exit Sub
	End If
	

	'----------------
	'--- 更新処理 ---
	'----------------
	If Cstr(apintShoriMode) = "2" Then
		If Not afTourokuMain() Then Exit Sub
	End If


End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名　　　: Sub asCreateDefaultHtml()
'*  機能概要　　: 初期表示画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xTitleStyle		'ﾀｲﾄﾙ部のstyle
Dim xKensakuStyle	'検索部のstyle
Dim xMeisaiStyle	'明細部のstyle


	'検索画面表示/非表示ﾌﾗｸﾞのｾｯﾄ
	Select Case Cstr(apintErrCd)
		Case "0","3","4","6","7","10","11","12"
			'検索画面表示
			apintKensakuFlg = 0
		Case Else
			'検索画面非表示
			apintKensakuFlg = 1
	End Select
	
	xTitleStyle   = "width:470px;"
	xKensakuStyle = "width:450px;margin-top:10px;"
	xMeisaiStyle  = "width:770px;padding-top:35px;"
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
'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 共通関数Include *
Call csGetCookie
Call csSetCookie
Call csSetCookieDdown
Call cfChgStrToNum()
Call cfChgNumToStr()
'* TA共通関数 *
Call csIncludeCommonJavascript_Ta()

'* 個別のJavaScript *
Call asKensakuJavaScript()
Call asMeisaiJavaScript()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<title><%= P_CON_TITLE %></title>
</head>


<body>
<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../taf120/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="<%= xTitleStyle %>">
		<!--#INCLUDE FILE="../taf120/title.asp"-->
	</div>

</div>

<div class="divMain">

<%If Cstr(apintKensakuFlg) = "0" Then%>
	<div id="divKensaku" class="divKensakuFrame" style="<%= xKensakuStyle %>height:auto;">
		<%'検索部
		Call asMakeKensakuHtml()%>
	</div>
<%End If%>

<%If apintErrCd <> 0 Then
  'ｴﾗｰ時%>
		<!--#INCLUDE FILE="../taf120/error.asp"-->
<%Else%>
	
	<%If Cstr(apintShoriMode) = "1" Then%>	
	<div id="divMeisai" style="<%= xMeisaiStyle %>">
	<%	'明細部
		Call asMakeMeisaiHtml%>
	</div>
	<%End If%>

<%End If%>

</div>

<%
Call csCommonDivHtml()		'共通使用div読込み用
Call csCreateTenpoSearchHtml'【POPUP】店舗検索画面
%>

</div>
</body>
</html>
<%
End Sub
%>
