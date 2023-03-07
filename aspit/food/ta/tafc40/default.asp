<%@ Language=VBScript %>
<% Option Explicit %>
<!--Rev 23.2.28-->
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
<!--#INCLUDE FILE="../../../food/sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->

<!--#INCLUDE FILE="../tafc40/kensaku.asp"-->
<!--#INCLUDE FILE="../tafc40/meisai.asp"-->
<!--#INCLUDE FILE="../tafc40/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tafc40/meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「日報事前入力」・初期アクセスファイル(通常ログイン)
'*  備考        :
'*  更新履歴    : Rev 18.1.23  No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*              : Rev 20.5.20  No.151 日報事前入力の計算項目の登録値を修正(help-5574) by 吉村み
'*              : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
	Response.Charset = "Shift_JIS"
	SESSION("PROCID") = "TAFC40"

'◆◆定数宣言◆◆
Const P_CON_TITLE = "日報事前入力"
Const P_CON_URL   = "../TAFC40/default.asp"
Const P_CON_SET_FOR_GINKOU  = "images/ginkou.gif"
Const P_CON_SET_FOR_REJIZAN = "images/rejizan.gif"
Const P_CON_CSS_TAFC40 = "../tafc40/tafc40.css?Rev19.8.09"

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 1008
Const P_CON_SUB_TITLE_NO = 0

'【日報事前入力データ登録区分】
Const P_CON_INPUT_DATA_TOUROKU_KUBUN_UWAGAKI = 1
Const P_CON_INPUT_DATA_TOUROKU_KUBUN_GASSAN  = 2

'【A_日報事前入力Fの取得項目】
Const P_CON_KIGYO_CD             = 0    '企業CD
Const P_CON_TENPO_CD             = 1    '店舗CD
Const P_CON_URIAGE_DATE          = 2    '売上日
Const P_CON_TENKOU               = 3    '天候
Const P_CON_SOU_URI              = 4    '総売上
Const P_CON_WARIBIKI_KENSU       = 5    '割引件数
Const P_CON_WARIBIKI_KINGAKU     = 6    '割引金額
Const P_CON_NEBIKI_KENSU         = 7    '値引件数
Const P_CON_NEBIKI_KINGAKU       = 8    '値引金額
Const P_CON_HANSOKU_KENSU        = 9    '販促券件数
Const P_CON_HANSOKU_KINGAKU      = 10   '販促券金額
Const P_CON_SERVICE              = 11   'ｻｰﾋﾞｽ料
Const P_CON_JUN_URI              = 12   '純売上
Const P_CON_SOTO_ZEI_TAISHO      = 13   '外税対象売上
Const P_CON_UCHI_ZEI_TAISHO       = 14   '内税対象売上
Const P_CON_HI_KAZEI_TAISHO      = 15   '非課税対象売上
Const P_CON_SHOHIZEI             = 16   '消費税
Const P_CON_UCHI_ZEI_SHOHIZEI     = 17   '内税消費税
Const P_CON_KUMI_SUU             = 18   '組数
Const P_CON_KYAKU_SUU            = 19   '客数
Const P_CON_GENKIN_URI_KENSU     = 20   '現金売上件数
Const P_CON_GENKIN__URI_KINGAKU  = 21   '現金売上金額
Const P_CON_CREDIT_URI_KENSU     = 22   'ｸﾚｼﾞｯﾄ売上件数
Const P_CON_CREDIT_URI_KINGAKU   = 23   'ｸﾚｼﾞｯﾄ売上金額
Const P_CON_KIN_KEN_URI_KENSU    = 24   '金券売上件数
Const P_CON_KIN_KEN_URI_KINGAKU  = 25   '金券売上金額
Const P_CON_COUPON_ARI_KENSU     = 26   'ｸｰﾎﾟﾝ売上釣銭あり件数
Const P_CON_COUPON_ARI_KINGAKU   = 27   'ｸｰﾎﾟﾝ売上釣銭あり金額
Const P_CON_COUPON_NASI_KENSU    = 28   'ｸｰﾎﾟﾝ売上釣銭なし件数
Const P_CON_COUPON_NASI_KINGAKU  = 29   'ｸｰﾎﾟﾝ売上釣銭なし金額
Const P_CON_KAKE_URI_KENSU       = 30   '掛売売上件数
Const P_CON_KAKE_URI_KINGAKU     = 31   '掛売売上金額
Const P_CON_HASUU_NEBIKI_KENSU   = 32   '端数値引件数
Const P_CON_HASUU_NEBIKI_KINGAKU = 33   '端数値引金額
Const P_CON_MODOSI_KENSU         = 34   '戻し件数
Const P_CON_MODOSI_KINGAKU       = 35   '戻し金額
Const P_CON_TEISEI_KENSU         = 36   '訂正件数
Const P_CON_TEISEI_KINGAKU       = 37   '訂正金額
Const P_CON_JUNBI_KIN            = 38   '準備金
Const P_CON_NYUKIN_KENSU         = 39   '入金件数
Const P_CON_NYUKIN_KINGAKU       = 40   '入金金額
Const P_CON_SHUKKIN_KENSU        = 41   '出金件数
Const P_CON_SHUKKIN_KINGAKU      = 42   '出金金額
Const P_CON_HENKIN_KENSU         = 43   '返金件数
Const P_CON_HENKIN_KINGAKU       = 44   '返金金額
Const P_CON_REJI_ZANDAKA         = 45   'ﾚｼﾞ残高
Const P_CON_GINKOU_NYUKIN_GAKU   = 46   '銀行入金額
Const P_CON_TURISEN_GAKU         = 47   '釣銭回収額
Const P_CON_KABUSOKU             = 48   '過不足
Const P_CON_SHIIRE_JUNBI_KIN     = 49   '仕入準備金
Const P_CON_SHIIRE_KIN           = 50   '仕入金
Const P_CON_KURIKOSI_JUNBI_KIN   = 51   '繰越準備金
Const P_CON_NYUKIN_GO_KABUSOKU   = 52   '入金後過不足
Const P_CON_KINSHU_10000         = 53   '金種10000
Const P_CON_KINSHU_5000          = 54   '金種5000
Const P_CON_KINSHU_2000          = 55   '金種2000
Const P_CON_KINSHU_1000          = 56   '金種1000
Const P_CON_KINSHU_500           = 57   '金種500
Const P_CON_KINSHU_100           = 58   '金種100
Const P_CON_KINSHU_50            = 59   '金種50
Const P_CON_KINSHU_10            = 60   '金種10
Const P_CON_KINSHU_5             = 61   '金種5
Const P_CON_KINSHU_1             = 62   '金種1
Const P_CON_NEWARI_ZEI           = 63   '値割引税
Const P_CON_USER_ID              = 64   'ﾕｰｻﾞID
Const P_CON_UPDATE_DATE          = 65   '更新日付
Const P_CON_SOTO_ZEI_TAISHO_STANDARD    = 66   '外税対象売上_標準税率分
Const P_CON_SOTO_ZEI_TAISHO_REDUCED     = 67   '外税対象売上_軽減税率分
Const P_CON_UCHI_ZEI_TAISHO_STANDARD     = 68   '内税対象売上_標準税率分
Const P_CON_UCHI_ZEI_TAISHO_REDUCED      = 69   '内税対象売上_軽減税率分
Const P_CON_SHOHIZEI_STANDARD           = 70   '消費税_標準税率分
Const P_CON_SHOHIZEI_REDUCED            = 71   '消費税_軽減税率分
Const P_CON_UCHI_ZEI_SHOHIZEI_STANDARD   = 72   '内税消費税_標準税率分
Const P_CON_UCHI_ZEI_SHOHIZEI_REDUCED    = 73   '内税消費税_軽減税率分

'【A_日報事前入力F2の取得項目】
Const P_CON_KIGYO_CD_2           = 0 '企業CD"
Const P_CON_TENPO_CD_2           = 1 '店舗CD"
Const P_CON_URIAGE_DATE_2        = 2 '売上日"
Const P_CON_HANSOKU_TAISHO_URI_2 = 3 '販促対象売上"
Const P_CON_TATEKAE_KIN_2        = 4 '立替金"
Const P_CON_RYOSHUSHO_KINGAKU_2  = 5 '領収証発行金額"
Const P_CON_HANDY_KENSU_2        = 6 'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
Const P_CON_HANDY_KINGAKU_2      = 7 'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"
Const P_CON_TORIKESI_KENSU_2     = 8 '会計前一括取消件数"
Const P_CON_TORIKESI_KINGAKU_2   = 9 '会計前一括取消金額"
Const P_CON_USER_ID_2            = 10 'ﾕｰｻﾞID"
Const P_CON_UPDATE_DATE_2        = 11 '更新日付"

'◆◆変数宣言◆◆
Dim apintErrCd			'エラーコード
Dim apintKensakuFlg		'検索画面表示ﾌﾗｸﾞ(0:表示 1:非表示)
Dim apblnKensakuData	'検索データ取得OKﾌﾗｸﾞ
Dim apintFcMode			'FCモード (0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apintShoriMode		'処理モード (0:初期表示時 / 1:『検索実行』押下時 / 2:『更新』押下時)
Dim apstrKitenDay		'基点日
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintReducedTaxRateFlg  '軽減税率対応フラグ

Dim apStrStartMode		'開始モード

'【サブタイトル】
Dim apstrSubTitle

'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+1)

'システム日付の31日前（※日付範囲ﾁｪｯｸに利用）
Dim apstrCheckDate
apstrCheckDate = Left(cfFormatDateTime_YYYYMMDDHHMMSS(DateAdd("d", -31, Now)),8)

'[M_企業修正].[日報事前入力データ登録区分]
Dim aplngInputDataTourokuKubun
aplngInputDataTourokuKubun = P_CON_INPUT_DATA_TOUROKU_KUBUN_UWAGAKI '(※初期値は上書きとする)

Dim aplngKigyoCd		'ﾛｸﾞｲﾝ企業CD
Dim aplngTenpoCd		'ﾛｸﾞｲﾝ店舗コード
Dim apstrLogonUserId	'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apstrSysDate		'ｼｽﾃﾑ日付取得(yyyy/mm/dd)

'検索部取得変数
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
Dim apstrReducedTaxRate '軽減税率開始日

'明細部取得変数
Dim apintHasuu			'端数値引区分
Dim apstrTblData()		'売上ﾃﾞｰﾀ
Dim apstrGoukeiData()	'売上合計ﾃﾞｰﾀ
Dim apstrTbl2Data()		'売上2ﾃﾞｰﾀ(A_日別売上F2のﾃﾞｰﾀ)
Dim apintInputControl	'入力制御要否(0:入力可 1:入力不可)
Dim apintDataExistFlg	'日報ﾃﾞｰﾀ存在ﾌﾗｸﾞ(0:ﾃﾞｰﾀ無し 1:ﾃﾞｰﾀ有り)

'登録用変数
Dim apstrKoushinArray()	'A_日報事前入力Fの更新用ﾃﾞｰﾀ
Dim apstrKoushinArray2()'A_日報事前入力F2の更新用ﾃﾞｰﾀ
Dim apstrTourokuSession	'登録用SessionId
Dim apstrTourokuSysDate	'登録用更新日付
Dim apblnInputNoneFlg   '全項目未入力ﾌﾗｸﾞ（登録要否判断用）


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
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xBackFlg
Dim xKensakuArray

	'---------------------
	'--- ｾｯｼｮﾝﾁｪｯｸ処理 ---
	'---------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
        Exit Sub
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))


	'------------------
	'--- 変数の設定 ---
	'------------------
	aplngKigyoCd = Session("wk_ComCD")		'ログオン企業コード
	aplngTenpoCd = Session("wk_BrcCD")		'ログオン店舗コード
	apstrLogonUserId = Session("LogonId")	'ログオンユーザーID
	apstrSysDate = Left(cfSetDatetime(),10)	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)

	'共通変数の初期化
	apintErrCd	   = 0
	apintShoriMode = 0
	apintFcMode	   = CLng(Right(Session("PROCID") ,1))
	apstrKitenDay  = 0
	apintTenpoKbn  = 0
    apintHasuu     = 0
    apintReducedTaxRateFlg = 0

	'StartMode(ﾒﾆｭｰに戻るﾎﾞﾀﾝ等の表示用変数)取得
	apStrStartMode  = CStr(Request("hidStartMode"))

	'共通引継値取得
	If CStr(Request("hidShoriMode")) <> "" Then
		apintShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
	End If
	If Trim(CStr(Request("hidFcMode"))) <> "" Then
		apintFcMode = CLng(Trim(CStr(Request("hidFcMode"))))
	End If
	If Trim(CStr(Request("hidKitenDay"))) <> "" Then
		apstrKitenDay = CLng(Trim(CStr(Request("hidKitenDay"))))
	End If

	'引数のｾｯﾄ
	aplngSelIndx   = Request("selTenpo")
	apstrSelUriage = Request("Taisyo_Year") & "/" & Request("Taisyo_Month") & "/" & Request("Taisyo_Day")
	aplngSelTenpo  = Request("hidSelTenpoCd")		'引継店舗CD
	apstrSelTenpoName = Request("hidSelTenpoName")	'引継店舗名称

    If request("hidBackflg") = "1" Then
        '売上日報入力から戻ったときは、初期値をセット
        aplngSelIndx = 0
        apstrSelUriage = apstrSysDate
    Else
	    If Cstr(aplngSelIndx) = "" Then
		    '初期値
		    aplngSelIndx = 0
	    End If
	    If Request("Taisyo_Year") = "" Or Request("Taisyo_Month") = "" Or Request("Taisyo_Day") = "" Then
		    '初期値はｼｽﾃﾑ日付
		    apstrSelUriage = apstrSysDate
	    End If
	End If
	apintDataExistFlg = 0

    'Resetﾎﾞﾀﾝ押下用変数
	aplngResetTenpoIdx = 0              'Reset用店舗Index
	apstrResetUriage   = apstrSysDate   'Reset用売上日


	'--------------
	'--- DB接続 ---
	'--------------
	If cfConnectDatabase = False Then
		apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		Exit Sub
	End If


	'------------------------
	'--- 検索部のﾃﾞｰﾀ取得 ---
	'------------------------

    'サブタイトルの取得（PC・タブレットのみ）
    apstrSubTitle = ""
    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, SESSION("PROCID"), False)
    End If

    apblnKensakuData = False
	If Not afKensakuMain() Then Exit Sub
    apblnKensakuData = True


	'------------------------
	'--- 明細部のﾃﾞｰﾀ取得 ---
	'------------------------
	If Cstr(apintShoriMode) = "1" Then
        Call csCollectOperationLog("検索実行")
		If Not afMeisaiMain() Then Exit Sub
	End If
	

	'----------------
	'--- 更新処理 ---
	'----------------
	If Cstr(apintShoriMode) = "2" Then
        Call csCollectOperationLog("更新処理")

	    '登録用引継項目のｾｯﾄ
	    Call asSetRequest()

	    'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	    objConn.BeginTrans

		If Not afTourokuMain() Then 
            objConn.RollbackTrans
            Exit Sub
        End If

	    'ｺﾐｯﾄ
	    objConn.CommitTrans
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
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
Dim xTitleStyle		'ﾀｲﾄﾙ部のstyle
Dim xKensakuStyle	'検索部のstyle
Dim xMeisaiStyle	'明細部のstyle


	'検索画面表示/非表示ﾌﾗｸﾞのｾｯﾄ
	Select Case Cstr(apintErrCd)
		Case "0","3","4","6","7","10","11"
			'検索画面表示
			apintKensakuFlg = 0
		Case Else
			If apblnKensakuData = True Then
				'検索画面表示
				apintKensakuFlg = 0
			Else
				'検索画面非表示
				apintKensakuFlg = 1
			End If
	End Select

    '軽減税率対応フラグのセット
    If apstrReducedTaxRate <= apstrSelUriage Then
        apintReducedTaxRateFlg = 1
    Else
        apintReducedTaxRateFlg = 0
    End If
	
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'SmartPhone
		xTitleStyle   = ""
		xKensakuStyle = ""
		xMeisaiStyle  = "width:96%;padding-top:5px;padding-left:2%"
	Else
		'PC・ﾀﾌﾞﾚｯﾄ
		xTitleStyle   = "width:520px;"
		xKensakuStyle = "width:450px;margin-top:10px;"
		xMeisaiStyle  = "width:770px;padding-top:35px;"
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
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 共通関数Include *
Call csFixKeyCookie
Call csSetFixKeyCookieDdown
Call cfChgStrToNum()
Call cfChgNumToStr()
'* TA共通関数 *
Call csIncludeCommonJavascript_Ta()

'* 個別のJavaScript *
Call asKensakuJavaScript()
Call asMeisaiJavaScript()

%>
<link rel="StyleSheet" type="text/css" href="<%cwStr(TA_CSS)%>">
<link rel="StyleSheet" type="text/css" href="<%cwStr(P_CON_CSS_TAFC40)%>">
<title><%cwStr(P_CON_TITLE)%></title>
</head>


<body>
<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tafc40/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="<%cwStr(xTitleStyle)%>">
		<!--#INCLUDE FILE="../tafc40/title.asp"-->
	</div>

</div>

<div class="divMain">

<%If Cstr(apintKensakuFlg) = "0" Then%>
    <div id="divKensaku" class="divKensakuFrame" style="<%cwStr(xKensakuStyle)%>height:auto;">
	    <%'検索部
	    Call asMakeKensakuHtml()%>
    </div>
<%End If%>

<%If apintErrCd <> 0 Then
  'ｴﾗｰ時%>
		<!--#INCLUDE FILE="../tafc40/error.asp"-->
<%Else%>
	
	<%If Cstr(apintShoriMode) = "1" Then%>	
	<div id="divMeisai" style="<%cwStr(xMeisaiStyle)%>">
	<%	'明細部
		Call asMakeMeisaiHtml%>
	</div>
	<%End If%>

<%End If%>

</div>

<%
If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'SmartPhone
	Call csCommonDivHtml_NoFrame()			'共通使用div読込み用
	Call csCreateTenpoSearchHtml_NoFrame()	'【POPUP】店舗検索画面
Else
	'PC・ﾀﾌﾞﾚｯﾄ
	Call csCommonDivHtml()		'共通使用div読込み用
	Call csCreateTenpoSearchHtml'【POPUP】店舗検索画面
End If
%>

</div>
</body>
</html>
<%	
End Sub
%>
