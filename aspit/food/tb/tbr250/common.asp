<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "警告者一覧"		'プログラム名
Const P_CON_COL_WIDTH = "920px"			'幅設定用 920
Const P_CON_TENPOALL = "9"
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"

'警告詳細条件(ｾﾚｸﾄの値)
Const P_CON_ALL_VALUE = 0
Const P_CON_ALL_NAME = "全て"
Const P_CON_NONSELECT_VALUE = -1
CONST P_CON_NONSELECT_NAME = "未選択"

'ラジオボタン(表示順)
Const P_CON_JUGYOINJUN      = 0
Const P_CON_TAISYOKIKANJUN  = 1

'エラーコード
Const P_CON_ERR_KIGYO			= 1
Const P_CON_ERR_TENPO			= 2
Const P_CON_ERR_BUSHO			= 3
Const P_CON_ERR_WARNING			= 4
Const P_CON_ERR_SQL_NG			= 99
Const P_CON_ERR_SQL_DATA_NONE	= -100

'エラーメッセージ
Const P_CON_MSG_WAENING_SELECT = "警告表示条件を選択してください。"

'ボタン
Const G_CON_IMG_HIDE_ALLJOKEN				= "../tbr250/images/HideAllJoken.gif"		'『条件を全て非表示』ボタン
Const G_CON_IMG_SHOW_ALLJOKEN				= "../tbr250/images/ShowAllJoken.gif"		'『条件を全て表示』ボタン
Const G_CON_IMG_SELECT_ALL					= "../tbr250/images/SelectAll.gif"			'『「全て」選択』ボタン
Const G_CON_IMG_SELECT_NONSELECT			= "../tbr250/images/SelectNonSelect.gif"	'『「未選択」選択』ボタン

Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apintDLErrFlg     'ﾀﾞｳﾝﾛｰﾄﾞｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分
Dim apPageInfomation  'ページ情報

Sub asMainInit()
'************************************************************************
'*  関数名      : Sub asMainInit()
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************

	'変数初期化
	apintErrFlg   = P_CON_ERR_SQL_NG
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn = CInt(Right(Session("PROCID"),1))

	'DB接続
	If Not cfConnectDatabase() Then
		Exit sub
	End If

	apintKbn = CStr(Session("wk_ComType"))
	

	'検索条件の日付ﾃﾞｰﾀ取得
	if not(afGetHiduke()) then
		Call cfCloseDatabase()
		exit sub
	end if
	
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		Call cfCloseDatabase()
		Exit Sub	
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'企業リストが存在しません
		apintErrFlg = P_CON_ERR_KIGYO
		Call cfCloseDatabase()
		Exit Sub	
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apintErrFlg = P_CON_ERR_TENPO
		Call cfCloseDatabase()
		Exit Sub
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistBusho2List(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'部署リストが存在しません
		apintErrFlg = P_CON_ERR_BUSHO
		Call cfCloseDatabase()
		Exit Sub
	End If
	
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False, apblnOnlyKigyoBusho) Then
        apintErrFlg = P_CON_ERR_BUSHO
        Call cfCloseDatabase()
        Exit Sub
    End If
    
	'警告カテゴリの存在チェック
	If Not afExsistWarningCategory() Then
		Call cfCloseDatabase()
		Exit Sub
	End If
	
	'警告カテゴリデータの取得
	If Not afGetWarningCategory() Then
		Call cfCloseDatabase()
		Exit Sub
	End If
	
	'初期処理正常終了
	apintErrFlg = 0
	
	'DB接続解除
	Call cfCloseDatabase()
End Sub


Sub asCreateHTML()
'************************************************************************
'*  関数名      : Sub asCreateHTML()
'*  機能概要    : HTML画面表示
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
Dim xCurrentTenpo
Dim xCurrentShainCd

	Set apPageInfomation = New PageInfomation
%>
<!-- HTML作成 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
'***共通CSSインクルード***
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tbr250/program.css?201411201111">
<%' デコード用  %>
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<%'インクルード以外のJavaScript関連は末尾へ移動%>
<title><%= P_CON_TITLE %></title>
</head>

<body onload="asjOnLoad('<%=apintErrFlg%>')">
	<div id="idDivMain"> 
		<div class="divHeader">
			<div class="divCommand">
			<%'コマンド用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="command.asp"-->
			</div>
			<div class="divTitle" style="width:<%=P_CON_COL_WIDTH%>;">
			<%'タイトル用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="title.asp"-->
			</div>
		</div>

		<div class="divMain" id="divKensakuMeisai">   
<%	if apintErrFlg = 0 then %>
		<div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
			<div id="divKensakuFrame" class="divKensakuFrame">
<%				Call asKensakuMain() %>
			</div>
		</div>
<%	end if
	if apintErrFlg <> 0 Or apintDLErrFlg <> 0 then
		if apintDLErrFlg <> 0 Then
			apintErrFlg = apintDLErrFlg
		end If
		Call asEditError(apintErrFlg)
	end if %>

		<%' 帳票出力用%>
		<div id="divReport"></div>

		<%'明細部%>
		<div id="divMeisai" style="width:100%;"></div>

		<%'検索待機中画像
		Call csCommonAjaxWaitHtml()%>
	</div>
<%
	'画面遷移用フォーム
%>
		<form action="../../tb/tbr02<% = apintFcKbn %>/default.asp" method="post" name="frmMovePage" onsubmit="return false">
			<input type="hidden" name="hidPageMove"		 value="1">
			<input type="hidden" name="hidSearchJyoken"  value="3">
			<input type="hidden" name="hidFromY"		 value="<% = apPageInfomation.GetItem("FromY") %>">
			<input type="hidden" name="hidFromM"		 value="<% = apPageInfomation.GetItem("FromM") %>">
			<input type="hidden" name="hidFromD"		 value="<% = apPageInfomation.GetItem("FromD") %>">
			<input type="hidden" name="hidToY"			 value="<% = apPageInfomation.GetItem("ToY") %>">
			<input type="hidden" name="hidToM"			 value="<% = apPageInfomation.GetItem("ToM") %>">
			<input type="hidden" name="hidToD"			 value="<% = apPageInfomation.GetItem("ToD") %>">
			<input type="hidden" name="hidKigyoCd"		 value="<% = aplngselKigyoCd %>">
			<input type="hidden" name="hidTenpo"		 value="<% = aplngselTenpoCd %>">
			<input type="hidden" name="hidBusho"		 value="">
			<input type="hidden" name="hidKanriKbnType"	 value="">
			<input type="hidden" name="hidKanriKbn"		 value="">
			<input type="hidden" name="hidKanriKbn1"	 value="">
			<input type="hidden" name="hidKanriKbn2"	 value="">
			<input type="hidden" name="hidKanriKbn3"	 value="">
			<input type="hidden" name="hidShainKbn"		 value="<% = cfIIf(apintShowShainKbn = 2, 9, apintShowShainKbn) %>"><%' ←勤怠一覧表用に変換 %>
			<input type="hidden" name="hidHyojiShozoku"	 value="">
			<input type="hidden" name="hidShainCd"		 value="<% = agintJugyoinCd %>">
			<input type="hidden" name="hidCurrentTenpo">
			<input type="hidden" name="hidCurrentShainCd">
			<input type="hidden" name="hidBackUrl"		 value="<% = Request.ServerVariables("PATH_INFO") %>">
			<input type="hidden" name="hidBackInfo"		 value="<% = apPageInfomation.GetStringPageInfo() %>">
<%
			'セッションチェック用hidden項目
			Call csSessionCheck_hiddenHtml()
%>
		</form>

<%
	'ダウンロード用フォーム
%>
<form id="frmDownload" name="frmDownload" aaction="../<%=LCase(SESSION("PROCID"))%>/default.asp" method="post" target="_self">
	<input type="hidden" name="hidPhase"            value=""/>
	<input type="hidden" name="hidWkCreateDate_DL"	value=""/>
	<input type="hidden" name="hidHyojijun_DL"		value=""/>
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<%
	If Request("hidBackUrl") <> "" Then
		'戻る用フォーム
%>
		<form action="<% = Request("hidBackUrl") %>" method="post" name="frmBackToPrePage" onsubmit="return false">
			<input type="hidden" name="hidPageMove" value="2">
			<input type="hidden" name="hidBackInfo" value="<% = Request("hidBackInfo") %>">
<%
			'セッションチェック用hidden項目
			Call csSessionCheck_hiddenHtml()
%>
		</form>
<%
	End If
	'変数パラメータ
	Select Case apintPageMove
	Case "1" '画面遷移時
		xCurrentTenpo = Request("hidCurrentTenpo")
		xCurrentShainCd = Request("hidCurrentShainCd")
	Case "2" '戻った時
		xCurrentTenpo = apPageInfomation.GetItem("TenpoName")
		xCurrentShainCd = apPageInfomation.GetItem("JyugyoinName")
	Case Else
		xCurrentTenpo = ""
		xCurrentShainCd = ""
	End Select
%>
		<input type="hidden" id="hidCurrentTenpo" value="<% = xCurrentTenpo %>">
		<input type="hidden" id="hidCurrentShainCd" value="<% = xCurrentShainCd %>">

  </div>

	<%'ポップアップ時背景 & カレンダー%>
	<% Call csCommonDivHtml()%>

	<%'【POPUP】店舗検索画面%>
    <% Call csCreateTenpoSearchHtml()%>

	<%'【POPUP】従業員検索画面%>
	<% Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho) %>

<%
	'*** 共通JavaScript読込 ***
	Call csIncludeCommonJavascriptHtmlHeader()
	Call csGetCookie
	Call csSetCookie
	
	'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	Call csIncludeKigyoSelectHeader()
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
	Call csIncludeJugyoinSearchHeader_Param(False, False, True, False)
	Call csIncludeBusho2SelectHeader()
	
	'*** 個別JavaScript の読込 ***
	Call asCreateJavascriptForSearch()
%>
</body>
</html>
<%
	Set apPageInfomation = Nothing
End Sub
%>

<%
Function afExsistWarningCategory()
'************************************************************************
'*	関数名			: Function afExsistWarningCategory()
'*	機能概要		: 警告カテゴリの存在チェック
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
Dim xSql
Dim xCnt
	
	'初期化
	afExsistWarningCategory = false
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "    MNT_警告カテゴリ.カテゴリ名称"
	xSql = xSql & "    ,M_警告カテゴリ設定.カテゴリCD"
	xSql = xSql & "    ,MNT_警告カテゴリ.法令ﾌﾗｸﾞ"
	xSql = xSql & " FROM"
	xSql = xSql & "   M_警告カテゴリ設定 "
	xSql = xSql & " INNER JOIN MNT_警告カテゴリ "
	xSql = xSql & "    ON MNT_警告カテゴリ.カテゴリCD = M_警告カテゴリ設定.カテゴリCD "
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrLogonId, 9, apstrKitenbi, 0, 0)
	xSql = xSql & " ) WK_店舗選択 "
	xSql = xSql & " ON M_警告カテゴリ設定.企業CD = WK_店舗選択.企業CD "
	xSql = xSql & " WHERE M_警告カテゴリ設定.警告フラグ = 1 "
	xSql = xSql & " GROUP BY "
	xSql = xSql & "     MNT_警告カテゴリ.カテゴリ名称"
	xSql = xSql & "    ,M_警告カテゴリ設定.カテゴリCD"
	xSql = xSql & "   , MNT_警告カテゴリ.法令フラグ "
	xSql = xSql & "   , MNT_警告カテゴリ.表示順"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "   MNT_警告カテゴリ.法令フラグ DESC"
	xSql = xSql & "   , MNT_警告カテゴリ.表示順"

	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,aparrCategoryList,false)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afExsistWarningCategory(common.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	Case SQL_DATA_NONE
		apintErrFlg = P_CON_ERR_WARNING
		Exit Function
	End Select
	
	afExsistWarningCategory = true
End Function
%>

<%
Function afGetWarningCategory()
'************************************************************************
'*	関数名			: Function afGetWarningCategory()
'*	機能概要		: 警告データの取得
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
Dim xSql
Dim xCnt

	afGetWarningCategory = false
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   M_警告マスタ.警告CD"
	xSql = xSql & "   , M_警告マスタ.警告内容"
	xSql = xSql & "   , MNT_警告カテゴリ.カテゴリCD"
	xSql = xSql & "   , MNT_警告カテゴリ.法令フラグ "
	xSql = xSql & " FROM"
	xSql = xSql & "   MNT_警告カテゴリ "
	xSql = xSql & "   INNER JOIN M_警告カテゴリ設定 "
	xSql = xSql & "     ON MNT_警告カテゴリ.カテゴリCD = M_警告カテゴリ設定.カテゴリCD "
	xSql = xSql & "   INNER JOIN M_警告マスタ "
	xSql = xSql & "     ON MNT_警告カテゴリ.カテゴリCD = M_警告マスタ.カテゴリCD "
	xSql = xSql & "   INNER JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrLogonId, 9, apstrKitenbi, 0, 0)
	xSql = xSql & "   ) WK_店舗選択 "
	xSql = xSql & "     ON M_警告カテゴリ設定.企業CD = WK_店舗選択.企業CD "
	xSql = xSql & " WHERE M_警告カテゴリ設定.警告フラグ = 1 "
	xSql = xSql & " GROUP BY "
	xSql = xSql & "   M_警告マスタ.警告CD"
	xSql = xSql & "   , M_警告マスタ.警告内容"
	xSql = xSql & "   , MNT_警告カテゴリ.カテゴリCD"
	xSql = xSql & "   , MNT_警告カテゴリ.法令フラグ "
	xSql = xSql & "   , MNT_警告カテゴリ.表示順"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "   MNT_警告カテゴリ.法令フラグ DESC"
	xSql = xSql & "   , MNT_警告カテゴリ.表示順"
	xSql = xSql & "   , M_警告マスタ.警告CD"

	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,aparrWarningList,false)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetWarningCategory(common.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	Case SQL_DATA_NONE
		apintErrFlg = P_CON_ERR_WARNING
		Exit Function
	End Select

	afGetWarningCategory = true
End Function
%>
<%
Sub asMainDownload()
'************************************************************************
'*  関数名		: Sub asMainDownload()
'*  機能概要	: ダウンロード処理
'*  備考		:
'*  更新履歴　  : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

	'変数初期化
	apintDLErrFlg = 0

	Call csWriteAccessLog("警告者一覧（csv）")

	'DB接続
	If Not cfConnectDatabase() Then
		Exit sub
	End If
	
	'ダウンロード
	afDownLoad()
	
	'DB接続解除
	Call cfCloseDatabase()
End Sub
%>