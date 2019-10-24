<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "シフト表"		'プログラム名
Const P_CON_COL_WIDTH = "740px"			'幅設定用 620
Const P_CON_TENPOALL = "9"
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"


Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分

Sub asMainInit()
'************************************************************************
'*  関数名      : Sub asMainInit()
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************

	'変数初期化
	apintErrFlg    = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn = CLng(Right(Session("PROCID"),1))

	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If

	apintKbn = CStr(Session("wk_ComType"))
	

	'検索条件の日付ﾃﾞｰﾀ取得
	if not(afGetHiduke()) then
		apintErrFlg = SQL_NG
		Call cfCloseDatabase()
		exit sub
	end if
	
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = SQL_NG
		Call cfCloseDatabase()
		Exit Sub	
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'企業リストが存在しません
		apintErrFlg = 1
		Call cfCloseDatabase()
		Exit Sub	
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Call cfCloseDatabase()
		Exit Sub
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistBusho2List(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'部署リストが存在しません
		apintErrFlg = 3
		Call cfCloseDatabase()
		Exit Sub
	End If
    
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False, apblnOnlyKigyoBusho) Then
        apintErrFlg = SQL_NG
        Call cfCloseDatabase()
        Exit Sub
    End If
	
	'DB接続解除
	Call cfCloseDatabase()
End Sub


Sub asCreateHTML()
'************************************************************************
'*  関数名      : Sub asCreateHTML()
'*  機能概要    : HTML画面表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
%>
<!-- HTML作成 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">
<!-- デコード用 -->
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
  Call csGetCookie
  Call csSetCookie

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeKigyoSelectHeader()
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  Call csIncludeJugyoinSearchHeader_Param(False, False, True, False)
  Call csIncludeBusho2SelectHeader()
%>
</head>
<title><%= P_CON_TITLE %></title>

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

		<div class="divMain">
<%	If apintErrFlg = 0 Then %>
			<div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
				<div id="divKensakuFrame" class="divKensakuFrame">
<%				Call asKensakuMain() %>
				</div>
			</div>
<%	Else 
		Call asEditError(apintErrFlg)
	End If %>

			<%'明細部%>
			<div id="divMeisai" style="width:100%;"></div>

			<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
			<div id="divMeisaiForPDF" style="width:100%;"></div>

			<%'検索待機中画像
			Call csCommonAjaxWaitHtml()%>
		</div>
	</div>

	<%'ポップアップ時背景 & カレンダー%>
	<% Call csCommonDivHtml()%>

	<%'【POPUP】店舗検索画面%>
	<% Call csCreateTenpoSearchHtml()%>

	<%'【POPUP】従業員検索画面%>
	<% Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)%>

</body>
</html>
<% End Sub %>
