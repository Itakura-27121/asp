<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.4.25 新規作成 by 佐藤
'*          　	  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "日次損益表"		'プログラム名
Const P_CON_COL_WIDTH = "800px"			'幅設定用
Const P_CON_SUB_TITLE_ID = "6001"
Const P_CON_SUB_TITLE_NO = "0"
Const P_CON_TENPO = "0"		
'対象期間区分
Const P_CON_KIKAN_SINGLE_MONTH			= 1		'単月指定
Const P_CON_KIKAN_RANGE					= 2		'範囲指定	
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分
Dim apstrSubTitle	  'ｻﾌﾞﾀｲﾄﾙ

Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　　: Rev 13.4.25 新規作成 by 佐藤
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'************************************************************************

	'変数初期化
	apintErrFlg    = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn = CInt(Right(Session("PROCID"),1))

	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If

	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, "tfr020", False)
	
    If CStr(Session("wk_ComType")) = CON_TENPO Then
        '店舗
        apintKbn = 0
    Else
        '本部
        apintKbn = 1
    End If
		

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		apintErrFlg = SQL_NG
		exit sub
	end if

	
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = SQL_NG
		Exit Sub	
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrKitenbi, False) Then
		'企業リストが存在しません
		apintErrFlg = 1
		Exit Sub	
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Exit Sub
	End If
	
		
	'DB接続解除
	Call cfCloseDatabase()
End Sub
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名		: Sub asCreateHTML()
'*  機能概要	: HTML画面表示
'*  備考		:
'*  更新履歴　　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
%>
<!-- HTML作成 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = TF_CSS %>">

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
  Call csFixKeyCookie

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  Call asCreateJavascriptForMeisai()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeKigyoSelectHeader()
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()

%>
</head>
<title><%= P_CON_TITLE %></title>
  
<body onload="asjOnLoad('<%=apintErrFlg%>');">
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
<%	else 
		Call asEditError(apintErrFlg)
	end if %>

			<%'明細部%>
			<div id="divMeisai" style="width:100%;"></div>

			<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
			<div id="divMeisaiForPDF" style="width:100%;"></div>

			<%'検索待機中画像
			Call csCommonAjaxWaitHtml()%>
		</div>
	</div>

	<%'ポップアップ時背景 & カレンダー%>
	<%Call csCommonDivHtml()%>

	<%'【POPUP】店舗検索画面%>
	<%Call csCreateTenpoSearchHtml()%>
	
	
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<SCRIPT LANGUAGE="JavaScript">
		<!--
		var jScreenWidth = document.body.clientWidth;//画面サイズ

		var jTableWidth = 1170  // 明細のTABLE幅

		var jScreenZoom = jScreenWidth / jTableWidth * 98.5

		document.body.style.zoom=jScreenZoom+'%'
		//-->
		</SCRIPT>	
	
	<%End If%>
	

</body>
</html>
<% End Sub %>