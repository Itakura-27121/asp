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
'*  更新履歴　	  : Rev12.5.25 新規作成 by 佐藤
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "キャンペーン商品設定マスタ"		'プログラム名
Const P_CON_COL_WIDTH = "720px"			'幅設定用 620
Const P_CON_TENPO = "0"
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"


Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分
Dim apintKbn		  '店舗区分


Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　	: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
	Dim xTo
	
	'変数初期化
	apintErrFlg    = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn = CInt(Right(Session("PROCID"),1))

	apintKbn = Cstr(Session("wk_ComType")) 



	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If


	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = SQL_NG
		Exit Sub	
	End If 
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrSysDate, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Exit Sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistGyotaiList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrSysDate, False) Then
		'業態リストが存在しません
		apintErrFlg = 3
		Exit Sub
	End If
	
	'キャンペーン名のﾃﾞｰﾀ取得
	if not(afGetCampaignNm()) then
		apintErrFlg = 4
		exit sub
	end if
	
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
'*  更新履歴　	: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xPageTitle

	xPageTitle = "キャンペーン商品設定マスタ"
	

%>
<!-- HTML作成 -->
<html>
  <head>
  <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
  <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
  <link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
  <link rel="StyleSheet" type="text/css" href="../tmfi30/tmfi30.css">
  <!-- デコード用 -->
  <script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
  

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader()
  Call csGetCookie
  Call csSetCookie

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  '店舗
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  'キャンペーン用店舗検索
  Call asIncludeTenpoSearchHeader()
  'メニュー検索
  Call asIncludeMenuBumonSelectHeader()
  Call asIncludeMenuSearchHeader()

  '業態
  Call csIncludeGyotaiSelectHeader
  



%>
  </head>
  <title><%= xPageTitle %></title>
  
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
<%	  if apintErrFlg = 0 then %>
		  <div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
		    <div id="divKensakuFrame" class="divKensakuFrame">
<%			  Call asKensakuMain() %>
		    </div>
		  </div>
<%	  else 
	      Call asEditError(apintErrFlg)
	  end if %>

	  <%'明細部%>
	  <div id="divMeisai" style="width:100%;">
	  </div>
	  
    
	  <%'検索待機中画像 
	  Call csCommonAjaxWaitHtml()%>
    </div>
    
    <%'ポップアップ時背景 & カレンダー%>
    <% Call csCommonDivHtml() %>

    <%'【POPUP】店舗検索画面（共通）%>
    <% Call csCreateTenpoSearchHtml()%>
 
    <%'【POPUP】店舗検索画面（キャンペーン用）%>
    <% Call asCreateTenpoSearchHtml()%>
   
	<%'【POPUP】メニュー検索画面%>
    <% Call asCreateMenuSearchHtml()%>
    
  </div>
  </body>
</html>
<% End Sub %>
