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
'*  更新履歴　	  : Rev12.5.01 新規作成 by 佐藤
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "キャンペーン商品集計表"		'プログラム名
Const P_CON_COL_WIDTH = "740px"			'幅設定用 620
Const P_CON_TENPOALL = "9"
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"


Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分

Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　	: Rev12.5.01 新規作成 by 佐藤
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

	'店舗区分を取得
	If CStr(Session("wk_ComType")) = CON_HONBU or CStr(Session("wk_ComType")) = CON_SV Then
		'本部
		apintKbn = 1
	Else
		'店舗
		apintKbn = 0
	End If 

	'検索条件の日付ﾃﾞｰﾀ取得
	if not(afGetHiduke()) then
		apintErrFlg = SQL_NG
		exit sub
	end if
	
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = SQL_NG
		Exit Sub	
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'企業リストが存在しません
		apintErrFlg = 1
		Exit Sub	
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Exit Sub
	End If
	
	'キャンペーン名の取得(本部・店舗起動時のみ) 
	if apintFcKbn = "0" then
		'キャンペーン名のﾃﾞｰﾀ取得
		if not(afGetCampaignNm()) then
			apintErrFlg = 3
			exit sub
		end if
	else
		redim apstrCampaignData(3,0)	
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
'*  更新履歴　	: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim xPageTitle

	xPageTitle = "キャンペーン商品集計表"
	

%>
<!-- HTML作成 -->
<html>
  <head>
  <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
  <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
  <link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
  <!-- デコード用 -->
  <script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
  

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader()
  Call csGetCookie
  Call csSetCookie

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  Call asCreateJavascriptForMeisai()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeKigyoSelectHeader()
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  
  '*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeCommonJavascript_Ta()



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
	  <div id="divMeisai" style="width:100%;"></div>
	  
	  <%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	  <div id="divMeisaiForPDF" style="width:100%;"></div>
    
	  <%'検索待機中画像
	  Call csCommonAjaxWaitHtml()%>
    </div>
    
    <%'ポップアップ時背景 & カレンダー%>
    <% Call csCommonDivHtmlSecond()
     %>

    <%'【POPUP】店舗検索画面%>
    <% Call asCreateTenpoSearchHtml()%>
    

  </div>
  </body>
</html>
<% End Sub %>
