<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.14 新規作成 by 池松
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "客層別売上"		'プログラム名

Dim aplngKigyoCd	  'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd	  'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrLogonId	  'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintErrorCd      'ｴﾗｰｺｰﾄﾞ
Dim apstrPGID         'プログラムID
Dim apintFcKbn        'FC区分
Dim apstrKiten        '基点日
Dim apstrBackURL      '遷移元URL
Dim apintKbn          '本部 or 店舗
%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 11.7.14 新規作成 by 池松
'************************************************************************

	'変数の初期化
	apintErrorCd = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apintFcKbn = CInt(Right(Session("PROCID"),1))
	apstrLogonId = Session("LOGONID")
	apstrBackURL = "../" & LCase(apstrPGID) & "/default.asp"
	
	If Session("wk_ComType") = "3" or Session("wk_ComType") = "5" Then
		'本部
		apintKbn = 1
	Else
		'店舗
		apintKbn = 0
	End If 
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = SQL_NG
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke=False) Then
		Exit Sub
	End if
	
	Dim xTo
	
	'閉店の基点日を取得
	Call csGetGetudoDate(apstrDefMonth,apstrKessanD,apintGetudoFlg,apstrKiten,xTo)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrorCd = SQL_NG
		Exit sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
		'店舗リストが存在しません
		apintErrorCd = 2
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
'*  更新履歴　　: Rev 11.7.14 新規作成 by 池松
'************************************************************************
Dim xPageTitle

	xPageTitle = P_CON_TITLE
	
	if apintFcKbn = 1 then
		xPageTitle = P_CON_TITLE & "(F)"
	end if
%>
<!-- HTML作成 -->
<html>
  <title><%= xPageTitle %></title>
  <head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
	<% '共通CSS、JavaScriptファイルInclude
	   Call csIncludeCommonCssHtmlHeader()
	   Call csIncludeCommonJavascriptHtmlHeader()
	   'クッキー操作関数呼出
	   Call csGetCookie
	   Call csSetCookie
	   Call csSetCookieDdown
	   '個別JavaScript関数呼出
	   Call asCreateJavascriptForSearch()
	   Call asCreateJavascriptForMeisai()
	   '*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
       Call csIncludeCommonJavascript_Ta()
	   '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	   Call csIncludeTenpoSelectHeader()
	   Call csIncludeTenpoSearchHeader()
	   Call csIncludeKigyoSelectHeader()
	   '*** 詳細分析レイヤ表示用ﾌﾟﾛｼｰｼﾞｬ ***
	   Call csIncludeDetailAnalyzeJavascriptHtmlHeader()
	%>
  </head>
  
<% if apintErrorCd = 0 then 
       '遷移してきた場合は、検索条件のCookieからのﾛｰﾄﾞを行わない
       if request("hidDispCount") <> "" then %>
		   <body onload="asjSearchExecute();">
<%     else %>
		   <body onload="asjLoadCookie();">
<%     end if
   else 
   '画面初期表示時のｴﾗｰ発生時、全ｺﾏﾝﾄﾞﾎﾞﾀﾝを非表示に設定する %>
	  <body onload="asjSetItemHide('<%=apintErrorCd%>')">
<% end  if %>
  <div id="idDivMain">
    <div class="divHeader">
	  <div class="divCommand">
	    <%'コマンド用のASPファイルをインクルード%>
	    <!--#INCLUDE FILE="command.asp"-->
	  </div>
	  <div class="divTitle" style="width:820px;">
	    <%'タイトル用のASPファイルをインクルード%>
	      <!--#INCLUDE FILE="title.asp"-->
	  </div>
    </div>
    
    <div class="divMain">
<%		If apintErrorCd = 0 Then
			'検索部作成 %>
			<div id="divKensaku" style="width:820px;">
				<div id="divKensakuFrame" class="divKensakuFrame">
<%					Call asKensakuMain() %>
				</div>
			</div>
<%        Else
			'ｴﾗｰﾒｯｾｰｼﾞ表示
			Call asEditError(apintErrorCd)
		End If %> 
		
	  <%'明細部%>
	  <div id="divMeisai" style="width:100%;"></div>
	  
	  <%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	  <div id="divMeisaiForPDF" style="width:100%;"></div>
	  
	  <%'検索待機中画像
	  Call csCommonAjaxWaitHtml()%>	
	</div>
	
	<%'ポップアップ時背景 & カレンダー%>
    <%Call csCommonDivHtml()%>
    
    <%'【POPUP】店舗検索画面%>
    <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
    <%Call csCreateTenpoSearchHtml()%>
    
    <% '詳細分析表示 %>
    <% Call csDetailAnalyzeDivHtml()%>
  </div>	
  </body>
</html>
<% End Sub %>