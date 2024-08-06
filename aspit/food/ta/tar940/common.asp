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
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="download.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="default_const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*                : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'*                : Rev 24.8.6   V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************

Dim aplngKigyoCd	  'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd	  'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrLogonId	  'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintErrorCd      'ｴﾗｰｺｰﾄﾞ
Dim apstrPGID         'プログラムID
Dim apintFcKbn        'FC区分
Dim apstrKiten        '基点日
Dim apstrBackURL      '遷移元URL
Dim apintKbn          '本部 or 店舗
Dim apstrGenkaDispFlg '原価表示区分設定ﾌﾗｸﾞ(1：原価表示区分を表示)
Dim aplngOutputType   '出力形式
Dim aplngPersonalCostRateCalculateMethod '出力形式

'ページ遷移用各パラメータ
Dim apBackFlg		  'シフトからの戻りフラグ

%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 12.4.3 新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************

	'変数の初期化
	apintErrorCd = 0
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apintFcKbn = CLng(Right(Session("PROCID"),1))
	apstrLogonId = Session("LOGONID")
	
	apBackFlg = CStr(Request("backFlgtef06"))
	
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
	
	'原価表示区分の表示設定(本部ユーザ時のみ実施)
	If (apintKbn = 1 and apintFcKbn = G_CON_FC_MODE_NORMAL) Or apintFcKbn = G_CON_FC_MODE_SVR Then
		If Not afGetGenkaDisplayFlg() Then
			apintErrorCd = SQL_NG
			Exit Sub
		End If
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
'*  更新履歴　　: Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*              : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'*              : Rev 24.8.6   V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************

    Dim xScroll

    xScroll = ""
    If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
        xScroll = "overflow: scroll;"
    End If

%>

<!-- HTML作成 -->
<html>
  <title><%cwStr(P_CON_TITLE)%></title>
  <head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%cwStr(TA_CSS)%>">
	<link rel="StyleSheet" type="text/css" href="../tar940/tar940.css">
	<% '共通CSS、JavaScriptファイルInclude
	   Call csIncludeCommonCssHtmlHeader()
	   Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
	   'クッキー操作関数呼出
	   Call csFixKeyCookie
	   Call csSetFixKeyCookieDdown
	   '個別JavaScript関数呼出
	   Call asCreateJavascriptForSearch()
	   Call asCreateJavascriptForMeisai()
	   '*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
       Call csIncludeCommonJavascript_Ta()
	   '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	   Call csIncludeTenpoSelectHeader()
	   Call csIncludeTenpoSearchHeader()
	   Call csIncludeKigyoSelectHeader()
	%>
  </head>
  
<% If apintErrorCd = 0 Then 
       'シフトからの戻り遷移の場合、明細を表示する
       If apBackFlg = "1" Then %>
		  <body onload="asjMeisaiDisplay();">
<%     Else 
		  'メニューからの遷移時は検索条件をCookieよりLoad %>
		  <body onload="asjLoadCookie();">
<%     End If
   Else 
      '画面初期表示時のｴﾗｰ発生時、全ｺﾏﾝﾄﾞﾎﾞﾀﾝを非表示に設定する %>
	  <body onload="asjSetItemHide('<%cwStr(apintErrorCd)%>')">
<% End  If %>

	<div id="idDivMain" style="<% = xScroll %>">
    <div class="divHeader">
	  <div class="divCommand">
	    <%'コマンド用のASPファイルをインクルード%>
	    <!--#INCLUDE FILE="command.asp"-->
	  </div>
	  <div class="divTitle" style="width:<%cwStr(P_CON_COL_WIDTH)%>;">
	    <%'タイトル用のASPファイルをインクルード%>
	      <!--#INCLUDE FILE="title.asp"-->
	  </div>
    </div>
    

<%	'Phaseが"CSV"の場合、CSV出力処理呼出
	If CStr(Request("hidPhase")) = "CSV" Then
	    If afDownLoad = False Then
            asEditError(G_CON_RESULT_CODE_NG)
	    End If
	End If %>
    
    <div class="divMain">
<%		If apintErrorCd = 0 Then
			'検索部作成 %>
			<div id="divKensaku" style="width:<%cwStr(P_CON_COL_WIDTH)%>;">
			  <div id="divKensakuFrame" class="divKensakuFrame">
<%					   Call asMakeSearchHTML() %>
			  </div>
			</div>
<%      Else
			'ｴﾗｰﾒｯｾｰｼﾞ表示
			Call asEditError(apintErrorCd)
		End If %> 
		
	  <%'明細部%>
	  <div id="divMeisai" style="width:100%;"></div>
	  
	  <%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	  <div id="divMeisaiForPDF" style="width:100%;"></div>
	  
	  <% 'CSVダウンロード時POST用フォーム %>
	  <form action="../<%cwStr(LCase(apstrPGID))%>/default.asp" method="post" id="idFrmDL" name="frmDL" target="_self">
	      <input type="hidden" name="hidPhase">
		  <input type="hidden" id="idHidStrMakeDateTime" name="hidStrMakeDateTime">
		  <input type="hidden" id="hidOutputType" name="hidOutputType">
		  <input type="hidden" id="hidPersonalCostRateCalculateMethod" name="hidPersonalCostRateCalculateMethod">
  	  <% 'セッションチェック用hidden項目
	 	 Call csSessionCheck_hiddenHtml()%>
	  </form>
	  
	  <%'検索待機中画像
	  Call csCommonAjaxWaitHtml()%>	
	</div>
	
	<%'ポップアップ時背景 & カレンダー%>
    <%Call csCommonDivHtml()%>
    
    <%'【POPUP】店舗検索画面%>
    <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
    <%Call csCreateTenpoSearchHtml()%>
  </div>
  </body>
</html>
<% End Sub %>