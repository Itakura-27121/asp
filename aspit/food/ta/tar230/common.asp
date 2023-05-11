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
<!--#INCLUDE FILE="../../../food/common_t/vbs_ReferLimitDate.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="default_vbsfunction.asp"-->

<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.26 新規作成 by 池松
'*  　　　　　　　: Rev 12.1.23 出力レイアウト追加 by 神田
'*  　　　　　　　: Rev 13.1.15 直営FC別売上表示機能追加 by 神田
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 15.1.5  計出力内容の追加  by 内田
'*                : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "予算実績表(店舗別)"  'プログラム名
Const P_CON_COL_WIDTH = "820px"			  '幅設定用
'TODO：【障害②】定数定義
Const P_CON_PG_KEY = "TAR230"             'プログラム識別キー

Dim aplngKigyoCd	  'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd	  'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrLogonId	  'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintErrorCd      'ｴﾗｰｺｰﾄﾞ
Dim apstrPGID         'プログラムID
Dim apintFcKbn        'FC区分
Dim apstrKiten        '基点日
Dim apstrBackURL      '遷移元URL
Dim apintKbn          '本部 or 店舗
Dim apstrReferWorkCreateDate    '参照日付用ワークテーブル作成日時
%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 11.7.26 新規作成 by 池松
'*              : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************

	'変数の初期化
	apintErrorCd = 0
	aplngKigyoCd = Session("wk_ComCD")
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

	'金額表示区分表示ﾌﾗｸﾞを取得
	If Not afGetKingakuKubun() Then Exit Sub

	'FC店舗存在チェック
	If Not afCheckFcTenpo() Then Exit Sub

    '参照日を取得
    If Trim(Session("ComType")) <> CON_ASPIT Then
        '管理者以外ログインの場合
        If apstrPGID = "TAR230" Then
            '企業ユーザー用の共通関数で参照期間を取得
            'TODO：【障害②】定数のプログラム識別キーを引数に設定
            If Not afGetLimitDateForKigyoUser(P_CON_PG_KEY) Then
                apintErrorCd = 4
                Exit Sub
            End If
        Else    
            'FCジー/ザー・SVR用の共通関数で参照期間のワークテーブルを作成
            '参照期間は企業名セレクトボックスのonchangeイベントで取得するためここでは不要
            'システム日付取得（参照日付用ワークテーブル作成日時に設定）
            apstrReferWorkCreateDate = cfSetDatetime()
            'TODO：【障害②】定数のプログラム識別キーを引数に設定
            If Not afGetLimitDateWorkTable(P_CON_PG_KEY, apstrReferWorkCreateDate) Then
                apintErrorCd = 4
                Exit Sub
            Else
                If CInt(Right(Trim(CStr(SESSION("PROCID"))), 1)) = 3 Then
                    'SVRユーザの場合
                    'TODO：【障害②】引数を定数のプログラム識別キーに変更
                    If Not afGetLimitDate(P_CON_PG_KEY, 0, apstrReferWorkCreateDate) Then
                        apintErrorCd = 4
                        Exit Sub
                    End If
                End If
            End If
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
'*  更新履歴　　: Rev 11.7.26 新規作成 by 池松
'*              : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
%>

<!-- HTML作成 -->
<html>
  <title><%= P_CON_TITLE %></title>
  <head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
    <link rel="StyleSheet" type="text/css" href="../tar230/tar230.css">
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
	%>
  </head>
  
<% if apintErrorCd = 0 then 
       '遷移してきた場合は、検索条件のCookieからのﾛｰﾄﾞを行わない
       if request("hidDispCount") <> "" then %>
		   <body onload="asjSearchExecute();asjChangeOutputPattern();">
<%     else %>
		   <body onload="asjLoadCookie();asjChangeOutputPattern();">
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
	  <div class="divTitle" style="width:<%=P_CON_COL_WIDTH%>;">
	    <%'タイトル用のASPファイルをインクルード%>
	      <!--#INCLUDE FILE="title.asp"-->
	  </div>
    </div>

    <div class="divMain" id="divKensakuMeisai">
<%		If apintErrorCd = 0 Then
			'検索部作成 %>
			<div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
		      <div id="divKensakuFrame" class="divKensakuFrame">
<%				Call asMakeSearchHTML() %>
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
  </div>
  </body>
</html>
<% End Sub %>