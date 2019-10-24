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
'*  更新履歴　　　: Rev 11.6.2 新規作成 by 佐藤
'*				  : Rev 11.6.16 レイアウト共通化 by 池松
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "売上報告書"		'プログラム名
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"
Const P_CON_COL_WIDTH = "885px"			'幅設定用

Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分

Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　　: Rev 11.6.16 新規作成 by 佐藤
'*				: Rev 11.6.16 レイアウト共通化 by 池松
'*              : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'************************************************************************
Dim xStr
Dim xTo
Dim xKiten

	'変数初期化
	apintErrFlg    = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn = CInt(Right(Session("PROCID"),1))
	apstrBackURL = "../" & LCase(apstrPGID) & "/default.asp"

	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		exit sub
	end if

	
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = SQL_NG
		Exit Sub	
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, apintKbn, apstrKitenbi, False) Then
		'企業リストが存在しません
		apintErrFlg = 2
		Exit Sub	
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Exit Sub
	End If
	
	apblnFCTenpoExistFlg = false
	'本部ﾛｸﾞｲﾝ時、FC店が存在するかのチェック
	If apintFcKbn = 0 and Trim(CStr(Session("wk_ComType"))) <> "4" Then
		If Not afFCTenpoExistCheck() Then
			apintErrFlg = SQL_NG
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
'*  更新履歴　　: 2011/06/01 Rev 11.6.2 新規作成 by 佐藤
'************************************************************************
Dim xPageTitle

	xPageTitle = "売上報告書"
	
	if apintFcKbn = 1 then
		xPageTitle = "売上報告書(F)"
	end if
%>
<!-- HTML作成 -->
<html>
  <head>
  <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
  <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
  <link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
  <link rel="StyleSheet" type="text/css" href="../tar050/tar050.css">
  <!-- デコード用 -->
  <script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader()
  Call csGetCookie
  Call csSetCookie
  Call csSetCookieDdown

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  Call asCreateJavascriptForMeisai()
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeKigyoSelectHeader()
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()

  '*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeCommonJavascript_Ta()
  
  '*** 詳細分析レイヤ表示用ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeDetailAnalyzeJavascriptHtmlHeader()
  

%>
  </head>
  <title><%= xPageTitle %></title>
  
  <body onload="asjOnLoad()">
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
    <%Call csCommonDivHtml()%>

    <%'【POPUP】店舗検索画面%>
    <%Call csCreateTenpoSearchHtml()%>
    
    <% '詳細分析表示 %>
    <% Call csDetailAnalyzeDivHtml()%>
  </div>
  </body>
  
<script Language="JavaScript">
<!--
    function asjOnLoad() {
	    var dispCnt;
	    var tenpoTani;
	    
	    // 画面表示初期処理
		if(<%=apintErrFlg%> == 0){
			dispCnt = '<%=request("hidDispCount")%>';
			if(dispCnt == "") {
				// 画面初期表示時(ﾒﾆｭｰ押下で遷移)
				asjLoadCookie();
				
			} else {
				
				// 検索ﾌﾗｸﾞONの場合に、検索処理を実行する
				if(frmKensaku.nextSearchExecuteFlg.value == 1){
					DelayExecute("asjPrepareExecuteForPageMove()");
				}
			}
			
		} else {
			// 検索でのDBエラー発生時、コマンドボタンを非活性にする
			asjSetImgKensakuDisplay(0);   // 検索実行ボタン
			asjSetImgPrevDisplay(0);		 // プレビューボタン
			asjSetImgBunsekiDisplay(0);	  // 詳細分析ボタン
			asjSetImgPdfSetDisplay(0);    // 帳票設定ボタン
			$("#idSearchLayer").hide();   // ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ

		}
	}
-->
</script>
</html>
<% End Sub %>