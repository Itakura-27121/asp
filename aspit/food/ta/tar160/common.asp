<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.2 新規作成 by 池松
'*          　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*                : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "ABC分析"		'プログラム名
Const P_CON_COL_WIDTH = "900px"		'幅設定用

Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apintFcKbn        'FC区分
Dim apstrKiten        '基点日

Dim apstrSanshoNendo        '参照年度
Dim apstrSanshoGatudo       '参照月度
Dim apstrSanshoDay          '参照日付
Dim apstrSanshoSysDate      '参照年度と比較するためのSYS年度
Dim apstrSanshoDisp         '参照情報
%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　　: Rev 11.6.2 新規作成 by 池松
'*          　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*              : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Dim xStr
Dim xTo
Dim xResult

	'変数初期化
	apintErrFlg  = 0
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID    = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn   = CLng(Right(Session("PROCID"),1))
	apstrBackURL = "../" & LCase(apstrPGID) & "/default.asp"
	
	If Session("wk_ComType") = "3" Or Session("wk_ComType") = "5" Then
		'本部
		apintKbn = 1
	ElseIf Session("wk_ComType") = "4" Then
		'店舗
		apintKbn = 0
	End If
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If

	'検索条件の日付ﾃﾞｰﾀ取得
	If Not afGetHiduke() Then Exit Sub
	
	'売上金額税抜き計算区分取得
	If Not afGetUrikinZeinukiKubun() Then Exit Sub

	'閉店の基点日を取得
	Call csGetGetudoDate(apstrDefMonth,apstrKessanD,apintGetudoFlg,apstrKiten,xTo)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = SQL_NG
		Exit Sub	
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Exit Sub
	End If
	
	If Not cfIsExsistChikuList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
		'地区リストが存在しません
		apintErrFlg = 6
		Exit Sub
	End If
	
	If Not cfIsExsistGyotaiList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
		'業態リストが存在しません
		apintErrFlg = 7
		Exit Sub
	End If

	'FC店舗存在チェック
	'初期値は「FC店舗存在無し」
	apblnFcTenpoDisplay = False
	If CStr(Session("wk_ComType")) = CON_HONBU And CStr(apintFcKbn) = "0" Then
		'本部ログイン
		If cfIsExsistKigyoFcOwnerList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) = True Then
			'ﾃﾞｰﾀ有りの場合、「FC店舗存在」
			apblnFcTenpoDisplay = True
		End If
	End If

    '対象参照期間取得(管理者以外)
    If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
        xResult = afGetSanshoKikan(aplngKigyoCd, apstrPGID, False, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoDay, apstrSanshoSysDate)
        Select Case xResult
        Case SQL_SUCCESS
            apstrSanshoDisp = "年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、日：" & apstrSanshoDay & "以降のデータが参照可能です。"
        Case SQL_DATA_NONE
            apstrSanshoDisp = ""
        Case SQL_NG
            apintErrFlg = SQL_NG
            Exit Sub
        End Select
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
'*  更新履歴　　: Rev 11.6.2 新規作成 by 池松
'************************************************************************
Dim xPageTitle

	xPageTitle = P_CON_TITLE
	
	If apintFcKbn = 1 Then
		xPageTitle = P_CON_TITLE & "(F)"
	End If
%>
<html>
  <head>
  <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
  <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
  <link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
  <link rel="StyleSheet" type="text/css" href="../tar160/tar160.css">
<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader()
  Call csGetCookie
  Call csSetCookie
  Call csSetCookieDdown
  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  Call asCreateJavascriptForMeisai()
  '*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeCommonJavascript_Ta()
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  Call csIncludeChikuSelectHeader()
  Call csIncludeGyotaiSelectHeader()
  Call csIncludeKigyoSelectHeader()

  Call csIncludeKigyoFcOwnerSelectHeader()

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
<%	  if apintErrFlg = 0 then
	      '検索部作成 %>
	      <div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
		    <div id="divKensakuFrame" class="divKensakuFrame">
<%			    Call asKensakuMain() %>
	        </div>
		  </div>
<%	  else 
	      Call asEditError(apintErrFlg)
	  end if %>

	  <%'明細部%>
	  <div id="divMeisai"></div>
	  
	  <%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	  <div id="divMeisaiForPDF" style="width:95%;"></div>
	  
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
  
<script Language="JavaScript">
<!--
    function asjOnLoad() {
	    var dispCnt;
	    var tenpoTani;
	    
	    // 画面表示初期処理
		if(<%=apintErrFlg%> == 0){
			// 画面表示初期処理(遷移時はロードしない))
			dispCnt = '<%=request("hidDispCount")%>';
			if(dispCnt == "") {
				// 画面初期表示時(ﾒﾆｭｰ押下で遷移)
				asjLoadCookie();
			} else {
				// 画面遷移時(他画面より)本部ﾛｸﾞｲﾝ時のみ、出力区分による制御を行う
				if(<%=apintKbn%> == 1){
					tenpoTani = $("input[name=rdoTenpoTani]:checked").val();
					asKbnChange(parseInt(tenpoTani) - 1);
				}
				
				// 検索ﾌﾗｸﾞONの場合に、検索処理を実行する
				if(frmKensaku.nextSearchExecuteFlg.value == 1){
					DelayExecute("asjPrepareExecuteForPageMove()")
				}
			}
		} else {
			// HTML初期表示時にDBエラー発生の場合、コマンドボタンは非表示
			asjSetImgKensakuDisplay(0);   // 検索実行ボタン
			asjSetImgPrevDisplay(0);	  // プレビューボタン
			asjSetImgBunsekiDisplay(0);	  // 詳細分析ボタン
			asjSetImgPdfSetDisplay(0);    // 帳票設定ボタン
			$("#idSearchLayer").hide();   // ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		}
	}
-->
</script>
</html>
<% End Sub %>