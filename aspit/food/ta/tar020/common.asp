<!-- common.asp -->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名: common.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "営業報告"			'プログラム名
CONST P_CON_PROGRAM_ID       = "TAR020" 'プログラムID
CONST P_CON_PROGRAM_ID_HONBU = "TAR020" 'プログラムID(本部、店舗)
CONST P_CON_PROGRAM_ID_SEE   = "TAR021" 'プログラムID(ジー)
CONST P_CON_PROGRAM_ID_SOR   = "TAR022" 'プログラムID(ザー)
CONST P_CON_PROGRAM_ID_SVR   = "TAR023" 'プログラムID(SVR)

CONST P_CON_PHASE_SEARCH     = 1    '検索実行
CONST P_CON_PHASE_CHANGEPAGE = 2	'ページ遷移
CONST P_CON_PHASE_PREVIEW    = 3    'プレビュー
CONST P_CON_PHASE_PDFALL     = 4    '全店舗PDF出力
CONST P_CON_PHASE_PDFSELECT  = 5	'選択店舗PDF出力

CONST P_CON_ERR_NODATA	        = 0		'対象なし
CONST P_CON_ERR_URIAGE	        = 1		'売上マスタ関連なし
CONST P_CON_ERR_KIGYOU	        = 2		'企業マスタ関連なし
CONST P_CON_ERR_TENPO	        = 3		'店舗マスタ関連なし
CONST P_CON_ERR_TOTAL	        = 4		'売上基本マスタに相違あり
CONST P_CON_ERR_DATABASE_ERROR  = 99	'データベースエラー

CONST P_CON_KIKAN_TANJITU	= 1	'単日指定
CONST P_CON_KIKAN_HANI		= 2	'範囲指定

CONST P_CON_SHUTURYOKU_TENPO	= 0	'店舗明細
CONST P_CON_SHUTURYOKU_GOUKEI	= 1	'総合計
CONST P_CON_SHUTURYOKU_ALL		= 2	'店舗明細＋総合計

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.29 新規作成 by 田坂
'************************************************************************
Sub asMain()

	'セッションの値設定
	Call cfSessionSet

	Call asMakeMain

	'セッションチェック
	If Not cfSessionCheck_t() Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

    'HTML生成
    Call asMake_Html()
    
End Sub	

'************************************************************************
'*	関数名	  : asMake_Html 
'*	機能概要  : Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.29 新規作成 by 田坂
'************************************************************************
Sub asMake_Html()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
'共通CSSインクルードを行うHTMLヘッダ文を作成
Call csIncludeCommonCssHtmlHeader()

'共通Javascriptインクルードを行うHTMLヘッダ文を作成
Call csIncludeCommonJavascriptHtmlHeader()

%>
<!-- マスタ系共通CSS -->
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">

<!-- 独自CSS -->
<link rel="StyleSheet" type="text/css" href="../<% = P_CON_PROGRAM_ID %>/<% = P_CON_PROGRAM_ID %>.css"/>

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader()
  Call csGetCookie
  Call csSetCookie
  Call csSetCookieDdown
  '*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeCommonJavascript_Ta()
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  Call csIncludeKigyoSelectHeader()
  '*** 詳細分析レイヤ表示用ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeDetailAnalyzeJavascriptHtmlHeader()
%>

<title><%=P_CON_TITLE%></title>
</head>

<body>
	<div id="idDivMain">
	    <div class="divHeader">

	    	<div class="divCommand">
	    		<!-- コマンド部HTML作成 -->
	            <!--#INCLUDE FILE="command.asp"-->
	    	</div>

	    	<div class="divTitle" style="width:810px;">
	    		<!-- タイトル部HTML作成 -->
	            <!--#INCLUDE FILE="title.asp"-->
	    	</div>

	    </div>

	    <div class="divMain">
	<%
	    '各画面HTML生成
	    Call asMakehtml_Kensaku()
	    Call asMakehtml_Meisai()
	%>
		<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
		<div id="divMeisaiForPDF" style="width:100%;"></div>
		
		<%'検索待機中画像
		Call csCommonAjaxWaitHtml()%>

	    </div>
		<!-- 詳細分析レイヤー -->
		<%Call csDetailAnalyzeDivHtml()%>

	    <!-- 共通Divを書き出すHTML文を作成 -->
	    <%Call csCommonDivHtml()%>
	</div>
</body>
</html>
<!--#INCLUDE FILE="command_js.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="title_js.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->

<%
End Sub

'************************************************************************
'*	関数名		: asOutputLogTxt 
'*	機能概要	: エラーログ出力
'*	引数		: vFunctionName	：ファンクション名
'*              : vFileName		：ファイル名
'*              : vSql			：SQL文
'*              : vMessage		：エラー内容
'*	備考		: 
'*	更新履歴	: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Sub asOutputLogTxt(ByVal vFunctionName,ByVal vFileName,ByVal vSql,ByVal vMessage)
	Dim xMessage

	xMessage = vFunctionName
	xMessage = xMessage & "(" & vFileName & ")"
	If Len(xMessage) Then
		xMessage = xMessage & "：" & vMessage
	End If
	xMessage = xMessage & "【Err.Description】" & Err.Description
	If Len(vSql) Then
		xMessage = xMessage & "【SQL】" & vSql
	End If

	'エラーログ
	Call csOutputLogTxt(Err.Number,xMessage,"Error",SESSION("PROCID"))
End Sub

'************************************************************************
'*  関数名		: afGetHyoujijun
'*  機能概要	: 表示順を取得
'*  引数		: 無し
'*  戻り値		: 企業名称
'*  備考		:
'*  更新履歴	: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afGetHyoujijun()
	Dim xSql
	Dim xResult
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示順 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 表示店舗CD = " & Session("wk_BrcCD")

	'SQL実行
	xResult = ""
	Select Case cfGetSearchData(xSql,xResult,true)
		Case SQL_NG
			Call asOutputLogTxt("afGetHyoujijun","crw.asp",xSql,"")
			Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
	End Select

	afGetHyoujijun = xResult
	
End Function
%>