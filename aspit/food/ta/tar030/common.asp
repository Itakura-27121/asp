<!-- common.asp -->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名: common.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "時間別売上"		'プログラム名
CONST P_CON_PROGRAM_ID       = "TAR030" 'プログラムID
CONST P_CON_PROGRAM_ID_HONBU = "TAR030" 'プログラムID(本部、店舗)
CONST P_CON_PROGRAM_ID_SEE   = "TAR031" 'プログラムID(ジー)
CONST P_CON_PROGRAM_ID_SOR   = "TAR032" 'プログラムID(ザー)
CONST P_CON_PROGRAM_ID_SVR   = "TAR033" 'プログラムID(SVR)
' Add -S- Rev 13.2.27
CONST P_CON_PROGRAM_ID_HONBU_TORA = "TAR035" 'プログラムID(本部、店舗)	【虎Corp】
CONST P_CON_PROGRAM_ID_SVR_TORA   = "TAR038" 'プログラムID(SVR)			【虎Corp】
' Add -E- Rev 13.2.27

CONST P_CON_PHASE_GRAPH				= 0	'グラフ(金額/数量)
CONST P_CON_PHASE_PREVIEW			= 1	'プレビュー
CONST P_CON_PHASE_GRAPH_KOUSEIHI	= 2	'グラフ(構成比)
CONST P_CON_PHASE_SEARCH			= 3 '検索実行
CONST P_CON_PHASE_CHANGEPAGE		= 4	'ページ遷移
CONST P_CON_PHASE_PDFALL			= 5 '全店舗PDF出力
CONST P_CON_PHASE_PDFSELECT			= 6	'選択店舗PDF出力

CONST P_CON_ERR_NODATA	        = 0		'対象なし
CONST P_CON_ERR_URIAGE	        = 1		'売上マスタ関連なし
CONST P_CON_ERR_KIGYOU	        = 2		'企業マスタ関連なし
CONST P_CON_ERR_TENPO	        = 3		'店舗マスタ関連なし
CONST P_CON_ERR_DATABASE_ERROR  = 99	'データベースエラー

CONST P_CON_KIKAN_TANJITU	= 1	'単日指定
CONST P_CON_KIKAN_HANI		= 2	'範囲指定

CONST P_CON_JIKAN_RAITEN	= 1	'来店時間
CONST P_CON_JIKAN_SEISAN	= 2	'精算時間

CONST P_CON_SORT_KYAKUSUU	= 1	'客数
CONST P_CON_SORT_KINGAKU	= 2	'金額
CONST P_CON_SORT_JIKAN		= 3	'時間

CONST P_CON_SHUTURYOKU_TENPO	= 0	'店舗明細
CONST P_CON_SHUTURYOKU_GOUKEI	= 1	'総合計
CONST P_CON_SHUTURYOKU_ALL		= 2	'店舗明細＋総合計

' Add -S- Rev 13.2.27
CONST P_CON_TORA_CORP_OFF		= 0	'虎Corp(OFF)
CONST P_CON_TORA_CORP_ON		= 1	'虎Corp(ON)
CONST P_CON_OTYPE_NORMAL		= 0	'出力種類(時間別売上一覧)
CONST P_CON_OTYPE_IN_OUT		= 1	'出力種類(IN/OUT別時間別売上一覧)
' Add -E- Rev 13.2.27

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン
'*	引数	  : vToraCorpFlg		: 虎Corpのフラグ(0:OFF/1:ON)
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
' Upd -S- Rev 13.2.27
'Sub asMain()
Sub asMain(vToraCorpFlg)
' Upd -E- Rev 13.2.27

	'セッションの値設定
	Call cfSessionSet

	Call asMakeMain
	
	'セッションチェック
	If Not cfSessionCheck_t() Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

    'HTML生成
' Upd -S- Rev 13.2.27
'    Call asMake_Html()
    Call asMake_Html(vToraCorpFlg)
' Upd -E- Rev 13.2.27
    
End Sub	

'************************************************************************
'*	関数名	  : asMake_Html 
'*	機能概要  : Html作成
'*	引数	  : vToraCorpFlg		: 虎Corpのフラグ(0:OFF/1:ON)
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
' Upd -S- Rev 13.2.27
'Sub asMake_Html()
Sub asMake_Html(vToraCorpFlg)
' Upd -E- Rev 13.2.27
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

	    	<div class="divTitle" style="width:800px;">
	    		<!-- タイトル部HTML作成 -->
	            <!--#INCLUDE FILE="title.asp"-->
	    	</div>

	    </div>

	    <div class="divMain">
	<%
	    '各画面HTML生成
' Upd -S- Rev 13.2.27
'	    Call asMakehtml_Kensaku()
	    Call asMakehtml_Kensaku(vToraCorpFlg)
' Upd -E- Rev 13.2.27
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
'*	更新履歴	: Rev.11.7.7 新規作成 by 田坂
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