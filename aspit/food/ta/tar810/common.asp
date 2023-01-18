<!-- common.asp -->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名: common.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*            : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831)
'*            : Rev 23.1.13 V2A9-345 売上比較分析機能の表示内容改修（s-1136）by メーダーヴィ
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "売上比較分析"		'プログラム名
CONST P_CON_PROGRAM_ID       = "TAR810"	'プログラムID
CONST P_CON_PROGRAM_ID_HONBU = "TAR810"		'プログラムID(本部、店舗)
CONST P_CON_PROGRAM_ID_SEE   = "TAR811"		'プログラムID(ジー)
CONST P_CON_PROGRAM_ID_SOR   = "TAR812"		'プログラムID(ザー)
CONST P_CON_PROGRAM_ID_SVR   = "TAR813"		'プログラムID(SVR)

CONST P_CON_PHASE_SEARCH     = 1    '検索実行
CONST P_CON_PHASE_CHANGEPAGE = 2	'ページ遷移
CONST P_CON_PHASE_PREVIEW    = 3    'プレビュー
CONST P_CON_PHASE_PDFALL     = 4    '全店舗PDF出力
CONST P_CON_PHASE_PDFSELECT  = 5	'選択店舗PDF出力

CONST P_CON_PHASE_HIKAKU_NIKKEI		= 1 '日計比較
CONST P_CON_PHASE_HIKAKU_JIKANTAI	= 2	'時間帯比較
CONST P_CON_PHASE_HIKAKU_JIKAN		= 3 '時間比較
CONST P_CON_PHASE_HIKAKU_BUMON		= 4 '部門比較
CONST P_CON_PHASE_HIKAKU_MENU		= 5	'メニュー比較
CONST P_CON_PHASE_LOADTENPOSELECT	= 6	'店舗セレクトボックス読み込み
CONST P_CON_PHASE_LOADBUNSEKISELECT	= 7	'分析グループセレクトボックス読み込み

CONST P_CON_ERR_NODATA				= 0		'対象なし
CONST P_CON_ERR_NIKKEI_TITLE_NODATA	= 1		'日計出力項目関連なし
CONST P_CON_ERR_URIAGE				= 2		'売上マスタ関連なし
CONST P_CON_ERR_DATABASE_ERROR		= 99	'データベースエラー

'比較対象
CONST P_CON_HIKAKUTAISHOU_TENPO  = 1	'店舗
CONST P_CON_HIKAKUTAISHOU_HIDUKE = 2	'日付

'対象曜日（Z_年月日.曜日区分）
CONST P_CON_TAISHOUYOUBI_SUNDAY		= 1	'日
CONST P_CON_TAISHOUYOUBI_MONDAY		= 2	'月
CONST P_CON_TAISHOUYOUBI_TUESDAY	= 3	'火
CONST P_CON_TAISHOUYOUBI_WEDNESDAY	= 4	'水
CONST P_CON_TAISHOUYOUBI_THURSDAY	= 5	'木
CONST P_CON_TAISHOUYOUBI_FRIDAY		= 6	'金
CONST P_CON_TAISHOUYOUBI_SATURDAY	= 7	'土

'対象曜日（Z_年月日.祝日祝前日区分）
CONST P_CON_TAISHOUYOUBI_NOT_HOLIDAY_AND_BEFORE_HOLIDAY	= 0	'祝でも祝前でもない
CONST P_CON_TAISHOUYOUBI_HOLIDAY		= 1	'祝
CONST P_CON_TAISHOUYOUBI_BEFORE_HOLIDAY	= 2	'祝前
CONST P_CON_TAISHOUYOUBI_HOLIDAY_AND_BEFORE_HOLIDAY	= 3	'祝かつ祝前

CONST P_CON_HOLIDAY_INCLUDE		= 1	'祝日の売上を含める
CONST P_CON_HOLIDAY_NOT_INCLUDE	= 2	'祝日の売上を含めない

CONST P_CON_KIKAN_TANJITU	= 1	'単日指定
CONST P_CON_KIKAN_HANI		= 2	'範囲指定

CONST P_CON_DATEJOUKEN_NENDO	= 1	'年度
CONST P_CON_DATEJOUKEN_GETUDO	= 2	'月度
CONST P_CON_DATEJOUKEN_NITI		= 3	'日

'比較項目
CONST P_CON_HIKAKUKOUMOKU_SETTEIKOUMOKU	= 1	'設定項目
CONST P_CON_HIKAKUKOUMOKU_ZENKOUMOKU	= 2	'全項目

'表示順
CONST P_CON_HYOUJIJUN_JUNURI		= 1	'純売（税込） 分析金額対応により「金額」
CONST P_CON_HYOUJIJUN_YOSAN			= 2	'予算
CONST P_CON_HYOUJIJUN_KYAKUSU		= 3	'客数
CONST P_CON_HYOUJIJUN_KYAKUSUYOSAN	= 4	'客数予算
CONST P_CON_HYOUJIJUN_GYOUTAICD		= 5	'業態CD
CONST P_CON_HYOUJIJUN_TIKUCD		= 6	'地区CD
CONST P_CON_HYOUJIJUN_TENPOCD		= 7	'店舗CD

CONST P_CON_SHUTURYOKU_TENPO	= 1	'店舗明細
CONST P_CON_SHUTURYOKU_GOUKEI	= 2	'総合計
CONST P_CON_SHUTURYOKU_ALL		= 3	'店舗明細＋総合計

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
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
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Sub asMake_Html()
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=x-sjis"/>
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0"/>
<%
'共通CSSインクルードを行うHTMLヘッダ文を作成
Call csIncludeCommonCssHtmlHeader()

%>
<!-- 売上管理共通CSS -->
<link rel="StyleSheet" type="text/css" href="<% cwStr(TA_CSS) %>"/>

<!-- 独自CSS -->
<link rel="StyleSheet" type="text/css" href="../<% cwStr(P_CON_PROGRAM_ID) %>/<% cwStr(P_CON_PROGRAM_ID) %>.css?20180806a"/>

<%'*** 共通JavaScript読込 ***  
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

	    	<div class="divTitle" style="width:840px;">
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
'*	更新履歴	: Rev.11.8.1 新規作成 by 田坂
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
'*  関数名　　: asErrorHTML
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: pErrCd :エラーの種類
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Sub asErrorHTML(ByVal vErrCd)
	Dim xMsg  'エラーメッセージ

	Select Case vErrCd
		Case P_CON_ERR_NODATA
			xMsg = MSG_INF007
		Case P_CON_ERR_NIKKEI_TITLE_NODATA
			xMsg = MSG_INF017
		Case P_CON_ERR_URIAGE
			xMsg = Replace(MSG_INF006, "{0}", "売上基本マスタ")
		Case Else
			xMsg = MSG_ERR001
	End Select
%>
<br>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%">
<tr align="center">
	<td nowrap align="center"><font color="red"><b><% = xMsg %></b></font></td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>