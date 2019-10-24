<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名: common.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev.12.6.22 新規作成 by 田坂
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "受注一括入力"    'プログラム名
CONST P_CON_PROGRAM_ID = "GJF270"     'プログラムID

'処理フェーズ
CONST P_CON_PHASE_LOAD_SELECT_EIGYOUSHO     = 1 '営業所セレクト選択肢取得
CONST P_CON_PHASE_LOAD_SELECT_KIGYOU        = 2 '企業セレクト選択肢取得
CONST P_CON_PHASE_LOAD_SELECT_TENPO         = 3 '店舗セレクト選択肢取得
CONST P_CON_PHASE_LOAD_SELECT_BUMON         = 4 '部門セレクト選択肢取得
CONST P_CON_PHASE_LOAD_SELECT_KAMOKU        = 5 '科目セレクト選択肢取得
CONST P_CON_PHASE_LOAD_SELECT_HATTYUBUNRUI  = 6 '発注分類セレクト選択肢取得
CONST P_CON_PHASE_LOAD_SELECT_DAIBUNRUI     = 7 '大分類セレクト選択肢取得
CONST P_CON_PHASE_LOAD_SELECT_HAISOUPATTERN = 8 '配送パターンセレクト選択肢取得
CONST P_CON_PHASE_CHECK_KINGAKU             = 9 '金額入力チェック

'数量単位
CONST P_CON_SUURYOUTANNI_SHUKKA = 1 '出荷単位
CONST P_CON_SUURYOUTANNI_JUTYUU = 2 '受注単位

'表示順
CONST P_CON_SORT_ORDERBOOK                  = 1 'オーダブック(標準)
CONST P_CON_SORT_YUSEN_DAIBUNRUI_SHOKUZAI   = 2 '優先順位,大分類CD,食材CD
CONST P_CON_SORT_SHOKUZAICODE               = 3 '食材コード
CONST P_CON_SORT_SHOKUZAIMEISHOU            = 4 '食材名称

'メッセージ
CONST P_CON_MSG_NODATA            = 0  '検索結果無し
CONST P_CON_MSG_KIGYOU_NODATA     = 1  '企業セレクト無し
CONST P_CON_MSG_KAMOKU_NODATA	  = 2  '科目セレクト無し
CONST P_CON_MSG_KAIKAKESIMEZUMI   = 3  '買掛締済
CONST P_CON_MSG_KOUSINKANRYOU     = 4  '更新
CONST P_CON_MSG_NODATA_FOR_UPDATE = 5  '更新対象データ無し
CONST P_CON_MSG_DATABASE		  = 99 'データベースエラー


'************************************************************************
'*	関数名		: asCreateHtml_Head
'*	機能概要	: Hhml生成(Head)
'*	引数		: 無し
'*	備考		: 
'*	更新履歴	: Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_Head
%>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title><%= P_CON_TITLE %></title>
<script type="text/javascript">
<!--
    history.forward(); //ブラウザの戻るボタンを無効化
//-->
</script>
</head>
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
'*	更新履歴	: Rev.12.6.22 新規作成 by 田坂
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
'*	関数名		: asPutActionLog 
'*	機能概要	: アクションログ出力
'*	引数		: vProcessName：処理名
'*              : vSql        ：SQL文
'*	備考		: 
'*	更新履歴	: Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Sub asPutActionLog(ByVal vProcessName,ByVal vSql)
    Call csPutActionLog("action_asp", vProcessName, vSql, SESSION("PROCID"), "S", Session("WK_ComCD"))
End Sub
%>