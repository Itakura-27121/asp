<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名: common.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev.11.11.24 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*	 　　　　 : Rev 13.12.5  複数便対応 by 内田
'*	 　　　　 : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*            : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*			  : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.3.21  V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 鶴丸
'*            : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "受注照会"		'プログラム名
CONST P_CON_PROGRAM_ID = "TJF010"   'プログラムID

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10006	'サブタイトルID
Const P_CON_SUB_TITLE_NO = 0	    'サブタイトル枝番
Dim apstrTitle_SubTitle
Dim apintDefault_ErrCd
apintDefault_ErrCd = 0

CONST P_CON_SEARCH_CONDITION_WIDTH = "700px"  '検索条件の幅(px)

'フェーズ
CONST P_CON_PHASE_SEARCH    = 1 '検索実行
CONST P_CON_PHASE_PREVIEW   = 2 'プレビュー
CONST P_CON_PHASE_TENPOBETU = 3 '店舗別受注状況
CONST P_CON_PHASE_DOWNLOAD1 = 4	'ダウンロード(データ確認)
CONST P_CON_PHASE_DOWNLOAD2 = 5	'ダウンロード(CSV出力)
CONST P_CON_PHASE_SELECTPDF = 6	'選択データ出力(PDF)
CONST P_CON_PHASE_SELECTCSV1= 7	'選択データ出力(CSVデータ確認)
CONST P_CON_PHASE_SELECTCSV2= 8	'選択データ出力(CSV出力)
CONST P_CON_PHASE_MODORU    = 9	'戻る
CONST P_CON_PHASE_HYOUJI    = 10'受注内容表示
CONST P_CON_PHASE_PAGE_MOVE = 11'ページ移動(受注内容表示)
CONST P_CON_PHASE_MODORU_KIGYO = 12'戻る(受注内容表示→企業選択)
CONST P_CON_PHASE_MODORU_TENPO = 13'戻る(受注内容表示→店舗選択)

'フェーズ_タブレット用
CONST P_CON_PHASE_COMMAND1  = 1 '[メニュー]表示
CONST P_CON_PHASE_COMMAND2  = 2 '[メニュー][戻る]表示


'エラー区分
CONST P_CON_ERR_NODATA				= 0		'対象なし
CONST P_CON_ERR_NOKIGYO             = 1		'紐付く企業無し
CONST P_CON_ERR_INIT_PROC           = 2		'初期処理でのエラー
CONST P_CON_ERR_OVER_30DAYS         = 3     '対象期間30日超
CONST P_CON_ERR_DATABASE_ERROR		= 99	'データベースエラー

'出力単位
CONST P_CON_SHUTURYOKUTANNI_KIGYOU = 1	'企業
CONST P_CON_SHUTURYOKUTANNI_TENPO  = 2	'店舗
CONST P_CON_SHUTURYOKUTANNI_MEISAI = 3	'明細

'日付指定(受注日/納品日)
CONST P_CON_HIDUKESITEI_JUTYUBI   = 1	'受注日
CONST P_CON_HIDUKESITEI_NOUHINBI  = 2	'納品日
CONST P_CON_HIDUKESITEI_PICKINGBI = 3	'ﾋﾟｯｷﾝｸﾞ日

'日付指定(単日指定/範囲指定)
CONST P_CON_HIDUKESITEI_TANJITU = 1	'単日指定
CONST P_CON_HIDUKESITEI_HANNI   = 2	'範囲指定

'改ページ
CONST P_CON_KAIPAGE_NASI        = 1	'なし
CONST P_CON_KAIPAGE_TENPOTANI   = 2	'店舗単位

'受注内容出力単位(伝票単位/食材単位(店舗別))
CONST P_CON_SHUTURYOKUTANNI_DENPYO   = 1	'伝票単位
CONST P_CON_SHUTURYOKUTANNI_SHOKUZAI = 2	'食材単位(店舗別)

'食材表示単位(単価単位/発注単位)
CONST P_CON_SHOKUZAITANNI_TANKA  = 1	'単価単位
CONST P_CON_SHOKUZAITANNI_HACCHU = 2	'発注単位

'曜日背景色区分
CONST P_CON_DOYOUBI             = 1	'土曜日
CONST P_CON_NITISHUKUSAIJITU    = 2	'日曜祝祭日

'配送ﾊﾟﾀｰﾝ改ページ
Const P_CON_PAGE_BREAK_OFF          = 1 '配送ﾊﾟﾀｰﾝごとに改ページしない 
Const P_CON_PAGE_BREAK_ON           = 0 '配送ﾊﾟﾀｰﾝごとに改ページする

'発注区分対象
Const P_CON_HATTYU_KBN_ALL        = 0	'全て
Const P_CON_HATTYU_KBN_NORMAL     = 1	'通常発注分
Const P_CON_HATTYU_KBN_ADD        = 2	'通常締後の追加発注分のみ
Const P_CON_TUIKAHACCHU_IMG		  = "★" '追加発注分で出される星

'発注区分の条件絞り込みに使うテーブルのﾌﾗｸﾞ
Const P_CON_TABLE_NYUUSYUKKA_SUB	= 1
Const P_CON_TABLE_HACCHU_COMMENT	= 2
Const P_CON_TABLE_JUCHU_DL_VIEW		= 3

'伝票種別
Const P_CON_DENPYO_SHUBETU_ALL            = 0	'全て
Const P_CON_DENPYO_SHUBETU_NORMAL         = 1	'通常伝票
Const P_CON_DENPYO_SHUBETU_CHOKUSOU = 2	'直送伝票

'MNT_受注照会DL項目の項目ID
Const P_CON_SHIIRESAKIZISYAKANRICODE = 48 '項目名：仕入先自社管理コード

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = false
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【メンテナンス  特別置換ラベル】
Dim apstrLabelJuchubi
Dim apstrLabelNohinbi
Dim apstrLabelHacchubi

'【営業所無しユーザ全営業所操作フラグ】
Dim apEigyoshoResultFlg

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.11.16 新規作成 by 田坂
'************************************************************************
Sub asMain()

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	' デバッグモード向け共通処理呼出
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)

	If cfConnectDatabase Then
		apstrTitle_SubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, P_CON_PROGRAM_ID, apblnConst_DebugMode)
		'DB接続解除
		Call cfCloseDatabase
    Else
        apintDefault_ErrCd = 99
    End If
    
    '特別置換ラベル用データを取得
    If Not afGetSpecialLbl(True) Then
    	apintDefault_ErrCd = 99
    End If
    
	'HTML生成
	Call asMake_Html()

End Sub

'************************************************************************
'*	関数名	  : asMake_Html 
'*	機能概要  : Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.11.16 新規作成 by 田坂
'*	          : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*	          : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Sub asMake_Html()

Dim xTableClass

	Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
		Case G_CON_DEVICE_PC
			xTableClass = "tbl_ShokuzaiMeisai"
		Case Else
			xTableClass = "tbl_ShokuzaiMeisai_Tablet"
	End Select
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=x-sjis"/>
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0"/>
<%Select Case cfGetDeviceTypeWithoutOS
  Case G_CON_DEVICE_SMARTPHONE,G_CON_DEVICE_TABLET%>
	<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<%End Select%>
<%
'共通CSSインクルードを行うHTMLヘッダ文を作成
Call csIncludeCommonCssHtmlHeader()

If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
	'Android用ｽﾀｲﾙｼｰﾄの適用%>
	<link rel="StyleSheet" type="text/css" href="../../common/ss_common_Android.css">
<%
End If
%>
<!-- 業者_受注管理共通CSS -->
<link rel="StyleSheet" type="text/css" href="<% = TJ_CSS %>"/>

<%Select Case cfGetDeviceTypeWithoutOS
  Case G_CON_DEVICE_TABLET%>
	<!--タブレット-->
	<link rel="StyleSheet" type="text/css" href="<%= TJ_TABRET_CSS %>">
<%Case G_CON_DEVICE_SMARTPHONE%>
	<!--スマートフォン用-->
	<link rel="StyleSheet" type="text/css" href="<%= TJ_SMARTPHONE_CSS %>">
<%End Select%>

<!-- 独自CSS -->
<link rel="StyleSheet" type="text/css" href="<% = P_CON_PROGRAM_ID %>.css?Rev=24.7.25"/>

<%
'*** 共通JavaScript読込 ***
Call csIncludeCommonJavascriptHtmlHeader()

'クッキー
Call csGetCookie
Call csSetCookie
'*** 日付ｾﾚｸﾄ用ﾌﾟﾛｼｰｼﾞｬ ***
Call csIncludeCommonJavascript_Tj()

'デバッグモード向け共通処理呼出
Call csWriteJavaScriptDebugInformation(apblnConst_DebugMode, apDebugInformation)

'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***

'営業所Select関数
Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
'営業所検索関数
Call csIncludeEigyoshoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
'企業Select関数
Call csIncludeSKigyoSelectHeader()
'企業検索関数
Call csIncludeSKigyoSearchHeader()
'科目Select関数
Call csIncludeSKamokuSelectHeader()
'配送パターンSelect関数
Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idShiiresakiHaisouPatternSelector", apblnConst_DebugMode)
%>
<title><%=P_CON_TITLE%></title>
</head>

<body>
	<div id="idDivMain">

<%  Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_PC%>
		<!--PCの場合-->

		<div class="divHeader">
	        <table width="100%">
		    <tr height="80px">
			    <td>
					<div class="divCommand divCommandLock"  style="z-index:11; height:87px;">
						<!-- コマンド部HTML作成 -->
						<!--#INCLUDE FILE="command.asp"-->
					</div>
			    </td>
		    </tr>
		    <tr>
			    <td>
					<div class="divTitle" style=width:<%= P_CON_SEARCH_CONDITION_WIDTH%>;>
						<!-- タイトル部HTML作成 -->
						<!--#INCLUDE FILE="title.asp"-->
					</div>
			    </td>
		    </tr>
		    </table>
		</div>
<%  Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
	<!--タブレット、スマートフォンの場合-->
		<div id="iddivCommand"></div>
		<script type="text/javascript">
			//Ajax処理
			$("#iddivCommand").load("ajax_multidevice.asp"
			, {
				Phase               : <%= P_CON_PHASE_COMMAND1 %>
			}
			, function (text, status, request) {
			});
		</script>
<%  End Select%>
	<!--#INCLUDE FILE="command_js.asp"-->
	<!--#INCLUDE FILE="title_js.asp"-->

		<div class="divMain">
			<div id="wrapper">
				<div id="scroller">
<%
					If apintDefault_ErrCd = 0 Then
					    '各画面HTML生成
					    Call asMakehtml_Kensaku()
%>
					    <%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
					    <div id="divMeisaiForPDF" class="<%= xTableClass %>"></div>
					    <%'明細部(受注内容表示押下時用)%>
					    <div id="divMeisaiForJuchuNaiyo" style="width:100%;"></div>

					    <div id="divMeisai" style="width:100%;">
					    </div>

					    <%'検索待機中画像
					    Call csCommonAjaxWaitHtml()%>
<%
					    Select Case cfGetDeviceTypeWithoutOS
					    Case G_CON_DEVICE_SMARTPHONE
						    '共通Divを書き出すHTML文を作成
						    Call csCommonDivHtml_NoFrame()
						    '企業検索DIV
						    Call csCreateSKigyoSearchHtml_NoFrame()
					    Case Else
						    '共通Divを書き出すHTML文を作成
						    Call csCommonDivHtml()
						    '企業検索DIV
						    Call csCreateSKigyoSearchHtml()
					    End Select
					Else
					    Call asErrorHTML(P_CON_ERR_INIT_PROC)
					End If
%>
				</div>
			</div>
		</div>
		<div id="footer">
		</div>
	</div>
	<script type="text/javascript" src="../../../food/common_t/js_ajax_escape.js"></script>
</body>
</html>
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<%'受注予定照会%>
<form name="frmJuchuYotei" action="../../tj_order/tjr240/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>
<%
End Sub



Function afGetSpecialLbl(xDBcon)
'************************************************************************
'*  関数名      : Function afGetSpecialLbl()
'*  機能概要    : ラベルの特別置換データを取得する
'*  引数        : ByVal xDBcon : DB接続
'*  引数        : ByRef rstrSpecialLbl : 置換ラベル(OUT)
'*  備考        :
'*  更新履歴    : Rev 14.12.4  発注区分対象追加対応 by 藤本 
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xResultArr()
	
	afGetSpecialLbl = False
	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "   ISNULL(MAX(CASE 元ﾗﾍﾞﾙ WHEN '受注日' THEN 置換ﾗﾍﾞﾙ ELSE NULL END),'受注日') AS 置換ﾗﾍﾞﾙ_受注日, "
	xSql = xSql & "   ISNULL(MAX(CASE 元ﾗﾍﾞﾙ WHEN '納品日' THEN 置換ﾗﾍﾞﾙ ELSE NULL END),'納品日') AS 置換ﾗﾍﾞﾙ_納品日, "
	xSql = xSql & "   ISNULL(MAX(CASE 元ﾗﾍﾞﾙ WHEN '発注日' THEN 置換ﾗﾍﾞﾙ ELSE NULL END),'発注日') AS 置換ﾗﾍﾞﾙ_発注日 "
	xSql = xSql & " FROM"
	xSql = xSql & "   MNT_特別ﾗﾍﾞﾙ置換 "
	xSql = xSql & " WHERE "
	xSql = xSql & "       企業区分 = 2 "
	xSql = xSql & "  AND  企業CD = " & Session("wk_ComCD")
	xSql = xSql & " GROUP BY "
	xSql = xSql & "   企業区分,企業CD "
	xSql = xSql & " ORDER BY "
	xSql = xSql & "   企業区分,企業CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xResultArr , xDBcon)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetSpecialLbl(common.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apstrLabelJuchubi  = "受注日"
			apstrLabelNohinbi  = "納品日"
			apstrLabelHacchubi = "発注日"
		Case SQL_SUCCESS
			apstrLabelJuchubi  = CStr(xResultArr(0,0))
			apstrLabelNohinbi  = CStr(xResultArr(1,0))
			apstrLabelHacchubi = CStr(xResultArr(2,0))
	End Select	

	afGetSpecialLbl = True

End Function




'************************************************************************
'*	関数名		: asOutputLogTxt 
'*	機能概要	: エラーログ出力
'*	引数		: vFunctionName	：ファンクション名
'*              : vFileName		：ファイル名
'*              : vSql			：SQL文
'*              : vMessage		：エラー内容
'*	備考		: 
'*	更新履歴	: Rev.11.11.16 新規作成 by 田坂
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
	Call csOutputLogTxt(Err.Number,xMessage,"Error",P_CON_PROGRAM_ID)
End Sub

'************************************************************************
'*  関数名      : asPutActionLog
'*  機能概要    : ﾏｽﾀ以外のﾃｰﾌﾞﾙを登録・更新・削除時ﾃﾞﾊﾞｯｸﾞ用ﾛｸﾞ
'*  引数　　　　: vShoriKbn :処理区分("登録"or"更新"or"削除")
'*  　　　　　　: vSql      :発行SQL
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.12.1 新規作成 by 田坂
'************************************************************************
Sub asPutActionLog(ByVal vShoriKbn,ByVal vSql)
	Call csPutActionLog("action_asp", vShoriKbn, vSql, P_CON_PROGRAM_ID, "S", Session("wk_ComCD"))
End Sub
%>

<%
Sub asErrorHTML(ByVal vErrCd)
'************************************************************************
'*  関数名　　: asErrorHTML
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: vErrCd :エラーの種類
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　: 
'*  更新履歴　: Rev.11.11.22 新規作成 by 田坂
'************************************************************************
	Dim xMsg			'エラーメッセージ
	Dim xHeight			'高さ
	Dim xDisplayFlag	'表示ﾌﾗｸﾞ

	xDisplayFlag = False

	Select Case vErrCd
		Case P_CON_ERR_NODATA
			xMsg = MSG_INF007
		Case P_CON_ERR_NOKIGYO
			xMsg = Replace(MSG_INF006, "{0}", "企業仕入先マスタ")
			xHeight = " height:200px; "
		Case P_CON_ERR_OVER_30DAYS
			xMsg = "対象期間が１ヶ月を超えています。"
		Case Else
			xMsg = MSG_ERR001
	End Select

	xHeight = ""
	Select Case CStr(Request("Phase"))
		Case CStr(P_CON_PHASE_SEARCH), CStr(P_CON_PHASE_PREVIEW), CStr(P_CON_PHASE_TENPOBETU), _
		     CStr(P_CON_PHASE_DOWNLOAD1), CStr(P_CON_PHASE_DOWNLOAD2), CStr(P_CON_PHASE_MODORU), _
		     CStr(P_CON_PHASE_PAGE_MOVE), CStr(P_CON_PHASE_MODORU_KIGYO), CStr(P_CON_PHASE_MODORU_TENPO)
		'高さを大きくする
		xHeight = " height:200px; "
		Case Else
		'下にもメッセージを表示するﾌﾗｸﾞをセット
			xDisplayFlag = True
	End Select
	Select Case vErrCd
		Case P_CON_ERR_NOKIGYO
			xHeight = " height:200px; "
	End Select
%>
<table border="0" cellspacing="0" cellpadding="0" align="center" style="width:95%; <%=xHeight%>">
<tr align="center">
	<td nowrap align="center"><font color="red"><b><% = xMsg %></b></font></td>
</tr>
</table>

<%Select Case vErrCd
	Case P_CON_ERR_NOKIGYO, P_CON_ERR_INIT_PROC%>
		<script type="text/javascript">
		<!--
			//ボタンの非表示
			$('#imgSearch').hide();
			$('#imgPreview').hide();
			$('#imgDownload').hide();
		//-->
		</script>
<%End Select

  If xDisplayFlag Then%>
	<script type="text/javascript">
	<!--
		//メッセージを表示する
		var jHtml = '';
		jHtml = jHtml + '<br>'
		jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" style="width:95%; <%=xHeight%>">';
		jHtml = jHtml + '<tr align="center">';
		jHtml = jHtml + '	<td nowrap align="center"><font color="red"><b><% = xMsg %></b></font></td>';
		jHtml = jHtml + '</tr>';
		jHtml = jHtml + '</table>';
		if ($("#divMeisaiForMessage").length){
			$("#divMeisaiForMessage").html(jHtml);
		}
	//-->
	</script>
<%End If%>

<%
End Sub
%>
