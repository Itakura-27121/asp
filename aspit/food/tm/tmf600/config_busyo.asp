<!-- config_busyo -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_busyo.asp
'*	機能概要		: 部署マスタ：部署マスタ画面処理
'*	備考			: default.aspから即INCLUDEされる
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim apDataTbl()				    '部署データ
Dim apTyoseiTimeTbl(1,3)		'調整時間データ(時間)
Dim apTyoseiMntTbl(1,3) 		'調整時間データ(分)
Dim apBusyoJyoiSqlTbl()         '部署上位CDデータ(SQL取得)
Dim apBusyoJyoiIniTbl(1,1)      '部署上位CDデータ(初期値)

Dim apBusyoJyoiCnt				'部署上位CDデータ件数
Dim agBusyoJyoiFlg              '部署上位CD有無フラグ

Dim agstrDefault_KitenDay       '基点日

'検索条件保持、再検索用変数
Dim apstrSearchDispMaxCnt		'表示件数
Dim apstrSearchSelKigyoCd		'企業CD
Dim apstrSearchBusyoCdFrom		'部署コード(FROM)
Dim apstrSearchBusyoCdTo		'部署コード(TO)
Dim apstrSearchCdType			'指定条件(値/範囲)
Dim apstrSearchBusyoNm			'部署名称
Dim apstrSearchNmType			'名称検索条件(曖昧検索/完全一致/前方一致/後方一致)
Dim apstrSearchRecNo			'ページ番号
Dim apstrSearchExecFlg			'検索実行ﾌﾗｸﾞ
Dim apstrSearchHoukou			'検索方向(次/前)


'部署データ関連定数
Const P_CON_COL_LAST			= 7 	'最終列INDEX（ReDim用）
Const P_CON_COL_BUSYOJYOICD		= 0		'部署上位コード
Const P_CON_COL_BUSYOCD			= 1		'部署コード
Const P_CON_COL_BUSYONAME		= 2		'部署名称
Const P_CON_COL_SEISANSEI		= 3		'標準生産性
Const P_CON_COL_SEKYAKUSU		= 4		'標準接客数
Const P_CON_COL_TIME			= 5		'調整時間
Const P_CON_COL_HOKO    		= 6		'調整方向

Const P_CON_MENU_PHASE_BUSHO       = "0"    'URLの引数(部署マスタ画面へ)
Const P_CON_MENU_PHASE_TENPO_BUSHO = "1"    'URLの引数(店舗部署マスタ画面へ)

	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xValid
	
	'セッションの値設定
	if Not(cfSessionSet) Then
		Exit Sub
	end if
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	agstrUserId = CStr(SESSION("LogonID"))
	agstrKigyoCd = CStr(SESSION("WK_ComCD"))
	agstrBusyoCd = CStr(Request("hidBusyoCd"))
    
    If CStr(Request("hidMenuPhase")) = P_CON_MENU_PHASE_TENPO_BUSHO Then
        '店舗部署設定マスタ
        agstrPhase = P_CON_PHASE_TENPO_BUSHO
    Else
        '部署マスタ
	    agstrPhase = CStr(Request("hidPhase"))
	    Select Case agstrPhase
	    Case P_CON_PHASE_SEARCH
	    Case P_CON_PHASE_SELECT
	    Case P_CON_PHASE_NEW
	    Case P_CON_PHASE_COPY
	    Case P_CON_PHASE_RETRY
	    Case P_CON_PHASE_DELETE
	    Case P_CON_PHASE_INSERT
	    Case P_CON_PHASE_UPDATE
	    Case P_CON_PHASE_SET
	    Case P_CON_PHASE_SETINS
	    Case P_CON_PHASE_SETUPD
	    Case P_CON_PHASE_SETDEL
	    Case Else
		    agstrPhase = P_CON_PHASE_SEARCH
	    End Select
    End If
    
	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(config_busyo.asp):" & err.Description, "Error", SESSION("PROCID"))
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

    If agstrPhase = P_CON_PHASE_TENPO_BUSHO Then

	    '決算日、月度フラグなど取得
	    If Not (afGetHiduke) Then
            agstrMessage = MSG_ERR001
		    Call cfCloseDatabase
		    Call asGotoErrorPage
		    Response.End()
		    Exit Sub
	    End If

		'店舗セレクトボックスマスタデータをチェック
		If Not cfCheckSelectBoxMaster_Param(G_CON_FC_MODE_NORMAL, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), False) Then
    		agstrMessage = MSG_ERR001
		    Call asGotoErrorPage
		    Response.End()
			Exit Sub
		End If
    End If
	
	
	'DB更新系処理
	Select Case agstrPhase
	Case P_CON_PHASE_INSERT
		'M_部署の登録処理
		xValid = True
		objConn.BeginTrans
		
		If xValid Then
			' 部署の存在チェック
			If afExist_Busyo() Then
				
				'部署CD「agstrBusyoCd」は登録済みです
				agstrMessage = Replace(MSG_LCL_ERR001, "{0}", Request("selBusyoCd"))
				objConn.RollbackTrans
				
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If
		If xValid Then
			' M_部署の登録
			If Not(afInsert_Busyo()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			
			objConn.CommitTrans
			
			'DB切断
			Call cfCloseDatabase
			
			'登録が終了しました
			Call asMake_Html_Message(MSG_INF001, "")
			Response.End()
			Exit Sub
		End If
		
		
	Case P_CON_PHASE_UPDATE
		'M_部署の更新処理
		xValid = True
		objConn.BeginTrans
		
		If xValid Then
			' 部署の存在チェック
			If Not(afExist_Busyo()) Then
				'部署CD「agstrBusyoCd」は、他のユーザにより<br>データが削除されています
				agstrMessage = Replace(MSG_LCL_ERR002, "{0}", agstrBusyoCd)
				
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
		If xValid Then
			' M_部署の更新
			If Not(afUpdate_Busyo()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			
			objConn.CommitTrans
			
			'DB切断
			Call cfCloseDatabase
			
			'更新が終了しました
			Call asMake_Html_Message(MSG_INF003, "")
			Response.End()
			Exit Sub
		End If
		
		
	Case P_CON_PHASE_DELETE

        If Not afChk_NotExist_DeleteBusho_Master() Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
        End If

		'M_部署の削除処理
		objConn.BeginTrans
		
		If Not(afDelete_Busyo()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'DB切断
		Call cfCloseDatabase
		
		'削除が終了しました
		Call asMake_Html_Message(MSG_INF002, "")
		Response.End()
		Exit Sub
		
		
	Case P_CON_PHASE_SETINS
		'M_部署上位の登録処理
		objConn.BeginTrans
		
		If Not(afInsert_BusyoJyoi()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
			
		objConn.CommitTrans
			
		'DB切断
		Call cfCloseDatabase
			
		'登録が終了しました
		Call asMake_Html_Message(MSG_INF001, "")
		Response.End()
		Exit Sub
		
		
	Case P_CON_PHASE_SETUPD
		'M_部署上位の更新処理
		objConn.BeginTrans
		
		'M_部署上位の更新
		If Not(afUpdate_BusyoJyoi()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
			
		objConn.CommitTrans
			
		'DB切断
		Call cfCloseDatabase
			
		'更新が終了しました
		Call asMake_Html_Message(MSG_INF003, "")
		Response.End()
		Exit Sub
		
		
	Case P_CON_PHASE_SETDEL
		'M_部署上位の削除処理
		objConn.BeginTrans
		
		If Not(afDelete_BusyoJyoi()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'DB切断
		Call cfCloseDatabase
		
		'削除が終了しました
		Call asMake_Html_Message(MSG_INF002, "")
		Response.End()
		Exit Sub	
	End Select
	
	
	'検索結果表示処理
	If agstrPhase = P_CON_PHASE_SELECT Then
		'部署データ取得
		If Not(afGetBusyoData(apDataTbl)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	End If
	
	
	Select Case agstrPhase
	Case P_CON_PHASE_COPY
		'複写処理
		Call asCopyFromRequest(apDataTbl)
	Case P_CON_PHASE_RETRY
		'明細をRequestから取得
		Call asCopyFromRequest(apDataTbl)
		agstrPhase = P_CON_PHASE_SELECT
	End Select
	
	
	'部署上位CDデータ取得
	agBusyoJyoiFlg = false
	If Not(afGetBusyoJyoiCD(apBusyoJyoiSqlTbl, apBusyoJyoiCnt)) Then
	    'データなしの場合は「0:ホール」と「1:キッチン」を出力
	    Call asInisializeDatas()
	End If
	
	'ヘッダ表示制御
	Select Case agstrPhase
	Case P_CON_PHASE_SELECT
		'明細表示
		If Cstr(SESSION("ComType")) = CON_ASPIT Then
			'管理者のみ使用可
			agblnImgDeleteVisible = True
		End If
		agblnImgCopyVisible = True
		agblnImgUpdateVisible = True
	    agblnImgSearchAgainVisible = True
	    agblnImgSearchVisible = False
        agblnImgCopyTenpoBushoVisible = False
        agblnImgTenpoBushoSetteiVisible = True
        agblnImgBushoMasterVisible = False
        agblnImgNewVisible = True
        agblnImgBushoJouiSetteiVisible = True
	Case P_CON_PHASE_NEW
		'新規登録
		Call asSetDefaultValue(apDataTbl)
		agblnImgInsertVisible = True
	    agblnImgSearchAgainVisible = True
	    agblnImgSearchVisible = False
        agblnImgCopyTenpoBushoVisible = False
        agblnImgTenpoBushoSetteiVisible = True
        agblnImgBushoMasterVisible = False
        agblnImgNewVisible = True
        agblnImgBushoJouiSetteiVisible = True
	Case P_CON_PHASE_COPY
		'複写登録
		agstrPhase = P_CON_PHASE_NEW
		agstrBkPhase = P_CON_PHASE_COPY
		agblnImgInsertVisible = True
	    agblnImgSearchAgainVisible = True
	    agblnImgSearchVisible = False
        agblnImgCopyTenpoBushoVisible = False
        agblnImgTenpoBushoSetteiVisible = True
        agblnImgBushoMasterVisible = False
        agblnImgNewVisible = True
        agblnImgBushoJouiSetteiVisible = True
	Case P_CON_PHASE_SET
		'部署上位設定登録
		If (agBusyoJyoiFlg = True) Then
			If Cstr(SESSION("ComType")) = CON_ASPIT Then
				'管理者のみ使用可
				agblnImgBusyoDeleteVisible = True
			End If
		    agblnImgBusyoUpdateVisible = True
		    agblnImgBusyoInsertVisible = False
		Else
		    agblnImgBusyoInsertVisible = True
		    agblnImgBusyoUpdateVisible = False
		    agblnImgBusyoDeleteVisible = False
		End If
	    agblnImgSearchAgainVisible = True
	    agblnImgSearchVisible = False
        agblnImgCopyTenpoBushoVisible = False
        agblnImgTenpoBushoSetteiVisible = True
        agblnImgBushoMasterVisible = False
        agblnImgNewVisible = True
        agblnImgBushoJouiSetteiVisible = True
    Case P_CON_PHASE_TENPO_BUSHO
        '店舗部署設定画面
	    agblnImgSearchAgainVisible = False
	    agblnImgSearchVisible = True
        agblnImgCopyTenpoBushoVisible = True
        agblnImgTenpoBushoSetteiVisible = False
        agblnImgBushoMasterVisible = True
        agblnImgNewVisible = False
        agblnImgBushoJouiSetteiVisible = False
	End Select
	
	'DB切断
	Call cfCloseDatabase
	
	'検索条件設定
	Call asSetSearchCondition
	
	'検索結果画面表示
	Call asMake_Html()
	Response.End()
	Exit Sub
	
End Sub

'******
'*----- HTMLの枠と初期ロードJavaScript処理
'******

Sub asMake_Html()
'************************************************************************
'*	関数名			: Sub asMake_Html
'*	機能概要		: HTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = cfIIf(agstrPhase <> P_CON_PHASE_TENPO_BUSHO,P_CON_TITLE,P_CON_TITLE_TENPO_BUSHO) %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMF600 %>">
<%	Call csIncludeCommonJavascriptHtmlHeader() %>
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<script type="text/javascript" language="JavaScript">
<!--
var apKigyoCd = <% = agstrKigyoCd %>;
	
	history.forward();


/**
 * 初期ロード処理
 */
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgDelete").toggle(<% = cfBoolToJs(agblnImgDeleteVisible) %>);
	$("#imgCopy").toggle(<% = cfBoolToJs(agblnImgCopyVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(agblnImgUpdateVisible) %>);
	$("#imgInsert").toggle(<% = cfBoolToJs(agblnImgInsertVisible) %>);
	$("#imgBusyoInsert").toggle(<% = cfBoolToJs(agblnImgBusyoInsertVisible) %>);
	$("#imgBusyoUpdate").toggle(<% = cfBoolToJs(agblnImgBusyoUpdateVisible) %>);
	$("#imgBusyoDelete").toggle(<% = cfBoolToJs(agblnImgBusyoDeleteVisible) %>);
	
	$("#imgSearchAgain").toggle(<% = cfBoolToJs(agblnImgSearchAgainVisible) %>);
	$("#imgSearch").toggle(<% = cfBoolToJs(agblnImgSearchVisible) %>);
	$("#imgCopy_TenpoBusho").toggle(<% = cfBoolToJs(agblnImgCopyTenpoBushoVisible) %>);
	$("#idSearchLayer").toggle(<% = cfBoolToJs(agblnImgSearchVisible) %>);
	$("#imgTenpoBushoSetteiMaster").toggle(<% = cfBoolToJs(agblnImgTenpoBushoSetteiVisible) %>);
	$("#imgBushoMaster").toggle(<% = cfBoolToJs(agblnImgBushoMasterVisible) %>);
	$("#imgNew").toggle(<% = cfBoolToJs(agblnImgNewVisible) %>);
	$("#imgSet").toggle(<% = cfBoolToJs(agblnImgBushoJouiSetteiVisible) %>);

	asjLoadCookieData();
	<%	If agstrPhase = P_CON_PHASE_SEARCH Then %>
	 //部署検索部レイヤ表示
	setTimeout('cfOpenPopup("divSearchBusyoArea")',300);
	<%	End If %>
});

//ブランクチェック
<%	Call csFuncIsBlank %>

//全角チェック
<%	Call csFuncChkZenkaku %>

//日付妥当性チェック
<%	Call csFuncChkDate %>

//数値チェック（桁指定あり）
<%	Call csFuncIsNumeric2 %>

//文字数をカウント(全角は2文字)
<%	Call csFuncChkLength %>

//SQL文チェック
<%	Call csFuncChkSQL %>

//全角文字から半角文字へ変換
<%	Call csFuncToHankaku %>

//コードチェック(数字のみ許可)
<%	Call csFuncIsCode %>

//数値大小比較チェック
<%	Call csFuncNumcompare %>
//-->
</script>
<%	'クッキー操作関数 %>
<%	Call csGetCookie %>
<%	Call csSetCookie %>

<% Call csIncludeCommonJavascriptHtmlHeader() %>

</head>
<body onload="asjSearchAgainExecute('<%=Request("hidSearchClickFlg")%>');">
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>
<div class="divMain">
	<%	If agstrPhase = P_CON_PHASE_SEARCH Then %>
	<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
		<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
		<input type="hidden" id="hidPhase" name="hidPhase" value="<% = P_CON_PHASE_SELECT %>" />
		<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" />
		<input type="hidden" id="hidBusyoCd" name="hidBusyoCd" />
		
<%  '検索条件保持用hidden %>
		<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=apstrSearchDispMaxCnt%>" />
		<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=apstrSearchSelKigyoCd%>" />
		<input type="hidden" name="hidSearchBusyoCdFrom" value="<%=apstrSearchBusyoCdFrom%>" />
		<input type="hidden" name="hidSearchBusyoCdTo"   value="<%=apstrSearchBusyoCdTo%>" />
		<input type="hidden" name="hidSearchCdType"      value="<%=apstrSearchCdType%>" />
		<input type="hidden" name="hidSearchBusyoNm"	 value="<%=apstrSearchBusyoNm%>" />
		<input type="hidden" name="hidSearchNmType"      value="<%=apstrSearchNmType%>" />
		<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"  value="<%=apstrSearchRecNo%>" />
		<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou" value="<%=apstrSearchHoukou%>" />
		<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg" value="<%=apstrSearchExecFlg%>" />
		<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />
	</form>
	<%	ElseIf agstrPhase = P_CON_PHASE_SET Then %>
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="meisai_busyojyoi.asp"-->
	<%	ElseIf agstrPhase = P_CON_PHASE_TENPO_BUSHO Then %>
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="meisai_tenpo_busho_settei.asp"-->
	<%	Else %>
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="meisai.asp"-->
	<%	End If %>
</div>
<% '【POPUP】部署検索部 %>
<div id="divSearchBusyoArea" class="PopupWrapper divSearchBusyoArea">
	<%'部署検索画面（レイヤ）用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="search.asp"-->
</div>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtmlSecond() %>

</body>
</html>
<%
End Sub


'******
'*----- 配列初期化関連の関数群
'******
Sub asSetDefaultValue(ByRef rListTbl())
'************************************************************************
'*	関数名			: Sub asSetDefaultValue
'*	機能概要		: 部署データの初期値を設定する
'*	引数			: ByRef rListTbl：部署データ(OUT)
'*	備考			:
'*	更新履歴		: 2012/04/02 Rev 12.4.2  新規作成 by 小川
'************************************************************************
	ReDim apDataTbl(P_CON_COL_LAST,0)
	
	'部署上位コード
	apDataTbl(P_CON_COL_BUSYOJYOICD,0)      = "0"
	'部署コード
	apDataTbl(P_CON_COL_BUSYOCD,0)          = ""
	'部署名称
	apDataTbl(P_CON_COL_BUSYONAME,0)        = ""
	'標準生産性
	apDataTbl(P_CON_COL_SEISANSEI,0)        = ""
	'標準接客数
	apDataTbl(P_CON_COL_SEKYAKUSU,0)        = ""
	'調整時間
	apDataTbl(P_CON_COL_TIME,0)             = "0"
	'調整方向
	apDataTbl(P_CON_COL_HOKO,0)             = "0"
	
End Sub


Sub asCopyFromRequest(ByRef rListTbl())
'************************************************************************
'*	関数名			: Sub asCopyFromRequest
'*	機能概要		: Requestパラメータを部署データにコピーする
'*	引数			: ByRef rListTbl：部署データ(OUT)
'*	備考			:
'*	更新履歴		: 2012/04/02 Rev 12.4.2  新規作成 by 小川
'************************************************************************
	ReDim apDataTbl(P_CON_COL_LAST,0)
	
	apDataTbl(P_CON_COL_BUSYOJYOICD, 0)		= Request("selBusyoJyoiCd")
	apDataTbl(P_CON_COL_BUSYOCD, 0)		    = Request("hidBusyoCd")
	apDataTbl(P_CON_COL_BUSYONAME, 0)		= Request("selBusyoNm")
	apDataTbl(P_CON_COL_SEISANSEI, 0)		= Request("selSeisansei")
	apDataTbl(P_CON_COL_SEKYAKUSU, 0)		= Request("selSekyakusu")
	apDataTbl(P_CON_COL_TIME, 0)		    = Request("selTyoseiJikan")
	apDataTbl(P_CON_COL_HOKO, 0)			= Request("selTyosei_Hoko")
	
End Sub


Sub asInisializeDatas()
'************************************************************************
'*	関数名			: Sub asInisializeDatas
'*	機能概要		: 部署上位コードの初期化
'*	引数			: なし
'*	備考			:
'*	更新履歴		: 2012/03/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
	
	'部署上位コード
	apBusyoJyoiIniTbl(0,0) = "0"
	apBusyoJyoiIniTbl(0,1) = "1"
	apBusyoJyoiIniTbl(1,0) = "ホール"
	apBusyoJyoiIniTbl(1,1) = "キッチン"
	
End Sub


Function afExist_Busyo()
'************************************************************************
'*	関数名			: Function afExist_Busyo
'*	機能概要		: 部署の存在チェック
'*	引数			: なし
'*	戻り値			: True:レコードあり、False:レコードなし
'*	備考			:
'*	更新履歴		: 2012/03/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
Dim xValue
	
	afExist_Busyo = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afExist_Busyo = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文作成
	xStr ="SELECT 部署CD FROM M_部署"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 部署CD = " & Request("hidBusyoCd")
	asOutputDebugModeSqlLogTxt("afExist_Busyo(config_busyo.asp)")
	
	'SELECT実行
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG,SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afExist_Busyo = True
	
End Function


Function afGetBusyoData(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetBusyoData
'*	機能概要		: 部署マスタデータ取得処理
'*	引数			: ByRef rListTbl：従業員データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'************************************************************************
Dim xListCnt
Dim xKigyoCd
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
	
	afGetBusyoData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		Redim Preserve rListTbl(100,0)
		rListCnt = 1
		afGetBusyoData = True
		Exit Function
	End If
	
	xStr = "SELECT"
	xStr = xStr & "  部署上位CD,"
	xStr = xStr & "  部署CD,"
	xStr = xStr & "  部署名称,"
	xStr = xStr & "  標準生産性,"
	xStr = xStr & "  標準接客数,"
	xStr = xStr & "  CONVERT(VARCHAR,調整時間),"
	xStr = xStr & "  調整方向 "
	xStr = xStr & "FROM M_部署"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 部署CD = " & agstrBusyoCd
	asOutputDebugModeSqlLogTxt("afGetBusyoData(config_busyo.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, rListTbl, False)
	Case SQL_NG
		agstrMessage = MSG_ERR001
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'部署CD「agstrBusyoCd」は、他のユーザによりデータが削除されています
		agstrMessage = Replace(MSG_ERR010, "{0}", agstrBusyoCd)
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetBusyoData = True
	
End Function


Function afInsert_Busyo()
'************************************************************************
'*	関数名			: Function afInsert_Busyo
'*	機能概要		: M_部署の登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'************************************************************************
Dim xRecCnt
Dim xTyoseiJikan
	
	afInsert_Busyo = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_Busyo = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
    
    '調整時間の設定
    xTyoseiJikan = Split(Request("selTyoseiJikan"),",")
	
	'SQL文
	xStr = "INSERT INTO [M_部署]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[部署上位CD]"
	xStr = xStr & ",[部署CD]"
	xStr = xStr & ",[部署名称]"
	
	'入力されている場合
	If (Request("selSeisansei")) <> "" then
	    xStr = xStr & ",[標準生産性]"
	End If
	If (Request("selSekyakusu")) <> "" then
	    xStr = xStr & ",[標準接客数]"
	End If
	
	xStr = xStr & ",[調整時間]"
	xStr = xStr & ",[調整方向]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & "VALUES"
	xStr = xStr & "(" & agstrKigyoCd												'<企業CD, numeric,>
	xStr = xStr & "," & Request("selBusyoJyoiCd")									'<部署上位CD, numeric,>
	xStr = xStr & "," & Request("selBusyoCd")										'<部署CD, numeric,>
	xStr = xStr & "," & "'" & Request("selBusyoNm") & "'"							'<部署名称, varchar(30),>
	
	'入力されている場合
	If (Request("selSeisansei")) <> "" then
	    xStr = xStr & "," & Request("selSeisansei")	            					'<標準生産性, numeric(5,0),>
	End If
	If (Request("selSekyakusu")) <> "" then
	    xStr = xStr & "," & Request("selSekyakusu")									'<標準接客数, money,>
	End If
	
	xStr = xStr & "," & Trim(xTyoseiJikan(0)) & "." & Trim(xTyoseiJikan(1))			'<調整時間, money,>
	xStr = xStr & "," & Request("selTyosei_Hoko")									'<調整方向, numeric(1,0),>
	xStr = xStr & "," & "'" & SESSION("LogonID") & "'"								'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDateTime() & "')"										'<更新日付, varchar(19),>
	asOutputDebugModeSqlLogTxt("afInsert_Busyo(config_busyo.asp)")
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		agstrMessage = MSG_ERR001
		agstrDetail = "afInsert_Busyo(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_Busyo = True
	
End Function


Function afUpdate_Busyo()
'************************************************************************
'*	関数名			: Function afUpdate_Busyo
'*	機能概要		: M_社員の更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'************************************************************************
Dim xRecCnt
Dim xTyoseiJikan
	
	afUpdate_Busyo = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Busyo = True
		Exit Function
	End If
	
	'調整時間の設定
    xTyoseiJikan = Split(Request("selTyoseiJikan"),",")
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [M_部署]"
	xStr = xStr & " SET"
	xStr = xStr & "  [企業CD] = " & agstrKigyoCd
	xStr = xStr & ", [部署上位CD] = " & Request("selBusyoJyoiCd")
	xStr = xStr & ", [部署CD] = " & Request("hidBusyoCd")
	xStr = xStr & ", [部署名称] = '" & Request("selBusyoNm") & "'"
	xStr = xStr & ", [標準生産性] = " & Request("selSeisansei")
	xStr = xStr & ", [標準接客数] = " & Request("selSekyakusu")
	xStr = xStr & ", [調整時間] = " & Trim(xTyoseiJikan(0)) & "." & Trim(xTyoseiJikan(1))
	xStr = xStr & ", [調整方向] = " & Request("selTyosei_Hoko")
	xStr = xStr & ", [ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	xStr = xStr & ", [更新日付] = '" & cfSetDatetime() & "'"
	xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	xStr = xStr & "   AND [部署CD] = " & Request("hidBusyoCd")
	asOutputDebugModeSqlLogTxt("afUpdate_Busyo(config_busyo.asp)")
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		agstrMessage = MSG_ERR001
		agstrDetail = "afUpdate_Busyo(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_Busyo = True
	
End Function


Function afChk_NotExist_DeleteBusho_Master()
'************************************************************************
'*	関数名			: Function afChk_NotExist_DeleteBusho_Master
'*	機能概要		: 削除する部署CDが、店舗部署設定マスタ/従業員マスタに紐付いていないかのチェック
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
    Dim xKigyoCd

    afChk_NotExist_DeleteBusho_Master = False

    '--------------------------------
    '----------従業員マスタ----------
    '--------------------------------
    xStr = ""
	xStr = xStr & "SELECT 企業CD "
	xStr = xStr & " FROM M_社員 "
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND (      部署CD = " & Request("hidBusyoCd")
	xStr = xStr & "         OR 新部署CD = " & Request("hidBusyoCd")
    xStr = xStr & "       ) "
	asOutputDebugModeSqlLogTxt("afGetBusyoData(config_busyo.asp)")
	
	Select Case cfGetSearchData(xStr, xKigyoCd, False)
	Case SQL_NG
		agstrMessage = MSG_ERR001
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
	Case Else
        agstrMessage = "従業員マスタに登録されている部署です。<br/><span style='line-height:16px'>先に従業員マスタを変更してください。</span>"
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	End Select

    '--------------------------------
    '-------店舗部署設定マスタ-------
    '--------------------------------
    xStr = ""
	xStr = xStr & "SELECT 企業CD "
	xStr = xStr & " FROM M_店舗部署設定 "
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 部署CD = " & Request("hidBusyoCd")
	asOutputDebugModeSqlLogTxt("afGetBusyoData(config_busyo.asp)")
	
	Select Case cfGetSearchData(xStr, xKigyoCd, False)
	Case SQL_NG
		agstrMessage = MSG_ERR001
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
	Case Else
        agstrMessage = "店舗部署設定が登録されている部署です。<br/><span style='line-height:16px'>先に店舗部署設定を変更してください。</span>"
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	End Select

    '削除対象の部署が存在するかどうかチェック(削除対象の部署が存在しないと、DELETE文を発行した際にトリガでエラーを起こすため)
    xStr = ""
	xStr = xStr & "SELECT 企業CD "
	xStr = xStr & " FROM M_部署"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 部署CD = " & Request("hidBusyoCd")
	asOutputDebugModeSqlLogTxt("afGetBusyoData(config_busyo.asp)")
	
	Select Case cfGetSearchData(xStr, xKigyoCd, False)
	Case SQL_NG
		agstrMessage = MSG_ERR001
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'部署CD「agstrBusyoCd」は、他のユーザによりデータが削除されています
		agstrMessage = Replace(MSG_ERR010, "{0}", agstrBusyoCd)
		agstrDetail = "afGetBusyoData(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select

    afChk_NotExist_DeleteBusho_Master = True

End Function


Function afDelete_Busyo()
'************************************************************************
'*	関数名			: Function afDelete_Busyo
'*	機能概要		: M_部署の削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'************************************************************************
Dim xRecCnt
	
	afDelete_Busyo = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afDelete_Busyo = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM M_部署"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 部署CD = " & Request("hidBusyoCd")
	asOutputDebugModeSqlLogTxt("afDelete_Busyo(config_busyo.asp)")
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		agstrMessage = MSG_ERR001
		agstrDetail = "afDelete_Busyo(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDelete_Busyo = True
	
End Function


Function afGetBusyoJyoiCD(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetBusyoJyoiCD
'*	機能概要		: 部署上位データ取得処理
'*	引数			: ByRef rListTbl：部署上位データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/04/18 Rev 12.4.18  新規作成 by 小川
'************************************************************************
Dim xGetsudoStartDate
	
	afGetBusyoJyoiCD = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetBusyoJyoiCD = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  部署上位CD"
	xStr = xStr & ", 部署上位名称"
	xStr = xStr & " FROM M_部署上位"
	xStr = xStr & " WHERE M_部署上位.企業CD = " & agstrKigyoCd
	xStr = xStr & " ORDER BY 部署上位CD"
	asOutputDebugModeSqlLogTxt("afGetBusyoJyoiCD(config_busyo.asp)")
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		agstrMessage = MSG_ERR001
		agstrDetail = "afGetBusyoJyoiCD(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'データなし
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	'部署上位CD有無フラグON
	agBusyoJyoiFlg = true
	
	afGetBusyoJyoiCD = True
	
End Function


Function afInsert_BusyoJyoi()
'************************************************************************
'*	関数名			: Function afInsert_BusyoJyoi
'*	機能概要		: M_部署上位の登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/04/18 Rev 12.4.18  新規作成 by 小川
'************************************************************************
Dim xRecCnt
Dim xTyoseiJikan
Dim xIdx
	
	afInsert_BusyoJyoi = False
	xIdx = 0
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_BusyoJyoi = True
		Exit Function
	End If
	
	
'エラー時も次のステップへ進む
On Error Resume Next
    
    Do Until xIdx > 1
	    
		'SQL文
		xStr = "INSERT INTO [M_部署上位]"
		xStr = xStr & "([企業CD]"
		xStr = xStr & ",[部署上位CD]"
		xStr = xStr & ",[部署上位名称]"
		xStr = xStr & ",[ﾕｰｻﾞID]"
		xStr = xStr & ",[更新日付])"
		xStr = xStr & "VALUES"
		xStr = xStr & "(" & agstrKigyoCd										'<企業CD, numeric,>
		xStr = xStr & "," & xIdx					                 			'<部署上位CD, numeric,>
		xStr = xStr & ",'" & Request("selChgNm" & xIdx) & "'"				    '<部署上位名称, varchar(30),>
		xStr = xStr & "," & "'" & SESSION("LogonID") & "'"						'<ﾕｰｻﾞID, varchar(8),>
		xStr = xStr & ",'" & cfSetDateTime() & "')"								'<更新日付, varchar(19),>
		asOutputDebugModeSqlLogTxt("afInsert_BusyoJyoi(config_busyo.asp)")
	    
		'INSERT実行
		objConn.execute xStr, xRecCnt
	    
		If err<>0 Then
			'DBエラー発生時
			agstrMessage = MSG_ERR001
			agstrDetail = "afInsert_BusyoJyoi(config_busyo.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
			Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
			Exit Function
		End If
	    
		Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
		
		xIdx = xIdx + 1
	    
	Loop
	
	afInsert_BusyoJyoi = True
	
End Function


Function afUpdate_BusyoJyoi()
'************************************************************************
'*	関数名			: Function afUpdate_BusyoJyoi
'*	機能概要		: M_部署上位の更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/04/18 Rev 12.4.18  新規作成 by 小川
'************************************************************************
Dim xRecCnt
Dim xIdx
	
	afUpdate_BusyoJyoi = False
	xIdx = 0
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_BusyoJyoi = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
    
    Do Until xIdx > 1
	
	    'SQL文
	    xStr = "UPDATE [M_部署上位]"
	    xStr = xStr & " SET"
	    xStr = xStr & "  [企業CD] = " & agstrKigyoCd
	    xStr = xStr & ", [部署上位CD] = " & xIdx
	    xStr = xStr & ", [部署上位名称] = '" & Request("selChgNm" & xIdx) & "'"
	    xStr = xStr & ", [ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	    xStr = xStr & ", [更新日付] = '" & cfSetDatetime() & "'"
	    xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	    xStr = xStr & "   AND [部署上位CD] = " & xIdx
	    asOutputDebugModeSqlLogTxt("afUpdate_BusyoJyoi(config_busyo.asp)")
	
	    'UPDATE実行
	    objConn.execute xStr, xRecCnt
	
		If err<>0 Then
			'DBエラー発生時
			agstrMessage = MSG_ERR001
			agstrDetail = "afUpdate_BusyoJyoi(config_busyo.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
			Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
			Exit Function
		End If
	
		Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
		
		xIdx = xIdx + 1
	
	Loop
	
	afUpdate_BusyoJyoi = True
	
End Function


Function afDelete_BusyoJyoi()
'************************************************************************
'*	関数名			: Function afDelete_BusyoJyoi
'*	機能概要		: M_部署上位の削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2012/04/18 Rev 12.4.18  新規作成 by 小川
'************************************************************************
Dim xRecCnt
	
	afDelete_BusyoJyoi = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afDelete_BusyoJyoi = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
		
	'SQL文
	xStr = "DELETE FROM M_部署上位"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	asOutputDebugModeSqlLogTxt("afDelete_BusyoJyoi(config_busyo.asp)")
		
	'DELETE実行
	objConn.execute xStr, xRecCnt
		
	If err<>0 Then
		'DBエラー発生時
		agstrMessage = MSG_ERR001
		agstrDetail = "afDelete_BusyoJyoi(config_busyo.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
		
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDelete_BusyoJyoi = True
	
End Function


Sub asSetSearchCondition()
'************************************************************************
'*	関数名			: Sub asSetSearchCondition
'*	機能概要		: 検索条件の設定
'*	引数			: なし
'*	備考			:
'*	更新履歴		: 2012/03/30 Rev 12.3.30  新規作成 by 小川
'************************************************************************
	
	'Requestﾊﾟﾗﾒｰﾀより検索条件を設定する
	apstrSearchDispMaxCnt  = Request("hidSearchDispMaxCnt")
	apstrSearchBusyoCdFrom = Request("hidSearchBusyoCdFrom")
	apstrSearchBusyoCdTo   = Request("hidSearchBusyoCdTo")
	apstrSearchCdType      = Request("hidSearchCdType")
	apstrSearchBusyoNm     = Request("hidSearchBusyoNm")
	apstrSearchNmType      = Request("hidSearchNmType")
	apstrSearchHoukou      = Request("hidSearchHoukou")
	apstrSearchRecNo       = Request("hidSearchRecNo")
	apstrSearchExecFlg     = Request("hidSearchExecFlg")
	
	'取得値が空の場合、初期値を設定(ﾃｷｽﾄﾎﾞｯｸｽ項目除く)
	If apstrSearchDispMaxCnt  = "" Then apstrSearchDispMaxCnt = "15" End If
	If apstrSearchCdType = ""  Then apstrSearchCdType = "0" End If
	If apstrSearchNmType = ""  Then apstrSearchNmType = "0" End If
	If apstrSearchExecFlg = "" Then apstrSearchExecFlg = "0" End If
	If apstrSearchRecNo = ""   Then apstrSearchRecNo = "0" End If
	If apstrSearchHoukou = ""  Then apstrSearchHoukou = "0" End If
	
End Sub

Function afGetHiduke()
'************************************************************************
'*	関数名			: Function afGetHiduke() 
'*	機能概要		: 企業マスタの設定値を取得
'*	引数			: なし
'*	戻り値			: True:成功 False:失敗
'*	備考			:
'*                  : Rev 15.10.19  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrCreateDate
	Dim xstrKessanD		'決算日
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintGetsudo
	
    Dim xTemp

	
	afGetHiduke = False
	
	xstrCreateDate = cfSetDatetime()

	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算日"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"

	xSql = xSql & " WHERE M_企業.企業CD = " & Session("wk_ComCd")

	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
	Case SQL_DATA_NONE
		agstrMessage = MSG_ERR001
		Exit Function
	Case SQL_NG
		agstrMessage = MSG_ERR001
		Call csOutputLogTxt(err.number, "afGetHiduke(config_busyo.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xTempTbl(0,0),2)	'決算日
	xintGetudoFlg = CLng(xTempTbl(1,0))				'月度ﾌﾗｸﾞ
	
	'基点日の算出
	Call csGetGetudo(xstrCreateDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, agstrDefault_KitenDay, xTemp)
	
	
	'正常終了
	afGetHiduke = True
	
End Function


%>