<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"--> <!-- 部署セレクトのみParam化 -->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect_js.asp"-->

<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*  　　　　  　　: Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*                : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "時間別必要人員入力" 'プログラム名
Const P_CON_COL_WIDTH = "460px"		     '幅設定用
Const P_CON_SEARCH = "search"            'フェーズ判定用(検索)
Const P_CON_UPDATE = "update"            'フェーズ判定用(更新)
Const P_CON_RECALC = "recalc"            'フェーズ判定用(再計算)

Const UPDATE_SUCCESS = 9				 '更新処理成功時コード

'************************************************************************
' 変数定義
'************************************************************************
Dim apintErrorCd        'ｴﾗｰﾌﾗｸﾞ
Dim aplngKigyoCd	    'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd        'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrPGID           'プログラムID
Dim apstrLogonId        'LOGONID
Dim apintTenpoKbn   	'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcKbn          'FC区分(当PGは企業、店舗ﾕｰｻﾞのみのため、0固定)
Dim apstrPhase          '処理フェーズ(search/update)
Dim apstrKiten          '基点日
Dim apintKbn            '本部 or 店舗
Dim apblnOnlyKigyoBusho '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*  　　　　    : Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************

	'変数初期化
	apintErrorCd  = 0
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID    = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn   = CLng(Right(Session("PROCID"),1))
	apstrPhase   = ""
	apRequiredWorkerKbn = ""
	
	'処理フェーズ取得
    apstrPhase = CStr(Request("hidPhase"))
    
     '本部・店舗区分設定
    If CStr(Session("wk_ComType")) = CON_HONBU Then
        apintKbn = 1	'本部
    Else
        apintKbn = 0	'店舗
    End If 
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = SQL_NG
		Exit sub
	End If
	
	'企業情報(決算日、月度フラグ、基点日)取得(閉店店舗判定用)
    If (afGetHiduke=False) Then
        Exit Sub
    End if

    '店舗一覧をワークに登録
    If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
        apintErrorCd = SQL_NG
        Exit sub
    End If
	
	'【店舗チェック】
	'店舗リスト存在チェック
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, apintTenpoKbn, apstrKiten, False) Then
        '店舗リストが存在しません
        apintErrorCd = 2
        Exit Sub
    End If

	'閉店店舗ログインチェック(店舗ログイン時のみ)
	If apintKbn = 0 Then
		Dim xTenpoIndex
		Dim xResult
		
		'(1)店舗リストIndex取得
        xTenpoIndex = cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, False)
		
		'(2)閉店店舗チェック
        xResult = cfJudgeHeitenTenpo(apintFcKbn, aplngKigyoCd, apstrLogonId, apintTenpoKbn, apstrKiten, aplngKigyoCd, xTenpoIndex, False)
    
        Select Case xResult
            case SQL_NG
                'DBエラー
                apintErrorCd = SQL_NG
                Exit Sub
            case SQL_DATA_NONE
                '閉店店舗でデータの入力はできません
                apintErrorCd = 3
                Exit Sub
        End Select
	End If
	
	'【部署チェック】
	'部署リスト存在チェック
	If Not cfIsExistBushoList_Param(apintFcKbn, aplngKigyoCd, apstrLogonId, apintTenpoKbn, apstrKiten, False) Then 
        '部署リストが存在しません
        apintErrorCd = 4
        Exit Sub
    End If

    '店舗部署マスタデータチェック
    If Not cfIsExistTenpoBushoList_Param(apintFcKbn, aplngKigyoCd, apstrLogonId, apintTenpoKbn, apstrKiten, aplngTenpoCd, False) Then 
        '店舗部署マスタに必要なデータが存在しませんでした
        apintErrorCd = 6
        Exit Sub
    End If

    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcKbn, aplngKigyoCd, apstrLogonId, apintTenpoKbn, apstrKiten, False, apblnOnlyKigyoBusho) Then
        apstrMessage = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

	'処理フェーズが検索・更新・再計算の場合に明細関連の処理を実行する
    If apstrPhase = P_CON_SEARCH or apstrPhase = P_CON_UPDATE or apstrPhase = P_CON_RECALC Then
        '明細メイン処理
        Call asMeisaiInit()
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
'*  更新履歴　　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*  　　　　    : Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>
<!-- HTML作成 -->
<html>
  <head>
  <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
  <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
  <link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader()

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  Call asCreateJavascriptForMeisai()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  Call csIncludeBushoSelectHeader_Param("idBushoSelector", False)
%>
  <title><%= P_CON_TITLE %></title>
  </head>

  <body onload="asjOnLoad('<%=apintErrorCd%>');">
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
	<div class="divMain">
	
<%	  If apintErrorCd = 0 Then %>
		  <div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
		    <div id="divKensakuFrame" class="divKensakuFrame">
<%			  Call asMakeSearchHTML() %>
		    </div>
		  </div>
<%	  Else 
	      '初期表示処理でのエラー発生時、エラーメッセージを表示
	      Call asEditError(apintErrorCd)
	  End If %>

	  <%'明細部%>
	  <div id="divMeisai" style="width:100%;">
<%      If apstrPhase = P_CON_SEARCH or apstrPhase = P_CON_UPDATE or apstrPhase = P_CON_RECALC Then
            Call asMakeMeisaiHTML()
        End If %>
	  </div>
    </div>
    
    <%'ポップアップ時背景 & カレンダー%>
    <% Call csCommonDivHtml()%>

    <%'【POPUP】店舗検索画面%>
    <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
    <% Call csCreateTenpoSearchHtml()%>
    
  </div>
  </body>
</html>
<% End Sub %>