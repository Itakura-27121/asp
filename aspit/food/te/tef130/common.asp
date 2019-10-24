<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"--> <!-- 部署セレクトのみParam化 -->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect.asp"-->				<%' 部署セレクトボックスParam%>
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect_js.asp"-->			<%' 部署セレクトボックスParam(JavaScript)%>

<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.6.7 新規作成 by 小川
'*  　　　　　　  : Rev 14.11.18 HTTP500エラー対応(include見直し) by 江崎
'*  　　　　      : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE     = "最少人員入力" 'プログラム名
Const P_CON_COL_WIDTH = "460px"		   '幅設定用
Const P_CON_TENPO     = "9"
Const P_CON_PHASE_SELECT = "0"		   'フェーズ判定用(検索結果表示)
Const P_CON_PHASE_UPDATE = "1"		   'フェーズ判定用(更新)
CONST P_CON_UPDATE_SUCCESS = 9   	   '更新処理成功MsgCD

Const P_CON_COL_BUSYO_KANRI = 0          '勤怠基本マスタデータ配列内の部署単位管理の添え字

Dim aplngKigyoCd	    'ﾛｸﾞｲﾝ所属企業ｺｰﾄﾞ
Dim aplngTenpoCd	    'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apintErrFlg         'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID           'プログラムID
Dim apstrLogonId        'LOGONID
Dim apintFcKbn          'FC区分
Dim apstrSysDate	    'ｼｽﾃﾑ日付
Dim apstrKitenbi        '基点日
Dim apintKbn            '本部 or 店舗
Dim apstrPhase          '処理フェーズ(0:検索/1:更新)
Dim apblnOnlyKigyoBusho '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　　: Rev 12.6.7 新規作成 by 小川
'*  　　　　    : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xTo               '月度終了日
Dim xStartDay         '当年当月度(M_企業)
Dim xTenpoIndex       '選択店舗Index
Dim xTenpoChkResult   '店舗ﾁｪｯｸ実行結果

	'変数初期化
	apintErrFlg  = 0
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID    = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn   = CLng(Right(Session("PROCID"),1))
	apstrPhase   = ""
	
	'処理フェーズ取得
    apstrPhase = CStr(Request("hidPhase"))
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    apstrSysDate = Left(cfSetDatetime(), 10)
    
    '本部・店舗区分設定
    If CStr(Session("wk_ComType")) = CON_HONBU Then
        apintKbn = 1	'本部
    Else
        apintKbn = 0	'店舗
    End If
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If
	
	'企業情報を取得(ﾃﾞｰﾀ格納先：agTblKigyoData)
	If (afGetKigyoInfo = False) Then
		apintErrFlg = 1
		Exit Sub
	End If
	
	
	'初期表示月度を算出
	Call csGetGetudo(apstrSysDate, agTblKigyoData(1,0), agTblKigyoData(3,0), xStartDay)
	
	
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = 2
		Exit Sub
	End If
	
	
	'ｾﾚｸﾄﾎﾞｯｸｽﾁｪｯｸ用の基点日を取得
	Call csGetGetudoDate(apstrSysDate,agTblKigyoData(1,0),agTblKigyoData(3,0),apstrKitenbi,xTo)
	
	
	'店舗ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Exit Sub
	End If
	
	'閉店店舗チェック(店舗ログイン時のみ実施)
	If apintKbn = 0 Then
		'店舗CDをIndexに変換
		xTenpoIndex =  cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, False)
		
		'閉店店舗ﾁｪｯｸ
		xTenpoChkResult = cfJudgeHeitenTenpo(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrKitenbi, aplngKigyoCd, xTenpoIndex, False)
		If xTenpoChkResult = SQL_NG Then
		    'DBエラー
		    apintErrFlg = SQL_NG
			Exit Sub
		ElseIf xTenpoChkResult = SQL_DATA_NONE Then
		    'ﾃﾞｰﾀなし
		    apintErrFlg = 4
			Exit Sub
		End If
	End If
	
	'部署ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExistBushoList_Param(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrKitenbi, False) Then
		'部署リストが存在しません
		apintErrFlg = 5
		Exit Sub
	End If
	
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPO, apstrKitenbi, False, apblnOnlyKigyoBusho) Then
        apintErrFlg = SQL_NG
        Exit Sub
    End If

    'M_勤怠基本.部署管理単位が店舗単位の場合、店舗部署マスタ存在チェック
    If Not cfIsExistTenpoBushoList_Param(apintFcKbn, aplngKigyoCd, apstrLogonId, apintKbn, apstrKitenbi, aplngTenpoCd, False) Then 
        '店舗部署マスタに必要なデータが存在しませんでした
        apintErrFlg = 6
        Exit Sub
    End If

	'処理フェーズが検索、更新の場合はmeisai.aspの処理を実行
    If apstrPhase = P_CON_PHASE_SELECT or apstrPhase = P_CON_PHASE_UPDATE Then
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
'*  更新履歴　　: Rev 12.6.7 新規作成 by 小川
'*  　　　　    : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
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
  </head>
  <title><%= P_CON_TITLE %></title>
  
  <body onload="asjOnLoad('<%=apintErrFlg%>')">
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
<%	  if apintErrFlg = 0 then %>
		  <div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
		    <div id="divKensakuFrame" class="divKensakuFrame">
<%			  Call asKensakuMakeHTML()
%>
		    </div>
		  </div>
<%	  else
          '初期表示処理でのエラー発生時、エラーメッセージを表示
	      Call asEditError(apintErrFlg)
	  end if %>

	  <%'明細部%>
	  <div id="divMeisai" style="width:100%;">
<%	      If apstrPhase = P_CON_PHASE_SELECT or apstrPhase = P_CON_PHASE_UPDATE Then
		      Call asMeisaiForDisplay()
		  End If
%>
	  </div>
    </div>
    
    <%'ポップアップ時背景 %>
    <% Call csCommonDivHtml()%>

    <%'【POPUP】店舗検索画面%>
    <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
    <%Call csCreateTenpoSearchHtml()%>
    

  </div>
  </body>
</html>
<% End Sub %>