<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 14.11.17 INCLUDE見直し by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.7   【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 21.8.9   No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************


'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "シフト予定実績表"		'プログラム名
Const P_CON_COL_WIDTH = "750px"				'幅設定用 620
Const P_CON_TENPOALL = "9"

Dim apintErrorCd		'ｴﾗｰﾌﾗｸﾞ
Dim aplngKigyoCd		'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd		'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrPgID			'プログラムID(TER100;通常 TER101;FCｼﾞｰ TER102;FCｻﾞｰ TER103;SVR)
Dim apintFcKbn			'FC区分:処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
Dim apstrLogonId		'LOGONID
Dim apstrPhase			'処理フェーズ
Dim apstrKiten			'基点日
Dim apintKbn			'本部 or 店舗
Dim aplngDefaultYear	'年月日年(From)
Dim aplngDefaultMonth	'年月日月(From)
Dim aplngDefaultDay		'年月日日(From)
Dim aplngDefToYear		'年月日年(To)
Dim aplngDefToMonth		'年月日月(To)
Dim aplngDefToDay		'年月日日(To)
Dim aplngDefGatudoYear	'月度年
Dim aplngDefGatudoMonth	'月度月
Dim apintHyojiJyoken    '表示条件(0:日別、1:従業員別)
Dim aplngDefaultBusyoCd '部署CD
Dim aplngDefaultTenpoCd '店舗CD
Dim aplngDefaultKigyoCd '企業CD(FC)
Dim apstrJyugyoinCD     '従業員CD(表示用社員CD)
Dim apintJyugyoinKbn    '従業員区分(0:社員 1:PA 2:全て)
Dim apintOuenmotoKbn    '応援元表示区分(0:表示 1:非表示)
Dim apintYojituKbn      '予実検索(0:全て 1:合計勤務時間差異 2:出退勤時間差異 3:差異有り)
Dim aplngYjtFcKigyo     'FC企業CD
Dim apstrTaisyoSyainCD  '対象従業員CD(明細部)(表示用社員CD)
Dim apstrTaisyoDate     '対象年月日(明細部)
Dim apstrTaisyoTenpoCD  '対象店舗CD(明細部)

Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

'■変数宣言(基本必須)
Dim apRequestDataMap    'パラメータリスト取得用'
Dim apPageMoveUtil      '画面遷移用'
Dim apintPageMove       '画面遷移モード'

Sub asMainInit()
'************************************************************************
'*  関数名      : Sub asMainInit()
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
	Dim xstrShimeDay			'月度表示(締日)
	Dim xintGatsudoFlg			'月度フラグ
	Dim xstrStartDay			'月度表示(開始日)
	Dim xstrEndDay				'月度表示(終了日)
	Dim xGetsudoYM				'月度
	Dim xWkDate
	
	'変数初期化
	apintErrorCd  = 0
	aplngKigyoCd = CLng(Trim(CStr(Session("Wk_ComCd"))))
	aplngTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrPGID    = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn   = CLng(Right(Session("PROCID"),1))
	apstrPhase   = ""
	apintHyojiJyoken = 0
	aplngDefaultBusyoCd = "0"
	aplngDefaultTenpoCd = 0
	aplngDefaultKigyoCd = 0
    apstrJyugyoinCD = ""
    apintJyugyoinKbn = 0
    apintOuenmotoKbn = 0
    apintYojituKbn = 0
	aplngYjtFcKigyo = aplngKigyoCd
	apstrTaisyoSyainCD = ""
	apstrTaisyoDate = ""
	apstrTaisyoTenpoCD = ""
	apstrKiten = ""
	
	'処理フェーズ取得
    apstrPhase = CStr(Request("hidPhase"))
    '年月日を取得
	aplngDefaultYear  = DatePart("yyyy",now)
	aplngDefaultMonth = DatePart("m",now)
	aplngDefaultDay   = DatePart("d",now)
	
	aplngDefToYear  = DatePart("yyyy",now)
	aplngDefToMonth = DatePart("m",now)
	aplngDefToDay   = DatePart("d",now)
		
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = SQL_NG
		Exit sub
	End If
    
    apintPageMove = apRequestDataMap.GetInt("hidPageMove", 0)

    If apintPageMove = 2 Then
        '★PageMoveUtilからデータを取得する
        Call apPageMoveUtil.SetStringPageInfo(Request("hidBackInfo"))

        '対象日付From
        xWkDate = apPageMoveUtil.GetStrNullToDefault("strReqFromDate", now)
        aplngDefaultYear  = DatePart("yyyy",xWkDate)
        aplngDefaultMonth = DatePart("m",xWkDate)
    	aplngDefaultDay   = DatePart("d",xWkDate)
	    
        '対象日付To
        xWkDate = apPageMoveUtil.GetStrNullToDefault("strReqToDate", now)
        aplngDefToYear = DatePart("yyyy", xWkDate)
        aplngDefToMonth = DatePart("m", xWkDate)
        aplngDefToDay = DatePart("d", xWkDate)
	    
        '対象月度
	    xWkDate = apPageMoveUtil.GetStrNullToDefault("strReqGetudoDate", now)
        aplngDefGatudoYear  = DatePart("yyyy", xWkDate)
	    aplngDefGatudoMonth = DatePart("m", xWkDate)
	    
        aplngDefaultBusyoCd = apPageMoveUtil.GetStrNullToDefault("strReqSelBusyoCd", aplngDefaultBusyoCd)
	    aplngDefaultTenpoCd = apPageMoveUtil.GetStrNullToDefault("strReqSelTenpoCd", aplngDefaultTenpoCd)
	    aplngDefaultKigyoCd = apPageMoveUtil.GetStrNullToDefault("strReqSelKigyoCd", aplngDefaultKigyoCd)
	    
	    apintHyojiJyoken    = apPageMoveUtil.GetInt("intReqHyojiJoken", apintHyojiJyoken)
	    apstrJyugyoinCD     = apPageMoveUtil.GetStrNullToDefault("lngReqEmployeeCD", apstrJyugyoinCD)
	    apintJyugyoinKbn    = apPageMoveUtil.GetInt("strReqEmployee", apintJyugyoinKbn)
	    apintOuenmotoKbn    = apPageMoveUtil.GetInt("strReqOoEndisp", apintOuenmotoKbn)
	    apintYojituKbn      = apPageMoveUtil.GetInt("strReqBudRet", apintYojituKbn)
	    
	    aplngYjtFcKigyo     = apPageMoveUtil.GetLng("strReqSelKigyoCd", aplngYjtFcKigyo)
	    apstrTaisyoSyainCD  = apPageMoveUtil.GetStrNullToDefault("strTaisyoEmployee", apstrTaisyoSyainCD)
	    apstrTaisyoDate     = apPageMoveUtil.GetStrNullToDefault("strSelectTaisyobi", apstrTaisyoDate)
	    apstrTaisyoTenpoCD  = apPageMoveUtil.GetStrNullToDefault("strSelectTenpoCd", apstrTaisyoTenpoCD)
	    apstrKiten          = apPageMoveUtil.GetStrNullToDefault("strKiten", apstrKiten)
	Else
		'企業情報(決算日、月度フラグ、基点日)取得(閉店店舗判定用)
	    If (afGetHiduke = False) Then
	        Exit Sub
	    End if
	
		'締日・月度フラグ・月度・月度開始日・月度終了日の取得
		If Not(afGetGatsudoDay(Session("wk_ComCd"), cfSetDatetime(), 0, xstrShimeDay, xintGatsudoFlg, xGetsudoYM, xstrStartDay, xstrEndDay)) Then
			'apintErrorCd = SQL_NG
			Exit Sub	
		End If
		aplngDefGatudoYear   = DatePart("yyyy",xGetsudoYM)
		aplngDefGatudoMonth  = DatePart("m",xGetsudoYM)
	End If
	
	
	'店舗区分を設定
	If CStr(Session("wk_ComType")) = CON_HONBU or CStr(Session("wk_ComType")) = CON_SV Then
		'本部
		apintKbn = 1
	Else
		'店舗
		apintKbn = 0
	End If 
		
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrorCd = SQL_NG
		Call cfCloseDatabase()
		Exit Sub	
	End If

	'企業存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKiten, False) Then
		'企業リストが存在しません
		apintErrorCd = 1
		Call cfCloseDatabase()
		Exit Sub	
	End If
	
	'店舗の存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKiten, False) Then
		'店舗リストが存在しません
		apintErrorCd = 2
		Call cfCloseDatabase()
		Exit Sub
	End If

	'部署の存在ﾁｪｯｸ
	If Not cfIsExistBushoList_Param(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKiten, False) Then
		'部署リストが存在しません
		apintErrorCd = 3
		Call cfCloseDatabase()
		Exit Sub
	End If

    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKiten, False, apblnOnlyKigyoBusho) Then
        apintErrorCd = SQL_NG
        Call cfCloseDatabase()
        Exit Sub
    End If

	'DB接続解除
	Call cfCloseDatabase()

End Sub


Sub asCreateHTML()
'************************************************************************
'*  関数名      : Sub asCreateHTML()
'*  機能概要    : HTML画面表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.9.7  【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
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
  Call csGetCookie
  Call csSetCookie
  
  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  Call asCreateJavascriptForMeisai()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeKigyoSelectHeader()
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  Call csIncludeBushoSelectHeader_Param("idBushoSelector", False)
  Call csIncludeJugyoinSearchHeader_Param(False, apblnConst_DebugMode, True, False)
%>
<!--個別CSS-->
<link rel="StyleSheet" type="text/css" href="../ter100/ter100.css?201408262320">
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

		<div class="divMain" id="divKensakuMeisai">
<%	If apintErrorCd = 0 Then %>
			<div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
				<div id="divKensakuFrame" class="divKensakuFrame">
<%				Call asMakeSearchHTML() %>
				</div>
			</div>
<%	Else 
		'初期表示処理でのエラー発生時、エラーメッセージを表示
		Call asEditError(apintErrorCd)
	End If %>

			<%'明細部%>
			<div id="divMeisai" style="width:100%;"></div>

			<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
			<div id="divMeisaiForPDF" style="width:100%;"></div>

			<%'検索待機中画像
			Call csCommonAjaxWaitHtml()%>
		</div>
	</div>

	<%'ポップアップ時背景 & カレンダー%>
	<% Call csCommonDivHtml()%>

	<%'【POPUP】店舗検索画面%>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
	<% Call csCreateTenpoSearchHtml()%>
	
	<%'【POPUP】従業員検索レイヤー
    Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)%>
    
	<% '【POPUP】乖離時間説明 %>
	<div id="divConfigKairiTimeArea" class="PopupWrapper divConfigKairiTimeArea">
	</div>
	
	<% '【POPUP】着地予測時間説明 %>
	<div id="divConfigChakuchiYosokuArea" class="PopupWrapper divConfigChakuchiYosokuArea">
	</div>
</body>
</html>
<% End Sub %>
