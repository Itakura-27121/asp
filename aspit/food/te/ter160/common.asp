<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.7.9   新規作成 by 佐藤
'*              : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*              : Rev 15.10.13 №15_035 スマホ版従業員検索レイヤ位置調整 by 西野
'*              : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "シフト表"		'プログラム名
Const P_CON_COL_WIDTH = "530px"			'幅設定用 620
Const P_CON_TENPOALL = "9"
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"


Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分

'URLからの引き継ぎ項目
Dim aplngShiftKigyoCd	'所属企業ｺｰﾄﾞ
Dim aplngShiftTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngShiftJugyoinCd	'従業員CD(表示用社員CD)
Dim apstrShiftYMD		'対象日
Dim aplngShiftMode		'シフトモード(0:PC/通常モード、1:スマートフォン/通常モード、2:スマートフォン/従業員固定モード)
Dim aplngShiftNaibuJugyoinCd	'従業員CD(内部用社員CD)

Dim xTitleStyle
Dim xKensakuStyle
Dim xMeisaiStyle
Dim xTenpKensaku


Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　	: Rev12.7.9 新規作成 by 佐藤
'*              : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev15.10.7   №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*              : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************

	'変数初期化
	apintErrFlg    = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn = CLng(Right(Session("PROCID"),1))


	aplngShiftKigyoCd = Request("hidShiftKigyoCd")
	aplngShiftTenpoCd = Request("hidShiftTenpoCd")
	aplngShiftJugyoinCd = ""	'表示用社員CD
	aplngShiftNaibuJugyoinCd = Request("hidShiftJugyoinCd")	'内部用社員CD
	apstrShiftYMD = Request("hidShiftYMD")
	
	aplngShiftMode = Request("hidShiftMode")
	

	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If

	'aplngShiftMode = ""の場合はﾒﾆｭｰから起動した場合なのでデバイスチェック
	'（※aplngShiftMode <> ""の場合は従業員固定モード(2)なのでスマートフォン固定）
	if (aplngShiftMode = "") then
	
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ端末の場合
		
			'スマートフォン版
			aplngShiftMode = 1
			
			xTitleStyle   = ""
			xKensakuStyle = ""
			xMeisaiStyle  = "width:96%;padding-top:5px;padding-left:2%"
			xTenpKensaku = ""			
			
		else
		
			'PC版
			aplngShiftMode = 0		
			
			'PC・ﾀﾌﾞﾚｯﾄ
			xTitleStyle   = "width:530px;"
			xKensakuStyle = "width:530px;"
			xMeisaiStyle  = "width:530px;"
			xTenpKensaku  = "50"			
		end if
		
	else
	
		aplngKigyoCd   = aplngShiftKigyoCd
		
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then	
			'スマートフォン版
			xTitleStyle   = ""
			xKensakuStyle = ""
			xMeisaiStyle  = "width:96%;padding-top:5px;padding-left:2%"
			xTenpKensaku = ""		
		else
			'PC・ﾀﾌﾞﾚｯﾄ
			xTitleStyle   = "width:530px;"
			xKensakuStyle = "width:530px;"
			xMeisaiStyle  = "width:530px;"
			xTenpKensaku  = "50"		
		end if

		'表示用社員CD取得
		If Not cfGetDispShainCD(aplngKigyoCd,aplngShiftNaibuJugyoinCd,aplngShiftJugyoinCd) Then
			apintErrFlg = SQL_NG
			exit sub
		End If
		If cstr(aplngShiftJugyoinCd) = "" Then
			'検索データなし
			apintErrFlg = 4
			exit sub
		End If
		
	end if
	
	apintKbn = CStr(Session("wk_ComType"))
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if not(afGetHiduke()) then
		apintErrFlg = SQL_NG
		exit sub
	end if
	
	if (Request("hidShiftMode") = "") then
	
		'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
		If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
			apintErrFlg = SQL_NG
			Exit Sub	
		End If

		'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
		If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
			'企業リストが存在しません
			apintErrFlg = 1
			Exit Sub	
		End If
	
		'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
		If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
			'店舗リストが存在しません
			apintErrFlg = 2
			Exit Sub
		End If

		'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
		If Not cfIsExistBushoList_Param(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False) Then
			'部署リストが存在しません
			apintErrFlg = 3
			Exit Sub
		End If

        '全ての店舗で部署管理単位が企業単位で管理か否かを求める
        If Not cfIsOnlyKigyoBusho(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrKitenbi, False, apblnOnlyKigyoBusho) Then
            apintErrFlg = MSG_ERR001
            Exit Sub
        End If
	
	end if
	
	
	'DB接続解除
	Call cfCloseDatabase()
End Sub

Function afGetDispShainCD(ByVal vKigyoCd, ByVal vNaibuShainCd, ByRef rDispShainCd)
'************************************************************************
'*  関数名　　　: Function afGetDispShainCD()
'*  機能概要　　: 内部用社員CDを表示用社員CDに変換し、引数で返す
'*  引数　　　　: vKigyoCd:企業CD
'*      　　　　: vNaibuShainCd:内部用社員CD(社員CD)
'*      　　　　: rDispShainCd:表示用社員CD
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*              : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************

    Dim xSql

    afGetDispShainCD = false

    xSql = ""
    xSql = xSql & "  SELECT    表示用社員CD "
    xSql = xSql & "    FROM    M_社員 WITH(NOLOCK) "
    xSql = xSql & "   WHERE    企業CD =   " & vKigyoCd 
    xSql = xSql & "     AND    社員CD = " & vNaibuShainCd

    Select Case cfGetSearchData(xSql, rDispShainCd, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetDispShainCD(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			afGetDispShainCD = true 
			Exit Function
		Case SQL_SUCCESS
	End Select

    afGetDispShainCD = true

End Function
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名      : Sub asCreateHTML()
'*  機能概要    : HTML画面表示
'*  備考        :
'*  更新履歴    : Rev 12.7.9   新規作成 by 佐藤
'*              : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'************************************************************************
%>
<!-- HTML作成 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<!-- SmartPhone -->
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%End If%>
<link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">
<!-- デコード用 -->
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<%'*** 共通JavaScript読込 ***
	Call csIncludeCommonCssHtmlHeader()
    Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()

    Call csFixKeyCookie()

	'*** 個別JavaScript の読込 ***
	Call asCreateJavascriptForSearch()
	'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	Call csIncludeKigyoSelectHeader()
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
    Call csIncludeJugyoinSearchHeader_Param(False, False, True, False)
    Call csIncludeBushoSelectHeader_Param("idBusho2Selector", False)


%>
</head>
<title><%= P_CON_TITLE %></title>

<body onload="asjOnLoad('<%=apintErrFlg%>','<%=aplngShiftMode%>')">
	<div id="idDivMain"> 
		<div class="divHeader">
			<div class="divCommand">
			<%'コマンド用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="command.asp"-->
			</div>
			<div class="divTitle" style="<%=xTitleStyle%>">
			<%'タイトル用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="title.asp"-->
			</div>
		</div>

<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
		<br>
<%	End If%>
		<div class="divMain">
<%	If apintErrFlg = 0 Then %>
			<div id="divKensaku" style="<%=xKensakuStyle%>height:auto;">
				<div id="divKensakuFrame" class="divKensakuFrame" style="height:auto;">
<%				Call asKensakuMain() %>
				</div>
			</div>
<%	Else 
			Call asEditError(apintErrFlg)
	End If %>

			<%'明細部%>
			<div id="divMeisai" style="width:100%;"></div>

			<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
			<div id="divMeisaiForPDF" style="<%=xMeisaiStyle%>"></div>

			<%'検索待機中画像
			Call csCommonAjaxWaitHtml()%>
		</div>

		<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="<%=xTenpKensaku%>">
		<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="<%=xTenpKensaku%>">
	</div>

<%	'ポップアップ時背景 & カレンダー%>
<%	If Session("LogonDevice") = G_CON_IPHONE Or Session("LogonDevice") =G_CON_ANDROID_PHONE Then
		'ポップアップ時背景 & カレンダー
		Call csCommonDivHtml_NoFrame()
		'【POPUP】従業員検索画面
        Call csCreateJugyoinSearchLayerHtml_NoFrame_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)
		'【POPUP】店舗検索画面
		Call csCreateTenpoSearchHtml_NoFrame()
	Else
		'ポップアップ時背景 & カレンダー
		Call csCommonDivHtml()
		'【POPUP】店舗検索画面
		Call csCreateTenpoSearchHtml()
		'【POPUP】従業員検索画面
        Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)
	End If%>

</body>
</html>
<% End Sub %>
