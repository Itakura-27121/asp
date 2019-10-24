<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf010/const.asp"-->
<!--#INCLUDE FILE="../thf010/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../thf010/default_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_changee.asp
'*  機能概要    : 店舗変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.5.19  No.15_014 全部門発注タブレット対応
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.11.25 発注分類セレクトの初期値取得方法を修正 by 吉村
'************************************************************************
	'■変数宣言	
	Dim objBASP
	Dim aplngTenpo
	Dim apintResult
	Dim xintYear
	Dim xintMonth
	Dim xintDate
	Dim xHacchuBunruiSyoki			'発注分類初期値
	Dim xBumonSyoki					'部門初期値
	Dim xHyojiNumSyoki				'表示順初期値
	Dim xKamokuSyoki				'科目指定
	Dim xHachuSouteiYear			'発注想定日(年)
	Dim xHachuSouteiMonth			'発注想定日(月)
	Dim xHachuSouteiDay				'発注想定日(日)
	Dim xChangeWeek					'切替曜日
	Dim xKitenWeek					'基点曜日
	Dim xMeisaiJidoHyoji			'明細自動表示
	Dim xZensyuJiseki				'前週同曜日実績
	Dim xKensaku_HatyuBunrui		'表示検索項目_発注分類
	Dim xKensaku_Shiiresaki			'表示検索項目_仕入先
	Dim xKensaku_HaisouPattern		'表示検索項目_配送ﾊﾟﾀｰﾝ
	Dim xKensaku_SyokuzaiDaiBunrui 	'表示検索項目_食材大分類
	Dim xKensaku_SyokuzaiTyuBunrui	'表示検索項目_食材中分類
	Dim xKensaku_SyokuzaiCd			'表示検索項目_食材ｺｰﾄﾞ
	Dim xKensaku_SyokuzaiName		'表示検索項目_食材名称

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP 		= Server.CreateObject("BASP21")
	apstrLogName    	= cfRequestToCStr("strLogName")
	aplngTenpo			= cfRequestToCLng("lngTenpo", 0)
	apstrKitenDay    	= cfRequestToCStr("strKitenDay")
	apintFcMode			= cfRequestToCLng("intFcMode", 0)
	apstrSysDate		= cfRequestToCStr("strSysDate")
	apstrOederBaseList	= cfRequestToCStr("strOederBaseList")
	Set objBASP = Nothing
On Error GoTo 0

	xintYear = CLng(left(apstrSysDate,4))
	xintMonth = CLng(mid(apstrSysDate,6,2))
	xintDate = CLng(right(apstrSysDate,2))	
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	

	'--------------------------------------------------
	' 登録・更新
	'--------------------------------------------------
	If apstrwkComType <> CON_TENPO Then  		'店舗ログイン以外
		aplngTenpo = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngTenpo, apblnConst_DebugMode)
	End If
	
	apstrOederBaseList = split(apstrOederBaseList,",")
	

	
	'更新(登録)先テーブルチェック
	If Not(afHyojiCheck()) Then
	    Call asSetErrResult()
	End If
	

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------------
	' 初期値をセット
	'--------------------------------------------------------
	Call asKoumokuSyokiSet



Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13.11.13 新規作成 by安田
'*            : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

	Select Case apintResult
	Case G_CON_RESULT_CODE_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
		Response.Clear()
		Response.Write("timeout")
		Response.End
	End Select

End Sub

Sub asKoumokuSyokiSet()
'************************************************************************
'*  関数名　　: Sub asKoumokuSyokiSet()
'*  機能概要　: 項目初期値をセット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13.11.13 新規作成 by安田
'*            : Rev 15.5.19  No.15_014 全部門発注タブレット対応
'*              : Rev 16.11.25 発注分類セレクトの初期値取得方法を修正 by 吉村
'************************************************************************

	'▼基本表示設定内容▼▼
  '【発注方法管理にデータ存在あり】*********************************
	If apstrJokenFlag Then
		
		'▼部門名
		If CLng(aparrOrderKanriList( P_CON_KANRI_BUMON_KUBUN,0)) = 1 And CLng(aparrOrderKanriList( P_CON_KANRI_BUMON,0)) = 0Then
			
			If  cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
				xBumonSyoki = ""		'選択なし
			Else
				xBumonSyoki = "99999"	'部門CD(全部門)
			End If

		Else
			xBumonSyoki = aparrOrderKanriList( P_CON_KANRI_BUMON,0)
		End If
		'▼発注分類
		If CLng(aparrOrderKanriList( P_CON_KANRI_ORDER_BUNRUI_SYUBETU,0)) = 1 Then
		    '業態発注分類
		    xHacchuBunruiSyoki = "19" & RIGHT("0000" & aparrOrderKanriList( P_CON_KANRI_ORDER_BUNRUI,0),5)
		Else
		    Select Case CStr(aparrOrderKanriList( P_CON_KANRI_ORDER_BUNRUI,0))
		    Case "0"
		        '選択無し
		        xHacchuBunruiSyoki = "0"
		    Case "99998"
		        'オーダーブック未登録食材
		        xHacchuBunruiSyoki = "0999998"
		    Case "99999"
		        'オーダーブック登録済み食材
		        xHacchuBunruiSyoki = "0999999"
		    Case Else
		        '店舗発注分類
		        xHacchuBunruiSyoki = "0" & aparrOrderKanriList( P_CON_SEIGYO_OB_SEIGYO_KBN,0) & RIGHT("0000" & aparrOrderKanriList( P_CON_KANRI_ORDER_BUNRUI,0),5)
		    End Select
		End If
		
		'▼表示順
		xHyojiNumSyoki = aparrOrderKanriList( P_CON_KANRI_HYOJI_NUM,0)
	
  '【発注方法管理にデータなし】*********************************
	Else
		'▼部門名
		xBumonSyoki = "0"
		'▼発注分類
		xHacchuBunruiSyoki = "0"
		'▼表示順
		xHyojiNumSyoki = 0
	End If
	
	'▼科目指定
	xHachuSouteiDay = 0
	
	'▼発注想定日
	xHachuSouteiYear = xintYear
	xHachuSouteiMonth = right("00" & xintMonth,2)
	xHachuSouteiDay = right("00" & xintDate,2)
	
	'▼詳細表示設定内容▼▼
  '【発注方法管理にデータ存在あり And 本部ログインOr店舗ログイン&発注ｺﾝﾄﾛｰﾙの店舗設定許可=1】*********************************
	If apstrJokenFlag And apstrJokenFlag2 Then
		
		'▼切替曜日
		xChangeWeek	= aparrOrderKanriList( P_CON_KANRI_KIRIKAE_YOUBI,0)
		'▼基点曜日
		xKitenWeek	= aparrOrderKanriList( P_CON_KANRI_KITEN_YOUBI,0)

		'▼明細自動表示
		If CLng(aparrOrderKanriList( P_CON_KANRI_SYOKI_HYOJI,0)) = 1 Then 
			xMeisaiJidoHyoji = 1
		Else
			xMeisaiJidoHyoji = 0
		End If
		
		'▼前週同曜日実績
		If CLng(aparrOrderKanriList( P_CON_KANRI_ORDER_KUBUN,0)) = 1 Then 
			xZensyuJiseki = 1
		Else
			xZensyuJiseki = 0
		End If

		'▼表示検索項目_発注分類
		If CLng(aparrOrderKanriList( P_CON_KANRI_SEARCH_ORDER_BUNRUI,0)) = 1 Then 
			xKensaku_HatyuBunrui = 1
		Else
			xKensaku_HatyuBunrui = 0
		End If
		
		'▼表示検索項目_仕入先
		If CLng(aparrOrderKanriList( P_CON_KANRI_SEARCH_SHIIRESAKI,0)) = 1 Then
			xKensaku_Shiiresaki = 1
		Else
			xKensaku_Shiiresaki = 0
		End If
		
		'▼表示検索項目_配送パターン
		If CLng(aparrOrderKanriList( P_CON_KANRI_SEARCH_HAISOU_PATTTERN,0)) = 1 Then
			xKensaku_HaisouPattern = 1
		Else
			xKensaku_HaisouPattern = 0
		End If
		
		'▼表示検索項目_食材大分類
		If CLng(aparrOrderKanriList( P_CON_KANRI_SEARCH_SYOKUZAI_DAIBUNRUI,0)) = 1 Then
			xKensaku_SyokuzaiDaiBunrui = 1
		Else
			xKensaku_SyokuzaiDaiBunrui = 0
		End If
			
		'▼表示検索項目_食材中分類
		If CLng(aparrOrderKanriList( P_CON_KANRI_SEARCH_SYOKUZAI_TYUBUNRUI,0)) = 1 Then
			xKensaku_SyokuzaiTyuBunrui = 1
		Else
			xKensaku_SyokuzaiTyuBunrui = 0
		End If

		'▼表示検索項目_食材コード
		If CLng(aparrOrderKanriList( P_CON_KANRI_SEARCH_SYOKUZAI_CD,0)) = 1 Then
			xKensaku_SyokuzaiCd = 1
		Else
			xKensaku_SyokuzaiCd = 0
		End If

		'▼表示検索項目_食材名称
		If CLng(aparrOrderKanriList( P_CON_KANRI_SEARCH_SYOKUZAI_NAME,0)) = 1 Then 
			xKensaku_SyokuzaiName = 1
		Else
			xKensaku_SyokuzaiName = 0
		End If

  '【発注方法管理にデータ存在なし Or 店舗ログイン&発注ｺﾝﾄﾛｰﾙの店舗設定許可=0】*********************************
	Else
		'▼切替曜日
		xChangeWeek	= apstrOederBaseList( P_CON_HATYU_KIRIKAE)
		'▼基点曜日
		xKitenWeek	= apstrOederBaseList( P_CON_HATYU_KITEN)

		'▼明細自動表示
		If CLng(apstrOederBaseList( P_CON_MEISAI_JIDO_HYOJI)) = 1 Then 
			xMeisaiJidoHyoji = 1
		Else
			xMeisaiJidoHyoji = 0
		End If
		
		'前週同曜日実績
		If CLng(apstrOederBaseList( P_CON_ZENSYU_JISEKI)) = 1 Then 
			xZensyuJiseki = 1
		Else
			xZensyuJiseki = 0
		End If
		
		'▼表示検索項目_発注分類
		If CLng(apstrOederBaseList( P_CON_HATYUBUNRUI)) = 1 Then 
			xKensaku_HatyuBunrui = 1
		Else
			xKensaku_HatyuBunrui = 0
		End If
		
		'▼表示検索項目_仕入先
		If CLng(apstrOederBaseList( P_CON_SHIIRESAKI)) = 1 Then
			xKensaku_Shiiresaki = 1
		Else
			xKensaku_Shiiresaki = 0
		End If
		
		'▼表示検索項目_配送パターン
		If CLng(apstrOederBaseList( P_CON_HAISOU_PATTTERN)) = 1 Then 
			xKensaku_HaisouPattern = 1
		Else
			xKensaku_HaisouPattern = 0
		End If
		
		'▼表示検索項目_食材大分類
		If CLng(apstrOederBaseList( P_CON_SYOKUZAI_DAIBUNRUI)) = 1 Then
			xKensaku_SyokuzaiDaiBunrui = 1
		Else
			xKensaku_SyokuzaiDaiBunrui = 0
		End If
		
		'▼表示検索項目_食材中分類
		If CLng(apstrOederBaseList( P_CON_SYOKUZAI_TYUBUNRUI)) = 1 Then
			xKensaku_SyokuzaiTyuBunrui = 1
		Else
			xKensaku_SyokuzaiTyuBunrui = 0
		End If
		
		'▼表示検索項目_食材コード
		If CLng(apstrOederBaseList( P_CON_SYOKUZAI_CD)) = 1 Then
			xKensaku_SyokuzaiCd = 1
		Else
			xKensaku_SyokuzaiCd = 0
		End If
		
		'▼表示検索項目_食材名称
		If CLng(apstrOederBaseList( P_CON_SYOKUZAI_NAME)) = 1 Then 
			xKensaku_SyokuzaiName = 1
		Else
			xKensaku_SyokuzaiName = 0
		End If
	End If
	
%>
	<input type="hidden" name="hidkanri_orderbunrui"  			value="<%= xHacchuBunruiSyoki%>">		 <%'発注分類%>
	<input type="hidden" name="hidBumonSyoki"  					value="<%= xBumonSyoki%>">				 <%'部門%>
	<input type="hidden" name="hidHyojiNumSyoki"				value="<%= xHyojiNumSyoki%>">			 <%'表示順%>
	<input type="hidden" name="hidKamokuSyoki"  				value="<%= xKamokuSyoki%>">				 <%'科目%>
	<input type="hidden" name="hidHachuSouteiYear"  			value="<%= xHachuSouteiYear%>">			 <%'発注想定日(年)%>
	<input type="hidden" name="hidHachuSouteiMonth"  			value="<%= xHachuSouteiMonth%>">		 <%'発注想定日(月)%>
	<input type="hidden" name="hidHachuSouteiDay"  				value="<%= xHachuSouteiDay%>">			 <%'発注想定日(日)%>
	<input type="hidden" name="hidChangeWeek"  					value="<%= xChangeWeek%>">				 <%'切替曜日%>
	<input type="hidden" name="hidKitenWeek"  					value="<%= xKitenWeek%>">				 <%'基点曜日%>
	<input type="hidden" name="hidTenpoSubmit"					value="<% =aplngTenpo%>">				 <%'Submit用店舗CDをセット%>
	<input type="hidden" name="hidMeisaiJidoHyoji"				value="<% =xMeisaiJidoHyoji%>">			 <%'明細自動表示%>
	<input type="hidden" name="hidZensyuJiseki"					value="<% =xZensyuJiseki%>">			 <%'前週土曜日実績%>
	<input type="hidden" name="hidKensaku_HatyuBunrui"			value="<% =xKensaku_HatyuBunrui%>">		 <%'表示検索項目_発注分類%>
	<input type="hidden" name="hidKensaku_Shiiresaki"			value="<% =xKensaku_Shiiresaki%>">		 <%'表示検索項目_仕入先%>
	<input type="hidden" name="hidKensaku_HaisouPattern"		value="<% =xKensaku_HaisouPattern%>">	 <%'表示検索項目_配送ﾊﾟﾀｰﾝ%>
	<input type="hidden" name="hidKensaku_SyokuzaiDaiBunrui"	value="<% =xKensaku_SyokuzaiDaiBunrui%>"> <%'表示検索項目_食材大分類%>
	<input type="hidden" name="hidKensaku_SyokuzaiTyuBunrui"	value="<% =xKensaku_SyokuzaiTyuBunrui%>"> <%'表示検索項目_食材中分類%>
	<input type="hidden" name="hidKensaku_SyokuzaiCd"			value="<% =xKensaku_SyokuzaiCd%>">		  <%'表示検索項目_食材ｺｰﾄﾞ%>
	<input type="hidden" name="hidKensaku_SyokuzaiName"			value="<% =xKensaku_SyokuzaiName%>">	  <%'表示検索項目_食材名称%>

<%
End Sub



function afHyojiCheck()
'************************************************************************
'*  関数名      : Function afHyojiCheck()
'*  機能概要    : データ表示の判定
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.11.25 発注分類セレクトの初期値取得方法を修正 by 吉村
'************************************************************************

	afHyojiCheck = false
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 		 H_発注方法管理F.店舗CD "
	xSql = xSql & " 		,H_発注方法管理F.規定部門CD "
	xSql = xSql & "    		,H_発注方法管理F.既定発注分類種別 "
	xSql = xSql & " 		,H_発注方法管理F.規定発注分類 "
	xSql = xSql & " 		,H_発注方法管理F.規定発注区分 "
	xSql = xSql & " 		,H_発注方法管理F.初期表示 "
	xSql = xSql & " 		,H_発注方法管理F.基点曜日 "
	xSql = xSql & " 		,H_発注方法管理F.切替曜日 "
	xSql = xSql & " 		,H_発注方法管理F.部門別入力区分 "
	xSql = xSql & " 		,H_発注方法管理F.既定表示順 "
	xSql = xSql & " 		,H_発注方法管理F.表示検索項目_発注分類 "
	xSql = xSql & " 		,H_発注方法管理F.表示検索項目_仕入先 "
	xSql = xSql & " 		,H_発注方法管理F.表示検索項目_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " 		,H_発注方法管理F.表示検索項目_食材大分類 "
	xSql = xSql & " 		,H_発注方法管理F.表示検索項目_食材中分類 "
	xSql = xSql & " 		,H_発注方法管理F.表示検索項目_食材ｺｰﾄﾞ "
	xSql = xSql & " 		,H_発注方法管理F.表示検索項目_食材名称 "
	xSql = xSql & " 		,ISNULL(CASE M_発注分類制御_店舗.OB制御区分 WHEN 2 THEN 9 ELSE M_発注分類制御_店舗.OB制御区分 END, 0) "
	xSql = xSql & " FROM "
	xSql = xSql & " 		H_発注方法管理F "
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 		M_発注分類制御_店舗 "
	xSql = xSql & " 	ON	M_発注分類制御_店舗.企業CD     = H_発注方法管理F.企業CD "
	xSql = xSql & " 	AND	M_発注分類制御_店舗.店舗CD     = H_発注方法管理F.店舗CD "
	xSql = xSql & " 	AND	M_発注分類制御_店舗.発注分類CD = H_発注方法管理F.規定発注分類 "
	xSql = xSql & " WHERE "
	xSql = xSql & " 		H_発注方法管理F.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND		H_発注方法管理F.設定ﾕｰｻﾞID = ? "
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & " AND H_発注方法管理F.店舗CD = ? "
		Call xParameterList.AddNumeric(aplngTenpo, 4, 0)
	xSql = xSql & " ORDER BY H_発注方法管理F.店舗CD "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aparrOrderKanriListCnt, aparrOrderKanriList, "afHyojiCheck(meisai_ajax_Change.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrJokenFlag = true
		
		'本部ログインOr店舗ログイン&発注ｺﾝﾄﾛｰﾙ店舗設定許可=1
		If apstrwkComType = CON_HONBU Or (apstrwkComType = CON_TENPO And CLng(apstrOederBaseList( P_CON_TENPO_SETEI_KYOKA)) = 1) Then
			apstrJokenFlag2 = true
		Else 
			apstrJokenFlag2 = false
		End If

    Case SQL_DATA_NONE
		apstrJokenFlag = false
		apstrJokenFlag2 = false

    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	afHyojiCheck = true
	Set xParameterList = Nothing

End function

%>

