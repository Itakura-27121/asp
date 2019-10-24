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
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf460/const.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'*              : Rev 16.5.23 営業所CD=0のデータが登録されないよう修正 by 森川
'************************************************************************
	'■変数宣言	
	Dim apintMaxCount       '表示件数
	Dim apintPageHoukou     'ページ方向
	Dim apintRcdNum         '開始レコード位置
	Dim aplngEigyousho      '営業所CD
	Dim apstrEigyousyoNm    '営業所名
	Dim aplngKigyo          '企業CD
	Dim apstrKigyoNm        '企業名
	Dim apstrTenpo          '店舗CD（検索条件）
	Dim apstrTenpoNm        '店舗名（検索条件）
	Dim apblnSettei_Nasi    '未設定
	Dim apblnSettei_Zumi    '設定済
	Dim apblnSettei_Eigyou  '設定済（他営業所）
	Dim apblnHyozi          '表示単位
	Dim apintMode           '実行モード
	Dim apstrSelectTenpo    '選択店舗CD	
	Dim apintSelectEigyousyoCd '選択営業所CD
	Dim apstrSelectEigyousyoNm '選択営業所名称	
	Dim apstrSettei         '設定状況
	Dim apstrTanni          '表示単位
	
	Dim apDateTbl()         'ワーク取得データテーブル
	Dim apDateCnt           'ワーク取得データ件数
	Dim apNoneCnt           '未設定データ件数
	Dim apReleaseCnt        '解除データ件数
	Dim apintKensaku		'検索処理結果
	Dim xintSearchResult    'SLECT検索結果
	Dim apstrDateTime       '作成日時
	Dim apWkFlg             'ワーク更新ﾌﾗｸﾞ
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx
		
	'POSTされた値を取得
	'※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'※無い場合、BASP21は不要です
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName		= cfRequestToCStr("strLogName")
	apintMaxCount       = cfRequestToCInt("intMaxCount", 0)
	apintPageHoukou     = cfRequestToCInt("intPageHoukou", 0)
	apintRcdNum         = cfRequestToCInt("lngRcdNum",0)
	aplngEigyousho      = cfRequestToCLng("lngEigyousho", 0)
	apstrEigyousyoNm    = cfRequestToCStrWithBASP("strEigyoushoNm",objBASP)
	aplngKigyo          = cfRequestToCLng("lngKigyo", 0)
	apstrKigyoNm        = cfRequestToCStrWithBASP("strKigyoNm",objBASP)
	apstrTenpo          = cfRequestToCStr("intTenpo")	
	apstrTenpoNm        = cfRequestToCStrWithBASP("strTenpoNm",objBASP)
	apblnSettei_Nasi    = request("blnSettei_Nasi")
    apblnSettei_Zumi    = request("blnSettei_Zumi")
    apblnSettei_Eigyou  = request("blnSettei_Eigyou")
    apblnHyozi          = request("blnHyozi")
    apintMode           = cfRequestToCInt("intMode",0)
    apstrDateTime       = cfRequestToCStr("strTime")
    apstrSelectTenpo    = cfRequestToCStr("strSelectTenpo")
    apintSelectEigyousyoCd = cfRequestToCInt("intSelectEigyousyoCd",0)
    apstrSelectEigyousyoNm = cfRequestToCStrWithBASP("strSelectEigyousyoNm",objBASP)
    apWkFlg             = request("blnWkFlg")
    
	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' 値取得
	'--------------------------------------------------------	
	apstrSessionID = session.SessionID	
	apintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	
	If apstrSelectEigyousyoNm <> "" Then
	    apstrSelectEigyousyoNm = Mid(apstrSelectEigyousyoNm,InStr(apstrSelectEigyousyoNm, ")")+1)
	End If
	'-------------------------
    '表示条件の中身作成
    '-------------------------
    If apblnSettei_Nasi = "true" Then
	    apstrSettei = "未設定、"
	End If
    If apblnSettei_Zumi = "true" Then
	    apstrSettei = apstrSettei & "設定済（自営業所）、"
	End If	
	If apblnSettei_Eigyou = "true" Then
	    If apintLogonEigyoshoCd <> 0 Then 
    	    apstrSettei = apstrSettei & "設定済（他営業所）、"
    	Else
    	    apstrSettei = apstrSettei & "設定済、"
    	End If
	End If	
	apstrSettei = 	Left(apstrSettei,Len(apstrSettei)-1)
	
	If apblnHyozi = "true" Then
	    apstrTanni = "企業側で取引設定が完了している店舗のみ表示"
	Else
	    apstrTanni = "全て"
	End If
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
		
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If Not cfConnectDatabase Then
		Response.End
	End If	
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------	
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Call asCreateHtml_Meisai_Search()
	End Select


'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  版数　　　: 001
'*  機能概要　: 明細情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Sub asMeisai_Search_ajaxMain()
    
    '--------------------------------------------------------
	' ワーク登録・更新
	'--------------------------------------------------------
    Select Case apintMode
    Case 0: '通常検索        
        If Not afInsertWK() Then
		    Exit Sub
	    End If	    
	    apWkFlg = false
	    
	Case 1: '解除ボタン	   
        If Not afUpdateWK_Delete() Then
		    Exit Sub
	    End If
	    apWkFlg = true
	    
	Case 2: '反映ボタン
	    If Not afUpdateWK_Reflect() Then
		    Exit Sub
	    End If
	    apWkFlg = true
	    
	Case 3: 'クリアボタン
	    If Not afUpdateWK_Clear() Then
		    Exit Sub
	    End If
	    apWkFlg = true
	    
	Case Else : 'ページ切替
    
    End Select
    
    '--------------------------------------------------------
	' ワークより、営業所未設定のデータ件数を取得
	'--------------------------------------------------------
    If Not afSelectWK_None() Then
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' ワークより、解除データ件数を取得
	'--------------------------------------------------------
    If Not afSelectWK_Release() Then
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' ワークより、店舗営業所設定情報を取得
	'--------------------------------------------------------
    If Not afSelectWK_All() Then
		Exit Sub
	End If
End Sub

'************************************************************************
'*  関数名　　: Function afUpdateWK_Delete()
'*  版数　　　: 001
'*  機能概要　: 登録営業所を解除
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Function afUpdateWK_Delete()
    afUpdateWK_Delete = false
    Set xParameterList = New ParameterList
    
    '【UPDATE】
    xSql = "UPDATE [WM_店舗営業所設定] SET "
    xSql = xSql & " [更新後営業所CD] = '0' "
    xSql = xSql & ",[更新後営業所略称] = '' "
    xSql = xSql & ",[更新区分] = 2 "    ' 2:解除    
    
	'【WHERE】
	xSql = xSql & " WHERE "
	xSql = xSql & " [WM_店舗営業所設定].[SESSIONID] = ? "
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[作成日時] = ? "
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[企業CD] = ? "
	Call xParameterList.AddNumeric(aplngKigyo,8,0)	            '選択企業CD…Numeric(8,0)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[店舗CD] IN (" & apstrSelectTenpo & ")"		
	
	'----------------------------------------------
	' UPDATE実行
	'----------------------------------------------
	If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afUpdateWK_Delete(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afUpdateWK_Delete = True
End Function

'************************************************************************
'*  関数名　　: Function afUpdateWK_Reflect()
'*  版数　　　: 001
'*  機能概要　: 選択営業所を反映
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'*            : Rev 16.5.23 営業所CD=0のデータが登録されないよう修正 by 森川
'************************************************************************
Function afUpdateWK_Reflect()
    afUpdateWK_Reflect = false
    Set xParameterList = New ParameterList
    
    '【UPDATE】
    xSql = "UPDATE [WM_店舗営業所設定] SET "
    xSql = xSql & " [更新後営業所CD] = ? "
    Call xParameterList.AddNumeric(apintSelectEigyousyoCd,4,0)     '選択営業所CD：Numeric(4,0)
    
    xSql = xSql & ",[更新後営業所略称] = ? "
    Call xParameterList.AddVarchar(apstrSelectEigyousyoNm,30)      '選択営業所名称：Varchar(30)
    
    xSql = xSql & ",[更新区分] = Case When [営業所CD] IS NULL OR [営業所CD] = 0 Then 1 Else 3 END "    ' 1:新規　3:変更    
    
	'【WHERE】
	xSql = xSql & " WHERE "
	xSql = xSql & " [WM_店舗営業所設定].[SESSIONID] = ? "
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[作成日時] = ? "
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[企業CD] = ? "
	Call xParameterList.AddNumeric(aplngKigyo,8,0)	            '選択企業CD…Numeric(8,0)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[店舗CD] IN (" & apstrSelectTenpo & ")"	

    '営業所CD:0で「反映」しようとした場合にログを出力する（エラーとはしない）
    If apintSelectEigyousyoCd = 0 then
        Call csOutputSqlLog_Param(0,"営業所CD：0で設定しようとしています。(このデータは登録されません)", "afUpdateWK_Reflect(meisai_ajax_search.asp)",xSql, xParameterList, "Debug", apstrLogName, true)
    End If
	
	'----------------------------------------------
	' UPDATE実行
	'----------------------------------------------
	If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afUpdateWK_Reflect(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afUpdateWK_Reflect = True
End Function

'************************************************************************
'*  関数名　　: Function afUpdateWK_Clear()
'*  版数　　　: 001
'*  機能概要　: 登録営業所をクリア
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Function afUpdateWK_Clear()
    afUpdateWK_Clear = false
    Set xParameterList = New ParameterList
    
    '【UPDATE】
    xSql = "UPDATE [WM_店舗営業所設定] SET "
    xSql = xSql & " [更新後営業所CD] = '0' "
    xSql = xSql & ",[更新後営業所略称] = '' "
    xSql = xSql & ",[更新区分] = 0 "    ' 0:クリア    
    
	'【WHERE】
	xSql = xSql & " WHERE "
	xSql = xSql & " [WM_店舗営業所設定].[SESSIONID] = ? "
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[作成日時] = ? "
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[企業CD] = ? "
	Call xParameterList.AddNumeric(aplngKigyo,8,0)	            '選択企業CD…Numeric(8,0)
	
	xSql = xSql & " AND [WM_店舗営業所設定].[店舗CD] IN (" & apstrSelectTenpo & ")"		
	
	'----------------------------------------------
	' UPDATE実行
	'----------------------------------------------
	If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afUpdateWK_Clear(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afUpdateWK_Clear = True
End Function

'************************************************************************
'*  関数名　　: Function afInsertWK()
'*  版数　　　: 001
'*  機能概要　: 店舗営業所設定情報を「WM_店舗営業所先設定」に登録
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Function afInsertWK()
    afInsertWK = False
    apstrDateTime = cfSetDatetime()
    Set xParameterList = New ParameterList
    
    '【INSERT】
    xSql = "INSERT INTO [WM_店舗営業所設定] ( " 
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所略称]"
    xSql = xSql & ",[更新後営業所CD]"
    xSql = xSql & ",[更新後営業所略称]"
    xSql = xSql & ",[取引設定有無]"
    xSql = xSql & ",[未確定伝票有無]"    
    xSql = xSql & ",[更新区分] "
    xSql = xSql & ")"
    
    '【SELECT】
    xSql = xSql & " SELECT "
    xSql = xSql & " ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & ",[M_店舗].[企業CD]"
	xSql = xSql & ",[M_店舗].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & ",ISNULL([M_仕入先営業所設定].[営業所CD],0)"
	xSql = xSql & ",ISNULL([M_仕入先営業所].[営業所略称],'')"
	xSql = xSql & ",0"
	xSql = xSql & ",''"
	xSql = xSql & ",CASE WHEN [M_店舗仕入先選択].[仕入先CD] IS NULL Then 0 Else 1 END"
	xSql = xSql & ",CASE WHEN COUNT([S_入出荷予定伝票HF].[企業伝票番号]) < 1 Then 0 Else 1 END"	
	xSql = xSql & ",0"
    
    '【FROM】
    xSql = xSql & " FROM [M_店舗] "
    
    '【JOIN】
    xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] "
	xSql = xSql & " ON  [M_仕入先営業所設定].[企業CD] = [M_店舗].[企業CD] "
	xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD] "
	xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] "
	xSql = xSql & " ON  [M_仕入先営業所].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
	xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = [M_仕入先営業所設定].[営業所CD] "
	
    xSql = xSql & " LEFT JOIN [M_店舗仕入先選択] "
	xSql = xSql & " ON  [M_店舗仕入先選択].[企業CD] = [M_店舗].[企業CD] "
	xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = [M_店舗].[店舗CD] "
	xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	
	xSql = xSql & " LEFT JOIN [S_入出荷予定伝票HF] "
	xSql = xSql & " ON  [S_入出荷予定伝票HF].[企業CD] = [M_仕入先営業所設定].[企業CD] "
	xSql = xSql & " AND [S_入出荷予定伝票HF].[店舗CD] = [M_仕入先営業所設定].[店舗CD] "
	xSql = xSql & " AND [S_入出荷予定伝票HF].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
	xSql = xSql & " AND [S_入出荷予定伝票HF].[仕入先営業所CD] = [M_仕入先営業所設定].[営業所CD] "
	xSql = xSql & " AND [S_入出荷予定伝票HF].[出荷確定ﾌﾗｸﾞ] = 0 "
	
	'【WHERE】
	xSql = xSql & " WHERE "
	xSql = xSql & " [M_店舗].[企業CD] = ? "
	Call xParameterList.AddNumeric(aplngKigyo,8,0)	'選択企業CD…Numeric(8,0)
	
	'〓IF 店舗選択有り 〓
	If Left(apstrTenpo,1) <> "0" Then
	    xSql = xSql & " AND [M_店舗].[店舗CD] IN (" & apstrTenpo & ") "	
	End If
	
	'〓IF 営業所選択有り 〓
	If aplngEigyousho <> 0 Then
	    xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ? "
	    Call xParameterList.AddNumeric(aplngEigyousho,8,0)	'選択営業所CD…Numeric(8,0)	    
	End If
	
	xSql = xSql & " AND ( "	    
    '〓IF 設定状況が「未設定」〓
    If apblnSettei_Nasi = "true" Then
        xSql = xSql & " [M_仕入先営業所設定].[営業所CD] IS NULL "
        If apblnSettei_Zumi = "true"  OR apblnSettei_Eigyou = "true" Then
            xSql = xSql & " OR "
        End If
    End If
    
    '〓IF 設定状況が「設定済」〓
    If apblnSettei_Zumi = "true" Then
        xSql = xSql & " [M_仕入先営業所設定].[営業所CD] = ? "
        Call xParameterList.AddNumeric(apintLogonEigyoshoCd,8,0)	'ﾛｸﾞｲﾝ営業所CD…Numeric(8,0)
        If apblnSettei_Eigyou = "true" Then
            xSql = xSql & " OR "
        End If
    End If
    
    '〓IF 設定状況が「設定済み（他営業所）」〓
    If apblnSettei_Eigyou = "true" Then
        xSql = xSql & " [M_仕入先営業所設定].[営業所CD] <> ? "
        Call xParameterList.AddNumeric(apintLogonEigyoshoCd,8,0)	'ﾛｸﾞｲﾝ営業所CD…Numeric(8,0)
    End If
	xSql = xSql & " ) "
	
	'〓IF 取引設定がチェックオン 〓
    If apblnHyozi = "true" Then
        xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] IS NOT NULL "        
    End If	
	
	'【GROUP BY】
	xSql = xSql & " GROUP BY "
	xSql = xSql & " [M_店舗].[企業CD], "
	xSql = xSql & " [M_店舗].[店舗CD], "
	xSql = xSql & " [M_店舗].[店舗名称], "
	xSql = xSql & " [M_仕入先営業所設定].[営業所CD], "
	xSql = xSql & " [M_仕入先営業所].[営業所略称], "
	xSql = xSql & " [M_店舗仕入先選択].[仕入先CD] "	
	
	'----------------------------------------------
	' INSERT実行
	'----------------------------------------------
	If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afInsertWK(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afInsertWK = True
End Function


'************************************************************************
'*  関数名　　: Function afSelectWK_None()
'*  版数　　　: 001
'*  機能概要　: 営業所未設定のﾃﾞｰﾀ件数を取得
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Function afSelectWK_None()
    afSelectWK_None = False
    Set xParameterList = New ParameterList
    
    '【SELECT】
    xSql = "SELECT"
    xSql = xSql & " COUNT([店舗CD])"
    
    '【FROM】
    xSql = xSql & " FROM [WM_店舗営業所設定]"
 
	'【WHERE】
	xSql = xSql & " WHERE"
	xSql = xSql & " [SESSIONID] = ?" 
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
    xSql = xSql & " AND [取引設定有無] = 1 "
    xSql = xSql & " AND (( [更新区分]= 0 AND [営業所CD]= 0) "
    xSql = xSql & "    OR( [更新区分]= 2 )) "    
	
	'----------------------------------------------
	' SELECT実行
	'----------------------------------------------
	Select Case cfGetSearchData_Param(xSql, xParameterList, apNoneCnt, "afSelectWK_None(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	afSelectWK_None = True
End Function


'************************************************************************
'*  関数名　　: Function afSelectWK_Release()
'*  版数　　　: 001
'*  機能概要　: 解除ﾃﾞｰﾀ件数を取得
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Function afSelectWK_Release()
    afSelectWK_Release = False
    Set xParameterList = New ParameterList
    
    '【SELECT】
    xSql = "SELECT"
    xSql = xSql & " COUNT([店舗CD])"
    
    '【FROM】
    xSql = xSql & " FROM [WM_店舗営業所設定]"
 
	'【WHERE】
	xSql = xSql & " WHERE"
	xSql = xSql & " [SESSIONID] = ?" 
	Call xParameterList.AddVarchar(apstrSessionID,20)   'SESSONID：Varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrDateTime,19)    '作成日時…Varchar(19)		
    xSql = xSql & " AND [更新区分] = 2 "    '(解除)
	
	'----------------------------------------------
	' SELECT実行
	'----------------------------------------------
	Select Case cfGetSearchData_Param(xSql, xParameterList, apReleaseCnt, "afSelectWK_Release(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	afSelectWK_Release = True
End Function


'************************************************************************
'*  関数名　　: Function afSelectWK_All()
'*  版数　　　: 001
'*  機能概要　: 営業所設定情報の取得
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Function afSelectWK_All()
    afSelectWK_All = False
    Set xParameterList = New ParameterList
    
    '【SELECT】
    xSql = "SELECT"
    xSql = xSql & " [店舗CD],"
    xSql = xSql & " [店舗名称],"
    xSql = xSql & " [営業所CD],"
    xSql = xSql & " [営業所略称],"
    xSql = xSql & " [更新後営業所CD],"
    xSql = xSql & " [更新後営業所略称],"
    xSql = xSql & " [取引設定有無],"
    xSql = xSql & " [未確定伝票有無],"
    xSql = xSql & " [更新区分]"
    
    '【FROM】
    xSql = xSql & " FROM [WM_店舗営業所設定]"
 
	'【WHERE】
	xSql = xSql & " WHERE"
	xSql = xSql & " [SESSIONID] = ?" 
	Call xParameterList.AddVarchar(apstrSessionID,20)   'SESSONID：Varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrDateTime,19)    '作成日時…Varchar(19)		
    
    '【ORDER BY】
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [店舗CD]"    
	
	'----------------------------------------------
	' SELECT実行
	'----------------------------------------------
	
	If apintPageHoukou = 1 AND apintMode <> 4 Then
    	apintRcdNum = apintRcdNum - apintMaxCount
    End If
    
    If apintPageHoukou = 2 AND apintMode <> 4 Then
    	apintRcdNum = apintRcdNum + apintMaxCount
    End If
    
	'SQL実行	
    xintSearchResult = cfMkSearchTbl_Param(xSql, xParameterList, apintPageHoukou, apintMaxCount, apintRcdNum, apDateCnt, apDateTbl, "afSelectWK_All(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xintSearchResult
    Case SQL_NG
        Exit Function
	Case SQL_DATA_NONE
	    apintKensaku = P_CON_MEISAI_KENSAKU_NONE
	Case Else
		apintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	afSelectWK_All = True
End Function


'************************************************************************
'*  関数名　　: Sub asCreateHtml_Meisai_Search()
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.2.13 新規作成 by 原田
'************************************************************************
Sub asCreateHtml_Meisai_Search()
'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

Dim xPage				    '現在ページ
Dim xPageMax			    '総ページ数
Dim xblnNextBtn			    '次ページボタン制御用
Dim xblnBackBtn			    '前ページボタン制御用
Dim xstrSelected
Dim xColor                  'セル色（クラス）
Dim aparrDisplayCount(6)	'表示件数セレクト

	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100
	
    ' 現在ページ
    xPage = apintRcdNum/apintMaxCount + 1

    ' 総ページ数
    xPageMax = (apDateCnt + apintMaxCount - 1) \ apintMaxCount

    'ページ判定処理
    Select Case xintSearchResult
    case BUTTON_NONE
    '初回検索時,残りデータ無しの処理
	    xblnNextBtn="display:none;"
	    xblnBackBtn="display:none;"
    Case BUTTON_BACK
    '最後のページのときの処理
	    xblnNextBtn="display:none;"
	    xblnBackBtn=""
    Case BUTTON_BOTH
    '途中のページのときの処理
	    xblnNextBtn=""
	    xblnBackBtn=""
    Case BUTTON_NEXT
    '最初のページのときの処理
	    xblnNextBtn=""
	    xblnBackBtn="display:none;"
    End Select
%>
<!--検索条件部-->
<div class="divKensakuFrame" style="height:auto; width:800px">
<table width="100%">
    <colgroup>		
		<col width="80px">
		<col width="20px">
		<col width="300px">
		<col width="70px">
		<col width="20px">
		<col width="300px">
	</colgroup>
    <tr>
        <td>設定営業所</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=apstrEigyousyoNm%></td>
        <td></td>
        <td></td>
        <td></td>
    </tr>
    <tr>
        <td>企業名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=apstrKigyoNm%></td>
        <td>店舗名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=apstrTenpoNm%></td>
    </tr>
    <tr>
        <td>設定状況</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=apstrSettei%></td>
        <td>表示設定</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=apstrTanni%></td>
    </tr>    
</table>
</div>

<!--営業所セレクト使用-->
<%
    Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelectorM", apblnConst_DebugMode)
%>
 
<!--ステップ画像・コード検索部-->
<table width="800" style="margin-top:5px; margin-left:5px">
    <tr>
        <td>
            <img src="<%= P_CON_IMG_STEP %>" alt="ステップの説明" style="vertical-align: middle;">            
        </td>
        <td>            
            <div class="divKensakuFrame" style="border-color:blue; width:210">    
            [コード検索]&nbsp&nbsp&nbsp
            <input type="text" class="txtNum6" id="idEigyousyoCd" name="EigyousyoCdNm" maxlength="4" style="vertical-align: middle;">&nbsp&nbsp
            <img src="../../../Image/button/search.gif" class="img_button" name="imgKensaku" alt="コード検索" style="vertical-align: middle;">
            <br/>
            <select id="idEigyoshoSelectorM" name="selEigyoshoM" style="width:210" style="margin-top:5px" onchange="asChangeEigyousyoCd()">
	        </select>
	        <input type="hidden" id="idEigyoshoSelectorM_InitValue"         value="<%= cfIIf(apintMode = 0,apintLogonEigyoshoCd,apintSelectEigyousyoCd) %>">
	        <input type="hidden" id="idEigyoshoSelectorM_FlagNoSelect"      value="0">
	        <input type="hidden" id="idEigyoshoSelectorM_NoSelectLabelType" value="<%= G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>">
	        <input type="hidden" id="idEigyoshoSelectorM_ValueType"         value="<%=G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT %>">
            </div>
        </td>
    </tr>    
</table>

<!--ページ切替部-->
<div>
<table style="width:800px; margin-left:20px; margin-top:5px; margin-bottom:5px;">
    <colgroup>		
		<col width="60px">  <!--先頭へ-->
		<col width="60px">  <!--前へ-->
		<col width="250px"> <!--ページ切替-->
		<col width="60px">  <!--次へ-->
		<col width="60px">  <!--最終ページへ-->
		<col width="150px"> <!--件数切替-->	
		<col width="80px">  <!--全反映-->
		<col width="80px">  <!--全クリア-->
	</colgroup>
	<tr>
	    <!--先頭へ-->
		<td>
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPage" alt="先頭ページに戻る" style="<%= xblnBackBtn%>">
        </td>
        <!--前へ-->
		<td>	    
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV %>"  class="img_button" name="imgPrevPage"  alt="前ページに戻る"   style="<%= xblnBackBtn%>">
        </td>
        <!--ページ切替-->
		<td class="cell_center">            
            <select id="selPage" name="selPage" onchange="$('#hidChangeFlg').val('false'); asPageChange(this.value);">
            <% For xIdx = 1 To xPageMax
                xstrSelected = ""
                If xIdx = CLng(xPage) Then	
                    xstrSelected = "selected"
                End If %>			
                <option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
            <% Next %>   
            </select> / <%=xPageMax%>ページ&nbsp（<%=apDateCnt%>件）
		</td>
		<!--次へ-->
		<td>
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPage" alt="次ページに進む" style="<%=xblnNextBtn%>">
        </td>
        <!--最終ページへ-->
		<td>            
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPage" alt="最終ページに進む" style="<%=xblnNextBtn%>">
        </td>
        <!--件数切替-->
		<td class="cell_center ">            
            <select id="selKensu" name="selHyojiKensu" onchange="$('#hidChangeFlg').val('false'); asKensuChange();">
            <% For xIdx = 0 To Ubound(aparrDisplayCount)
                xstrSelected = ""
                If CLng(apintMaxCount) = CLng(aparrDisplayCount(xIdx)) Then
                    xstrSelected = "selected"
                End If %>
                <option value="<%=aparrDisplayCount(xIdx)%>" <%=xstrSelected%>><%=aparrDisplayCount(xIdx)%></option>
            <% Next %>
            </select>&nbsp;件表示
        </td>
        <!-- 全反映 -->
        <td>	        
			<img src="<%=G_CON_IMG_BTN_REFLECT_ALL%>" class="img_button" name="imgAllHanei" alt="全反映">
		</td>
		<!-- 全クリア -->
		<td>			
			<img src="<%=G_CON_IMG_BTN_CLEAR_ALL%>" class="img_button" name="imgAllClear" alt="全クリア">
		</td>
	</tr>
</table>
</div>


<!--明細部-->
<div id="idMeisai">
    <table class="tbl_radius tbl_shadow" style="width:auto">                
	    <colgroup>
		    <col width="auto" /><!--店舗CD-->
		    <col width="auto" /><!--店舗名-->
		    <col width="auto" /><!--現在紐付いている営業所-->	
		    <col width="auto" /><!--矢印-->
		    <col width="auto" /><!--更新後に紐付く営業所-->
		    <col width="auto" /><!--設定-->
	    </colgroup>

	    <!-- ヘッダ部 -->
	    <tr>
		    <td class="cell_header2 cell_center" nowrap>店舗コード</td>
		    <td class="cell_header2 cell_center" nowrap>店舗名</td>
		    <td class="cell_header2 cell_center" nowrap colspan="2">現在の紐付いている営業所</td>
		    <td nowrap></td>
		    <td class="cell_Blue cell_center" nowrap>更新後に紐付く営業所</td>
		    <td class="cell_Blue cell_center" nowrap>設定</td>
		</tr>		

	    <!-- データ部 -->
	    <% For xIdx = 0 To ubound(apDateTbl,2) %>
	    <!--色分け-->
        <% Select Case CInt(apDateTbl(P_CON_MEISAI_KOUSIN,xIdx))
           Case 1:  '新規
              xColor = "cell_Yellow"
           Case 2:  '解除
              xColor = "cell_Gray"
           Case 3:  '変更
              xColor = "cell_Coral"
           Case Else
              xColor = "cell_field"
           End Select
        %>
            <tr>
                <!--店舗コード-->
                <td class="<%= xColor %> cell_right" nowrap> 
                    <%= apDateTbl(P_CON_MEISAI_TENPO_CD,xIdx) %>
                </td>
                
                <!--店舗名-->
                <td class="<%= xColor %> cell_left" nowrap> 
                    <%= apDateTbl(P_CON_MEISAI_TENPO_NM,xIdx) %>
                </td>
                
                <!--現在紐付いている営業所-->
                <td class="<%= xColor %>" style="border-right-style:none;" nowrap>
                    <% If apDateTbl(P_CON_MEISAI_EIGYOUSYO_NM,xIdx) <> "" Then %>
                        <%= apDateTbl(P_CON_MEISAI_EIGYOUSYO_NM,xIdx) %>                        
                    <% End If %>
                </td>
                <td class="<%= xColor %>" style="border-left-style:none;" nowrap>
                    <% If apDateTbl(P_CON_MEISAI_EIGYOUSYO_NM,xIdx) <> "" AND apDateTbl(P_CON_MEISAI_EIGYOUSYO_NM_AFTER,xIdx) = "" AND CInt(apDateTbl(P_CON_MEISAI_KOUSIN,xIdx)) <> 2 Then %>
                        <img class="img_button img_right" name="imgBtnSubRemove" alt="解除" src="<%= G_CON_IMG_BTN_SUB_REMOVE %>" value="<%= xIdx %>" style="vertical-align: middle;" onclick="$('#hidChangeFlg').val('false'); asSetTenpoCd('<%=xIdx%>'); asMeisaiSearch(1);">
                    <% End If %>
                </td>
                
                <!--矢印-->
                <td nowrap>
                    &nbsp
                    <img src="<%=G_CON_IMG_ICON_ARROW_RIGHT%>" style="vertical-align: middle;">
                    &nbsp
                </td>
                
                <!--更新後に紐付く営業所-->
                <td class="<%= xColor %> cell_left" nowrap> 
                    <%= apDateTbl(P_CON_MEISAI_EIGYOUSYO_NM_AFTER,xIdx) %>
                    <% If CInt(apDateTbl(P_CON_MEISAI_KOUSIN,xIdx)) = 2 Then %>
                        未設定
                    <% End If %>
                </td>
                
                <!--設定-->
                <td class="<%= xColor %> cell_center" nowrap> 
                    <img class="img_button" id="imgHanei_<%=xIdx%>" name="imgHanei" alt="反映" src="<% = G_CON_IMG_BTN_SUB_MEISAI_HANEI %>" value="<%= xIdx %>" style="vertical-align: middle;" 
                    onclick="$('#hidChangeFlg').val('false'); asSetTenpoCd('<%=xIdx%>'); asMeisaiSearch(2);">                    
                    
                    <% If apDateTbl(P_CON_MEISAI_EIGYOUSYO_NM_AFTER,xIdx) <> "" OR CInt(apDateTbl(P_CON_MEISAI_KOUSIN,xIdx)) = 2 Then %>
                        <img class="img_button" id="imgClear_<%=xIdx%>" name="imgClear" alt="クリア" src="<%= G_CON_IMG_BTN_CLEAR_MEDIUM%>" value="<%= xIdx %>" style="vertical-align: middle;"
                        onclick="$('#hidChangeFlg').val('false'); asSetTenpoCd('<%=xIdx%>'); asMeisaiSearch(3);">
                    <% Else %>
                        <img id="imgClear_Dis_<%=xIdx%>" name="imgClear_Dis" alt="クリア" src="<%=G_CON_IMG_BTN_CLEAR_MEDIUM_OFF%>" style="vertical-align: middle;">
                    <% End If %>
                            
                    <!--行毎のhidden項目-->            
                    <input type="hidden" id="hidSelectTenpo_<%= xIdx %>" value="<%=apDateTbl(P_CON_MEISAI_TENPO_CD,xIdx)%>">    <!--店舗CD -->
                    <input type="hidden" id="hidEigyousyo_<%= xIdx %>" value="<%=apDateTbl(P_CON_MEISAI_EIGYOUSYO_CD,xIdx)%>">  <!--紐付いている営業所CD-->
                    <input type="hidden" id="hidMikakutei_<%= xIdx %>" value="<%=apDateTbl(P_CON_MEISAI_MIKAKUTEI,xIdx)%>">     <!--未確定伝票番号 -->
                </td>                    
            </tr>
        <% Next %>
    </table>
    
    <% 'ページ切替用hidden項目 %>
    <input type="hidden" id="hidRcdNum"  name="hidRcdNum"  value="<%=apintRcdNum%>">            <!--検索開始位置（Ajax受け渡し) -->
    <input type="hidden" id="hidMaxPage" name="hidMaxPage" value="<%=xPageMax%>">               <!--最大ページ数-->
    <input type="hidden" id="hidViewRcd" name="hidViewRcd" value="<%=ubound(apDateTbl,2)+1%>">  <!--表示件数-->
    <input type="hidden" id="hidTime"    name="hidTime"    value="<%=apstrDateTime%>">          <!--作成日時-->
    
    <% '更新時に必要な項目 %>
    <!--未設定⇒-->
    <input type="hidden" id="hidNoneCnt"    name="hidNoneCnt"    value="<%=apNoneCnt%>">        <!--未設定データ件数-->
    <!--解除⇒-->
    <input type="hidden" id="hidReleaseCnt" name="hidReleaseCnt" value="<%=apReleaseCnt%>">     <!--解除データ件数-->
    
    <% '再検索に必要な項目 %>
    <input type="hidden" id="hidWkFlg" name="hidWkFlg" value="<%=apWkFlg%>"> <!--ワーク変更フラグ-->
</div>

<!--色説明-->
<div  class="divKensakuFrame" style="width:530px;">
    <table>
        <td class="cell_Yellow" nowrap>
            &nbsp&nbsp&nbsp&nbsp
        </td>
        <td>
            &nbsp新規に営業所を設定&nbsp&nbsp
        </td>
        <td class="cell_Gray" nowrap>
            &nbsp&nbsp&nbsp&nbsp
        </td>
        <td>
            &nbsp設定済の営業所を解除&nbsp&nbsp
        </td>
        <td class="cell_Coral" nowrap>
            &nbsp&nbsp&nbsp&nbsp
        </td>
        <td>
            &nbsp設定済の営業所を変更&nbsp&nbsp
        </td>
    </table>
</div>
<%
End Sub
%>
