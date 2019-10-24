<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/default_html.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tnf000/changeDenpyo_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : changeDenpyo_layer_ajax_insert.asp
'*  機能概要    : 伝票番号・納品日変更レイヤーの登録(ajax)処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言

	Dim apstrBeforeNouhinbi
	Dim apstrBeforeDenpyoNumber
	Dim apstrDenpyoNumber
    Dim aplngShiiresakiCd
    Dim apintSameDenpyoDataFlg             '伝票データ重複フラグ
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apintDisplayCount           = apRequestDataMap.GetInt("intMeisaiDisplayCount",10)
	aplngKigyo		            = apRequestDataMap.GetLng("lngNouhinsakiKigyoCd", 0)
	apintTenpo		            = apRequestDataMap.GetInt("intNouhinsakiTenpoCd",0)
	apstrNouhinsakiName			= apRequestDataMap.GetStr("strNouhinsakiName")
	aplngShiiresakiCd   		= apRequestDataMap.GetLng("lngShiiresakiCd",0)
	apstrShiiresakiName         = apRequestDataMap.GetStr("strShiiresakiName")
    apstrBeforeNouhinbi         = apRequestDataMap.GetStr("strNouhinbi")
	apstrBeforeDenpyoNumber     = apRequestDataMap.GetStr("strDenpyoNumber")	
	apdateNouhinbi              = apRequestDataMap.GetStr("strNewNouhinbi")
	apstrDenpyoNumber           = apRequestDataMap.GetStr("strNewDenpyoNumber")
	apstrChokkinHacchuShimeTime = apRequestDataMap.GetStr("strChokkinHacchuShimeTime")
	apstrChokkinHacchuShimeDate = apRequestDataMap.GetStr("strChokkinHacchuShimeDate")
	apstrChokkinHacchuShimeWeek = apRequestDataMap.GetStr("strChokkinHacchuShimeWeek")
	apstrNouhinbiWeek		    = Left(WeekDayName(Weekday(apdateNouhinbi)), 2)	
	apintResultCode             = G_CON_RESULT_CODE_NG
	apintNouhinbiKubun          = P_CON_NOUHINBI_KUBUN_SHITEIBI
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_ChangeDenpyo_Layer()
	
	
Sub asMain_ChangeDenpyo_Layer()
'************************************************************************
'*  関数名      : Sub asMain_ChangeDenpyo_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
	'--------------------------------------------------------
	'発注元伝票番号の必須チェック
	'--------------------------------------------------------
	If apstrDenpyoNumber = "" Then	
		Call asChkInput_DenpyoNumber()
	End If
	'--------------------------------------------------------
	' 指定納品日が納品可能かチェック
	'--------------------------------------------------------
	'１．仕入先別ワーク登録
	If Not afInsertShiiresakiWork_Siteibi(aplngShiiresakiCd) Then
		Call asCreateJSON_ChangeDenpyo(9)
	End If	
	'２．直近納品日計算
	'・締区分を指定日納品不可に更新
	If Not afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled() Then
		Call asCreateJSON_ChangeDenpyo(9)
	End If
	'・締区分を締済に更新
	If Not afUpdateShiiresakiWork_ShimeKubun_Shimesumi() Then
		Call asCreateJSON_ChangeDenpyo(9)
	End If
	'・直近の発注可能日を算出する更新処理
	If Not afUpdateShiiresakiWork_Hacchubi() Then
		Call asCreateJSON_ChangeDenpyo(9)	
	End If
	'・直近の納品可能日を算出する更新処理
	If Not afUpdateShiiresakiWork_ShimeKubun() Then
		Call asCreateJSON_ChangeDenpyo(9)
	End If	
	'・指定納品日が納品可能かチェック
	Call asChkNouhinbiUpdatable()
	
    '--------------------------------------------------------
    ' 変更後の発注元伝票番号・納品日と同じデータが存在するかチェック
    '--------------------------------------------------------
    apintSameDenpyoDataFlg = afChkExists_SameDenpyoData()
	
    '--------------------------------------------------------
    ' 発注データの更新
    '--------------------------------------------------------
    If Not afUpdateDenpyoData() Then
        Call asCreateJSON_ChangeDenpyo(9)
    End If		
	
	If apintSameDenpyoDataFlg = True Then
	    Call asCreateJSON_ChangeDenpyo(2)
	Else
	    Call asCreateJSON_ChangeDenpyo(1)    
	End If    
End Sub

Sub asChkNouhinbiUpdatable()
'************************************************************************
'*  関数名      : Sub asChkNouhinbiUpdatable()
'*  機能概要    : 指定納品日が納品可能かチェック
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	Set xParameterList = New ParameterList   
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " [WTN_発注代行入力_締情報].[締区分]"
	xSql = xSql & " FROM WTN_発注代行入力_締情報"
	xSql = xSql & " WHERE "
	xSql = xSql & " [WTN_発注代行入力_締情報].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)        
    Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			    '発注先仕入先CD:Numeric(8, 0)
    
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afChkNouhinbiUpdate(changeDenpyo_layer_insert.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Call asCreateJSON_ChangeDenpyo(9)
	Case SQL_DATA_NONE
		Call asCreateJSON_ChangeDenpyo(4)
	Case Else
		'SQL_SUCCESS
		If IsNull(xTemp) Then
		    Set xParameterList = Nothing
		ElseIf CInt(xTemp) = P_CON_SHIME_KUBUN_DISABLED Or CInt(xTemp) = P_CON_SHIME_KUBUN_TRUE Then
		    Call asCreateJSON_ChangeDenpyo(4)
		End If
	End Select
	Set xParameterList = Nothing
End Sub

Sub asChkInput_DenpyoNumber()
'************************************************************************
'*  関数名      : Sub asChkInput_DenpyoNumber()
'*  機能概要    : 発注元伝票番号が必須かどうかをチェック
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	Set xParameterList = New ParameterList   
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " M_自社管理情報_仕入先ﾕｰｻﾞ_店舗.仕入先CD"
	xSql = xSql & " FROM M_自社管理情報_仕入先ﾕｰｻﾞ_店舗"
	xSql = xSql & " WHERE 仕入先CD = ?"
	xSql = xSql & " AND 企業CD = ?"
	xSql = xSql & " AND 店舗CD = ?"
	xSql = xSql & " AND 発注元伝票番号必須フラグ = 1"
        
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)			    '納品先企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'店舗CD:Numeric(4, 0)	    
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetNouhinsakiName_ChangeDenpyoLayer(changeDenpyo_layer_insert.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Call asCreateJSON_ChangeDenpyo(9)
	Case SQL_DATA_NONE	
	Case Else
		'伝票番号必須のため、処理を終了	
		Call asCreateJSON_ChangeDenpyo(3)
	End Select
	Set xParameterList = Nothing
        
End Sub

Function afChkExists_SameDenpyoData()
'************************************************************************
'*  関数名      : Function afChkExists_SameDenpyoData()
'*  機能概要    : 変更後の発注元伝票番号・納品日と同じデータが存在するかチェック
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afChkExists_SameDenpyoData = False
	
	Set xParameterList = New ParameterList   
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 仕入先発注ID"
	xSql = xSql & " FROM N_発注F"
	xSql = xSql & " WHERE 発注元仕入先CD = ?"
	xSql = xSql & " AND 発注元営業所CD = ?"
	xSql = xSql & " AND 納品先企業CD = ?"
	xSql = xSql & " AND 納品先店舗CD = ?"
	xSql = xSql & " AND 発注先仕入先CD = ?"
	xSql = xSql & " AND 発注元受信伝票番号 = ?"
	xSql = xSql & " AND 納品日 = ?"

	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'発注元仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)			    '発注元営業所CD:Numeric(3, 0)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)			            '納品先企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpo, 4, 0)			            '納品先店舗CD:Numeric(4, 0)	    
    Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)	    			'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrDenpyoNumber, 18)	    			'発注元伝票番号:Varchar(18)
    Call xParameterList.AddVarchar(apdateNouhinbi, 10)	    			    '納品日:Varchar(10)

	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetNouhinsakiName_ChangeDenpyoLayer(changeDenpyo_layer_insert.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Call asCreateJSON_ChangeDenpyo(9)
	Case SQL_DATA_NONE
    	afChkExists_SameDenpyoData = False
	Case Else
	    afChkExists_SameDenpyoData = True
	End Select

	Set xParameterList = Nothing

End Function

Function afUpdateDenpyoData()
'************************************************************************
'*  関数名      : Function afUpdateDenpyoData()
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
    afUpdateDenpyoData = False

	'▼▼▼トランザクション開始▼▼▼	
	objConn.BeginTrans

    If Not afUpdateHacchuData() Then
        objConn.RollbackTrans
        Exit Function
    End If
    
    If Not afUpdateHacchuBikouData() Then
        objConn.RollbackTrans
        Exit Function
    End If
    
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
	
    afUpdateDenpyoData = True
    
End Function

Function afUpdateHacchuData()
'************************************************************************
'*  関数名      : Function afUpdateHacchuData()
'*  機能概要    : 発注データ更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
    afUpdateHacchuData = False	
    
	Set xParameterList = New ParameterList 
	xSql = ""
	xSql = xSql & " UPDATE N_発注F"
	xSql = xSql & " SET 発注元受信伝票番号 = '" & apstrDenpyoNumber & "'"
	xSql = xSql & " , 納品日 = '" & apdateNouhinbi & "'"
	xSql = xSql & " ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & " ,更新日付 = '" & cfSetDateTime() & "'"	
	xSql = xSql & " WHERE 発注元仕入先CD = ?"
	xSql = xSql & " AND 納品先企業CD = ?"
	xSql = xSql & " AND 納品先店舗CD = ?"
	xSql = xSql & " AND 発注先仕入先CD = ?"	
	xSql = xSql & " AND 発注元受信伝票番号 = ?"
	xSql = xSql & " AND 納品日 = ?"
	xSql = xSql & " AND 締フラグ = 0"
	xSql = xSql & " AND 直倉区分 = 1"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'発注元仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)			            '納品先企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpo, 4, 0)			            '納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)     			'発注先仕入先CD:Numeric(8, 0)	    
    Call xParameterList.AddVarchar(apstrBeforeDenpyoNumber, 18)				'発注元伝票番号:Varchar(18)
    Call xParameterList.AddVarchar(apstrBeforeNouhinbi, 10)	    			'納品日:Varchar(10)	
	
	If Not cfExecSql_Param(xSql, xParameterList, xTemp, "afUpdateHacchuData(changeDenpyo_layer_insert.asp.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
		        
    afUpdateHacchuData = True
End Function

Function afUpdateHacchuBikouData()
'************************************************************************
'*  関数名      : Function afUpdateHacchuBikouData()
'*  機能概要    : 発注備考データ更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
    afUpdateHacchuBikouData = False
    
    Set xParameterList = New ParameterList 
	xSql = ""
	xSql = xSql & " UPDATE N_発注備考F"
	xSql = xSql & " SET 発注元受信伝票番号 = '" & apstrDenpyoNumber & "'"
	xSql = xSql & " , 納品日 = '" & apdateNouhinbi & "'"
	xSql = xSql & " ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & " ,更新日付 = '" & cfSetDateTime() & "'"
	xSql = xSql & " WHERE 発注元仕入先CD = ?"
	xSql = xSql & " AND 納品先企業CD = ?"
	xSql = xSql & " AND 納品先店舗CD = ?"
	xSql = xSql & " AND 発注先仕入先CD = ?"	
	xSql = xSql & " AND 発注元受信伝票番号 = ?"
	xSql = xSql & " AND 納品日 = ?"
	xSql = xSql & " AND 締フラグ = 0"

	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'発注元仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)			            '納品先企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpo, 4, 0)			            '納品先店舗CD:Numeric(4, 0)	  
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)     			'発注先仕入先CD:Numeric(8, 0)	  
    Call xParameterList.AddVarchar(apstrBeforeDenpyoNumber, 18)				'発注元伝票番号:Varchar(18)
    Call xParameterList.AddVarchar(apstrBeforeNouhinbi, 10)	    			'納品日:Varchar(10)	
        
	If Not cfExecSql_Param(xSql, xParameterList, xTemp, "afUpdateHacchuData(changeDenpyo_layer_insert.asp.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	    
    afUpdateHacchuBikouData = True
End Function

Sub asCreateJSON_ChangeDenpyo(ByVal vTourokuMode)
'************************************************************************
'*  関数名      : Sub asCreateJSON_ChangeDenpyo()
'*  機能概要    : 結果JSON返却処理
'*  引数        : TourokuMode:1,2,3,4,9
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
	Dim xMessage
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	Select Case vTourokuMode
	Case 1
	    xMessage = "登録を完了しました。"
	    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	Case 2
		xMessage = "登録を完了しました。</br>発注元伝票番号・納品日が変更後のものと同じ発注データが既に存在していました。"
		apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	Case 3
		xMessage = "登録できませんでした。<br>選択した納品先は『発注元伝票番号』の入力が必須です"
   	Case 4
    	xMessage = "登録できませんでした。<br>指定日は納品できません。"
	Case 9
	    xMessage = MSG_ERR001
	End Select
%>

<%

	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
%>
<% = xMessage %>
<input type="hidden" id="hidintResultCode"          value = "<%= apintResultCode%>" />
<input type="hidden" id="intMeisaiDisplayCount"     value = "<%= apintDisplayCount%>" />
<input type="hidden" id="hidlngNouhinsakiKigyoCd"   value = "<%= aplngKigyo%>" />
<input type="hidden" id="hidintNouhinsakiTenpoCd"   value = "<%= apintTenpo%>" />
<input type="hidden" id="hidstrNouhinsakiName"      value = "<%= apstrNouhinsakiName%>" />
<input type="hidden" id="hidlngShiiresakiCd"        value = "<%= aplngShiiresakiCd%>" />
<input type="hidden" id="hidstrShiiresakiName"      value = "<%= apstrShiiresakiName%>" />
<input type="hidden" id="strChokkinHacchuShimeTime" value = "<%= apstrChokkinHacchuShimeTime%>" />
<input type="hidden" id="strChokkinHacchuShimeDate" value = "<%= apstrChokkinHacchuShimeDate%>" />
<input type="hidden" id="strChokkinHacchuShimeWeek" value = "<%= apstrChokkinHacchuShimeWeek%>" />
<input type="hidden" id="strDenpyoNumber"           value = "<%= apstrDenpyoNumber%>" />
<input type="hidden" id="dateNouhinbi"              value = "<%= apdateNouhinbi%>" />
<input type="hidden" id="strBeforeDenpyoNumber"     value = "<%= apstrBeforeDenpyoNumber%>" />
<input type="hidden" id="dateBeforeNouhinbi"        value = "<%= apstrBeforeNouhinbi%>" />
<%

    Response.End
End Sub
%>
