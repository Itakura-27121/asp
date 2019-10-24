<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf070/const.asp"-->
<!--#INCLUDE FILE="../tnf070/denpyo_vbs.asp"-->
<!--#INCLUDE FILE="../tnf070/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : denpyo_ajax_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	'■変数宣言
	Dim xstrNouhinsakiName
	Dim xstrHacchusakiName
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	'xTimer1 = CDbl(Timer())
	Set apRequestDataMap = New RequestDataMap
	'xTimer2 = CDbl(Timer())
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apintDefault_ShoriMode      = apRequestDataMap.GetInt("intShoriMode", P_CON_SHORI_MODE_SHINKI)
	apstrDenpyoNumber			= apRequestDataMap.GetStr("strDenpyoNumber")
	apintDenpyoKubun            = apRequestDataMap.GetInt("intDenpyoKubun", P_CON_DENPYOU_KUBUN_NORMAL)
	apstrDefaultDenpyoNumber    = apRequestDataMap.GetStr("strDefaultDenpyoNumber")
	aplngKigyoCd				= apRequestDataMap.GetLng("lngShiiresakiHacchuKigyo", 0)
	apintTenpoCd                = apRequestDataMap.GetLng("lngShiiresakiHacchuTenpo", 0)
    aplngShiiresakiCd           = apRequestDataMap.GetStr("lngHacchuSakiShiiresaki")
    apintEigyoshoCd             = apRequestDataMap.GetInt("intEigyoshoCd", 0)
	aplngHacchumotoShiiresakiCd = apRequestDataMap.GetLng("lngHacchuMotoShiiresaki", 0)
    apstrShokuzaiCd             = apRequestDataMap.GetStr("strInputShokuzaiCd")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apblnMeisaiDeleteFlg        = (apRequestDataMap.GetInt("intMeisaiClearFlg", 0) = 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	'Call csOutputLogDebug("(denpyo_ajax_meisai.asp)", err.Description & ":リクエストパラメータ処理秒数=" & (xTimer2 - xTimer1), True)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL  
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_MeisaiSearch(xstrNouhinsakiName, xstrHacchusakiName)
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	
	If apblnMeisaiDeleteFlg Then
	    '--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Sub
		End If
	End If
	
	Select Case apstrSourceId
	Case "imgAddMeisai_CodeExist", "imgCmdUpdate"
	    '--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
		
		If apstrSourceId = "imgAddMeisai_CodeExist" Then
		    '--------------------------------------------------------
		    ' 納品先・発注先表示名称の取得
		    '--------------------------------------------------------
		    If Not afGetNouhinsaki_HacchusakiLbl() Then
		        Exit Sub
		    End If
		End If
	
	Case "imgAddMeisai_CodeNone"
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
		
		
		'--------------------------------------------------------
		' 明細行を一行追加
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiNewRecord() Then
			Exit Sub
		End If
		
	Case "ShokuzaiSearchAreaOpener_TN"
	    '--------------------------------------------------------
		' 明細行を一行追加
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiNewRecord() Then
			Exit Sub
		End If
	
	Case "imgDeleteMeisai"
	    '--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 対象行の削除
		'--------------------------------------------------------
		If Not afDeleteWork_TargetRecord() Then
		    Exit Sub
		End If
		
	
	Case Else   '『上へ』『下へ』ボタン
	    '--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 行番号の調整
		'--------------------------------------------------------
		If Not afUpdateWork_RowNumber(apstrSourceId) Then
		    Exit Sub
		End If
		
	End Select
	
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	
End Sub





Function afInsertWork_MeisaiNewRecord()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiNewRecord
'*  機能概要    : 伝票に新規行を追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiNewRecord = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注伝票入力] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[INDEX]"
	xSql = xSql & ",[行番号]"
	If apstrShokuzaiCd <> "" Then
	    xSql = xSql & ",[仕入先食材CD]"
	    xSql = xSql & ",[企業食材CD]"
	    xSql = xSql & ",[食材名]"
	    xSql = xSql & ",[規格]"
	    xSql = xSql & ",[入数]"
	    xSql = xSql & ",[ケース単位名]"
	    xSql = xSql & ",[バラ単位名]"
	End If
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & " , IsNull("
    xSql = xSql & "     ("
    xSql = xSql & "       SELECT"
    xSql = xSql & "         Max([WTN_発注伝票入力].[INDEX]) + 1"
    xSql = xSql & "       FROM  [WTN_発注伝票入力] WITH (NOLOCK)"
    xSql = xSql & "       WHERE"
    xSql = xSql & "         [WTN_発注伝票入力].[SESSIONID] = ?"
    xSql = xSql & "         AND [WTN_発注伝票入力].[作成日時] = ?"
    xSql = xSql & "     )"
    xSql = xSql & "     , 1) AS [INDEX]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & " , IsNull("
    xSql = xSql & "     ("
    xSql = xSql & "       SELECT"
    xSql = xSql & "         Max([WTN_発注伝票入力].[行番号]) + 1"
    xSql = xSql & "       FROM"
    xSql = xSql & "         [WTN_発注伝票入力] WITH (NOLOCK)"
    xSql = xSql & "       WHERE"
    xSql = xSql & "         [WTN_発注伝票入力].[SESSIONID] = ?"
    xSql = xSql & "         AND [WTN_発注伝票入力].[作成日時] = ?"
    xSql = xSql & "     )"
    xSql = xSql & "     , 1) AS 行番号"
    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	If apstrShokuzaiCd <> "" Then
	    xSql = xSql & ",[M_業者食材].[仕入先食材CD]"
	    xSql = xSql & ",[M_仕入先発注_ｵｰﾀﾞｰﾌﾞｯｸ].[企業食材CD]"
	    xSql = xSql & ",[M_業者食材].[食材名]"
	    xSql = xSql & ",[M_業者食材].[規格]"
	    xSql = xSql & ",[M_業者食材].[入数]"
	    xSql = xSql & ", TEMP_ケース単位.[単位名称]"
	    xSql = xSql & ", TEMP_バラ単位.[単位名称]"
	End If
	If apstrShokuzaiCd <> "" Then
	    xSql = xSql & " FROM [M_業者食材] WITH (NOLOCK)"
	    '---M_仕入先発注_オーダーブック
	    xSql = xSql & " LEFT JOIN [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_仕入先発注_オーダーブック].[仕入先CD] = [M_業者食材].[仕入先CD]"
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		            '企業CD, numeric(8, 0)
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	    
	    '---M_単位【TEMP_ケース単位】
	    xSql = xSql & " LEFT JOIN [M_単位] AS TEMP_ケース単位 WITH(NOLOCK)"
	    xSql = xSql & " ON TEMP_ケース単位.[単位CD] = [M_業者食材].[ケース発注単位CD]"
	    '---M_単位【TEMP_バラ単位】
	    xSql = xSql & " LEFT JOIN [M_単位] AS TEMP_バラ単位 WITH(NOLOCK)"
	    xSql = xSql & " ON TEMP_バラ単位.[単位CD] = [M_業者食材].[バラ発注単位CD]"
	    
	    xSql = xSql & " WHERE [M_業者食材].[仕入先CD] = ?"
	    xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    Call xParameterList.AddVarchar(apstrShokuzaiCd, 20)	                '仕入先食材CD, varchar(20)
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiNewRecord(denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiNewRecord = True
	
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(denpyo_ajax_meisai.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
	Dim xintIndex
	Dim xintRowNumber
	Dim xintEditableKubun
	Dim xstrKigyoShokuzaiCd
	Dim xstrShokuzaiName
	Dim xstrKikaku
	Dim xcurIrisu
	Dim xcurAmount
	Dim xintTannikubun
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False
	
	xintIndex               = apRequestDataMap.GetInt("intIndex_" & vIdx, 0)
	xintRowNumber           = apRequestDataMap.GetInt("intRowNumber_" & vIdx, 0)
	xintEditableKubun	    = apRequestDataMap.GetInt("intEditableKubun_" & vIdx, 0)
	
	Select Case xintEditableKubun
	Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE
	    '**新規行・食材コード無し**
	    xstrKigyoShokuzaiCd		= apRequestDataMap.GetStr("strKigyoShokuzaiCd_" & vIdx)
	    xstrShokuzaiName		= apRequestDataMap.GetStr("strShokuzaiName_" & vIdx)
	    xstrKikaku		        = apRequestDataMap.GetStr("strKikaku_" & vIdx)
	    xcurIrisu		        = apRequestDataMap.GetCur("curIrisu_" & vIdx, null)
	    xcurAmount		        = apRequestDataMap.GetCur("curAmount_" & vIdx, null)
	    xintTannikubun          = apRequestDataMap.GetInt("intTanniKubun_" & vIdx,0)
	Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST, _
	     P_CON_EDITABLE_KUBUN_TEISEI
	    '**新規行・食材コード有**
	    '**訂正モード**
	    xcurAmount		        = apRequestDataMap.GetCur("curAmount_" & vIdx, null)
	    xintTannikubun          = apRequestDataMap.GetInt("intTanniKubun_" & vIdx,0)
	Case P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE
	    '**更新行・食材コード無し**
	    xstrKigyoShokuzaiCd		= apRequestDataMap.GetStr("strKigyoShokuzaiCd_" & vIdx)
	    xstrShokuzaiName		= apRequestDataMap.GetStr("strShokuzaiName_" & vIdx)
	    xstrKikaku		        = apRequestDataMap.GetStr("strKikaku_" & vIdx)
	    xcurIrisu		        = apRequestDataMap.GetCur("curIrisu_" & vIdx, null)
	    xcurAmount		        = apRequestDataMap.GetCur("curAmount_" & vIdx, null)
	Case P_CON_EDITABLE_KUBUN_REGISTERED_CODE_EXIST
	   '**更新行・食材コード有**
	    xcurAmount		        = apRequestDataMap.GetCur("curAmount_" & vIdx, null)
	Case P_CON_EDITABLE_KUBUN_HENPIN
	   '**返品モード**
	    xcurAmount		        = apRequestDataMap.GetCur("curAmount_" & vIdx, null)
	    xintTannikubun          = apRequestDataMap.GetInt("intTanniKubun_" & vIdx,0)
	End Select
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注伝票入力] SET"
	Select Case xintEditableKubun
	Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE
	    '**新規行・食材コード無し**
	    xSql = xSql & " [WTN_発注伝票入力].[企業食材CD] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[食材名] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[規格] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[入数] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[数量] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[単位区分] = ?"
	    Call xParameterList.AddVarchar(xstrKigyoShokuzaiCd, 20)		'企業食材CD, varchar(20)
	    Call xParameterList.AddVarchar(xstrShokuzaiName, 50)		'食材名称, varchar(50)
	    Call xParameterList.AddVarchar(xstrKikaku, 20)		        '規格, varchar(20)
	    Call xParameterList.AddNumeric(xcurIrisu, 4, 0)		        '入数, numeric(4, 0)
	    Call xParameterList.AddNumeric(xcurAmount, 5, 0)		    '数量, numeric(5, 0)
	    Call xParameterList.AddNumeric(xintTannikubun, 1, 0)		'単位区分, numeric(1, 0)
	Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST, _
	     P_CON_EDITABLE_KUBUN_TEISEI
	    '**新規行・食材コード有**
	    '**訂正モード**
	    xSql = xSql & " [WTN_発注伝票入力].[数量] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[単位区分] = ?"
	    Call xParameterList.AddNumeric(xcurAmount, 5, 0)		    '数量, numeric(5, 0)
	    Call xParameterList.AddNumeric(xintTannikubun, 1, 0)		'単位区分, numeric(1, 0)
	Case P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE
	    '**更新行・食材コード無し**
	    xSql = xSql & " [WTN_発注伝票入力].[企業食材CD] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[食材名] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[規格] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[入数] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[数量] = ?"
	    Call xParameterList.AddVarchar(xstrKigyoShokuzaiCd, 20)		'企業食材CD, varchar(20)
	    Call xParameterList.AddVarchar(xstrShokuzaiName, 50)		'食材名称, varchar(50)
	    Call xParameterList.AddVarchar(xstrKikaku, 20)		        '規格, varchar(20)
	    Call xParameterList.AddNumeric(xcurIrisu, 4, 0)		        '入数, numeric(4, 0)
	    Call xParameterList.AddNumeric(xcurAmount, 5, 0)		    '数量, numeric(5, 0)
	Case P_CON_EDITABLE_KUBUN_REGISTERED_CODE_EXIST
	    '**更新行・食材コード有**
	    xSql = xSql & " [WTN_発注伝票入力].[数量] = ?"
	    Call xParameterList.AddNumeric(xcurAmount, 5, 0)		    '数量, numeric(5, 0)
	Case P_CON_EDITABLE_KUBUN_HENPIN
		'**返品モード**
	    xSql = xSql & " [WTN_発注伝票入力].[数量] = ?"
	    xSql = xSql & ",[WTN_発注伝票入力].[単位区分] = ?"
	    Call xParameterList.AddNumeric(xcurAmount, 5, 0)		    '数量, numeric(5, 0)
	    Call xParameterList.AddNumeric(xintTannikubun, 1, 0)		'単位区分, numeric(1, 0)
	End Select
	
	xSql = xSql & " WHERE [WTN_発注伝票入力].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票入力].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票入力].[INDEX] = ?"
	Call xParameterList.AddNumeric(xintIndex, 4, 0)		        'INDEX, numeric(4, 0)
	xSql = xSql & " AND [WTN_発注伝票入力].[行番号] = ?"
	Call xParameterList.AddNumeric(xintRowNumber, 3, 0)		            '行番号, numeric(3, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function

Function afDeleteWork_TargetRecord()
'************************************************************************
'*  関数名      : Function afDeleteWork_TargetRecord
'*  機能概要    : ワークテーブルの対象行削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xintRowNumber
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_TargetRecord = False
	
	xintRowNumber           = apRequestDataMap.GetInt("intTargetRecord", 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_発注伝票入力] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	Call xParameterList.AddNumeric(xintRowNumber, 3, 0)		    '行番号, numeric(3, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_TargetRecord(denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'行番号の調整
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注伝票入力] SET"
	xSql = xSql & " [行番号] = [行番号] - 1"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] >= ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	Call xParameterList.AddNumeric(xintRowNumber, 3, 0)		    '行番号, numeric(3, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_TargetRecord(denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afDeleteWork_TargetRecord = True
	
End Function

Function afUpdateWork_RowNumber(ByVal vstrSourceId)
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 明細操作処理に応じて行番号を更新
'*  引数        : ByVal vstrSourceId : 起動元ボタン
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xintRowNumber       '対象行
	Dim xintRowNumber_sub   '入れ替え行
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	xintRowNumber           = apRequestDataMap.GetInt("intTargetRecord", 0)
	
	Set xParameterList = New ParameterList
	
	Select Case vstrSourceId
	
	    
	Case "Record_Up"
	    '**上へボタン押下時**
	    xintRowNumber_sub = xintRowNumber - 1
	    
	    xSql = ""
	    xSql = xSql & "UPDATE [WTN_発注伝票入力] SET"
	    xSql = xSql & " [行番号] = CASE WHEN [行番号] = ?"
	    Call xParameterList.AddNumeric(xintRowNumber, 3, 0)		    '行番号, numeric(3, 0)
	    xSql = xSql & "                 THEN [行番号] - 1"
	    xSql = xSql & "                 WHEN [行番号] = ?"
	    Call xParameterList.AddNumeric(xintRowNumber_sub, 3, 0)		'行番号, numeric(3, 0)
	    xSql = xSql & "                 THEN [行番号] + 1"
	    xSql = xSql & "            ELSE [行番号] END"
	Case "Record_Down"
	    '**下へボタン押下時**
	    xintRowNumber_sub = xintRowNumber + 1
	    
	    xSql = ""
	    xSql = xSql & "UPDATE [WTN_発注伝票入力] SET"
	    xSql = xSql & " [行番号] = CASE WHEN [行番号] = ?"
	    Call xParameterList.AddNumeric(xintRowNumber, 3, 0)		    '行番号, numeric(3, 0)
	    xSql = xSql & "                 THEN [行番号] + 1"
	    xSql = xSql & "                 WHEN [行番号] = ?"
	    Call xParameterList.AddNumeric(xintRowNumber_sub, 3, 0)		'行番号, numeric(3, 0)
	    xSql = xSql & "                 THEN [行番号] - 1"
	    xSql = xSql & "            ELSE [行番号] END"
	End Select
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] in( ?, ?)"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	Call xParameterList.AddNumeric(xintRowNumber, 3, 0)		    '行番号, numeric(3, 0)
	Call xParameterList.AddNumeric(xintRowNumber_sub, 3, 0)		'行番号, numeric(3, 0)
	
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function

Function afGetNouhinsaki_HacchusakiLbl()
'************************************************************************
'*  関数名      : Function afGetNouhinsaki_HacchusakiLbl
'*  機能概要    : 納品先・発注先表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetNouhinsaki_HacchusakiLbl = False
	
	
	Set xParameterList = New ParameterList
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS 納品先表示名称"
	
	xSql = xSql & " FROM [M_企業] AS 納品先企業マスタ WITH(NOLOCK)"
	'---M_店舗【納品先店舗マスタ】
	xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = 納品先企業マスタ.[企業CD]"
	xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = ?"
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	            '店舗CD:Numeric(4, 0)
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = 納品先企業マスタ.[企業CD]"
	xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = 納品先店舗マスタ.[店舗CD]"
	
	xSql = xSql & " WHERE 納品先企業マスタ.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	            '企業CD:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetNouhinsaki_HacchusakiLbl[納品先表示名](denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
	    Call csOutputSqlLog_Param(err.number, err.Description, "afGetNouhinsaki_HacchusakiLbl[納品先表示名](denpyo_ajax_meisai.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
	    Set xParameterList = Nothing
	    Exit Function
	Case Else
	    'SQL_SUCCESS
	    xstrNouhinsakiName = cfTryCStr(xTemp)
	    xSql = ""
	    xParameterList.clear()
	End Select
	
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE WHEN IsNull(発注先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 発注先仕入先マスタ.[仕入先名称] + ' ' + 発注先営業所マスタ.[営業所名称] "
	xSql = xSql & " ELSE 発注先自社管理情報.[宛先表示名称] END AS 発注先表示名称"
	
	'---M_仕入先【発注先仕入先マスタ】
	xSql = xSql & " FROM [M_仕入先] AS 発注先仕入先マスタ WITH(NOLOCK)"
	
	'---M_仕入先営業所【発注先営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 発注先営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  発注先営業所マスタ.[仕入先CD]       = 発注先仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 発注先営業所マスタ.[営業所CD]       = ?"
	Call xParameterList.AddNumeric(apintEigyoshoCd, 3, 0)	            '営業所CD:Numeric(3, 0)
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【発注先自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 発注先自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先自社管理情報.[仕入先CD]     = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 発注先自社管理情報.[取引仕入先CD] = 発注先仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 発注先自社管理情報.[取引営業所CD] = 発注先営業所マスタ.[営業所CD]"
	
	xSql = xSql & " WHERE 発注先仕入先マスタ.[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetNouhinsaki_HacchusakiLbl[発注先表示名](denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
	    Call csOutputSqlLog_Param(err.number, err.Description, "afGetNouhinsaki_HacchusakiLbl[発注先表示名](denpyo_ajax_meisai.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
	    Set xParameterList = Nothing
	    Exit Function
	Case Else
	    'SQL_SUCCESS
	    xstrHacchusakiName = cfTryCStr(xTemp)
	End Select
	
	Set xParameterList = Nothing
	
	afGetNouhinsaki_HacchusakiLbl = True
	
End Function


%>
