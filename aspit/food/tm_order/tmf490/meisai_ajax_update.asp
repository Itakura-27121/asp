<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf490/const.asp"-->
<!--#INCLUDE FILE="../tmf490/default_vbs.asp"-->

<% '変数宣言・値セット %>
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 更新時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 17.1.26  相場品区分変更後の確認チェックが動作するよう修正、新規登録未承認食材の業者委任不可対象項目変更時、変更されるよう修正 by 末永
'************************************************************************
	'■変数宣言
    'Dim objBASP
	Dim agResult	    '処理結果	
    Dim agintMode       '処理ﾓｰﾄﾞ(0:一括更新 1:更新 2:ページ遷移 3:その他ｺﾏﾝﾄﾞﾎﾞﾀﾝ）
    Dim agNkaFlg        'N価利用フラグ(0:ﾌﾗｸﾞ無し 1:ﾌﾗｸﾞ有り）
    Dim agSyokuzaiID    '食材ID
    Dim agONOFF         'チェック状況（配列）
    Dim apMeisaiCnt_After

    Dim agShokuzaiIDCnt      '食材ID配列数
    Dim agShokuzaiIDTbl()    '食材IDﾃｰﾌﾞﾙ
    
    Dim agTanka1    '単価１の更新有り無し（T/F)
    Dim agTanka2    '単価２の更新有り無し（T/F)
    Dim agTanka3    '単価３の更新有り無し（T/F)
    
	'POSTされた値を取得
    apstrLogName    = cfRequestToCStr("strLogName")
	agintMode       = cfRequestToCLng("intMode", 0)
	agSyokuzaiID    = Split(cfRequestToCStr("agSyokuzaiID"),",")
	agONOFF         = Split(cfRequestToCStr("agONOFF"), ",")
	
	If cfRequestToCStr("strDateTime") = "" Then
		apstrDateTime = cfSetDatetime()
	Else
		apstrDateTime = cfRequestToCStr("strDateTime")
	End If

	
	agResult = P_CON_RESULT_ERROR
	
	'値取得
	apstrSessionID = session.SessionID		'ｾｯｼｮﾝID
    
    ' セッションチェック
	If Not(cfSessionCheck_t) Then Response.End
	
	' DB接続
	If cfConnectDatabase = False Then Response.End
	        
    '--------------------------------------------------
	' メイン処理
	'--------------------------------------------------	
    objConn.begintrans 'トランザクション
    
	If Not(asOverWrite) Then 
	    objConn.RollbackTrans 'ロールバック
	Else
        objConn.committrans 'コミット
        agResult = P_CON_RESULT_SUCCESS
    End If
    
    '一括更新時の"DATA_NONE"
    If agintMode = 0 Then
        If agTanka1=false AND agTanka2=false AND agTanka3=false Then
            agResult = P_CON_RESULT_NONE
        End If
    End If
    
    '--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	
	Select Case agResult
	Case P_CON_RESULT_ERROR
		'エラー発生
		Response.Write("err")
    Case P_CON_RESULT_NONE
        '更新データ無し
        If agintMode = 0 OR agintMode = 1 Then
            Response.Write("data_none")
        Else
            Response.Write(apMeisaiCnt_After)  
        End If 
    Case P_CON_RESULT_SUCCESS
        '更新成功
        If agintMode = 0 OR agintMode = 1 Then
            Response.Write("success")
        Else
            Response.Write(apMeisaiCnt_After)  
        End If 
	End Select
%>

<%
Function asOverWrite()
'************************************************************************
'*  関数名      : Function afOverWrite()
'*  機能概要    : 企業情報上書更新
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    asOverWrite = false
    Dim xIdx

	'■N価ﾌﾗｸﾞ取得
	   If Not afGetNkaFlg() Then Exit Function
	
	'■ワーク更新
	If agintMode = 1 Then
        If Not agUpdateWk_Data() Then Exit Function
	End If
	
	'■更新対象の食材IDを取得
    If agintMode = 0 Then
        If Not afGetShokuzaiID_M() Then Exit Function
    Else
        If Not afGetShokuzaiID() Then Exit Function
    End If
    
    '■マスタ更新
    ' データ更新(M_業者企業食材)
    If Not afUpdate() Then Exit Function
	
    ' データ更新(M_業者企業食材_単価)
    If agNkaFlg = 1 Then
        '単価２情報 
        If Not afUpdate2() Then Exit Function
        '単価３情報
        If Not afUpdate3() Then Exit Function
    End If
	
    '■承認履歴の登録、更新
    If Not afRireki() Then Exit Function
    
    apMeisaiCnt_After=0
	
	asOverWrite = true

End Function
%>

<%
Function afGetNkaFlg()
'************************************************************************
'*  関数名      : Function afGetNkaFlg()
'*  機能概要    : N価ﾌﾗｸﾞ取得
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xTempCnt
	Dim xTemp()
	
    afGetNkaFlg = false
	
	Set xParameterList = New ParameterList	
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT N価使用区分 "
	xSql = xSql & " FROM   M_取引設定 "
	xSql = xSql & " WHERE 仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTemp, "afGetNkaFlg(update.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Exit Function
	Case SQL_DATA_NONE
	    agNkaFlg = 0
	    afGetNkaFlg = true
	Case Else
	    agNkaFlg = 1
	    afGetNkaFlg = true
	End Select
	
End Function
%>

<%
Function agUpdateWk_Data()
'************************************************************************
'*  関数名      : Function agUpdateWk_Data()
'*  機能概要    : データ更新(WTM_業者食材一覧)
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    Dim xIdx
	Dim xSql
	Dim xParameterList
    Dim xTempCnt

    agUpdateWk_Data = false


   For xIdx = 0 To UBOUND(agSyokuzaiID)
    
        Set xParameterList = New ParameterList	
        
	    ' SQL    	
	    xSql = "UPDATE [WTM_業者食材一覧] SET "
	    xSql = xSql & " 確認 = ?"
	    Call xParameterList.AddNumeric(agONOFF(xIdx),1,0)	'確認区分…Numeric(1,0)
	    	    
	    xSql = xSql & " FROM  [WTM_業者食材一覧]"
	    xSql = xSql & " WHERE [WTM_業者食材一覧].[SESSIONID] = ?"
	    xSql = xSql & " AND   [WTM_業者食材一覧].[作成日時] = ?"
	    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
    	xSql = xSql & "  AND  WTM_業者食材一覧.食材ID = " & agSyokuzaiID(xIdx)
   
	    If Not cfExecSql_Param(xSql,xParameterList,xTempCnt,"agUpdateWk_Data(update.asp)",apstrLogName,apblnConst_DebugMode) Then
	        Exit Function
	    End If
    Next
	
    agUpdateWk_Data = true	
End Function
%>

<% '確認項目チェック %>
<%
Function afSelectAfter_Data()
'************************************************************************
'*  関数名      : Function afSelectKakunin_Data()
'*  機能概要    : 確認項目を取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTemp()

    afSelectAfter_Data = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 0"
	xSql = xSql & " FROM  WTM_業者食材一覧 "
	xSql = xSql & " WHERE 業者CD = ?" 
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & "  AND  SESSIONID = ?" 
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & "  AND  作成日時 = ?" 
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & "  AND  企業更新ﾌﾗｸﾞ <> 0"
	xSql = xSql & "  AND  業者食材名称 <> ''"
	xSql = xSql & "  AND  業者食材名称 IS NOT NULL"
	xSql = xSql & "  AND  業者食材ｶﾅ名称 <> ''"
	xSql = xSql & "  AND  業者食材ｶﾅ名称 IS NOT NULL"
	xSql = xSql & "  AND  確認 = 1"

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apMeisaiCnt_After, xTemp, "afSelectAfter_Data(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
	        agResult = P_CON_RESULT_ERROR
	        Exit Function
	End Select
    
    Set xParameterList = Nothing
    afSelectAfter_Data = True
End Function
    
%>

<%
Function afGetShokuzaiID()
'************************************************************************
'*  関数名      : Function afGetShokuzaiID()
'*  機能概要    : ワークから食材IDの取得
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList

    afGetShokuzaiID = false
	
	Set xParameterList = New ParameterList	
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT WTM_業者食材一覧.食材ID "
	xSql = xSql & " FROM   WTM_業者食材一覧 "
	
	xSql = xSql & " WHERE  WTM_業者食材一覧.SESSIONID = ?"
    xSql = xSql & "   AND  WTM_業者食材一覧.作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & "   AND  WTM_業者食材一覧.確認 = 1 "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, agShokuzaiIDCnt, agShokuzaiIDTbl, "afGetShokuzaiID(update.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Exit Function
	Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_NONE
	    Exit Function
	Case Else
	    afGetShokuzaiID = true
	End Select
	
End Function
%>

<%
Function afGetShokuzaiID_M()
'************************************************************************
'*  関数名      : Function afGetShokuzaiID_M()
'*  機能概要    : マスタから食材IDの取得
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList

    afGetShokuzaiID_M = false
	
	Set xParameterList = New ParameterList	
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT M_業者企業食材.食材ID "
	xSql = xSql & " FROM   M_業者企業食材 "
	
	xSql = xSql & " WHERE  M_業者企業食材.企業更新ﾌﾗｸﾞ = 1"
    xSql = xSql & "   AND  M_業者企業食材.業者食材CD <>'' "
    xSql = xSql & "   AND  M_業者企業食材.業者食材CD IS NOT NULL "  
    xSql = xSql & "   AND  M_業者企業食材.業者食材名称 <>'' "
    xSql = xSql & "   AND  M_業者企業食材.業者食材名称 IS NOT NULL "    
    xSql = xSql & "   AND  M_業者企業食材.業者食材ｶﾅ名称 <>'' "
    xSql = xSql & "   AND  M_業者企業食材.業者食材ｶﾅ名称 IS NOT NULL "
    xSql = xSql & "   AND  M_業者企業食材.業者相場品区分 = M_業者企業食材.相場品区分"
    xSql = xSql & "   AND  M_業者企業食材.業者CD = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	    'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, agShokuzaiIDCnt, agShokuzaiIDTbl, "afGetShokuzaiID_M(update.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Exit Function
	Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_NONE
	    Exit Function
	Case Else
	    afGetShokuzaiID_M = true
	End Select
	
End Function
%>

<%
Function afUpdate()
'************************************************************************
'*  関数名      : Function afUpdate()
'*  機能概要    : データ更新(M_業者企業食材)
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 15.6.1   [登録日付]=NULLで[修正日付]<>NULLの食材（企業で新規登録→業者でFTPデータ更新した食材）
'*                             を更新する場合、[修正日付]も更新するよう修正 by 森川
'*              : Rev 17.1.26  相場品区分変更後の確認チェックが動作するよう修正、新規登録未承認食材の業者委任不可対象項目変更時、変更されるよう修正 by 末永 
'************************************************************************
    Dim xIdx
	Dim xSql
	Dim xParameterList
    Dim xTempCnt

    afUpdate = false

    For xIdx = 0 To agShokuzaiIDCnt-1
    
        Set xParameterList = New ParameterList	
        
	    ' SQL    	
	    xSql = "UPDATE M_業者企業食材 SET "
	    xSql = xSql & "  企業更新ﾌﾗｸﾞ = 0 "
	    xSql = xSql & " ,業者新単価開始日 = M_業者企業食材.新単価開始日 "
	    xSql = xSql & " ,業者本部旧売価 = M_業者企業食材.本部旧売価 "
	    xSql = xSql & " ,業者本部新売価 = M_業者企業食材.本部新売価 "
	    xSql = xSql & " ,業者店舗旧売価 = M_業者企業食材.店舗旧売価 "
	    xSql = xSql & " ,業者店舗新売価 = M_業者企業食材.店舗新売価 "
	    xSql = xSql & " ,業者店舗旧単価適用区分 = M_業者企業食材.店舗旧単価適用区分 "
	    xSql = xSql & " ,業者店舗新単価適用区分 = M_業者企業食材.店舗新単価適用区分 "
        xSql = xSql & " ,業者相場品区分 = M_業者企業食材.相場品区分 "
	    xSql = xSql & " ,業者単価単位 = M_業者企業食材.単価単位 "
	    xSql = xSql & " ,業者発注入数 = M_業者企業食材.発注入数 " '10
	    xSql = xSql & " ,業者発注単位 = M_業者企業食材.発注単位 "
	    xSql = xSql & " ,業者小数発注 = M_業者企業食材.小数発注 "
	    xSql = xSql & " ,業者消費税区分 = M_業者企業食材.消費税区分 "
	    xSql = xSql & " ,業者発注区分 = M_業者企業食材.発注区分 "
	    xSql = xSql & " ,業者物流区分 = M_業者企業食材.物流区分 "
	    xSql = xSql & " ,企業食材名称 = CASE WHEN M_企業食材.企業食材名称 IS NULL OR 業者委任ﾌﾗｸﾞ=0 THEN M_業者企業食材.企業食材名称 ELSE M_企業食材.企業食材名称 END "
	    xSql = xSql & " ,企業食材ｶﾅ名称 = CASE WHEN M_企業食材.企業食材ｶﾅ名称 IS NULL OR 業者委任ﾌﾗｸﾞ=0 THEN M_業者企業食材.企業食材ｶﾅ名称 ELSE M_企業食材.企業食材ｶﾅ名称 END "
	    xSql = xSql & " ,大分類CD = CASE WHEN M_企業食材.大分類CD IS NULL OR 業者委任ﾌﾗｸﾞ=0 THEN M_業者企業食材.大分類CD ELSE M_企業食材.大分類CD END "
	    xSql = xSql & " ,中分類CD = CASE WHEN M_企業食材.中分類CD IS NULL OR 業者委任ﾌﾗｸﾞ=0 THEN M_業者企業食材.中分類CD ELSE M_企業食材.中分類CD END "
	    xSql = xSql & " ,業者取扱開始日=M_業者企業食材.取扱開始日 "
	    xSql = xSql & " ,業者取扱終了日=M_業者企業食材.取扱終了日 "
	    xSql = xSql & " ,登録ﾕｰｻﾞID = (CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN '" & Session("LogonID") & "' ELSE 登録ﾕｰｻﾞID END) "
	    xSql = xSql & " ,登録日付 = (CASE WHEN 登録日付 IS NULL THEN 企業反映日付 ELSE 登録日付 END) "
	    '※①企業で新規登録→②業者でFTPデータ更新をすると、[登録日付(登録ﾕｰｻﾞID)]=NULL,[修正日付(修正ﾕｰｻﾞID)]<>NULLのデータができる
	    '　その場合は、[修正ﾕｰｻﾞID]と[修正日付]も更新する。
	    xSql = xSql & " ,修正ﾕｰｻﾞID = (CASE WHEN (登録ﾕｰｻﾞID IS NULL AND 修正日付 IS NULL) THEN NULL ELSE '" & Session("LogonID") & "' END) "
	    xSql = xSql & " ,修正日付 = (CASE WHEN (登録日付 IS NULL AND 修正日付 IS NULL) THEN NULL ELSE 企業反映日付 END)"
	    xSql = xSql & " ,業者備考 = M_業者企業食材.備考 "
	    
	    xSql = xSql & " FROM M_業者企業食材 "
	    xSql = xSql & "     LEFT JOIN M_企業食材 "
	    xSql = xSql & "           ON  M_業者企業食材.企業CD = M_企業食材.企業CD "
	    xSql = xSql & "           AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & "     LEFT JOIN VM_企業仕入先 "
	    xSql = xSql & "           ON  M_業者企業食材.企業CD = VM_企業仕入先.企業CD "
	    xSql = xSql & "           AND M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD "
 
	    xSql = xSql & " WHERE M_業者企業食材.業者CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	    'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	    
	    xSql = xSql & "  AND  M_業者企業食材.食材ID = " & agShokuzaiIDTbl(0,xIdx)
    	xSql = xSql & "  AND  M_業者企業食材.企業更新ﾌﾗｸﾞ = 1 "
    	xSql = xSql & "  AND ( M_業者企業食材.業者食材CD <> '' AND M_業者企業食材.業者食材CD IS NOT NULL )"
    	xSql = xSql & "  AND ( M_業者企業食材.業者食材名称 <> '' AND M_業者企業食材.業者食材名称 IS NOT NULL )"
    	xSql = xSql & "  AND ( M_業者企業食材.業者食材ｶﾅ名称 <> '' AND M_業者企業食材.業者食材ｶﾅ名称 IS NOT NULL )"
   
	    If Not cfExecSql_Param(xSql,xParameterList,xTempCnt,"afUpdate(update.asp)",apstrLogName,apblnConst_DebugMode) Then
	        Exit Function
	    End If
    
    Next
	
    afUpdate = true
	
	'処理結果
	If xTempCnt=0 then
		agTanka1 = false
	Else
	    agTanka1 = true
	End If
	
End Function
%>

<%
Function afUpdate2()
'************************************************************************
'*  関数名      : Function afUpdate2()
'*  機能概要    : データ更新(M_業者企業食材_単価(枝番2))
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    Dim xIdx
	Dim xSql
	Dim xParameterList
    Dim xTempCnt

    afUpdate2 = false

    For xIdx = 0 To agShokuzaiIDCnt-1
    
        Set xParameterList = New ParameterList	
        
	    ' SQL    	
	    xSql = "UPDATE M_業者企業食材_単価 SET "
	    xSql = xSql & "  業者新単価開始日 = M_食材単価2.新単価開始日 "
	    xSql = xSql & " ,業者本部旧売価 = M_食材単価2.本部旧売価 "
	    xSql = xSql & " ,業者本部新売価 = M_食材単価2.本部新売価 "
	    xSql = xSql & " ,業者店舗旧売価 = M_食材単価2.店舗旧売価 "
	    xSql = xSql & " ,業者店舗新売価 = M_食材単価2.店舗新売価 "
	    xSql = xSql & " ,業者店舗旧単価適用区分 = M_食材単価2.店舗旧単価適用区分 "
	    xSql = xSql & " ,業者店舗新単価適用区分 = M_食材単価2.店舗新単価適用区分 "
	    xSql = xSql & " ,業者発注入数 = M_食材単価2.発注入数 "
	    xSql = xSql & " ,業者発注単位 = M_食材単価2.発注単位 "
        xSql = xSql & " ,業者取扱開始日=M_食材単価2.取扱開始日 "
	    xSql = xSql & " ,業者取扱終了日=M_食材単価2.取扱終了日 "	
	    xSql = xSql & " ,業者備考= M_食材単価2.備考 "	
	    
	    xSql = xSql & " FROM M_業者企業食材_単価 AS M_食材単価2 "
        xSql = xSql & "     LEFT JOIN M_業者企業食材 "
	    xSql = xSql & "           ON  M_業者企業食材.食材ID = M_食材単価2.食材ID "
	    xSql = xSql & "           AND M_食材単価2.食材ID枝番 = 2 "
	          
	    xSql = xSql & " WHERE  M_業者企業食材.業者CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	    'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	    xSql = xSql & "  AND   M_業者企業食材.食材ID = " & agShokuzaiIDTbl(0,xIdx)    	
        'xSql = xSql & "  AND   M_業者企業食材.企業更新ﾌﾗｸﾞ = 1 "
    	xSql = xSql & "  AND ( M_業者企業食材.業者食材CD <> '' AND M_業者企業食材.業者食材CD IS NOT NULL )"
    	xSql = xSql & "  AND ( M_業者企業食材.業者食材名称 <> '' AND M_業者企業食材.業者食材名称 IS NOT NULL )"
    	xSql = xSql & "  AND ( M_業者企業食材.業者食材ｶﾅ名称 <> '' AND M_業者企業食材.業者食材ｶﾅ名称 IS NOT NULL )"
    	xSql = xSql & "  AND   M_業者企業食材.業者相場品区分 = M_業者企業食材.相場品区分 "    	    
    	
	    If NOT cfExecSql_Param(xSql,xParameterList,xTempCnt,"afUpdate2(update.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Exit Function
	    End If
    
    Next
    
    afUpdate2 = true

	'処理結果
	If xTempCnt=0 then
		agTanka2 = false
	Else
	    agTanka2 = true
	End If
	
End Function
%>

<%
Function afUpdate3()
'************************************************************************
'*  関数名      : Function afUpdate3()
'*  機能概要    : データ更新(M_業者企業食材_単価(枝番3))
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    Dim xIdx
	Dim xSql
	Dim xParameterList
    Dim xTempCnt

    afUpdate3 = false

    For xIdx = 0 To agShokuzaiIDCnt-1
    
        Set xParameterList = New ParameterList	
        
	    ' SQL    	
	    xSql = "UPDATE M_業者企業食材_単価 SET "
	    xSql = xSql & "  業者新単価開始日 = M_食材単価3.新単価開始日 "
	    xSql = xSql & " ,業者本部旧売価 = M_食材単価3.本部旧売価 "
	    xSql = xSql & " ,業者本部新売価 = M_食材単価3.本部新売価 "
	    xSql = xSql & " ,業者店舗旧売価 = M_食材単価3.店舗旧売価 "
	    xSql = xSql & " ,業者店舗新売価 = M_食材単価3.店舗新売価 "
	    xSql = xSql & " ,業者店舗旧単価適用区分 = M_食材単価3.店舗旧単価適用区分 "
	    xSql = xSql & " ,業者店舗新単価適用区分 = M_食材単価3.店舗新単価適用区分 "
	    xSql = xSql & " ,業者発注入数 = M_食材単価3.発注入数 "
	    xSql = xSql & " ,業者発注単位 = M_食材単価3.発注単位 "
        xSql = xSql & " ,業者取扱開始日=M_食材単価3.取扱開始日 "
	    xSql = xSql & " ,業者取扱終了日=M_食材単価3.取扱終了日 "	
	    xSql = xSql & " ,業者備考=M_食材単価3.備考 "
	    
	    xSql = xSql & " FROM M_業者企業食材 "
        xSql = xSql & "     LEFT JOIN M_業者企業食材_単価 AS M_食材単価3 "
	    xSql = xSql & "           ON  M_業者企業食材.食材ID = M_食材単価3.食材ID "
	    xSql = xSql & "           AND M_食材単価3.食材ID枝番 = 3 "
	          
	    xSql = xSql & " WHERE M_業者企業食材.業者CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	    'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	    xSql = xSql & "  AND  M_業者企業食材.食材ID = " & agShokuzaiIDTbl(0,xIdx)    	
        'xSql = xSql & "  AND  M_業者企業食材.企業更新ﾌﾗｸﾞ = 1 "
    	xSql = xSql & "  AND (M_業者企業食材.業者食材CD <>'' AND M_業者企業食材.業者食材CD IS NOT NULL )"
    	xSql = xSql & "  AND (M_業者企業食材.業者食材名称 <>'' AND M_業者企業食材.業者食材名称 IS NOT NULL )"
    	xSql = xSql & "  AND (M_業者企業食材.業者食材ｶﾅ名称 <>'' AND M_業者企業食材.業者食材ｶﾅ名称 IS NOT NULL )"
    	xSql = xSql & "  AND  M_業者企業食材.業者相場品区分 = M_業者企業食材.相場品区分"    	    
    	
	    If Not cfExecSql_Param(xSql,xParameterList,xTempCnt,"afUpdate3(update.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Exit Function
	    End If
    Next
     
    afUpdate3 = true

	'処理結果
	If xTempCnt=0 then
		agTanka3 = false
	Else
	    agTanka3 = true
	End If
End Function
%>

<%
Function afRireki()
'************************************************************************
'*  関数名      : Function afRireki()
'*  機能概要    : M_業者企業食材_承認履歴の登録、更新
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    Dim xCommand
    Dim xIdx
    Dim xErrorCd
    
    afRireki = false
   
    For xIdx = 0 To agShokuzaiIDCnt-1
        'オブジェクト生成
        Set xCommand = Server.CreateObject ("ADODB.Command")

        'ストアドプロシージャ「PM_業者企業食材_承認履歴_登録更新」の実行
        With xCommand
		    'ｺﾈｸﾄ
		    Set .ActiveConnection = objConn
		    'TimeOut時間の設定
		    .CommandTimeout = SQL_TIMEOUT
		    'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		    .CommandType = 4
		    'ｽﾄｱﾄﾞ名設定
		    .CommandText = "PM_業者企業食材_承認履歴_登録更新"
    		
		    'ﾊﾟﾗﾒｰﾀ設定
		    .Parameters.Append .CreateParameter("R_value", 3, 4)									'実行結果
		    .Parameters.Append .CreateParameter("intActionType", 3, 1, 4, 3)			            '処理タイプ(3:業者の確認処理)
		    .Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, 12, agShokuzaiIDTbl(0,xIdx)) '食材ID
		    .Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, SESSION("PROCID"))		'プログラムID
		    .Parameters.Append .CreateParameter("varUserId", 200, 1, 8, apstrLogonUserId)			'ユーザID
		    .Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, cfSetDatetime())       '更新日時
		    
            '実行
            .Execute

            'ｴﾗｰｺｰﾄﾞｾｯﾄ
		    If .Parameters("R_Value").Value = "" Then
			    xErrorCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Else
			    xErrorCd = .Parameters("R_Value").Value
		    End If
		    
		    If xErrorCd <> 0 Then
			    Call csOutputLogTxt(Err.Number, "afRireki(meisai_ajax_Search.asp):" & xErrorCd & ":" & Err.Description, "Error", apstrLogName)
			    Set xCommand = Nothing
			    Exit Function
		    End If
    		
	    End With
    	
	    Set xCommand = Nothing
    Next
    
    afRireki = True
    
End Function
%>