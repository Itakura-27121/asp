<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<!--#INCLUDE FILE="../tmfj70/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
    Dim apKijunNissu
    Dim apKijunUriageKingaku
    Dim apUpdatePhase
    Dim apintSetteiTanni
    Dim apTenpoCd               '店舗CD
    Dim apintHacchuShienKbn		'発注支援区分
    Dim apintHacchutenSuryouPatternCd  '発注点数量パターンCD
    Dim apintTeiryouNyuryokuTanni   '定量入力単位(1:単価単位 2:発注単位)
    Dim apHacchuShienFukugouSetteiKubun   '発注支援複合設定区分
    Dim apTenpoGyotaiCd         '検索条件の店舗の業態CD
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
    apKijunNissu                = apRequestDataMap.GetLng("idKijunNissu", 0)
    apKijunUriageKingaku        = apRequestDataMap.GetLng("idKijunUriageKingaku", 0)
    apUpdatePhase               = apRequestDataMap.GetLng("UpdatePhase", P_CON_UPDATE_PHASE_CHECK)
	apintSetteiTanni			= apRequestDataMap.GetLng("hidSetteiTanni",P_CON_RDO_SETTEITANNI_TENPO)
    apTenpoCd                   = apRequestDataMap.GetLng("idTenpoCd", 0)
    aplngSelGyotaiCd			= apRequestDataMap.GetLng("idGyotaiCd", 0)
    apintHacchuShienKbn			= apRequestDataMap.GetInt("hidHacchuShienKbn",apRequestDataMap.GetInt("selHacchuShienKbn",P_CON_SEL_HACCHU_SHIEN_SYUKAN))
    apintHacchutenSuryouPatternCd	= apRequestDataMap.GetInt("hidHacchuSuryouPattern",apRequestDataMap.GetInt("selHacchuSuryouPattern",0))
    apintTeiryouNyuryokuTanni   = apRequestDataMap.GetInt("hidTeiryoNyuryokuTanni",apRequestDataMap.GetInt("rdoTeiryoNyuryokuTanni", 0))
    apHacchuShienFukugouSetteiKubun     = apRequestDataMap.GetInt("idHacchuShienFukugouSetteiKubun",0)
    apTenpoGyotaiCd             = apRequestDataMap.GetLng("idTenpoGyotaiCd",0)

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
	Call asMain_MeisaiUpdate()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'************************************************************************

    Dim apblnOtherPatternExistFlg  '他発注点数量パターン存在フラグ
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
        apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 発注支援方式によって発注点・定量数・適正在庫数の任意の場所に０をセット
	'--------------------------------------------------------
	If Not afUpdateWork_DisableZeroSet() Then
        apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If

    Select Case apUpdatePhase
    Case P_CON_UPDATE_PHASE_CHECK
	    If Not afSetHacchuryoCheckFlag() Then
            apintResultCode = G_CON_RESULT_CODE_NG
	    End If
	    
		Exit Sub
    Case P_CON_UPDATE_PHASE_UPDATE
        'トランザクション開始
	    objConn.BeginTrans
	
	    '--------------------------------------------------------
	    ' 他ユーザにより更新が行われていないかをチェック
	    '--------------------------------------------------------
'	    Select Case afValidate_Exist_UpdateOtherUser()
'	    Case SQL_NG
'		    apintResultCode = G_CON_RESULT_CODE_NG
'		    objConn.RollbackTrans
'		    Exit Sub
'	    Case SQL_DATA_NONE
'		    'OK
'	    Case Else
'		    '他ユーザによる更新あり
'		    apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
'		    objConn.RollbackTrans
'		    Exit Sub
'	    End Select

	    '--------------------------------------------------------
	    ' 発注点数量パターン選択時、他パターンの存在チェック
	    '--------------------------------------------------------
	    If apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN And apintHacchutenSuryouPatternCd <> 0 Then
	        If Not afCheckOtherPatternExist(apblnOtherPatternExistFlg) Then
                apintResultCode = G_CON_RESULT_CODE_NG
		        objConn.RollbackTrans
		        Exit Sub
	        End If	
 	        If apblnOtherPatternExistFlg Then
                apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
		        objConn.RollbackTrans
		        Exit Sub
	        End If	
       End If
	
	    '--------------------------------------------------------
	    ' 実テーブルの更新・削除
	    '--------------------------------------------------------
	    'M_履歴_食材管理設定の登録
	    If Not afInsertTable_Rireki() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If	
	
	    'M_食材管理設定の削除
	    If Not afDeleteTable() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If

        'M_食材管理設定の登録
	    If Not afInsertTable() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If

        'M_発注支援基本設定の更新(週間必要数量発注方式/日単位の必要数量発注方式)
        If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN or apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HITANNI )Then
		    If Not afUpdateTable_Sien() Then
	           apintResultCode = G_CON_RESULT_CODE_NG
			    objConn.RollbackTrans
			    Exit Sub
		    End If
		 End If
		
        'コミット
	    objConn.CommitTrans
    End Select
	
End Sub


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_update.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
    Dim xstrShokuzaiCd
    Dim xstrPatternCd
	Dim xlngTeiryo
    Dim xintKubun
    Dim xintShienKubunSelectBoxHantei
    Dim xintHacchuten
    Dim xintTekiseiZaiko
    Dim xlngTeiryo_HacchuTanni
    Dim xintMeisaiHenkouFlg      '明細データ変更あり：1、変更なし：0(発注支援複合設定ONかつ店舗単位の時)
    Dim xintGyotaiDataHenkoFlg   '業態設定済みデータ変更あり：1、変更なし：0(発注支援複合設定ONかつ店舗単位の時)

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False

	xstrShokuzaiCd					= apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xstrPatternCd  					= apRequestDataMap.GetStr("hidPatternCd_" & vIdx )
	xintKubun						= apRequestDataMap.GetInt("intShienKubun_" & vIdx, 0)
  	xintMeisaiHenkouFlg				= apRequestDataMap.GetInt("hidMeisaiHenkoFlg_" & vIdx, 0)
  	xintGyotaiDataHenkoFlg				= apRequestDataMap.GetInt("hidGyotaiDataHenkoFlg_" & vIdx, 0)
    
    If( apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI AND apintTeiryouNyuryokuTanni = P_CON_RDO_HACCHUTANNI_NYURYOKU )Then 
        xlngTeiryo						= apRequestDataMap.GetCur("hidTeiryosu_TankaTanni_" & vIdx, 0)
	    xlngTeiryo_HacchuTanni			= apRequestDataMap.GetCur("txtTeiryoHacchu_" & vIdx, 0)
    Else 
        xlngTeiryo						= apRequestDataMap.GetCur("txtTeiryo_" & vIdx, 0)
	    xlngTeiryo_HacchuTanni			= apRequestDataMap.GetCur("hidTeiryosu_HacchuTanni_" & vIdx, 0)
    End If
	xintHacchuten					= apRequestDataMap.GetCur("txtHacchuTen_" & vIdx, 0)
	xintTekiseiZaiko 				= apRequestDataMap.GetLng("txtTekiseiZaikoSu_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(xintKubun, 1, 0)	            '発注支援計算方法, numeric(1, 0)
	
    If apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI Then
	    xSql = xSql & " , [発注定量] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo_HacchuTanni, 9, 3)        '発注定量, numeric(9, 3)
	    
	    xSql = xSql & " , [発注定量_単価単位] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo,11,3)                     '発注定量_単価単位 , numeric(11, 3)
    Else
        xSql = xSql & " , [発注定量] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo_HacchuTanni, 7, 0)	        '発注定量, numeric(7, 0)
	    
	    xSql = xSql & " , [発注定量_単価単位] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo,6,0)  '発注定量_単価単位 , numeric(6, 0)
    End If
	
	If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & " , [発注点] = ? "
		If( xintKubun = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI )Then
			Call xParameterList.AddNumeric(xintTekiseiZaiko, 7, 1)	    '適正在庫数(=発注点) , numeric(7, 1)
		Else
			Call xParameterList.AddNumeric(xintHacchuten, 7, 1)	        '発注点              , numeric(7, 1)
		End If
		xSql = xSql & " , [適正在庫数] = ? " 
		Call xParameterList.AddNumeric(xintTekiseiZaiko, 6, 0)	    '適正在庫数 , numeric(6, 0)
	End If
    
    '業態設定済みデータを変更した場合、店舗データとして登録する
    If( xintGyotaiDataHenkoFlg = 1 And xintMeisaiHenkouFlg = 1 )Then
 	    xSql = xSql & "   , [業態CD] = 0 " 
  	    xSql = xSql & "   , [店舗CD] = ? " 
	    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	   		        '検索条件の店舗CD , numeric(4, 0)        
    End If

    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & "   , [明細変更ﾌﾗｸﾞ] = ? "
	    Call xParameterList.AddNumeric(xintMeisaiHenkouFlg, 1, 0)	    '明細変更ﾌﾗｸﾞ , numeric(1, 0)
    End If

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	If( apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        If( xintGyotaiDataHenkoFlg = 1 )Then
		    xSql = xSql & " AND [業態CD] = ?"
		    Call xParameterList.AddNumeric(apTenpoGyotaiCd, 4, 0)		'指定した店舗CDの業態CD, numeric(4, 0)
        Else
	    	xSql = xSql & " AND [店舗CD] = ?"
		    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		        '店舗CD, numeric(4, 0)
        End If
    Else
		xSql = xSql & " AND [業態CD] = ?"
		Call xParameterList.AddNumeric(aplngSelGyotaiCd, 4, 0)		'業態CD, numeric(4, 0)
	End If
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)		    '企業食材CD, varchar(13)
	xSql = xSql & " AND [発注点数量ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(xstrPatternCd, 4 , 0)		'発注点数量ﾊﾟﾀｰﾝCD, numeric(4 , 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afUpdateWork_DisableZeroSet()
'************************************************************************
'*  関数名      : Function afUpdateWork_DisableZeroSet
'*  機能概要    : 発注支援方式によって、非活性となっていたところに０をセットする
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_DisableZeroSet = False
	
    '--------------------------------------------------------
    '『発注定量』に対する0セット
    '--------------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & "   発注定量 = 0 "
	xSql = xSql & " , 発注定量_単価単位 = 0 "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND ( [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN, 1, 0)	     '適正（発注点）
	xSql = xSql & " OR  [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI, 1, 0)	 '適正（発注点なし）
	xSql = xSql & " OR  [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)	             '対象外
	xSql = xSql & " OR  [発注支援計算方法] = ? )"
	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)	                 '使用量予測
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	
    '--------------------------------------------------------
    '『適正在庫数』に対する0セット
    '--------------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " 適正在庫数 = 0 "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND ( [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN, 1, 0)	 '定量(発注点)
	xSql = xSql & " OR [発注支援計算方法] = ? )"
	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)	         '対象外
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
    '--------------------------------------------------------
    '『発注点』に対する0セット
    '--------------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " 発注点 = 0 "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)	         '対象外
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateWork_DisableZeroSet = True
	
End Function

Function afSetKijunCheckFlag()
'************************************************************************
'*  関数名      : Function afSetKijunCheckFlag
'*  機能概要    : 基準チェックフラグを設定する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 定量(売上連動)の設定がある場合は要チェック
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afSetKijunCheckFlag = False
	
	Set xParameterList = New ParameterList
    '表示中のワークに定量(売上連動)が存在するかチェック

	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM WM_食材管理設定2014 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 = 1 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
        apintResultCode = P_CON_RESULT_CODE_UPDATE_CHECK_NEED
'		apKijunCheckFlag = 1
	Case Else
		'SQL_DATA_NONE
	    xParameterList.Clear()

        '設定済みの食材の設定値の中に定量(売上連動)が存在するかチェック
        '表示中の食材は表示中の設定が優先

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      'X'  "
        xSql = xSql & "FROM M_食材管理設定  "
        xSql = xSql & "    LEFT JOIN WM_食材管理設定2014  "
        xSql = xSql & "        ON WM_食材管理設定2014.企業CD = M_食材管理設定.企業CD  "
        xSql = xSql & "        AND WM_食材管理設定2014.店舗CD = M_食材管理設定.店舗CD  "
        xSql = xSql & "        AND WM_食材管理設定2014.企業食材CD = M_食材管理設定.企業食材CD  "
        xSql = xSql & "        AND WM_食材管理設定2014.SESSIONID = ? "
        xSql = xSql & "        AND WM_食材管理設定2014.作成日時 = ? "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M_食材管理設定.企業CD = ? "
        xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
        xSql = xSql & "    AND ISNULL(WM_食材管理設定2014.発注支援計算方法, M_食材管理設定.発注支援計算方法) = 1 "

	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD

	    Select Case cfIsExistData_Param(xSql, xParameterList, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Set xParameterList = Nothing
		    Exit Function
	    Case SQL_DATA_NONE
		    'apKijunCheckFlag = 0
	    Case Else
		    'SQL_SUCCESS
            apintResultCode = P_CON_RESULT_CODE_UPDATE_CHECK_NEED
		    'apKijunCheckFlag = 1
	    End Select
	End Select
	
	Set xParameterList = Nothing
	
	afSetKijunCheckFlag = True
	
End Function

Function afSetHacchuryoCheckFlag()
'************************************************************************
'*  関数名      : Function afSetHacchuryoCheckFlag
'*  機能概要    : 発注量チェックフラグを設定する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afSetHacchuryoCheckFlag = False
	
	Set xParameterList = New ParameterList
    '表示中のワークに定量(固定 or 売上連動)のデータの定量数でNULLが存在するかチェック

	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM WM_食材管理設定2014 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.発注定量_単価単位 IS NULL "
    xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 in (" & P_CON_SHIEN_KUBUN_KOTEI & " ," & P_CON_SHIEN_KUBUN_RENDO & ")"
	
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
        apintResultCode = P_CON_RESULT_CODE_UPDATE_CHECK_NEED
	Case Else
		'SQL_DATA_NONE
		'対象外と使用量予測の発注定量に0を更新
		xParameterList.Clear()
		xSql = ""
	    xSql = xSql & "UPDATE [WM_食材管理設定2014] SET "
        xSql = xSql & "[発注定量] = 0 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 in (" & P_CON_SHIEN_KUBUN_TAISHOGAI & " ," & P_CON_SHIEN_KUBUN_YOSOKU & ")"

	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD
	    
	    'UPDATE実行
	    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Set xParameterList = Nothing
		    Exit Function
	    End If	
	End Select
	
	Set xParameterList = Nothing
	
	afSetHacchuryoCheckFlag = True
	
End Function
Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM [M_食材管理設定]"
	xSql = xSql & " WHERE [更新日付] > ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付, varchar(19)
	
	afValidate_Exist_UpdateOtherUser = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afCheckOtherPatternExist(ByRef vblnExistFlg)
'************************************************************************
'*  関数名      : Function afCheckOtherPatternExist
'*  機能概要    : 食材に対して登録済の発注点数量パターンが存在するかチェック
'*  引数        : vblnExistFlg  (True:存在する/False:存在しない)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.3.20 新規作成  by 福岡
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCheckOtherPatternExist = False

   	vblnExistFlg = False
	
	Set xParameterList = New ParameterList

	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM M_食材管理設定 "
    xSql = xSql & "WHERE EXISTS ("
    xSql = xSql & "    SELECT * "
    xSql = xSql & "    FROM WM_食材管理設定2014 "
    xSql = xSql & "    WHERE "
    xSql = xSql & "        WM_食材管理設定2014.SESSIONID              = ? "
    xSql = xSql & "        AND WM_食材管理設定2014.作成日時           = ? "
    xSql = xSql & "        AND WM_食材管理設定2014.企業CD             = M_食材管理設定.企業CD "
    xSql = xSql & "        AND WM_食材管理設定2014.業態CD             = M_食材管理設定.業態CD "
    xSql = xSql & "        AND WM_食材管理設定2014.店舗CD             = M_食材管理設定.店舗CD "
    xSql = xSql & "        AND WM_食材管理設定2014.部門CD             = M_食材管理設定.部門CD "
    xSql = xSql & "        AND WM_食材管理設定2014.企業食材CD         = M_食材管理設定.企業食材CD "
    xSql = xSql & "        AND WM_食材管理設定2014.発注点数量ﾊﾟﾀｰﾝCD <> M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD "
    xSql = xSql & "        AND WM_食材管理設定2014.発注支援計算方法  <> M_食材管理設定.発注支援計算方法 "
    xSql = xSql & ")"
	
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afCheckOtherPatternExist(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
        	vblnExistFlg = True
	End Select
	
	Set xParameterList = Nothing
	
	afCheckOtherPatternExist = True
	
End Function

Function afInsertTable_Rireki()
'************************************************************************
'*  関数名      : Function afInsertTable_Rireki
'*  機能概要    : M_履歴_食材管理設定への登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertTable_Rireki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_食材管理設定"
	xSql = xSql & " (変更日付"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",業態CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",発注点数量ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",発注支援計算方法"
	xSql = xSql & ",発注定量"
	xSql = xSql & ",発注定量_単価単位"
	xSql = xSql & ",定量日数"
	xSql = xSql & ",発注点"
	xSql = xSql & ",適正在庫数"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"	
	
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS 変更日付"
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)			'更新日付, varchar(19)
	xSql = xSql & ",M_食材管理設定.企業CD"
	xSql = xSql & ",M_食材管理設定.業態CD"
	xSql = xSql & ",M_食材管理設定.店舗CD"
	xSql = xSql & ",M_食材管理設定.部門CD"
	xSql = xSql & ",M_食材管理設定.企業食材CD"
	xSql = xSql & ",M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",M_食材管理設定.発注支援計算方法"
	xSql = xSql & ",M_食材管理設定.発注定量"
	xSql = xSql & ",M_食材管理設定.発注定量_単価単位"
	xSql = xSql & ",M_食材管理設定.定量日数"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注点,0)"
	xSql = xSql & ",ISNULL(M_食材管理設定.適正在庫数,0)"
	xSql = xSql & ",M_食材管理設定.ﾕｰｻﾞID"
	xSql = xSql & ",M_食材管理設定.更新日付"
	xSql = xSql & " FROM [M_食材管理設定]"
	xSql = xSql & " INNER JOIN WM_食材管理設定2014"
	xSql = xSql & " ON M_食材管理設定.企業CD = WM_食材管理設定2014.企業CD"
	xSql = xSql & " AND M_食材管理設定.店舗CD = WM_食材管理設定2014.店舗CD"
	xSql = xSql & " AND M_食材管理設定.業態CD = 0"
	xSql = xSql & " AND M_食材管理設定.部門CD = 0"
	xSql = xSql & " AND M_食材管理設定.企業食材CD = WM_食材管理設定2014.企業食材CD"
	xSql = xSql & " AND M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD = WM_食材管理設定2014.発注点数量ﾊﾟﾀｰﾝCD "
	
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
       	xSql = xSql & " AND WM_食材管理設定2014.明細変更ﾌﾗｸﾞ = 1" 
    End If 

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable_Rireki(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afInsertTable_Rireki = True
	
End Function

Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : [M_食材管理設定]の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteTable = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE M_食材管理設定"
	xSql = xSql & " FROM M_食材管理設定"
	xSql = xSql & " INNER JOIN WM_食材管理設定2014 WITH(NOLOCK)"
	xSql = xSql & " ON M_食材管理設定.企業CD = WM_食材管理設定2014.企業CD"
	xSql = xSql & " AND M_食材管理設定.店舗CD = WM_食材管理設定2014.店舗CD"
	xSql = xSql & " AND M_食材管理設定.業態CD = WM_食材管理設定2014.業態CD"
	xSql = xSql & " AND M_食材管理設定.部門CD = WM_食材管理設定2014.部門CD"
    xSql = xSql & " AND M_食材管理設定.企業食材CD = WM_食材管理設定2014.企業食材CD"
    xSql = xSql & " AND ( M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD = WM_食材管理設定2014.発注点数量ﾊﾟﾀｰﾝCD OR M_食材管理設定.発注支援計算方法 = 0 ) "
	xSql = xSql & " WHERE WM_食材管理設定2014.SESSIONID = ? "
	xSql = xSql & " AND WM_食材管理設定2014.作成日時 = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)

    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
       	xSql = xSql & " AND WM_食材管理設定2014.明細変更ﾌﾗｸﾞ = 1" 
    End If 

	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteTable = True
	
End Function

Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_食材管理設定] "
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",[発注定量_単価単位]"
	xSql = xSql & ",[発注点]"
	xSql = xSql & ",[適正在庫数]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",[発注定量_単価単位]"
	xSql = xSql & ",[発注点]"
	xSql = xSql & ",[適正在庫数]"
	xSql = xSql & ",? AS ﾕｰｻﾞID"
	xSql = xSql & ",? AS 更新日付"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)			'更新日付, varchar(19)
	xSql = xSql & " FROM [WM_食材管理設定2014]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & " AND WM_食材管理設定2014.発注支援計算方法 NOT IN ( ? , ? ) "
    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)
	xSql = xSql & " AND ( 発注点 <> 0 OR 適正在庫数 <> 0 OR 発注定量_単価単位 <> 0 ) "

    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
       	xSql = xSql & " AND WM_食材管理設定2014.明細変更ﾌﾗｸﾞ = 1" 
    End If 

	xSql = xSql & " UNION "
	
	xSql = xSql & " SELECT "
	xSql = xSql & " [企業CD] "
	xSql = xSql & ",[業態CD] "
	xSql = xSql & ",[店舗CD] "
	xSql = xSql & ",[部門CD] "
	xSql = xSql & ",[企業食材CD] "
	xSql = xSql & ",0 AS [発注点数量ﾊﾟﾀｰﾝCD] "
	xSql = xSql & ",[発注支援計算方法] "
	xSql = xSql & ",0 AS [発注定量] "
	xSql = xSql & ",0 AS [発注定量_単価単位] "
	xSql = xSql & ",0 AS [発注点] "
	xSql = xSql & ",0 AS [適正在庫数] "
	xSql = xSql & ",? AS ﾕｰｻﾞID "
	xSql = xSql & ",? AS 更新日付 "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)			'更新日付, varchar(19)
	
	xSql = xSql & " FROM [WM_食材管理設定2014]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & " AND WM_食材管理設定2014.発注支援計算方法 = ? "
    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)

    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
       	xSql = xSql & " AND WM_食材管理設定2014.明細変更ﾌﾗｸﾞ = 1" 
    End If 

	xSql = xSql & " GROUP BY"
	xSql = xSql & "    企業CD"
	xSql = xSql & "  , 業態CD"
	xSql = xSql & "  , 店舗CD"
	xSql = xSql & "  , 部門CD"
	xSql = xSql & "  , 企業食材CD"
	xSql = xSql & "  , 発注支援計算方法"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing

	afInsertTable = True
	
End Function



Function afUpdateTable_Sien()
'************************************************************************
'*  関数名      : Function afUpdateTable_Sien
'*  機能概要    : [M_発注支援基本設定]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : MERGEを使用するにはおそらくSqlServer 2008 R2 NativeClient が必要。
'*              : APサーバーに未インストールなのでSelectしてinsert,updateを分岐させる方法に変更
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_Sien = False
	
	Set xParameterList = New ParameterList
	
	'selectしてあればUPDATE、なければINSERT
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM M_発注支援基本設定  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_発注支援基本設定.企業CD = ? "
    xSql = xSql & "    AND M_発注支援基本設定.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)             '店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdateTable_Sien(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "INSERT INTO M_発注支援基本設定 (  "
        xSql = xSql & "    企業CD "
        xSql = xSql & "    , 店舗CD "
        xSql = xSql & "    , 基準日数 "
        xSql = xSql & "    , 基準売上金額 "
        xSql = xSql & "    , ﾕｰｻﾞID "
        xSql = xSql & "    , 更新日付 "
        xSql = xSql & ")  "
        xSql = xSql & "VALUES (  "
        xSql = xSql & "         ? " '企業CD
        xSql = xSql & "       , ? " '店舗CD
        xSql = xSql & "       , ? " '基準日数
        xSql = xSql & "       , ? " '基準売上金額
        xSql = xSql & "       , ? " 'ﾕｰｻﾞID
        xSql = xSql & "       , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) " '更新日付
        xSql = xSql & ")  "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        Call xParameterList.AddNumeric(apTenpoCd, 4, 0)             '店舗CD
        Call xParameterList.AddNumeric(apKijunNissu, 2, 0)          '基準日数
        Call xParameterList.AddNumeric(apKijunUriageKingaku, 8, 0)  '基準売上金額
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
	Case Else
        'SQL_SUCCESS
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE M_発注支援基本設定  "
        xSql = xSql & "SET "
        xSql = xSql & "      基準日数 = ? "
        xSql = xSql & "    , 基準売上金額 = ? "
        xSql = xSql & "    , ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(apKijunNissu, 2, 0)          '基準日数
        Call xParameterList.AddNumeric(apKijunUriageKingaku, 8, 0)  '基準売上金額
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
        xSql = xSql & "    , 更新日付 = CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) "
        xSql = xSql & "WHERE "
        xSql = xSql & "    企業CD = ? "
        xSql = xSql & "    AND 店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        Call xParameterList.AddNumeric(apTenpoCd, 4, 0)             '店舗CD
    End Select
	
	'MERGE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_Sien(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateTable_Sien = True
	
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		'"更新が終了しました。"
		xMessage = MSG_INF003
	Case G_CON_RESULT_CODE_UPDATED_OTHER
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
    Case P_CON_RESULT_CODE_UPDATE_CHECK_NEED
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>
,"strResultMessage"  : "<% = xMessage %>"
,"intUpdatePhase"    : <% = apUpdatePhase %>
}
<%
End Sub
%>
