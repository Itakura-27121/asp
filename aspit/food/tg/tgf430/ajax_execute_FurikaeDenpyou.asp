<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/default_html.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../common/ajax_execute_Furikae.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript_furikae.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%

	Dim afFurikaeMotoTenpoCd    '-- 振替元店舗CD
	Dim aflngSakiTenpoCd        '-- 振替先店舗CD
	Dim aglngMotoTenpoCd
	Dim aglngMotoBumonCd
	Dim aglngKigyoCd
	Dim agstrFurikaebi
	Dim agstrShimeNengetsu
	Dim agstrSysDate
	Dim agstrErrMsg

	Dim agstrKonYM
	Dim agstrJikaiYM
	Dim agstrJikaiSimeYMD
	Dim agstrSimeYMD
	Dim agstrKessanbi
	Dim agintGetsudoFlg
	Dim agstrKonSimeYMD
	Dim agintKKZKKubun
	Dim agintTKKubun2
	Dim agstrKessanD
	Dim agintGetudoFlg
	Dim agstrDate_F
	Dim agstrDate_T
	Dim agstrGetudo
	Dim agstrZenYM
	Dim agstrZenSimeYMD
	
	'--------------------------------------------------
	' セッションチェック
	'--------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' 振替伝票登録
	'--------------------------------------------------
	Call asExecute_FurikaeDenpyou()
	
	'--------------------------------------------------
	' DB切断
	'--------------------------------------------------
	cfCloseDatabase
	

'************************************************************************
'* 関数名      : asExecute_FurikaeDenpyou
'* 機能概要    : 振替伝票登録処理
'* 備考        : 
'* 更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*             : 2014/05/21 Rev 14.5.21 レシピ展開DLLオブジェクト作成処理変更 by 福岡
'*             : Rev 14.6.13  引継パラメータ変更(店舗Idx→店舗CD) by 福岡
'*             : Rev 14.11.12 同一振替条件で同一半製品の自動生産が複数回発生する場合に数量が正しくなくなるバグ修正
'*             :              G_振替F、G_自動生産F_振替にキー項目追加 by 鈴木
'*             : Rev 15.8.3   伝票番号のCIntでオーバーフローするバグ修正 by 鈴木
'*             : Rev 15.8.6   新規登録時、振替数量が全て０の場合の振替データの不整合対応 by 高木
'*             : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*             : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
Sub asExecute_FurikaeDenpyou()

	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt
	Dim rStat
	Dim xTempCnt
	Dim xTempTbl()
	Dim xStartDay
	Dim xEndDay
	Dim xFurikaeKbn
	Dim xFurikaePattern
	Dim xlngRecordNumber
	Dim xlngWTS_RecordNumber
	Dim xlngWTS_RecordNumber_bak
	
	' 【パラメータ格納変数】
	'-- 送り値
	Dim xintNyuryokuHouhou      '-- 処理区分　1.食材/半製品　2.ﾒﾆｭｰ
	Dim xstrFurikaebi           '-- 振替日
	Dim xstrBikou               '-- 備考
	Dim xintFurikaeMotoKamokuCd '-- 振替元科目CD
	Dim xintFurikaeMotoBumonCd  '-- 振替元部門CD
	Dim xintFurikaeSakiKamokuCd '-- 振替先科目CD
	Dim xintFurikaeSakiBumonCd  '-- 振替先部門CD
	Dim xintHaisoPtnCd          '-- 本部配送ﾊﾟﾀｰﾝCD
	
	'-- 戻り値
	Dim xStat                   '-- 実行ステータス
	Dim xDenpyouNo              '-- 処理した伝票番号
	Dim xZaikoShimeShoriChuGatsudo '--在庫締処理中月度

	'在庫締状況（締年月取得前）
	Dim apstrZaikoShimeJyokyoYM_1     '在庫締状況年月
	Dim apstrZaikoShimeJyokyoStatus_1 '在庫締状況ｽﾃｰﾀｽ
	'在庫締状況（コミット前）
	Dim apstrZaikoShimeJyokyoYM_2     '在庫締状況年月
	Dim apstrZaikoShimeJyokyoStatus_2 '在庫締状況ｽﾃｰﾀｽ

	Set objBASP = Server.CreateObject("BASP21")
    Set xParameterList = New ParameterList
    
    '-- 起動時の現在日時をセット
	agstrSysDate = cfSetDatetime()

	'------------------------------------------------------------------------------------------------------
	' POSTされた値を取得
	'　※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'------------------------------------------------------------------------------------------------------
	
	' SESSION
	aflngLogonKigyoCd           = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	aglngKigyoCd                = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	        = Trim(Session("LogonId"))
	
    
	' ﾊﾟﾗﾒｰﾀ
	apstrStartUpDateTime        = cfRequestToCStrWithBASP("xstrStartUpDateTime", objBASP)
	apintMeisai_DenpyouBangou   = Trim(CLng(Request("xintDenpyouBangou")))
	xintNyuryokuHouhou          = Trim(CLng(Request("xintNyuryokuHouhou")))
	xstrFurikaebi               = cfRequestToCStrWithBASP("xstrFurikaebi", objBASP)
	agstrFurikaebi              = cfRequestToCStrWithBASP("xstrFurikaebi", objBASP)
	xstrBikou                   = cfRequestToCStrWithBASP("xstrBikou", objBASP)
	xintFurikaeMotoKamokuCd     = Trim(CLng(Request("xintFurikaeMotoKamokuCd")))
	aglngMotoTenpoCd            = Trim(CLng(Request("xintFurikaeMotoTenpoCd")))
	xintFurikaeMotoBumonCd      = Trim(CLng(Request("xintFurikaeMotoBumonCd")))
	aglngMotoBumonCd            = Trim(CLng(Request("xintFurikaeMotoBumonCd")))
	xintFurikaeSakiKamokuCd     = Trim(CLng(Request("xintFurikaeSakiKamokuCd")))
	xintFurikaeSakiBumonCd      = Trim(CLng(Request("xintFurikaeSakiBumonCd")))
	xintHaisoPtnCd              = Trim(CLng(Request("xintHaisoPtnCd")))
	apstrLogName                = cfRequestToCStr("strLogName")
	afFurikaeMotoTenpoCd        = aglngMotoTenpoCd
	aflngSakiTenpoCd            = Trim(CLng(Request("xintFurikaeSakiTenpoCd")))

	If Not cfGetZaikoShimeShoriChuGatsudo(aplngLogonKigyoCd, xZaikoShimeShoriChuGatsudo) Then
		Response.Clear()
		Response.Write(cfIIf(apblnRetryPossible_tg,"TIMEOUT", "ERROR"))
		Exit Sub
	End If
	If xZaikoShimeShoriChuGatsudo <> "" Then
		Response.Clear()
		Response.Write(xZaikoShimeShoriChuGatsudo)
		Exit Sub
	End If
		
	If Not afGetHiduke Then
		Exit Sub
    end if
	
	'在庫締状況チェック（締年月取得前）
	If Not afGetZaikoShimeJyokyo(apstrZaikoShimeJyokyoYM_1, apstrZaikoShimeJyokyoStatus_1) Then
		Exit Sub
	End If
	If apstrZaikoShimeJyokyoYM_1 = "1" Then
		Call csOutputLogTxt(err.number, "Main(meisai.asp):在庫締処理中のため更新処理を行えませんでした。時間をおいて再度実行してください。", "Error", "tgf430")
		Response.Clear()
		Response.Write("ZAIKO_SHIME")
		Exit Sub
	End If
	
    '在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
    If Not afGetZaikoControl Then
        Exit Sub
    end if
    
    If Not afGetKessanbi Then
        Exit Sub
    end if
    
    agstrSysDate = cfSetDatetime()
	
	' ■■■■■■■■■■
	'トランザクション開始
	' ■■■■■■■■■■
	objConn.BeginTrans
	
	'--------------------------------------------------
	' --振替伝票登録処理--
	'--------------------------------------------------
	If Not asExecute_Furikae(xintFurikaeMotoKamokuCd, afFurikaeMotoTenpoCd, xintFurikaeMotoBumonCd, xintFurikaeSakiKamokuCd, aflngSakiTenpoCd, xintFurikaeSakiBumonCd, apstrStartUpDateTime, xstrFurikaebi , xintNyuryokuHouhou, xstrBikou, apintMeisai_DenpyouBangou, 1, xStat, xDenpyouNo) Then
		Response.Clear  
		Response.Write(xStat & "," & xDenpyouNo)
		' ■■■■■■■■■■
		' ロールバック
		' ■■■■■■■■■■
		objConn.RollbackTrans
		Exit Sub
	End If
	
	'--------------------------------------------------
	' 振替処理の前準備
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	'--関数に渡すSQLを生成するために必要な情報を収集
	'■振替元と振替先の店舗CDを取得
    xSql = ""
    xSql = xSql & "SELECT [WTS_振替伝票MF].[企業食材CD]"       '--0
    xSql = xSql & ", [S_振替伝票HF].[振替先店舗CD]"            '--1
    xSql = xSql & ", [S_振替伝票HF].[振替先部門CD]"            '--2
    xSql = xSql & ", [WTS_振替伝票MF].[振替数量]"              '--3
    xSql = xSql & ", [WTS_振替伝票MF].[単価]"                  '--4
    xSql = xSql & ", [WTS_振替伝票MF].[金額]"                  '--5
    xSql = xSql & ", '' as 発注日"                             '--6
    xSql = xSql & ", [WTS_振替伝票MF].[単価]"                  '--7
    xSql = xSql & ", ISNULL(G_振替F.ID, 0) AS 振替ID"          '--8
    xSql = xSql & ", 0 as 管理番号"                            '--9
    xSql = xSql & ", '' as 納品日"                             '--10
    xSql = xSql & ", CASE WHEN S_振替伝票HF.振替先科目CD <> 0"  '--11
    xSql = xSql & "       THEN S_振替伝票HF.振替先科目CD" 
    xSql = xSql & "       ELSE VM_食材分類別科目_振替先.科目CD" 
    xSql = xSql & "  END AS 振替先科目CD"
    xSql = xSql & ", '' as 振替区分"                           '--12
    xSql = xSql & ", 0 as 伝票発行区分"                        '--13
    xSql = xSql & ", 0 as 発注数量"                            '--14
    xSql = xSql & ", '' as 振替ﾊﾟﾀｰﾝ"                          '--15
    xSql = xSql & ", ISNULL(G_振替F.ﾋﾟｯｷﾝｸﾞ日,'')"             '--16
    xSql = xSql & ", '' as 入荷ID"                             '--17
    if CLng(xintHaisoPtnCd)=-1 then
        xSql = xSql & ", [M_企業食材].[本部配送パターンCD]"    '--18
    else
        xSql = xSql & ", " & xintHaisoPtnCd & ""               '--18
    end if
    xSql = xSql & ", [S_振替伝票HF].[振替日]"                  '--19
    xSql = xSql & ", CASE WHEN S_振替伝票HF.振替元科目CD <> 0"  '--20
    xSql = xSql & "       THEN S_振替伝票HF.振替元科目CD" 
    xSql = xSql & "       ELSE VM_食材分類別科目_振替元.科目CD" 
    xSql = xSql & "  END AS 振替元科目CD"
    xSql = xSql & ", [S_振替伝票HF].[振替元店舗CD]"            '--21
    xSql = xSql & ", [S_振替伝票HF].[振替元部門CD]"            '--22
    xSql = xSql & ", [WK_店舗1].[店舗区分] AS 振替元店舗区分"  '--23
    xSql = xSql & ", [WK_店舗2].[店舗区分] AS 振替先店舗区分"  '--24
    xSql = xSql & ", [WTS_振替伝票MF].[行番号]"                '--25
    If xintNyuryokuHouhou = 1 then
        xSql = xSql & ", 0 AS 枝番"                            '--26
    Else
        xSql = xSql & ", [WTS_振替伝票MF].[枝番号]"            '--26
    End If
    xSql = xSql & "  FROM [S_振替伝票HF]"
    xSql = xSql & "  LEFT JOIN"
    If xintNyuryokuHouhou = 1 then
        xSql = xSql & "    [WTS_振替伝票MF_食材] AS WTS_振替伝票MF"
    Else
        xSql = xSql & "    [WTS_振替伝票MF_ﾒﾆｭｰ食材] AS WTS_振替伝票MF"
    End If
    xSql = xSql & "    ON [S_振替伝票HF].[企業CD] = [WTS_振替伝票MF].[企業CD]"
    xSql = xSql & "   AND [WTS_振替伝票MF].[作成日時] = ?" 
    xSql = xSql & "   AND [WTS_振替伝票MF].SESSIONID = ?" 
    Call xParameterList.AddVarchar(apstrStartUpDateTime, 19) '作成日時:Varchar(13)
    Call xParameterList.AddVarchar(Session.SessionID, 20)    'SESSIONID:Varchar(20)
    
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       [M_企業食材]"
    xSql = xSql & "    ON [M_企業食材].[企業CD] = [S_振替伝票HF].[企業CD]"
    xSql = xSql & "   AND [M_企業食材].[企業食材CD] = [WTS_振替伝票MF].[企業食材CD]"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       [M_店舗] As WK_店舗1"
    xSql = xSql & "    ON [S_振替伝票HF].[企業CD] = [WK_店舗1].[企業CD]"
    xSql = xSql & "   AND [S_振替伝票HF].[振替元店舗CD] = [WK_店舗1].[店舗CD]"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       [M_店舗] As WK_店舗2"
    xSql = xSql & "    ON [S_振替伝票HF].[企業CD] = [WK_店舗2].[企業CD]"
    xSql = xSql & "   AND [S_振替伝票HF].[振替先店舗CD] = [WK_店舗2].[店舗CD]"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       [G_振替F] "
    xSql = xSql & "    ON [G_振替F].[企業CD]       = [S_振替伝票HF].[企業CD]"
    xSql = xSql & "   AND [G_振替F].[振替元店舗CD] = [S_振替伝票HF].[振替元店舗CD]"
    xSql = xSql & "   AND [G_振替F].[振替元部門CD] = [S_振替伝票HF].[振替元部門CD]"
    xSql = xSql & "   AND [G_振替F].[振替先店舗CD] = [S_振替伝票HF].[振替先店舗CD]"
    xSql = xSql & "   AND [G_振替F].[振替先部門CD] = [S_振替伝票HF].[振替先部門CD]"
    xSql = xSql & "   AND [G_振替F].[振替伝票番号] = [S_振替伝票HF].[振替伝票番号]"
    xSql = xSql & "   AND CASE WHEN IsNull([G_振替F].[行番号], 0) = 0"
    xSql = xSql & "            THEN [WTS_振替伝票MF].[行番号]"
    xSql = xSql & "            ELSE [G_振替F].[行番号]"
    xSql = xSql & "        END = [WTS_振替伝票MF].[行番号]"
    If xintNyuryokuHouhou <> 1 Then
        xSql = xSql & "   AND CASE WHEN IsNull([G_振替F].[枝番号], 0) = 0"
        xSql = xSql & "            THEN [WTS_振替伝票MF].[枝番号]"
        xSql = xSql & "            ELSE [G_振替F].[枝番号]"
        xSql = xSql & "        END = [WTS_振替伝票MF].[枝番号]"
    End IF
    xSql = xSql & "   AND [G_振替F].[企業食材CD]   = [WTS_振替伝票MF].[企業食材CD]"
    
    '科目変換設定をJOIN
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       VM_食材分類別科目 VM_食材分類別科目_振替元"
    xSql = xSql & "    ON VM_食材分類別科目_振替元.企業CD   = S_振替伝票HF.企業CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替元.店舗CD   = S_振替伝票HF.振替元店舗CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替元.部門CD   = S_振替伝票HF.振替元部門CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替元.大分類CD = M_企業食材.大分類CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替元.中分類CD = M_企業食材.中分類CD"
    xSql = xSql & "   AND S_振替伝票HF.振替元科目CD         = 0"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       VM_食材分類別科目 VM_食材分類別科目_振替先"
    xSql = xSql & "    ON VM_食材分類別科目_振替先.企業CD   = S_振替伝票HF.企業CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替先.店舗CD   = S_振替伝票HF.振替先店舗CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替先.部門CD   = S_振替伝票HF.振替先部門CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替先.大分類CD = M_企業食材.大分類CD"
    xSql = xSql & "   AND VM_食材分類別科目_振替先.中分類CD = M_企業食材.中分類CD"
    xSql = xSql & "   AND S_振替伝票HF.振替先科目CD         = 0"
    xSql = xSql & " WHERE [S_振替伝票HF].[企業CD] = ?"
    xSql = xSql & "   AND [S_振替伝票HF].[振替伝票番号] = ?"
    If apintMeisai_DenpyouBangou = 0 Then
        '-- 新規登録時、振替数量が0のデータは登録しない
        xSql = xSql & "   AND [WTS_振替伝票MF].[振替数量] > 0"
    End If
    
    Call xParameterList.AddNumeric(aflngLogonKigyoCd, 8, 0) 'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xDenpyouNo, 8, 0)        '振替伝票番号:Numeric(8, 0)
	
	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asExecute_FurikaeDenpyou(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xResultCode
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Set xParameterList = Nothing
			Response.Clear  
			Response.Write("SQL_DATA_NONE" & "," & xDenpyouNo)
			' ■■■■■■■■■■
			' ロールバック
			' ■■■■■■■■■■
			objConn.RollbackTrans
			Exit Sub
		Case Else
			Set xParameterList = Nothing
			Response.Clear
			Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR") & "," & xDenpyouNo)
			' ■■■■■■■■■■
			' ロールバック
			' ■■■■■■■■■■
			objConn.RollbackTrans
			Exit Sub
    End Select

	Set xParameterList = Nothing
	
	'--振替区分
	If IsNull(xTempTbl(23,0)) Then
		Response.Clear  
		Response.Write("ERROR" & "," & xDenpyouNo)
		' ■■■■■■■■■■
		' ロールバック
		' ■■■■■■■■■■
		objConn.RollbackTrans
		Exit Sub
	End If
	
	If IsNull(xTempTbl(24,0)) Then
		Response.Clear  
		Response.Write("ERROR" & "," & xDenpyouNo)
		' ■■■■■■■■■■
		' ロールバック
		' ■■■■■■■■■■
		objConn.RollbackTrans
		Exit Sub
	End If
	
    xFurikaeKbn = 1
    If CLng(xTempTbl(23,0)) = 2 Then
        ' 振替元店舗が配送部門だった場合
        xFurikaeKbn = 0
    Else 
        If CLng(xTempTbl(24,0)) = 2 Then
            xFurikaeKbn = 0
        End If
    End If
    
    xFurikaePattern = "0"
    '--振替ﾊﾟﾀｰﾝ
    Select Case CLng(xTempTbl(23,0))
        Case 0
            Select Case CLng(xTempTbl(24,0))
                Case 0
                    xFurikaePattern = "0"
                Case 1
                    xFurikaePattern = "2"
                Case 2
                    xFurikaePattern = "2"
            End Select
        Case 1
            Select Case CLng(xTempTbl(24,0))
                Case 0
                    xFurikaePattern = "1"
                Case 1
                    xFurikaePattern = "0"
                Case 2
                    xFurikaePattern = "0"
            End Select
        Case 2
            Select Case CLng(xTempTbl(24,0))
                Case 0
                    xFurikaePattern = "1"
                Case 1
                    xFurikaePattern = "0"
                Case 2
                    xFurikaePattern = "0"
            End Select
    End Select
    
    If CLng(xTempCnt) > 0 Then

	    xlngRecordNumber = 0			'-- 再付番の行番号初期値セット
	    xlngWTS_RecordNumber = 0		'-- WKデータ値格納変数初期値セット
	    xlngWTS_RecordNumber_bak = 0	'-- WKデータ値格納変数初期値セット（前回データ）

        For xIdx = 0 To UBound(xTempTbl,2)
            
		    If apintMeisai_DenpyouBangou = 0 Then
	            '-- 新規登録時、振替数量が0のデータは登録しないため行番号を再付番する
	            xlngWTS_RecordNumber = xTempTbl(25,xIdx)

	            If Clng(xlngWTS_RecordNumber) <> Clng(xlngWTS_RecordNumber_bak) Then
	            	xlngRecordNumber = xlngRecordNumber + 1
		        End If
	            
	            xlngWTS_RecordNumber_bak = xTempTbl(25,xIdx)
	        Else
	            '-- 更新時はそのまま登録
	        	xlngRecordNumber = xTempTbl(25,xIdx)
            End If
            
            aglngMotoTenpoCd = xTempTbl(21,xIdx)    ''振替元店舗CD
            aglngMotoBumonCd = xTempTbl(22,xIdx)    ''振替元部門CD
            
            ''入荷予定F.ﾋﾟｯｷﾝｸﾞ日=NULLのとき
            If xTempTbl(16,xIdx) = "" then
                If Not afGetPickingDate(xTempTbl(0,xIdx), xTempTbl(19,xIdx), xTempTbl(16,xIdx)) Then
                    Exit Sub
                End If
            End If
            
            '関数に渡すSQL作成
            xSql = ""
            xSql = xSql & " SELECT "
            xSql = xSql & "'" & xTempTbl(0,xIdx) & "',"     '-- ( 0)企業食材CD
            xSql = xSql & xTempTbl(1,xIdx) & ","            '-- ( 1)振替先店舗CD
            xSql = xSql & xTempTbl(2,xIdx) & ","            '-- ( 2)振替先部門CD
            xSql = xSql & xTempTbl(3,xIdx) & ","            '-- ( 3)振替数量
            xSql = xSql & xTempTbl(4,xIdx) & ","            '-- ( 4)振替単価
            xSql = xSql & xTempTbl(5,xIdx) & ","            '-- ( 5)振替金額
            xSql = xSql & "'" & xTempTbl(6,xIdx) & "',"     '-- ( 6)発注日
            xSql = xSql & xTempTbl(7,xIdx) & ","            '-- ( 7)振替単価
            xSql = xSql & xTempTbl(8,xIdx) & ","            '-- ( 8)振替ID
            xSql = xSql & "0,"                              '-- ( 9)管理番号
            xSql = xSql & "'" & xTempTbl(10,xIdx) & "',"    '-- (10)納品日
            xSql = xSql & xTempTbl(11,xIdx) & ","           '-- (11)振替先科目CD
            xSql = xSql & xFurikaeKbn & ","                 '-- (12)振替区分
            xSql = xSql & "0,"                              '-- (13)伝票発行区分
            xSql = xSql & "'" & xTempTbl(14,xIdx) & "',"    '-- (14)発注数量
            xSql = xSql & "'" & xFurikaePattern & "',"      '-- (15)振替ﾊﾟﾀｰﾝ
            xSql = xSql & "'" & xTempTbl(16,xIdx) & "',"    '-- (16)ﾋﾟｯｷﾝｸﾞ日
            xSql = xSql & "0,"                              '-- (17)入荷ID
            xSql = xSql & xTempTbl(18,xIdx) & ","           '-- (18)本部配送ﾊﾟﾀｰﾝCD
            xSql = xSql & "'" & xTempTbl(19,xIdx) & "',"    '-- (19)振替日
            xSql = xSql & xTempTbl(20,xIdx) & ","           '-- (20)振替元科目CD
            xSql = xSql & xDenpyouNo & ","                  '-- (21)振替伝票番号
            xSql = xSql & xlngRecordNumber & ","            '-- (22)行番号
            xSql = xSql & xTempTbl(26,xIdx)                 '-- (23)枝番号
            If Not afUpdate(xSql,rStat) Then
				Response.Clear  
				Response.Write(rStat & "," & xDenpyouNo)
				' ■■■■■■■■■■
				' ロールバック
				' ■■■■■■■■■■
				objConn.RollbackTrans
				Exit Sub
            End If
        Next
' Add -S- Rev 14.5.21
        Call csDisposeObjRecipeDll  'レシピ展開DLLオブジェクトの解放
' Add -E- Rev 14.5.21
    End If
    
    '在庫締状況チェック（コミット直前）
	If Not afGetZaikoShimeJyokyo(apstrZaikoShimeJyokyoYM_2, apstrZaikoShimeJyokyoStatus_2) Then
		Exit Sub
	End If
	If (apstrZaikoShimeJyokyoYM_1 <> apstrZaikoShimeJyokyoYM_2) Or (apstrZaikoShimeJyokyoStatus_1 <> apstrZaikoShimeJyokyoStatus_2) Then
		Call csOutputLogTxt(err.number, "Main(meisai.asp):在庫締処理中のため更新処理を行えませんでした。時間をおいて再度実行してください。", "Error", "tgf430")
		' ■■■■■■■■■■
		' ロールバック
		' ■■■■■■■■■■
		objConn.RollbackTrans
		Response.Clear()
		Response.Write("ZAIKO_SHIME")
		Exit Sub
	End If

	' ■■■■■■■■■■
	' コミット
	' ■■■■■■■■■■
	objConn.CommitTrans
	
	'--------------------------------------------------
	' 返却ﾃﾞｰﾀ作成
	'--------------------------------------------------
	Response.Clear  
	Response.Write(xStat & "," & xDenpyouNo)
	
End Sub


Function afGetPickingDate(ByVal apstrKigyoSyokuzaiCd, ByVal apstrNouhinbi, ByRef rPickingDay)
'************************************************************************
'*  関数名　　: function afGetPickingDate()
'*  機能概要　: ﾋﾟｯｷﾝｸﾞ日を取得する
'*  引数　　　: 企業食材CD, 納品日, ﾋﾟｯｷﾝｸﾞ日
'*  戻り値　　: 正常時: True
'*            : 異常時: False
'*  備考　　　: 
'*  更新履歴　: Rev 13.11.19 新規作成 by 成尾
'*            : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim	xSql
	Dim xJoinSql
	Dim	xTikuCd
	Dim	xPickingDay

    Dim xResultCode

    afGetPickingDate = False

	' 基本はﾋﾟｯｷﾝｸﾞ日は納品日と同日
	rPickingDay = apstrNouhinbi

	' Join用のクエリ部分を作成
	xJoinSql = "select * from M_企業食材 "
	xJoinSql = xJoinSql & " where 企業CD = " & aflngLogonKigyoCd
	xJoinSql = xJoinSql & " and 企業食材CD = '" & apstrKigyoSyokuzaiCd & "' "

	' 振替元が配送部門でなければﾋﾟｯｷﾝｸﾞ日は納品日で設定
	xSql = "select 地区CD from M_店舗 "
	xSql = xSql & " where 企業CD = " & aflngLogonKigyoCd
	xSql = xSql & " and 店舗CD = " & afFurikaeMotoTenpoCd

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xTikuCd, "afGetPickingDate(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)

	xPickingDay = 0

    Select Case xResultCode
    Case SQL_SUCCESS

    Case SQL_DATA_NONE
		' 振替元が配送部門で無かった場合はﾋﾟｯｷﾝｸﾞ日はなし
		rPickingDay = ""
        afGetPickingDate = True
        Exit Function
    Case Else
        'SQL_NG
		' データベースエラー発生
 		Response.Clear         
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select


    ' M_配送ﾋﾟｯｷﾝｸﾞ日に店舗で一致するデータがあるか調べる
	xSql = "select M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日 from M_配送ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & " inner join ( " & xJoinSql & " ) M_企業食材 "
	xSql = xSql & " on M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = M_企業食材.企業CD "
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD = M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " where M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = " & aflngLogonKigyoCd
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD = " & afFurikaeMotoTenpoCd
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD = " & aflngSakiTenpoCd
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xPickingDay, "afGetPickingDate(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        ' 取得したﾋﾟｯｷﾝｸﾞ日分納品日から前の日付を計算
		rPickingDay = Format(DateAdd("d", -(CLng(xPickingDay)), apstrNouhinbi), "yyyy/mm/dd")
        afGetPickingDate = True
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		' データベースエラー発生
 		Response.Clear         
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select


	' M_配送ﾋﾟｯｷﾝｸﾞ日に地区で一致するデータがあるか調べる
	xSql = "select M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日 from M_配送ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & " inner join ( " & xJoinSql & " ) M_企業食材 "
	xSql = xSql & " on M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = M_企業食材.企業CD "
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD = M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " where M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = " & aflngLogonKigyoCd
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD = " & afFurikaeMotoTenpoCd
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD = 0 "
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD = " & xTikuCd
	xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xPickingDay, "afGetPickingDate(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        ' 取得したﾋﾟｯｷﾝｸﾞ日分納品日から前の日付を計算
		rPickingDay = Format(DateAdd("d", -(CLng(xPickingDay)), apstrNouhinbi), "yyyy/mm/dd")
        afGetPickingDate = True
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		' データベースエラー発生
 		Response.Clear         
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select


	' M_配送ﾋﾟｯｷﾝｸﾞ日に企業で一致するデータがあるか調べる
	xSql = "select M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日 from M_配送ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & " inner join ( " & xJoinSql & " ) M_企業食材 "
	xSql = xSql & " on M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = M_企業食材.企業CD "
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD = M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " where M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = " & aflngLogonKigyoCd
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD = " & afFurikaeMotoTenpoCd
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD = 0 "
	xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD = 0 "
	xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xPickingDay, "afGetPickingDate(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        ' 取得したﾋﾟｯｷﾝｸﾞ日分納品日から前の日付を計算
		rPickingDay = Format(DateAdd("d", -(CLng(xPickingDay)), apstrNouhinbi), "yyyy/mm/dd")
        afGetPickingDate = True
        Exit Function
    Case SQL_DATA_NONE
		' 念のためクリア
		xPickingDay = 0
    Case Else
        'SQL_NG
		' データベースエラー発生
 		Response.Clear         
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select

    afGetPickingDate = True
End Function


function afGetZaikoControl()
'************************************************************************
'*  関数名　　: function afGetZaikoControl() 
'*  機能概要　: 締日・年月取得
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴  : Rev 13.11.19 新規作成 by 成尾
'*            : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrY
	Dim apstrM
	Dim apstrYM					'在庫F(年月)
    Dim xResultCode
	Dim xParameterList

	afGetZaikoControl = False 
	
    Set xParameterList = New ParameterList
	apstrSQL = " SELECT 締年月,経費科目在庫計上区分,単価計算区分2 FROM M_在庫ｺﾝﾄﾛｰﾙ"
	apstrSQL = apstrSQL & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(apstrSQL, xParameterList, apintKensu, apstrData,"afGetZaikoControl(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Response.Clear  
	    Response.Write("SQL_DATA_NONE")
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
 		Response.Clear         
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select

	agstrShimeNengetsu=apstrData(0,0)
	'今回年月
	if isnull(apstrData(0,0)) or apstrData(0,0) = "" then
		apstrY = Datepart("yyyy",Dateadd("m",-1,agstrGetudo & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",-1,agstrGetudo & "/01")),2)
		apstrYM = apstrY & "/" & apstrM
	else
		apstrY = Datepart("yyyy",Dateadd("m",1,apstrData(0,0) & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrData(0,0) & "/01")),2)
		apstrYM = apstrY & "/" & apstrM
	end if
	agstrKonYM = apstrYM
	'今回締日
	call csGetGetudoDate(agstrKonYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	agstrKonSimeYMD = agstrDate_T
	
	'前回年月
	apstrY = Datepart("yyyy",Dateadd("m",-1,apstrYM & "/01"))
	apstrM = right("00" & Datepart("m",Dateadd("m",-1,apstrYM & "/01")),2)
	agstrZenYM = apstrY & "/" & apstrM
	'前回締日
	call csGetGetudoDate(agstrZenYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	agstrZenSimeYMD = agstrDate_T
	
	'次回年月
	apstrY = Datepart("yyyy",Dateadd("m",1,apstrYM & "/01"))
	apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrYM & "/01")),2)
	agstrJikaiYM = apstrY & "/" & apstrM
	'次回締日
	call csGetGetudoDate(agstrJikaiYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	agstrJikaiSimeYMD = agstrDate_T

	agintKKZKKubun = CLng(apstrData(1,0))         '経費科目在庫計上区分
    agintTKKubun2  = CLng(apstrData(2,0))         '単価計算区分2
	
	afGetZaikoControl = True

End function

function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴  : Rev 13.11.19 新規作成 by 成尾
'*            : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xResultCode
    Dim xParameterList
    	
	afGetHiduke = False
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

    Set xParameterList = New ParameterList	
	'決算月・決算日を抽出
	apstrSQL = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	apstrSQL = apstrSQL & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(apstrSQL, xParameterList, apintKensu, apstrData,"afGetHiduke(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Response.Clear  
	    Response.Write("SQL_DATA_NONE")
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
 		Response.Clear         
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agintGetudoFlg = apstrData(3,0)	              '月度ﾌﾗｸﾞ
	
	'月度を検索
	agstrGetudo = "0000/00"
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	
	afGetHiduke = True

End function

function afGetKessanbi()
'************************************************************************
'*  関数名　　: function afGetKessanbi()
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : Rev 13.11.19 新規作成 by 成尾
'*            : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ
    Dim xResultCode
    Dim xParameterList

    afGetKessanbi = false

    Set xParameterList = New ParameterList	
    '企業マスタからデータ取得
    apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ"
    apstrSQL = apstrSQL & " FROM M_企業"
    apstrSQL = apstrSQL & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(apstrSQL, xParameterList, apintTempDataCnt, apstrTempDataTbl,"afGetKessanbi(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Response.Clear  
	    Response.Write("SQL_DATA_NONE")
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
 		Response.Clear         
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select

    agstrKessanbi = Right("00" & apstrTempDataTbl(0,0),2)       '決算日
    agintGetsudoFlg = apstrTempDataTbl(1,0)                     '月度ﾌﾗｸﾞ
	
	'月度を検索
	agstrGetudo = "0000/00"
	call csGetGetudo(agstrSysDate,agstrKessanbi,agintGetsudoFlg,agstrGetudo)

    afGetKessanbi = True

End Function


Function afGetZaikoShimeJyokyo(ByRef vZaikoShimeJyokyoYM, ByRef vZaikoShimeJyokyoStatus)
'************************************************************************
'*  関数名    : Function afGetZaikoShimeJyokyo()
'*  機能概要  : 在庫締処理状況の取得
'*  引数      : vZaikoShimeJyokyoYM, vZaikoShimeJyokyoStatus
'*  戻り値    : True:正常終了、False:異常終了
'*  備考      : 
'*  更新履歴  : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
    Dim xParameterList
    
	afGetZaikoShimeJyokyo = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "  FROM VG_在庫締最新状況"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)
	'SQL実行
	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl,"afGetZaikoShimeJyokyo(ajax_execute_FurikaeDenpyou.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xResultCode
	
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Set xParameterList = Nothing
			Response.Clear
			Response.Write("SQL_DATA_NONE")
			Exit Function
		Case Else 'SQL_NG
			Set xParameterList = Nothing
			Response.Clear
			Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
			Exit Function
	End Select
	
	vZaikoShimeJyokyoYM     = CStr(xTempTbl(1, 0))
	vZaikoShimeJyokyoStatus = CStr(xTempTbl(2, 0))
	
	'正常終了
	afGetZaikoShimeJyokyo = True
	
End Function

%>

