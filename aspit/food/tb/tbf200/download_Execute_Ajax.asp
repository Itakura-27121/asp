<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->   <%'モニターログ出力用'%>
<!--#INCLUDE FILE="../../tb/common/vbs_common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbf200/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf200/default_dim.asp"-->
<!--#INCLUDE FILE="../tbf200/default_const.asp"-->

<%
'************************************************************************
'*  ファイル名  : downloadExecute_ajax.asp
'*  機能概要    : ダウンロード実行処理
'*  備考        : 
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'*              : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
   	    Err.Raise 9999, , "Session Timeout"
    End If

    '単価テーブル設定対象
    Redim apstrTankaTblSet(2)       '単価テーブル対象を増やしたい場合、配列の添え字を増やす
    apstrTankaTblSet(0) = P_CON_K_PATTERN_KINTAI                    'VTB_給与連携DL_勤怠
    apstrTankaTblSet(1) = P_CON_K_PATTERN_KAIRI                     'VTB_給与連携DL_勤怠_乖離時間
    apstrTankaTblSet(2) = P_CON_K_PATTERN_SHUKEI_OUENTENPOBETU      'VTB_給与連携DL_勤怠_応援店舗別集計
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    
	apstrCreateDate = cfSetDatetime()
	
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrProgramId          = Session("PROCID")
	aplngFcMode				= CLng(Right(apstrProgramId ,1))
	apstrKitenDay			= ""
	apstrShimeDay			= ""
	aplngGatsudoFlg			= 0
	
	'共通引継値取得
    aplngFcMode              = apRequestDataMap.GetLng("hidFcMode", G_CON_FC_MODE_NORMAL)
    apstrKitenDay            = apRequestDataMap.GetStrNullToDefault("hidKitenDay","")
    apstrShimeDay            = apRequestDataMap.GetStrNullToDefault("hidShimeDay","")
    aplngGatsudoFlg          = apRequestDataMap.GetLng("hidGatsudoFlg",0)
	
	'ダウンロード条件
	aplngTargetData		= apRequestDataMap.GetLng("rdoTargetData", P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI)
	aplngSearchJyoken	= apRequestDataMap.GetLng("rdoSearchJyoken", csLoadCookie("rdoSearchJyoken", P_CON_RDO_SEARCH_JOKEN_HIDUKE))
	aplngTargetKikan	= apRequestDataMap.GetLng("rdoTargetKikan", P_CON_RDO_TARGET_KIKAN_RANGE)
	apstrTaishoDateFrom	= apRequestDataMap.GetStrNullToDefault("dateTaishoDateFrom",cfFormatDateYMD(Now))
	apstrTaishoDateTo	= apRequestDataMap.GetStrNullToDefault("dateTaishoDateTo",cfFormatDateYMD(Now))
	apstrKigyo			= apRequestDataMap.GetLng("idKigyoSelector", aplngLogonKigyoCd)
    apstrKigyoName      = apRequestDataMap.GetStrNullToDefault("idKigyoSelectorName", "")
	apstrTenpo			= apRequestDataMap.GetStrNullToDefault("idTenpoSelector",aplngLogonTenpoCd)
    apstrTenpoName      = apRequestDataMap.GetStrNullToDefault("idTenpoSelectorName", "")
	aplngHyojiTaisho	= apRequestDataMap.GetLng("rdoHyojiTaisho", P_CON_RDO_HYOJI_TAISHO_INPUT_TENPO)
	apstrBusho			= apRequestDataMap.GetStr("idBushoSelector")
    apstrBushoName      = apRequestDataMap.GetStrNullToDefault("idBushoSelectorName", "")
	apIsChkShainKubun1	= apRequestDataMap.GetBool("chkShainKubun1")
	apIsChkShainKubun2	= apRequestDataMap.GetBool("chkShainKubun2")
	apIsChkShainKubun3	= apRequestDataMap.GetBool("chkShainKubun3")
	aplngTaishokuDisp	= apRequestDataMap.GetLng("rdoTaishokuDisp", P_CON_RDO_TAISHOKUSHA_DISP_ON)
	apstrKanriKbn1		= apRequestDataMap.GetStr("idKanriKubunSelector")
	apstrKanriKbn1Name	= apRequestDataMap.GetStr("idKanriKubunSelectorName")
	apstrKanriKbn2		= apRequestDataMap.GetStr("idKanriKubunSelector2")
	apstrKanriKbn2Name	= apRequestDataMap.GetStr("idKanriKubunSelector2Name")
	apstrKanriKbn3		= apRequestDataMap.GetStr("idKanriKubunSelector3")
	apstrKanriKbn3Name	= apRequestDataMap.GetStr("idKanriKubunSelector3Name")
	apstrShainCdFrom	= apRequestDataMap.GetStrNullToDefault("txtShainCdFrom", "")
	apstrShainCdTo		= apRequestDataMap.GetStrNullToDefault("txtShainCdTo", "")
	aplngShainCdKbn		= apRequestDataMap.GetLng("rdoShainCdKbn", P_CON_JUGYOIN_CODE_SHITEI_METHOD_RANGE)
	apstrShainName		= apRequestDataMap.GetStrNullToDefault("txtShainName", "")
	aplngShainNameKbn	= apRequestDataMap.GetLng("rdoShainNameKbn", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)    
    apblnDLTaishoDisplay = apRequestDataMap.GetBool("hidDLTaishoDispFlg")
    'DL対象が表示されている場合は値を取得（非表示であればデフォルト値セット）
    aplngDLTaisho                    = cfIIf(apblnDLTaishoDisplay,apRequestDataMap.GetLng("rdoDLTaisho", P_CON_RDO_DOWNLOAD_ALL),P_CON_RDO_DOWNLOAD_ALL)
    apIsChkDLTaisho_Error            = cfIIf(apblnDLTaishoDisplay,apRequestDataMap.GetBool("chkDLTaisho_Error"),False)
    apIsChkDLTaisho_ModifyExist      = cfIIf(apblnDLTaishoDisplay,apRequestDataMap.GetBool("chkDLTaisho_ModifyExist"),False)
    apIsChkDLTaisho_NotExistTimeStamp= cfIIf(apblnDLTaishoDisplay,apRequestDataMap.GetBool("chkDLTaisho_NotExistTimeStamp"),False)
    If aplngTargetData = P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI Then
        aplngDlPattern      = apRequestDataMap.GetLng("selDlPattern_K", 0)
	    apstrDlPatternName	= apRequestDataMap.GetStr("selDlPattern_K_Name")
    Else
        aplngDlPattern      = apRequestDataMap.GetLng("selDlPattern_J", 0)
	    apstrDlPatternName	= apRequestDataMap.GetStr("selDlPattern_J_Name")
    End If

    aplngKintaiPattern  = apRequestDataMap.GetLng("hidKintaiPattern", 0)
	apstrDlFileName		= apRequestDataMap.GetStrNullToDefault("txtDlFileName", "")
	'DLファイル名が空であれば、パターンデフォルトのファイル名を使用する
	If apstrDlFileName = "" Then
		apstrDlFileName = apRequestDataMap.GetStr("hidDlFileName_" & aplngDlPattern)
	End If

	aplngArchiveType	= apRequestDataMap.GetLng("rdoArchiveType", csLoadCookie("rdoArchiveType", P_CON_RDO_ARCHIVE_TYPE_CAB))
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then        
    
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        apstrMessage = MSG_ERR001
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""strShoriId"" : """ & apstrShoriId & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
    Dim xIsFirst
    Dim xIdx   
    
	Call csCollectOperationLog("ダウンロード画面表示")
    
    '--------------------------------------------------
    '  データ取得時アクセスログの出力
    '--------------------------------------------------
    Select Case aplngTargetData
    Case P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI
        Call csWriteAccessLog("勤怠データダウンロード【" & apstrDlPatternName & "】")
    Case P_CON_RDO_TARGET_DATA_JUGYOIN_INFO
        Call csWriteAccessLog("従業員情報【" & apstrDlPatternName & "】")
    Case P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY
        Call csWriteAccessLog("従業員履歴【" & apstrDlPatternName & "】")
    End Select
    
    '--------------------------------------------------
    ' 検索条件等をワークテーブルに登録
    '--------------------------------------------------
    If Not afInsertSearchJyokenToWorkTable() Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' [L_ダウンロードログF]・[L_ダウンロード検索条件F]へ登録
    '--------------------------------------------------
    If Not afInsertLogTable(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    
    '--------------------------------------------------
    ' バッチ処理EXEを実行(対象店舗存在時のみ)
    '--------------------------------------------------
    If Not afExecuteBatch(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
End Sub


Function afInsertLogTable(ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロードログF]・[L_ダウンロード検索条件F]へ登録
'*  引数        : ByRef rstrShoriId  : 処理ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'*              : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempArr
    Dim xSkipFlag
    Dim xIdx
    Dim xName
    Dim xValue
    Dim xHyojijunCnt
    
    afInsertLogTable = False
    
    Set xParameterList = New ParameterList
    '--------------------------------------------------
    ' [L_ダウンロードログF]へ登録
    '--------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_ダウンロードログF] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[ProgramId]"
    xSql = xSql & ",[実行ﾕｰｻﾞID]"
    xSql = xSql & ",[ComType]"
    xSql = xSql & ",[ComCD]"
    xSql = xSql & ",[BrcCD]"
    xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrProgramId, 20)      '<ProgramId, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session("LogonId"), 8)   '<実行ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(apstrComType, 1, 0)      '<ComType, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<BrcCD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 3, 0)                     '<処理ｽﾃｰﾀｽ, numeric(3,0),>
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_ダウンロードログF] WITH(NOLOCK) "
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    '--------------------------------------------------
    ' [L_ダウンロード検索条件F]へ登録
    '--------------------------------------------------
    '---対象データ
    xHyojijunCnt = P_CON_HYOJIJUN_TARGET_DATA
	Select Case aplngTargetData
		Case P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI
			xValue = "勤怠実績"
		Case P_CON_RDO_TARGET_DATA_JUGYOIN_INFO
			xValue = "従業員情報"
		Case P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY
			xValue = "従業員履歴"
	End Select
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"対象データ",xValue) Then
        Exit Function
    End If

    '---対象期間
    xHyojijunCnt = P_CON_HYOJIJUN_TARGET_KIKAN
	If aplngTargetData = P_CON_RDO_TARGET_DATA_JUGYOIN_INFO Then
		'対象データが従業員情報の場合、指定無しを出力
		xValue = "指定無し"
	Else
		If aplngSearchJyoken = P_CON_RDO_SEARCH_JOKEN_GATSUDO Then
            '月度指定
			If aplngTargetKikan = P_CON_RDO_TARGET_KIKAN_SINGLE Then
				xValue = cfYear(apstrTaishoDateFrom) & "年" & cfMonth(apstrTaishoDateFrom) & "月度"
			Else
				xValue = cfYear(apstrTaishoDateFrom) & "年" & cfMonth(apstrTaishoDateFrom) & "月 ～ " & cfYear(apstrTaishoDateTo) & "年" & cfMonth(apstrTaishoDateTo) & "月"
			End If
		Else
            '日付指定
			If aplngTargetKikan = P_CON_RDO_TARGET_KIKAN_SINGLE Then
				xValue = apstrTaishoDateFrom
			Else
				xValue = apstrTaishoDateFrom & " ～ " & apstrTaishoDateTo
			End If
		End If
	End If

    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"対象期間",xValue) Then
        Exit Function
    End If

    '---企業
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        xHyojijunCnt = P_CON_HYOJIJUN_KIGYO_NAME

        Select Case aplngFcMode
        Case G_CON_FC_MODE_SEE
            xName = "企業(R)"
        Case G_CON_FC_MODE_SER
            xName = "企業(E)"
        End Select

        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,xName,apstrKigyoName) Then
            Exit Function
        End If
    End If
    
    '---店舗
    If Not apblnIsTenpo Then
        xHyojijunCnt = P_CON_HYOJIJUN_TENPO_NAME
        xValue = afGetStrValueForMultiSelectedTenpo()
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"店舗",xValue) Then
            Exit Function
        End If 
    End If

    '---表示対象データ(勤怠実績データ時のみ)
    If aplngTargetData = P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI Then
        xHyojijunCnt = P_CON_HYOJIJUN_HYOJI_TAISHO
	    If aplngHyojiTaisho = P_CON_RDO_HYOJI_TAISHO_SHOZOKU_TENPO Then
		    xValue = "現在の所属店舗"
	    Else
		    xValue = "入力店舗"
	    End If
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"表示対象データ",xValue) Then
            Exit Function
        End If
    End If

    '---部署
    xHyojijunCnt = P_CON_HYOJIJUN_BUSHO_NAME
    xValue = afGetStrValueForMultiSelectedBusho()
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"部署",xValue) Then
        Exit Function
    End If 

    '---従業員区分
    xHyojijunCnt = P_CON_HYOJIJUN_SHAIN_KUBUN
    xValue = ""
	If apIsChkShainKubun1 Then
		xValue = xValue & "社員"
	End If
	If apIsChkShainKubun2 Then
		If xValue <> "" Then
			xValue = xValue & "、"
		End If
		xValue = xValue & "パート"
	End If
	If apIsChkShainKubun3 Then
		If xValue <> "" Then
			xValue = xValue & "、"
		End If
		xValue = xValue & "アルバイト"
	End If
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"従業員区分",xValue) Then
        Exit Function
    End If

    '---退職者
    xHyojijunCnt = P_CON_HYOJIJUN_TAISHOKU_DISP
	If aplngTaishokuDisp = P_CON_RDO_TAISHOKUSHA_DISP_ON Then
		xValue = "表示"
	Else
		xValue = "非表示"
	End If
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"退職者",xValue) Then
        Exit Function
    End If

    '---管理区分
    xHyojijunCnt = P_CON_HYOJIJUN_KANRI_KUBUN
    xValue = afGetStrValueForKanriKubun()
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"管理区分",xValue) Then
        Exit Function
    End If 

    '---従業員コード
    xHyojijunCnt = P_CON_HYOJIJUN_JUGYOIN_CODE
	If aplngShainCdKbn = P_CON_JUGYOIN_CODE_SHITEI_METHOD_VALUE Then
		'値指定の場合
		If apstrShainCdFrom = "" Then
			xValue = "指定無し"
		Else
			xValue = apstrShainCdFrom
		End If
	Else
		'範囲指定の場合
		If apstrShainCdFrom = "" Then
			If apstrShainCdTo = "" Then
				xValue = "指定無し"
			Else
				xValue = "～ " & apstrShainCdTo
			End If
		Else
			If apstrShainCdTo = "" Then
				xValue = apstrShainCdFrom & " ～"
			Else
				xValue = apstrShainCdFrom & " ～ " & apstrShainCdTo
			End If
		End If
	End If

    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"従業員コード",xValue) Then
        Exit Function
    End If
    
    '---氏名
    xHyojijunCnt = P_CON_HYOJIJUN_JUGYOIN_NAME
	If apstrShainName = "" Then
		xValue = "指定無し"
	Else
		Select Case aplngShainNameKbn
			Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
				xValue = apstrShainName & "(曖昧)"
			Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
				xValue = apstrShainName & "(完全一致)"
			Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
				xValue = apstrShainName & "(前方一致)"
			Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
				xValue = apstrShainName & "(後方一致)"
		End Select
	End If
    
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"氏名",xValue) Then
        Exit Function
    End If

    
    '---DL対象
    If apblnDLTaishoDisplay Then
        xHyojijunCnt = P_CON_HYOJIJUN_DL_TAISHO
        xValue = cfIIf(aplngDLTaisho=P_CON_RDO_DOWNLOAD_ALL,"全て","絞り込む")
        If aplngDLTaisho = P_CON_RDO_DOWNLOAD_ERR Then
            Dim arrErrCheckedData
            Set arrErrCheckedData = CreateObject("System.Collections.ArrayList")
        
            If apIsChkDLTaisho_Error             Then arrErrCheckedData.Add "エラー"
            If apIsChkDLTaisho_ModifyExist       Then arrErrCheckedData.Add "修正あり"
            If apIsChkDLTaisho_NotExistTimeStamp Then arrErrCheckedData.Add "打刻なし"
        
            xValue = xValue & "(" & Join(arrErrCheckedData.ToArray(),"、") & ")"

            Set arrErrCheckedData = Nothing
        End If

        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"DL対象",xValue) Then
            Exit Function
        End If
    End If


    '---ダウンロードパターン名
    xHyojijunCnt = P_CON_HYOJIJUN_DL_PATTERN
	xValue = "(" & aplngDlPattern & ")" & apstrDlPatternName
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"DLパターン",xValue) Then
        Exit Function
    End If

    '---DLファイル名
    xHyojijunCnt = P_CON_HYOJIJUN_DL_FILENAME
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"DLファイル名",apstrDLFileName) Then
        Exit Function
    End If
    xHyojijunCnt = xHyojijunCnt + 1
    
    '---圧縮形式
    xHyojijunCnt = P_CON_HYOJIJUN_ARCHIVE_TYPE
    Select Case aplngArchiveType
    Case P_CON_RDO_ARCHIVE_TYPE_CAB
        xValue = "CAB形式"
    Case P_CON_RDO_ARCHIVE_TYPE_ZIP
        xValue = "ZIP形式"
    Case Else
        xValue = "非圧縮"
    End Select
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"圧縮形式",xValue) Then
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afInsertLogTable = True
    
End Function


Function afGetStrValueForMultiSelectedTenpo()
'************************************************************************
'*  関数名      : Function afGetStrValueForMultiSelectedTenpo
'*  機能概要    : [L_ダウンロード検索条件F].[検索条件値]へのセット文字列の生成(店舗名)
'*  引数        : 無し
'*  戻り値      : 生成文字列
'*  備考        :
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xParameterList
    
    Set xParameterList = New ParameterList

	afGetStrValueForMultiSelectedTenpo = ""
	xSql = ""
	xSql = xSql & "SELECT WK_名称.名称 + CASE WHEN WK_件数.件数 = 0 THEN '' ELSE ' 他' + WK_件数.件数 + '店舗' END"
	xSql = xSql & "  FROM (SELECT TOP 1 M_店舗.店舗名称 AS 名称"
	xSql = xSql & "          FROM WTB_給与連携DL対象店舗 WITH(NOLOCK) "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗 WITH(NOLOCK) "
	xSql = xSql & "            ON WTB_給与連携DL対象店舗.選択企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND WTB_給与連携DL対象店舗.選択店舗CD = M_店舗.店舗CD"
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_名称"
	xSql = xSql & "     , (SELECT Convert(varchar,COUNT(*)-1) AS 件数"
	xSql = xSql & "          FROM WTB_給与連携DL対象店舗 WITH(NOLOCK) "
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_件数"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetStrValueForMultiSelectedTenpo(download_Execute_Ajax.asp.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
			afGetStrValueForMultiSelectedTenpo = Trim(CStr(xTempTbl(0, 0)))
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
    End Select

    Set xParameterList = Nothing

End Function

Function afGetStrValueForMultiSelectedBusho()
'************************************************************************
'*  関数名      : Function afGetStrValueForMultiSelectedBusho
'*  機能概要    : [L_ダウンロード検索条件F].[検索条件値]へのセット文字列の生成(部署名)
'*  引数        : 無し
'*  戻り値      : 生成文字列
'*  備考        :
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xParameterList
    
    Set xParameterList = New ParameterList

	afGetStrValueForMultiSelectedBusho = ""
	xSql = ""
	xSql = xSql & "SELECT WK_名称.名称 + CASE WHEN WK_件数.件数 = 0 THEN '' ELSE ' 他' + WK_件数.件数 + '部署' END"
	xSql = xSql & "  FROM (SELECT TOP 1 M_部署.部署名称 AS 名称"
	xSql = xSql & "          FROM WTB_給与連携DL対象部署 WITH(NOLOCK) "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_部署 WITH(NOLOCK) "
	xSql = xSql & "            ON WTB_給与連携DL対象部署.選択企業CD = M_部署.企業CD"
	xSql = xSql & "           AND WTB_給与連携DL対象部署.選択部署CD = M_部署.部署CD"
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_名称"
	xSql = xSql & "     , (SELECT Convert(varchar,COUNT(*)-1) AS 件数"
	xSql = xSql & "          FROM WTB_給与連携DL対象部署 WITH(NOLOCK) "
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_件数"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetStrValueForMultiSelectedBusho(download_Execute_Ajax.asp.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
			afGetStrValueForMultiSelectedBusho = Trim(CStr(xTempTbl(0, 0)))
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
    End Select

    Set xParameterList = Nothing
    
End Function


Function afGetStrValueForKanriKubun()
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロード検索条件F].[検索条件値]へのセット文字列の生成(管理区分)
'*  引数        : 無し
'*  戻り値      : 生成文字列
'*  備考        : 
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xParameterList
    
    Set xParameterList = New ParameterList

	afGetStrValueForKanriKubun = ""
	If apstrKanriKbn1 = "0" And apstrKanriKbn2 = "0" And apstrKanriKbn3 = "0" Then
		afGetStrValueForKanriKubun = "選択無し"
	Else
		xSql = ""
		xSql = xSql & "SELECT 管理区分名称"
		xSql = xSql & "  FROM M_管理区分 WITH(NOLOCK) "
		xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00' + Convert(Varchar, 管理区分CD), 2)"
		xSql = xSql & " IN (?,?,?) "
    	Call xParameterList.AddVarchar(apstrKanriKbn1, 10)      '<管理区分1, varchar(10),>
    	Call xParameterList.AddVarchar(apstrKanriKbn2, 10)      '<管理区分2, varchar(10),>
    	Call xParameterList.AddVarchar(apstrKanriKbn3, 10)      '<管理区分3, varchar(10),>

	    'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetStrValueForKanriKubun(download_Execute_Ajax.asp)", SESSION("PROCID"), apblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			afGetStrValueForKanriKubun = Trim(CStr(xTempTbl(0, 0)))
			If xTempCnt > 1 Then
				afGetStrValueForKanriKubun = afGetStrValueForKanriKubun & "　他" & (xTempCnt - 1) & "管理区分"
			End If
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
            Else
            End If
        End Select
	End If
	
    Set xParameterList = Nothing

End Function


Function afInsertKensakuJokenF(ByVal vShoriId , ByVal vHyojijun , ByVal vName , ByVal vValue)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロード検索条件F]へデータを1件登録
'*  引数        : ByVal vShoriId   : 処理ID
'*              : ByVal vHyojijun  : 表示順
'*              : ByVal vName      : 検索条件名
'*              : ByVal vValue     : 検索条件値
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xSkipFlag
    Dim xParameterList
    Dim xDBResult

    afInsertKensakuJokenF = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "INSERT INTO [L_ダウンロード検索条件F] "
    xSql = xSql & "([処理ID]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[検索条件名]"
    xSql = xSql & ",[検索条件値]"
    xSql = xSql & ") VALUES ("
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(vShoriId, 32, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vHyojijun, 2, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vName, 20)
    xSql = xSql & ",? "
    Call xParameterList.AddVarchar(vValue, 100)
    xSql = xSql & ")"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertKensakuJokenF = True

End Function


Function afInsertSearchJyokenToWorkTable()
'************************************************************************
'*  関数名      : Function afInsertSearchJyokenToWorkTable
'*  機能概要    : 検索条件をワークテーブルに登録する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.5.11 新規作成 by 鈴木
'*              : Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*              : Rev 13.9.5   勤怠連携DL項目追加対応（汎用）FCｼﾞｰ、FCｻﾞｰ、SVRで複数企業指定時の単価1～4時間が0になるバグ対応 by 吉村
'*              : Rev 14.12.5  「20141205 勤怠データDLタイムアウト」バグ修正 by 内田
'*				: Rev 14.12.5  勤怠改修４次 by 内田
'*				: Rev 15.5.22  No.15_013 勤怠データダウンロード（応援人件費） by 江崎
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*              : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*           	: Rev 16.10.24  No.16_018 アマノタイムプロ連携(#240)(当関数をAjax処理へ移行) by 藤本
'*              : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************
Dim xSql
Dim xParameterList
Dim xstrTaishoKikan_F	    '対象期間From
Dim xstrTaishoKikan_T	    '対象期間To
Dim xstrTaishoKikanPA_F	    '対象期間FromPA
Dim xstrTaishoKikanPA_T	    '対象期間ToPA
Dim xRecCnt
Dim xstrArrTemp
Dim xIdxCnt
Dim xblnTankaTblTaisho      '単価ﾃｰﾌﾞﾙ更新対象ﾁｪｯｸ用
Dim xResultCode

	
	afInsertSearchJyokenToWorkTable = False
	
	'◎ 対象期間From、対象期間To を求めておく
	If aplngTargetData = P_CON_RDO_TARGET_DATA_JUGYOIN_INFO Then
		'対象データが従業員情報の場合、システム日付を入れておく
		xstrTaishoKikan_F   = Left(apstrCreateDate, 10)
		xstrTaishoKikan_T   = Left(apstrCreateDate, 10)
		xstrTaishoKikanPA_F = Left(apstrCreateDate, 10)
		xstrTaishoKikanPA_T = Left(apstrCreateDate, 10)
	Else
		If aplngSearchJyoken = P_CON_RDO_SEARCH_JOKEN_GATSUDO Then
            Select Case aplngKintaiPattern
            Case P_CON_K_PATTERN_SHUKEI , P_CON_K_PATTERN_SHUKEI_NENGETU _
                   , P_CON_K_PATTERN_ZENTEKIYOKBN , P_CON_K_PATTERN_ZENTEKIYOKBN_M , P_CON_K_PATTERN_ZANGYOJIKAN
				'勤怠集計 or 勤怠集計_年月 or 勤怠集計_全適用区分 or 勤怠集計_全適用区分まとめ or 勤怠集計_算出残業時間の場合、"01"日固定
				If aplngTargetKikan = P_CON_RDO_TARGET_KIKAN_SINGLE Then
					xstrTaishoKikan_F   = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
					xstrTaishoKikan_T   = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
					xstrTaishoKikanPA_F = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
					xstrTaishoKikanPA_T = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
				Else
					xstrTaishoKikan_F   = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
					xstrTaishoKikan_T   = cfYear(apstrTaishoDateTo)   & "/" & cfMonth(apstrTaishoDateTo)   & "/01"
					xstrTaishoKikanPA_F = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
					xstrTaishoKikanPA_T = cfYear(apstrTaishoDateTo)   & "/" & cfMonth(apstrTaishoDateTo)   & "/01"
				End If
			Case Else
				Dim xintShimeDay		'締日
				Dim xintGatsudoFlag		'月度フラグ
				Dim xintShimeDayPA		'締日(PA)
				Dim xintGatsudoFlagPA	'月度フラグ(PA)
				Dim xSelStartYMD
				Dim xSelEndYMD
				Dim xstrDummyDay_F
				Dim xstrDummyDay_T
				If Not(afGetKintaiKihonInfo(xintShimeDay, xintGatsudoFlag, xintShimeDayPA, xintGatsudoFlagPA)) Then
					Exit Function
				End If
				
				If aplngTargetKikan = P_CON_RDO_TARGET_KIKAN_SINGLE Then
					'対象期間を取得
					xSelStartYMD = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
					Call csGetGetudoDate(xSelStartYMD, xintShimeDay  , xintGatsudoFlag  , xstrTaishoKikan_F  , xstrTaishoKikan_T)
					Call csGetGetudoDate(xSelStartYMD, xintShimeDayPA, xintGatsudoFlagPA, xstrTaishoKikanPA_F, xstrTaishoKikanPA_T)
				Else
					xSelStartYMD = cfYear(apstrTaishoDateFrom) & "/" & cfMonth(apstrTaishoDateFrom) & "/01"
					xSelEndYMD   = cfYear(apstrTaishoDateTo)   & "/" & cfMonth(apstrTaishoDateTo)   & "/01"
					Call csGetGetudoDate(xSelStartYMD, xintShimeDay  , xintGatsudoFlag  , xstrTaishoKikan_F  , xstrDummyDay_T)
					Call csGetGetudoDate(xSelEndYMD  , xintShimeDay  , xintGatsudoFlag  , xstrDummyDay_F     , xstrTaishoKikan_T)
					Call csGetGetudoDate(xSelStartYMD, xintShimeDayPA, xintGatsudoFlagPA, xstrTaishoKikanPA_F, xstrDummyDay_T)
					Call csGetGetudoDate(xSelEndYMD  , xintShimeDayPA, xintGatsudoFlagPA, xstrDummyDay_F     , xstrTaishoKikanPA_T)
				End If
			End Select
		Else
			If aplngTargetKikan = P_CON_RDO_TARGET_KIKAN_SINGLE Then
				'単日指定の場合
				xstrTaishoKikan_F   = apstrTaishoDateFrom
				xstrTaishoKikan_T   = apstrTaishoDateFrom
				xstrTaishoKikanPA_F = apstrTaishoDateFrom
				xstrTaishoKikanPA_T = apstrTaishoDateFrom
			Else
				'日範囲指定の場合
				xstrTaishoKikan_F   = apstrTaishoDateFrom
				xstrTaishoKikan_T   = apstrTaishoDateTo
				xstrTaishoKikanPA_F = apstrTaishoDateFrom
				xstrTaishoKikanPA_T = apstrTaishoDateTo
			End If
		End If
		
	End If
	
	Set xParameterList = New ParameterList
	
	'-----------------------------------------------
	' WB_給与連携DL対象店舗にデータ登録
	'-----------------------------------------------
	'////////////// DELETE //////////////
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WTB_給与連携DL対象店舗"
	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & "   AND 作成日時  = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>

	'SQL実行    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()

	'////////////// INSERT //////////////
	xSql = ""
	xSql = xSql & "INSERT INTO WTB_給与連携DL対象店舗"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , サーバー名"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 選択企業CD"
	xSql = xSql & "     , 選択店舗CD"
	xSql = xSql & "     ) "
	If apblnIsTenpo Then
		xSql = xSql & " VALUES ("
		xSql = xSql & "   ?"
		xSql = xSql & " , ?"
        xSql = xSql & " , ?"
		xSql = xSql & " , ?"
		xSql = xSql & " , ?"
		xSql = xSql & " , ?"
		xSql = xSql & " , ?"
        Call xParameterList.AddVarchar(apstrSessionId, 20)                      'SESSIONID:varchar(20)
        Call xParameterList.AddVarchar(apstrCreateDate, 19)                     '作成日時:varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名:varchar(20)
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		            '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)		            '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apstrKigyo, 8, 0)                        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apstrTenpo, 4, 0)	                    '店舗CD:Numeric(4, 0)
		xSql = xSql & " )"
	Else
		xSql = xSql & "SELECT ?"
		xSql = xSql & "     , ?"
		xSql = xSql & "     , ?"
        xSql = xSql & "     , ?"
		xSql = xSql & "     , ?"
		xSql = xSql & "     , TMP_店舗.企業CD"
		xSql = xSql & "     , TMP_店舗.店舗CD"
        Call xParameterList.AddVarchar(apstrSessionId, 20)                      'SESSIONID:varchar(20)
        Call xParameterList.AddVarchar(apstrCreateDate, 19)                     '作成日時:varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名:varchar(20)
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		            '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)		            '店舗CD:Numeric(4, 0)

		xSql = xSql & " FROM (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay,  apstrKigyo, apstrTenpo, xParameterList)
		xSql = xSql & ") TMP_店舗"
	End If
	
    'SQL実行    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()

	'-----------------------------------------------
	' WB_給与連携DL対象部署にデータ登録
	'-----------------------------------------------
	'////////////// DELETE //////////////
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WTB_給与連携DL対象部署"
	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & "   AND 作成日時  = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)                      'SESSIONID:varchar(20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)                     '作成日時:varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名:varchar(20)
    
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()

	'////////////// INSERT //////////////
	xSql = ""
	xSql = xSql & "INSERT INTO WTB_給与連携DL対象部署"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , サーバー名"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 選択企業CD"
	xSql = xSql & "     , 選択部署CD"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT ?"
	xSql = xSql & "     , ?"
	xSql = xSql & "     , ?"
	xSql = xSql & "     , ?"
	xSql = xSql & "     , ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)                      'SESSIONID:varchar(20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)                     '作成日時:varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名:varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)		            '店舗CD:Numeric(4, 0)
	xSql = xSql & "     , M_部署.企業CD"
	xSql = xSql & "     , M_部署.部署CD"
	xSql = xSql & "  FROM M_部署 WITH(NOLOCK) "

	xSql = xSql & " WHERE EXISTS ("
	xSql = xSql & "    SELECT 表示企業CD FROM "
	xSql = xSql & cfGetTargetMasterTableName_Param(aplngFcMode) & " WK_企業"
	xSql = xSql & "    WHERE ﾛｸﾞｵﾝ企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		 '企業CD:Numeric(8, 0)
	If aplngFcMode = G_CON_FC_MODE_SVR Then
		xSql = xSql & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'LogonId…Varchar(8)
	End If
	If apstrKigyo <> 0 Then
		'企業が選択されている場合
		xSql = xSql & "           AND 表示企業CD = ?"
        Call xParameterList.AddNumeric(apstrKigyo, 8, 0)	'企業CD:Numeric(8, 0)
	End If
	xSql = xSql & "      AND M_部署.企業CD = WK_企業.表示企業CD "
	xSql = xSql & " )"

	If Left(apstrBusho & ",", 2) <> "0,"  And aplngKintaiPattern <> P_CON_K_PATTERN_SHUKEI_OUENTENPOBETU Then          '給与連携DL_勤怠_応援店舗別集計でない場合(部署コードが非活性となるため)
		'部署が選択されている場合
        xstrArrTemp = Split(Replace(apstrBusho, " ", ""), ",")
		xSql = xSql & "   AND Right('00000000'+Convert(varchar,M_部署.企業CD),8) + Right('0000'+Convert(varchar,M_部署.部署CD), 4)"
		xSql = xSql & "        IN ("
        For xIdxCnt = 0 To Ubound(xstrArrTemp)
            If xIdxCnt = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddVarchar(xstrArrTemp(xIdxCnt), 12)            '企業CD+部署CD…Varchar(12)
        Next
		xSql = xSql & ")"
	End If
	
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()
	
	'-----------------------------------------------
	' WB_給与連携DL抽出条件にデータ登録
	'-----------------------------------------------
	'////////////// 削除 //////////////
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WTB_給与連携DL抽出条件"
	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & "   AND 作成日時  = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)                      'SESSIONID:varchar(20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)                     '作成日時:varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名:varchar(20)

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()

	'////////////// 登録 //////////////
	xSql = ""
	xSql = xSql & "INSERT INTO [WTB_給与連携DL抽出条件]"
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[対象ﾃﾞｰﾀ区分]"
	xSql = xSql & ",[対象期間From]"
	xSql = xSql & ",[対象期間To]"
	xSql = xSql & ",[対象期間FromPA]"
	xSql = xSql & ",[対象期間ToPA]"
	xSql = xSql & ",[従業員区分_社員]"
	xSql = xSql & ",[従業員区分_パート]"
	xSql = xSql & ",[従業員区分_アルバイト]"
	xSql = xSql & ",[退職者]"
	xSql = xSql & ",[管理区分]"
	xSql = xSql & ",[管理区分2]"
	xSql = xSql & ",[管理区分3]"
	xSql = xSql & ",[従業員CDFrom]"
	xSql = xSql & ",[従業員CDTo]"
	xSql = xSql & ",[氏名]"
	xSql = xSql & ",[氏名検索条件]"
	xSql = xSql & ",[DLﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[DLﾌｧｲﾙ名]"
	xSql = xSql & ",[圧縮形式]"
	xSql = xSql & ",[表示対象]"
	xSql = xSql & ",[DL対象]"
	xSql = xSql & ",[DL対象_エラー]"
	xSql = xSql & ",[DL対象_修正]"
	xSql = xSql & ",[DL対象_打刻漏れ])"
	xSql = xSql & " VALUES"
	xSql = xSql & ""
	xSql = xSql & "     ( ?"		'<SESSIONID, varchar(20),>
	xSql = xSql & "     , ?"		'<作成日時, varchar(19),>
	xSql = xSql & "     , ?"        '<サーバー名, varchar(20),>
	xSql = xSql & "     , ?"		'<企業CD, numeric(8,0),>
	xSql = xSql & "     , ?"		'<店舗CD, numeric(4,0),>
	xSql = xSql & "     , ?"	    '<対象ﾃﾞｰﾀ区分, numeric(1,0),>
    Call xParameterList.AddVarchar(apstrSessionId, 20)                          'SESSIONID:varchar(20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)                         '作成日時:varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                         'サーバー名:varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) 		            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0) 		            '店舗CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(aplngTargetData, 1, 0)                       '対象ﾃﾞｰﾀ区分:Numeric(1, 0)
	'▽ 対象期間From、対象期間To
	xSql = xSql & "     , ?"		'<対象期間From, varchar(10),>
	xSql = xSql & "     , ?"		'<対象期間To, varchar(10),>
	xSql = xSql & "     , ?"	    '<対象期間FromPA, varchar(10),>
	xSql = xSql & "     , ?"	    '<対象期間ToPA, varchar(10),>
    Call xParameterList.AddVarchar(xstrTaishoKikan_F, 10)   '対象期間From…Varchar(10)
    Call xParameterList.AddVarchar(xstrTaishoKikan_T, 10)   '対象期間To…Varchar(10)
    Call xParameterList.AddVarchar(xstrTaishoKikanPA_F, 10) '対象期間FromPA…Varchar(10)
    Call xParameterList.AddVarchar(xstrTaishoKikanPA_T, 10) '対象期間ToPA…Varchar(10)
	'▽ 従業員区分
	xSql = xSql & "     , ?" 		'<従業員区分_社員, numeric(1,0),>
	xSql = xSql & "     , ?" 		'<従業員区分_パート, numeric(1,0),>
	xSql = xSql & "     , ?" 		'<従業員区分_アルバイト, numeric(1,0),>
    Call xParameterList.AddNumeric(cfIIf(apIsChkShainKubun1,1,0), 1, 0)   '従業員区分_社員…numeric(1,0)
    Call xParameterList.AddNumeric(cfIIf(apIsChkShainKubun2,1,0), 1, 0)   '従業員区分_パート…numeric(1,0)
    Call xParameterList.AddNumeric(cfIIf(apIsChkShainKubun3,1,0), 1, 0)   '従業員区分_アルバイト…numeric(1,0)
	'▽ 退職者
	xSql = xSql & "     , ?"		'<退職者, numeric(1,0),>
    Call xParameterList.AddNumeric(aplngTaishokuDisp, 1, 0)    '退職者:Numeric(1, 0)
	'▽ 管理区分(企業CDを付加してゼロサプレス)
	xSql = xSql & "     , ?"		'<管理区分, varchar(10),>
	xSql = xSql & "     , ?"		'<管理区分2, varchar(10),>
	xSql = xSql & "     , ?"		'<管理区分3, varchar(10),>
    Call xParameterList.AddVarchar(apstrKanriKbn1, 10) '管理区分 …Varchar(10)
    Call xParameterList.AddVarchar(apstrKanriKbn2, 10) '管理区分2…Varchar(10)
    Call xParameterList.AddVarchar(apstrKanriKbn3, 10) '管理区分3…Varchar(10)
	'▽ 従業員CDFrom、To
	xSql = xSql & "     , ?"			'<従業員CDFrom, numeric(8,0),>
    Call xParameterList.AddNumeric(cfNullToDefault(apstrShainCdFrom, "0"), 8, 0)		    '従業員CDFrom:Numeric(8, 0)
	If aplngShainCdKbn = P_CON_JUGYOIN_CODE_SHITEI_METHOD_VALUE Then
		'値指定の場合
		xSql = xSql & " , ?"	        '<従業員CDTo, numeric(8,0),>
        Call xParameterList.AddNumeric(cfNullToDefault(apstrShainCdFrom, "99999999"), 8, 0)	'従業員CDTo:Numeric(8, 0)
	Else
		'範囲指定の場合
		xSql = xSql & " , ?"	        '<従業員CDTo, numeric(8,0),>
        Call xParameterList.AddNumeric(cfNullToDefault(apstrShainCdTo, "99999999"), 8, 0)	'従業員CDTo:Numeric(8, 0)
	End If
	'▽ 氏名、氏名検索条件
	xSql = xSql & "     , ?"			'<氏名, varchar(20),>
	xSql = xSql & "     , ?" 	        '<氏名検索条件, numeric(1,0),>
    Call xParameterList.AddVarchar(apstrShainName, 20) '氏名…Varchar(20)
    '氏名検索条件について、氏名テキストが空だった場合は固定で0をセットする(それ以外はラジオボタンで選んだ値をセット)
    Call xParameterList.AddNumeric(cfIIf(apstrShainName="", 0, aplngShainNameKbn), 1, 0)	'氏名検索条件:Numeric(1, 0)

	'▽ DLﾊﾟﾀｰﾝCD
	xSql = xSql & "     , ?"			'<DLﾊﾟﾀｰﾝCD, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngDlPattern, 4, 0)	'DLﾊﾟﾀｰﾝCD:Numeric(4, 0)

	'▽ DLﾊﾟﾀｰﾝ名
	xSql = xSql & "     , ?"            '<DLﾌｧｲﾙ名, varchar(50),>
    Call xParameterList.AddVarchar(apstrDlFileName, 50)  'DLﾌｧｲﾙ名…Varchar(50)
	
	'▽ 圧縮形式
	xSql = xSql & "     , ?"			'<圧縮形式, numeric(1,0),>
	xSql = xSql & "     , ?"			'<表示対象, numeric(1,0),>)
    Call xParameterList.AddNumeric(aplngArchiveType, 1, 0)	'圧縮形式:Numeric(1, 0)
    Call xParameterList.AddNumeric(aplngHyojiTaisho, 1, 0)	'表示対象:Numeric(1, 0)

	'▽ DL対象
	xSql = xSql & "     , ?"			'<DL対象         , numeric(1,0),>
	xSql = xSql & "     , ?"			'<DL対象_エラー  , numeric(1,0),>)
	xSql = xSql & "     , ?"			'<DL対象_修正    , numeric(1,0),>
	xSql = xSql & "     , ?"			'<DL対象_打刻漏れ, numeric(1,0),>)
    Call xParameterList.AddNumeric(aplngDLTaisho, 1, 0)                                 'DL対象         :Numeric(1, 0)
    Call xParameterList.AddNumeric(cfIIf(apIsChkDLTaisho_Error,1,0), 1, 0)	            'DL対象_エラー  :Numeric(1, 0)
    Call xParameterList.AddNumeric(cfIIf(apIsChkDLTaisho_ModifyExist,1,0), 1, 0)	    'DL対象_修正    :Numeric(1, 0)
    Call xParameterList.AddNumeric(cfIIf(apIsChkDLTaisho_NotExistTimeStamp,1,0), 1, 0)	'DL対象_打刻漏れ:Numeric(1, 0)
	xSql = xSql & "     ) "
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    Set xParameterList = Nothing
    
    '単価テーブル設定対象Viewかどうかのチェック
    xblnTankaTblTaisho = False
    For xIdxCnt = 0 To Ubound(apstrTankaTblSet)
        If apstrTankaTblSet(xIdxCnt) = aplngKintaiPattern Then
            xblnTankaTblTaisho = True
        End If
    Next
    
	If xblnTankaTblTaisho Then
		'単価設定ワークテーブルを登録
		Dim xTargetKigyoListTbl()
		Dim xIdx
		If Not afGetTargetKigyoList(apstrSessionId, apstrCreateDate, xTargetKigyoListTbl) Then
			Exit Function
		End If
		If UBound(xTargetKigyoListTbl, 2) = 0 Then
			If Not cfKintaiCommon_RegistTankaSettingWork(apstrSessionId _
														, apstrCreateDate _
														, xTargetKigyoListTbl(0, 0) _
														, "" _
														, cfIIf(xstrTaishoKikan_F <= xstrTaishoKikanPA_F, xstrTaishoKikan_F, xstrTaishoKikanPA_F) _
														, cfIIf(xstrTaishoKikan_T >= xstrTaishoKikanPA_T, xstrTaishoKikan_T, xstrTaishoKikanPA_T) _
														, False) Then
				apstrMessage = MSG_ERR001
				apstrDetail = "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp):" & err.Description & "単価設定ワークデータ登録エラー"
				Call asErrorLogTxt(apstrDetail)
				Exit Function
			End If
		Else
			Dim xTmpDownload_CreateDate
			xTmpDownload_CreateDate = Left(apstrCreateDate, 18) & "x"
			For xIdx = 0 To UBound(xTargetKigyoListTbl, 2)
				Call asOutputDebugModeLogMessage("cfKintaiCommon_RegistTankaSettingWork : " & apstrSessionId & ", " & xTmpDownload_CreateDate & ", " & xTargetKigyoListTbl(0, xIdx))
				If Not cfKintaiCommon_RegistTankaSettingWork(apstrSessionId _
															, xTmpDownload_CreateDate _
															, xTargetKigyoListTbl(0, xIdx) _
															, "" _
															, cfIIf(xstrTaishoKikan_F <= xstrTaishoKikanPA_F, xstrTaishoKikan_F, xstrTaishoKikanPA_F) _
															, cfIIf(xstrTaishoKikan_T >= xstrTaishoKikanPA_T, xstrTaishoKikan_T, xstrTaishoKikanPA_T) _
															, False) Then
					apstrMessage = MSG_ERR001
					apstrDetail = "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp):" & err.Description & "単価設定ワークデータ登録エラー"
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				End If
				
				If Not afUpdateWmTankaJikanSettei(apstrSessionId, xTmpDownload_CreateDate, apstrServerName , apstrCreateDate) Then
					apstrMessage = MSG_ERR001
					apstrDetail = "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp):" & err.Description & "単価設定ワークデータ登録エラー"
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				End If
			Next
		End If
	
	    '給与連携DL_勤怠_応援店舗別集計の場合
	    If aplngKintaiPattern = P_CON_K_PATTERN_SHUKEI_OUENTENPOBETU Then
	        '-----------------------------------------------
	        ' TMP_給与連携DL適用区分にデータ登録
	        '-----------------------------------------------
	        '////////////// 削除 //////////////
	        Set xParameterList = New ParameterList

	        xSql = ""
	        xSql = xSql & " DELETE [TMP_給与連携DL適用区分]"
	        xSql = xSql & "   FROM [TMP_給与連携DL適用区分]"
	        xSql = xSql & "   LEFT JOIN [WM_単価時間設定]"
	        xSql = xSql & "          ON [TMP_給与連携DL適用区分].[企業CD] = [WM_単価時間設定].[企業CD] "
	        xSql = xSql & "         AND [TMP_給与連携DL適用区分].[年月日] = [WM_単価時間設定].[年月日] "
	        xSql = xSql & "         AND [TMP_給与連携DL適用区分].[店舗CD] = [WM_単価時間設定].[店舗CD] "
	        xSql = xSql & "  WHERE [SESSIONID] = ? "
	        xSql = xSql & "    AND [作成日時]  = ? "
            Call xParameterList.AddVarchar(apstrSessionId, 20)           'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrCreateDate, 19)          '作成日時…Varchar(19)

	        'SQL実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
		            apstrMessage = MSG_ERR001
                Else
		            apstrMessage = MSG_ERR057
                End If
                Set xParameterList = Nothing
		        Exit Function
            End Select

            xParameterList.Clear()

	        '////////////// 登録 //////////////
	        xSql = ""
	        xSql = xSql & " INSERT INTO [TMP_給与連携DL適用区分]"
	        xSql = xSql & "      SELECT [単価時間設定].[年月日]"
	        xSql = xSql & "            ,[単価時間設定].[企業CD]"
	        xSql = xSql & "            ,[単価時間設定].[店舗CD]"
	        xSql = xSql & "            ,[単価時間設定].[適用区分]"
	        xSql = xSql & "            ,[店舗別勤怠設定].[人件費適用区分]"
	        xSql = xSql & "        FROM [WM_単価時間設定] [単価時間設定] WITH(NOLOCK) "
	        xSql = xSql & "   LEFT JOIN [VM_店舗別勤怠設定] [店舗別勤怠設定] WITH(NOLOCK) "
	        xSql = xSql & "          ON [店舗別勤怠設定].[企業CD] = [単価時間設定].[企業CD]"
	        xSql = xSql & "         AND [店舗別勤怠設定].[店舗CD] = [単価時間設定].[店舗CD]"
	        xSql = xSql & "         AND [店舗別勤怠設定].[業態CD] = [単価時間設定].[業態CD]"
	        xSql = xSql & "  WHERE [SESSIONID] = ? "
	        xSql = xSql & "    AND [作成日時]  = ? "
            Call xParameterList.AddVarchar(apstrSessionId, 20)           'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrCreateDate, 19)          '作成日時…Varchar(19)
        	
	        'SQL実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertSearchJyokenToWorkTable(download_Execute_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
		            apstrMessage = MSG_ERR001
                Else
		            apstrMessage = MSG_ERR057
                End If
                Set xParameterList = Nothing
		        Exit Function
            End Select

            Set xParameterList = Nothing
        End If

	End If
    
	'正常終了
	afInsertSearchJyokenToWorkTable = True
	
End Function


Function afGetTargetKigyoList(ByVal vSessionId, ByVal vCreateDate, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetTargetKigyoList
'*	機能概要		: 対象企業リストの取得処理
'*	引数			: ByVal vSessionId：SESSIONID(IN)
'*					: ByVal vCreateDate：作成日時(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.10.24  No.16_018 アマノタイムプロ連携(Ajaxへ関数移動) by 藤本
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xKigyoCd
Dim xIdx
Dim xResultIdx
Dim xResultCode
Dim xParameterList

    Set xParameterList = New ParameterList
    	
	afGetTargetKigyoList = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " [選択企業CD]"
	xStr = xStr & " FROM [WTB_給与連携DL対象店舗] WITH(NOLOCK) "
	xStr = xStr & "  WHERE [SESSIONID] = ? "
	xStr = xStr & "    AND [作成日時]  = ? "
	xStr = xStr & "    AND [ｻｰﾊﾞｰ名]   = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)           'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)          '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)          'サーバー名…varchar(20)
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [選択企業CD]"
	 
    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, xListCnt, rListTbl, "afGetTargetKigyoList(download_Execute_Ajax.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing

	afGetTargetKigyoList = True
	
End Function


Function afGetKintaiKihonInfo(ByRef rintShimeDay, ByRef rintGatsudoFlag, ByRef rintShimeDayPA, ByRef rintGatsudoFlagPA)
'************************************************************************
'*	関数名			: Function afGetKintaiKihon
'*	機能概要		: 勤怠基本マスタデータの取得処理
'*	引数			: ByRef rintShimeDay     :締日(OUT)
'*					: ByRef rintGatsudoFlag  :月度フラグ(OUT)
'*					: ByRef rintShimeDayPA   :締日(PA)(OUT)
'*					: ByRef rintGatsudoFlagPA:月度フラグ(PA)(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.10.24 No.16_018 アマノタイムプロ連携(#240) by 藤本
'************************************************************************
Dim xKigyoCd
Dim xTempCnt
Dim xTempTbl()
Dim xResultCode
	
	afGetKintaiKihonInfo = False
	
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		'店舗ログイン時、自企業かｵｰﾅｰ企業
		xStr = "SELECT"
		xStr = xStr & " (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END) AS 企業CD"
		xStr = xStr & " FROM M_店舗 WITH(NOLOCK) "
		xStr = xStr & " LEFT JOIN M_企業修正 AS ＦＣ設定 WITH(NOLOCK) "
		xStr = xStr & " ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
		xStr = xStr & " WHERE M_店舗.企業CD = " & Session("WK_ComCd")
		xStr = xStr & "   AND M_店舗.店舗CD = " & Session("WK_BrcCd")
	Else
		If aplngFcMode = G_CON_FC_MODE_SEE Then
			'FCｼﾞｰの時、自企業か選択企業
			xStr = "SELECT"
			xStr = xStr & " (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN 企業CD ELSE " & Trim(CStr(Request("idKigyoSelector"))) & " END) AS 企業CD"
			xStr = xStr & " FROM M_企業修正 AS ＦＣ設定 WITH(NOLOCK) "
			xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCd")
		Else
			'自企業
			xStr = ""
			xKigyoCd = Session("wk_ComCd")
		End If
	End If
	
	If xStr <> "" Then

        xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xKigyoCd, "afGetKintaiKihonInfo(download_Execute_Ajax.asp)", SESSION("PROCID"), apblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			'SQL_SUCCESS
        Case SQL_DATA_NONE
			xKigyoCd = Trim(CStr(Request("idKigyoSelector")))
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apstrMessage = MSG_ERR001
            Else
			    apstrMessage = MSG_ERR057
            End If
			Exit Function
        End Select

		If xKigyoCd = "0" Then
			apstrMessage = "月度を選択する場合は企業を選択してください。"
			Exit Function
		End If
	End If
	
	'-----------------------------------------------
	' M_勤怠基本のデータ取得
	'-----------------------------------------------
	xStr = "SELECT 締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WITH(NOLOCK) WHERE 企業CD = " & xKigyoCd

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTempCnt, xTempTbl, "afGetKintaiKihonInfo(download_Execute_Ajax.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintShimeDay      = CLng(Trim(CStr(xTempTbl(0, 0))))
		rintGatsudoFlag   = CLng(Trim(CStr(xTempTbl(1, 0))))
		rintShimeDayPA    = CLng(Trim(CStr(xTempTbl(2, 0))))
		rintGatsudoFlagPA = CLng(Trim(CStr(xTempTbl(3, 0))))
    Case SQL_DATA_NONE
		apstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetKintaiKihonInfo = True
	
End Function


Function afUpdateWmTankaJikanSettei(ByVal vSessionId, ByVal vTmpCreateDate, ByVal vServerName , ByVal vCreateDate)
'************************************************************************
'*  関数名      : Function afUpdateWmTankaJikanSettei
'*  機能概要    : WM_単価時間設定の作成日時を更新する
'*  引数        : ByVal vSessionId    ：SESSIONID（更新条件）(IN)
'*              : ByVal vTmpCreateDate：作成日時（更新条件）(IN)
'*  引数        : ByVal vServerName   ：ｻｰﾊﾞｰ名 （更新条件）(IN)
'*              : ByVal vCreateDate   ：作成日時（新しい値）(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 13.9.5   勤怠連携DL項目追加対応（汎用）FCｼﾞｰ、FCｻﾞｰ、SVRで複数企業指定時の単価1～4時間が0になるバグ対応 by 吉村
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
    Dim xResultCode
    Dim xResultCnt
    Dim xParameterList
	
	afUpdateWmTankaJikanSettei = False

    Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "UPDATE [WM_単価時間設定] SET"
	xSql = xSql & " [作成日時] = ? "
    Call xParameterList.AddVarchar(vCreateDate, 19)          '作成日時…Varchar(19)
	xSql = xSql & "  WHERE [SESSIONID] = ? "
	xSql = xSql & "    AND [作成日時]  = ? "
    Call xParameterList.AddVarchar(vSessionId, 20)           'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(vTmpCreateDate, 19)       '作成日時…Varchar(19)
    
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afUpdateWmTankaJikanSettei(download_Execute_Ajax.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afUpdateWmTankaJikanSettei = True
	
End Function


Function afExecuteBatch(ByVal vstrShoriId)
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理EXEを実行
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TBP210.exe (起動タイプ) (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TBP210\TBP210.exe"
    xExe = xExe & " """ & vstrShoriId & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afExecuteBatch(downloadExecute_ajax.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afExecuteBatch(downloadExecute_ajax.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function
%>
