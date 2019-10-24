<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- copy_Update_ajax.asp -->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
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

<!--#INCLUDE FILE="../tmf870/const.asp"-->
<!--#INCLUDE FILE="../tmf870/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf870/default_html.asp"-->
<!--#INCLUDE FILE="../tmf870/copy_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : copy_Update_ajax.asp
'*  機能概要    : 複写更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	'■変数宣言
	Dim xstrSysDateTime         'システム日時
	Dim xintHaisoShimeKbn       '1:配送設定　2:締時間設定
    Dim xintCopyFromTenpoKbn    '(複写元)企業・営業所・店舗区分
	Dim xlngCopyFromKigyoCD    	'(複写元)企業CD
	Dim xlngCopyFromSEigyoshoCD	'(複写元)営業所CD(仕入先企業CD)
	Dim xintCopyFromTenpoCD     '(複写元)店舗CD
	Dim xintCopyFromHaisoCD		'(複写元)配送パターンCD
	Dim xstrCopyToTenpoKbn      '(複写先)企業・営業所・店舗区分
	Dim xstrCopyToKigyoCD       '(複写先)企業CD
	Dim xstrCopyToSEigyoshoCD   '(複写先)営業所CD(仕入先企業CD)
    Dim xstrCopyToTenpoCD       '(複写先)店舗CD
    Dim xstrCopyToHaisoCD       '(複写先)配送パターンCD

    Dim xarrCopyToKigyoCD
    Dim xarrCopyToSEigyoshoCD
    Dim xarrCopyToTenpoCD
    Dim xarrCopyToHaisoCD
    Dim xCopyToTenpoKbn
    Dim xCopyToKigyoCD
    Dim xCopyToSEigyoshoCD
    Dim xCopyToTenpoCD
    Dim xCopyToHaisoCD
    
	Dim xintCopyHaisoSettei		'配送設定
	Dim xstrCopyTuikaTblName    'テーブル付加名称(通常配送:""　追加配送:"_追加")

	Dim objBASP
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	
On Error Resume Next
	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
	Call asRequestDataSet()

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asCopy_Update_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
	Case P_CON_MEISAI_RESULT_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_RESULT_DATA_NONE	'結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_RESULT_SUCCESS	'更新成功
		Response.Write("success")
	End Select

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
    apintResult         = ""
    xstrSysDateTime     = cfSetDatetime()
    apstrLogName        = cfRequestToCStr("strLogName")
    xintHaisoShimeKbn   = cfRequestToCInt("intHaisoShimeKbn", P_CON_HAISOSHIME_KBN_HAISO)

	Set objBASP = Server.CreateObject("BASP21")

    xintCopyFromTenpoKbn    = cfRequestToCInt("intCopyFromTenpoKbn", 0)
    xlngCopyFromKigyoCD     = cfRequestToCLng("lngCopyFromKigyoCD", 0)
    If xintCopyFromTenpoKbn = P_CON_KBN_EIGYOSHO Then
        xlngCopyFromSEigyoshoCD = cfRequestToCLng("lngCopyFromSEigyoshoCD", 0)
    Else
        '店舗の場合、上位の営業所CDを取得しているので、営業所以外は0とする
        xlngCopyFromSEigyoshoCD = 0
    End If
    xintCopyFromTenpoCD     = cfRequestToCInt("intCopyFromTenpoCD", 0)
    xintCopyFromHaisoCD     = cfRequestToCInt("intCopyFromHaisoCD", 0)
    xstrCopyToTenpoKbn      = cfRequestToCStr("strCopyToTenpoKbn")
    xstrCopyToKigyoCD       = cfRequestToCStr("strCopyToKigyoCD")
    xstrCopyToSEigyoshoCD   = cfRequestToCStr("strCopyToSEigyoshoCD")
    xstrCopyToTenpoCD       = cfRequestToCStr("strCopyToTenpoCD")
    xstrCopyToHaisoCD       = cfRequestToCStr("strCopyToHaisoCD")

	xintCopyHaisoSettei		= cfRequestToCInt("intCopyTuikaHaisoKbn", P_CON_TUJYO_HAISO)
    If xintCopyHaisoSettei = P_CON_TUJYO_HAISO Then
        '通常配送
        xstrCopyTuikaTblName = ""
    Else
        '追加配送
        xstrCopyTuikaTblName = "_追加"
    End If

	Set objBASP = Nothing

End Sub

	
Sub asCopy_Update_ajaxMain()

    '----------------------------------------------
    '　データ登録処理
    '----------------------------------------------
    If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
        '配送設定
        If Not (afHaisoCopyUpdateSQL()) Then 
            Exit Sub
        End if
    ELse
        '締時間設定
        If Not (afShimejikanCopyUpdateSQL()) Then 
            Exit Sub
        End if
    End If
    apintResult = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub

Function afHaisoCopyUpdateSQL()
'************************************************************************
'*	関数名		: Function afHaisoCopyUpdateSQL()
'*	機能概要	: 配送基本データ更新SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRecCnt
    Dim xIdx
    
    Dim xListTblIkomaeCnt
    Dim xListTblIkomae()

	afHaisoCopyUpdateSQL = False
    objConn.BeginTrans	            'トランザクション開始

    xarrCopyToKigyoCD       = Split(xstrCopyToKigyoCD, vbLf)
    xarrCopyToSEigyoshoCD   = Split(xstrCopyToSEigyoshoCD, vbLf)
    xarrCopyToTenpoCD       = Split(xstrCopyToTenpoCD, vbLf)
    xarrCopyToHaisoCD       = Split(xstrCopyToHaisoCD, vbLf)

	Set xParameterList = New ParameterList

    xIdx = 0
	For Each xCopyToTenpoKbn In Split(xstrCopyToTenpoKbn, vbLf)
	
	    xCopyToKigyoCD = xarrCopyToKigyoCD(xIdx)
	    xCopyToHaisoCD = xarrCopyToHaisoCD(xIdx)

        Select case CInt(xCopyToTenpoKbn)
        case P_CON_KBN_KIGYO
    	    '企業
    	    xCopyToSEigyoshoCD  = 0
    	    xCopyToTenpoCD      = 0
	    case P_CON_KBN_EIGYOSHO
    	    '営業所
    	    xCopyToSEigyoshoCD  = xarrCopyToSEigyoshoCD(xIdx)
    	    xCopyToTenpoCD      = 0
    	case P_CON_KBN_TENPO
    	    '店舗
    	    xCopyToSEigyoshoCD  = 0
    	    xCopyToTenpoCD      = xarrCopyToTenpoCD(xIdx)
        End Select	
        
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ
            '----------------------------------------------
            '　移行前企業判定用データ取得
            '----------------------------------------------
            xSql = ""
            xSql = xSql & "	SELECT [企業CD]"
            xSql = xSql & "	FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
            xSql = xSql & "	WHERE [企業CD] = ? "
            xSql = xSql & "	  AND [使用開始日] <= ? "
            Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(Left(xstrSysDateTime, 10), 10)		'システム日付

            Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListTblIkomaeCnt, xListTblIkomae, "afHaisoCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG
	            apintResult = P_CON_MEISAI_RESULT_ERROR
                Exit Function
            Case Else
	            'SQL_SUCCESS
            End Select

            xParameterList.Clear()
        Else
            '移行判定を行わない場合、常に移行前企業として動作する
            xListTblIkomaeCnt = 0
        End If

        '----------------------------------------------
        '　基本配送データ登録処理
        '----------------------------------------------
        '基本配送データ削除
        xSql = ""	
        xSql = xSql & "DELETE FROM [M_配送基本2014" & xstrCopyTuikaTblName & "] "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [営業所CD] = ? "
        xSql = xSql & "AND   [店舗CD] = ? "
        If CInt(xCopyToTenpoKbn) = P_CON_KBN_EIGYOSHO Then
            xSql = xSql & "AND   [営業所CD] <> 0 "
        End If
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xCopyToHaisoCD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)		'営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)		    '店舗CD:Numeric(4, 0)

        'DELTE実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
            Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        Else
	        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
        End If

        xParameterList.Clear()

        '基本配送データ追加
    	xSql = ""	
        xSql = "INSERT INTO [M_配送基本2014" & xstrCopyTuikaTblName & "] "
        xSql = xSql & "([企業CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[納品日1] "
        xSql = xSql & ",[納品日2] "
        xSql = xSql & ",[納品日3] "
        xSql = xSql & ",[納品日4] "
        xSql = xSql & ",[納品日5] "
        xSql = xSql & ",[納品日6] "
        xSql = xSql & ",[納品日7] "
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日1] "
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日2] "
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日3] "
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日4] "
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日5] "
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日6] "
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & ",[祝祭日休業設定] "
        xSql = xSql & ",[ﾕｰｻﾞID] "
        xSql = xSql & ",[更新日付] "
        xSql = xSql & ") SELECT "
        xSql = xSql & "  ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)		'営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)		    '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xCopyToHaisoCD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
        xSql = xSql & ",MHK.[納品日1] "
        xSql = xSql & ",MHK.[納品日2] "
        xSql = xSql & ",MHK.[納品日3] "
        xSql = xSql & ",MHK.[納品日4] "
        xSql = xSql & ",MHK.[納品日5] "
        xSql = xSql & ",MHK.[納品日6] "
        xSql = xSql & ",MHK.[納品日7] "
        If xListTblIkomaeCnt > 0 Then
            '移行完了企業
            xSql = xSql & ",MHK.[ﾋﾟｯｷﾝｸﾞ日1] "
            xSql = xSql & ",MHK.[ﾋﾟｯｷﾝｸﾞ日2] "
            xSql = xSql & ",MHK.[ﾋﾟｯｷﾝｸﾞ日3] "
            xSql = xSql & ",MHK.[ﾋﾟｯｷﾝｸﾞ日4] "
            xSql = xSql & ",MHK.[ﾋﾟｯｷﾝｸﾞ日5] "
            xSql = xSql & ",MHK.[ﾋﾟｯｷﾝｸﾞ日6] "
            xSql = xSql & ",MHK.[ﾋﾟｯｷﾝｸﾞ日7] "
            xSql = xSql & ",MHK.[祝祭日休業設定] "
        Else
            '移行前企業
            xSql = xSql & ",-1 "
            xSql = xSql & ",-1 "
            xSql = xSql & ",-1 "
            xSql = xSql & ",-1 "
            xSql = xSql & ",-1 "
            xSql = xSql & ",-1 "
            xSql = xSql & ",-1 "
            xSql = xSql & ",0 "
        End If
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)
        xSql = xSql & "FROM [M_配送基本2014" & xstrCopyTuikaTblName & "] AS MHK "
        xSql = xSql & "WHERE MHK.[企業CD] = ? "
        xSql = xSql & "  AND MHK.[仕入先CD] = ? "
        xSql = xSql & "  AND MHK.[営業所CD] = ? "
        xSql = xSql & "  AND MHK.[店舗CD] = ? "
        xSql = xSql & "  AND MHK.[配送ﾊﾟﾀｰﾝCD] = ? "
        If CInt(xintCopyFromTenpoKbn) = P_CON_KBN_EIGYOSHO Then
            xSql = xSql & "AND   MHK.[営業所CD] <> 0 "
        End If
        Call xParameterList.AddNumeric(xlngCopyFromKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngCopyFromSEigyoshoCD, 4, 0)	'営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintCopyFromTenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintCopyFromHaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)

        'INSERT実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
            Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        Else
	        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
        End If

        xParameterList.Clear()
        
        If xintCopyHaisoSettei = P_CON_TUJYO_HAISO Then
            '通常配送
            '----------------------------------------------
            '　配送休日設定データ登録処理
            '----------------------------------------------
            '配送休日設定データ削除
            xSql = ""	
            xSql = xSql & "DELETE FROM [M_配送休日設定] "
            xSql = xSql & "WHERE [仕入先CD] = ? "
            xSql = xSql & "AND   [企業CD] = ? "
            xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "AND   [営業所CD] = ? "
            xSql = xSql & "AND   [店舗CD] = ? "
            If CInt(xCopyToTenpoKbn) = P_CON_KBN_EIGYOSHO Then
                xSql = xSql & "AND   [営業所CD] <> 0 "
            End If
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xCopyToHaisoCD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)		'営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)		    '店舗CD:Numeric(4, 0)

            'DELETE実行
            If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                Set xParameterList = Nothing
                objConn.RollbackTrans           'ロールバック
                apintResult = P_CON_LAYER_DELETE_ERROR
                Exit Function
            Else
                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
            End If

            xParameterList.Clear()

            If xListTblIkomaeCnt > 0 Then
                '移行完了企業
                '配送休日設定データ登録
	            xSql = ""	
                xSql = "INSERT INTO [M_配送休日設定] "
                xSql = xSql & "([企業CD]"
                xSql = xSql & ",[仕入先CD]"
                xSql = xSql & ",[営業所CD]"
                xSql = xSql & ",[店舗CD]"
                xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
                xSql = xSql & ",[第何曜日]"
                xSql = xSql & ",[曜日]"
                xSql = xSql & ",[ﾕｰｻﾞID]"
                xSql = xSql & ",[更新日付]"
                xSql = xSql & ") SELECT "
                xSql = xSql & "  ? "
                xSql = xSql & ", ? "
                xSql = xSql & ", ? "
                xSql = xSql & ", ? "
                xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)	    '営業所CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)		    '店舗CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xCopyToHaisoCD, 5, 0)		    '配送パターンCD:Numeric(5, 0)
                xSql = xSql & ", MHS.[第何曜日] "
                xSql = xSql & ", MHS.[曜日] "
                xSql = xSql & ", ? "
                xSql = xSql & ", ? "
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
                Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)
                xSql = xSql & "FROM [M_配送休日設定] AS MHS "
                xSql = xSql & "WHERE MHS.[企業CD] = ? "
                xSql = xSql & "  AND MHS.[仕入先CD] = ? "
                xSql = xSql & "  AND MHS.[営業所CD] = ? "
                xSql = xSql & "  AND MHS.[店舗CD] = ? "
                xSql = xSql & "  AND MHS.[配送ﾊﾟﾀｰﾝCD] = ? "
                If CInt(xintCopyFromTenpoKbn) = P_CON_KBN_EIGYOSHO Then
                    xSql = xSql & "AND   MHS.[営業所CD] <> 0 "
                End If
                Call xParameterList.AddNumeric(xlngCopyFromKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngCopyFromSEigyoshoCD, 4, 0)	'営業所CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintCopyFromTenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintCopyFromHaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)

                'INSERT実行
                If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                    Set xParameterList = Nothing
                    objConn.RollbackTrans           'ロールバック
                    apintResult = P_CON_LAYER_DELETE_ERROR
                    Exit Function
                Else
                    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
                End If
                
                xParameterList.Clear()
            Else
                '移行前企業
                '配送基本データ登録(旧テーブル)
	            xSql = ""	
                If CInt(xCopyToTenpoKbn) = P_CON_KBN_KIGYO Then
                    xSql = xSql & "DELETE FROM [M_配送基本] "
                    xSql = xSql & "WHERE [仕入先CD] = ? "
                    xSql = xSql & "AND   [企業CD] = ? "
                    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                    xSql = xSql & "AND   [当日納品区分] = 0 "
                    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xCopyToHaisoCD, 4, 0)            '配送パターンCD:Numeric(4, 0)
                ElseIf CInt(xCopyToTenpoKbn) = P_CON_KBN_EIGYOSHO Then
                    xSql = xSql & "DELETE FROM [M_配送基本地区] "
                    xSql = xSql & "WHERE [仕入先CD] = ? "
                    xSql = xSql & "AND   [企業CD] = ? "
                    xSql = xSql & "AND   [地区CD] = ? "
                    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                    xSql = xSql & "AND   [当日納品区分] = 0 "
                    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)		'営業所CD:Numeric(4, 0)
                    Call xParameterList.AddNumeric(xCopyToHaisoCD, 4, 0)            '配送パターンCD:Numeric(4, 0)
                Else
                    xSql = xSql & "DELETE FROM [M_配送基本店舗] "
                    xSql = xSql & "WHERE [仕入先CD] = ? "
                    xSql = xSql & "AND   [企業CD] = ? "
                    xSql = xSql & "AND   [店舗CD] = ? "
                    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                    xSql = xSql & "AND   [当日納品区分] = 0 "
                    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)		    '店舗CD:Numeric(4, 0)
                    Call xParameterList.AddNumeric(xCopyToHaisoCD, 4, 0)	        '配送パターンCD:Numeric(4, 0)
                End If

                'DELETE実行
                If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                    Set xParameterList = Nothing
                    objConn.RollbackTrans           'ロールバック
                    apintResult = P_CON_LAYER_DELETE_ERROR
                    Exit Function
                Else
                    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
                End If
                
                xParameterList.Clear()

	            xSql = ""	
                If CInt(xCopyToTenpoKbn) = P_CON_KBN_KIGYO Then
                    xSql = "INSERT INTO [M_配送基本] "
                    xSql = xSql & "([企業CD]"
                    xSql = xSql & ",[仕入先CD]"
                ElseIf CInt(xCopyToTenpoKbn) = P_CON_KBN_EIGYOSHO Then
                    xSql = "INSERT INTO [M_配送基本地区] "
                    xSql = xSql & "([企業CD]"
                    xSql = xSql & ",[仕入先CD]"
                    xSql = xSql & ",[地区CD]"
                Else
                    xSql = "INSERT INTO [M_配送基本店舗] "
                    xSql = xSql & "([企業CD]"
                    xSql = xSql & ",[仕入先CD]"
                    xSql = xSql & ",[店舗CD]"
                End If
                xSql = xSql & ",[当日納品区分]"
                xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
                xSql = xSql & ",[納品日1] "
                xSql = xSql & ",[納品日2] "
                xSql = xSql & ",[納品日3] "
                xSql = xSql & ",[納品日4] "
                xSql = xSql & ",[納品日5] "
                xSql = xSql & ",[納品日6] "
                xSql = xSql & ",[納品日7] "
                xSql = xSql & ",[ﾕｰｻﾞID] "
                xSql = xSql & ",[更新日付] "
                xSql = xSql & ") SELECT "
                xSql = xSql & "  ? "
                xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                If CInt(xCopyToTenpoKbn) = P_CON_KBN_EIGYOSHO Then     '地区CD
                    xSql = xSql & ", ? "
                    Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)	'営業所CD:Numeric(4, 0)
                ElseIf CInt(xCopyToTenpoKbn) = P_CON_KBN_TENPO Then     '店舗CD
                    xSql = xSql & ", ? "
                    Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
                End If
                xSql = xSql & ", 0 "
                xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(xCopyToHaisoCD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
                xSql = xSql & ", CASE WHEN MHK.納品日1 = -1 "
                xSql = xSql & "     THEN 0 "
                xSql = xSql & "     ELSE (((MHK.納品日1 - 14 - 0) * -1) % 7) + 1 "
                xSql = xSql & "     END AS 納品日1 "
                xSql = xSql & ", CASE WHEN MHK.納品日2 = -1 "
                xSql = xSql & "     THEN 0 "
                xSql = xSql & "     ELSE (((MHK.納品日2 - 14 - 1) * -1) % 7) + 1 "
                xSql = xSql & "     END AS 納品日2 "
                xSql = xSql & ", CASE WHEN MHK.納品日3 = -1 "
                xSql = xSql & "     THEN 0 "
                xSql = xSql & "     ELSE (((MHK.納品日3 - 14 - 2) * -1) % 7) + 1 "
                xSql = xSql & "     END AS 納品日3 "
                xSql = xSql & ", CASE WHEN MHK.納品日4 = -1 "
                xSql = xSql & "     THEN 0 "
                xSql = xSql & "     ELSE (((MHK.納品日4 - 14 - 3) * -1) % 7) + 1 "
                xSql = xSql & "     END AS 納品日4 "
                xSql = xSql & ", CASE WHEN MHK.納品日5 = -1 "
                xSql = xSql & "     THEN 0 "
                xSql = xSql & "     ELSE (((MHK.納品日5 - 14 - 4) * -1) % 7) + 1 "
                xSql = xSql & "     END AS 納品日5 "
                xSql = xSql & ", CASE WHEN MHK.納品日6 = -1 "
                xSql = xSql & "     THEN 0 "
                xSql = xSql & "     ELSE (((MHK.納品日6 - 14 - 5) * -1) % 7) + 1 "
                xSql = xSql & "     END AS 納品日6 "
                xSql = xSql & ", CASE WHEN MHK.納品日7 = -1 "
                xSql = xSql & "     THEN 0 "
                xSql = xSql & "     ELSE (((MHK.納品日7 - 14 - 6) * -1) % 7) + 1 "
                xSql = xSql & "     END AS 納品日7 "
                xSql = xSql & ", ? "
                xSql = xSql & ", ? "
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
                Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)
                xSql = xSql & "FROM [M_配送基本2014] AS MHK "
                xSql = xSql & "WHERE MHK.[企業CD] = ? "
                xSql = xSql & "  AND MHK.[仕入先CD] = ? "
                xSql = xSql & "  AND MHK.[営業所CD] = ? "
                xSql = xSql & "  AND MHK.[店舗CD] = ? "
                xSql = xSql & "  AND MHK.[配送ﾊﾟﾀｰﾝCD] = ? "
                If CInt(xintCopyFromTenpoKbn) = P_CON_KBN_EIGYOSHO Then
                    xSql = xSql & "AND   MHK.[営業所CD] <> 0 "
                End If
                Call xParameterList.AddNumeric(xlngCopyFromKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngCopyFromSEigyoshoCD, 4, 0)	'営業所CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintCopyFromTenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintCopyFromHaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)

                'INSERT実行
                If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                    Set xParameterList = Nothing
                    objConn.RollbackTrans           'ロールバック
                    apintResult = P_CON_LAYER_DELETE_ERROR
                    Exit Function
                Else
                    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
                End If
                
                xParameterList.Clear()

            End If
        End If
        
        xIdx = xIdx + 1
    Next

    objConn.CommitTrans             'コミット

	afHaisoCopyUpdateSQL	= True

End Function


Function afShimejikanCopyUpdateSQL()
'************************************************************************
'*	関数名		: Function afShimejikanCopyUpdateSQL()
'*	機能概要	: 発注締時間データ更新SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRecCnt
    Dim xShimejikanVal
    Dim xIdx

	afShimejikanCopyUpdateSQL = False
    objConn.BeginTrans	            'トランザクション開始

    xarrCopyToKigyoCD       = Split(xstrCopyToKigyoCD, vbLf)
    xarrCopyToSEigyoshoCD   = Split(xstrCopyToSEigyoshoCD, vbLf)
    xarrCopyToTenpoCD       = Split(xstrCopyToTenpoCD, vbLf)
    xarrCopyToHaisoCD       = Split(xstrCopyToHaisoCD, vbLf)

	Set xParameterList = New ParameterList
	
    xIdx = 0
	For Each xCopyToTenpoKbn In Split(xstrCopyToTenpoKbn, vbLf)
	
	    xCopyToKigyoCD = xarrCopyToKigyoCD(xIdx)
	    xCopyToHaisoCD = xarrCopyToHaisoCD(xIdx)

        Select case CInt(xCopyToTenpoKbn)
	    case P_CON_KBN_KIGYO
    	    '企業
    	    xCopyToSEigyoshoCD  = 0
    	    xCopyToTenpoCD      = 0
	    case P_CON_KBN_EIGYOSHO
    	    '営業所
    	    xCopyToSEigyoshoCD  = xarrCopyToSEigyoshoCD(xIdx)
    	    xCopyToTenpoCD      = 0
    	case P_CON_KBN_TENPO
    	    '店舗
    	    xCopyToSEigyoshoCD  = 0
    	    xCopyToTenpoCD      = xarrCopyToTenpoCD(xIdx)
        End Select	

        '----------------------------------------------
        '　発注締時間データ登録処理
        '----------------------------------------------
        '発注締時間データ削除
	    xSql = ""	
        xSql = xSql & "DELETE FROM [M_発注締時間" & xstrCopyTuikaTblName & "] "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [営業所CD] = ? "
        xSql = xSql & "AND   [店舗CD] = ? "
        xSql = xSql & "AND   [発注日] = '9999/99/99' "
        xSql = xSql & "AND   [当日納品区分] = 0 "
        If CInt(xCopyToTenpoKbn) = P_CON_KBN_EIGYOSHO Then
            xSql = xSql & "AND   [営業所CD] <> 0 "
        End If
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xCopyToHaisoCD, 5, 0)		    '配送パターンCD:Numeric(5, 0)
        Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)	    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)	        '店舗CD:Numeric(4, 0)

	    'DELETE実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afShimejikanCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		    Set xParameterList = Nothing
		    objConn.RollbackTrans           'ロールバック
		    apintResult = P_CON_LAYER_DELETE_ERROR
		    Exit Function
        Else
            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
	    End If

	    xParameterList.Clear()

        '発注締時間データ登録
    	xSql = ""	
        xSql = "INSERT INTO [M_発注締時間" & xstrCopyTuikaTblName & "] "
        xSql = xSql & "([企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[発注曜日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[当日納品区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[発注締時間]"
        xSql = xSql & ",[ﾕｰｻﾞID]"
        xSql = xSql & ",[更新日付]"
        xSql = xSql & ") SELECT "
        xSql = xSql & "  ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(xCopyToKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xCopyToTenpoCD, 4, 0)		    '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xCopyToSEigyoshoCD, 4, 0)	    '営業所CD:Numeric(4, 0)
        xSql = xSql & ", MHS.[発注曜日] "
        xSql = xSql & ", '9999/99/99' "
        xSql = xSql & ", 0 "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(xCopyToHaisoCD, 5, 0)		    '配送パターンCD:Numeric(5, 0)
        xSql = xSql & ", MHS.[発注締時間] "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)
        xSql = xSql & "FROM [M_発注締時間" & xstrCopyTuikaTblName & "] AS MHS "
        xSql = xSql & "WHERE MHS.[仕入先CD] = ? "
        xSql = xSql & "AND   MHS.[企業CD] = ? "
        xSql = xSql & "AND   MHS.[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   MHS.[営業所CD] = ? "
        xSql = xSql & "AND   MHS.[店舗CD] = ? "
        xSql = xSql & "AND   MHS.[発注日] = '9999/99/99' "
        xSql = xSql & "AND   MHS.[当日納品区分] = 0 "
        If CInt(xintCopyFromTenpoKbn) = P_CON_KBN_EIGYOSHO Then
            xSql = xSql & "AND   MHS.[営業所CD] <> 0 "
        End If
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngCopyFromKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintCopyFromHaisoCD, 5, 0)	    '配送パターンCD:Numeric(5, 0)
        Call xParameterList.AddNumeric(xlngCopyFromSEigyoshoCD, 4, 0)	'営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintCopyFromTenpoCD, 4, 0)	    '店舗CD:Numeric(4, 0)

        'INSERT実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afShimejikanCopyUpdateSQL(copy_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
        	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
	        Set xParameterList = Nothing
	        objConn.RollbackTrans           'ロールバック
	        apintResult = P_CON_LAYER_DELETE_ERROR
	        Exit Function
        Else
            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
        End If
        
	    xParameterList.Clear()
        xIdx = xIdx + 1
    Next
    
	Set xParameterList = Nothing

    objConn.CommitTrans             'コミット
	afShimejikanCopyUpdateSQL	= True

End Function
%>
