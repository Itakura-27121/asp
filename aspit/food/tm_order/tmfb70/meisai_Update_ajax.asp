<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- meisai_Update_ajax.asp -->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tmfb70/const.asp"-->
<!--#INCLUDE FILE="../tmfb70/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb70/default_html.asp"-->
<!--#INCLUDE FILE="../tmfb70/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_Update_ajax.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	'■変数宣言
	Dim xstrSysDateTime         'システム日時
	Dim xintDelUpdFlg           '0:更新処理　1:個別設定削除処理
	Dim xintHaisoShimeKbn       '1:配送設定　2:締時間設定
	Dim xintBtnKubun            '0:設定修正ボタン処理　1:個別設定ボタン処理(UPDATE or INSERT)
    Dim xintTenpoKubun          '基本・地区・店舗区分
	Dim xintBumon_CD   		    '配送部門CD
	Dim xintJChiku_CD			'地区CD(上位地区CD)
	Dim xintTenpo_CD            '店舗CD
	Dim xintHaiso_CD			'配送パターンCD
	Dim xstrLeadTimeList        'リードタイム
	Dim xintPickDay             'ピッキング日
	Dim xstrSP_HoliDayList      '特殊休日設定
    Dim xintKyugyoVal           '祝祭日休業設定
    Dim xstrShimejikanList      '締時間リスト
    Dim xintTuikaHaiso_Kbn      '追加配送区分(0:通常配送　1:追加配送)
	Dim xstrTuikaTbl_Name       'テーブル付加名称(通常配送:""　追加配送:"_追加")
    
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
	Call asMeisai_Update_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
	Case P_CON_LAYER_DELETE_ERROR		'エラー発生
        '明細画面にエラーメッセージを表示
		Response.Write("err")
	Case P_CON_LAYER_UPDATE_SUCCESS	    '更新成功
	    'レイヤーにメッセージを表示
		Call asCreateHtml_CreateMessageHtml("更新が終了しました。<BR><BR>登録内容を確認するには<BR>上の「配送確認カレンダ」を押してください。")
		Response.End
	Case P_CON_LAYER_DELETE_SUCCESS	    '削除成功
	    'レイヤーにメッセージを表示
		Call asCreateHtml_CreateMessageHtml(MSG_INF002)
		Response.End
	Case P_CON_LAYER_RESULT_DATA_NONE	'上位締情報なし
		Response.Write("data_none")
	End Select

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
    apintResult         = P_CON_LAYER_DELETE_ERROR
    xstrSysDateTime     = cfSetDatetime()
    apstrLogName        = cfRequestToCStr("strLogName")
    xintDelUpdFlg       = cfRequestToCInt("intDelUpdFlg", P_CON_MODIFY_FLG_UPDATE)
    xintHaisoShimeKbn   = cfRequestToCInt("intHaisoShimeKbn", P_CON_HAISOSHIME_KBN_HAISO)

	Set objBASP = Server.CreateObject("BASP21")
	If xintDelUpdFlg = 0 Then
	'更新処理
	    If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
	        '配送設定
	        xintBtnKubun        = cfRequestToCInt("intBtnKubun", 0)
	        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
	        xintBumon_CD        = cfRequestToCInt("intBumonCD", 0)
	        xintJChiku_CD       = cfRequestToCInt("intJChikuCD", 0)
	        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
	        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
	        xstrLeadTimeList    = cfRequestToCStr("strLeadTimeList")
	        xintPickDay         = cfRequestToCInt("intPickDay", 0)
	        xstrSP_HoliDayList  = cfRequestToCStr("strSP_HoliDayList")
	        xintKyugyoVal       = cfRequestToCInt("intKyugyoVal", 0)
	    Else
	        '締時間設定(常にデータをDELETE→INSERTするのでxintBtnKubunは不要)
	        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
	        xintBumon_CD        = cfRequestToCLng("intBumonCD", 0)
	        xintJChiku_CD       = cfRequestToCLng("intJChikuCD", 0)
	        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
	        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
	        xstrShimejikanList  = cfRequestToCStr("strShimejikanList")
	    End If
    Else
	'個別設定削除処理
        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
        xintBumon_CD        = cfRequestToCInt("intBumonCD", 0)
        xintJChiku_CD       = cfRequestToCInt("intJChikuCD", 0)
        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
    End If

    xintTuikaHaiso_Kbn      = cfRequestToCInt("intTuikaHaisoKbn", 0)
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '通常配送
        xstrTuikaTbl_Name = ""
    Else
        '追加配送
        xstrTuikaTbl_Name = "_追加"
    End If
    
	Set objBASP = Nothing

End Sub

	
Sub asMeisai_Update_ajaxMain()

    '----------------------------------------------
    '　データ登録処理
    '----------------------------------------------
	If xintDelUpdFlg = P_CON_MODIFY_FLG_UPDATE Then
	'更新処理
        If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
            '配送設定
            If Not (afHaisoUpdateSQL()) Then 
                Exit Sub
            End if
        ELse
            '締時間設定
            If Not (afShimejikanUpdateSQL()) Then 
                Exit Sub
            End if
        End If
    	apintResult = P_CON_LAYER_UPDATE_SUCCESS
    Else
	'個別設定削除処理
        If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
            '配送設定
            If Not (afHaisoDeleteSQL()) Then 
                Exit Sub
            End if
        ELse
            '締時間設定
            If Not (afShimejikanDeleteSQL()) Then 
                Exit Sub
            End if
        End If
    	apintResult = P_CON_LAYER_DELETE_SUCCESS
    End If    
	
End Sub

Function afHaisoUpdateSQL()
'************************************************************************
'*	関数名		: Function afHaisoUpdateSQL()
'*	機能概要	: 配送基本データ更新SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRecCnt
    Dim xIdx
    Dim xarrLeadTime
    Dim xIdName
    Dim xWeek
    Dim xYobi

	afHaisoUpdateSQL = False
    objConn.BeginTrans	            'トランザクション開始

	Set xParameterList = New ParameterList

    '----------------------------------------------
    '　基本配送データ登録処理
    '----------------------------------------------
    xarrLeadTime    = Split(xstrLeadTimeList, vbLf)

    If xintBtnKubun = 0 then
        '設定修正ボタン処理
	    xSql = ""	
        xSql = xSql & "UPDATE [M_配送部門用配送基本2014" & xstrTuikaTbl_Name & "] "
        xSql = xSql & "SET [納品日1] = ? "
        xSql = xSql & "   ,[納品日2] = ? "
        xSql = xSql & "   ,[納品日3] = ? "
        xSql = xSql & "   ,[納品日4] = ? "
        xSql = xSql & "   ,[納品日5] = ? "
        xSql = xSql & "   ,[納品日6] = ? "
        xSql = xSql & "   ,[納品日7] = ? "
        xSql = xSql & "   ,[祝祭日休業設定] = ? "
        xSql = xSql & "   ,[ﾕｰｻﾞID] = ? "
        xSql = xSql & "   ,[更新日付] = ? "
        For xIdx = 0 to 6
            Call xParameterList.AddNumeric(xarrLeadTime(xIdx), 2, 0)	'納品日1～7:Numeric(2, 0)
        Next
        Call xParameterList.AddNumeric(xintKyugyoVal, 1, 0)	            '祝祭日休業設定:Numeric(1, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)

        xSql = xSql & "WHERE [企業CD] = ? "
        xSql = xSql & "AND   [配送部門CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintBumon_CD, 8, 0)		        '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_KIHON Then
            xSql = xSql & "AND   [地区CD] = 0 "
            xSql = xSql & "AND   [店舗CD] = 0 "
        ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
            xSql = xSql & "AND   [地区CD] = ? "
            xSql = xSql & "AND   [店舗CD] = 0 "
            Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		    '地区CD:Numeric(4, 0)
        Else
            xSql = xSql & "AND   [地区CD] = 0 "
            xSql = xSql & "AND   [店舗CD] = ? "
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		    '店舗CD:Numeric(4, 0)
        End If
    Else
        '個別設定ボタン処理
    	xSql = ""	
        xSql = "INSERT INTO [M_配送部門用配送基本2014" & xstrTuikaTbl_Name & "] "
        xSql = xSql & "([企業CD]"
        xSql = xSql & ",[配送部門CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[納品日1] "
        xSql = xSql & ",[納品日2] "
        xSql = xSql & ",[納品日3] "
        xSql = xSql & ",[納品日4] "
        xSql = xSql & ",[納品日5] "
        xSql = xSql & ",[納品日6] "
        xSql = xSql & ",[納品日7] "
        xSql = xSql & ",[祝祭日休業設定] "
        xSql = xSql & ",[ﾕｰｻﾞID] "
        xSql = xSql & ",[更新日付] "
        xSql = xSql & ") VALUES ("
        xSql = xSql & "  ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_CHIKU Then     '地区
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
        Else
            xSql = xSql & ", 0 "
        End If
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
        For xIdx = 0 to 6
            Call xParameterList.AddNumeric(xarrLeadTime(xIdx), 2, 0)	'納品日1～7:Numeric(2, 0)
        Next
        Call xParameterList.AddNumeric(xintKyugyoVal, 1, 0)	            '祝祭日休業設定:Numeric(1, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)
    End If

    'UPDATE・INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoUpdateSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Else
	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
    End If

    xParameterList.Clear()


    '----------------------------------------------
    '　ﾋﾟｯｷﾝｸﾞデータ登録処理
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "DELETE FROM [M_配送ﾋﾟｯｷﾝｸﾞ日" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [配送部門CD] = ? "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
    If xintTenpoKubun = P_CON_KBN_KIHON Then
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
        xSql = xSql & "	AND   [地区CD] = ? "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
    Else
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		'店舗CD:Numeric(4, 0)
    End If

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoUpdateSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Else
	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
    End If

    xParameterList.Clear()

    If xintPickDay <> -1 Then
        'ﾋﾟｯｷﾝｸﾞ日が空白以外
    	xSql = ""	
        xSql = "INSERT INTO [M_配送ﾋﾟｯｷﾝｸﾞ日" & xstrTuikaTbl_Name & "] "
        xSql = xSql & "([企業CD]"
        xSql = xSql & ",[配送部門CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[ﾋﾟｯｷﾝｸﾞ日] "
        xSql = xSql & ",[ﾕｰｻﾞID] "
        xSql = xSql & ",[更新日付] "
        xSql = xSql & ") VALUES ("
        xSql = xSql & "  ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_CHIKU Then     '地区
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
        Else
            xSql = xSql & ", 0 "
        End If
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		    '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintPickDay, 1, 0)	        'ﾋﾟｯｷﾝｸﾞ日:Numeric(1, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	        '更新日付…Varchar(19)

        'INSERT実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoUpdateSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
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

    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '----------------------------------------------
        '　配送休日設定データ登録処理
        '----------------------------------------------
	    xSql = ""	
        xSql = xSql & "DELETE FROM [M_配送部門用配送休日設定] "
        xSql = xSql & "	WHERE [企業CD] = ? "
        xSql = xSql & "	AND   [配送部門CD] = ? "
        xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_KIHON Then
            xSql = xSql & "	AND   [地区CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = 0 "
        ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
            xSql = xSql & "	AND   [地区CD] = ? "
            xSql = xSql & "	AND   [店舗CD] = 0 "
            Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
        Else
            xSql = xSql & "	AND   [地区CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = ? "
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		'店舗CD:Numeric(4, 0)
        End If

        'DELETE実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoUpdateSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
            Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            apintResult = P_CON_LAYER_DELETE_ERROR
            Exit Function
        Else
	        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
        End If

        xParameterList.Clear()

	    For Each xIdName In Split(xstrSP_HoliDayList, vbLf)
            '特殊休日設定でチェックされたID名称から週と曜日を抽出
            xWeek = Mid(xIdName, Len(xIdName) - 2, 1)
            xYobi = Right(xIdName, 1)
            
    	    xSql = ""	
            xSql = "INSERT INTO [M_配送部門用配送休日設定] "
            xSql = xSql & "([企業CD]"
            xSql = xSql & ",[配送部門CD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[地区CD]"
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[第何曜日]"
            xSql = xSql & ",[曜日]"
            xSql = xSql & ",[ﾕｰｻﾞID]"
            xSql = xSql & ",[更新日付]"
            xSql = xSql & ") VALUES ("
            xSql = xSql & "  ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
            If xintTenpoKubun = P_CON_KBN_CHIKU Then     '地区
                xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
            Else
                xSql = xSql & ", 0 "
            End If
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		    '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xWeek, 1, 0)		            '第何曜日:Numeric(1, 0)
            Call xParameterList.AddNumeric(xYobi, 1, 0)		            '曜日:Numeric(1, 0)
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ユーザID…Varchar(8)
            Call xParameterList.AddVarchar(xstrSysDateTime, 19)	        '更新日付…Varchar(19)

            'INSERT実行
            If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoUpdateSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
        	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
	            Set xParameterList = Nothing
	            objConn.RollbackTrans           'ロールバック
	            apintResult = P_CON_LAYER_DELETE_ERROR
	            Exit Function
            Else
	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
            End If
        
	        xParameterList.Clear()
        Next
    End If
    
    objConn.CommitTrans             'コミット

	afHaisoUpdateSQL	= True

End Function


Function afShimejikanUpdateSQL()
'************************************************************************
'*	関数名		: Function afShimejikanUpdateSQL()
'*	機能概要	: 発注締時間データ更新SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRecCnt
    Dim xShimejikanVal
    Dim xIdx

	afShimejikanUpdateSQL = False
    objConn.BeginTrans	            'トランザクション開始

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　発注締時間データ削除処理
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "DELETE FROM [M_発注締時間配送" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [配送部門CD] = ? "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		    '配送パターンCD:Numeric(5, 0)
    If xintTenpoKubun = P_CON_KBN_KIHON Then
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
        xSql = xSql & "	AND   [地区CD] = ? "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
    Else
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		'店舗CD:Numeric(4, 0)
    End If

	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afShimejikanUpdateSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing
		objConn.RollbackTrans           'ロールバック
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Else
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
	End If
	xParameterList.Clear()

    xIdx = 1
	For Each xShimejikanVal In Split(xstrShimejikanList, vbLf)
        '締時間登録
    	xSql = ""	
        xSql = "INSERT INTO [M_発注締時間配送" & xstrTuikaTbl_Name & "] "
        xSql = xSql & "([企業CD]"
        xSql = xSql & ",[配送部門CD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[発注曜日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[当日納品区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[発注締時間]"
        xSql = xSql & ",[ﾕｰｻﾞID]"
        xSql = xSql & ",[更新日付]"
        xSql = xSql & ") VALUES ("
        xSql = xSql & "  ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_CHIKU Then     '地区
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
        Else
            xSql = xSql & ", 0 "
        End If
        If xintTenpoKubun = P_CON_KBN_TENPO Then     '店舗
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		'店舗CD:Numeric(4, 0)
        Else
            xSql = xSql & ", 0 "
        End If
        xSql = xSql & ", ? "
        xSql = xSql & ", '9999/99/99' "
        xSql = xSql & ", 0 "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(xIdx, 1, 0)		                '発注曜日:Numeric(1, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
        Call xParameterList.AddVarchar(xShimejikanVal, 5)	            '発注締時間…Varchar(5)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)

        'INSERT実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afShimejikanUpdateSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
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
	afShimejikanUpdateSQL	= True

End Function


Function afHaisoDeleteSQL()
'************************************************************************
'*	関数名		: Function afHaisoDeleteSQL()
'*	機能概要	: 配送基本データ削除SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRecCnt

	afHaisoDeleteSQL = False
    objConn.BeginTrans	            'トランザクション開始

	Set xParameterList = New ParameterList

    '----------------------------------------------
    '　基本配送データ削除処理
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "DELETE FROM [M_配送部門用配送基本2014" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND   [配送部門CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintBumon_CD, 8, 0)		        '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    If xintTenpoKubun = P_CON_KBN_KIHON Then
        xSql = xSql & "AND   [地区CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
        xSql = xSql & "AND   [地区CD] = ? "
        xSql = xSql & "AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		    '地区CD:Numeric(4, 0)
    Else
        xSql = xSql & "AND   [地区CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		    '店舗CD:Numeric(4, 0)
    End If

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoDeleteSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Else
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
    End If

    xParameterList.Clear()

    '----------------------------------------------
    '　ﾋﾟｯｷﾝｸﾞデータ削除処理
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "DELETE FROM [M_配送ﾋﾟｯｷﾝｸﾞ日" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [配送部門CD] = ? "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
    If xintTenpoKubun = P_CON_KBN_KIHON Then
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
        xSql = xSql & "	AND   [地区CD] = ? "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
    Else
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		'店舗CD:Numeric(4, 0)
    End If

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoDeleteSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Else
	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
    End If

    xParameterList.Clear()
    
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '通常配送時のみ
        '----------------------------------------------
        '　配送休日設定データ削除処理
        '----------------------------------------------
	    xSql = ""	
        xSql = xSql & "DELETE FROM [M_配送部門用配送休日設定] "
        xSql = xSql & "	WHERE [企業CD] = ? "
        xSql = xSql & "	AND   [配送部門CD] = ? "
        xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		    '配送パターンCD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_KIHON Then
            xSql = xSql & "	AND   [地区CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = 0 "
        ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
            xSql = xSql & "	AND   [地区CD] = ? "
            xSql = xSql & "	AND   [店舗CD] = 0 "
            Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
        Else
            xSql = xSql & "	AND   [地区CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = ? "
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		'店舗CD:Numeric(4, 0)
        End If

        'DELETE実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afHaisoDeleteSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
            Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            apintResult = P_CON_LAYER_DELETE_ERROR
            Exit Function
        Else
            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
        End If
    End If

    objConn.CommitTrans             'コミット

	afHaisoDeleteSQL	= True

End Function


Function afShimejikanDeleteSQL()
'************************************************************************
'*	関数名		: Function afShimejikanDeleteSQL()
'*	機能概要	: 発注締時間データ削除SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRecCnt

	afShimejikanDeleteSQL = False
    objConn.BeginTrans	            'トランザクション開始

	Set xParameterList = New ParameterList

    '----------------------------------------------
    '　発注締時間データ削除処理
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "DELETE FROM [M_発注締時間配送" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [配送部門CD] = ? "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintBumon_CD, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		    '配送パターンCD:Numeric(5, 0)
    If xintTenpoKubun = P_CON_KBN_KIHON Then
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_CHIKU Then
        xSql = xSql & "	AND   [地区CD] = ? "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xintJChiku_CD, 4, 0)		'地区CD:Numeric(4, 0)
    Else
        xSql = xSql & "	AND   [地区CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		'店舗CD:Numeric(4, 0)
    End If

	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afShimejikanDeleteSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing
		objConn.RollbackTrans           'ロールバック
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Else
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
	End If

    objConn.CommitTrans             'コミット

	afShimejikanDeleteSQL	= True

End Function

%>
