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
<!--#INCLUDE FILE="../tmf870/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_Update_ajax.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）

	'tmf870
	Dim xstrSysDateTime         'システム日時
	Dim xintDelUpdFlg           '0:更新処理　1:個別設定削除処理　2:個別設定削除確認処理
	Dim xintHaisoShimeKbn       '1:配送設定　2:締時間設定
	Dim xintBtnKubun            '0:設定修正ボタン処理　1:個別設定ボタン処理
    Dim xintTenpoKubun          '企業・営業所・店舗区分
	Dim xlngEigyosho_CD			'営業所CD(仕入先企業CD)
	Dim xlngKigyo_CD    		'企業CD
	Dim xintTenpo_CD            '店舗CD
	Dim xintHaiso_CD			'配送パターンCD
	Dim xintIkomaeCnt           '0:移行前企業　0以外:移行後企業
	Dim xstrLeadTimeList        'リードタイム
	Dim xstrPickDayList         'ピッキング日
	Dim xstrSP_HoliDayList      '特殊休日設定
    Dim xintKyugyoVal           '祝祭日休業設定
    Dim xstrShimejikanList      '締時間リスト
    Dim xintTuikaHaiso_Kbn      '追加配送区分(0:通常配送　1:追加配送)
	Dim xstrTuikaTbl_Name       'テーブル付加名称(通常配送:""　追加配送:"_追加")

    Dim apListTblHaisoShimejikanCnt     'レコード数
    Dim apListTblHaisoShimejikan()      'ワークテーブルのデータ格納用配列
    Dim xIsExecuteRollBack              'ロールバック処理を実行するかのステータス
    Dim apArrayKihonData(6)             '基本設定を曜日ごとに判定したデータの格納用配列
    Dim apArrayRinjiData(6)             '臨時設定を曜日ごとに判定したデータの格納用配列
    apListTblHaisoShimejikanCnt = 0       
    xIsExecuteRollBack = False
    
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
    Case P_CON_LAYER_RESULT_CHECK_NG    '更新NG
        Response.Write("data_NG" & "/")
        'レイヤーにhidden値を設定
        Call asCreateHtml_CreateAlertMessageHtml(apArrayKihonData, apArrayRinjiData, xintDelUpdFlg)
	End Select

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
    apintResult         = P_CON_LAYER_DELETE_ERROR
    xstrSysDateTime     = cfSetDatetime()
    apstrLogName        = cfRequestToCStr("strLogName")
    xintDelUpdFlg       = cfRequestToCInt("intDelUpdFlg", 0)
    xintHaisoShimeKbn   = cfRequestToCInt("intHaisoShimeKbn", P_CON_HAISOSHIME_KBN_HAISO)

	Set objBASP = Server.CreateObject("BASP21")
	If xintDelUpdFlg = 0 Then
	'更新処理
	    If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
	        '配送設定
	        xintBtnKubun        = cfRequestToCInt("intBtnKubun", 0)
	        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
	        xlngEigyosho_CD     = cfRequestToCLng("lngSEigyoshoCD", 0)
	        xlngKigyo_CD        = cfRequestToCLng("lngKigyoCD", 0)
	        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
	        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
	        xstrLeadTimeList    = cfRequestToCStr("strLeadTimeList")
	        xstrPickDayList     = cfRequestToCStr("strPickDayList")
	        xstrSP_HoliDayList  = cfRequestToCStr("strSP_HoliDayList")
	        xintKyugyoVal       = cfRequestToCInt("intKyugyoVal", 0)
	        xintIkomaeCnt       = cfRequestToCInt("intIkomaeCnt", 0)
	    Else
	        '締時間設定
	        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
	        xlngEigyosho_CD     = cfRequestToCLng("lngSEigyoshoCD", 0)
	        xlngKigyo_CD        = cfRequestToCLng("lngKigyoCD", 0)
	        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
	        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
	        xstrShimejikanList  = cfRequestToCStr("strShimejikanList")
	        xintIkomaeCnt       = cfRequestToCInt("intIkomaeCnt", 0)
	    End If
    Else
	'個別設定削除処理、個別設定削除確認処理
        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
        xlngEigyosho_CD     = cfRequestToCLng("lngSEigyoshoCD", 0)
        xlngKigyo_CD        = cfRequestToCLng("lngKigyoCD", 0)
        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
        xintIkomaeCnt       = cfRequestToCInt("intIkomaeCnt", 0)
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

    'ﾘｰﾄﾞﾀｲﾑと締時間の不正な組み合わせが存在する場合
    If xIsExecuteRollBack Then
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
    End If

    'ワークデータ削除
    If Not (afDeleteWorkDataSQL()) Then
        Exit Sub
    End If
	
End Sub

Function afHaisoUpdateSQL()
'************************************************************************
'*	関数名		: Function afHaisoUpdateSQL()
'*	機能概要	: 配送基本データ更新SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRecCnt
    Dim xIdx
    Dim xarrLeadTime
    Dim xarrPickDay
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
    xarrPickDay     = Split(xstrPickDayList, vbLf)

    If xintBtnKubun = 0 then
        '設定修正ボタン処理
	    xSql = ""	
        xSql = xSql & "UPDATE [M_配送基本2014" & xstrTuikaTbl_Name & "] "
        xSql = xSql & "SET [納品日1] = ? "
        xSql = xSql & "   ,[納品日2] = ? "
        xSql = xSql & "   ,[納品日3] = ? "
        xSql = xSql & "   ,[納品日4] = ? "
        xSql = xSql & "   ,[納品日5] = ? "
        xSql = xSql & "   ,[納品日6] = ? "
        xSql = xSql & "   ,[納品日7] = ? "
        xSql = xSql & "   ,[ﾋﾟｯｷﾝｸﾞ日1] = ? "
        xSql = xSql & "   ,[ﾋﾟｯｷﾝｸﾞ日2] = ? "
        xSql = xSql & "   ,[ﾋﾟｯｷﾝｸﾞ日3] = ? "
        xSql = xSql & "   ,[ﾋﾟｯｷﾝｸﾞ日4] = ? "
        xSql = xSql & "   ,[ﾋﾟｯｷﾝｸﾞ日5] = ? "
        xSql = xSql & "   ,[ﾋﾟｯｷﾝｸﾞ日6] = ? "
        xSql = xSql & "   ,[ﾋﾟｯｷﾝｸﾞ日7] = ? "
        xSql = xSql & "   ,[祝祭日休業設定] = ? "
        xSql = xSql & "   ,[ﾕｰｻﾞID] = ? "
        xSql = xSql & "   ,[更新日付] = ? "
        For xIdx = 0 to 6
            Call xParameterList.AddNumeric(xarrLeadTime(xIdx), 2, 0)	'納品日1～7:Numeric(2, 0)
        Next
        For xIdx = 0 to 6
            Call xParameterList.AddNumeric(xarrPickDay(xIdx), 2, 0)	    'ピッキング日1～7:Numeric(2, 0)
        Next
        Call xParameterList.AddNumeric(xintKyugyoVal, 1, 0)	            '祝祭日休業設定:Numeric(1, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)

        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_KIGYO Then
            xSql = xSql & "AND   [営業所CD] = 0 "
            xSql = xSql & "AND   [店舗CD] = 0 "
        ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
            xSql = xSql & "AND   [営業所CD] = ? "
            xSql = xSql & "AND   [営業所CD] <> 0 "
            xSql = xSql & "AND   [店舗CD] = 0 "
            Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Else
            xSql = xSql & "AND   [営業所CD] = 0 "
            xSql = xSql & "AND   [店舗CD] = ? "
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
        End If
    Else
        '個別設定ボタン処理
    	xSql = ""	
        xSql = "INSERT INTO [M_配送基本2014" & xstrTuikaTbl_Name & "] "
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
        xSql = xSql & ") VALUES ("
        xSql = xSql & "  ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        If xintTenpoKubun = P_CON_KBN_EIGYOSHO Then     '営業所CD
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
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
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        For xIdx = 0 to 6
            Call xParameterList.AddNumeric(xarrLeadTime(xIdx), 2, 0)	'納品日1～7:Numeric(2, 0)
        Next
        For xIdx = 0 to 6
            Call xParameterList.AddNumeric(xarrPickDay(xIdx), 2, 0)	    'ピッキング日1～7:Numeric(2, 0)
        Next
        Call xParameterList.AddNumeric(xintKyugyoVal, 1, 0)	            '祝祭日休業設定:Numeric(1, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)
    End If

    'UPDATE実行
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
    
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '通常配送時のみ
        '----------------------------------------------
        '　配送休日設定データ登録処理
        '----------------------------------------------
	    xSql = ""	
        xSql = xSql & "DELETE FROM [M_配送休日設定] "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        If xintTenpoKubun = P_CON_KBN_KIGYO Then
            xSql = xSql & "AND   [営業所CD] = 0 "
            xSql = xSql & "AND   [店舗CD] = 0 "
        ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
            xSql = xSql & "AND   [営業所CD] = ? "
            xSql = xSql & "AND   [営業所CD] <> 0 "
            xSql = xSql & "AND   [店舗CD] = 0 "
            Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		'営業所CD:Numeric(4, 0)
        Else
            xSql = xSql & "AND   [営業所CD] = 0 "
            xSql = xSql & "AND   [店舗CD] = ? "
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		    '店舗CD:Numeric(4, 0)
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
            xSql = xSql & ") VALUES ("
            xSql = xSql & "  ? "
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            If xintTenpoKubun = P_CON_KBN_EIGYOSHO Then     '営業所CD
                xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
            Else
                xSql = xSql & ", 0 "
            End If
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ", ? "
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xWeek, 1, 0)		                '第何曜日:Numeric(1, 0)
            Call xParameterList.AddNumeric(xYobi, 1, 0)		                '曜日:Numeric(1, 0)
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
            Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)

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
    
        '移行前企業のみ旧テーブル更新
        If xintIkomaeCnt = 0 Then
            xParameterList.Clear()

            '----------------------------------------------
            '　基本配送データ登録処理(旧テーブル)
            '----------------------------------------------
	        xSql = ""	
            If xintTenpoKubun = P_CON_KBN_KIGYO Then
                xSql = xSql & "DELETE FROM [M_配送基本] "
                xSql = xSql & "WHERE [仕入先CD] = ? "
                xSql = xSql & "AND   [企業CD] = ? "
                xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                xSql = xSql & "AND   [当日納品区分] = 0 "
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
            ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
                xSql = xSql & "DELETE FROM [M_配送基本地区] "
                xSql = xSql & "WHERE [仕入先CD] = ? "
                xSql = xSql & "AND   [企業CD] = ? "
                xSql = xSql & "AND   [地区CD] = ? "
                xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                xSql = xSql & "AND   [当日納品区分] = 0 "
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
            Else
                xSql = xSql & "DELETE FROM [M_配送基本店舗] "
                xSql = xSql & "WHERE [仕入先CD] = ? "
                xSql = xSql & "AND   [企業CD] = ? "
                xSql = xSql & "AND   [店舗CD] = ? "
                xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                xSql = xSql & "AND   [当日納品区分] = 0 "
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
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

	        xSql = ""	
            If xintTenpoKubun = P_CON_KBN_KIGYO Then
                xSql = "INSERT INTO [M_配送基本] "
                xSql = xSql & "([企業CD]"
                xSql = xSql & ",[仕入先CD]"
            ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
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
            xSql = xSql & ") VALUES ("
            xSql = xSql & "  ? "
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            If xintTenpoKubun = P_CON_KBN_EIGYOSHO Then     '地区CD
                xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
            ElseIf xintTenpoKubun = P_CON_KBN_TENPO Then     '店舗CD
                xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
            End If
            xSql = xSql & ", 0 "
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
            Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
            For xIdx = 0 to 6
                If xarrLeadTime(xIdx) = "-1" Then
                    Call xParameterList.AddNumeric(0, 2, 0)	                '納品日1～7:Numeric(2, 0)
                Else
                    xYobi = afSelected_YobiGet(xIdx, xarrLeadTime(xIdx)) + 1
                    Call xParameterList.AddNumeric(xYobi, 2, 0)	            '納品日1～7:Numeric(2, 0)
                End If
            Next
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
            Call xParameterList.AddVarchar(xstrSysDateTime, 19)	            '更新日付…Varchar(19)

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

        End If
    End If

    'ストアドプロシージャ[PM_WM_配送締時間設定_仕入先作成]の実行
    If Not afExecuteProcedure_ShimeTime_Setting() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    'ﾘｰﾄﾞﾀｲﾑと発注締時間の組み合わせを取得
    If Not afCheckHaisoShimejikanSQL() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    '不正なデータが存在する場合ロールバック
    If apListTblHaisoShimejikanCnt > 0 Then
        If apListTblHaisoShimejikan(P_CON_COL_L_EXIST_ERROR_DATA,0) = P_CON_SHIMETIME_OVER Then
            xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
        End If
        If xIsExecuteRollBack = P_CON_SHIME_ROLLBACK Then
            '配列の値をhidden値として保持
            asCreateAlertArray()
        End If
            
    End If

    If xIsExecuteRollBack Then
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
    Else
        objConn.CommitTrans             'コミット
    End If

    Set xParameterList = Nothing

    afHaisoUpdateSQL	= True

End Function


Function afShimejikanUpdateSQL()
'************************************************************************
'*	関数名		: Function afShimejikanUpdateSQL()
'*	機能概要	: 発注締時間データ更新SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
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
    xSql = xSql & "DELETE FROM [M_発注締時間" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "AND   [企業CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & "AND   [発注日] = '9999/99/99' "
    xSql = xSql & "AND   [当日納品区分] = 0 "
    If xintTenpoKubun = P_CON_KBN_KIGYO Then
        xSql = xSql & "AND   [営業所CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & "AND   [営業所CD] = ? "
        xSql = xSql & "AND   [営業所CD] <> 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
    Else
        xSql = xSql & "AND   [営業所CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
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
        xSql = "INSERT INTO [M_発注締時間" & xstrTuikaTbl_Name & "] "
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
        xSql = xSql & ") VALUES ("
        xSql = xSql & "  ? "
        xSql = xSql & ", ? "
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        If xintTenpoKubun = P_CON_KBN_EIGYOSHO Then     '営業所CD
            xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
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

    'ストアドプロシージャ[PM_WM_配送締時間設定_仕入先作成]の実行
    If Not afExecuteProcedure_ShimeTime_Setting() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    'ﾘｰﾄﾞﾀｲﾑと発注締時間の組み合わせを取得
    If Not afCheckHaisoShimejikanSQL() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    '不正なデータが存在する場合ロールバック
    If apListTblHaisoShimejikanCnt > 0 Then
        If apListTblHaisoShimejikan(P_CON_COL_L_EXIST_ERROR_DATA,0) = P_CON_SHIMETIME_OVER Then
            xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
        End If
        If xIsExecuteRollBack = P_CON_SHIME_ROLLBACK Then
            '配列の値をhidden値として保持
            asCreateAlertArray()
        End If
            
    End If

    If xIsExecuteRollBack Then
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
    Else
        objConn.CommitTrans             'コミット
    End If

	afShimejikanUpdateSQL	= True

End Function


Function afHaisoDeleteSQL()
'************************************************************************
'*	関数名		: Function afHaisoDeleteSQL()
'*	機能概要	: 配送基本データ削除SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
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
    xSql = xSql & "DELETE FROM [M_配送基本2014" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "AND   [企業CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    If xintTenpoKubun = P_CON_KBN_KIGYO Then
        xSql = xSql & "AND   [営業所CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & "AND   [営業所CD] = ? "
        xSql = xSql & "AND   [営業所CD] <> 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		'営業所CD:Numeric(4, 0)
    Else
        xSql = xSql & "AND   [営業所CD] = 0 "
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
    
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '通常配送時のみ
        '----------------------------------------------
        '　配送休日設定データ登録処理
        '----------------------------------------------
	    xSql = ""	
        xSql = xSql & "DELETE FROM [M_配送休日設定] "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
        If xintTenpoKubun = P_CON_KBN_KIGYO Then
            xSql = xSql & "AND   [営業所CD] = 0 "
            xSql = xSql & "AND   [店舗CD] = 0 "
        ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
            xSql = xSql & "AND   [営業所CD] = ? "
            xSql = xSql & "AND   [営業所CD] <> 0 "
            xSql = xSql & "AND   [店舗CD] = 0 "
            Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		'営業所CD:Numeric(4, 0)
        Else
            xSql = xSql & "AND   [営業所CD] = 0 "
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

        '移行前企業のみ旧テーブル削除
        If xintIkomaeCnt = 0 Then
            xParameterList.Clear()
            
            '----------------------------------------------
            '　基本配送データ削除処理(旧テーブル)
            '----------------------------------------------
	        xSql = ""	
            If xintTenpoKubun = P_CON_KBN_KIGYO Then
                xSql = xSql & "DELETE FROM [M_配送基本] "
                xSql = xSql & "WHERE [仕入先CD] = ? "
                xSql = xSql & "AND   [企業CD] = ? "
                xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                xSql = xSql & "AND   [当日納品区分] = 0 "
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
            ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
                xSql = xSql & "DELETE FROM [M_配送基本地区] "
                xSql = xSql & "WHERE [仕入先CD] = ? "
                xSql = xSql & "AND   [企業CD] = ? "
                xSql = xSql & "AND   [地区CD] = ? "
                xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                xSql = xSql & "AND   [当日納品区分] = 0 "
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
            Else
                xSql = xSql & "DELETE FROM [M_配送基本店舗] "
                xSql = xSql & "WHERE [仕入先CD] = ? "
                xSql = xSql & "AND   [企業CD] = ? "
                xSql = xSql & "AND   [店舗CD] = ? "
                xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                xSql = xSql & "AND   [当日納品区分] = 0 "
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintHaiso_CD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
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
    End If

    'ストアドプロシージャ[PM_WM_配送締時間設定_仕入先作成]の実行
    If Not afExecuteProcedure_ShimeTime_Setting() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    'ﾘｰﾄﾞﾀｲﾑと発注締時間の組み合わせを取得
    If Not afCheckHaisoShimejikanSQL() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    '不正なデータが存在する場合ロールバック
    If apListTblHaisoShimejikanCnt > 0 Then
        If apListTblHaisoShimejikan(P_CON_COL_L_EXIST_ERROR_DATA,0) = P_CON_SHIMETIME_OVER Then
            xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
        End If
        If xIsExecuteRollBack = P_CON_SHIME_ROLLBACK Then
            '配列の値をhidden値として保持
            asCreateAlertArray()
        End If
            
    End If

    If xIsExecuteRollBack Then
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
    Else
        objConn.CommitTrans             'コミット
    End If

	afHaisoDeleteSQL	= True

End Function


Function afShimejikanDeleteSQL()
'************************************************************************
'*	関数名		: Function afShimejikanDeleteSQL()
'*	機能概要	: 発注締時間データ削除SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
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
    xSql = xSql & "DELETE FROM [M_発注締時間" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "AND   [企業CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & "AND   [発注日] = '9999/99/99' "
    xSql = xSql & "AND   [当日納品区分] = 0 "
    If xintTenpoKubun = P_CON_KBN_KIGYO Then
        xSql = xSql & "AND   [営業所CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
    ElseIf xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & "AND   [営業所CD] = ? "
        xSql = xSql & "AND   [営業所CD] <> 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
        Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
    Else
        xSql = xSql & "AND   [営業所CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpo_CD, 4, 0)		        '店舗CD:Numeric(4, 0)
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

    'ストアドプロシージャ[PM_WM_配送締時間設定_仕入先作成]の実行
    If Not afExecuteProcedure_ShimeTime_Setting() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    'ﾘｰﾄﾞﾀｲﾑと発注締時間の組み合わせを取得
    If Not afCheckHaisoShimejikanSQL() Then
        xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
    End If
    '不正なデータが存在する場合ロールバック
    If apListTblHaisoShimejikanCnt > 0 Then
        If apListTblHaisoShimejikan(P_CON_COL_L_EXIST_ERROR_DATA,0) = P_CON_SHIMETIME_OVER Then
            xIsExecuteRollBack = P_CON_SHIME_ROLLBACK
        End If
        If xIsExecuteRollBack = P_CON_SHIME_ROLLBACK Then
            '配列の値をhidden値として保持
            asCreateAlertArray()
        End If
            
    End If

    If xIsExecuteRollBack Then
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
    Else
        objConn.CommitTrans             'コミット
    End If

	afShimejikanDeleteSQL	= True

End Function

Function afExecuteProcedure_ShimeTime_Setting()
'************************************************************************
'*  関数名      : Function afExecuteProcedure_ShimeTime_Setting
'*  機能概要    : ストアドプロシージャ「PM_WM_配送締時間設定_仕入先作成」の実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
Dim xCommand
Dim xErrorCd
	
	afExecuteProcedure_ShimeTime_Setting = False
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PM_WM_配送締時間設定_仕入先作成" & xstrTuikaTbl_Name
		
		'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("varCreateDateTime", 200, 1, 26, xstrSysDateTime)	'作成日時
        .Parameters.Append .CreateParameter("varAspitID", 200, 1, 60, SESSION("AspitID"))	    'AspitID
        .Parameters.Append .CreateParameter("numShiiresakiCode",3,1,,aplngLogonShiiresakiCd)    '仕入先CD
		.Parameters.Append .CreateParameter("numKigyoCode",3,1,,xlngKigyo_CD)                   '企業CD
        .Parameters.Append .CreateParameter("numEigyoshoCode",3,1,,xlngEigyosho_CD)             '営業所CD
		.Parameters.Append .CreateParameter("numTenpoCode",3,1,,xintTenpo_CD)                   '店舗CD
        .Parameters.Append .CreateParameter("numHaisouPatternCode",3,1,,xintHaiso_CD)           '配送パターンCD
		
		'実行
		.Execute
		
	End With
	
	Set xCommand = Nothing
	
	afExecuteProcedure_ShimeTime_Setting = True
	
End Function

Function afCheckHaisoShimejikanSQL()
'************************************************************************
'*	関数名		: Function afCheckHaisoShimejikanSQL()
'*	機能概要	: ﾘｰﾄﾞﾀｲﾑ = 0 かつ 発注締時間が24:00～28:00のデータをチェックする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	Dim xSql
    Dim xIdx
    Dim xIsUseComma
	Dim xParameterList

    xIsUseComma = False

	afCheckHaisoShimejikanSQL = False

	Set xParameterList = New ParameterList
	
	xSql = xSql & " SELECT "

    For xIdx = 1 to 7
        If xIsUseComma Then
            xSql = xSql & ","
        Else
            xIsUseComma = True
        End If

        xSql = xSql & " MAX( "
        xSql = xSql & " CASE WHEN [納品曜日] = ? "
        Call xParameterList.AddNumeric(xIdx, 1, 0)	'納品曜日1～7:Numeric(1, 0)
        xSql = xSql & "     AND [納品日] = '9999/99/99' "
        xSql = xSql & "     AND [リードタイム] = 0 "
        xSql = xSql & "     AND [発注締時間] BETWEEN '00:00' AND '04:00' "
        xSql = xSql & " THEN 1 "
        xSql = xSql & " ELSE 0 "
        xSql = xSql & " END "
        xSql = xSql & " ) AS [基本締時間" & xIdx & "]"
    Next

    For xIdx = 1 to 7
        xSql = xSql & " , MAX( "
        xSql = xSql & "   CASE WHEN [納品曜日] = ? "
        Call xParameterList.AddNumeric(xIdx, 1, 0)	'納品曜日1～7:Numeric(1, 0)
        xSql = xSql & "       AND [納品日] <> '9999/99/99' "
        xSql = xSql & "       AND [リードタイム] = 0 "
        xSql = xSql & "       AND [発注締時間] BETWEEN '00:00' AND '04:00' "
        xSql = xSql & "   THEN 1 "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & "   END "
        xSql = xSql & "   ) AS [臨時締時間" & xIdx & "]"
    Next

	xSql = xSql & "     , MAX(CASE WHEN [リードタイム] = 0 AND [発注締時間] BETWEEN '00:00' AND '04:00' THEN 1 ELSE 0 END ) AS ｴﾗｰﾃﾞｰﾀ存在ﾌﾗｸﾞ "
	xSql = xSql & " FROM "
	xSql = xSql & "     [WM_配送締時間設定_仕入先" & xstrTuikaTbl_Name & "] WITH (NOLOCK) "
	xSql = xSql & " WHERE "
	xSql = xSql & "     [AspitID] = ? "
	xSql = xSql & "     AND [作成日時] = ? "

    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)	        'AspitID …Varchar(60)
    Call xParameterList.AddVarchar(xstrSysDateTime, 26)	            '作成日時…Varchar(26)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblHaisoShimejikanCnt, apListTblHaisoShimejikan, "afCheckHaisoShimejikanSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    	apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Case SQL_DATA_NONE
	    apintResult = P_CON_LAYER_DELETE_ERROR
    Case Else
	    'SQL_SUCCESS
    End Select
        
	Set xParameterList = Nothing

	afCheckHaisoShimejikanSQL	= True

End Function

Sub asCreateAlertArray()
'************************************************************************
'*	関数名		: Function asCreateAlertArray()
'*	機能概要	: アラート文言用の配列を作成する
'*  引数        : 無し
'*  備考        : ﾘｰﾄﾞﾀｲﾑと締時間の不正な組み合わせがある場合のみ使用する
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xIdx
    For xIdx = 0 to 6
        apArrayKihonData(xIdx) = apListTblHaisoShimejikan(xIdx,0)
    Next
    For xIdx = 0 to 6
        apArrayRinjiData(xIdx) = apListTblHaisoShimejikan(xIdx + 7, 0)
    Next

End Sub

Function afDeleteWorkDataSQL()
'************************************************************************
'*	関数名		: Function afDeleteWorkDataSQL()
'*	機能概要	: [WM_配送締時間設定_仕入先]のレコード削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xRecCnt

	afDeleteWorkDataSQL = False

    objConn.BeginTrans	            'トランザクション開始

	Set xParameterList = New ParameterList

	xSql = ""	
    xSql = xSql & " DELETE FROM [WM_配送締時間設定_仕入先" & xstrTuikaTbl_Name & "] "
    xSql = xSql & " WHERE "
	xSql = xSql & "     [AspitID] = ? "
	xSql = xSql & "     AND [作成日時] = ? "

    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)	        'AspitID …Varchar(60)
    Call xParameterList.AddVarchar(xstrSysDateTime, 26)	            '作成日時…Varchar(26)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afDeleteWorkDataSQL(meisai_Update_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Else
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
        objConn.CommitTrans         	'コミット
    End If

    afDeleteWorkDataSQL = True

End Function

%>
