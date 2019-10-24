<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			            <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../tbf000/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tbf000/default_const.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Graph.asp
'*  機能概要	: 勤怠ポータルの出勤者一覧表示を行う
'*  備考		:
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'*				: Rev 14.10.14 includeの見直し　by 江崎
'*				: Rev 18.7.5   No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 19.5.30  No.17_089 勤怠大改修PJ_3次（s-682）[表示用社員CD]表示対応  by 力久
'************************************************************************
%>
<!-- Rev 18.7.5 meisai_Ajax_WorkerList.asp -->
<%

	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	'引継値格納変数
	Dim apstrLogonKigyoCd		'ログオン企業CD
	Dim apstrLogonKigyoType		'ログオン企業種別
	Dim apstrLogonUserId		'ログオンユーザID
	Dim apstrSelKigyoCd			'選択企業CD
	Dim apstrTenpoIndexCsv		'対象店舗インデックスのCSV
	Dim apstrFcMode				'FCモード
	Dim apstrNendoEndMonth		'年度終了月
	Dim apintShiftMonth			'シフト月数
	
	Dim apintLastDayOfMonth		'当月末日
	Dim apstrUriageDate			'売上日(yyyy/mm/dd)
	Dim apintShiftDay			'シフト日数
	Dim apstrTenpoCD			'対象店舗CD
	Dim apstrKigyoCD			'対象企業CD
	Dim xDataNoneFlg
    Dim xlngKintaiUseKubun      '勤怠使用区分
	
	'出勤者一覧データ
	' 列0 : 社員CD
	' 列1 : 氏名
	Dim apstrWorkerData()

	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	apstrLogonKigyoCd    = Trim(CStr(Request("hidLogonKigyoCd")))
	apstrLogonKigyoType  = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId     = Trim(CStr(Request("hidLogonUserId")))
	apstrSelKigyoCd      = Trim(CStr(Request("hidSelKigyoCd")))
	apstrTenpoIndexCsv   = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode          = Trim(CStr(Request("hidFcMode")))
	apintShiftMonth      = CInt(Trim(CStr(Request("hidShiftMonth"))))

	apstrUriageDate     = Trim(CStr(Request("hidDefaultDay")))
	apintShiftDay       = CInt(Trim(CStr(Request("hidShiftDay"))))
	
	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrUriageDate = Format(DateAdd("m", apintShiftMonth, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	If apintShiftDay = 99 Then
		apintShiftDay = apintLastDayOfMonth - CInt(Right(apstrUriageDate, 2))
	End If
	If apintShiftDay <> 0 Then
		apstrUriageDate = Format(DateAdd("d", apintShiftDay, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	
	xDataNoneFlg = 0
	
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        If Not afAjaxMain() Then
            'DB接続解除
            Call cfCloseDatabase
            Response.End()
        End If 
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Response.End()
    End If

	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Call asCreateHtml


Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml()
'*  機能概要    : 処理結果HTMLの出力処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
	Dim xClass
	
	%>

	<%'-- ヘッダー %>
	<br>
	<div id="idWorkerListHeader">
		<table width="297px" class="left">
			<colgroup>
				<col width="32%">
				<col >
			</colgroup>
			<tr>
				<td class="cell_header cell_center" colspan="2">出勤者一覧</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">従業員コード</td>
				<td class="cell_header cell_center">氏　名</td>
			</tr>
		</table>
	</div>
	<%
	
	if xDataNoneFlg = 1 then Response.End()
	
	'-- リスト
	%>
	<div id="idWorkerListMain" style="width:100%;height:200px;overflow-y:auto;">
		<table style="width:297px;border:1px solid #bbbbbb;" class="left">
			<colgroup>
				<col width="32%">
				<col >
			</colgroup>
			<%
			for xIdx = 0 to Ubound(apstrWorkerData, 2)
				
				'-- 背景色
				xClass = "cell_field"
				if cstr(apstrWorkerData(2, xIdx)) = "1" then
					xClass = "cell_ouen"
				end if
			%>
				<tr>
					<td class="<%= xClass %> cell_right"><%= apstrWorkerData(0, xIdx) %>
					</td>
					<td class="<%= xClass %> cell_left"><%= apstrWorkerData(1, xIdx) %>
					</td>
				</tr>
			<%
			next
			%>
		</table>
	</div>
<%
End Sub

Function afAjaxMain()
'************************************************************************
'*  関数名      : Function afAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
    
    afAjaxMain = False

    '--------------------------------------------------------
    ' 対象店舗CD取得
    '--------------------------------------------------------
    If Not afGetTenpoCdFromIndex() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 勤怠使用区分取得
    '--------------------------------------------------------
    If Not afGetKintaiUseKubun(apstrKigyoCD, xlngKintaiUseKubun) Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 出勤者データの取得
    '--------------------------------------------------------
    If Not afGetWorkerList() Then
        Exit Function
    End If

    afAjaxMain = True

End Function

Function afGetWorkerList()
'************************************************************************
'*  関数名      : Function afGetWorkerList
'*  機能概要    : 出勤者データの取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 19.5.30  No.17_089 勤怠大改修PJ_3次（s-682）[表示用社員CD]表示対応  by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xResultCode
    
    afGetWorkerList = False
    
    Set xParameterList = New ParameterList

	'■出勤者データの取得
	xSql = ""
	xSql = xSql & " SELECT"
    If CStr(xlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
	    xSql = xSql & "     M_社員.表示用社員CD AS 社員CD"
    Else
	    xSql = xSql & "     M_社員.社員CD"
    End If
	xSql = xSql & "     ,M_社員.氏名"
	xSql = xSql & "     ,0 所属店舗ﾌﾗｸﾞ"
	xSql = xSql & "     ,M_社員.社員区分"
	xSql = xSql & " FROM"
	xSql = xSql & "     M_社員 WITH(NOLOCK)"
    If CStr(xlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠使用区分：勤怠2018移行済みの場合
        xSql = xSql & " LEFT JOIN B_勤怠実績F AS TMP_勤怠F WITH(NOLOCK)"
    Else
        xSql = xSql & " LEFT JOIN B_勤怠F AS TMP_勤怠F WITH(NOLOCK)"
    End If
    xSql = xSql & "     ON"
	xSql = xSql & "         M_社員.企業CD = TMP_勤怠F.企業CD"
	xSql = xSql & "     AND CASE WHEN TMP_勤怠F.年月日 >= M_社員.新店舗開始日 THEN"
	xSql = xSql & "     		M_社員.新店舗CD"
	xSql = xSql & "     	ELSE"
	xSql = xSql & "     		M_社員.店舗CD"
	xSql = xSql & "     	END = TMP_勤怠F.店舗CD"
	xSql = xSql & "     AND M_社員.社員CD = TMP_勤怠F.社員CD"
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     VM_勤怠基本勤務区分設定"
	xSql = xSql & "     ON"
	xSql = xSql & "         TMP_勤怠F.企業CD = VM_勤怠基本勤務区分設定.企業CD"
	xSql = xSql & "     AND TMP_勤怠F.店舗CD = VM_勤怠基本勤務区分設定.店舗CD"
	xSql = xSql & "     AND TMP_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分"
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             企業CD, 店舗CD, 年月日, 社員CD, SUM( 実労働時間 ) 応援時間"
    If CStr(xlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠使用区分：勤怠2018移行済みの場合
        xSql = xSql & " FROM B_応援実績F AS TMP_応援F WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM B_応援F AS TMP_応援F WITH(NOLOCK)"
    End If
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "             企業CD, 店舗CD, 年月日, 社員CD"
	xSql = xSql & "     ) 応援F"
	xSql = xSql & "     ON"
	xSql = xSql & "         TMP_勤怠F.企業CD = 応援F.企業CD"
	xSql = xSql & "     AND TMP_勤怠F.店舗CD <> 応援F.店舗CD"
	xSql = xSql & "     AND TMP_勤怠F.社員CD = 応援F.社員CD"
	xSql = xSql & "     AND TMP_勤怠F.年月日 = 応援F.年月日"
	xSql = xSql & " WHERE"
	xSql = xSql & "         M_社員.企業CD = ?"
	xSql = xSql & "		AND TMP_勤怠F.店舗CD = ?"
	xSql = xSql & "     AND TMP_勤怠F.年月日 = ?"
    Call xParameterList.AddNumeric(apstrKigyoCD, 8, 0)   '企業CD, Numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)   '店舗CD, Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrUriageDate, 10)  '年月日, varchar(10)
	xSql = xSql & "     AND VM_勤怠基本勤務区分設定.種別 = 0"
	xSql = xSql & "     AND TMP_勤怠F.実労働時間 > ISNULL( 応援F.応援時間 , 0 )"

	'-- UNION
	xSql = xSql & " UNION ALL"

	xSql = xSql & " SELECT"
    If CStr(xlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
	    xSql = xSql & "     M_社員.表示用社員CD AS 社員CD"
    Else
	    xSql = xSql & "     M_社員.社員CD"
    End If
	xSql = xSql & "     ,M_社員.氏名"
	xSql = xSql & "     ,1 所属店舗ﾌﾗｸﾞ"
	xSql = xSql & "     ,M_社員.社員区分"
	xSql = xSql & " FROM"
	xSql = xSql & "     M_社員 WITH(NOLOCK)"
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             企業CD, 店舗CD, 年月日, 社員CD, SUM( 実労働時間 ) 実労働時間"
    If CStr(xlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠使用区分：勤怠2018移行済みの場合
        xSql = xSql & " FROM B_応援実績F AS TMP_応援F WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM B_応援F AS TMP_応援F WITH(NOLOCK)"
    End If
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "             企業CD, 店舗CD, 年月日, 社員CD"
	xSql = xSql & "     ) TMP_応援F"
	xSql = xSql & "     ON"
	xSql = xSql & "         M_社員.企業CD = TMP_応援F.企業CD"
	xSql = xSql & "     AND TMP_応援F.店舗CD = ?"
    Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)   '店舗CD, Numeric(4, 0)
	xSql = xSql & "     AND M_社員.社員CD = TMP_応援F.社員CD"
	xSql = xSql & " WHERE"
	xSql = xSql & "         M_社員.企業CD = ?"
    Call xParameterList.AddNumeric(apstrKigyoCD, 8, 0)   '企業CD, Numeric(8, 0)
	xSql = xSql & "     AND CASE WHEN TMP_応援F.年月日 >= M_社員.新店舗開始日 THEN"
	xSql = xSql & "         M_社員.新店舗CD"
	xSql = xSql & "     ELSE"
	xSql = xSql & "         M_社員.店舗CD"
	xSql = xSql & "     END <> ?"
	xSql = xSql & "     AND TMP_応援F.年月日 = ?"
    Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)   '店舗CD, Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrUriageDate, 10)  '年月日, varchar(10)
	xSql = xSql & "     AND ISNULL( TMP_応援F.実労働時間, 0 ) > 0"

	'-- ORDER BY
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     所属店舗ﾌﾗｸﾞ"
	xSql = xSql & "     ,M_社員.社員区分"
    If CStr(xlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
	    xSql = xSql & "     , M_社員.表示用社員CD "
    Else
	    xSql = xSql & "     , M_社員.社員CD "
    End If

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, apstrWorkerData, "afGetWorkerList(meisai_Ajax_WorkerList.asp)", SESSION("PROCID"), False)
	Select Case xResultCode
    Case SQL_SUCCESS
        afGetWorkerList = True
	Case SQL_NG
		Call csOutputLogTxt(err.number, "(meisai_Ajax_WorkerList.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	Case SQL_DATA_NONE
		'-- 表示ﾃﾞｰﾀがない場合はヘッダーのみ表示
		xDataNoneFlg = 1
        afGetWorkerList = True
	End Select
    Set xParameterList = Nothing

End Function

Function afGetTenpoCdFromIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoCdFromIndex()
'*  機能概要　: 店舗INDEXから店舗CDの取得
'*  引数　　　: vFlg	: 複数店舗かの判断ﾌﾗｸﾞ
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴  : Rev 12.9.4 新規作成 by 高木
'*			  : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx

	afGetTenpoCdFromIndex = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetTenpoCdFromIndex(meisai_Ajax_WorkerList.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	End Select
	
	'-- 取得データが複数店舗の場合、一覧の表示なし
	if xCnt > 1 then 
		Exit Function
	end if
	
	apstrKigyoCD = xData(0,0)
	apstrTenpoCD = xData(1,0)
	
	afGetTenpoCdFromIndex = True

End Function
%>
