<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Suitocho.asp
'*  機能概要	: 小口現金ポータルの出納帳表示を行う
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
%>
<!-- Rev 12.10.16 meisai_Ajax_Suitocho.asp -->
<%

	Dim apstrWidth
		
	'引継値格納変数
	Dim aplngLogonKigyoCd		'ログオン企業CD
	Dim apstrLogonKigyoType		'ログオン企業種別
	Dim apstrLogonUserId		'ログオンユーザID
	Dim aplngSelKigyoCd			'選択企業CD
	Dim apstrTenpoIndexCsv		'対象店舗インデックスのCSV
	Dim apTenpoIndexTbl         '対象店舗インデックスの配列
	Dim apstrPortal_SessionID
	
	
	Dim apintShiftMonth			'シフト月数
	Dim apstrFcMode				'FCモード
	Dim apstrGatsudo			'対象月度
	Dim apintShimeDay           '締日
	Dim apintGatsudoFlag        '月度ﾌﾗｸﾞ
	Dim apstrStartDate          '月度開始日
	Dim apstrEndDate            '月度終了日
		
	'計算用ワーク
	Dim apcurZenGetsu           '前月残の合計
	Dim apTempTbl()             'データ取得用テーブル
	Dim apTempCnt               'データ取得件数
	
	'出納帳表示用データ配列
	' 列0 : 表示項目名
	' 列1 : 表示値
	Dim apDispDataTbl()
	
	Dim xIdx
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
		
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	aplngLogonKigyoCd   = CLng(Trim(CStr(Request("hidLogonKigyoCd"))))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	aplngSelKigyoCd     = CLng(Trim(CStr(Request("hidSelKigyoCd"))))
	apstrTenpoIndexCsv  = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apstrGatsudo        = Trim(CStr(Request("hidGatsudo")))
	apintShiftMonth     = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apintShimeDay       = CInt(Trim(CStr(Request("hidShimeDay"))))
	apintGatsudoFlag    = CInt(Trim(CStr(Request("hidGatsudoFlag"))))

	apstrPortal_SessionID = Trim(CStr(Session("PROCID")))

	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrGatsudo   = Format(DateAdd("m", apintShiftMonth, apstrGatsudo & "/01"), "yyyy/mm")
	End If
	
	Redim apDispDataTbl(1, 3)

	'DB接続
	If cfConnectDatabase = False Then Response.End()
	
	apDispDataTbl(1, 0) = 0
	apDispDataTbl(1, 1) = 0
	apDispDataTbl(1, 2) = 0
	apDispDataTbl(1, 3) = 0

	'月度開始/終了日を取得
	 Call csGetGetudoDate(apstrGatsudo, apintShimeDay, apintGatsudoFlag, apstrStartDate, apstrEndDate)

	'出納帳に表示するデータを取得
	If Not afGetData_Suitocho() Then 
		Call cfCloseDatabase
		Response.End()
	End If

	'DB接続解除
	Call cfCloseDatabase

	'項目名のセット
	apDispDataTbl(0,0) = "前月残"
	apDispDataTbl(0,1) = "当月入金計"
	apDispDataTbl(0,2) = "当月出金計"
	apDispDataTbl(0,3) = "当月残"

	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	If (cfEqDeviceType(G_CON_DEVICE_PC) = True) then
		apstrWidth = "120px"
	else
		apstrWidth = "145px"
	end if
%>

<table class="tbl_radius tbl_border" style="width:297px;">
	<%
	'****** 出納帳ヘッダ ******
	%>
	<colgroup>
		<col width="<%= apstrWidth %>">
		<col >
	</colgroup>
	<tr>
		<td colspan="2" id="idSuitochoHeader" nowrap>
				<%= CInt(Mid(apstrGatsudo, 6, 2))%>月度小口現金出納帳
		</td>
	</tr>

	<%
	'****** ユーザ設定項目 ******
	For xIdx = 0 To UBound(apDispDataTbl, 2)
	%>
		<tr>
			<td class="cell_header">
				<span><%= apDispDataTbl(0, xIdx) %></span>
			</td>
			<td class="cell_field">
				<span><%= FormatNumber(apDispDataTbl(1, xIdx), 0)%></span>
			</td>
		</tr>
	<%
	Next
	%>
</table>

<%
Function afGetData_Suitocho()
'************************************************************************
'*  関数名		: Function afGetData_Suitocho() 
'*  機能概要	: 出納帳に表示するデータを取得する
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
Dim xSql

	afGetData_Suitocho = False

	'--------------------------------------------------------
	' 前月残の取得
	'--------------------------------------------------------
	apTenpoIndexTbl = Split(apstrTenpoIndexCsv, ",")
	apcurZenGetsu   = 0

	For xIdx = 0 To UBound(apTenpoIndexTbl, 1)
		xSql = ""
		xSql = xSql & "SELECT 当月残高 AS 前月残"
		xSql = xSql & "  FROM F_小口現金締F WITH(NOLOCK)"
		xSql = xSql & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apTenpoIndexTbl(xIdx), "F_小口現金締F") & ")"
		xSql = xSql & "   AND 締年月日 = '" & Format(DateAdd("d", -1, apstrStartDate), "yyyy/mm/dd") & "'"
	
		Select Case cfMkArraySearchData(xSql, apTempCnt, apTempTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Suitocho.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
				Exit Function
			Case SQL_DATA_NONE
				'前月残が取得できなかった場合、最終締年月日と最終締日残高を取得する
				xSql = ""
				xSql = xSql & "SELECT ISNULL(SUM(残高), 0) "
				xSql = xSql & "  FROM ( "
				xSql = xSql & "SELECT ISNULL(当月残高,0) AS 残高"
				xSql = xSql & "  FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apTenpoIndexTbl(xIdx), "F_小口現金締F") & ")"
				xSql = xSql & "   AND 締年月日 = ("
				xSql = xSql & "             SELECT ISNULL(MAX(締年月日),'0000/00/00')"
				xSql = xSql & "               FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & "              WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apTenpoIndexTbl(xIdx), "F_小口現金締F") & ")"
				xSql = xSql & "                AND 締年月日 < '" & Format(DateAdd("d", -1, apstrStartDate), "yyyy/mm/dd") & "'"
				xSql = xSql & "                  ) "
				'最終締年月日から前月までの入金計を取得
		    	xSql = xSql & "UNION ALL "
				xSql = xSql & "SELECT SUM(ISNULL(金額,0)) AS 残高"
				xSql = xSql & "  FROM F_小口現金入金F WITH(NOLOCK)"
				xSql = xSql & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apTenpoIndexTbl(xIdx), "F_小口現金入金F") & ")"
				xSql = xSql & "   AND 年月日 > ("
				xSql = xSql & "             SELECT ISNULL(MAX(締年月日),'0000/00/00')"
				xSql = xSql & "               FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & "              WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apTenpoIndexTbl(xIdx), "F_小口現金締F") & ")"
				xSql = xSql & "                AND 締年月日 < '" & Format(DateAdd("d", -1, apstrStartDate), "yyyy/mm/dd") & "'"
				xSql = xSql & "                  )"
				xSql = xSql & "   AND 年月日 < '" & apstrStartDate & "' "
				'最終締年月日から前月までの出金計を取得
			    xSql = xSql & "UNION ALL "
				xSql = xSql & "SELECT -SUM(ISNULL(金額,0)) AS 残高"
				xSql = xSql & "  FROM F_小口現金出金F WITH(NOLOCK)"
				xSql = xSql & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apTenpoIndexTbl(xIdx), "F_小口現金出金F") & ")"
				xSql = xSql & "   AND 年月日 > ("
				xSql = xSql & "             SELECT ISNULL(MAX(締年月日),'0000/00/00')"
				xSql = xSql & "               FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & "              WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apTenpoIndexTbl(xIdx), "F_小口現金締F") & ")"
				xSql = xSql & "                AND 締年月日 < '" & Format(DateAdd("d", -1, apstrStartDate), "yyyy/mm/dd") & "'"
				xSql = xSql & "                  )"
				xSql = xSql & "   AND 年月日 < '" & apstrStartDate & "'"
				xSql = xSql & "   AND 科目CD <> 0"				
				xSql = xSql & "       ) AS WF_残高"
		
				Select Case cfMkArraySearchData(xSql, apTempCnt, apTempTbl, false)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "(meisai_Ajax_Suitocho.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
						Exit Function
					Case SQL_DATA_NONE
						apcurZenGetsu = apcurZenGetsu + 0
					Case SQL_SUCCESS
						apcurZenGetsu = apcurZenGetsu + ccur(cfNullToZero(apTempTbl(0,0)))
				End Select
			Case SQL_SUCCESS
				apcurZenGetsu = apcurZenGetsu + CCur(cfNullToZero(apTempTbl(0,0)))
		End Select
	Next
	apDispDataTbl(1,0) = apcurZenGetsu
	
	'--------------------------------------------------------
	' 当月入金計の取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT SUM(ISNULL(金額,0)) AS 当月入金計"
	xSql = xSql & "  FROM F_小口現金入金F WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apstrTenpoIndexCsv, "F_小口現金入金F") & ")"
	xSql = xSql & "   AND 年月日 >= '" & apstrStartDate & "'"
	xSql = xSql & "   AND 年月日 <= '" & apstrEndDate & "'"
			
	Select Case cfMkArraySearchData(xSql, apTempCnt, apTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Suitocho.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			Exit Function
		Case SQL_DATA_NONE
			apDispDataTbl(1,1) = 0
		Case SQL_SUCCESS
			apDispDataTbl(1,1) = ccur(cfNullToZero(apTempTbl(0,0)))
	End Select

	'--------------------------------------------------------
	' 当月出金計の取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT SUM(ISNULL(金額,0)) AS 当月出金計"
	xSql = xSql & "  FROM F_小口現金出金F WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apstrTenpoIndexCsv, "F_小口現金出金F") & ")"
	xSql = xSql & "   AND 年月日 >= '" & apstrStartDate & "'"
	xSql = xSql & "   AND 年月日 <= '" & apstrEndDate & "'"
	xSql = xSql & "   AND 科目CD <> 0"	
			
	Select Case cfMkArraySearchData(xSql, apTempCnt, apTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Suitocho.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			Exit Function
		Case SQL_DATA_NONE
			apDispDataTbl(1,2) = 0
		Case SQL_SUCCESS
			apDispDataTbl(1,2) = ccur(cfNullToZero(apTempTbl(0,0)))
	End Select

	'--------------------------------------------------------
	' 当月残を計算
	'--------------------------------------------------------
	apDispDataTbl(1,3) = apDispDataTbl(1,0) + apDispDataTbl(1,1) - apDispDataTbl(1,2)

	afGetData_Suitocho = True

End Function
%>