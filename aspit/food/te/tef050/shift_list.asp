<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tef050/include_ajax.asp"-->
<!--#INCLUDE FILE="shift_common.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : shift_list.asp
'*  機能概要    : 勤務区分セレクトを表示
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.10.5 №15_035 店舗ごとに部署作成・時間表記対応 INCLUDE修正 by 藤本
'*              : Rev 15.10.5  include_ajax.aspに修正 by 吉村
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

Dim apstrData()
Dim aplngCnt
Dim apblnFlag	'[0:応援でない / 1:応援である]


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase


Sub asMain()

Dim xKigyoCode
Dim xShainCode
Dim xSelDate
Dim xDefaultValue
Dim xTenpoCode


	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If

	apintErrCd = 0
	'各値の設定
	xKigyoCode = CLng(Trim(CStr(Session("wk_ComCD"))))
    xTenpoCode = CStr(Trim(Request("selTenpoCode")))	'店舗CD
	xShainCode = CStr(Trim(Request("selShainCode")))	'社員CD
	xSelDate   = CStr(Trim(Request("selDate")))			'日付
	apblnFlag = 0

    '(検索条件の)表示用社員CDから社員CDを取得
    If Not cfGetNaibuShainCD(xKigyoCode, xShainCode, apstrNaibuShainCD) Then Exit Sub
	'データ取得
	Select Case CStr(Trim(Request("phase")))
		Case "kintai"
			xDefaultValue = CStr(Trim(Request("DefaultValue")))	'初期値
			If Not afGetSelectList_KinmuKubun(xKigyoCode, apstrNaibuShainCD, xSelDate) Then Exit Sub
		Case "tenpo"
			xDefaultValue = CStr(Trim(Request("DefaultTenpo")))	'初期値
			If Not afGetSelectList_Tenpo(xKigyoCode, apstrNaibuShainCD, xSelDate) Then Exit Sub
		Case Else
			xDefaultValue = CStr(Trim(Request("DefaultBusho")))	'初期値
			If Not afGetSelectList_Busho(xKigyoCode, xTenpoCode, apstrNaibuShainCD, xSelDate) Then Exit Sub
	End Select

	'HTML作成
	Call asMakeHtml_ListOption(xDefaultValue)


End Sub
%>

<%
Function afGetSelectList_KinmuKubun(vKigyoCode, vShainCode, vSelDate)
'************************************************************************
'*  関数名　　　: Function afGetSelectList_KinmuKubun()
'*  機能概要　　: 勤務区分を取得
'*  引数　　　　: vKigyoCode : 企業CD
'*  　　　　　　: vShainCode : 社員CD
'*  　　　　　　: vSelDate   : 年月日
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'************************************************************************
Dim xSql

	afGetSelectList_KinmuKubun = False


	'データ取得
	xSql = ""
	xSql = xSql & " SELECT CONVERT(VARCHAR,VM_勤怠基本勤務区分設定.種別) + RIGHT('00' + CONVERT(VARCHAR,VM_勤怠基本勤務区分設定.区分), 2) AS 区分 "
	xSql = xSql & "      , VM_勤怠基本勤務区分設定.名称 "
	xSql = xSql & "      , VM_勤怠基本勤務区分設定.区分 AS 初期値設定用区分 "
	xSql = xSql & "   FROM VM_勤怠基本勤務区分設定 "
	xSql = xSql & "  INNER JOIN M_社員 "
	xSql = xSql & "     ON VM_勤怠基本勤務区分設定.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & vSelDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "  WHERE VM_勤怠基本勤務区分設定.企業CD = " & vKigyoCode
	xSql = xSql & "    AND M_社員.社員CD = " & vShainCode
	xSql = xSql & "  UNION "
	xSql = xSql & " SELECT '0a' AS 区分 "
	xSql = xSql & "      , 'オマカセ' AS 名称 "
	xSql = xSql & "      , 99 AS 初期値設定用区分 "
	xSql = xSql & "  ORDER BY 初期値設定用区分 "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngCnt, apstrData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetSelectList_KinmuKubun(shift_list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
	End Select


	afGetSelectList_KinmuKubun = True

End Function
%>

<%
Function afGetSelectList_Tenpo(vKigyoCode, vShainCode, vSelDate)
'************************************************************************
'*  関数名　　　: Function afGetSelectList_Tenpo()
'*  機能概要　　: 店舗を取得
'*  引数　　　　: vKigyoCode : 企業CD
'*  　　　　　　: vShainCode : 社員CD
'*  　　　　　　: vSelDate   : 年月日
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetSelectList_Tenpo = False


	'データ取得
	xSql = ""
	xSql = xSql & " SELECT 応援区分 "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 社員CD = " & vShainCode
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngCnt, apstrData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetSelectList_Tenpo(shift_list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function

		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function

		Case SQL_SUCCESS
			apblnFlag = apstrData(0, 0)
			xSql = ""
			xSql = xSql & " SELECT 表示店舗CD "
			xSql = xSql & "      , 表示名称 "
			xSql = xSql & "      , 表示店舗CD AS 店舗CD "
			xSql = xSql & "   FROM ( "
			xSql = xSql & " SELECT 表示店舗CD "
			xSql = xSql & "      , 表示名称 "
			xSql = xSql & "      , 表示順 "
			xSql = xSql & "   FROM MT_店舗選択表示"
			xSql = xSql & "  INNER JOIN VM_従業員別応援先店舗 "
			xSql = xSql & "     ON MT_店舗選択表示.表示企業CD = VM_従業員別応援先店舗.企業CD "
			xSql = xSql & "    AND MT_店舗選択表示.表示店舗CD = VM_従業員別応援先店舗.応援先店舗CD "
			xSql = xSql & "    AND VM_従業員別応援先店舗.社員CD = " & vShainCode
			xSql = xSql & "  WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & vKigyoCode
			xSql = xSql & "    AND MT_店舗選択表示.表示切替日 >= '" & vSelDate & "'"
			xSql = xSql & " UNION "
			xSql = xSql & " SELECT 表示店舗CD "
			xSql = xSql & "      , 表示名称 "
			xSql = xSql & "      , 表示順 "
			xSql = xSql & "   FROM MT_店舗選択表示"
			xSql = xSql & "  INNER JOIN VM_従業員別応援先店舗 "
			xSql = xSql & "     ON MT_店舗選択表示.表示企業CD = VM_従業員別応援先店舗.企業CD "
			xSql = xSql & "    AND MT_店舗選択表示.表示店舗CD = CASE WHEN VM_従業員別応援先店舗.新店舗開始日 <= '" & vSelDate & "' THEN VM_従業員別応援先店舗.新店舗CD ELSE VM_従業員別応援先店舗.店舗CD END "
			xSql = xSql & "    AND VM_従業員別応援先店舗.社員CD = " & vShainCode
			xSql = xSql & "  WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & vKigyoCode
			xSql = xSql & "    AND MT_店舗選択表示.表示切替日 >= '" & vSelDate & "'"
			xSql = xSql & " UNION "
			xSql = xSql & " SELECT 0 AS 表示店舗CD "
			xSql = xSql & "      , '所属店で登録' AS 表示名称 "
			xSql = xSql & "      , 0 AS 表示順 "
			xSql = xSql & "        ) WK_TABLE "
			xSql = xSql & "  ORDER BY"
			xSql = xSql & "        表示順"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, aplngCnt, apstrData, False)
				Case SQL_NG
					Call csOutputLogTxt(Err.Number, "afGetSelectList_Tenpo(shift_list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = P_CON_ERR_DB_ERROR
					Exit Function
				Case SQL_DATA_NONE
					apintErrCd = P_CON_ERR_DB_ERROR
					Exit Function
			End Select
	End Select


	afGetSelectList_Tenpo = True

End Function
%>

<%

Function afGetSelectList_Busho(vKigyoCode, vTenpoCode, vShainCode, vSelDate)
'************************************************************************
'*  関数名　　　: Function afGetSelectList_Busho()
'*  機能概要　　: 部署リストデータ取得処理
'*  引数　　　　: vKigyoCode : 企業CD
'*      　　　　: vTenpoCode : 店舗CD
'*  　　　　　　: vShainCode : 社員CD
'*  　　　　　　: vSelDate   : 年月日
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xSql
Dim xResultCode
Dim xintFlagManageBusho
Dim xstrShinseiMotoTenpo
Dim xstrShinseiMotoBusho

	afGetSelectList_Busho = False

    If vTenpoCode = 0 Then
	    '応援元店舗・部署を取得
	    If Not afGetShozokuTenpoCdBushoCd(vKigyoCode, vShainCode, vSelDate, vTenpoCode, xstrShinseiMotoBusho) Then Exit Function
    End If

    If (xstrShinseiMotoTenpo <> "0") Then
        xSql = ""
	    xSql = "SELECT"
	    xSql = xSql & " [部署管理単位]"
	    xSql = xSql & " FROM [VM_店舗別勤怠設定] WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN ("
        xSql = xSql & cfGetSelectedTenpoSubQuery(G_CON_FC_MODE_NORMAL, vKigyoCode, apstrLogonUserId, G_CON_TENPO_KBN_ALL, vSelDate, vKigyoCode, "0")
        xSql = xSql & " ) AS [WK_店舗]"
        xSql = xSql & " ON [VM_店舗別勤怠設定].[企業CD] = [WK_店舗].[企業CD]"
        xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WK_店舗].[店舗CD]"
	    xSql = xSql & " WHERE"
	    xSql = xSql & "  [WK_店舗].[店舗CD] = " & vTenpoCode	'店舗CD, Numeric(4)

        'SQL実行
        xResultCode = cfGetSearchData(xSql, xintFlagManageBusho, False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetSelectList_Busho(shift_list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
        End Select
    Else
        xintFlagManageBusho = 0
    End If

    xSql = ""
    xSql = xSql & "SELECT "
    If CLng(xintFlagManageBusho) = 0 Then
        xSql = xSql & " DISTINCT"
    End If
    xSql = xSql & " [M_部署].[部署CD]"
    xSql = xSql & ",[M_部署].[部署名称]"
    xSql = xSql & ",[M_部署].[部署CD] AS 初期値設定用CD "
    If CLng(xintFlagManageBusho) <> 0 Then
        xSql = xSql & ",[WK_店舗部署設定].[部署表示順]"
    Else
        xSql = xSql & ",0 AS 部署表示順 "
    End If

    xSql = xSql & " FROM [M_部署] WITH (NOLOCK)"
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "        [企業CD]"
    If CLng(xintFlagManageBusho) <> 0 Then
        xSql = xSql & "    ,[店舗CD]"
    End If
    xSql = xSql & "     FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery(G_CON_FC_MODE_NORMAL, vKigyoCode, apstrLogonUserId, G_CON_TENPO_KBN_ALL, vSelDate, vKigyoCode, "0")
    xSql = xSql & ") AS [WK_店舗]"
    xSql = xSql & "     GROUP BY "
    xSql = xSql & "        [企業CD]"
    If CLng(xintFlagManageBusho) <> 0 Then
        xSql = xSql & "   ,[店舗CD]"
    End If
    xSql = xSql & ") AS [WK_企業]"
    xSql = xSql & " ON [WK_企業].[企業CD] = [M_部署].[企業CD]"

    If CLng(xintFlagManageBusho) <> 0 Then
        xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] WITH (NOLOCK)"
        xSql = xSql & "  ON [VM_店舗別勤怠設定].[企業CD] = [M_部署].[企業CD]"
        xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WK_企業].[店舗CD]"
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & "   ("
        xSql = xSql & "     SELECT"
        xSql = xSql & "        MIN(部署表示順) AS [部署表示順]"
        xSql = xSql & "       ,[企業CD]"
        xSql = xSql & "       ,[部署CD]"
        xSql = xSql & "       ,[店舗CD]"
        xSql = xSql & "     FROM [M_店舗部署設定] WITH (NOLOCK)"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "        [企業CD]"
        xSql = xSql & "       ,[部署CD]"
        xSql = xSql & "       ,[店舗CD]"
        xSql = xSql & "   ) [WK_店舗部署設定]"
        xSql = xSql & "  ON [WK_店舗部署設定].[企業CD] = [M_部署].[企業CD]"
        xSql = xSql & " AND [WK_店舗部署設定].[部署CD] = [M_部署].[部署CD]"
        xSql = xSql & " AND [WK_店舗部署設定].[店舗CD] = [VM_店舗別勤怠設定].[店舗CD]"
        xSql = xSql & " WHERE "
        xSql = xSql & " (   (ISNULL([VM_店舗別勤怠設定].[部署管理単位],0) = 1 AND [WK_店舗部署設定].[部署表示順] IS NOT NULL)"
        xSql = xSql & "  OR (ISNULL([VM_店舗別勤怠設定].[部署管理単位],0) = 0 )) "
        xSql = xSql & " AND "
        xSql = xSql & "[WK_店舗部署設定].[店舗CD] = " & vTenpoCode    
    End If

	xSql = xSql & " UNION "
	xSql = xSql & " SELECT  0 AS 部署CD "
	xSql = xSql & "        , '所属部署で登録' AS 部署名称 "
	xSql = xSql & "        ,0 AS 初期値設定用CD "
    xSql = xSql & "        ,0 AS 部署表示順 "
    
    xSql = xSql & " ORDER BY"
    If CLng(xintFlagManageBusho) <> 0 Then
        xSql = xSql & " [WK_店舗部署設定].[部署表示順]"
        xSql = xSql & ","
    End If
    xSql = xSql & " [M_部署].[部署CD]"
    xSql = xSql & ",[M_部署].[部署名称]"


	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngCnt, apstrData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetSelectList_Busho(shift_list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_M_BUSHO_NONE
			Exit Function
	End Select

	afGetSelectList_Busho = True

End Function
    
%>

<%
Sub asMakeHtml_ListOption(vDefaultValue)
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_ListOption()
'*  機能概要　　: リストオプションHTML作成
'*  引数　　　　: vDefaultValue : 初期値
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xIdx

	If aplngCnt > 0 Then
		For xIdx = 0 To UBound(apstrData, 2) %>
<option value="<%= apstrData(0, xIdx)%>" <%= cfCompareToSelected(apstrData(2, xIdx), vDefaultValue)%>><%= apstrData(1, xIdx)%></option>
<%		Next
	End If

	'データ取得
	Select Case CStr(Trim(Request("phase")))
		Case "tenpo"
%>
		<script Language="JavaScript">
		<!--
		/** 画面ロード時 **/
		$(function () {

			if ( $('#idhidShinseiOuenEnabled').length ){
				$('#idhidShinseiOuenEnabled').val('<%=apblnFlag%>');
			}
		})
		//-->
		</script>
<%
	End Select

End Sub
%>