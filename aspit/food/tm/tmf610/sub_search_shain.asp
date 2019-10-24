<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : sub_search_shain.asp
'*  機能概要    : 従業員検索画面の検索処理
'*  備考        :
'*  更新履歴    : Rev 11.5.13  新規作成 by 吉村
'*              : Rev 11.9.6   管理区分2,3追加 by 池松
'*              : Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*              : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*              : Rev 15.11.17 エラー検知対応 by 力久
'*              : Rev 15.12.3  №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.3.23  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 吉村
'************************************************************************
Dim apSearchShain_Houkou		'検索方向
Dim apSearchShain_DispMaxCnt	'表示件数
Dim apSearchShain_RcdNumber		'レコードナンバー
Dim apSearchShain_TenpoKbn		'店舗区分
Dim apSearchShain_SortOrder		'表示順（1:店舗CD、2:従業員CD、3:入社日）
Dim apSearchShain_Shonin		'承認結果
Dim apSearchShain_ShainCnt		'従業員件数
Dim apSearchShain_ShainTbl()	'従業員データ
Dim apSearchShain_Result
	
	'セッションチェック
	If Not(cfValidateSessionConnection) Then
	Else
		If Trim(Request("Houkou")) = "0" Then
			'アクセスログの出力
			Call csWriteAccessLog("従業員検索")
		End If
	
		'DB接続
	    If cfConnectDatabase = False Then
		    apstrMessage = MSG_ERR001
		    Response.End()
	    End If

		xStr = afGetSearchShainSql()
		'SQL実行
        apSearchShain_Result = cfSelectPageData_CPT(xStr, _
                                                    Nothing, _
                                                    apSearchShain_Houkou, _
                                                    apSearchShain_DispMaxCnt, _
                                                    apSearchShain_RcdNumber, _
                                                    apSearchShain_ShainCnt, _
                                                    apSearchShain_ShainTbl, _
                                                    "afGetSearchShain(sub_search_shain.asp)", _
                                                    SESSION("PROCID"), _
                                                    apblnConst_DebugMode)
        Select Case apSearchShain_Result
        Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
			'従業員検索画面の検索結果用のASPファイルをインクルード
%>
	<!--#INCLUDE FILE="sub_search_shain_result.asp"-->
<%
			If Trim(Request("Houkou")) = "0" Then
				'アクセスログの出力
				Call csWriteAccessLogSuccess("従業員検索")
			End If
        Case SQL_DATA_NONE
			Call asSearchShain_MessageHtml("検索データはありませんでした")
        Case SQL_DATA_DEL
			Call asSearchShain_MessageHtml("ユーザによりデータが削除されています<br>検索をやり直してください")
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(apSearchShain_Result) Then
 			    Call asSearchShain_MessageHtml(MSG_ERR001)
           Else
 			    Call asSearchShain_MessageHtml(MSG_ERR057)
            End If

		End Select
        'DB接続解除
	    Call cfCloseDatabase
	End If

Function afGetSearchShainSql()
'************************************************************************
'*	関数名			: Function afGetSearchShainSql
'*	機能概要		: 従業員検索SQLを取得
'*	引数			: なし
'*  戻り値			: 従業員検索SQL
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   管理区分2,3追加 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*				    : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'************************************************************************
Dim apSearchShain_KigyoCd
Dim xSelectKigyo
Dim xSelectTenpo
Dim xSelectBusho
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
Dim xNameType
Dim xRetire
Dim objBASP
Dim xTempSet
Dim xKigyoCd
Dim xTenpoCd
Dim xKanriKbn
Dim xKanriKbn2
Dim xKanriKbn3
Dim xKanriArray()
Dim xRdoYukokigenKubun
Dim xYukokigen_YearMonthDay
Dim xIdx
Dim xIdx2
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apSearchShain_KigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	xSelectKigyo				= Trim(CStr(Request("SelectKigyo")))
	xSelectTenpo				= Trim(CStr(Request("SelectTenpo")))
	xSelectBusho				= Trim(CStr(Request("SelectBusho")))
	xCodeFrom					= Trim(CStr(Request("CodeFrom")))
	xCodeTo						= Trim(CStr(Request("CodeTo")))
	xCodeType					= CLng(Trim(CStr(Request("CodeType"))))
	xName						= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xNameType					= CLng(Trim(CStr(Request("NameType"))))
	xRetire						= CLng(Trim(CStr(Request("Retire"))))
	apSearchShain_Shonin		= CLng(Trim(CStr(Request("Shonin"))))
	apSearchShain_SortOrder		= CLng(Trim(CStr(Request("SortOrder"))))
	apSearchShain_DispMaxCnt	= CLng(Trim(CStr(Request("DispMaxCnt"))))
	apSearchShain_Houkou		= CLng(Trim(CStr(Request("Houkou"))))
	apSearchShain_RcdNumber		= CLng(Trim(CStr(Request("RcdNumber"))))
	apSearchShain_TenpoKbn		= CLng(Trim(CStr(Request("TenpoKbn"))))
	xKanriKbn					= Trim(CStr(Request("kanriKbn")))
	xKanriKbn2					= Trim(CStr(Request("kanriKbn2")))
	xKanriKbn3					= Trim(CStr(Request("kanriKbn3")))
	xRdoYukokigenKubun			= CLng(Trim(CStr(Request("rdoYukokikan"))))
	xYukokigen_YearMonthDay		= Trim(CStr(Request("txtYukokigen")))
	
	xIdx = 0
	If xKanriKbn <> "0" Then
		Redim Preserve xKanriArray(xIdx)
		xKanriArray(xIdx) = xKanriKbn
		xIdx = xIdx + 1
	End If
	If xKanriKbn2 <> "0" Then
		Redim Preserve xKanriArray(xIdx)
		xKanriArray(xIdx) = xKanriKbn2
		xIdx = xIdx + 1
	End If
	If xKanriKbn3 <> "0" Then
		Redim Preserve xKanriArray(xIdx)
		xKanriArray(xIdx) = xKanriKbn3
		xIdx = xIdx + 1
	End If
	
	Set objBASP = Nothing
	
	'企業CD・店舗CD
	If afIsTMF611() Then
		If (xSelectTenpo <> "NOSELECT" And xSelectTenpo <> "NOSELECT2") Then
			xTempSet = Split(xSelectTenpo, ":")
			xKigyoCd = xTempSet(0)
			xTenpoCd = xTempSet(1)
		Else
			If xSelectKigyo <> "0" Then
				xKigyoCd = xSelectKigyo
			Else
				xKigyoCd = ""
			End If
			xTenpoCd = ""
		End If
	Else
		xKigyoCd = apSearchShain_KigyoCd
		If (xSelectTenpo <> "NOSELECT" And xSelectTenpo <> "NOSELECT2") Then
			xTenpoCd = xSelectTenpo
		Else
			xTenpoCd = ""
		End If
	End If
	
	'SQL文-----------------------------------------------------------------
	xStr = "SELECT"
	xStr = xStr & " 従業員.[企業CD]"
	xStr = xStr & ",[M_企業].[企業略称]"
	If apSearchShain_SortOrder = 1 Then
		xStr = xStr & ",CASE WHEN [社員区分] = 0 THEN 0 ELSE 従業員.所属店舗CD END AS 店舗"
		xStr = xStr & ",ISNULL([M_店舗].[店舗名称], '') AS 所属店舗名称"
	Else
		xStr = xStr & ",[社員区分] AS 店舗"
		xStr = xStr & ",'' AS 所属店舗名称"
	End If
	xStr = xStr & ",従業員.[社員CD]"
	xStr = xStr & ",従業員.[氏名]"
	'FROM句----------------------------------------------------------------
	xStr = xStr & " FROM ("
	xStr = xStr & " SELECT [企業CD],[店舗CD] AS 所属店舗CD,[社員CD],[社員区分],[氏名],[入社年月日],[退社年月日],[本部承認区分]"
	xStr = xStr & ",[管理区分],[管理区分2],[管理区分3],[パスポート有効期間開始],[パスポート有効期間終了]"
	xStr = xStr & ",[ビザ有効期間開始],[ビザ有効期間終了],[在留有効期間開始],[在留有効期間終了] "
	xStr = xStr & " FROM [M_社員]"
	xStr = xStr & " WHERE [社員区分] = 0"
	If (xTenpoCd <> "") Then
		xStr = xStr & " AND ([M_社員].[店舗CD] = " & xTenpoCd & " OR [M_社員].[新店舗CD] = " & xTenpoCd & ")"
	End If
    If (xSelectBusho <> "0" ) Then
        For xIdx2 = 0 to UBound(Split(xSelectBusho,","))
            If xIdx2 = 0 Then
                xStr = xStr & " AND ( "
            Else
                xStr = xStr & " OR "
            End If
		    xStr = xStr & " ( [M_社員].[企業CD] = " & CDbl(Left(Split(xSelectBusho,",")(xIdx2),8)) & " AND [M_社員].[部署CD] = " & CDbl(Right(Split(xSelectBusho,",")(xIdx2),4)) & " ) "
        Next
        xStr = xStr & " ) "
    End If
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT [企業CD],[店舗CD] AS 所属店舗CD,[社員CD],[社員区分],[氏名],[入社年月日],[退社年月日],[本部承認区分]"
	xStr = xStr & ",[管理区分],[管理区分2],[管理区分3],[パスポート有効期間開始],[パスポート有効期間終了]"
	xStr = xStr & ",[ビザ有効期間開始],[ビザ有効期間終了],[在留有効期間開始],[在留有効期間終了] "
	xStr = xStr & " FROM [M_社員]"
	xStr = xStr & " WHERE [社員区分] <> 0"
	If (xTenpoCd <> "") Then
		xStr = xStr & " AND [M_社員].[店舗CD] = " & xTenpoCd
	End If
    If (xSelectBusho <> "0" ) Then
        For xIdx2 = 0 to UBound(Split(xSelectBusho,","))
            If xIdx2 = 0 Then
                xStr = xStr & " AND ( "
            Else
                xStr = xStr & " OR "
            End If
		    xStr = xStr & " ( [M_社員].[企業CD] = " & CDbl(Left(Split(xSelectBusho,",")(xIdx2),8)) & " AND [M_社員].[部署CD] = " & CDbl(Right(Split(xSelectBusho,",")(xIdx2),4)) & " ) "
        Next
        xStr = xStr & " ) "
    End If
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT [企業CD],[新店舗CD] AS 所属店舗CD,[社員CD],[社員区分],[氏名],[入社年月日],[退社年月日],[本部承認区分]"
	xStr = xStr & ",[管理区分],[管理区分2],[管理区分3],[パスポート有効期間開始],[パスポート有効期間終了]"
	xStr = xStr & ",[ビザ有効期間開始],[ビザ有効期間終了],[在留有効期間開始],[在留有効期間終了] "
	xStr = xStr & " FROM [M_社員]"
	xStr = xStr & " WHERE [社員区分] <> 0 AND [新店舗CD] <> 0"
    If (xSelectBusho <> "0" ) Then
        For xIdx2 = 0 to UBound(Split(xSelectBusho,","))
            If xIdx2 = 0 Then
                xStr = xStr & " AND ( "
            Else
                xStr = xStr & " OR "
            End If
		    xStr = xStr & " ( [M_社員].[企業CD] = " & CDbl(Left(Split(xSelectBusho,",")(xIdx2),8)) & " AND [M_社員].[部署CD] = " & CDbl(Right(Split(xSelectBusho,",")(xIdx2),4)) & " ) "
        Next
        xStr = xStr & " ) "
    End If
	xStr = xStr & " ) AS 従業員"
	xStr = xStr & " LEFT JOIN [M_企業]"
	xStr = xStr & "   ON 従業員.[企業CD] = [M_企業].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & "   ON 従業員.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & "  AND 従業員.所属店舗CD = [M_店舗].[店舗CD]"
	'WHERE句---------------------------------------------------------------
	If afIsTMF611() Then
		xStr = xStr & " WHERE [M_店舗].[FCｵｰﾅｰ企業CD] = " & Session("WK_ComCD")
		If xKigyoCd <> "" Then
			xStr = xStr & " AND 従業員.[企業CD] = " & xKigyoCd
		End If
	Else
		xStr = xStr & " WHERE 従業員.[企業CD] = " & apSearchShain_KigyoCd
	End If
	
	Select Case xRdoYukokigenKubun
	Case 2
		If( xYukokigen_YearMonthDay <> "9999/99/99" )Then
			xStr = xStr & " AND (  "
			xStr = xStr & "        [パスポート有効期間終了] < " & "'" & xYukokigen_YearMonthDay & "'"
			xStr = xStr & "     OR       [ビザ有効期間終了] < " & "'" & xYukokigen_YearMonthDay & "'"
			xStr = xStr & "     OR       [在留有効期間終了] < " & "'" & xYukokigen_YearMonthDay & "'"
			xStr = xStr & " ) "
		Else
			xStr = xStr & " AND (  "
			xStr = xStr & "          [パスポート有効期間開始] <> '0000/00/00' "
			xStr = xStr & "       OR [パスポート有効期間終了] <> '9999/99/99' "
			xStr = xStr & "       OR       [ビザ有効期間開始] <> '0000/00/00' "
			xStr = xStr & "       OR       [ビザ有効期間終了] <> '9999/99/99' "
			xStr = xStr & "       OR       [在留有効期間開始] <> '0000/00/00' "
			xStr = xStr & "       OR       [在留有効期間終了] <> '9999/99/99' "
			xStr = xStr & " ) "
		End If
	Case 1
		xStr = xStr & " AND [パスポート有効期間開始] = '0000/00/00' "
		xStr = xStr & " AND [パスポート有効期間終了] = '9999/99/99' "
		xStr = xStr & " AND       [ビザ有効期間開始] = '0000/00/00' "
		xStr = xStr & " AND       [ビザ有効期間終了] = '9999/99/99' "
		xStr = xStr & " AND       [在留有効期間開始] = '0000/00/00' "
		xStr = xStr & " AND       [在留有効期間終了] = '9999/99/99' "
	Case 2
	End Select
	
	
	If xTenpoCd <> "" Then
		'店舗指定あり
		xStr = xStr & " AND (従業員.[社員区分] = 0 OR 従業員.所属店舗CD = " & xTenpoCd & ")"
	End If
	If xSelectTenpo = "NOSELECT2" Then			xStr = xStr & " AND 従業員.[社員区分]=0"
	If xCodeType = 0 And xCodeFrom <> "" Then	xStr = xStr & " AND 従業員.[社員CD] = " & xCodeFrom
	If xCodeType = 1 And xCodeFrom <> "" Then	xStr = xStr & " AND 従業員.[社員CD] >= " & xCodeFrom
	If xCodeType = 1 And xCodeTo <> "" Then		xStr = xStr & " AND 従業員.[社員CD] <= " & xCodeTo
	If xNameType = 0 And xName <> "" Then		xStr = xStr & " AND 従業員.[氏名] LIKE '%" & xName & "%'"
	If xNameType = 1 And xName <> "" Then		xStr = xStr & " AND 従業員.[氏名] = '" & xName & "'"
	If xNameType = 2 And xName <> "" Then		xStr = xStr & " AND 従業員.[氏名] LIKE '" & xName & "%'"
	If xNameType = 3 And xName <> "" Then		xStr = xStr & " AND 従業員.[氏名] LIKE '%" & xName & "'"
	If xRetire = 1 Then							xStr = xStr & " AND 従業員.[退社年月日] >= '" & Left(cfSetDatetime(), 10) & "'"
	If apSearchShain_Shonin = 1 Then			xStr = xStr & " AND 従業員.[本部承認区分] = 0"
	If apSearchShain_Shonin = 2 Then			xStr = xStr & " AND 従業員.[本部承認区分] = 1"
	'管理区分
	If xIdx > 0 Then
		For xIdx = 0 To Ubound(xKanriArray)
			xStr = xStr & " AND ( CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,従業員.[企業CD]),8)+"
			xStr = xStr &                        "RIGHT('00' + CONVERT(VARCHAR,従業員.[管理区分]),2)) = " & Trim(xKanriArray(xIdx))
			xStr = xStr & "  OR   CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,従業員.[企業CD]),8)+"
			xStr = xStr &				         "RIGHT('00' + CONVERT(VARCHAR,従業員.[管理区分2]),2)) = " & Trim(xKanriArray(xIdx))
			xStr = xStr & "  OR   CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,従業員.[企業CD]),8)+"
			xStr = xStr &					     "RIGHT('00' + CONVERT(VARCHAR,従業員.[管理区分3]),2)) = " & Trim(xKanriArray(xIdx)) & ") "
		Next
	End If
	
	
	'GROUP句---------------------------------------------------------------
	If apSearchShain_SortOrder <> 1 Then
		xStr = xStr & " GROUP BY 従業員.[企業CD],[企業略称],従業員.[社員CD],従業員.[社員区分],従業員.[氏名],従業員.[入社年月日]"
	End If
	'ORDER句---------------------------------------------------------------
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [企業CD]"
	Select Case apSearchShain_SortOrder
	Case 1
		xStr = xStr & ",店舗"
	Case 3
		xStr = xStr & ",従業員.[入社年月日]"
	End Select
	xStr = xStr & ",[社員CD]"
	
	afGetSearchShainSql = xStr
	
End Function

Sub asSearchShain_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchShain_MessageHtml
'*	機能概要		: 検索結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="80px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
