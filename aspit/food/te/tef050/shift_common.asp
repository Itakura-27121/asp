<!-- shift_common.asp -->
<%
'************************************************************************
'*  ファイル名　　: shift_common.asp
'*  機能概要　　　: シフト設定画面の共通処理
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'*                : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%
'取得項目
Dim apstrShinseiShainData()
Dim aplngShinseiShainCnt
'引継項目
Dim apstrShinseiDate
Dim apstrShinseiShukkin
Dim apstrShinseiTaikin
Dim apstrShinseiShainCd
Dim apstrShinseiShainNm
Dim apstrShinseiKinmu
Dim apstrShinseiTenpoCd
Dim apstrShinseiBushoCd
Dim apstrShinseiComment
Dim apstrShinseiDateFrom
Dim asptrShinseiDateTo
Dim apstrShinseiShukkinOKFlg
'登録項目
Dim apstrSelShinseiDate
Dim apstrSelShinseiShukkin
Dim apstrSelShinseiTaikin
Dim apstrSelShinseiShainCd
Dim apstrSelShinseiKinmu
Dim apstrSelShinseiShubetu
Dim apstrSelShinseiTenpoCd
Dim apstrSelShinseiBushoCd
Dim apstrSelShinseiComment
Dim apstrSelShinseiShukkinOKFlg
%>

<%
Function afGetShinseiShainList()
'************************************************************************
'*  関数名　　　: Function afGetShinseiShainList()
'*  機能概要　　: 従業員リストデータ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	afGetShinseiShainList = False

	xSql = ""
    'TODO 表示用社員CDに変更：表示用社員CDに変更すると画面の中でいうと”勤務区分”のところが上手くいかなくなる
	xSql = xSql & "SELECT 社員CD "
	xSql = xSql & "     , 氏名 "
	xSql = xSql & "  FROM M_社員 "
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "   AND M_社員.退社年月日 >= '" & apstrDateFrom & "'"
	'** 検索条件 **
	If CStr(apstrKensakuTenpoCD) <> "" Then
		xSql = xSql & " AND ( CASE WHEN 新店舗開始日 <= '" & apstrDateTo & "' THEN 新店舗CD ELSE 店舗CD END ) = " & apstrKensakuTenpoCD
	End If
	If CStr(apstrSelBushoCode) <> "0" Then
		xSql = xSql & " AND ( CASE WHEN 新店舗開始日 <= '" & apstrDateTo & "' THEN 新部署CD ELSE M_社員.部署CD END ) = " & apstrSelBushoCode
	End If
	If CStr(apstrShainCode) <> "" Then
		xSql = xSql & " AND 表示用社員CD = " & apstrShainCode
	End If
	Select Case apstrJugyouinKubun
		Case "1"
		'社員
			xSql = xSql & " AND 社員区分 = 0 "
		Case "2"
		'PA
			xSql = xSql & " AND 社員区分 <> 0 "
	End Select
	'** ORDER BY **
	xSql = xSql & " ORDER BY M_社員.企業CD, M_社員.表示用社員CD "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngShinseiShainCnt, apstrShinseiShainData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetShinseiShainList(shift_common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select


	afGetShinseiShainList = True

End Function
%>


<%
Function afGetShozokuTenpoCdBushoCd(ByVal vKigyoCode, ByVal vShainCode, ByVal vDate, ByRef rTenpoCode, ByRef rBushoCode)
'************************************************************************
'*  関数名　　　: Function afGetShozokuTenpoCdBushoCd()
'*  機能概要　　: 所属店舗CD・所属部署CDの取得
'*  引数　　　　: vKigyoCode : 企業CD
'*  　　　　　　: vShainCode : 社員CD
'*  　　　　　　: vDate      : 日付
'*  　　　　　　: rTenpoCode : 所属店舗CD(戻り値)
'*  　　　　　　: rBushoCode : 所属部署CD(戻り値)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応(当関数をshift_common.aspへ移動) by 藤本
'************************************************************************
Dim xSql
Dim xCount
Dim xData()

	afGetShozokuTenpoCdBushoCd = False

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END AS 応援元店舗CD "
	xSql = xSql & "      , CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END AS 応援元部署CD "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 社員CD = " & vShainCode
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetShozokuTenpoCdBushoCd(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
	End Select
	rTenpoCode = xData(0,0)
	rBushoCode = xData(1,0)

	afGetShozokuTenpoCdBushoCd = True

End Function
%>