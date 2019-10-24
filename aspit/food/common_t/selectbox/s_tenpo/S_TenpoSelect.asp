<!-- Rev 11.11.22 S_TenpoSelect.asp -->

<%
'************************************************************************
'*  ファイル名　　: S_TenpoSelect.asp
'*  機能概要　　　: 店舗セレクト共通処理
'*  備考　　　　　: 仕入先ﾛｸﾞｲﾝ時使用
'*  更新履歴　　　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
%>

<%
Function cfIsExsistSTenpoList(vLogonShiireCd, vLogonEigyoshoCd, vMode, vDbConnectFlag)
'************************************************************************
'*  関数名　　: Function cfIsExsistSTenpoList()
'*  機能概要　: 店舗リストデータの存在チェック
'*  引数　　　: vLogonShiireCd   : ログオン仕入先CD
'*  　　　　　: vLogonEigyoshoCd : ログオン営業所CD
'*  　　　　　: vMode            : 0:M_企業仕入先から取得
'*  　　　　　:                  : 1:M_仕入先営業所設定から取得
'*  　　　　　: vDbConnectFlag   : DB接続フラグ
'*  戻り値　　: True:存在する False:存在しない
'*  備考　　　: どのテーブルから取得するかは、vModeにより変更すること
'*  更新履歴　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
	
	cfIsExsistSTenpoList = False
	
	Select Case CStr(vMode)
	Case "0"
		'●●M_企業仕入先から取得●●
		xSql = ""
		xSql = xSql & "SELECT TOP 1 M_企業仕入先.*"
		xSql = xSql & "  FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_企業"
		xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
		xSql = xSql & " WHERE M_企業仕入先.仕入先CD = " & vLogonShiireCd
	Case "1"
		'●●M_仕入先営業所設定から取得●●※閉店店舗対応
		xSql = ""
		xSql = xSql & " SELECT  TOP 1 M_店舗仕入先選択.*"
		xSql = xSql & "   FROM M_店舗仕入先選択"
		xSql = xSql & "   LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "     ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "    AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "    AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "   LEFT JOIN M_企業"
		xSql = xSql & "     ON M_企業.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "  INNER JOIN M_店舗"
		xSql = xSql & "     ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "    AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "   LEFT JOIN M_店舗詳細"
		xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "   LEFT JOIN M_企業修正"
		xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_企業修正.企業CD"
		xSql = xSql & "  WHERE M_店舗仕入先選択.仕入先CD = " & vLogonShiireCd
		If CStr(vLogonEigyoshoCd) = "0" Then
			xSql = xSql & " AND M_仕入先営業所設定.営業所CD IS NULL"
		Else
			xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & vLogonEigyoshoCd
		End If
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, vDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistSTenpoList(S_TenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistSTenpoList = True
	End Select
	
End Function
%>
