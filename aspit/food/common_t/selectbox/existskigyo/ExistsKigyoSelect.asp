<!-- Rev 13.3.19 ExistsKigyoSelect.asp -->

<%
'************************************************************************
'*  ファイル名　　: ExistsKigyoSelect.asp
'*  機能概要　　　: 企業セレクト共通処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>

<%
Function cfIsExsistExistsKigyoList(vDbConnectFlag, xExistsTable)
'************************************************************************
'*  関数名　　: Function cfIsExsistExistsKigyoList()
'*  機能概要　: 企業リストデータの存在チェック
'*  引数　　　: vLogonShiireCd   : ログオン仕入先CD
'*  　　　　　: vLogonEigyoshoCd : ログオン営業所CD
'*  　　　　　: vMode            : 0:M_企業仕入先から取得
'*  　　　　　:                  : 1:M_仕入先営業所設定から取得(閉店店舗も対応)
'*  　　　　　: vDbConnectFlag   : DB接続フラグ
'*  戻り値　　: True:存在する False:存在しない
'*  備考　　　: どのテーブルから取得するかは、vModeにより変更すること
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
	
	cfIsExsistExistsKigyoList = False
	
	xSql = ""
	xSql = xSql & " SELECT top 1 M_企業.企業CD"
	xSql = xSql & "       ,M_企業.企業略称"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM " & xExistsTable & " GROUP BY 企業CD) AS EXISTSTABLE"
	xSql = xSql & "  ON M_企業.企業CD=EXISTSTABLE.企業CD  "
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, vDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistExistsKigyoList(ExistsKigyoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistExistsKigyoList = True
	End Select
	
End Function
%>
