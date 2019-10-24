<!-- download.asp -->
<%
'************************************************************************
'*  ファイル名　　: download.asp
'*  機能概要　　　: CSVﾀﾞｳﾝﾛｰﾄﾞ
'*  備考　　　　　:
'*  更新履歴　　　: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'*                  : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim apMeisaiData()


Function afDownLoad()
'************************************************************************
'*	関数名			: Function afDownLoad
'*	機能概要		: CSVﾀﾞｳﾝﾛｰﾄﾞ
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'*                  : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	Dim xSql
	Dim xStrHeadder(1,10)
	
	On Error Resume Next

	afDownLoad = False
	
	'ﾍｯﾀﾞｰ情報(自店舗分)
	xStrHeadder(0, 0)="企業CD"
	xStrHeadder(0, 1)="企業名称"
	xStrHeadder(0, 2)="従業員CD"
	xStrHeadder(0, 3)="氏名"
	xStrHeadder(0, 4)="年月日"
	xStrHeadder(0, 5)="警告カテゴリ"
	xStrHeadder(0, 6)="警告内容"
	xStrHeadder(0, 7)="店舗CD"
	xStrHeadder(0, 8)="店舗名称"
	xStrHeadder(0, 9)="従業員区分"
	xStrHeadder(0, 10)="従業員区分名称"

		
	xStrHeadder(1, 0)="1"
	xStrHeadder(1, 1)="0"
	xStrHeadder(1, 2)="1"
	xStrHeadder(1, 3)="0"
	xStrHeadder(1, 4)="0"
	xStrHeadder(1, 5)="1"
	xStrHeadder(1, 6)="0"
	xStrHeadder(1, 7)="1"
	xStrHeadder(1, 8)="0"
	xStrHeadder(1, 9)="1"
	xStrHeadder(1, 10)="0"

	'データ取得
	If Not afGetMeisaiOutputData() Then
		Exit Function
	End If
	
    Call csWriteAccessLogSuccess("警告者一覧（csv）")

	'CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出	
	Call asDownLoad(xStrHeadder,apMeisaiData)
	
	'正常終了
	afDownLoad = True
	
End Function

Function afGetMeisaiOutputData()
'************************************************************************
'*  関数名　　: Function afGetMeisaiOutputData() 
'*  機能概要　: 明細出力データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xIdy
	Dim xKey
	Dim xData()
	
On Error Resume Next
	
	afGetMeisaiOutputData = False
	
	'CSVデータ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   企業CD"
	xSql = xSql & "   , 企業名称L"
	xSql = xSql & "   , 従業員CD"
	xSql = xSql & "   , 氏名"
	xSql = xSql & "   , 年月日"
	xSql = xSql & "   , 警告カテゴリ名称"
	xSql = xSql & "   , 警告内容"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 店舗名称"
	xSql = xSql & "   , 従業員区分"
	xSql = xSql & "   , 従業員区分名称 "
	xSql = xSql & " FROM"
	xSql = xSql & "   SVB_警告者一覧 "
	xSql = xSql & " WHERE"
	xSql = xSql & "   SESSIONID = '" & Session.sessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & Request("hidWkCreateDate_DL") & "'"
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & cfGetServerName() & "'"
 	xSql = xSql & " ORDER BY "
 	xSql = xSql & "      CASE WHEN 企業CD = " & CLng(Trim(CStr(Session("Wk_ComCd")))) & " THEN 0 ELSE 企業CD END "
 	xSql = xSql & "     ,店舗CD "
 	If  Cint(Request("hidHyojijun_DL")) = P_CON_JUGYOINJUN Then
 '【従業員順に表示】
 		xSql = xSql & "     , 従業員区分"
 		xSql = xSql & "     , 従業員CD"
 		xSql = xSql & "     , 年月日"
 		xSql = xSql & "     , 警告CD"
 	Else
 '【対象期間順に表示】
 		xSql = xSql & "     , 年月日"
 		xSql = xSql & "     , 従業員区分"
 		xSql = xSql & "     , 従業員CD"
 		xSql = xSql & "     , 警告CD"

 	End If

	Select Case cfMkArraySearchData(xSql,xCnt,apMeisaiData,False)
		Case SQL_NG
			'SQLエラー
			Call csOutputLogTxt(Err.Number, "afGetMeisaiOutputData(download.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintDLErrFlg = P_CON_ERR_SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintDLErrFlg = P_CON_ERR_SQL_DATA_NONE
			Exit Function
	End Select
	
	afGetMeisaiOutputData = True

End Function

Sub	asDownLoad(ByVal apStrHeader(), ByVal apStrData())
'************************************************************************
'*  関数名　　	: asDownLoad 
'*  機能概要　	: データダウンロード(csv)
'*  引数　　　	: apStrHeader :ヘッダ情報(二次元配列)
'*				:              1、3行目_ﾍｯﾀﾞｰ名称
'*				:              2、4行目_数値文字ﾌﾗｸﾞ(1:数値)
'*				: apStrData   :ダウンローどデータ(二次元配列)
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
Dim xStrCsv    
Dim xIntIdx_c
Dim xIntIdx_r

    'ダウンロード
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=keikokusyaitiran.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'データクリア
	xStrCsv = ""

	'ヘッダーセット
	For xIntIdx_c = 0 To Ubound(apStrHeader,2)
		xStrCsv = xStrCsv & """" & apStrHeader(0,xIntIdx_c) & ""","
	Next
	
	xStrCsv = xStrCsv & VbNewLine
	
	'カウンタ初期化
	xIntIdx_r = 0
	Do Until xIntIdx_r > Ubound(apStrData,2)
		For xIntIdx_c = 0 To Ubound(apStrHeader,2)
			'数値判断
			If Cint(apStrHeader(1,xIntIdx_c))=0 Then
				'文字列
				xStrCsv = xStrCsv & """" & apStrData(xIntIdx_c,xIntIdx_r) & ""","
			Else
				'数値
				xStrCsv = xStrCsv & apStrData(xIntIdx_c,xIntIdx_r) & ","
			End If
	    Next

	    xStrCsv = xStrCsv & VbNewLine
	    xIntIdx_r = xIntIdx_r + 1
	    Response.Write xStrCsv
	    Response.flush
		xStrCsv=""
	Loop
    
    Response.End

End Sub
%>