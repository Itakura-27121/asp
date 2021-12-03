<%@ Language=VBScript %>
<%Option Explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票出力処理
'*  備考        : 
'*  更新履歴    : Rev 10.3.31 SVF化、FCｼﾞｰｻﾞｰSVR機能追加 by oisi
'*              : Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'*              : Rev 12.12.12 帳票のポップアップ機能追加　by 渡邉
'*              : Rev 16.2.19  ブラウザタイトル追加 by tamura
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd			'エラーコード
	Dim apstrSysDate		'システム日付
	Dim apstrSessionID		'セッションID
	Dim apstrLogonUserID	'ログオンユーザID
	Dim aplngLogonKigyoCd	'ログオン企業CD
	Dim aplngLogonTenpoCd	'ログオン店舗CD
	Dim apintLogonTenpoKbn	'店舗区分(0：店舗 1:本部)
	'前画面入力値格納用変数
	Dim apstrReqDateFrom	'仕入日FROM
	Dim apstrReqDateTo		'仕入日TO
	Dim apintReqSyukeiTani '集計単位(0:大分類 1:集計分類)
	Dim apintReqTani		'出力単位(0:地区計 1:業態計)
	Dim apintReqMeisai		'明細(0:店舗 1:部門 2:店舗/部門 3:無)
	Dim apintReqKamoku		'科目集計(0:有(科目構成比) 1:有 2:無)
	Dim apintReqChiku		'地区/業態計(0:有 1:無)	
	Dim apintReqGoukei		'企業合計(0:有 1:無)
	Dim apstrReqSelKigyoCd	'選択企業CD(0:選択なし それ以外:選択企業CD)
	Dim apstrReqSelTenpoCd	'選択店舗CD(NOSELECT:選択なし それ以外:選択店舗CD)
	Dim apstrReqKintenbi	'基準日
	Dim apstrReqPop			'出力設定(0:通常 1:ポップアップ)
	'その他変数
	Dim apstrTenpoCdCsv		'処理対象店舗CDのCSV
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_StyleSheet %>">
<title>分類別仕入実績表  プレビュー</title>
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

function ajPrevOn_Pop()
{
	opener.parent.fraCommand.imgKensaku.removeAttribute("disabled");
	opener.parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

//-->
</script>
<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名		: Sub asMain()
'*  版数		: 001
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		: 
'*  更新履歴	: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*				: 2009/02/19 Ver 9.2.19 イートアンド対応 by 北原
'*				: 2010/03/31 Rev 10.3.31 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*				: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'************************************************************************
    Dim xIdx
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'******* 進捗バー 初期化 *******
	Call csSetPGSTATUS_H()
	apcntStatus = 20
	
	
	'-------------------------------------
	' システム値/前画面入力値取得
	'-------------------------------------
	apstrSysDate       = cfSetDatetime()
	apstrSessionID	   = Trim(CStr(Request("hidSessionId")))		'セッションID
	apstrLogonUserID   = Trim(CStr(Request("hidUserId")))			'ログオンユーザID
	aplngLogonKigyoCd  = CLng(Trim(CStr(Request("hidKigyoCd"))))	'ログオン企業CD
	aplngLogonTenpoCd  = CLng(Trim(CStr(Request("hidTenpoCd"))))	'ログオン店舗CD
	apintLogonTenpoKbn = CInt(Trim(CStr(Request("hidTenpoKbn"))))	'店舗区分
	apstrReqDateFrom   = Trim(CStr(Request("TaishoFrom_Year"))) & "/" & Trim(CStr(Request("TaishoFrom_Month"))) & "/" & Trim(CStr(Request("TaishoFrom_Day")))
	apstrReqDateTo     = Trim(CStr(Request("TaishoTo_Year"))) & "/" & Trim(CStr(Request("TaishoTo_Month"))) & "/" & Trim(CStr(Request("TaishoTo_Day")))
	apintReqMeisai     = CInt(Trim(CStr(Request("hidMeisai"))))
	apintReqTani       = CInt(Trim(CStr(Request("hidTani"))))
	apintReqKamoku     = CInt(Trim(CStr(Request("hidKamoku"))))
	apintReqChiku      = CInt(Trim(CStr(Request("hidChiku"))))
	apintReqGoukei     = CInt(Trim(CStr(Request("hidGokei"))))
	apstrReqKintenbi   = Trim(CStr(Request("hidKitenbi")))
	apstrReqSelKigyoCd = Replace(CStr(Request("selKigyoList")), " ", "")
	apstrReqSelTenpoCd = Replace(CStr(Request("selTenpoList")), " ", "")
	apintReqSyukeiTani = CInt(Trim(CStr(Request("hidSyukeiTani"))))
	apstrReqPop        = CInt(Trim(CStr(Request("hidPop"))))
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'-------------------------------------
	' DB接続
	'-------------------------------------
	If Not cfConnectDatabase() Then
		apintErrCd = 90
		Call asErrorHTML()
		Exit Sub
	End If
	
	'操作監視履歴(開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'-------------------------------------
	' 抽出対象店舗のCSVを取得
	'-------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
    End If
    
    '******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'-------------------------------------
	' 実績データの存在チェック
	'-------------------------------------
	If Not afIsExsistData() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
    End If
    
    '******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'-------------------------------------
	' ワークテーブルに実績データ登録
	'-------------------------------------
	If Not afCreateWkData() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
    
    '-------------------------------------
	' 比率、構成比を計算して更新更新
	'-------------------------------------
	If Not afUpdData() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
    End If
    
    '******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'-------------------------------------
	' 帳票表示処理実行
	'-------------------------------------
	If Not afOpenRpt() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'DB接続解除
	Call cfCloseDatabase

End Sub
%>


<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象店舗CDCSVの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/03/24 Ver 001 版数を001とする by 樋野
'************************************************************************
	
	afSetOutputKigyoTenpo = False
	
	'前画面での店舗選択が"選択なし"の場合、全店舗分のCSV文字列を取得する
	If (InStr(apstrReqSelTenpoCd, "NOSELECT") <> 0) Or (apstrReqSelTenpoCd = "") Then
		If Not cfGetTenpoCSV(aplngLogonKigyoCd, apstrLogonUserID, "", Right(Session("PROCID"),1), apstrTenpoCdCsv, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(meisai.asp):店舗CSV取得ｴﾗｰ", "Error", "gsr070")
			apintError = 99
			Exit Function
		End If
	Else
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		apstrTenpoCdCsv = "'" & Replace(apstrReqSelTenpoCd, ",", "','") & "'"
	End If
	
	afSetOutputKigyoTenpo = True
End Function
%>


<%
Function afIsExsistData
'************************************************************************
'*  関数名      : Function afIsExsistData()
'*  版数        : 001
'*  機能概要    : 実績データの存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 2010/03/31 Rev 10.3.31 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afIsExsistData = False
	
	'仕入日日次実績ファイルの該当データチェック
	xSql = ""
	xSql = xSql & "SELECT DISTINCT S_仕入日次実績F.企業CD"
	xSql = xSql & "  FROM S_仕入日次実績F "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE 1=1"
	If apstrReqSelKigyoCd <> "0" Then
		xSql = xSql & "           AND 企業CD = " & apstrReqSelKigyoCd
	End If
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then
		xSql = xSql & "           AND 店舗CD IN (" & apstrTenpoCdCsv & ")"
	Else
		xSql = xSql & "           AND Right('0000000' + Convert(Varchar, 企業CD), 8)"
		xSql = xSql & "               + Right('000'   + Convert(Varchar, 店舗CD), 4) IN (" & apstrTenpoCdCsv & ")"
	End If
	xSql = xSql & "       ) M_店舗"
	xSql = xSql & "    ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " WHERE 仕入日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt,xTempTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afIsExsistData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr070")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select	
	
	'正常終了
	afIsExsistData = True
	
End Function
%>


<%
Function afCreateWkData
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : レポート発行用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: 2010/03/31 Rev 10.3.31 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'************************************************************************
	
	afCreateWkData = False
	
	'★ 集計の度合別に分けて、登録処理を個別に実行する ★
	
	'① 部門別データを登録
	If apintReqMeisai = 1 Or apintReqMeisai = 2 Then
		If Not afInsertWorkData(1) Then
			Exit Function
		End If
	End If
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'② 店舗別データを登録
	If apintReqMeisai = 0 Or apintReqMeisai = 2 Then
		If Not afInsertWorkData(2) Then
			Exit Function
		End If
	End If
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'③ 地区/業態合計データを登録
	If apintReqChiku = 0 Then
		If Not afInsertWorkData(3) Then
			Exit Function
		End If
	End If
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'④ 企業合計データを登録
	If apintReqGoukei = 0 Then
		If Not afInsertWorkData(4) Then
			Exit Function
		End If
	End If
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'正常終了
	afCreateWkData = True
	
End Function
%>


<%
Function afInsertWorkData(vType)
'************************************************************************
'*  関数名　　: function afInsertWorkData
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータをワークにinsert
'*  引数　　　: vType(1:部門別 2:店舗別 3:地区/業態合計 4:企業合計)
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/18 Ver 9.2.18 新規作成 by 北原
'*			　: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'*			　: Rev 16.2.19  タイムアウト対応(S_仕入日次実績F #temp対応 新系のSQL発行処理に一部変更) by tamura
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim ySql
	Dim xSqlTenpoM
	Dim xstrChiku
	Dim xstrTenpo
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
On Error Resume Next
	
	afInsertWorkData = False
	
	'----------------------------------------------
	'　条件別の文字列を設定
	'----------------------------------------------
	If apintReqTani = 0 Then
		xstrChiku = "地区"
	Else
		xstrChiku = "業態"
	End If
	If apintLogonTenpoKbn = 1 Then
		xstrTenpo = ""
	Else
		xstrTenpo = "店舗"
	End If
	
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'    ⇒ 実績ﾃﾞｰﾀ登録と同時に表示企業名も登録する
	'----------------------------------------------
	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngLogonTenpoCd, Session("Wk_ComType"), "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gsr070")
		apintErrCd = 99
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　店舗マスタ用のｻﾌﾞｸｴﾘを用意しておく
	'    ⇒ 抽出SQLの速度UPのため
	'----------------------------------------------
	xSqlTenpoM = ""
	xSqlTenpoM = xSqlTenpoM & " (SELECT *"
	xSqlTenpoM = xSqlTenpoM & "    FROM M_店舗 WITH(NOLOCK) "
	xSqlTenpoM = xSqlTenpoM & "   WHERE 1=1"
	If apstrReqSelKigyoCd <> "0" Then
		xSqlTenpoM = xSqlTenpoM & "     AND 企業CD = " & apstrReqSelKigyoCd
	End If
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then
		xSqlTenpoM = xSqlTenpoM & "     AND 店舗CD IN (" & apstrTenpoCdCsv & ")"
	Else
		xSqlTenpoM = xSqlTenpoM & "     AND Right('0000000' + Convert(Varchar, 企業CD), 8)"
		xSqlTenpoM = xSqlTenpoM & "         + Right('000'   + Convert(Varchar, 店舗CD), 4) IN (" & apstrTenpoCdCsv & ")"
	End If
	xSqlTenpoM = xSqlTenpoM & ") M_店舗 "
	
	xSql = ""
	'----------------------------------------------
	'　S_仕入日次実績Fの#tempを生成
	'----------------------------------------------
	xSql = xSql & " SET NOCOUNT ON "
	xSql = xSql & " SELECT S_仕入日次実績F.* INTO #temp_shiirenitijijisseki "
	xSql = xSql & " FROM " & xSqlTenpoM
	xSql = xSql & " LEFT JOIN S_仕入日次実績F WITH(NOLOCK) "
	xSql = xSql & " ON  S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & " AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " WHERE S_仕入日次実績F.企業CD IS NOT NULL "
	xSql = xSql & " AND  (   仕入日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                OR 仕入日 IS NULL"
	xSql = xSql & "               )"
	xSql = xSql & ";"
	xSql = xSql & " CREATE NONCLUSTERED INDEX [temp_shiirenitijijisseki_idx] "
	xSql = xSql & " ON [dbo].[#temp_shiirenitijijisseki] ([企業CD],[店舗CD],[部門CD],[仕入日],[仕入先CD],[企業食材CD]); "
	
	'----------------------------------------------
	'　大分類を明細とする実績金額取得SQLを生成
	'    ⇒ 引数値に応じて集計の度合いを変更する
	'----------------------------------------------
	If vType = 1 Then
		xSql = xSql & "SELECT "
	Else
		xSql = xSql & "SELECT DISTINCT"
	End If
	xSql = xSql & "       M_店舗.企業CD"
    xSql = xSql & "     , IsNull(" & xstrItemKigyoCD_L &   ", 0) AS 企業CDL"
	xSql = xSql & "     , IsNull(" & xstrItemKigyoNM_L &   ", '') AS 企業名称L"
	xSql = xSql & "     , IsNull(" & xstrItemKigyoDisp_R & ", '') AS 企業名称R"
    Select Case vType
		Case 1	'部門別
			xSql = xSql & "     , M_店舗." & xstrChiku & "CD AS 地区CD"
			xSql = xSql & "     , M_" & xstrChiku & "." & xstrChiku & "名称"
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , IsNull(" & xstrItemTenpoNM & ", '') AS 店舗名称"
			xSql = xSql & "     , CASE WHEN M_部門.部門CD IS NULL THEN 0 ELSE M_部門.部門CD END AS 部門CD"
			xSql = xSql & "     , M_部門.部門名称 AS 部門名称"
		Case 2	'店舗別
			xSql = xSql & "     , M_店舗." & xstrChiku & "CD AS 地区CD"
			xSql = xSql & "     , M_" & xstrChiku & "." & xstrChiku & "名称"
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , IsNull(" & xstrItemTenpoNM & ", '') AS 店舗名称"
			xSql = xSql & "     , 99999 AS 部門CD"	'部門CDを99999とする
			xSql = xSql & "     , '' AS 部門名称"
		Case 3	'地区/業態計
			xSql = xSql & "     , M_店舗." & xstrChiku & "CD AS 地区CD"
			xSql = xSql & "     , M_" & xstrChiku & "." & xstrChiku & "名称"
			xSql = xSql & "     , 99999 AS 店舗CD"	'店舗CDを99999とする
			xSql = xSql & "     , '" & xstrChiku & "合計' AS 店舗名称"
			xSql = xSql & "     , 99999 AS 部門CD"
			xSql = xSql & "     , '合計' AS 部門名称"
		Case 4	'企業合計
			xSql = xSql & "     , 99999 AS 地区CD"	'地区CDを99999とする
			xSql = xSql & "     , '総合計' AS 地区名称"
			xSql = xSql & "     , 99999 AS 店舗CD"
			xSql = xSql & "     , '総合計' AS 店舗名称"
			xSql = xSql & "     , 99999 AS 部門CD"
			xSql = xSql & "     , '合計' AS 部門名称"
	End Select
	If apintReqKamoku = 2 then
		xSql = xSql & "     , 0 AS 科目CD"
		xSql = xSql & "     , '' AS 科目名" 
	Else
		xSql = xSql & "     , M_大分類.科目CD AS 科目CD"
		xSql = xSql & "     , M_科目.科目名称 AS 科目名" 
	End If
	xSql = xSql & "     , CASE WHEN WK_店舗別実績.仕入実績金額 IS NULL THEN 0 ELSE WK_店舗別実績.仕入実績金額 END AS 店舗合計金額"
	xSql = xSql & "     , CASE WHEN WK_科目別実績.仕入実績金額 IS NULL THEN 0 ELSE WK_科目別実績.仕入実績金額 END AS 科目合計金額"
	xSql = xSql & "     , M_大分類.大分類CD"
	xSql = xSql & "     , M_大分類.大分類名称"
	xSql = xSql & "     , CASE WHEN WK_大分類別実績.仕入実績金額  IS NULL THEN 0 ELSE WK_大分類別実績.仕入実績金額  END AS 仕入実績金額"
	xSql = xSql & "     , CASE WHEN M_大分類.大分類CD = 0 THEN 99999 ELSE M_大分類.大分類CD END ｿｰﾄ用分類CD"
	
	xSql = xSql & "  FROM " & xSqlTenpoM
	xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗詳細 WITH(NOLOCK) "
    xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
    xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
    xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正 WITH(NOLOCK) "
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
 	If apintReqSyukeiTani = 0 Then	'集計単位=大分類
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_大分類 WITH(NOLOCK) "
	Else							'集計単位=集計分類
		xSql = xSql & "  LEFT JOIN (" 
		xSql = xSql & "       SELECT DISTINCT "
		xSql = xSql & "        M_大分類.企業CD"
		xSql = xSql & "       ,ISNULL(M_集計分類関連.集計分類CD,0) as 大分類CD"
		xSql = xSql & "       ,ISNULL(M_集計分類.集計分類名称,'未設定') as 大分類名称"
		If apintReqKamoku = 2 then
			xSql = xSql & "       ,0 AS 科目CD"
		Else
			xSql = xSql & "       ,M_大分類.科目CD"
		End If
		xSql = xSql & "       FROM M_大分類 WITH(NOLOCK) " 
		xSql = xSql & "       LEFT JOIN M_集計分類関連 WITH(NOLOCK) "
		xSql = xSql & "         ON  M_大分類.企業CD=M_集計分類関連.企業CD"
		xSql = xSql & "         AND M_大分類.大分類CD=M_集計分類関連.大分類CD"
		xSql = xSql & "       LEFT JOIN M_集計分類 WITH(NOLOCK) "
		xSql = xSql & "         ON  M_集計分類関連.企業CD=M_集計分類.企業CD"
		xSql = xSql & "         AND M_集計分類関連.集計分類CD=M_集計分類.集計分類CD "
		xSql = xSql & "  ) AS M_大分類"
	End If
	xSql = xSql & "    ON M_店舗.企業CD = M_大分類.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_科目 WITH(NOLOCK) "
	xSql = xSql & "    ON M_大分類.企業CD = M_科目.企業CD"
	xSql = xSql & "   AND M_大分類.科目CD = M_科目.科目CD"
	If vType <= 1 Then	'必要な場合、M_部門をJOIN
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_部門 WITH(NOLOCK) "
		xSql = xSql & "	   ON M_店舗.企業CD = M_部門.企業CD"
		xSql = xSql & "	  AND M_店舗.店舗CD = M_部門.店舗CD"
	End If
	If vType <= 3 Then	'必要な場合、M_地区 or M_業態をJOIN
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_" & xstrChiku & " WITH(NOLOCK) "
		xSql = xSql & "    ON M_店舗.企業CD = M_" & xstrChiku & ".企業CD "
		xSql = xSql & "   AND M_店舗." & xstrChiku & "CD = M_" & xstrChiku & "." & xstrChiku & "CD "
	End If
	xSql = xSql & "  LEFT JOIN"	'***** 大分類別の実績データを集計したｻﾌﾞｸｴﾘをJOIN *****
	xSql = xSql & "       (SELECT S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "             , M_店舗." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_企業食材.大分類CD"
	xSql = xSql & "             , SUM(S_仕入日次実績F." & xstrTenpo & "仕入実績金額) AS 仕入実績金額"
	xSql = xSql & "          FROM #temp_shiirenitijijisseki AS S_仕入日次実績F" 
	If apintReqSyukeiTani = 0 Then	'集計単位=大分類
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業食材 WITH(NOLOCK) "
	Else							'集計単位=集計分類
		xSql = xSql & "          LEFT JOIN ("
		xSql = xSql & "              SELECT DISTINCT "
 		xSql = xSql & "               M_企業食材.企業CD"
		xSql = xSql & "              ,ISNULL(M_集計分類関連.集計分類CD,0) as 大分類CD"
		xSql = xSql & "              ,M_企業食材.企業食材CD"
		xSql = xSql & "              FROM M_企業食材 WITH(NOLOCK) "
		xSql = xSql & "              LEFT JOIN M_集計分類関連 WITH(NOLOCK) "
		xSql = xSql & "                ON  M_企業食材.企業CD=M_集計分類関連.企業CD"
		xSql = xSql & "                AND  M_企業食材.大分類CD=M_集計分類関連.大分類CD"	
		xSql = xSql & "         ) AS M_企業食材"	
	End If
	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_企業食材.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               " & xSqlTenpoM
	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                OR S_仕入日次実績F.仕入日 IS NULL"
	xSql = xSql & "               )"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "             , M_店舗." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_企業食材.大分類CD"
	xSql = xSql & "       ) WK_大分類別実績"
	xSql = xSql & "    ON M_店舗.企業CD = WK_大分類別実績.企業CD"
	xSql = xSql & "   AND M_大分類.大分類CD = WK_大分類別実績.大分類CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_大分類別実績.店舗CD"
			xSql = xSql & "   AND IsNull(M_部門.部門CD, 0) = WK_大分類別実績.部門CD"
		Case 2	'店舗別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_大分類別実績.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "   AND M_店舗." & xstrChiku & "CD = WK_大分類別実績." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "  LEFT JOIN"	'***** 店舗別の実績データを集計したｻﾌﾞｸｴﾘをJOIN *****
	xSql = xSql & "       (SELECT S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "             , M_店舗." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , SUM(S_仕入日次実績F." & xstrTenpo & "仕入実績金額) AS 仕入実績金額"
	xSql = xSql & "          FROM #temp_shiirenitijijisseki AS S_仕入日次実績F"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               " & xSqlTenpoM
	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                OR S_仕入日次実績F.仕入日 IS NULL"
	xSql = xSql & "               )"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "             , M_店舗." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "       ) WK_店舗別実績"
	xSql = xSql & "    ON M_店舗.企業CD = WK_店舗別実績.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_店舗別実績.店舗CD"
			xSql = xSql & "   AND IsNull(M_部門.部門CD, 0) = WK_店舗別実績.部門CD"
		Case 2	'店舗別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_店舗別実績.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "   AND M_店舗." & xstrChiku & "CD = WK_店舗別実績." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "  LEFT JOIN"	'***** 科目別の実績データを集計したｻﾌﾞｸｴﾘをJOIN *****
	xSql = xSql & "       (SELECT S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "             , M_店舗." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_大分類.科目CD"
	xSql = xSql & "             , SUM(S_仕入日次実績F." & xstrTenpo & "仕入実績金額) AS 仕入実績金額"
	xSql = xSql & "          FROM #temp_shiirenitijijisseki AS S_仕入日次実績F"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_企業食材 WITH(NOLOCK) "
	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_企業食材.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               " & xSqlTenpoM
	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_大分類 WITH(NOLOCK) "
	xSql = xSql & "            ON M_企業食材.企業CD = M_大分類.企業CD"
	xSql = xSql & "           AND M_企業食材.大分類CD = M_大分類.大分類CD"	
	xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                OR S_仕入日次実績F.仕入日 IS NULL"
	xSql = xSql & "               )"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "             , M_店舗." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_大分類.科目CD"
	xSql = xSql & "       ) WK_科目別実績"
	xSql = xSql & "    ON M_店舗.企業CD = WK_科目別実績.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_科目別実績.店舗CD"
			xSql = xSql & "   AND IsNull(M_部門.部門CD, 0) = WK_科目別実績.部門CD"
		Case 2	'店舗別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_科目別実績.店舗CD"
		Case 3	'地区/業態計
			xSql = xSql & "   AND M_店舗." & xstrChiku & "CD = WK_科目別実績." & xstrChiku & "CD"
		Case 4	'企業合計
	End Select
	xSql = xSql & "   AND M_大分類.科目CD = WK_科目別実績.科目CD"
	xSql = xSql & xstrJoinSql	'← 帳票表示企業名称取得用のJOIN
	xSql = xSql & " WHERE M_大分類.大分類CD Is Not Null"	'← 大分類マスタに存在しない分類は表示しない
	xSql = xSql & "   AND (   IsNull(WK_店舗別実績.仕入実績金額, 0) <> 0"	'←実績のない閉店店舗は表示しない
	xSql = xSql & "        OR CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "                THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "                ELSE '9999/99/99'"
	xSql = xSql & "            END >= '" & apstrReqKintenbi & "'"
	xSql = xSql & "       )"
	'ORDER BY句
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_店舗.企業CD"
	If vType <= 3 then
		xSql = xSql & "     , M_店舗." & xstrChiku & "CD"
	End If
	If vType <= 2 then
		xSql = xSql & "     , M_店舗.店舗CD"
	End If
	If vType <= 1 then
		xSql = xSql & "     , M_部門.部門CD"
	End If
	If apintReqKamoku <> 2 then
		xSql = xSql & "     , M_大分類.科目CD"
	End If
	'xSql = xSql & "     , M_大分類.大分類CD"
	xSql = xSql & "     , ｿｰﾄ用分類CD "
	'----------------------------------------------
	'　大分類別の実績金額取得処理を実行
	'----------------------------------------------
	'----------------------------------------------
	'　#temp 使用のため SQL発行処理を新系に変更
	'----------------------------------------------
	Dim objCommand
	Set objCommand = CreateObject("ADODB.Command")
	Set objCommand.activeconnection = objConn
	objCommand.CommandText = xSql
	objCommand.CommandType = 1	'CommandText をコマンド、またはストアドプロシージャ呼び出しの、文字列による定義として評価します。
	objCommand.Prepared = True
    
    'SQL発行
    Set objRS = objCommand.Execute
    
    If Err.Number <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp)objCommand.Execute後:" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
		apintErrCd = 99
		Exit Function
    End If
    
    Dim xMaxColIndex
    Dim xColIndex
   '配列にデータを格納
    xMaxColIndex = objRS.Fields.Count - 1  'フィールド列数-1 → 結果格納配列のMAX列INDEX
    xintTempCnt = 0
    If objRS.EOF Then
    	'検索データ無し
		afInsertWorkData = True
		Exit Function
    Else
    	'配列セット処理
	    Do Until objRS.EOF
	        Redim Preserve xarrTempTbl(xMaxColIndex, xintTempCnt)
	        For xColIndex = 0 to xMaxColIndex
	            xarrTempTbl(xColIndex, xintTempCnt) = objRS(xColIndex)
	        Next
	        xintTempCnt = xintTempCnt + 1
	        objRS.MoveNext
	    Loop
	End If
    
	'----------------------------------------------
	'　SQL発行処理を旧系に戻し
	'----------------------------------------------
    objRS.Close
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp)cfConnectDatabase:" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
		apintErrCd = 99
		Exit Function
	End If
	
	'----------------------------------------------
	'　取得した実績金額を元にINSERT文を作成し実行
	'    ⇒ 帳票は1行につき8つの大分類まで表示可能
	'       大分類8つごとにレコード1行を登録するSQLを発行する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO SVS_分類別仕入実績"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 地区CD"
	xSql = xSql & "     , 地区名"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名"
	xSql = xSql & "     , 店舗合計金額"
	xSql = xSql & "     , 科目合計金額"
	xSql = xSql & "     , 大分類CD1"
	xSql = xSql & "     , 大分類名1"
	xSql = xSql & "     , 仕入額1"
	xSql = xSql & "     , 大分類CD2"
	xSql = xSql & "     , 大分類名2"
	xSql = xSql & "     , 仕入額2"
	xSql = xSql & "     , 大分類CD3"
	xSql = xSql & "     , 大分類名3"
	xSql = xSql & "     , 仕入額3"
	xSql = xSql & "     , 大分類CD4"
	xSql = xSql & "     , 大分類名4"
	xSql = xSql & "     , 仕入額4"
	xSql = xSql & "     , 大分類CD5"
	xSql = xSql & "     , 大分類名5"
	xSql = xSql & "     , 仕入額5"
	xSql = xSql & "     , 大分類CD6"
	xSql = xSql & "     , 大分類名6"
	xSql = xSql & "     , 仕入額6"
	xSql = xSql & "     , 大分類CD7"
	xSql = xSql & "     , 大分類名7"
	xSql = xSql & "     , 仕入額7"
	xSql = xSql & "     , 大分類CD8"
	xSql = xSql & "     , 大分類名8"
	xSql = xSql & "     , 仕入額8"
	xSql = xSql & " ) VALUES ( "
	xSql = xSql & "       '" & apstrSessionID & "'"				'SESSIONID
	xSql = xSql & "     , '" & apstrSysDate & "'"				'作成日時
	Do While xIdx < xintTempCnt
		ySql = ""
		ySql = ySql & "     ,  " & xarrTempTbl(0, xIdx)			'企業CD
		ySql = ySql & "     ,  " & xarrTempTbl(1, xIdx)			'企業CDL
		ySql = ySql & "     , '" & xarrTempTbl(2, xIdx) & "'"	'企業名称L
		ySql = ySql & "     , '" & xarrTempTbl(3, xIdx) & "'"	'企業名称R
		ySql = ySql & "     ,  " & xarrTempTbl(4, xIdx)			'地区CD
		ySql = ySql & "     , '" & xarrTempTbl(5, xIdx) & "'"	'地区名
		ySql = ySql & "     ,  " & xarrTempTbl(6, xIdx)			'店舗CD
		ySql = ySql & "     , '" & xarrTempTbl(7, xIdx) & "'"	'店舗名
		ySql = ySql & "     ,  " & xarrTempTbl(8, xIdx)			'部門CD
		ySql = ySql & "     , '" & xarrTempTbl(9, xIdx) & "'"	'部門名
		ySql = ySql & "     ,  " & xarrTempTbl(10, xIdx)		'科目CD
		ySql = ySql & "     , '" & xarrTempTbl(11, xIdx) & "'"	'科目名
		ySql = ySql & "     ,  " & xarrTempTbl(12, xIdx)		'店舗合計金額
		ySql = ySql & "     ,  " & xarrTempTbl(13, xIdx)		'科目合計金額
		'大分類別項目の設定
		For xJdx = 0 To 7
			If xJdx = 0 Then
				'最初の大分類の場合、データ出力
				ySql = ySql & ",  " & xarrTempTbl(14, xIdx)
				ySql = ySql & ", '" & xarrTempTbl(15, xIdx) & "'"
				ySql = ySql & ",  " & xarrTempTbl(16, xIdx)
				xIdx = xIdx + 1 '配列のインデックスを進める
			Else
				'2つ目以降の大分類の場合
				If xIdx >= xintTempCnt Then
					'全データ終了時、空データを出力する
					ySql = ySql & ", 0, '', 0"
				Else
					'データがまだ有る場合、キーブレイクしていなければデータを出力する
					If (CStr(xarrTempTbl(0, xIdx-1)) = CStr(xarrTempTbl(0, xIdx))) _
							And (CStr(xarrTempTbl(4, xIdx-1)) = CStr(xarrTempTbl(4, xIdx))) _
							And (CStr(xarrTempTbl(6, xIdx-1)) = CStr(xarrTempTbl(6, xIdx))) _
							And (CStr(xarrTempTbl(8, xIdx-1)) = CStr(xarrTempTbl(8, xIdx))) _
							And (CStr(xarrTempTbl(10, xIdx-1)) = CStr(xarrTempTbl(10, xIdx))) Then
						ySql = ySql & ",  " & xarrTempTbl(14, xIdx)
						ySql = ySql & ", '" & xarrTempTbl(15, xIdx) & "'"
						ySql = ySql & ",  " & xarrTempTbl(16, xIdx)
						xIdx = xIdx + 1 '配列のインデックスを進める
					Else
						ySql = ySql & ", 0, '', 0"
					End If
				End If
			End If
		Next
		ySql = ySql & ")"
		'SQL実行
		objConn.execute (xSql & ySql)
		If err <> 0 Then
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql & ySql, "Error","gsr070")
			Exit Function
		End If
	
	Loop
	
	'正常終了
	afInsertWorkData = True
	
End Function
%>


<%
Function afUpdData()
'************************************************************************
'*  関数名　　: Function afUpdData() 
'*  版数　　　: 001
'*  機能概要　: 期間、比率、構成比更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Ver 10.4.1 新規作成 by oisi
'************************************************************************
	Dim xSql
	Dim xIdx

    On Error Resume Next

    afUpdData = False
	
	xSql = ""
    xSql = xSql & "UPDATE SVS_分類別仕入実績"
    For xIdx = 1 To 8
		If xIdx = 1 Then
			xSql = xSql & " SET "
		Else
			xSql = xSql & " , "
		End If
		If apintReqKamoku = 0 Then
			xSql = xSql & " 比率" & xIdx & " = CASE WHEN 科目合計金額 = 0 THEN 0"
			xSql = xSql & "                         ELSE ROUND(仕入額" & xIdx & "/科目合計金額*100,1) END "
		Else
			xSql = xSql & " 比率" & xIdx & " = CASE WHEN 店舗合計金額 = 0 THEN 0"
			xSql = xSql & "                         ELSE ROUND(仕入額" & xIdx & "/店舗合計金額*100,1) END "
		End If
    Next
    xSql = xSql & ",構成比 ="
    xSql = xSql & "     CASE 店舗合計金額"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     ELSE ROUND(科目合計金額/店舗合計金額*100,1)"
    xSql = xSql & "     END"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afUpdData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
		Exit Function
	End If
	
	'正常終了
    afUpdData = True

End Function
%>


<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/17 Ver 9.2.17 新規作成 by 北原
'************************************************************************
	Dim xobjSvf
	Dim xSql
	
	afOpenRpt = False
	
	'ﾜｰｸ抽出SQL
	xSql = ""
	xSql = xSql & "SELECT * , Right('0000000'+Convert(Varchar,企業CD), 8) + Right('0000'+Convert(Varchar,地区CD), 5) AS 改ページキー"
	xSql = xSql & "  FROM SVS_分類別仕入実績 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "ORDER BY CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END, 地区CD, 店舗CD, 部門CD, 科目CD, 大分類CD1"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenRpt(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr070")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
    
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gsr070.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	If apintReqTani = 0 Then
		xobjSvf.AddItemAssign "出力単位名", "地区"
	Else
		xobjSvf.AddItemAssign "出力単位名", "業態"
	End If
	xobjSvf.AddItemAssign "期間表示" , Left(apstrReqDateFrom, 4) & "年" & Mid(apstrReqDateFrom, 6, 2) & "月" & Right(apstrReqDateFrom, 2) & "日(" & WeekDayName(WeekDay(apstrReqDateFrom), True) & ")～" _
									  & Left(apstrReqDateTo, 4) & "年" & Mid(apstrReqDateTo, 6, 2) & "月" & Right(apstrReqDateTo, 2) & "日(" & WeekDayName(WeekDay(apstrReqDateTo), True) & ")"
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
    
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<script language="javascript">
<!--
<%
	if apstrReqPop = 1 then
%>
		ajPrevOn_Pop();
<%
	ELSE
%>
		ajPrevOn();
<%
	End if
%>	 
	
//-->
</script>
<%
				
	'帳票表示HTMLの生成
	If bRunSuccess Then
		if apstrReqPop = 1 then
			Call SendActiveXHTML_PDF(true, "opener.parent.fraCommand.afPreview_Pop();")
		ELSE
			Call SendActiveXHTML_PDF(false, "parent.fraCommand.afPreview();")
		End if
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	'正常終了
	afOpenRpt = True
	
End Function
%>



<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/23 Ver 001 版数を001とする  by 田中
'*          　: 2009/02/19 Ver 9.2.19 イートアンド対応 by 北原
'************************************************************************
	Dim xMsg
	Dim xOnLoad
	
	'操作監視履歴(検索終了)
	If apintErrCd <> 90 Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDate)
		End If
	End If
	
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
	'エラー分別
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 90
			xMsg = "データベース接続エラー(管理者に問い合わせてください)"
		Case 99
			xMsg = "WKテーブルの作成に失敗しました"
	End Select
	
	if apstrReqPop = 1 then
		xOnLoad="ajPrevOn_Pop();"
	ELSE
		xOnLoad="ajPrevOn();"
	End if
 
%>
<body onload="<%=xOnLoad%>">
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><% = xMsg%><strong></font>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>

