<%@ Language=VBScript %>
<% Option Explicit %>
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
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/03/23 Ver 001 版数を001とする  by 田中
'*              : 2006/06/30 Ver 6.6.30 自社仕入先CDを選択できるように変更
'*              :                       WZ_操作監視履歴への出力追加 by T.Yoshimura
'*              : 2006/09/19 Ver 6.9.19 FC対応 金額表示区分追加 ActiveReport2.0化 by T.Yoshimura
'*              : 2009/03/02 Ver 9.3.2  閉店店舗非表示対応  by大庭
'*              : 2010/03/24 Ver 10.3.24  SVF帳票対応  by 樋野
'*              : 2012/12/20 Rev 12.12.20 帳票のポップアップ機能追加　by 渡邉
'*              : 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	'前画面入力値
	Dim apstrReqShiireDateFrom	'仕入日From
	Dim apstrReqShiireDateTo	'仕入日To
	Dim apintReqTani			'出力単位(0:地区 1:業態)
	Dim apintReqMeisai			'明細単位(0:店舗 1:部門 2:店舗/部門 3:無し)
	Dim apintReqChikuKei		'地区計(0:有 1:無し)
	Dim apintReqSouGokei		'合計(0:合計 1:総合計 2:企業/総合計 3:無)
	Dim apintReqHyoujiCd		'優先出力コード(0:仕入先コード 1:自社仕入先コード)
	Dim apintReqKingkuKbn		'金額表示区分(0:本部仕入金額 1:店舗仕入金額)
	Dim apstrReqSelKigyoCd		'選択企業CD(0:選択なし それ以外:選択企業CD)
	Dim apstrReqSelTenpoCd		'選択店舗CD(NOSELECT:選択なし それ以外:選択店舗CD)
	Dim apstrReqPop				'出力設定(0:通常 1:ポップアップ)
	'その他変数
	Dim apstrTenpoCdCsv			'処理対象店舗CDのCSV
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>仕入先別順位表　プレビュー</title>
</head>
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// ボタン有効化
function asEnableButtons()
{
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

function ajPrevOn()
{
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

function ajPrevOn_Pop()
{
	opener.parent.fraCommand.imgPreview.removeAttribute("disabled");
	opener.parent.fraCommand.imgPreview.src="../images/preview.gif";
}

-->
</script>
<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/23 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim xIdx
	Dim xTenpo
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'******* 進捗バー 初期化 *******
	Call csSetPGSTATUS_H()
	apcntStatus = 20
	
	
	'----------------------------------------------
	' システム値/前画面入力値取得
	'----------------------------------------------
	apstrSysDate           = cfSetDatetime()
	aplngLogonKigyoCd      = CLng(Trim(CStr(Session("WK_ComCD"))))
	apstrReqShiireDateFrom = Request("ShiireFrom_Year") & "/" & Request("ShiireFrom_Month") & "/" & Request("ShiireFrom_Day")
	apstrReqShiireDateTo   = Request("ShiireTo_Year") & "/" & Request("ShiireTo_Month") & "/" & Request("ShiireTo_Day")
	apintReqTani           = CInt(Trim(CStr(Request("hidTani"))))
	apintReqMeisai         = CInt(Trim(CStr(Request("hidMeisai"))))
	apintReqChikuKei       = CInt(Trim(CStr(Request("hidChiku"))))
	apintReqSouGokei       = CInt(Trim(CStr(Request("hidGokei"))))
	apintReqHyoujiCd       = CInt(Trim(CStr(Request("hidHyoujiCd"))))
	apintReqKingkuKbn      = CInt(Trim(CStr(Request("hidKingakuKbn"))))
	apstrReqSelKigyoCd     = Replace(CStr(Request("selKigyo")), " ", "")
	apstrReqSelTenpoCd     = Replace(CStr(Request("selTenpoList")), " ", "")
	apstrReqPop            = CInt(Trim(CStr(Request("hidPop"))))
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'----------------------------------------------
	' DB接続
	'----------------------------------------------
	If Not cfConnectDatabase() Then
		apintErrCd = 90
		Call asDisplayMsg()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	' 操作監視履歴(開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)

	
	'----------------------------------------------
	' 出力対象店舗CDのCSVを取得
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asDisplayMsg()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'----------------------------------------------
	' ワークテーブルに実績データ登録
	'----------------------------------------------
	If Not afCreateWkData() Then
		Call asDisplayMsg()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'----------------------------------------------
	' 帳票表示処理実行
	'----------------------------------------------
	If Not afOpenRpt() Then
		Call asDisplayMsg()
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
		If Not cfGetTenpoCSV(aplngLogonKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), apstrTenpoCdCsv, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(meisai.asp):店舗CSV取得ｴﾗｰ", "Error", "gsr080")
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
Function afCreateWkData
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : レポート発行用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/09/19 Ver 6.9.19 FC対応 金額表示区分追加 ActiveReport2.0化 by T.Yoshimura
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afCreateWkData = False
	
	
	'★ 集計の度合別に分けて、登録処理を個別に実行する ★
	
	
	'① 部門別データを登録
	If apintReqMeisai = 1 Or apintReqMeisai = 2 Then
		xSql = afGetInsertSql(1)
		objConn.EXECUTE xSql
		If err <> 0 Then
			apintErrCd = 99
			call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr080")
			Exit Function
		End If
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'② 店舗別データを登録
	If apintReqMeisai = 0 or apintReqMeisai = 2 Then
		xSql = afGetInsertSql(2)
		objConn.EXECUTE xSql
		If err <> 0 Then
			apintErrCd = 99
			call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr080")
			Exit Function
		End If
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'③ 地区/業態合計データを登録
	If apintReqChikuKei = 0 Then
		xSql = afGetInsertSql(3)
		objConn.EXECUTE xSql
		If err <> 0 Then
			apintErrCd = 99
			call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr080")
			Exit Function
		End If
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'④ 企業合計データを登録
	If apintReqSouGokei = 0 Or apintReqSouGokei = 2 Then
		xSql = afGetInsertSql(4)
		objConn.EXECUTE xSql
		If err <> 0 Then
			apintErrCd = 99
			call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr080")
			Exit Function
		End If
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'⑤ 総合計データを登録
	If apintReqSouGokei = 1 Or apintReqSouGokei = 2 Then
		xSql = afGetInsertSql(5)
		objConn.EXECUTE xSql
		If err <> 0 Then
			apintErrCd = 99
			call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr080")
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
Function afGetInsertSql(xType)
'************************************************************************
'*  関数名      : afGetInsertSql()
'*  機能概要    : SQLの取得
'*  引数        : xType : 1:部門別 2:店舗別 3:地区/業態合計 4:企業合計 5:総合計
'*  戻り値      : INSERT用SQL
'*	更新履歴	: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
	Dim xSql
	Dim xZeigaku
	Dim xKingakuKei
	Dim xZeigakuKei
	Dim xstrChiku
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
	
	'----------------------------------------------
	'　条件別の文字列を設定
	'----------------------------------------------
	If apintReqTani = 0 Then
		xstrChiku = "地区"
	Else
		xstrChiku = "業態"
	End If
	If apintReqKingkuKbn = 0 Then
		'本部金額使用
		xZeigaku = "S_仕入伝票HF.伝票外税消費税金額"
		xKingakuKei = "SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1*S_仕入伝票HF.伝票合計金額 ELSE S_仕入伝票HF.伝票合計金額 END)"
	Else
		'店舗金額使用
		xZeigaku = "S_仕入伝票HF.店舗伝票外税消費税金額"
		xKingakuKei = "SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1*S_仕入伝票HF.店舗伝票合計金額 ELSE S_仕入伝票HF.店舗伝票合計金額 END)"
	End If
	Select Case xType
		Case 1	'部門データ取得
			xZeigakuKei = "CASE WHEN M_企業仕入先.消費税計算区分<>1 THEN 0" _
					& " ELSE SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -" & xZeigaku & " ELSE " & xZeigaku & " END) END"
		Case 2,3	'店舗データ取得,合計用明細作成
			xZeigakuKei = "CASE WHEN M_企業仕入先.消費税計算区分=0 THEN 0" _
					& " ELSE SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -" & xZeigaku & " ELSE " & xZeigaku & " END) END"
		Case 4,5	'企業合計用明細作成,総合計用明細作成
			xZeigakuKei = "SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -" & xZeigaku & " ELSE " & xZeigaku & " END)"
	End Select
	
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'    ⇒ 実績ﾃﾞｰﾀ登録と同時に表示企業名も登録する
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, Session("wk_BrcCD"), Session("wk_ComType"), "S_仕入伝票HF", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R, xstrItemTenpoNM, False) Then
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afGetInsertSql(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gsr080")
		Exit Function
	End If
	
	
	'----------------------------------------------
	' INSERT文を生成
	'    ⇒ 引数値に応じて集計の度合いを変更する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO SVS_仕入先仕入高順位"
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
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , ASPIT仕入先CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 件数"
	xSql = xSql & "     , 合計金額"
	xSql = xSql & "     , 消費税金額"
	xSql = xSql & "     , 税込仕入金額"
	xSql = xSql & "     , 消費税計算区分"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	Select Case xType
		Case 1	'部門別
			xSql = xSql & "     , S_仕入伝票HF.企業CD"
			xSql = xSql & "     , " & xstrItemKigyoCD_L
			xSql = xSql & "     , " & xstrItemKigyoNM_L
			xSql = xSql & "     , " & xstrItemKigyoDisp_R
			xSql = xSql & "     , M_店舗." & xstrChiku & "CD"
			xSql = xSql & "     , M_" & xstrChiku & "." & xstrChiku & "名称"
			xSql = xSql & "     , S_仕入伝票HF.店舗CD"
			xSql = xSql & "     , " & xstrItemTenpoNM
			xSql = xSql & "     , S_仕入伝票HF.部門CD"
			xSql = xSql & "     , ISNULL(M_部門.部門名称,'')"
		Case 2	'店舗別
			xSql = xSql & "     , S_仕入伝票HF.企業CD"
			xSql = xSql & "     , " & xstrItemKigyoCD_L
			xSql = xSql & "     , " & xstrItemKigyoNM_L
			xSql = xSql & "     , " & xstrItemKigyoDisp_R
			xSql = xSql & "     , M_店舗." & xstrChiku & "CD"
			xSql = xSql & "     , M_" & xstrChiku & "." & xstrChiku & "名称"
			xSql = xSql & "     , S_仕入伝票HF.店舗CD"
			xSql = xSql & "     , " & xstrItemTenpoNM
			xSql = xSql & "     , 99999"	'部門CDに99999を登録
			xSql = xSql & "     , ''"
		Case 3	'合計用明細作成
			xSql = xSql & "     , S_仕入伝票HF.企業CD"
			xSql = xSql & "     , " & xstrItemKigyoCD_L
			xSql = xSql & "     , " & xstrItemKigyoNM_L
			xSql = xSql & "     , " & xstrItemKigyoDisp_R
			xSql = xSql & "     , M_店舗." & xstrChiku & "CD"
			xSql = xSql & "     , M_" & xstrChiku & "." & xstrChiku & "名称"
			xSql = xSql & "     , 99999"	'店舗CDに99999を登録
			xSql = xSql & "     , '" & xstrChiku & "合計'"
			xSql = xSql & "     , 99999"
			xSql = xSql & "     , ''"
		Case 4	'企業合計用明細作成
			If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then
				'通常機能の場合、企業合計だけど企業CDを"999999999"で登録
				xSql = xSql & "     , 999999999"
			Else
				xSql = xSql & "     , S_仕入伝票HF.企業CD"
			End If
			xSql = xSql & "     , " & xstrItemKigyoCD_L
			xSql = xSql & "     , " & xstrItemKigyoNM_L
			xSql = xSql & "     , " & xstrItemKigyoDisp_R
			xSql = xSql & "     , 99999"	'地区CDに99999を登録
			If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then
				'通常機能の場合、企業合計だけど"総合計"と表示
				xSql = xSql & "     , '総 合 計'"
				xSql = xSql & "     , 99999"
				xSql = xSql & "     , '総 合 計'"
			Else
				xSql = xSql & "     , '企業合計'"
				xSql = xSql & "     , 99999"
				xSql = xSql & "     , '企業合計'"
			End If
			xSql = xSql & "     , 99999"
			xSql = xSql & "     , ''"
		Case 5	'総合計用明細作成
			xSql = xSql & "     , 999999999"	'企業CDに999999999を登録
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , 99999"
			xSql = xSql & "     , '総 合 計'"
			xSql = xSql & "     , 99999"
			xSql = xSql & "     , '総 合 計'"
			xSql = xSql & "     , 99999"
			xSql = xSql & "     , ''"
	End Select
	If apintReqHyoujiCd = 0 Then
		xSql = xSql & "     , S_仕入伝票HF.仕入先CD"
	Else
		xSql = xSql & "     , CASE WHEN M_企業仕入先.自社仕入先CD = ''"
		xSql = xSql & "            THEN Convert(Varchar, S_仕入伝票HF.仕入先CD)"
		xSql = xSql & "            ELSE IsNull(M_企業仕入先.自社仕入先CD, Convert(Varchar, S_仕入伝票HF.仕入先CD))"
		xSql = xSql & "        END "
	End If
	xSql = xSql & "     , S_仕入伝票HF.仕入先CD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "     , COUNT(S_仕入伝票HF.仕入先CD) AS 件数"
	xSql = xSql & "     , " & xKingakuKei & " AS 合計金額"
	xSql = xSql & "     , " & xZeigakuKei & " AS 消費税金額"
	xSql = xSql & "     , " & xKingakuKei & " + " & xZeigakuKei & " AS 税込仕入金額"
	If xType = 5 Then
		xSql = xSql & "     , -1"
	Else
		xSql = xSql & "     , M_企業仕入先.消費税計算区分"
	End If
	'************** ↓FROM句↓ **************
	xSql = xSql & " FROM ("
	xSql = xSql & "       SELECT S_仕入伝票HF.*"
	xSql = xSql & "         FROM S_仕入伝票HF WITH(NOLOCK) "
	xSql = xSql & "        WHERE S_仕入伝票HF.精算仕入日 BETWEEN '" & apstrReqShiireDateFrom & "' AND '" & apstrReqShiireDateTo & "'"
	If apstrReqSelKigyoCd <> "0" Then
		xSql = xSql & "          AND S_仕入伝票HF.企業CD = " & apstrReqSelKigyoCd
	End If
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then
		xSql = xSql & "          AND S_仕入伝票HF.店舗CD IN (" & apstrTenpoCdCsv & ")"
	Else
		xSql = xSql & "          AND Right('0000000' + Convert(Varchar, S_仕入伝票HF.企業CD), 8)"
		xSql = xSql & "              + Right('000'   + Convert(Varchar, S_仕入伝票HF.店舗CD), 4) IN (" & apstrTenpoCdCsv & ")"
	End If
	xSql = xSql & "       ) S_仕入伝票HF "
	xSql = xSql & xstrJoinSql	'← 帳票表示企業名称取得用のJOIN
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_部門"
	xSql = xSql & "    ON M_部門.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = S_仕入伝票HF.店舗CD"
	xSql = xSql & "   AND M_部門.部門CD = S_仕入伝票HF.部門CD"
	If xType <> 4 And xType <> 5 Then
		xSql = xSql & " INNER JOIN M_" & xstrChiku & " ON M_" & xstrChiku & ".企業CD = M_店舗.企業CD AND M_" & xstrChiku & "." & xstrChiku & "CD = M_店舗." & xstrChiku & "CD"
	End If
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_企業仕入先.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = S_仕入伝票HF.仕入先CD"
	'************** ↓WHERE句↓ **************
	Select Case xType
		Case 1		'部門別
			xSql = xSql & " WHERE ((M_企業仕入先.消費税計算区分=1 AND S_仕入伝票HF.伝票区分=2) OR S_仕入伝票HF.伝票区分<>2)"
		Case 2,3	'店舗別, 地区/業態合計
			xSql = xSql & " WHERE ((M_企業仕入先.消費税計算区分<>0 AND S_仕入伝票HF.伝票区分=2) OR S_仕入伝票HF.伝票区分<>2)"
	End Select
	'************** ↓GROUP BY句↓ **************
	xSql = xSql & " GROUP BY "
	xSql = xSql & "  S_仕入伝票HF.仕入先CD"
	xSql = xSql & ", M_企業仕入先.仕入先略称"
	If apintReqHyoujiCd = 1 Then
		xSql = xSql & ", M_企業仕入先.自社仕入先CD"
	End If
	If xType <= 4 Then
		xSql = xSql & ", S_仕入伝票HF.企業CD"
		If xstrItemKigyoCD_L <> "NULL" Then
			xSql = xSql & ", " & xstrItemKigyoCD_L
		End If
		If xstrItemKigyoNM_L <> "NULL" Then
			xSql = xSql & ", " & xstrItemKigyoNM_L
		End If
		If xstrItemKigyoDisp_R <> "NULL" Then
			xSql = xSql & ", " & xstrItemKigyoDisp_R
		End If
		xSql = xSql & ", M_企業仕入先.消費税計算区分"
	End If
	If xType <= 3 Then
		xSql = xSql & ", M_店舗." & xstrChiku &"CD"
		xSql = xSql & ", M_" & xstrChiku &"." & xstrChiku & "名称"
	End If
	If xType <= 2 Then
		xSql = xSql & ", S_仕入伝票HF.店舗CD"
		If xstrItemTenpoNM <> "NULL" Then
			xSql = xSql & ", " & xstrItemTenpoNM
		End IF
	End If
	If xType <= 1 Then
		xSql = xSql & ", S_仕入伝票HF.部門CD"
		xSql = xSql & ", M_部門.部門名称"
	End If
	
	
	'生成SQLを返却
	afGetInsertSql = xSql
End Function
%>


<%
Function afOpenRpt()
'************************************************************************
'*  関数名      : Function afOpenRpt()
'*  版数        : 001
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2001/03/23 Ver 001 版数を001とする  by 田中
'*              : 2006/06/30 Ver 6.6.30 自社仕入先CDを選択できるように変更
'*                                      WZ_操作監視履歴への出力追加 by T.Yoshimura
'*              : 2006/09/19 Ver 6.9.19 FC対応 金額表示区分追加 ActiveReport2.0化 by T.Yoshimura
'*              : 2010/03/24 Ver 10.3.24 SVF帳票対応 by 樋野
'*　　			: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
	Dim xSql
	Dim xobjSvf
	
	afOpenRpt = False
	
	xSql = ""
	xSql = xSql & "SELECT *, RIGHT('00000000' + CONVERT(Varchar,企業CD), 9) + RIGHT('00000' + CONVERT(Varchar,地区CD), 5) AS 改ページキー"
	xSql = xSql & "  FROM SVS_仕入先仕入高順位 WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END, 地区CD, 店舗CD, 部門CD, 合計金額 DESC, 税込仕入金額 DESC"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr080")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gsr080.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	If apintReqTani = 0 Then
		xobjSvf.AddItemAssign "出力単位名" , "地区名"
	Else
		xobjSvf.AddItemAssign "出力単位名" , "業態名"
	End If
	xobjSvf.AddItemAssign "期間表示" , Left(apstrReqShiireDateFrom, 4) & "年" & Mid(apstrReqShiireDateFrom, 6, 2) & "月" & Right(apstrReqShiireDateFrom, 2) & "日(" & WeekDayName(WeekDay(apstrReqShiireDateFrom), True) & ")～" _
									  & Left(apstrReqShiireDateTo, 4) & "年" & Mid(apstrReqShiireDateTo, 6, 2) & "月" & Right(apstrReqShiireDateTo, 2) & "日(" & WeekDayName(WeekDay(apstrReqShiireDateTo), True) & ")"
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
			Call SendActiveXHTML_PDF(True, "opener.parent.fraCommand.afPreview_Pop(1);")
		ELSE
			Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(1);")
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
Sub asDisplayMsg()
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/19 Ver 6.9.19 FC対応 金額表示区分追加 ActiveReport2.0化 by T.Yoshimura
'************************************************************************
	Dim xMsg

	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 90
			xMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
		Case 99
			xMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	End Select
%>
<%if apstrReqPop <> 1 then %>
<body onload="asEnableButtons();">
<%End if  %>
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP ALIGN="center">
		<font color="red"><strong><%=xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

