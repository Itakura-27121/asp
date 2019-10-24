<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = True
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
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
'*  ファイル名  : crw.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2004/09/03 Ver 001 版数を001とする  by toho大森
'*              : 2008/08/22 Ver 002 棚卸単位変換対応、rpx対応、FC統合(ggf270→ggf210) by 大庭
'*              : 2009/03/13 Ver 003 複数棚卸単位対応 by 大庭
'*              : 2009/05/27 Ver 004 分類別棚卸対応 by 田中
'*              : 2010/02/25 Ver 005 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能追加、企業計出力区分の追加 by 鈴木
'*              : 2010/10/06 Ver 006 同一店舗で複数単位の棚卸を行った際に企業出力の棚卸金額が異常値になるバグを修正 by 鈴木
'*              : Rev 12.4.2 複数発注分類で同一食材を同数棚卸した場合に棚卸数量が異常値となるバグ修正 by 鈴木
'*              : Rev 12.4.20 在庫基本マスタの分類別棚卸区分が実施しない かつ 複数発注分類に属する食材が存在する場合に "コード順"、"企業単位"出力の棚卸数量が異常値となるバグ修正 by 鈴木
'*            : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
	'■変数宣言
	Dim apstrLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim apstrLogonTenpoCd		'ﾛｸﾞｵﾝ店舗CD
	Dim apstrLogonKigyoKbn		'ﾛｸﾞｵﾝ企業区分
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	'前画面入力値
	Dim apintReqKensakuJyouken	'検索条件(0:コード順、1:分類順)
	Dim apstrReqTanaDate        '棚卸日(9999/99/99)
	Dim apintReqKbnSuryo		'数量表示区分(0:ゼロ表示あり、1:ゼロ表示無し)
	Dim apintReqKbnSyuturyoku	'出力区分(0:発注分類単位、1:集計値、2:集計値(分類別棚卸を実施しない))
	Dim apintReqJyokenSyutu		'出力条件(0:企業単位、1:店舗単位)
	Dim apintReqJyokenTani		'出力単位(0:発注分類単位、1:入力分全件)
	Dim apstrReqSelKigyoCd		'選択企業CD(選択無し時:0)
	Dim apstrReqSelTenpoCd		'選択店舗CD(選択無し時:NOSELECT)
    Dim apstrReqSelBumonCd		'選択部門CD(選択無し時:NOSELECT)
    Dim apstrReqSelBunruiCd_D	'選択食材大分類CD(選択無し時:NOSELECT)
    Dim apstrReqSelBunruiCd_T	'選択食材中分類CD(選択無し時:NOSELECT)
	Dim apstrReqSelHatyuCdCSV_T	'選択発注分類CDのCSV(店舗発注分類)
    Dim apstrReqSelHatyuCdCSV_G	'選択発注分類CDのCSV(業態発注分類)
    Dim apblnReqFlgHatyuNoReg   '発注分類登録無し選択ﾌﾗｸﾞ
    Dim apblnReqFlgHatyuNoSel   '発注分類登録選択無し無し選択ﾌﾗｸﾞ
    '企業ループ内変数
    Dim aplngLoopKigyoCd		'処理企業CD
    Dim apstrLoopKessanbi		'決算日
    Dim apintLoopGetsudoFlg		'月度フラグ
    Dim apintLoopTankaKeisanKbn	'単価計算区分
    Dim apstrLoopZaikoShimeYM	'在庫締年月
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//2重クリック防止
function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

-->
</script>
</head>

<%	
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xKigyoData()	'処理対象企業
	Dim xIdx			'ｲﾝﾃﾞｯｸｽ

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	Call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'セッション値の取得
	apstrLogonKigyoCd	= Trim(CStr(Session("wk_ComCD")))
	apstrLogonTenpoCd	= Trim(CStr(Session("wk_BrcCD")))
	apstrLogonKigyoKbn	= Trim(CStr(Session("wk_ComType")))
	apstrSysDate		= cfSetDatetime()
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続エラー(" & err.Description & ")", "Error", "ggr210")
		Call asErrorHTML(99)
		Exit Sub
	End If
    
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'前画面入力値の取得
	If Not afGetRequestValues() Then
		Call asErrorHTML(99)
		Exit Sub
	End If
		
	'企業情報取得
	If Not afGetKigyo(xKigyoData) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆
	
	'▽▽▽ 企業毎ループ処理 - ここから ▽▽▽
	For xIdx = 0 To UBound(xKigyoData, 2)
		
		'企業毎変数に値を設定
		aplngLoopKigyoCd		= xKigyoData(0,xIdx)					'企業CD
		apstrLoopKessanbi       = Right("00" & xKigyoData(2,xIdx),2)	'決算日
		apintLoopGetsudoFlg     = xKigyoData(3,xIdx)					'月度ﾌﾗｸﾞ
        apintLoopTankaKeisanKbn = xKigyoData(4,xIdx)					'単価計算区分
        apstrLoopZaikoShimeYM	= xKigyoData(5,xIdx)					'締年月

		'WKファイル作成
		If Not afMkWkData() Then
			Call cfCloseDatabase
			Exit Sub
		End If
		
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

	Next
	'△△△ 企業毎ループ処理 - ここまで △△△
	
	'企業単位出力の場合、集計処理を行う
	If Not afInsertKigyoSummary() Then
		Exit Sub
	End If
	
	'合計用金額をUPDATE
	If Not afUpdateGokei() Then
		Exit Sub
	End If

    '帳票作成
    Call afOpenRpt
	
	'DB切断
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetRequestValues()
'************************************************************************
'*  関数名		: Function afGetRequestValues() 
'*  版数		: 001
'*  機能概要	: パラメータ情報の取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/09/03 Ver 001 版数を001とする  by toho大森
'*				: 2010/02/25 Ver 005 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能追加、企業計出力区分の追加 by 鈴木
'*              : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
    Dim xIdx
    Dim xstrTana_Y
    Dim xstrTana_M
    Dim xstrTana_D
    Dim xstrHattyuBunrui
    Dim xarrHattyuBunrui
    
    afGetRequestValues = False
    
	'選択企業CD
	apstrReqSelKigyoCd		= Replace(CStr(Request("selkigyo"))," ","")
	'選択店舗CD
	apstrReqSelTenpoCd		= Replace(CStr(Request("selTenpo"))," ","")
	If (InStr(apstrReqSelTenpoCd, "NOSELECT") <> 0) Or (apstrReqSelTenpoCd = "") Then
		'店舗選択無しの場合、全店舗分のCSV文字列を取得する
		If Not cfGetTenpoCSV(apstrLogonKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), apstrReqSelTenpoCd, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "ggr210")
			Exit Function
		End If
	Else
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		apstrReqSelTenpoCd = "'" & Replace(apstrReqSelTenpoCd, ",", "','") & "'"
	End If
	'選択部門CD
	apstrReqSelBumonCd		= Trim(CStr(Request("selBumon")))
	If apstrReqSelBumonCd = "" Then
		apstrReqSelBumonCd = "NOSELECT"
	End If
	'選択大分類CD
    apstrReqSelBunruiCd_D	= Trim(CStr(Request("selDaiBunrui")))
    If apstrReqSelBunruiCd_D = "" Then
		apstrReqSelBunruiCd_D = "NOSELECT"
	End If
    '選択中分類CD
    apstrReqSelBunruiCd_T	= Trim(CStr(Request("selTyuuBunrui")))
    If apstrReqSelBunruiCd_T = "" Then
		apstrReqSelBunruiCd_T = "NOSELECT"
	End If
    '検索条件
    apintReqKensakuJyouken  = CInt(Trim(CStr(Request("hidKensakuJyouken"))))
    '数量表示区分
    apintReqKbnSuryo		= CInt(Trim(CStr(Request("hidSuryoKbn"))))
    '出力区分	
    apintReqKbnSyuturyoku	= Cint(Trim(CStr(Request("hidSyuturyokuKbn"))))
    '出力条件
    apintReqJyokenSyutu		= CInt(Trim(CStr(Request("hidSyuturyokuJyoken"))))
    '出力単位
    If Trim(CStr(Request("radSyuturyokuTani"))) = "" Then
        apintReqJyokenTani  = 0
    Else
        apintReqJyokenTani	= CInt(Trim(CStr(Request("hidSyuturyokuTani"))))
    End If
    '棚卸日
    xstrTana_Y				= Trim(CStr(Request("selYear")))
    xstrTana_M				= Trim(CStr(Request("selMonth")))
    xstrTana_D				= Trim(CStr(Request("selDay")))
    apstrReqTanaDate		= xstrTana_Y & "/" & xstrTana_M & "/" & xstrTana_D
    '発注分類コード
    xstrHattyuBunrui		= Trim(CStr(Request("selHattyuuBunrui")))
	apstrReqSelHatyuCdCSV_T = ""
    apstrReqSelHatyuCdCSV_G = ""
    apblnReqFlgHatyuNoReg = False
    apblnReqFlgHatyuNoSel = False
    If InStr(xstrHattyuBunrui, "NOSELECT") = 0 And (xstrHattyuBunrui <> "") Then
		'選択無し以外の場合、選択発注分類CDを店舗と業態に分類する
		xarrHattyuBunrui = Split(Trim(CStr(xstrHattyuBunrui)), ",", -1, 1)
		For xIdx = 0 To UBound(xarrHattyuBunrui)
		    If Trim(xarrHattyuBunrui(xIdx)) = "0" Then
				'「発注分類選択なし」を選んでいる場合
		        apblnReqFlgHatyuNoReg = True
		    Else
		        If Instr(xarrHattyuBunrui(xIdx), "G") <> 0 Then
					'業態発注分類
					If apstrReqSelHatyuCdCSV_G <> "" Then
						apstrReqSelHatyuCdCSV_G = apstrReqSelHatyuCdCSV_G & ","
					End If
					apstrReqSelHatyuCdCSV_G = apstrReqSelHatyuCdCSV_G & Replace(Trim(CStr(xarrHattyuBunrui(xIdx))),"G","")
		        Else
					'店舗発注分類
					If apstrReqSelHatyuCdCSV_T <> "" Then
						apstrReqSelHatyuCdCSV_T = apstrReqSelHatyuCdCSV_T & ","
					End If
					apstrReqSelHatyuCdCSV_T = apstrReqSelHatyuCdCSV_T & Trim(CStr(xarrHattyuBunrui(xIdx)))
		        End If
		    End If
		Next
	Else
		apblnReqFlgHatyuNoSel = True
    End If
    
    afGetRequestValues = True
End Function
%>

<%
Function afGetKigyo(xpArray())
'************************************************************************
'*  関数名　　: Function afGetKigyo(xpArray) 
'*  版数　　　: 001
'*  機能概要　: 企業情報取得
'*  引数　　　: xpArray()
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt

	afGetKigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "     , 単価計算区分"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & "    ON M_企業.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"
			'通常機能の場合
			xSql = xSql & "   AND M_店舗.企業CD = " & apstrReqSelKigyoCd
			xSql = xSql & "   AND M_店舗.店舗CD IN (" & apstrReqSelTenpoCd & ")"
		Case "1", "2"
			'ｼﾞｰｻﾞｰ機能の場合
			If apstrReqSelKigyoCd <> "0" Then
				xSql = xSql & "   AND M_企業.企業CD IN (" & apstrReqSelKigyoCd & ")"
			End If
			xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_企業.企業CD), 8)"
			xSql = xSql & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrReqSelTenpoCd & ")"
		Case "3"
			'SVR機能の場合
			xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_企業.企業CD), 8)"
			xSql = xSql & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrReqSelTenpoCd & ")"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xpArray, False)
		Case SQL_NG
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggr210")
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
	End Select
	
	afGetKigyo = True
End Function
%>

<%
Function afMkWkData()
'************************************************************************
'*  関数名　　: Function afMkWkData() 
'*  版数　　　: 003
'*  機能概要　: WKファイル作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'*			  : 2008/08/22 Ver 002 棚卸単位変換対応 by 大庭
'*			  : 2009/03/13 Ver 003 複数棚卸単位対応・発注分類の優先順位をソート順に追加 by 大庭
'************************************************************************
	Dim xSql
    Dim xstrTanka          '単価区分
    Dim xblnWork           'ワーク
    Dim xstrGetsudo        '月度
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
On Error Resume Next
	
	afMkWkData = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonKigyoKbn, "G_棚卸F", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afMkWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","ggr210")
		Exit Function
	End If
	
	'月度を取得
    Call csGetGetudo(apstrReqTanaDate,apstrLoopKessanbi,apintLoopGetsudoFlg,xstrGetsudo)

    '抽出単価の選択
    If apintLoopTankaKeisanKbn = "0" Then
        xstrTanka = "当月末最終仕入単価"
    Else
        xstrTanka = "当月末月別総平均単価"
    End If

    'SQL生成
    xSql = ""
    xSql = xSql & "INSERT INTO SVG_棚卸一覧表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , 棚卸実施日"
	xSql = xSql & "     , 発注分類CD"
	xSql = xSql & "     , 発注分類名称"
	xSql = xSql & "     , 優先順位"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "     , 中分類CD"
	xSql = xSql & "     , 中分類名称"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 棚卸数"
	xSql = xSql & "     , 棚卸金額"
	xSql = xSql & "     , 棚卸単価"
	xSql = xSql & "     , 単位CD"
	xSql = xSql & "     , 単位名称"
	xSql = xSql & "     , 変換倍率 ) "
	'              **************↓ SELECT句 ↓**************
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     ,  " & aplngLoopKigyoCd
	xSql = xSql & "     , IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     ,  " & xstrItemKigyoNM_L
	xSql = xSql & "     , G_棚卸F.店舗CD"
	xSql = xSql & "     ,  " & xstrItemTenpoNM
	xSql = xSql & "     ,  " & xstrItemKigyoDisp_R
	xSql = xSql & "     , G_棚卸F.部門CD"
	xSql = xSql & "     , CASE WHEN G_棚卸F.部門CD = 0"
	xSql = xSql & "            THEN '未設定'"
	xSql = xSql & "            ELSE M_部門.部門名称"
	xSql = xSql & "        END AS 部門名称"
	xSql = xSql & "     , '" & Left(apstrReqTanaDate, 4) & "年" & Mid(apstrReqTanaDate, 6, 2) & "月" & Right(apstrReqTanaDate, 2) & "日('"
	xSql = xSql & "        + CASE " & WeekDay(apstrReqTanaDate)
	xSql = xSql & "               WHEN 1 THEN '日'"
	xSql = xSql & "               WHEN 2 THEN '月'"
	xSql = xSql & "               WHEN 3 THEN '火'"
	xSql = xSql & "               WHEN 4 THEN '水'"
	xSql = xSql & "               WHEN 5 THEN '木'"
	xSql = xSql & "               WHEN 6 THEN '金'"
	xSql = xSql & "               ELSE '土'"
	xSql = xSql & "           END + ')' AS 棚卸実施日"
	If apintReqKbnSyuturyoku = 0 Then
		'★ 分類単位の場合 ★
		If apintReqKensakuJyouken = 0 Then
			'検索条件がコード順の場合
	        xSql = xSql & "     , CASE WHEN VM_発注分類.発注分類CD IS NULL "
	        xSql = xSql & "            THEN 99999"	'←未設定データを最後にする為、MAX桁越えの5桁ALL9とする
	        xSql = xSql & "            ELSE CASE WHEN VM_発注分類.登録区分=0 "
	        xSql = xSql & "                      THEN VM_発注分類.発注分類CD "
	        xSql = xSql & "                      ELSE CONVERT(Numeric,'1' + Right('000' +CONVERT(Varchar,VM_発注分類.発注分類CD),4))"
	        xSql = xSql & "                  END "
	        xSql = xSql & "        END AS 発注分類CD"
	        xSql = xSql & "     , ISNULL(VM_発注分類.発注分類名称,'未設定') AS 発注分類名称 "
	        xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999)"
	        xSql = xSql & "     , NULL AS 大分類CD"
	        xSql = xSql & "     , NULL AS 大分類名称"
	        xSql = xSql & "     , NULL AS 中分類CD"
	        xSql = xSql & "     , NULL AS 中分類名称"
	    Else
			'検索条件が分類順の場合
	        xSql = xSql & "     ,CASE WHEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL "
	        xSql = xSql & "           THEN 99999 "
	        xSql = xSql & "           ELSE CASE WHEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=0 "
	        xSql = xSql & "                     THEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	        xSql = xSql & "                     ELSE CONVERT(Numeric,'1' + Right('000' +CONVERT(Varchar,VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4))"
	        xSql = xSql & "                 END "
	        xSql = xSql & "       END AS 発注分類CD "
	        xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称,'未設定') AS 発注分類名称 "
	        xSql = xSql & "     , NULL AS 優先順位"
	        xSql = xSql & "     , VM_企業店舗食材.大分類CD"
	        xSql = xSql & "     , ISNULL(M_大分類.大分類名称,'未設定') AS 大分類名称"
	        xSql = xSql & "     , VM_企業店舗食材.中分類CD"
	        xSql = xSql & "     , ISNULL(M_中分類.中分類名称,'未設定') AS 中分類名称"
	    End If
	    xSql = xSql & "     , G_棚卸F.企業食材CD"
	    xSql = xSql & "     , VM_企業店舗食材.企業食材名称"
	    xSql = xSql & "     , CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrReqTanaDate & "' AND VM_企業店舗食材.仕入先CD Is Not Null OR VM_企業店舗食材.新仕入先CD Is Null"
	    xSql = xSql & "            THEN VM_企業店舗食材.規格"
	    xSql = xSql & "            ELSE VM_企業店舗食材.新規格"
	    xSql = xSql & "        END AS 規格"
	    xSql = xSql & "     , G_中間棚卸F.棚卸数"
	    If apstrLoopZaikoShimeYM >= xstrGetsudo Then
			xSql = xSql & "     , ISNULL(G_在庫履歴F." & xstrTanka & ",G_棚卸F.棚卸単価) "
			xSql = xSql & "         * (SELECT SUM(G_中間分類棚卸F.棚卸数 / ISNULL(G_中間分類棚卸F.変換倍率,1))"
			xSql = xSql & "              FROM G_中間分類棚卸F"
			xSql = xSql & "             WHERE G_中間分類棚卸F.年月日     = '" & apstrReqTanaDate & "' "  
			xSql = xSql & "               AND G_中間分類棚卸F.企業CD     = G_中間棚卸F.企業CD"
			xSql = xSql & "               AND G_中間分類棚卸F.店舗CD     = G_中間棚卸F.店舗CD"
			xSql = xSql & "               AND G_中間分類棚卸F.部門CD     = G_中間棚卸F.部門CD"
			xSql = xSql & "               AND G_中間分類棚卸F.企業食材CD = G_中間棚卸F.企業食材CD"
			xSql = xSql & "               AND G_中間分類棚卸F.発注分類CD = G_中間棚卸F.発注分類CD"
			xSql = xSql & "               AND G_中間分類棚卸F.登録区分   = G_中間棚卸F.登録区分"
			xSql = xSql & "           ) AS 棚卸金額"
	        xSql = xSql & "     , (ISNULL(G_在庫履歴F." & xstrTanka & ",G_棚卸F.棚卸単価) / IsNull(G_中間棚卸F.変換倍率,1)) AS 棚卸単価"
	    Else
			xSql = xSql & "     , (SELECT SUM(G_中間分類棚卸F.棚卸金額)"
			xSql = xSql & "          FROM G_中間分類棚卸F"
			xSql = xSql & "        WHERE G_中間分類棚卸F.年月日     = '" & apstrReqTanaDate & "' "  
			xSql = xSql & "          AND G_中間分類棚卸F.企業CD     = G_中間棚卸F.企業CD"
			xSql = xSql & "          AND G_中間分類棚卸F.店舗CD     = G_中間棚卸F.店舗CD"
			xSql = xSql & "          AND G_中間分類棚卸F.部門CD     = G_中間棚卸F.部門CD"
			xSql = xSql & "          AND G_中間分類棚卸F.企業食材CD = G_中間棚卸F.企業食材CD"
			xSql = xSql & "          AND G_中間分類棚卸F.発注分類CD = G_中間棚卸F.発注分類CD"
			xSql = xSql & "          AND G_中間分類棚卸F.登録区分   = G_中間棚卸F.登録区分"
			xSql = xSql & "       )  AS 棚卸金額"
			xSql = xSql & "     , ISNULL(G_中間棚卸F.棚卸単価, G_棚卸F.棚卸単価)"
	    End If
	Else
		'★ 集計値の場合 ★
		If apintReqKensakuJyouken = 0 Then
			'検索条件がコード順の場合
			If apintReqJyokenTani = 0 Then 
			    '出力単位条件が発注分類単位の場合
	            xSql = xSql & "     , CASE WHEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL "
	            xSql = xSql & "            THEN 99999 "	'←未設定データを最後にする為、MAX桁越えの5桁ALL9とする
	            xSql = xSql & "            ELSE CASE WHEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0"
	            xSql = xSql & "                      THEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	            xSql = xSql & "                      ELSE CONVERT(Numeric,'1' + Right('000' +CONVERT(varchar,VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4))"
	            xSql = xSql & "                  END"
	            xSql = xSql & "        END AS 発注分類CD "
	            xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称,'未設定') AS 発注分類名称"
	            xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999)"
	        Else
			    '出力単位条件が入力分全件の場合
	            xSql = xSql & "     , 99999 as 発注分類CD"
	            xSql = xSql & "     , NULL"
	            xSql = xSql & "     , NULL"
	        End If
	        xSql = xSql & "     , NULL"
	        xSql = xSql & "     , NULL"
	        xSql = xSql & "     , NULL"
	        xSql = xSql & "     , NULL"
	    Else
			'検索条件が分類順の場合
	        xSql = xSql & "     , 99999 as 発注分類CD"
	        xSql = xSql & "     , NULL"
	        xSql = xSql & "     , NULL"
	        xSql = xSql & "     , VM_企業店舗食材.大分類CD"
	        xSql = xSql & "     , ISNULL(M_大分類.大分類名称,'未設定') as 大分類名称"
	        xSql = xSql & "     , VM_企業店舗食材.中分類CD"
	        xSql = xSql & "     , ISNULL(M_中分類.中分類名称,'未設定') as 中分類名称"
	    End If
	    xSql = xSql & "     , G_棚卸F.企業食材CD"
	    xSql = xSql & "     , VM_企業店舗食材.企業食材名称"
	    xSql = xSql & "     , 規格 = CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrReqTanaDate & "' AND VM_企業店舗食材.仕入先CD Is Not Null OR VM_企業店舗食材.新仕入先CD Is Null"
	    xSql = xSql & "                   THEN VM_企業店舗食材.規格"
	    xSql = xSql & "                   ELSE VM_企業店舗食材.新規格"
	    xSql = xSql & "               END "
	    xSql = xSql & "     , ISNULL(G_中間棚卸F.棚卸数, G_棚卸F.棚卸数) AS 棚卸数"
	    If apstrLoopZaikoShimeYM >= xstrGetsudo Then
			xSql = xSql & "     , G_棚卸F.棚卸数 * ISNULL(G_在庫履歴F." & xstrTanka & ",G_棚卸F.棚卸単価) AS 棚卸金額"
			xSql = xSql & "     , (ISNULL(G_在庫履歴F." & xstrTanka & ", G_棚卸F.棚卸単価) / isNull(G_中間棚卸F.変換倍率,1)) AS 棚卸単価"
	    Else
			xSql = xSql & "     , G_棚卸F.棚卸金額"
			xSql = xSql & "     , ISNULL(G_中間棚卸F.棚卸単価, G_棚卸F.棚卸単価) AS 棚卸単価"
	    End If
	    
    End If
    xSql = xSql & "     , ISNULL(G_中間棚卸F.単位CD, M_単位.単位CD) AS 単位CD"
	xSql = xSql & "     , ISNULL(G_中間棚卸F.単位名称, M_単位.単位名称) AS 単位名称"
	xSql = xSql & "     , ISNULL(G_中間棚卸F.変換倍率, 1) AS 変換倍率"
    '              **************↓ FROM句 ↓**************
    xSql = xSql & "  FROM G_棚卸F"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM VM_企業店舗食材"
	xSql = xSql & "         WHERE VM_企業店舗食材.企業CD = " & aplngLoopKigyoCd
	Select Case Right(Session("PROCID"), 1)
		Case "0"
			xSql = xSql & "           AND VM_企業店舗食材.企業CD = " & apstrReqSelKigyoCd
			xSql = xSql & "           AND VM_企業店舗食材.店舗CD IN (" & apstrReqSelTenpoCd & ")"
		Case Else
			xSql = xSql & "           AND Right('00000000' + Convert(Varchar, VM_企業店舗食材.企業CD), 8)"
			xSql = xSql & "               + Right('0000' + Convert(Varchar, VM_企業店舗食材.店舗CD), 4) IN (" & apstrReqSelTenpoCd & ")"
	End Select
	xSql = xSql & "       ) AS VM_企業店舗食材"
	xSql = xSql & "    ON G_棚卸F.企業CD = VM_企業店舗食材.企業CD"
	xSql = xSql & "   AND G_棚卸F.店舗CD = VM_企業店舗食材.店舗CD"
	xSql = xSql & "   AND G_棚卸F.企業食材CD = VM_企業店舗食材.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_部門"
	xSql = xSql & "    ON G_棚卸F.企業CD = M_部門.企業CD"
	xSql = xSql & "   AND G_棚卸F.店舗CD = M_部門.店舗CD"
	xSql = xSql & "   AND G_棚卸F.部門CD = M_部門.部門CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_中分類"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_中分類.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD"
	xSql = xSql & "   AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_大分類"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位"
	xSql = xSql & "    ON CASE WHEN 半製品区分 = 1 OR 配送部門CD <> 0"
	xSql = xSql & "            THEN 本部在庫単位"
	xSql = xSql & "            ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrReqTanaDate & "'  AND VM_企業店舗食材.仕入先CD Is Not Null OR VM_企業店舗食材.新仕入先CD Is Null"
	xSql = xSql & "                      THEN VM_企業店舗食材.単価単位"
	xSql = xSql & "                      ELSE VM_企業店舗食材.新単価単位"
	xSql = xSql & "                  END "
	xSql = xSql & "        END = M_単位.単位CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 部門CD"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "             , " & xstrTanka
	xSql = xSql & "          FROM G_在庫履歴F"
	xSql = xSql & "         WHERE 年月 = '" & xstrGetsudo & "'"
	xSql = xSql & "       ) AS G_在庫履歴F"
	xSql = xSql & "    ON G_棚卸F.企業CD = G_在庫履歴F.企業CD"
	xSql = xSql & "   AND G_棚卸F.店舗CD = G_在庫履歴F.店舗CD"
	xSql = xSql & "   AND G_棚卸F.部門CD = G_在庫履歴F.部門CD"
	xSql = xSql & "   AND G_棚卸F.企業食材CD = G_在庫履歴F.企業食材CD"
    If apintReqKbnSyuturyoku = 0 Then
		'★ 分類単位の場合 ★
	    'G_中間分類棚卸F
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 企業CD"
		xSql = xSql & "             , 店舗CD"
		xSql = xSql & "             , 部門CD"
		xSql = xSql & "             , 企業食材CD"
		xSql = xSql & "             , 発注分類CD"
		xSql = xSql & "             , 年月日"
		xSql = xSql & "             , 棚卸数"
		xSql = xSql & "             , 棚卸金額"
		xSql = xSql & "             , 棚卸単価"
		xSql = xSql & "             , 変換倍率"
		xSql = xSql & "             , G_中間分類棚卸F.単位CD"
		xSql = xSql & "             , 単位名称"
		xSql = xSql & "             , 登録区分"
		xSql = xSql & "          FROM G_中間分類棚卸F"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_単位"
		xSql = xSql & "            ON M_単位.単位CD = G_中間分類棚卸F.単位CD"  
		xSql = xSql & "         WHERE G_中間分類棚卸F.年月日 = '" & apstrReqTanaDate & "'"  
		xSql = xSql & "       ) G_中間棚卸F"
		xSql = xSql & "    ON G_棚卸F.企業CD = G_中間棚卸F.企業CD"
		xSql = xSql & "   AND G_棚卸F.店舗CD = G_中間棚卸F.店舗CD"
		xSql = xSql & "   AND G_棚卸F.部門CD = G_中間棚卸F.部門CD"
		xSql = xSql & "   AND G_棚卸F.企業食材CD = G_中間棚卸F.企業食材CD "
		If apintReqKensakuJyouken = 0 Then
			'検索条件 - コード順の場合
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT M_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "             , M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
			xSql = xSql & "             , M_店舗.業態CD"
			xSql = xSql & "             , M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
			xSql = xSql & "             , M_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
			xSql = xSql & "             , M_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
			xSql = xSql & "             , 0 as 登録区分"
			xSql = xSql & "          FROM M_ｵｰﾀﾞﾌﾞｯｸ"
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD"
			xSql = xSql & "           AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_店舗.店舗CD"
			xSql = xSql & "         UNION ALL "
			xSql = xSql & "        SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "             , M_店舗.店舗CD"
			xSql = xSql & "             , M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD"
			xSql = xSql & "             , M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
			xSql = xSql & "             , M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD"
			xSql = xSql & "             , M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位"
			xSql = xSql & "             , 1 as 登録区分"
			xSql = xSql & "          FROM M_業態ｵｰﾀﾞﾌﾞｯｸ"
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD"
			xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD"
			xSql = xSql & "       ) VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
			xSql = xSql & "    ON G_棚卸F.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xSql = xSql & "   AND G_棚卸F.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
			xSql = xSql & "   AND G_中間棚卸F.企業食材CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD"
			xSql = xSql & "   AND G_中間棚卸F.発注分類CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
			xSql = xSql & "   AND G_中間棚卸F.登録区分 = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT M_店舗.企業CD"
			xSql = xSql & "             , M_店舗.店舗CD"
			xSql = xSql & "             , M_店舗.業態CD"
			xSql = xSql & "             , M_発注分類.発注分類CD"
			xSql = xSql & "             , M_発注分類.発注分類名称"
			xSql = xSql & "             , 0 AS 登録区分"
			xSql = xSql & "          FROM M_発注分類"
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_発注分類.企業CD = M_店舗.企業CD"
			xSql = xSql & "           AND M_発注分類.店舗CD = M_店舗.店舗CD"
			xSql = xSql & "         UNION ALL "  
			xSql = xSql & "        SELECT M_店舗.企業CD"
			xSql = xSql & "             , M_店舗.店舗CD"
			xSql = xSql & "             , M_店舗.業態CD"
			xSql = xSql & "             , M_業態発注分類.発注分類CD"
			xSql = xSql & "             , '(業態)' + M_業態発注分類.発注分類名称 AS 発注分類名称"
			xSql = xSql & "             , 1 AS 登録区分"
			xSql = xSql & "          FROM M_業態発注分類"
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_業態発注分類.企業CD = M_店舗.企業CD"
			xSql = xSql & "           AND M_業態発注分類.業態CD = M_店舗.業態CD"
			xSql = xSql & "       ) VM_発注分類"
			xSql = xSql & "    ON G_棚卸F.企業CD = VM_発注分類.企業CD"
			xSql = xSql & "   AND G_棚卸F.店舗CD = VM_発注分類.店舗CD"
			xSql = xSql & "   AND G_中間棚卸F.発注分類CD = VM_発注分類.発注分類CD"
			xSql = xSql & "   AND G_中間棚卸F.登録区分 = VM_発注分類.登録区分"
	    Else
			'検索条件 - 分類順の場合
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT M_店舗.企業CD"
			xSql = xSql & "             , M_店舗.店舗CD"
			xSql = xSql & "             , M_店舗.業態CD"
			xSql = xSql & "             , M_発注分類.発注分類CD"
			xSql = xSql & "             , M_発注分類.発注分類名称"
			xSql = xSql & "             , 0 AS 登録区分"
			xSql = xSql & "          FROM M_発注分類"
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_発注分類.企業CD = M_店舗.企業CD"
			xSql = xSql & "           AND M_発注分類.店舗CD = M_店舗.店舗CD"
			xSql = xSql & "         UNION ALL "
			xSql = xSql & "        SELECT M_業態発注分類.企業CD"
			xSql = xSql & "             , M_店舗.店舗CD"
			xSql = xSql & "             , M_業態発注分類.業態CD"
			xSql = xSql & "             , M_業態発注分類.発注分類CD"
			xSql = xSql & "             , M_業態発注分類.発注分類名称"
			xSql = xSql & "             , 1 AS 登録区分"
			xSql = xSql & "          FROM M_業態発注分類"
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_業態発注分類.企業CD = M_店舗.企業CD"
			xSql = xSql & "           AND M_業態発注分類.業態CD = M_店舗.業態CD"
			xSql = xSql & "       ) VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
			xSql = xSql & "    ON G_棚卸F.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xSql = xSql & "   AND G_棚卸F.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
			xSql = xSql & "   AND G_中間棚卸F.発注分類CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
			xSql = xSql & "   AND G_中間棚卸F.登録区分 = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分"
		End If
	Else
		'★ 集計値の場合 ★
	    xSql = xSql & "  LEFT JOIN"
	    xSql = xSql & "       VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
	    xSql = xSql & "    ON G_棚卸F.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
	    xSql = xSql & "   AND G_棚卸F.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
	    xSql = xSql & "   AND G_棚卸F.企業食材CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	    'G_中間棚卸F
	    xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT 企業CD"
		xSql = xSql & "             , 店舗CD"
		xSql = xSql & "             , 部門CD"
		xSql = xSql & "             , 企業食材CD"
		xSql = xSql & "             , 年月日"
		xSql = xSql & "             , 棚卸数"
		xSql = xSql & "             , 棚卸金額"
		xSql = xSql & "             , 棚卸単価"
		xSql = xSql & "             , 変換倍率"
		xSql = xSql & "             , G_中間棚卸F.単位CD"
		xSql = xSql & "             , 単位名称"
		xSql = xSql & "          FROM G_中間棚卸F"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_単位"
		xSql = xSql & "            ON M_単位.単位CD = G_中間棚卸F.単位CD "  
		xSql = xSql & "         WHERE G_中間棚卸F.年月日 = '" & apstrReqTanaDate & "' "  
		xSql = xSql & "       ) G_中間棚卸F"
		xSql = xSql & "    ON G_棚卸F.企業CD = G_中間棚卸F.企業CD"
		xSql = xSql & "   AND G_棚卸F.店舗CD = G_中間棚卸F.店舗CD"
		xSql = xSql & "   AND G_棚卸F.部門CD = G_中間棚卸F.部門CD"
		xSql = xSql & "   AND G_棚卸F.企業食材CD = G_中間棚卸F.企業食材CD"
    End If
    xSql = xSql & xstrJoinSql
    '              **************↓ WHERE句 ↓**************
    xSql = xSql & " WHERE G_棚卸F.企業CD = " & aplngLoopKigyoCd
	xSql = xSql & "   AND G_棚卸F.年月日 = '" & apstrReqTanaDate & "'"
	'店舗CDによる選択
	Select Case Right(Session("PROCID"), 1)
		Case "0"
			xSql = xSql & "           AND G_棚卸F.企業CD = " & apstrReqSelKigyoCd
			xSql = xSql & "           AND G_棚卸F.店舗CD IN (" & apstrReqSelTenpoCd & ")"
		Case Else
			xSql = xSql & "           AND Right('00000000' + Convert(Varchar, G_棚卸F.企業CD), 8)"
			xSql = xSql & "               + Right('0000' + Convert(Varchar, G_棚卸F.店舗CD), 4) IN (" & apstrReqSelTenpoCd & ")"
	End Select
    '数量表示区分：0表示無し
	If apintReqKbnSuryo = "0" Then
		xSql = xSql & "   AND G_棚卸F.棚卸数<>0"
	End If
    '部門コード
	If apstrReqSelBumonCd <> "NOSELECT" Then
	    xSql = xSql & "   AND G_棚卸F.部門CD=" & apstrReqSelBumonCd
	End If
	'大分類コード
	If apstrReqSelBunruiCd_D <> "NOSELECT" Then
	    xSql = xSql & "   AND VM_企業店舗食材.大分類CD=" & apstrReqSelBunruiCd_D
	End If
	'中分類コード
	If apstrReqSelBunruiCd_T <> "NOSELECT" Then
	    xSql = xSql & "   AND VM_企業店舗食材.中分類CD=" & apstrReqSelBunruiCd_T
	End If
    '発注分類コード
	If apintReqKensakuJyouken = 0 Then	'コード順
		If Not apblnReqFlgHatyuNoSel Then
		    xSql = xSql & " AND ("
		    xblnWork = False
		    '店舗
		    If apstrReqSelHatyuCdCSV_T <> "" Then
		        xSql = xSql & " (    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & apstrReqSelHatyuCdCSV_T & ")"
		        xSql = xSql & "  AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0)"
		        xblnWork = True
		    End If
		    '業態
		    If apstrReqSelHatyuCdCSV_G <> "" Then
				If xblnWork Then
					xSql = xSql & " OR "
		        End If
		        xSql = xSql & " (    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & apstrReqSelHatyuCdCSV_G & ")"
		        xSql = xSql & "  AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1)"
		        xblnWork = True
		    End If
		    '登録なし
		    If apblnReqFlgHatyuNoReg = true Then
				If xblnWork Then
					xSql = xSql & " OR "
		        End If
		        xSql = xSql & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL) "
		    End If
		    xSql = xSql & " )"
		End If
	End If
    
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆
	
	'SQL実行
	objconn.execute xsql
	If err <> 0 Then 
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggr210")	
		Exit Function
	End If
	
	afMkWkData = True
End Function
%>


<%
Function afInsertKigyoSummary()
'************************************************************************
'*  関数名		: Function afInsertKigyoSummary() 
'*  版数		: 001
'*  機能概要	: 企業集計処理を行う
'*  引数		: 無し
'*  戻り値		: True：処理成功、False：処理失敗
'*  備考		:
'*				: 2010/02/25 Ver 001 新規作成 by 鈴木
'*				: 2010/10/06 Ver 006 同一店舗で複数単位の棚卸を行った際に企業出力の棚卸金額が異常値になるバグを修正 by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afInsertKigyoSummary = False
	
	'店舗単位出力時は処理を行わない
	If apintReqJyokenSyutu = 1 Then
		afInsertKigyoSummary = True
		Exit Function
	End If
	
	'企業合計を登録する
	xSql = ""
    xSql = xSql & "INSERT INTO SVG_棚卸一覧表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 棚卸実施日"
	xSql = xSql & "     , 発注分類CD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	If apintReqKensakuJyouken = 1 Then
		xSql = xSql & "     , 大分類CD"
		xSql = xSql & "     , 大分類名称"
		xSql = xSql & "     , 中分類CD"
		xSql = xSql & "     , 中分類名称"
	End If
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 棚卸数"
	xSql = xSql & "     , 棚卸金額"
	xSql = xSql & "     , 棚卸単価"
	xSql = xSql & "     , 単位CD"
	xSql = xSql & "     , 単位名称"
	xSql = xSql & "     , 変換倍率 ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , SVG_棚卸一覧表.企業CD"
	xSql = xSql & "     , SVG_棚卸一覧表.企業CDL"
	xSql = xSql & "     , SVG_棚卸一覧表.企業名称L"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , '総合計'"
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "3" Then
		'SVR時、自企業以外の実績の場合に総合計の後に企業略称を付加
		xSql = xSql & " + CASE WHEN SVG_棚卸一覧表.企業CD <> " & apstrLogonKigyoCd
		xSql = xSql & "        THEN '(' + M_企業.企業略称 + ')'"
		xSql = xSql & "        ELSE ''"
		xSql = xSql & "    END "
	End If
	xSql = xSql & "     , SVG_棚卸一覧表.企業名称R"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , SVG_棚卸一覧表.棚卸実施日"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , SVG_棚卸一覧表.企業食材CD"
	xSql = xSql & "     , SVG_棚卸一覧表.企業食材名称"
	If apintReqKensakuJyouken = 1 Then
		xSql = xSql & "     , SVG_棚卸一覧表.大分類CD"
		xSql = xSql & "     , SVG_棚卸一覧表.大分類名称"
		xSql = xSql & "     , SVG_棚卸一覧表.中分類CD"
		xSql = xSql & "     , SVG_棚卸一覧表.中分類名称"
	End If
	xSql = xSql & "     , SVG_棚卸一覧表.規格"
	xSql = xSql & "     , SUM(SVG_棚卸一覧表.棚卸数)"
	xSql = xSql & "     , TBL_棚卸金額.棚卸金額"
	xSql = xSql & "     , SVG_棚卸一覧表.棚卸単価"
	xSql = xSql & "     , SVG_棚卸一覧表.単位CD"
	xSql = xSql & "     , SVG_棚卸一覧表.単位名称"
	xSql = xSql & "     , SVG_棚卸一覧表.変換倍率"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 企業CDL"
	xSql = xSql & "             , 企業名称L"
	xSql = xSql & "             , 企業名称R"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 部門CD"
	xSql = xSql & "             , 棚卸実施日"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "             , 企業食材名称"
	If apintReqKensakuJyouken = 1 Then
		xSql = xSql & "             , 大分類CD"
		xSql = xSql & "             , 大分類名称"
		xSql = xSql & "             , 中分類CD"
		xSql = xSql & "             , 中分類名称"
	End If
	xSql = xSql & "             , 規格"
	If apintReqKbnSyuturyoku = 2 Then
		'分類別棚卸を行わない場合は複数分類に同一棚卸数がセットされているので集計しない
		xSql = xSql & "             , 棚卸数"
	Else
		xSql = xSql & "             , SUM(棚卸数) AS 棚卸数"
	End If
	xSql = xSql & "             , 棚卸単価"
	xSql = xSql & "             , 単位CD"
	xSql = xSql & "             , 単位名称"
	xSql = xSql & "             , 変換倍率"
	xSql = xSql & "          FROM SVG_棚卸一覧表"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 企業CDL"
	xSql = xSql & "             , 企業名称L"
	xSql = xSql & "             , 企業名称R"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 部門CD"
	xSql = xSql & "             , 棚卸実施日"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "             , 企業食材名称"
	If apintReqKensakuJyouken = 1 Then
		xSql = xSql & "             , 大分類CD"
		xSql = xSql & "             , 大分類名称"
		xSql = xSql & "             , 中分類CD"
		xSql = xSql & "             , 中分類名称"
	End If
	xSql = xSql & "             , 規格"
	If apintReqKbnSyuturyoku = 2 Then
		xSql = xSql & "             , 棚卸数"
	End If
	xSql = xSql & "             , 棚卸単価"
	xSql = xSql & "             , 単位CD"
	xSql = xSql & "             , 単位名称"
	xSql = xSql & "             , 変換倍率"
	xSql = xSql & "       ) SVG_棚卸一覧表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "             , SUM(棚卸金額) AS 棚卸金額"
	xSql = xSql & "          FROM (SELECT DISTINCT 企業CD"
	xSql = xSql & "                     , 店舗CD"
	xSql = xSql & "                     , 部門CD"
	If apintReqKbnSyuturyoku <> 2 Then
		xSql = xSql & "                     , 発注分類CD"
	End If
	xSql = xSql & "                     , 企業食材CD"
	xSql = xSql & "                     , 棚卸金額"
	xSql = xSql & "                  FROM SVG_棚卸一覧表"
	xSql = xSql & "                 WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "               ) WK_TBL"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "       ) TBL_棚卸金額"
	xSql = xSql & "    ON SVG_棚卸一覧表.企業CD     = TBL_棚卸金額.企業CD"
	xSql = xSql & "   AND SVG_棚卸一覧表.企業食材CD = TBL_棚卸金額.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON SVG_棚卸一覧表.企業CD = M_企業.企業CD"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SVG_棚卸一覧表.企業CD"
	xSql = xSql & "     , SVG_棚卸一覧表.企業CDL"
	xSql = xSql & "     , SVG_棚卸一覧表.企業名称L"
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "3" Then
		xSql = xSql & "     , M_企業.企業略称"
	End If
	xSql = xSql & "     , SVG_棚卸一覧表.企業名称R"
	xSql = xSql & "     , SVG_棚卸一覧表.棚卸実施日"
	xSql = xSql & "     , SVG_棚卸一覧表.企業食材CD"
	xSql = xSql & "     , SVG_棚卸一覧表.企業食材名称"
	If apintReqKensakuJyouken = 1 Then
		xSql = xSql & "     , SVG_棚卸一覧表.大分類CD"
		xSql = xSql & "     , SVG_棚卸一覧表.大分類名称"
		xSql = xSql & "     , SVG_棚卸一覧表.中分類CD"
		xSql = xSql & "     , SVG_棚卸一覧表.中分類名称"
	End If
	xSql = xSql & "     , SVG_棚卸一覧表.規格"
	xSql = xSql & "     , SVG_棚卸一覧表.単位CD"
	xSql = xSql & "     , SVG_棚卸一覧表.棚卸単価"
	xSql = xSql & "     , SVG_棚卸一覧表.単位名称"
	xSql = xSql & "     , SVG_棚卸一覧表.変換倍率"
	xSql = xSql & "     , TBL_棚卸金額.棚卸金額"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then 
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afInsertKigyoSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggr210")	
		Exit Function
	End If
	
	'企業計以外のデータを削除
	xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM SVG_棚卸一覧表"
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 店舗CD    <> 99999"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then 
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afInsertKigyoSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggr210")	
		Exit Function
	End If
	
	'正常終了
	afInsertKigyoSummary = True
End Function
%>

<%
Function afUpdateGokei()
'************************************************************************
'*  関数名　　: Function afUpdateGokei() 
'*  版数　　　: 001
'*  機能概要　: 合計用金額をUPDATE
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/13 Rev 9.3.13 新規作成（複数棚卸単位対応） by 大庭
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afUpdateGokei = False
	
	'行番号の更新
	xSql = ""
	xSql = xSql & "UPDATE SVG_棚卸一覧表"
	xSql = xSql & "   SET 行番号 = WK_TBL.行番号"
	xSql = xSql & "  FROM SVG_棚卸一覧表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 部門CD"
	xSql = xSql & "             , 発注分類CD"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "             , 棚卸単価"
	xSql = xSql & "             , 棚卸金額"
	xSql = xSql & "             , 変換倍率"
	xSql = xSql & "             , 単位CD"
	xSql = xSql & "             , ROW_NUMBER() OVER(PARTITION BY 企業CD, 店舗CD, 部門CD, 発注分類CD, 企業食材CD, 棚卸金額 ORDER BY 変換倍率,単位CD) AS 行番号"
	xSql = xSql & " 	     FROM SVG_棚卸一覧表"
	xSql = xSql & " 	    WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " 	      AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & "    ON SVG_棚卸一覧表.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "   AND SVG_棚卸一覧表.店舗CD     = WK_TBL.店舗CD"
	xSql = xSql & "   AND SVG_棚卸一覧表.部門CD     = WK_TBL.部門CD"
	xSql = xSql & "   AND SVG_棚卸一覧表.発注分類CD = WK_TBL.発注分類CD"
	xSql = xSql & "   AND SVG_棚卸一覧表.企業食材CD = WK_TBL.企業食材CD"
	xSql = xSql & "   AND SVG_棚卸一覧表.棚卸単価   = WK_TBL.棚卸単価"
	xSql = xSql & "   AND SVG_棚卸一覧表.棚卸金額   = WK_TBL.棚卸金額"
	xSql = xSql & "   AND SVG_棚卸一覧表.変換倍率   = WK_TBL.変換倍率"
	xSql = xSql & "   AND SVG_棚卸一覧表.単位CD     = WK_TBL.単位CD"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then 
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afUpdateGokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggr210")	
		Exit Function
	End If
	
	
	'1行目のみ加算用に棚卸金額をセットする
	xSql = ""
	xSql = xSql & "UPDATE SVG_棚卸一覧表"
	xSql = xSql & "   SET 合計用棚卸金額 = CASE WHEN 行番号 = 1 THEN 棚卸金額 ELSE NULL END"
	xSql = xSql & "  FROM SVG_棚卸一覧表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 行番号    = 1"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then 
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afUpdateGokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggr210")	
		Exit Function
	End If
	
	'正常終了
	afUpdateGokei = True
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt() 
'*  版数　　　: 003
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False失敗
'*  備考　　　:
'*  更新履歴　: 2008/08/22 Ver 001 新規作成  by 大庭
'*			  : 2009/03/13 Ver 002 発注分類の優先順位をソート順に追加 by 大庭
'*			  : 2010/02/15 Ver 003 SVF化 by 鈴木
'*            : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , (LEFT(企業食材CD + '             ', 13) + 企業食材名称"
	xSql = xSql & "       ) AS 表示食材1"
	xSql = xSql & "     , (LEFT(企業食材CD + '             ', 13) + 企業食材名称"
	xSql = xSql & "       ) AS 表示食材2"
	xSql = xSql & "     , (RIGHT('00000000' + CONVERT(Varchar, 企業CD), 8)"
	xSql = xSql & "        + RIGHT('0000' + CONVERT(Varchar, 店舗CD), 4)"
	xSql = xSql & "        + RIGHT('000' + CONVERT(Varchar, 部門CD), 4)"
	If (apintReqKensakuJyouken = 0 Or apintReqKbnSyuturyoku = 0) AND (apintReqJyokenTani = 0) Then
		'検索条件が"コード順"または出力区分が"発注分類単位"の場合
		xSql = xSql & "        + RIGHT('0000000' + CONVERT(Varchar, 発注分類CD), 8)"
	End If
	xSql = xSql & "       ) AS 改ページキー"
	xSql = xSql & "  FROM SVG_棚卸一覧表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部門CD"
	If (apintReqKensakuJyouken = 0 Or apintReqKbnSyuturyoku = 0) AND (apintReqJyokenTani = 0) Then
		xSql = xSql & "     , 発注分類CD"
	End If
	xSql = xSql & "     , 優先順位"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 中分類CD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 変換倍率"
	xSql = xSql & "     , 単位CD"
	
	Call csSetPGSTATUS_Bar(10)

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr210")
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			Call asErrorHTML(1)
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apintReqKensakuJyouken = 0 Then
		xobjSvf.pLayoutFileName = "ggr210_1.xml"
	Else
		xobjSvf.pLayoutFileName = "ggr210_2.xml"
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "企業単位出力ﾌﾗｸﾞ",apintReqJyokenSyutu
	If apintReqKbnSyuturyoku = 0 Then
		xobjSvf.AddItemAssign "Text発注分類別出力","※発注分類別出力"
	End If
	If apintReqKensakuJyouken = 0 Then
    	xobjSvf.AddItemAssign "ggi入力分全件ﾌﾗｸﾞ",apintReqJyokenTani
	End If
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--//２重クリック防止
	ajPrevOn();
//-->
</script>
<%	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function
%>




<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	
	'エラー分別
	Select Case apintError
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
%>
<body>
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><%= xMsg%><strong></font>
	</td>
</tr>
</table>
</center>
<script Language="JavaScript">
<!--//2重クリック防止
ajPrevOn();
-->
</script>
</body>
</html>
<%
End Sub
%>