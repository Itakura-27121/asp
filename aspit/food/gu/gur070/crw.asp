<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/18 Ver 001 新規作成  by 土井
'*                : Rev 19.7.30  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'*                : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）by 川浪
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
    
//-->
</script>
<%

Dim xSQL
Dim aglngShiiresakiCd			    '仕入先コード
Dim agstrSessionID				    'セッションID
Dim apstrSysDate				    'システム日付
Dim apstrTaisyoYm                   '選択締年月
Dim apTaisyoYear				    '選択締年月(年)
Dim apTaisyoMonth				    '選択締年月(月)
Dim agstrKigyoDataTbl()			    '企業保存配列
Dim agintKigyoDataCnt			    '企業保存配列・件数
Dim apstrStartDateReducedTaxRate    '軽減税率開始日
Dim apstrStartDateNewTaxRate        '新消費税率開始日
Dim apstrTaxRateOld                 '旧消費税率
Dim apstrTaxRateNew                 '新消費税率
Dim apstrReducedTaxRateOld          '旧軽減税率
Dim apstrReducedTaxRateNew          '新軽減税率
Dim apstrReducedTaxRateYm           '軽減税率開始日年月
Dim apintReducedTaxFlg              '軽減税率開始判定フラグ


Call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/18 Ver 001 新規作成  by 土井 
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'データベース接続
	If Not (cfConnectDatabase) Then
		Call asDataNoneHTML(99)
		Exit Sub
	End If
	
	'帳票表示
	Call afOpenRpt
	
    'データベース接続解除
	Call cfCloseDatabase

End Sub

Function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/18 Ver 001 新規作成  by 土井
'************************************************************************
Dim aplngRecCnt		'件数
Dim xResult
Dim xobjSvf			'帳票エンジン

On error Resume Next

	'Satus表示
	apcntStatus=20
	Call csSetPGSTATUS_H()

	'システム日付取得(yyyy/mm/dd)
	apstrSysDate = cfSetDatetime()
	'変数セット
	agstrSessionID		= Session.SessionID							'ｾｯｼｮﾝID
	aglngShiiresakiCd	= Session("WK_ComCD")						'仕入先CD
	apTaisyoYear		= Request("Taisho_Year")					'締年月(年)
	apTaisyoMonth		= Right("00" & Request("Taisho_Month"), 2)	'締年月(月)
    apstrTaisyoYm       = apTaisyoYear & "/" & apTaisyoMonth
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(false, apstrSysDate)
	End If

	'Satus表示
	Call csSetPGSTATUS_Bar(1)
	
	'**********************************************
	'             ワークテーブル作成
	'**********************************************
	'ワークテーブル削除
	xSQL = afDeleteSVUSql()
	If cfExecSql(xSQL) = False Then
		Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "【SQL】" & xSQL, "Error",Session("PROCID"))
		Call asErrorHTML(99)
		Exit Function
	End If
	
	'企業の締日データ取得
	If afGetKigyoData() = False Then 
		Exit Function
	End If

    ' M_ｺﾝﾄﾛｰﾙ情報取得
	If afGetMControlData() = False Then 
		Exit Function
	End If

	'明細ワークテーブル作成用SQL生成
    If apintReducedTaxFlg <> 1 Then
        '軽減税率開始前
	    xSQL = afInsertSVUSql()
    Else 
        '軽減税率開始後
        xSQL = afInsertSVUSqlK()
    End If 
	'SQL実行	
	objConn.execute xSQL, aplngRecCnt
	If CStr(Err.Number) <> "0" Then
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDateTime)
		End If
		Call asErrorHTML(99)
		Exit Function
	End If
	'ワークテーブル更新処理
	If Not afUpdateSVU() Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDateTime)
		End If
		Call asErrorHTML(99)
		Exit Function
	End If
    '税率別合計ワークテーブル作成用SQL生成
    If apintReducedTaxFlg = 1 Then
	   xSQL = afInsertSVUSqlKSum()
	   'SQL実行	
	   objConn.execute xSQL, aplngRecCnt
	   If CStr(Err.Number) <> "0" Then
	   	    Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
	   	    If PG_KANSHI="ON" Then
	   	    	Call cfSrchWriteEndLog(False, apstrSysDateTime)
	   	    End If
	   	    Call asErrorHTML(99)
	   	    Exit Function
	   End If

       '合計行罫線表示フラグの更新
       If Not afUpdateGokeiLineDispFlg() Then
	   	    If PG_KANSHI="ON" Then
	   	    	Call cfSrchWriteEndLog(False, apstrSysDateTime)
	   	    End If
		    Call asErrorHTML(99)
           Exit Function
       End If
    End If 
	
	'Satus表示
	Call csSetPGSTATUS_Bar(2)

	'作成したワークデータが0件の場合、エラーメッセージ表示
	If aplngRecCnt = 0 Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDateTime)
		End If
		Call asErrorHTML(1)
		Exit Function
	End If
	

	'**********************************************
	'             ＳＶＦ帳票出力
	'**********************************************
	'ワークテーブル抽出用SQL生成
	xSQL = ""
	xSQL = afSelectSVUSql()
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSQL, false)
		Case SQL_NG			'SQLエラー
            Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
			asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE	'データ無し
			asErrorHTML(1)
			Exit Function
	End Select

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
    if apintReducedTaxFlg <> 1 Then
	    If CStr(Request("rdoTani")) = "0" Then
	    	'企業単位に出力
	    	xobjSvf.pLayoutFileName = "gur070_1.xml"
	    Else
	    	'店舗単位に出力
	    	xobjSvf.pLayoutFileName = "gur070_2.xml"
	    End If
    Else
        If CStr(Request("rdoTani")) = "0" Then
	    	'企業単位に出力
	    	xobjSvf.pLayoutFileName = "gur070k_1.xml"
	    Else
	    	'店舗単位に出力
	    	xobjSvf.pLayoutFileName = "gur070k_2.xml"
	    End If
    End If
	'データ抽出SQL
	xobjSvf.pSql = xSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDateTime)
	End If

	'Satus表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<SCRIPT language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.disabled=false;
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
//-->
</SCRIPT>
<%

	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False,"parent.fraCommand.afPreview();")
	Else '<!-- SVF帳票作成 失敗 -->
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()
			
End Function
%>

<%
Function afDeleteSVUSql()
'************************************************************************
'*  関数名　　: function afDeleteSVUSql() 
'*  版数　　　: 001
'*  機能概要　: ワーク削除用SQL
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'************************************************************************
Dim xSql	'SQL文

	afDeleteSVUSql = ""
			   
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & " FROM SVU_売掛一覧"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"

	afDeleteSVUSql = xSql
	
End Function
%>

<%
Function afInsertSVUSql()
'************************************************************************
'*  関数名　　: function afInsertSVUSql() 
'*  版数　　　: 001
'*  機能概要　: 明細ワーク作成用SQL(軽減税率開始前)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'*            : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）by 川浪
'************************************************************************
Dim xSql	'SQL文
Dim i

	afInsertSVUSql = ""
	
	For i = 0 to ubound(agstrKigyoDataTbl, 2)
		If i = 0 Then
			xSql = ""
			xSql = xSql & "INSERT INTO SVU_売掛一覧 ("
			xSql = xSql & "		SESSIONID"
			xSql = xSql & ",	作成日時"
			xSql = xSql & ",	締年月"
			xSql = xSql & ",	締対象年月日"
			xSql = xSql & ",	企業CD"
			xSql = xSql & ",	企業名"
			xSql = xSql & ",	店舗CD"
			xSql = xSql & ",	店舗名"
			xSql = xSql & ",	売掛金額"
			xSql = xSql & ",	外税対象金額"
			xSql = xSql & ",	外税消費税金額"
			xSql = xSql & ",	税込売掛金額"
			xSql = xSql & ",	締状態"
			xSql = xSql & ",	承認ﾌﾗｸﾞ"
            xSql = xSql & ",	金額非表示ﾌﾗｸﾞ) "
		Else
			xSql = xSql & " UNION ALL " 
		End If

		xSql = xSql & "	SELECT '" & agstrSessionID & "'"
		xSql = xSql & ",	'" & apstrSysDate & "'"
		xSql = xSql & ",	'" & apTaisyoYear & "年" & apTaisyoMonth & "月度'"
		xSql = xSql & ",	CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "年" & Right("00" & (apTaisyoMonth), 2) & "月01日'"
		xSql = xSql & "			ELSE (CASE WHEN " & cint(apTaisyoMonth) & "=1 THEN '" & (apTaisyoYear-1) & "年12月" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "日'"
		xSql = xSql & "			ELSE '" & apTaisyoYear & "年" & Right("00" & (apTaisyoMonth-1), 2) & "月" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "日' END) END"
		xSql = xSql & "		+ '～' + "
		xSql = xSql & "		CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "年" & Right("00" & apTaisyoMonth, 2) & "月末'"
		xSql = xSql & "			ELSE '" & apTaisyoYear & "年" & Right("00" & (apTaisyoMonth), 2) & "月" & Right("00" & agstrKigyoDataTbl(1,i), 2) & "日' END"
		xSql = xSql & ",	M_企業選択.企業CD"
		xSql = xSql & ",	M_企業.企業略称"
		xSql = xSql & ",	WK.店舗CD"
		xSql = xSql & ",	M_店舗.店舗名称"
		If CStr(Request("rdoDispMoneyKbn")) = "0" Then	'金額表示区分
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.伝票合計金額) END 売掛金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.伝票外税対象金額) END 外税対象金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.伝票外税消費税金額) END 外税消費税金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.伝票合計金額 + WK.伝票外税消費税金額) END 税込売掛金額"
		Else                                                               
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.店舗伝票合計金額) END 売掛金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.店舗伝票外税対象金額) END 外税対象金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.店舗伝票外税消費税金額) END 外税消費税金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(WK.店舗伝票合計金額 + WK.店舗伝票外税消費税金額) END 税込売掛金額"	
		End If
		xSql = xSql & ",	CASE WHEN S_買掛締.締年月日 IS NOT NULL THEN '' ELSE "
		xSql = xSql & "			(CASE WHEN S_買掛仮締.締年月日 IS NOT NULL THEN '仮' ELSE '未' END) END 締状態"
		xSql = xSql & ",	IsNull(S_買掛仮締.仮締承認ﾌﾗｸﾞ, 9) "
       	xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN 1 ELSE 0 END"

		xSql = xSql & "	FROM (SELECT S_仕入伝票HF.企業CD"
		xSql = xSql & "             , S_仕入伝票HF.仕入先CD"
		xSql = xSql & "             , S_仕入伝票HF.店舗CD"
		xSql = xSql & "             , S_仕入伝票HF.精算仕入日"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.伝票合計金額 ELSE S_仕入伝票HF.伝票合計金額 END 伝票合計金額"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.伝票外税消費税金額 ELSE S_仕入伝票HF.伝票外税消費税金額 END 伝票外税消費税金額"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.伝票外税対象金額 ELSE S_仕入伝票HF.伝票外税対象金額 END 伝票外税対象金額"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.店舗伝票合計金額 ELSE S_仕入伝票HF.店舗伝票合計金額 END 店舗伝票合計金額"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.店舗伝票外税消費税金額 ELSE S_仕入伝票HF.店舗伝票外税消費税金額 END 店舗伝票外税消費税金額"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.店舗伝票外税対象金額 ELSE S_仕入伝票HF.店舗伝票外税対象金額 END 店舗伝票外税対象金額"
		xSql = xSql & "             , S_仕入伝票HF.伝票区分 AS 伝票区分"
		xSql = xSql & "          FROM S_仕入伝票HF"
		xSql = xSql & "         WHERE S_仕入伝票HF.仕入先CD=" & aglngShiiresakiCd 
		xSql = xSql & "           AND S_仕入伝票HF.企業CD = " & agstrKigyoDataTbl(0,i)
		xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 >= CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth), 2) & "/01' ELSE "
		xSql = xSql & "												(CASE WHEN " & cint(apTaisyoMonth) & "=1 THEN '" & (apTaisyoYear-1) & "/12/" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "'" 
		xSql = xSql & "													ELSE '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth-1), 2) & "/" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "'"
		xSql = xSql & "												END) END" 
		xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 <= '" & apTaisyoYear & "/" &  Right("00" & (apTaisyoMonth), 2) & "/" & Right("00" & (agstrKigyoDataTbl(1,i)), 2) & "'"
		xSql = xSql & "           AND S_仕入伝票HF.支払区分 = 0 "
		if agstrKigyoDataTbl(2,i) = "0" then	'消費税計算区分=0(企業単位)の場合は、調整伝票加味しない
			xSql = xSql & "           AND S_仕入伝票HF.伝票区分 <> 2 "
		end if
		xSql = xSql & "			) WK "
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			M_企業選択" 
		xSql = xSql & "            ON WK.企業CD = M_企業選択.企業CD"
		xSql = xSql & "           AND WK.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			M_企業" 
		xSql = xSql & "            ON WK.企業CD = M_企業.企業CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			M_店舗" 
		xSql = xSql & "            ON WK.企業CD = M_店舗.企業CD"
		xSql = xSql & "           AND WK.店舗CD = M_店舗.店舗CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			(SELECT 企業CD, 仕入先CD, 買掛締年月日 AS 締年月日 FROM S_買掛締F "
		xSql = xSql & "				WHERE 買掛締年月日 like '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth), 2) & "%'"
		xSql = xSql & "			) S_買掛締" 
		xSql = xSql & "            ON WK.企業CD = S_買掛締.企業CD"
		xSql = xSql & "           AND WK.仕入先CD = S_買掛締.仕入先CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			(SELECT 企業CD, 仕入先CD, 買掛締年月日 AS 締年月日, 仮締承認ﾌﾗｸﾞ FROM S_買掛仮締F "
		xSql = xSql & "				WHERE 買掛締年月日 like '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth), 2) & "%'"
		xSql = xSql & "			) S_買掛仮締" 
		xSql = xSql & "            ON WK.企業CD = S_買掛仮締.企業CD"
		xSql = xSql & "           AND WK.仕入先CD = S_買掛仮締.仕入先CD"
        xSql = xSql & "     LEFT JOIN M_企業仕入先 "
        xSql = xSql & "            ON WK.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "            AND WK.仕入先CD = M_企業仕入先.仕入先CD"
		
		xSql = xSql & "	GROUP BY M_企業選択.企業CD,	M_企業.企業略称, WK.店舗CD, M_店舗.店舗名称, M_企業仕入先.店舗仕入単価設定区分 "
		xSql = xSql & "		,CASE WHEN S_買掛締.締年月日 IS NOT NULL THEN '' ELSE (CASE WHEN S_買掛仮締.締年月日 IS NOT NULL THEN '仮' ELSE '未' END) END "
		xSql = xSql & "		,S_買掛仮締.仮締承認ﾌﾗｸﾞ "

	Next

	afInsertSVUSql = xSql
	
End Function
%>

<%
Function afInsertSVUSqlK()
'************************************************************************
'*  関数名　　: function afInsertSVUSqlK() 
'*  版数　　　: 001
'*  機能概要　: 明細ワーク作成用SQL(軽減税率開始後)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 19.7.30  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'*            : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）by 川浪
'************************************************************************
Dim xSql	'SQL文
Dim i

	afInsertSVUSqlK = ""
	
    xSql = ""
	xSql = xSql & "INSERT INTO SVU_売掛一覧K ("
	xSql = xSql & "		SESSIONID"
	xSql = xSql & ",	作成日時"
	xSql = xSql & ",	締年月"
	xSql = xSql & ",	締対象年月日"
	xSql = xSql & ",	企業CD"
	xSql = xSql & ",	企業名"
	xSql = xSql & ",	店舗CD"
	xSql = xSql & ",	店舗名"
	xSql = xSql & ",	売掛税抜金額"
	xSql = xSql & ",	消費税金額"
    xSql = xSql & ",	売掛税込金額"
    xSql = xSql & ",	調整伝票外税消費税金額"
	xSql = xSql & ",	締状態"
    xSql = xSql & ",	承認ﾌﾗｸﾞ"
    xSql = xSql & ",	税率別合計区分"
	xSql = xSql & ",	合計対象表示ラベル"
    xSql = xSql & ",	売掛税抜金額_旧税率対象"
    xSql = xSql & ",	売掛税抜金額_旧軽減税率対象"
    xSql = xSql & ",	売掛税抜金額_新軽減税率対象"
    xSql = xSql & ",	売掛税抜金額_旧標準税率対象"
    xSql = xSql & ",	売掛税抜金額_新標準税率対象"
    xSql = xSql & ",	売掛税抜金額_非課税対象"
    xSql = xSql & ",	消費税金額_旧税率対象"
    xSql = xSql & ",	消費税金額_旧軽減税率対象"
    xSql = xSql & ",	消費税金額_新軽減税率対象"
    xSql = xSql & ",	消費税金額_旧標準税率対象"
    xSql = xSql & ",	消費税金額_新標準税率対象"
    xSql = xSql & ",	金額非表示ﾌﾗｸﾞ"
    xSql = xSql & " )"

	For i = 0 to ubound(agstrKigyoDataTbl, 2)
		If i <> 0 Then
			xSql = xSql & " UNION ALL " 
		End If

		xSql = xSql & "	SELECT '" & agstrSessionID & "'"
		xSql = xSql & ",	'" & apstrSysDate & "'"
		xSql = xSql & ",	'" & apTaisyoYear & "年" & apTaisyoMonth & "月度'"
		xSql = xSql & ",	CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "年" & apTaisyoMonth & "月01日'"
		xSql = xSql & "			ELSE (CASE WHEN " & cint(apTaisyoMonth) & "=1 THEN '" & (apTaisyoYear-1) & "年12月" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "日'"
		xSql = xSql & "			ELSE '" & apTaisyoYear & "年" & Right("00" & (apTaisyoMonth-1), 2) & "月" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "日' END) END"
		xSql = xSql & "		+ '～' + "
		xSql = xSql & "		CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "年" & Right("00" & apTaisyoMonth, 2) & "月末'"
		xSql = xSql & "			ELSE '" & apTaisyoYear & "年" & apTaisyoMonth & "月" & Right("00" & agstrKigyoDataTbl(1,i), 2) & "日' END"
		xSql = xSql & ",	M_企業選択.企業CD"
		xSql = xSql & ",	M_企業.企業略称"
        xSql = xSql & ",	WK.店舗CD"
        xSql = xSql & ",	M_店舗.店舗名称"
		If CStr(Request("rdoDispMoneyKbn")) = "0" Then	'金額表示区分
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_税抜,0)) END 売掛税抜金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_消費税,0)) END 消費税金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_税込,0)) END 売掛税込金額"
		Else
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_税抜,0)) END 売掛税抜金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_消費税,0)) END 消費税金額"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_税込,0)) END 売掛税込金額"
		End If
        xSql = xSql & ",	0 "
		xSql = xSql & ",	CASE WHEN S_買掛締.締年月日 IS NOT NULL THEN '' ELSE "
		xSql = xSql & "			(CASE WHEN S_買掛仮締.締年月日 IS NOT NULL THEN '仮' ELSE '未' END) END 締状態"
		xSql = xSql & ",	IsNull(S_買掛仮締.仮締承認ﾌﾗｸﾞ, 9) "
        xSql = xSql & ",	0 " '明細
        xSql = xSql & ",	'' "
        If CStr(Request("rdoDispMoneyKbn")) = "0" Then	'金額表示区分
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_旧税率_税抜,0)) END 売掛税抜金額_旧税率対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_旧軽減税率_税抜,0)) END 売掛税抜金額_旧軽減税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_新軽減税率_税抜,0)) END 売掛税抜金額_新軽減税率対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_旧標準税率_税抜,0)) END 売掛税抜金額_旧標準税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_新標準税率_税抜,0))END 売掛税抜金額_新標準税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_非課税対象,0)) END 売掛税抜金額_非課税対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_旧税率_消費税,0)) END 消費税金額_旧税率対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_旧軽減税率_消費税,0)) END 消費税金額_旧軽減税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_新軽減税率_消費税,0)) END 消費税金額_新軽減税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_旧標準税率_消費税,0)) END 消費税金額_旧標準税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.伝票金額_新標準税率_消費税,0)) END 消費税金額_新標準税率対象"
        Else 
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_旧税率_税抜,0)) END 売掛税抜金額_旧税率対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_旧軽減税率_税抜,0)) END 売掛税抜金額_旧軽減税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_新軽減税率_税抜,0)) END 売掛税抜金額_新軽減税率対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_旧標準税率_税抜,0)) END 売掛税抜金額_旧標準税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_新標準税率_税抜,0)) END 売掛税抜金額_新標準税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_非課税対象,0)) END 売掛税抜金額_非課税対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_旧税率_消費税,0)) END 消費税金額_旧税率対象"
			xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_旧軽減税率_消費税,0)) END 消費税金額_旧軽減税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_新軽減税率_消費税,0)) END 消費税金額_新軽減税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_旧標準税率_消費税,0)) END 消費税金額_旧標準税率対象"
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN NULL ELSE SUM(ISNULL(WK.店舗伝票金額_新標準税率_消費税,0)) END 消費税金額_新標準税率対象"
        End If
            xSql = xSql & ",	CASE WHEN M_企業仕入先.店舗仕入単価設定区分=1 THEN 1 ELSE 0 END"

		xSql = xSql & "	FROM (SELECT VS_仕入伝票HF.企業CD"
		xSql = xSql & "             , VS_仕入伝票HF.仕入先CD"
		xSql = xSql & "             , VS_仕入伝票HF.店舗CD"
        '店舗
		xSql = xSql & "             , VS_仕入伝票HF.店舗伝票金額_税抜"
		xSql = xSql & "             , VS_仕入伝票HF.店舗伝票金額_消費税"
		xSql = xSql & "             , VS_仕入伝票HF.店舗伝票金額_税込"
        xSql = xSql & "             , VS_仕入伝票HF.店舗伝票金額_旧税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_軽減税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_旧軽減税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_軽減税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_新軽減税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_標準税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_旧標準税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_標準税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_新標準税率_税抜"
		xSql = xSql & "             , VS_仕入伝票HF.店舗伝票金額_非課税対象"
        xSql = xSql & "             , VS_仕入伝票HF.店舗伝票金額_旧税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_軽減税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_旧軽減税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_軽減税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_新軽減税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_標準税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_旧標準税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.店舗伝票金額_標準税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 店舗伝票金額_新標準税率_消費税"
        

        '本部
        xSql = xSql & "             , VS_仕入伝票HF.伝票金額_税抜"
        xSql = xSql & "             , VS_仕入伝票HF.伝票金額_消費税"
        xSql = xSql & "             , VS_仕入伝票HF.伝票金額_税込"  
        xSql = xSql & "             , VS_仕入伝票HF.伝票金額_旧税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_軽減税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_旧軽減税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_軽減税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_新軽減税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_標準税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_旧標準税率_税抜"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_標準税率_税抜"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_新標準税率_税抜"
		xSql = xSql & "             , VS_仕入伝票HF.伝票金額_非課税対象"
        xSql = xSql & "             , VS_仕入伝票HF.伝票金額_旧税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_軽減税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_旧軽減税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_軽減税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_新軽減税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 < '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_標準税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_旧標準税率_消費税"
        xSql = xSql & "             , CASE WHEN VS_仕入伝票HF.精算仕入日 >= '" & apstrStartDateNewTaxRate & "'"
        xSql = xSql & "                    THEN VS_仕入伝票HF.伝票金額_標準税率_消費税"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END AS 伝票金額_新標準税率_消費税"


		xSql = xSql & "          FROM VS_仕入伝票HF"
		xSql = xSql & "         WHERE VS_仕入伝票HF.仕入先CD=" & aglngShiiresakiCd 
		xSql = xSql & "           AND VS_仕入伝票HF.企業CD = " & agstrKigyoDataTbl(0,i)
		xSql = xSql & "           AND VS_仕入伝票HF.精算仕入日 >= CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "/" & apTaisyoMonth & "/01' ELSE "
		xSql = xSql & "												(CASE WHEN " & cint(apTaisyoMonth) & "=1 THEN '" & (apTaisyoYear-1) & "/12/" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "'" 
		xSql = xSql & "													ELSE '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth-1), 2) & "/" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "'"
		xSql = xSql & "												END) END" 
		xSql = xSql & "           AND VS_仕入伝票HF.精算仕入日 <= '" & apTaisyoYear & "/" &  apTaisyoMonth & "/" & Right("00" & (agstrKigyoDataTbl(1,i)), 2) & "'"
		xSql = xSql & "           AND VS_仕入伝票HF.支払区分 = 0 "
		if agstrKigyoDataTbl(2,i) = "0" then	'消費税計算区分=0(企業単位)の場合は、調整伝票加味しない
			xSql = xSql & "           AND VS_仕入伝票HF.伝票区分 <> 2 "
		end if
		xSql = xSql & "			) WK "
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			M_企業選択" 
		xSql = xSql & "            ON WK.企業CD = M_企業選択.企業CD"
		xSql = xSql & "           AND WK.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			M_企業" 
		xSql = xSql & "            ON WK.企業CD = M_企業.企業CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			M_店舗" 
		xSql = xSql & "            ON WK.企業CD = M_店舗.企業CD"
		xSql = xSql & "           AND WK.店舗CD = M_店舗.店舗CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			(SELECT 企業CD, 仕入先CD, 買掛締年月日 AS 締年月日 FROM S_買掛締F "
		xSql = xSql & "				WHERE 買掛締年月日 like '" & apTaisyoYear & "/" & apTaisyoMonth & "%'"
		xSql = xSql & "			) S_買掛締" 
		xSql = xSql & "            ON WK.企業CD = S_買掛締.企業CD"
		xSql = xSql & "           AND WK.仕入先CD = S_買掛締.仕入先CD"
		xSql = xSql & "		LEFT JOIN"
		xSql = xSql & "			(SELECT 企業CD, 仕入先CD, 買掛締年月日 AS 締年月日, 仮締承認ﾌﾗｸﾞ FROM S_買掛仮締F "
		xSql = xSql & "				WHERE 買掛締年月日 like '" & apTaisyoYear & "/" & apTaisyoMonth & "%'"
		xSql = xSql & "			) S_買掛仮締" 
		xSql = xSql & "            ON WK.企業CD = S_買掛仮締.企業CD"
		xSql = xSql & "           AND WK.仕入先CD = S_買掛仮締.仕入先CD"
        xSql = xSql & "     LEFT JOIN M_企業仕入先 "
        xSql = xSql & "            ON WK.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "            AND WK.仕入先CD = M_企業仕入先.仕入先CD"
		
		xSql = xSql & "	GROUP BY M_企業選択.企業CD,	M_企業.企業略称, M_企業仕入先.店舗仕入単価設定区分 "
        xSql = xSql & "	    , WK.店舗CD, M_店舗.店舗名称 "
		xSql = xSql & "		,CASE WHEN S_買掛締.締年月日 IS NOT NULL THEN '' ELSE (CASE WHEN S_買掛仮締.締年月日 IS NOT NULL THEN '仮' ELSE '未' END) END "
		xSql = xSql & "		,S_買掛仮締.仮締承認ﾌﾗｸﾞ "

	Next

	afInsertSVUSqlK = xSql
	
End Function
%>

<%
Function afInsertSVUSqlKSum()
'************************************************************************
'*  関数名　　: function afInsertSVUSqlKSum() 
'*  版数　　　: 001
'*  機能概要　: 税率別合計ワーク作成用SQL
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 19.7.30  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'*            : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）by 川浪
'************************************************************************
Dim xSql	'SQL文
Dim xTaxRateSumKubun    '税率別合計区分
Const X_CON_MEISAI = 0                 '明細
Const X_CON_OLD_TAXRATE = 1            '旧税率対象合計
Const X_CON_REDUCED_TAXRATE_OLD = 2    '旧軽減税率対象合計
Const X_CON_REDUCED_TAXRATE_NEW = 3    '新軽減税率対象合計
Const X_CON_STANDARD_TAXRATE_OLD = 4   '旧標準税率対象合計
Const X_CON_STANDARD_TAXRATE_NEW = 5   '新標準税率対象合計
Const X_CON_NO_TAX = 6                 '非課税対象合計
Const X_CON_SUM = 7                    '合計

	afInsertSVUSqlKSum = ""
	
    xSql = ""
	xSql = xSql & "INSERT INTO SVU_売掛一覧K ("
	xSql = xSql & "		SESSIONID"
	xSql = xSql & ",	作成日時"
	xSql = xSql & ",	締年月"
	xSql = xSql & ",	締対象年月日"
	xSql = xSql & ",	企業CD"
	xSql = xSql & ",	企業名"
	xSql = xSql & ",	店舗CD"
	xSql = xSql & ",	店舗名"
	xSql = xSql & ",	売掛税抜金額"
	xSql = xSql & ",	消費税金額"
    xSql = xSql & ",	売掛税込金額"
	xSql = xSql & ",	締状態"
    xSql = xSql & ",	承認ﾌﾗｸﾞ"
    xSql = xSql & ",	税率別合計区分"
	xSql = xSql & ",	合計対象表示ラベル"
    xSql = xSql & ",	金額非表示ﾌﾗｸﾞ"
    xSql = xSql & " )"

    Dim InsertFlg
    For xTaxRateSumKubun = X_CON_OLD_TAXRATE to X_CON_SUM
        
        '各税率別合計行のINSERT可否をセットする
        InsertFlg = False
        Select Case xTaxRateSumKubun
        Case X_CON_REDUCED_TAXRATE_OLD , X_CON_STANDARD_TAXRATE_OLD
            '旧軽減税率対象合計,旧標準税率対象合計に関しては「締年月≦新消費税開始日の年月」の場合のみ表示
            If apstrTaisyoYm <= Left(apstrStartDateNewTaxRate,7) Then
                InsertFlg = True
            End If
        Case X_CON_REDUCED_TAXRATE_NEW , X_CON_STANDARD_TAXRATE_NEW
            '新軽減税率対象合計,新標準税率対象合計に関しては「締年月≧新消費税開始日の年月」の場合のみ表示
            If apstrTaisyoYm >= Left(apstrStartDateNewTaxRate,7) Then
                InsertFlg = True
            End If
        Case Else
            InsertFlg = True
        End Select 

        If InsertFlg Then
	        If xTaxRateSumKubun <> 1 Then
	    	    xSql = xSql & " UNION ALL " 
	        End If

	        xSql = xSql & "	SELECT '" & agstrSessionID & "'"
	        xSql = xSql & ",	'" & apstrSysDate & "'"
	        xSql = xSql & ",	'" & apTaisyoYear & "年" & apTaisyoMonth & "月度'"
            xSql = xSql & ",	'' "
	        xSql = xSql & ",	0 "
	        xSql = xSql & ",	'' "
            xSql = xSql & ",	0 "
	        xSql = xSql & ",	'' "
            Select Case xTaxRateSumKubun
            Case X_CON_OLD_TAXRATE
            '旧税率対象合計
                xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.消費税金額_旧税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧税率対象,0) + ISNULL(SVU_売掛一覧K.消費税金額_旧税率対象,0))"
            Case X_CON_REDUCED_TAXRATE_OLD
            '旧軽減税率対象合計
                xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧軽減税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.消費税金額_旧軽減税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧軽減税率対象,0) + ISNULL(SVU_売掛一覧K.消費税金額_旧軽減税率対象,0))"
            Case X_CON_REDUCED_TAXRATE_NEW
            '新軽減税率対象合計
                xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_新軽減税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.消費税金額_新軽減税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_新軽減税率対象,0) + ISNULL(SVU_売掛一覧K.消費税金額_新軽減税率対象,0))"
            Case X_CON_STANDARD_TAXRATE_OLD
            '旧標準税率対象合計
                xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧標準税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.消費税金額_旧標準税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧標準税率対象,0) + ISNULL(SVU_売掛一覧K.消費税金額_旧標準税率対象,0))"
            Case X_CON_STANDARD_TAXRATE_NEW
            '新軽減税率対象合計
                xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_新標準税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.消費税金額_新標準税率対象,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_新標準税率対象,0) + ISNULL(SVU_売掛一覧K.消費税金額_新標準税率対象,0))"
            Case X_CON_NO_TAX
            '非課税対象合計
                xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_非課税対象,0))"
	            xSql = xSql & ",	NULL"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_非課税対象,0))"
            Case Else
            '合計
                xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.消費税金額,0))"
	            xSql = xSql & ",	SUM(ISNULL(SVU_売掛一覧K.売掛税込金額,0))"
            End Select
	        xSql = xSql & ",	'' "
	        xSql = xSql & ",	0 "
            xSql = xSql & ",    " & xTaxRateSumKubun '1:旧税率対象合計  2:旧軽減税率対象合計  3:新軽減税率対象合計   4:旧標準税率対象合計  5:新標準税率対象合計  6:非課税対象合計  7:合計
            Select Case xTaxRateSumKubun    
	        Case X_CON_OLD_TAXRATE
                xSql = xSql & ",	'旧税率対象合計' "  			
	        Case X_CON_REDUCED_TAXRATE_OLD
                xSql = xSql & ",	'" & apstrReducedTaxRateOld & "%対象合計'"
            Case X_CON_REDUCED_TAXRATE_NEW
                xSql = xSql & ",	'" & apstrReducedTaxRateNew & "%対象合計'"
            Case X_CON_STANDARD_TAXRATE_OLD
                xSql = xSql & ",	'" & apstrTaxRateOld & "%対象合計'" 
            Case X_CON_STANDARD_TAXRATE_NEW
                xSql = xSql & ",	'" & apstrTaxRateNew & "%対象合計'"
            Case X_CON_NO_TAX
                xSql = xSql & ",	'非課税対象合計' " 
            Case Else
                xSql = xSql & ",	'合計' " 
	        End Select
                xSql = xSql & ",	COUNT (CASE WHEN SVU_売掛一覧K.金額非表示ﾌﾗｸﾞ=0 THEN 1 ELSE NULL END) "

	        xSql = xSql & "	FROM SVU_売掛一覧K WITH(NOLOCK)"
            xSql = xSql & "	WHERE SVU_売掛一覧K.SESSIONID = '" & agstrSessionID &"'"
            xSql = xSql & "	  AND SVU_売掛一覧K.作成日時 = '" & apstrSysDate &"'"
            '集計するのは明細行のみ
            xSql = xSql & "	  AND SVU_売掛一覧K.税率別合計区分 = " & X_CON_MEISAI
    	    '表示区分(締状態)を見て集計対象を絞り込む
	        If CStr(Request("rdoDisp")) = "1" Then
		        '本締完了分
		        xSql = xSql & "	AND 締状態 = '' "
	        ElseIf CStr(Request("rdoDisp")) = "2" Then
		        '仮締まで完了分
		        xSql = xSql & "	AND 締状態 = '仮' "
	        ElseIf CStr(Request("rdoDisp")) = "3" Then
		        '未処理
		        xSql = xSql & "	AND 締状態 = '未' "
	        End If
            Select Case xTaxRateSumKubun
            Case X_CON_OLD_TAXRATE
            '旧税率対象合計
                xSql = xSql & " HAVING	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧税率対象,0)) <> 0"
            Case X_CON_REDUCED_TAXRATE_OLD
            '旧軽減税率対象合計
                xSql = xSql & " HAVING	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧軽減税率対象,0)) <> 0"
            Case X_CON_REDUCED_TAXRATE_NEW
            '新軽減税率対象合計
                xSql = xSql & " HAVING	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_新軽減税率対象,0)) <> 0"
            Case X_CON_STANDARD_TAXRATE_OLD
            '旧標準税率対象合計
                xSql = xSql & " HAVING	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_旧標準税率対象,0)) <> 0"
            Case X_CON_STANDARD_TAXRATE_NEW
            '新軽減税率対象合計
                xSql = xSql & " HAVING	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_新標準税率対象,0)) <> 0"
            Case X_CON_NO_TAX
            '非課税対象合計
                xSql = xSql & " HAVING	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額_非課税対象,0)) <> 0"
            Case Else
            '合計
                xSql = xSql & " HAVING	SUM(ISNULL(SVU_売掛一覧K.売掛税抜金額,0)) <> 0"
            End Select
        End If
    Next

	afInsertSVUSqlKSum = xSql
	
End Function
%>

<%
Function afUpdateGokeiLineDispFlg()
'************************************************************************
'*  関数名　　: function afUpdateGokeiLineDispFlg() 
'*  版数　　　: 001
'*  機能概要　: 合計行罫線表示フラグの更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 19.7.30  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 藤本
'************************************************************************
Dim aplngRecCnt		'件数
Dim xSql	'SQL文

	afUpdateGokeiLineDispFlg = False
	
	'SQL生成
	xSql = ""
    xSql = xSql & " UPDATE SVU_売掛一覧K "
	xSql = xSql & " SET 合計行罫線表示フラグ = 1 "

	xSql = xSql & "WHERE SESSIONID  = '" & agstrSessionID & "'"
	xSql = xSql & "	AND 作成日時    = '" & apstrSysDate & "' "
	xSql = xSql & "	AND	企業CD = 0 AND 店舗CD = 0 "
	xSql = xSql & "	AND	NOT EXISTS ( "
	xSql = xSql & "	  SELECT * FROM SVU_売掛一覧K MIRROR "
	xSql = xSql & "   WHERE MIRROR.SESSIONID = SVU_売掛一覧K.SESSIONID "
	xSql = xSql & "	    AND MIRROR.作成日時  = SVU_売掛一覧K.作成日時 "
	xSql = xSql & "	    AND MIRROR.企業CD  = SVU_売掛一覧K.企業CD "
	xSql = xSql & "	    AND MIRROR.店舗CD  = SVU_売掛一覧K.店舗CD "
    '税率別合計行の中で一番最小(税率別合計の最上段)を絞る
	xSql = xSql & "	    AND MIRROR.税率別合計区分 < SVU_売掛一覧K.税率別合計区分 "
	xSql = xSql & "	) "

	'SQL実行	
On Error Resume Next
	objConn.execute xSql, aplngRecCnt
	If CStr(Err.Number) <> "0" Then
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
		Exit Function
	End If

	afUpdateGokeiLineDispFlg = True
	
End Function
%>

<%
Function afUpdateSVU()
'************************************************************************
'*  関数名　　: function afUpdateSVU() 
'*  版数　　　: 001
'*  機能概要　: ワーク更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'*  更新履歴　: Rev 19.7.30  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'************************************************************************
Dim aplngRecCnt		'件数
Dim xSql	'SQL文
Dim i

	afUpdateSVU = False
	
	For i = 0 to ubound(agstrKigyoDataTbl, 2)
		'消費税計算区分=0(企業単位)の場合のみ、調整伝票を計算
		if agstrKigyoDataTbl(2,i) = "0" then	
			'SQL生成
			xSql = ""
            if apintReducedTaxFlg <> 1 Then
		    	xSql = xSql & "UPDATE SVU_売掛一覧 "
            Else
                xSql = xSql & "UPDATE SVU_売掛一覧K "
            End If
			xSql = xSql & "		SET 調整伝票外税消費税金額 = "
			xSql = xSql & "	(SELECT "
			If CStr(Request("rdoDispMoneyKbn")) = "0" Then	'金額表示区分
				xSql = xSql & "	SUM(ISNULL(WK.伝票外税消費税金額,0))"
			Else
				xSql = xSql & "	SUM(ISNULL(WK.店舗伝票外税消費税金額,0))"
			End If
			xSql = xSql & "	FROM (SELECT  仕入先CD,	企業CD"
			xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.伝票外税消費税金額 ELSE S_仕入伝票HF.伝票外税消費税金額 END 伝票外税消費税金額"
			xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.店舗伝票外税消費税金額 ELSE S_仕入伝票HF.店舗伝票外税消費税金額 END 店舗伝票外税消費税金額"
			xSql = xSql & "          FROM S_仕入伝票HF"
			xSql = xSql & "         WHERE S_仕入伝票HF.仕入先CD=" & aglngShiiresakiCd 
			xSql = xSql & "           AND S_仕入伝票HF.企業CD = " & agstrKigyoDataTbl(0,i)
			xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 >= CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth), 2) & "/01' ELSE "
			xSql = xSql & "												(CASE WHEN " & cint(apTaisyoMonth) & "=1 THEN '" & (apTaisyoYear-1) & "/12/" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "'" 
			xSql = xSql & "													ELSE '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth-1), 2) & "/" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "'"
			xSql = xSql & "												END) END" 
			xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 <= '" & apTaisyoYear & "/" &  Right("00" & (apTaisyoMonth), 2) & "/" & Right("00" & (agstrKigyoDataTbl(1,i)), 2) & "'"
			xSql = xSql & "           AND S_仕入伝票HF.支払区分 = 0 "
			xSql = xSql & "           AND S_仕入伝票HF.伝票区分 = 2 "
			xSql = xSql & "			) WK "
			xSql = xSql & "		LEFT JOIN"
			xSql = xSql & "			M_企業選択" 
			xSql = xSql & "            ON WK.企業CD = M_企業選択.企業CD"
			xSql = xSql & "           AND WK.仕入先CD = M_企業選択.仕入先CD"
			xSql = xSql & "		LEFT JOIN"
			xSql = xSql & "			M_企業" 
			xSql = xSql & "            ON WK.企業CD = M_企業.企業CD"
			xSql = xSql & "		LEFT JOIN"
			xSql = xSql & "			(SELECT 企業CD, 仕入先CD, 買掛締年月日 AS 締年月日 FROM S_買掛締F "
			xSql = xSql & "				WHERE 買掛締年月日 like '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth), 2) & "%'"
			xSql = xSql & "			) S_買掛締" 
			xSql = xSql & "            ON WK.企業CD = S_買掛締.企業CD"
			xSql = xSql & "           AND WK.仕入先CD = S_買掛締.仕入先CD"
			xSql = xSql & "		LEFT JOIN"
			xSql = xSql & "			(SELECT 企業CD, 仕入先CD, 買掛締年月日 AS 締年月日, 仮締承認ﾌﾗｸﾞ FROM S_買掛仮締F "
			xSql = xSql & "				WHERE 買掛締年月日 like '" & apTaisyoYear & "/" & Right("00" & (apTaisyoMonth), 2) & "%'"
			xSql = xSql & "			) S_買掛仮締" 
			xSql = xSql & "            ON WK.企業CD = S_買掛仮締.企業CD"
			xSql = xSql & "           AND WK.仕入先CD = S_買掛仮締.仕入先CD)"

			xSql = xSql & " "
			xSql = xSql & "WHERE SESSIONID	= '" & agstrSessionID & "'"
			xSql = xSql & "	AND 作成日時	= '" & apstrSysDate & "' "
			xSql = xSql & "	AND	締年月		= '" & apTaisyoYear & "年" & apTaisyoMonth & "月度'"
			xSql = xSql & "	AND	締対象年月日 = "
			xSql = xSql & "		(CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "年" & Right("00" & (apTaisyoMonth), 2) & "月01日'"
			xSql = xSql & "			ELSE (CASE WHEN " & cint(apTaisyoMonth) & "=1 THEN '" & (apTaisyoYear-1) & "年12月" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "日'"
			xSql = xSql & "			ELSE '" & apTaisyoYear & "年" & Right("00" & (apTaisyoMonth-1), 2) & "月" & Right("00" & (cint(agstrKigyoDataTbl(1,i))+1), 2) & "日' END) END"
			xSql = xSql & "		+ '～' + "
			xSql = xSql & "		CASE WHEN " & agstrKigyoDataTbl(1,i) & "=99 THEN '" & apTaisyoYear & "年" & Right("00" & apTaisyoMonth, 2) & "月末'"
			xSql = xSql & "			ELSE '" & apTaisyoYear & "年" & Right("00" & (apTaisyoMonth), 2) & "月" & Right("00" & agstrKigyoDataTbl(1,i), 2) & "日' END)"
			xSql = xSql & " AND	企業CD		= "  & agstrKigyoDataTbl(0,i)

			'SQL実行	
			objConn.execute xSql, aplngRecCnt
			If CStr(Err.Number) <> "0" Then
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
				Exit Function
			End If
		end if
	Next

	afUpdateSVU = True
	
End Function
%>

<%
Function afSelectSVUSql()
'************************************************************************
'*  関数名　　: function afSelectSVUSql() 
'*  版数　　　: 001
'*  機能概要　: ワーク抽出用SQL
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'*            : Rev 19.7.30  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'*            : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）by 川浪
'************************************************************************
Dim xSql	'SQL文
Dim xSelect
Dim xGroupby
Dim xOrderby

	afSelectSVUSql = ""    
    if apintReducedTaxFlg <> 1 Then
	    If CStr(Request("rdoTani")) = "0" Then	'出力単位
	    	'企業単位
	    	xSelect = "SELECT 締年月, 締対象年月日, 企業CD, 企業名"
	    	xSelect = xSelect & ", SUM(売掛金額) AS 売掛金額, SUM(外税対象金額) AS 外税対象金額"
	    	xSelect = xSelect & ", SUM(外税消費税金額)+ISNULL(調整伝票外税消費税金額,0) AS 外税消費税金額"
	    	xSelect = xSelect & ", SUM(税込売掛金額)+ISNULL(調整伝票外税消費税金額,0) AS 税込売掛金額"
	    	xSelect = xSelect & ", 締状態 "
            xSelect = xSelect & ", 金額非表示ﾌﾗｸﾞ "
	    	xGroupby = "GROUP BY 締年月, 締対象年月日, 企業CD, 企業名, 締状態, 調整伝票外税消費税金額, 金額非表示ﾌﾗｸﾞ "
	    	xOrderby = "ORDER BY 締対象年月日, 企業CD, 締状態 "
	    Else
	    	'店舗単位
	    	xSelect = "SELECT 締年月, 締対象年月日, 企業CD, 企業名, 店舗CD, 店舗名"
	    	xSelect = xSelect & ", SUM(売掛金額) AS 売掛金額, SUM(外税対象金額) AS 外税対象金額"
	    	xSelect = xSelect & ", SUM(外税消費税金額) AS 外税消費税金額, SUM(税込売掛金額) AS 税込売掛金額"
	    	xSelect = xSelect & ", 調整伝票外税消費税金額"
	    	xSelect = xSelect & ", 締状態 "
            xSelect = xSelect & ", 金額非表示ﾌﾗｸﾞ "
	    	xGroupby = "GROUP BY 締年月, 締対象年月日, 企業CD, 企業名, 店舗CD, 店舗名, 調整伝票外税消費税金額, 締状態, 金額非表示ﾌﾗｸﾞ "
	    	xOrderby = "ORDER BY 締対象年月日, 企業CD, 店舗CD, 締状態 "
	    End If
	
	    xSql = xSelect
	    xSql = xSql & "FROM SVU_売掛一覧 "
    Else
         If CStr(Request("rdoTani")) = "0" Then	'出力単位
	    	'企業単位
	    	xSelect = "SELECT 締年月, 締対象年月日, 企業CD, 企業名"
	    	xSelect = xSelect & ", SUM(売掛税抜金額) AS 売掛税抜金額"
	    	xSelect = xSelect & ", SUM(消費税金額)+ISNULL(調整伝票外税消費税金額,0) AS 消費税金額"
	    	xSelect = xSelect & ", SUM(売掛税込金額)+ISNULL(調整伝票外税消費税金額,0) AS 売掛税込金額"
	    	xSelect = xSelect & ", 締状態, 税率別合計区分, 合計対象表示ラベル, 合計行罫線表示フラグ , 金額非表示ﾌﾗｸﾞ "
	    	xGroupby = "GROUP BY 締年月, 締対象年月日, 企業CD, 企業名, 締状態, 調整伝票外税消費税金額, 税率別合計区分, 合計対象表示ラベル, 合計行罫線表示フラグ, 金額非表示ﾌﾗｸﾞ "
	    	xOrderby = "ORDER BY 税率別合計区分, 締対象年月日, 企業CD, 締状態 "
	    Else
	    	'店舗単位
	    	xSelect = "SELECT 締年月, 締対象年月日, 企業CD, 企業名, 店舗CD, 店舗名"
	    	xSelect = xSelect & ", SUM(売掛税抜金額) AS 売掛税抜金額"
	    	xSelect = xSelect & ", SUM(消費税金額) AS 消費税金額, SUM(ISNULL(消費税金額,0)) AS 消費税金額_計算用, SUM(売掛税込金額) AS 売掛税込金額"
	    	xSelect = xSelect & ", 調整伝票外税消費税金額"
	    	xSelect = xSelect & ", 締状態, 税率別合計区分, 合計対象表示ラベル, 合計行罫線表示フラグ, 金額非表示ﾌﾗｸﾞ "
	    	xGroupby = "GROUP BY 締年月, 締対象年月日, 企業CD, 企業名, 店舗CD, 店舗名, 調整伝票外税消費税金額, 締状態, 税率別合計区分, 合計対象表示ラベル, 合計行罫線表示フラグ, 金額非表示ﾌﾗｸﾞ "
	    	xOrderby = "ORDER BY 税率別合計区分, 締対象年月日, 企業CD, 店舗CD, 締状態 "
	    End If
	
	    xSql = xSelect
	    xSql = xSql & "FROM SVU_売掛一覧K WITH(NOLOCK) "
    End If


	xSql = xSql & "WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "' "

	If CStr(Request("rdoSyonin")) = "1" Then	'買掛承認
		'承認済み分
		xSql = xSql & "	AND 承認ﾌﾗｸﾞ = 1 "
	ElseIf CStr(Request("rdoSyonin")) = "2" Then
		'未承認分
		xSql = xSql & "	AND 承認ﾌﾗｸﾞ = 0 "
	End If
		
    '表示区分が「全て(:0)」以外の場合は締め状態で絞り込む(ただし軽減税率開始後帳票の場合で合計行(税率別合計区分<>0)なら無条件に出す)
	If CStr(Request("rdoDisp")) <> "0" Then
	    Select Case CStr(Request("rdoDisp"))
        Case "1"   '本締完了分
		    xSql = xSql & "	AND ( 締状態 = '' "
        Case "2"   '仮締まで完了分
		    xSql = xSql & "	AND ( 締状態 = '仮' "
        Case "3"   '未処理
		    xSql = xSql & "	AND ( 締状態 = '未' "
        End Select

        If apintReducedTaxFlg = 1 Then
            xSql = xSql & "	OR 税率別合計区分 <> 0 "
        End If
		xSql = xSql & "	) "
    End If
	
	xSql = xSql & xGroupby & xOrderby

	afSelectSVUSql = xSql
	
End Function
%>

<%
Function afGetKigyoData()
'************************************************************************
'*  関数名　　: function afGetKigyoData() 
'*  版数　　　: 001
'*  機能概要　: 企業締日データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ

	afGetKigyoData = False
			   
	xSql = "SELECT DISTINCT M_企業選択.企業CD, M_企業仕入先.締日, M_企業仕入先.消費税計算区分 "
	xSql = xSql & "FROM M_企業選択 "
	xSql = xSql & "	INNER JOIN M_企業仕入先 ON "
	xSql = xSql & "		(M_企業選択.仕入先CD = M_企業仕入先.仕入先CD AND M_企業選択.企業CD = M_企業仕入先.企業CD) "
	xSql = xSql & "WHERE M_企業選択.仕入先CD = " & aglngShiiresakiCd & " "
	If Request("selKigyo") <> "NOSELECT" Then
		xSql = xSql & " AND M_企業選択.企業CD = " & Request("selKigyo") & " "
	End If	
	xSql = xSql & "ORDER BY M_企業選択.企業CD"
	
	xResult = cfMkArraySearchData(xSql, agintKigyoDataCnt, agstrKigyoDataTbl, false)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetKigyo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetKigyoData = True
	
End Function
%>

<%
Function afGetMControlData()
'************************************************************************
'*  関数名　　: function afGetMControlData() 
'*  機能概要　: M_ｺﾝﾄﾛｰﾙ情報取得処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 19.7.30  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ
Dim xCnt
Dim xTbl()
apintReducedTaxFlg = 0 '軽減税率開始判定フラグの初期化

	afGetMControlData = False
			   
	xSql = ""
    xSql = xSql & " SELECT 軽減税率開始日"
    xSql = xSql & "        ,新消費税開始日"
    xSql = xSql & "        ,旧消費税率"
    xSql = xSql & "        ,新消費税率"
    xSql = xSql & "        ,旧軽減税率"
    xSql = xSql & "        ,新軽減税率"
    xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & " WHERE ID = 1"
	
    xResult = cfMkArraySearchData(xSql, xCnt, xTbl, false)
	Select Case xResult
        Case SQL_SUCCESS
            apstrStartDateReducedTaxRate = xTbl(0,0) 
            apstrReducedTaxRateYm = Left(apstrStartDateReducedTaxRate,7)
            apstrStartDateNewTaxRate = xTbl(1,0)
            apstrTaxRateOld = xTbl(2,0)
            apstrTaxRateNew  = xTbl(3,0)
            apstrReducedTaxRateOld = xTbl(4,0)
            apstrReducedTaxRateNew = xTbl(5,0)
            If apstrTaisyoYm >= apstrReducedTaxRateYm Then
                apintReducedTaxFlg = 1 '軽減税率開始後
            End If
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetMControlData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select

	afGetMControlData = True
	
End Function
%>

<%
Sub asErrorHTML(pPhase)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/18 Ver 001 新規作成  by 土井 
'************************************************************************
Dim xMsg

	If CInt(pPhase)<>99 Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(false, apstrSysDate)
		End If
	End If
	
	Select Case CInt(pPhase)
	Case 1
		xMsg = "検索データはありませんでした"
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
	'Satus表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
'HTML作成
%>

<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
		<strong><font color="red"><%=xMsg%></font></strong>
	</TD></TR>
	</TABLE>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.disabled=false;
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
//-->
</script>

<%
End Sub
%>
