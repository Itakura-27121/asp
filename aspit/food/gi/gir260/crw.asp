<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt


'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 002
'*  機能概要　　　:プレビュー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*　　　　　　　　: 2010/04/16 Rev 10.4.16 SVF帳票対応  by といの
'*                : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">

<script language="javascript">
<!--  
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn()
{
	window.opener.parent.fraCommand.imgKensaku.disabled=false;
	window.opener.parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
  
function asCloseWin()
    {
        top.window.close();
    }
-->
</script>
<%

Dim agintError
Dim agstrSQL
Dim aglngKigyoCD
Dim agintKokyakuCD
Dim agintHoujinKojin
Dim agintBirthFY
Dim agintBirthFM
Dim agintBirthFD
Dim agstrBirthFrom
Dim agintBirthTY
Dim agintBirthTM
Dim agintBirthTD
Dim agstrBirthTo
Dim agintSeibetu
Dim agintSetai
Dim agintKinenFY
Dim agintKinenFM
Dim agintKinenFD
Dim agstrKinenFrom
Dim agintKinenTY
Dim agintKinenTM
Dim agintKinenTD
Dim agstrKinenTo
Dim agintTanjyoM
Dim agintKokyakukbn
Dim agintTantosyaCD
Dim agstrJyusyo
Dim agintTenpoCD
Dim agintSaishinY
Dim agintSaishinM
Dim agintSaishinD
Dim agstrSaishin
Dim aglngKaisu
Dim aglngKingaku
Dim aglngNinzu
Dim agintR
Dim agintF
Dim agintM
Dim agintRFM
Dim agTemp
Dim agarrtemp()
Dim agstrSyuturyokuKensu
Dim agintSort
Dim agintASort
Dim agintKaishiichi
Dim agintRaiten
Dim agintKokyakuTenpo
Dim agstrSysDate
Dim aglngRecCnt

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*            : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

    'データ取得時アクセスログの出力
    Call csWriteAccessLog("DM発行")

	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus = 20
	Call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆


	
	aglngKigyoCD = Session("wk_ComCD") 
	agintKokyakuCD = request("txtKokyakuCD")
	agintHoujinKojin = request("selHoujinKojin")
	if request("selFromNengo") <> "" then
		agintBirthFY = request("hidBirthYearFrom")
		agintBirthFM = request("selBirthMonthFrom")
		agintBirthFD = request("selBirthDayFrom")
		agstrBirthFrom = cstr(right("0000" & agintBirthFY,4)) & "/" & cstr(right("00" & agintBirthFM,2)) & "/" & cstr(right("00" & agintBirthFD,2))
	end if
	if request("selToNengo") <> "" then
		agintBirthTY = request("hidBirthYearTo")
		agintBirthTM = request("selBirthMonthTo")
		agintBirthTD = request("selBirthDayTo")
		agstrBirthTo = cstr(right("0000" & agintBirthTY,4)) & "/" & cstr(right("00" & agintBirthTM,2)) & "/" & cstr(right("00" & agintBirthTD,2))
	end if
	agintSeibetu = request("selSeibetu")
	agintSetai = request("selSetai")
	
	agintKinenFM = request("selKinenMonthFrom")
	agintKinenFD = request("selKinenDayFrom")
	agstrKinenFrom = cstr(right("00" & agintKinenFM,2)) & "/" & cstr(right("00" & agintKinenFD,2))
	agintKinenTM = request("selKinenMonthTo")
	agintKinenTD = request("selKinenDayTo")
	agstrKinenTo = cstr(right("00" & agintKinenTM,2)) & "/" & cstr(right("00" & agintKinenTD,2))
	
	agintTanjyoM = request("selTanjyoMonth")
	'agintKokyakuKbn = request("selKokyakukbn")
	agintTantosyaCD = request("txtTantosyaCD")
	agstrJyusyo = request("txtJyusyo")
	agintTenpoCD = request("selTenpo")
	agintSaishinY = request("selSaishinYear")
	agintSaishinM = request("selSaishinMonth")
	agintSaishinD = request("selSaishinDay")
	agstrSaishin = cstr(right("0000" & agintSaishinY,4)) & "/" & cstr(right("00" & agintSaishinM,2)) & "/" & cstr(right("00" & agintSaishinD,2))
	aglngKaisu = request("txtKaisu")
	aglngKingaku = request("txtKingaku")
	aglngNinzu = request("txtNinzu")
	agintR = request("selRrank")
	agintF = request("selFrank")
	agintM = request("selMrank")
	agintRFm = request("selRFMrank")
	
	agintSort = request("hidSyuturyoku")
	agstrSyuturyokuKensu = request("hidKensu")
	agintASort = request("hidSort")
	
	agintRaiten = request("selDaisyo")
	
	agintKaishiichi = request("selPrint")
	agintKokyakuTenpo = request("selKokyakuTenpo")
		
	agstrSysDate = cfSetDatetime()

	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	Call cfConnectDatabase
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		call cfSrchWriteLog(False, agstrSysDate)
	End If

	'******* 進捗バー  *******
	call csSetPGSTATUS_Bar(10)
	
	if afSetSQL = false then 
		call asDisableFalse
		call cfCloseDatabase
		exit sub	
	end if

	'******* 進捗バー  *******
	call csSetPGSTATUS_Bar(5)

		
	if afOpenRpt = false then
		call asDisableFalse
		call cfCloseDatabase
		exit sub
	end if
	
end sub

function afSetSQL()
'************************************************************************
'*  関数名　　: function afSetSQL() 
'*  版数　　　: 002
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*　　　　　　: 2010/04/16 Rev 10.4.16 SVF帳票対応  by といの
'************************************************************************
Dim apSelect
Dim xSQL

	afSetSQL = false

 on error resume next

	xSQL = "insert into SVI_DM("
	xSQL = xSQL & " SESSIONID,"
	xSQL = xSQL & " 作成日時,"
	xSQL = xSQL & " 企業CD,"
	xSQL = xSQL & " 顧客CD,"
	xSQL = xSQL & " 郵便番号,"
	xSQL = xSQL & " 住所,"
	xSQL = xSQL & " 会社名,"
	xSQL = xSQL & " 役職,"
	xSQL = xSQL & " 氏名,"
	xSQL = xSQL & " 印字開始位置)"
	xSQL = xSQL & " select "
	xSQL = xSQL & "'" & Session.SessionID & "',"	'ｾｯｼｮﾝID
	xSQL = xSQL & "'" & agstrSysDate      & "',"	'作成日時
	xSQL = xSQL & "'" & aglngKigyoCD      & "',"	'企業CD
 	xSQL = xSQL & "I_顧客.顧客CD," 
	xSQL = xSQL & "I_顧客.郵便番号," 
	xSQL = xSQL & "I_顧客.住所," 
	xSQL = xSQL & "I_顧客.会社名," 
	xSQL = xSQL & "I_顧客.役職," 
	xSQL = xSQL & "I_顧客.氏名," 
	xSQL = xSQL & "'" & agintKaishiichi & "'" 
	xSQL = xSQL & " from I_顧客 left join I_顧客実績 "
	xSQL = xSQL & " left join M_店舗 on I_顧客実績.企業CD = M_店舗.企業CD and I_顧客実績.来店店舗 = M_店舗.店舗CD"
	xSQL = xSQL & " on I_顧客.企業CD = I_顧客実績.企業CD and I_顧客.店舗CD = I_顧客実績.店舗CD and I_顧客.顧客CD = I_顧客実績.顧客CD "
	xSQL = xSQL & " left join M_社員 on I_顧客.企業CD = M_社員.企業CD AND I_顧客.担当者CD = M_社員.社員CD "
	xSQL = xSQL & " where I_顧客.企業CD = " & aglngKigyoCD

	if agintKokyakuCD <> "" then
		xSQL = xSQL & " AND I_顧客.顧客CD = " & agintKokyakuCD
	end if
	if agintHoujinKojin <> 0 then
		xSQL = xSQL & " AND I_顧客.法人個人区分 = " & agintHoujinKojin
	end if
	if IsDate(agstrBirthFrom) = true and request("txtBirthYearFrom") <> "" then
		xSQL = xSQL & " AND I_顧客.生年月日 >= '" & agstrBirthfrom & "'"
	end if
	if IsDate(agstrBirthTo) = true and request("txtBirthYearTo") <> "" then
		xSQL = xSQL & " AND I_顧客.生年月日 <= '" & agstrBirthTo & "'"
	end if
	if agintSeibetu <> "NOSELECT" then
		xSQL = xSQL & " AND I_顧客.性別 = " & agintSeibetu
	end if
	if agintSetai <> 0 then
		xSQL = xSQL & " AND I_顧客.世帯主区分 = " & agintSetai
	end if
	
	if agstrKinenFrom <> "00/00" then
		xSQL = xSQL & " AND I_顧客.記念日 >= '" & agstrKinenFrom & "'"
	end if
	if agstrKinenTo <> "00/00" then
		xSQL = xSQL & " AND I_顧客.記念日 <= '" & agstrKinenTo & "'"
	end if
	
	if agintTanjyoM <> 0 then
		xSQL = xSQL & " AND I_顧客.生年月日 LIKE '%/" & right("00" & agintTanJyoM,2) & "/%'"
	end if
	'if agintKokyakuKbn <> "NOSELECT" then
	'	xSQL = xSQL & " AND I_顧客.顧客区分 = " & agintKokyakuKbn
	'end if
	if agintTantosyaCD <> "" then
		xSQL = xSQL & " AND I_顧客.担当者CD = " & agintTantosyaCD
	end if
	if agintKokyakuTenpo <> "NOSELECT" then
		xSQL = xSQL & " AND I_顧客.店舗CD = "  & agintKokyakuTenpo
	end if
	if agstrJyusyo <> "" then
		xSQL = xSQL & " AND I_顧客.住所 LIKE '%" & agstrJyusyo & "%'"
	end if
	if agintTenpoCD <> "NOSELECT" then
		xSQL = xSQL & " AND I_顧客実績.店舗CD = " & agintTenpoCD
	end if
	
	if IsDate(agstrSaishin) = true then
		if agintRaiten = 0 then
			xSQL = xSQL & " AND I_顧客実績.来店日 < '" & agstrSaishin & "'"
		else
			xSQL = xSQL & " AND I_顧客実績.来店日 >= '" & agstrSaishin & "'"
		end if
	end if
		
	if aglngKaisu <> "" then
		xSQL = xSQL & " AND I_顧客実績.回数 >= " & aglngKaisu
	end if
	if aglngKingaku <> "" then
		xSQL = xSQL & " AND I_顧客実績.金額 >= " & aglngKingaku
	end if
	if aglngNinzu <> "" then
		xSQL = xSQL & " AND I_顧客実績.来店人数累計 >= " & aglngNinzu
	end if
	if agintR <> 0 then
		xSQL = xSQL & " AND I_顧客実績.Rﾗﾝｸ >= " & agintR
	end if
	if agintF <> 0 then
		xSQL = xSQL & " AND I_顧客実績.Fﾗﾝｸ >= " & agintF
	end if
	if agintM <> 0 then
		xSQL = xSQL & " AND I_顧客実績.Mﾗﾝｸ >= " & agintM
	end if
	if agintRFm <> 0 then
		xSQL = xSQL & " AND I_顧客実績.RFM総合ﾗﾝｸ >= " & agintRFM
	end if
	
 	xSQL = xSQL & " AND I_顧客.DM区分 = 1 "

	objConn.execute xSQL,aglngRecCnt
	if ERR.NUMBER = 0 then
		if aglngRecCnt = 0 then
			asDataNoneHTML
			exit function
		end if
	else
		call csOutputLogTxt(err.number, "afSetSQL(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gir260")
		call asErrorHTML(1)
		exit function
	end if


	'印刷開始位置補正がある場合、空白出力用のデータを挿入
	if agintKaishiichi > 0 then
		Dim xIdx
		'個数分の空データ挿入
		for xIdx = 0 to (agintKaishiichi - 1)
			'SQL文作成
			xSQL = ""
			xSQL = "insert into SVI_DM	("
			xSQL = xSQL & " SESSIONID,"
			xSQL = xSQL & " 作成日時,"
			xSQL = xSQL & " 企業CD,"
			xSQL = xSQL & " 顧客CD,"
			xSQL = xSQL & " 郵便番号,"
			xSQL = xSQL & " 住所,"
			xSQL = xSQL & " 会社名,"
			xSQL = xSQL & " 役職,"
			xSQL = xSQL & " 氏名,"
			xSQL = xSQL & " 印字開始位置)"
			xSQL = xSQL & " VALUES ("
			xSQL = xSQL & "'" & Session.SessionID & "',"	'ｾｯｼｮﾝID
			xSQL = xSQL & "'" & agstrSysDate      & "',"	'作成日時
			xSQL = xSQL & "'" & aglngKigyoCD      & "',"	'企業CD
			xSQL = xSQL & "'" & xIdx & "',"					'顧客CD
			xSQL = xSQL & "'',"								'郵便番号
			xSQL = xSQL & "'',"								'住所
			xSQL = xSQL & "'',"								'会社名
			xSQL = xSQL & "'',"								'役職
			xSQL = xSQL & "'',"								'氏名
			xSQL = xSQL & "'" & agintKaishiichi & "')"		'印字開始位置
			
			'SQL実行
			objConn.execute xSQL, aglngRecCnt
			if Err.Number <> 0 then
				if PG_KANSHI="ON" then
					call cfSrchWriteEndLog(True, agstrSysDate)
				end if
				call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", "gir260")
				call cfCloseDatabase
				call asErrorHTML(1)
				exit function
			end If
		next
	end If

	afSetSQL = true
	
end function


function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 002
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*　　　　　　: 2010/04/16 Rev 10.4.16 SVF帳票対応  by といの
'*            : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	Dim xSql
	Dim xobjSvf				'帳票エンジン
	
On Error Resume Next

	afOpenRpt = False

	'SVF帳票作成
	'★★★★ここから★★★★★

		'SQL文作成	
		xSQL = ""
		xSQL = xSQL & "SELECT *"
		xSQL = xSQL & "     , '00000000000' AS 改ページキー"
		xSQL = xSQL & "  FROM SVI_DM"
		xSQL = xSQL & " WHERE SESSIONID = '" & Session.SessionID & "'"	'ｾｯｼｮﾝID
		xSQL = xSQL & "   AND 作成日時  = '" & agstrSysDate		 & "'"
		xSQL = xSQL & " ORDER BY"
		xSQL = xSQL & " 企業CD"
		xSQL = xSQL & ",顧客CD"
		xSQL = xSQL & ",郵便番号"

		'帳票データの存在チェック
		Select Case csIsReportDataExist(xSQL, false)
			Case SQL_NG
				'SQLエラー
				call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gir260")
				CALL asErrorHTML(1)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				asDataNone_HTML
				Exit Function
		End Select

		'帳票エンジンのオブジェクト生成
		Set xobjSvf = New SvfAccessor

		'レイアウトファイル名
		xobjSvf.pLayoutFileName = "gir260.xml"
		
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
			Call cfSrchWriteEndLog(True, agstrSysDate)
		End If
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
				
		'帳票表示HTMLの生成
		If bRunSuccess Then
			Call SendActiveXHTML_PDF(true,"")
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccess("DM発行")
		Else
			Call SendRunReportError()
		End If

		Call CloseAndCleanup()
	
		afOpenRpt = True

	'★★★★ここまで★★★★★

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

	
end function
%>

<%
Sub asDisableFalse()
'************************************************************************
'*  関数名　　: Sub asDisableFalse() 
'*  版数　　　: 001
'*  機能概要　: ﾌﾟﾚﾋﾞｭｰdisable=false
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/16 Ver 001 版数を001とする  by といの
'************************************************************************

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
end sub
%>

<%
Sub asDataNoneHTML()
'************************************************************************
'*  関数名　　: Sub asDataNone_HTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'************************************************************************

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'HTML作成
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red" size=3 >該当データはありませんでした</font></strong>
	<p>
	<form target="RptFrame" id=form1 name=form1>
	<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/16 Rev 10.4.16 新規作成 by 樋野
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'エラー分別
	Select Case apintError
		Case 0
			apstrMsg = "検索データはありませんでした"
		Case 1
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

%>
<SCRIPT language="javascript">
<!--
ajPrevOn();
//-->
</SCRIPT>
<BODY>
<TABLE width="100%" height="100%">
	<TR align="center" >
		<TD align=center>
			<STRONG><FONT color="red" size=3 ><% = apstrMsg %></FONT></STRONG></TD>
	</TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub
%>