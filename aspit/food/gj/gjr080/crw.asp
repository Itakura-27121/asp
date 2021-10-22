<%@ Language=VBScript %>
<%Option Explicit%>
<%Response.Buffer = TRUE%>
<%
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim aglngErrNum		'エラーNO
Dim agStrErrDes		'エラーメッセージ(ASPのエラー)
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="meisaicommon.asp" -->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  版数        : 009
'*  機能概要    : 納品明細書のプレビュー画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/24 Ver 001 版数を001とする  by 大谷
'*              : 2004/02/13 Ver 002 操作監視履歴作成処理追加  by toho大森
'*              : 2004/09/16 Ver 4.9.16 AR実行障害回避・レスポンス改善対応  by toho大森
'*              : 2004/11/22 Ver 4.11.22 AR2対応  by 山村
'*              : 2006/05/30 Ver 6.5.30 ﾚｲｱｳﾄ変更対応,SQLも見直し(ﾚｽﾎﾟﾝｽ改善)  by 山村
'*              : 2007/05/14 Ver 7.5.14 FAX業者は出荷確定済み時も入出荷予定伝票から取得するように変更  by yamamura
'*              : 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応  by katahira
'*              : 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 業者情報の出力選択を追加 by 鈴木
'*              : 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'*              : Rev 21.10.22 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
'■変数宣言
Dim apintErrCd			'エラーコード
Dim apstrSessionID		'セッションID
Dim apstrSysDate		'システム日付
Dim apintGyoshaCd		'ログオン業者CD
Dim apintGyoshaEigyoCd	'ログオン営業所CD
Dim apintKigyoCd		'ログオン企業CD
Dim agResWKTime
Dim apintKbn			'発注区分(3:FAX,4:未参加)
Dim apstrHacchuKbn()	'発注区分配列
Dim apintKidouFlg		'起動元ﾌﾗｸﾞ(0:仕入先起動 , 9:企業起動)
'前画面入力値
Dim apintHakkoKbn		'発行区分(0:発行 1:再発行 2:発行（ページ、日時設定時）
Dim apstrShukkabiF		'出荷日FROM
Dim apstrShukkabiT		'出荷日TO
Dim apintSelKigyoCd		'選択企業CD
Dim apintSelTenpoCd		'選択店舗CD
Dim apintSelKamokuCd	'選択科目CD
Dim apintSelShiireCd	'選択仕入先CD
Dim apstrOutputflg		'出力ﾌﾗｸﾞ
Dim apintHikaeInfo		'出力情報(控)
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>納品明細書　プレビュー</title>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function asCloseWin()
{
    top.window.close();
}

function ajButtonOn(){
	window.opener.parent.fraCommand.imgHakko.disabled=false;
	window.opener.parent.fraCommand.imgHakko.src="images/Hakko.gif";
	window.opener.parent.fraCommand.imgSaihakko.disabled=false;
	window.opener.parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
	if (<%=Request("hidHakkoKbn")%> == 1){
		window.opener.parent.fraMeisai.frmMeisai.btnUp[2].disabled=false;
	}
}

//-->
</script>
<%
	'主処理
	Call asMain
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆
	
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'セッション値、前画面引継ぎ値を取得
	apstrSessionID     = Session.SessionID
	apintKidouFlg      = Cint(Right(Trim(SESSION("PROCID")),1))
	If apintKidouFlg = 0 Then
		'仕入先ﾛｸﾞｲﾝ
		apintGyoshaCd      = CLng(Trim(Session("Wk_ComCd")))	'ログオン仕入先CD
		apintGyoshaEigyoCd = CInt(Trim(Session("Wk_BrcCd")))	'ログオン営業所CD
	Else
		'企業ﾛｸﾞｲﾝ
		apintGyoshaCd      = Request("hidSelShiireCd")			'(ログオン)仕入先CD
		apintGyoshaEigyoCd = 0									'(ログオン)営業所CD
		apintKigyoCd       = Clng(Trim(Session("Wk_ComCd")))	'ログオン企業CD
	End If
	
	apintHakkoKbn    = Request("hidHakkoKbn")		'発行区分
	apintSelKigyoCd	 = Request("selKigyo")		'企業CD
	apintSelShiireCd = Request("selShiire")		'仕入先CD
	apintSelTenpoCd	 = Request("selTenpo")		'店舗CD
	apintSelKamokuCd = Request("selKamoku")		'科目CD
	apstrOutputflg   = Request("hidOutput")		'出力ﾌﾗｸﾞ
	apintHikaeInfo   = Request("hidHikaeInfo")	'出力情報(控)
	
	'******* 進捗バー初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	'データベース接続
	If Not cfConnectDatabase() Then 
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ:" & err.Description, "Error", SESSION("PROCID"))
		apintErrCd = 99
		Call asDisplayMsg
		Exit Sub
	End If
	
	'操作監視履歴作成処理
	agResWKTime  = cfSetDatetime()
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, agResWKTime)
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'WK作成処理実行
	Call afCreateWk
	
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afCreateWk()
'************************************************************************
'*  関数名　　: Function afCreateWk() 
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2004/02/13 Ver 002 操作監視履歴作成処理追加  by toho大森
'*  　　　　　: 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応  by 片平
'*  　　　　　: 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*  　　　　　: 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'*		　　  : Rev 13.2.4 WITH (NOLOCK)追加 by 高木
'************************************************************************
Dim xSql
Dim apintShutsuryokuKbn	'出力区分
Dim agintRcdCnt
Dim xCnt
Dim xIdx
	
On Error Resume Next
	

	'------------------------------------
	'----- 仕入先発注区分取得 -----------
	'------------------------------------
	'SQL作成
	If apintGyoshaEigyoCd = 0 Then
		'仕入先(営業所無し)/企業ﾛｸﾞｲﾝ時
		xSql = "SELECT 仕入先CD,発注区分 FROM M_仕入先 WITH (NOLOCK) WHERE 仕入先CD IN (" & apintGyoshaCd & ")"
	Else
		'仕入先(営業所)ﾛｸﾞｲﾝ時
		xSql = "SELECT 仕入先CD,発注区分 FROM M_仕入先営業所 WITH (NOLOCK) WHERE 仕入先CD = " & apintGyoshaCd & " AND 営業所CD = " & apintGyoshaEigyoCd
	End If
	'SQL実行
	If (cfMkArraySearchData(xSql,xCnt,apstrHacchuKbn,false)<>SQL_SUCCESS) Then
		Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		apintErrCd = 2
		Call asDisplayMsg
		Exit Function
	End If

	'明細セット
	agintRcdCnt = 0
	if (apintHakkoKbn="0") then
	'【発行】
		apstrShukkabiF = cfFormatDate(Request("TaishoFrom_Year"),Request("TaishoFrom_Month"),Request("TaishoFrom_Day"))	'出荷日FROM
		apstrShukkabiT = cfFormatDate(Request("TaishoTo_Year"),Request("TaishoTo_Month"),Request("TaishoTo_Day"))		'出荷日TO
		apintShutsuryokuKbn = Request("selKbn")	'出力区分
		apstrSysDate = cfSetDatetime()      '作成日時
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)

		'------------------------------------------------
		'----- 仕入先ごとにSVJ_売上伝票の作成 -----------
		'------------------------------------------------
		'ワーク削除
		xSql = "DELETE FROM SVJ_売上伝票"
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 9
			Call asDisplayMsg
			Exit Function
		End If

		'ワーク作成
		agintRcdCnt = 0
		For xIdx = 0 To Ubound(apstrHacchuKbn,2)
			'SQL作成
			If Not(afWorkInsertSql(apstrOutputflg,apintShutsuryokuKbn,apstrHacchuKbn(1,xIdx),1,apintKidouFlg,apstrHacchuKbn(0,xIdx),xSql)) Then 
				Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp)内afWorkInsertSql:SQL文作成失敗 " & Err.Description, "Error", SESSION("PROCID"))
				apintErrCd = 9
				Call asDisplayMsg
				Exit Function
			End If
			'SQL実行
			objConn.execute xSql,xCnt
			If err<>0 Then
				Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintErrCd = 9
				Call asDisplayMsg
				Exit Function
			End If
			agintRcdCnt = agintRcdCnt + xCnt
		Next
		'作成ﾃﾞｰﾀ件数ﾁｪｯｸ
		If Clng(agintRcdCnt)=0 Then	
			apintErrCd = 2
			Call asDisplayMsg
			Exit Function
		End If
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)

		If apintKidouFlg = 0 Then
		'-------------------------------------------------------
		'----- 仕入先ﾛｸﾞｲﾝ時   売上伝票/入出荷伝票 更新 --------
		'-------------------------------------------------------

			'売上伝票（伝票発行区分）更新
			xSQL = "UPDATE S_売上伝票HF "
			xSQL = xSQL & "SET	S_売上伝票HF.伝票発行区分 = 1 "
			xSQL = xSQL & "WHERE S_売上伝票HF.仕入先CD=" & apintGyoshaCd & " "
			xSQL = xSQL & "AND   S_売上伝票HF.仕入先営業所CD=" & apintGyoshaEigyoCd & " "
			if (apintSelKigyoCd<>"NOSELECT") then
				xSQL = xSQL & "AND S_売上伝票HF.企業CD = " & apintSelKigyoCd & " "
			end if
			if (apintSelKamokuCd <> "NOSELECT") then
				xSQL = xSQL & "AND S_売上伝票HF.科目CD = " & apintSelKamokuCd & " "
			end if
			if (apintSelTenpoCd <> "NOSELECT") then
				xSQL = xSQL & "AND S_売上伝票HF.店舗CD = " & apintSelTenpoCd & " "
			end if
			xSQL = xSQL & "AND	 S_売上伝票HF.売上日  BETWEEN '" & apstrShukkabiF & "' AND '" & apstrShukkabiT & "' "
			xSQL = xSQL & "AND	 S_売上伝票HF.伝票発行区分=" & apintHakkoKbn & " "

			objConn.execute xSQL
			if err<>0 then
				apintErrCd = 99
				call asDisplayMsg
				Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				exit function
			end if

			'******* 進捗バー +1 *******
			Call csSetPGSTATUS_Bar(1)

			'入出荷予定伝票（伝票発行区分）更新
			IF (apintShutsuryokuKbn=0) then	'確定分のみ
				xSQL = "UPDATE S_入出荷予定伝票HF"
				xSQL = xSQL & " SET	S_入出荷予定伝票HF.伝票発行区分 = 1 "
				xSQL = xSQL & "WHERE S_入出荷予定伝票HF.仕入先CD=" & apintGyoshaCd & " "
				xSQL = xSQL & "AND   S_入出荷予定伝票HF.仕入先営業所CD=" & apintGyoshaEigyoCd & " "
				if (apintSelKigyoCd<>"NOSELECT") then
					xSQL = xSQL & "AND S_入出荷予定伝票HF.企業CD = " & apintSelKigyoCd & " "
				end if
				if (apintSelKamokuCd <> "NOSELECT") then
					xSQL = xSQL & "AND S_入出荷予定伝票HF.科目CD = " & apintSelKamokuCd & " "
				end if
				if (apintSelTenpoCd <> "NOSELECT") then
					xSQL = xSQL & "AND S_入出荷予定伝票HF.店舗CD = " & apintSelTenpoCd & " "
				end if
				xSQL = xSQL & "AND	 S_入出荷予定伝票HF.精算仕入日 BETWEEN '" & apstrShukkabiF & "' AND '" & apstrShukkabiT & "' "
				xSQL = xSQL & "AND	 S_入出荷予定伝票HF.伝票発行区分=" & apintHakkoKbn & " "
				xSQL = xSQL & "AND	 S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 "

				objConn.execute xSQL
				if err<>0 then
					apintErrCd = 99
					call asDisplayMsg
					Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					exit function
				end if
			ELSE							'全て
				xSQL = "UPDATE S_入出荷予定伝票HF "
				xSQL = xSQL & "SET	S_入出荷予定伝票HF.伝票発行区分 = 1 "
				xSQL = xSQL & "WHERE S_入出荷予定伝票HF.仕入先CD=" & apintGyoshaCd & " "
				xSQL = xSQL & "AND   S_入出荷予定伝票HF.仕入先営業所CD=" & apintGyoshaEigyoCd & " "
				if (apintSelKigyoCd<>"NOSELECT") then
					xSQL = xSQL & "AND S_入出荷予定伝票HF.企業CD = " & apintSelKigyoCd & " "
				end if
				if (apintSelKamokuCd <> "NOSELECT") then
					xSQL = xSQL & "AND S_入出荷予定伝票HF.科目CD = " & apintSelKamokuCd & " "
				end if
				if (apintSelTenpoCd <> "NOSELECT") then
					xSQL = xSQL & "AND S_入出荷予定伝票HF.店舗CD = " & apintSelTenpoCd & " "
				end if
				xSQL = xSQL & "AND	 S_入出荷予定伝票HF.精算仕入日 BETWEEN '" & apstrShukkabiF & "' AND '" & apstrShukkabiT & "' "
				xSQL = xSQL & "AND	 S_入出荷予定伝票HF.伝票発行区分=" & apintHakkoKbn & " "
	
				objConn.execute xSQL
				if err<>0 then
					apintErrCd = 99
					call asDisplayMsg
					Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					exit function
				end if
			END if

		Else
		'------------------------------------------
		'----- 企業ﾛｸﾞｲﾝ時   倉庫伝票 登録 --------
		'------------------------------------------

			'倉庫伝票  削除
			xSql = " DELETE S_倉庫伝票F"
			xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
			xSql = xSql & "   AND 企業伝票番号 IN "
			xSql = xSql & "       (SELECT 伝票番号"
			xSql = xSql & "          FROM SVJ_売上伝票 WITH (NOLOCK)"
			xSql = xSql & "         WHERE SESSIONID='" & apstrSessionID & "'"
			xSql = xSql & "           AND 作成日時='" & apstrSysDate & "'"
			xSql = xSql & "         GROUP BY 伝票番号)"
			objConn.execute xSql
			If err<>0 Then
				apintErrCd = 99
				Call asDisplayMsg
				Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If

			'******* 進捗バー +1 *******
			Call csSetPGSTATUS_Bar(1)

			'倉庫伝票  登録
			xSql = " INSERT INTO S_倉庫伝票F"
			xSql = xSql & " SELECT " & apintKigyoCd & " AS 企業CD"
			xSql = xSql & "       ,伝票番号"
			xSql = xSql & "       ,1 AS 伝票発行区分"
			xSql = xSql & "       ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID"
			xSql = xSql & "       ,'" & cfSetDatetime & "' AS 作成日時"
			xSql = xSql & "   FROM SVJ_売上伝票 WITH (NOLOCK)"
			xSql = xSql & "  WHERE SESSIONID='" & apstrSessionID & "'"
			xSql = xSql & "    AND 作成日時='" & apstrSysDate & "'"
			xSql = xSql & "  GROUP BY 伝票番号"
			objConn.execute xSql
			If err<>0 Then
				apintErrCd = 99
				Call asDisplayMsg
				Call csOutputLogTxt(Err.Number, "afCreateWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
		
		End If

		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)
	
	Else
		'【再発行】or【発行】（ページ、日時設定時）
		apstrShukkabiF      = Request("hidShukkabiF")		'出荷日FROM
		apstrShukkabiT      = Request("hidShukkabiT")		'出荷日TO
		apintShutsuryokuKbn = Request("hidShutsuryokuKbn")	'出力区分
		apstrSysDate        = Request("hidSysTime")
	End If
	
	'---------------------------
	'----- レポート出力 --------
	'---------------------------
	Call afOpenRpt
	
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/11/18 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応  by 片平
'*  　　　　　: 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*		　　  : Rev 13.2.4 WITH (NOLOCK)追加 by 高木
'************************************************************************
	Dim xSql
	Dim xobjSvf

On error Resume next
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)

	xSql = "SELECT *"
	xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,企業CD),8) + RIGHT('00000000' + CONVERT(VARCHAR,伝票番号),8) AS 改ページキー  "
	xSql = xSql & ",CASE WHEN FCｵｰﾅｰ企業優先ﾌﾗｸﾞ = '1' THEN (CASE WHEN FCｵｰﾅｰ企業CD = '0' THEN 企業CD ELSE ISNULL(FCｵｰﾅｰ企業CD,企業CD) END) ELSE 企業CD END AS 表示企業CD"
	xSql = xSql & ",CASE WHEN FCｵｰﾅｰ企業優先ﾌﾗｸﾞ = '1' THEN (CASE WHEN FCｵｰﾅｰ企業CD = '0' THEN 企業名 ELSE ISNULL(FCｵｰﾅｰ企業名,企業名) END) ELSE 企業名 END AS 表示企業名"
	xSql = xSql & " FROM SVJ_売上伝票 WITH (NOLOCK)" 
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql & "   AND 選択ﾌﾗｸﾞ=1"
	xSql = xSql & " ORDER BY 企業CD,伝票番号,納品日,行番号"

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gjr080.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	If apintHikaeInfo <> "" Then
		xobjSvf.AddItemAssign "出力情報" , apintHikaeInfo
	End If
	xobjSvf.AddItemAssign "起動元ﾌﾗｸﾞ" , Cstr(apintKidouFlg)
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<script language="javascript">
<!--
ajButtonOn();
opener.parent.fraKensaku.frmKensaku.hidSysTime.value="<%=apstrSysDate%>";
opener.parent.fraKensaku.frmKensaku.hidSessionId.value="<%=apstrSessionID%>";
//-->
</script>
<%
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, agResWKTime)
		End If
		
		If (apintHakkoKbn="0") Or (apintHakkoKbn="2") Then
			Call SendActiveXHTML_PDF(true,"opener.parent.fraCommand.afFrmInfo(2);")
		Else
			Call SendActiveXHTML_PDF(true,"opener.parent.fraMeisai.afPreview();")
		End If
	Else
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()
%>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
</body> 
<%
End Function
%>

<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg

	Select Case apintErrCd
		Case 1
			xMsg = "該当データはありませんでした"
		Case 2
			xMsg = "検索データがありません"
		Case 9
			xMsg = "データベースエラー(管理者に問い合わせてください)"
		Case 99
			xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select	

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		call cfSrchWriteEndLog(False, agResWKTime)
	End If
	
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<body onload="ajButtonOn()">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
			<font color="red"><strong><%= xMsg%></strong></font><p>
			<form target="RptFrame">
				<input type="button" value="閉じる" style="height:25px; width:80px" onclick="asCloseWin();">
			</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>
