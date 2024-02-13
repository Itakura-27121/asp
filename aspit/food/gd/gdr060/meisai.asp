<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索結果表示
'*  備考        :
'*  更新履歴    : 2006/01/17 Ver 001 版数を001とする  by toho大森
'*              : 2009/04/24 Rev 9.4.24 アスピット請求改善 by 田中
'*              : 2011/05/30 Rev 11.5.30 Web発行ﾁｪｯｸ時に個別設定が加味されていなかったﾊﾞｸﾞ修正 by 土井
'*              : Rev 15.7.22 No.15_024 請求業務改善対応 by 森川
'*              : Rev 15.8.19 No.15_024 請求業務改善(二次) 検索条件追加、請求マスタ履歴保持対応 by 森川
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.6.16  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'*              : Rev 23.07.26 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) by 山下
'*              : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************

    Dim apintErrCd		'エラーコード
	
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdCnt			'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	
	'前画面入力値
	Dim apintSelDispKbn		        '選択表示区分(3：企業 2：業者 6：ﾒｰｶｰ)
	Dim apstrSelYM_From		        '選択請求年月FROM
	Dim apstrSelYM_To		        '選択請求年月TO
	Dim apstrInKigyoCd_From	        '入力コードFROM
	Dim apstrInKigyoCd_To	        '入力コードTO
    Dim apstrTenpoCd_From           '入力店舗/営業所コードFROM
    Dim apstrTenpoCd_To             '入力店舗/営業所コードTo
	Dim apstrInSeiNo_From	        '入力請求書番号FROM
	Dim apstrInSeiNo_To		        '入力請求書番号TO
	Dim apstrInKigyoNM		        '入力企業名称
	Dim apintSelDispNum		        '選択表示件数
	Dim apintZeroFlg		        '０円を含む
	Dim apintZeroNomiFlg	        '０円のみ
	Dim apintWebFukumuFlg	        'WEB発行含む
	Dim apintWebNomiFlg		        'WEB発行のみ
    Dim apintDifferenceOfDepositFlg '入金差異ありのみ
    Dim apintAutomaticWithdrawalFlg '自動引落分のみ
    Dim apintBankTransferFlg        '振込のみ
    Dim apintCahngeMstFlg           '請求マスタに変更ありのみ
    Dim apstrMstChangeKikan_From    '請求マスタ変更期間(From)
    Dim apstrMstChangeKikan_To      '請求マスタ変更期間(To)
	Dim apintYusenzyuni		        '優先順位
	Dim apstrInvoiceStartDate       '[M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日]
	Dim apZeroSeikyuSyoStopMonth	'ゼロ円請求書発行停止年月
	
	
	Dim apWkTime
	
	Dim apRcdNum
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

var Win;

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}

function ajButtonOn()
{
	parent.fraCommand.imgHakko.removeAttribute("disabled");
	parent.fraCommand.imgHakko.src="images/hakko.gif";
	parent.fraCommand.imgSaihakko.removeAttribute("disabled");
	parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
}

function ajPopWin(jNo, jSimeID, apWkTime, apCallProgramId)
{
	var SimeYM;
	
	//締IDから対象年月を編集：2桁目～6桁分[例：220051231]
	SimeYM = jSimeID.substr(1,4);
	SimeYM = SimeYM + '/' + jSimeID.substr(5,2);

	asWindowChk();
	Win = window.open('../gdf020/pop.asp?hidNo='+jNo+'&hidKbn='+<%=Request("rdoKbn") %>+'&hidMonth='+SimeYM+'&apWkTime='+apWkTime+'&apCallProgramId='+apCallProgramId,'winMeisai','Width=600,Height=710,toolbar=no,menubar=no,scrollbars=1,status=no,location=no,resizable=yes');
	Win.moveTo(0,0);
}

-->
</script>
</head>
<%

	Call csGetCookie
	
	'メイン
	Call asMain

	Call cfCloseDataBase
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆
	
	
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*            : Rev 15.7.22 請求業務改善対応 by 森川
'*            : Rev 15.8.19 請求業務改善（二次）検索条件追加、請求マスタ履歴保持対応 by 森川
'*            : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'******* 進捗バー 初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	
	'前画面からの引継値を取得
	apintSelDispKbn     = CInt(Trim(CStr(Request("rdoKbn"))))	'企業区分(3：企業 2：業者 6：ﾒｰｶｰ)
	apstrSelYM_From     = Trim(CStr(Request("hidSeiYMF")))		'請求対象月FROM
	If apstrSelYM_From = "" Then
		apstrSelYM_From = Trim(CStr(Request("TaishoFrom_Year"))) & "/" & Trim(CStr(Request("TaishoFrom_Month")))
	End If
	apstrSelYM_To       = Trim(CStr(Request("hidSeiYMT")))		'請求対象月TO
	If apstrSelYM_To = "" Then
		apstrSelYM_To = Trim(CStr(Request("TaishoTo_Year")))   & "/" & Trim(CStr(Request("TaishoTo_Month")))
	End If
	apstrInKigyoCd_From = Trim(CStr(Request("txtFrom")))		'開始企業CD
	apstrInKigyoCd_To   = Trim(CStr(Request("txtTo")))			'終了企業CD
    If apstrInKigyoCd_From = "" And apstrInKigyoCd_To <> "" Then
        apstrInKigyoCd_From = apstrInKigyoCd_To
    ElseIf apstrInKigyoCd_From <> "" And apstrInKigyoCd_To = "" Then
        apstrInKigyoCd_To = apstrInKigyoCd_From
    End If
    
    If apintSelDispKbn = 6 Then
        'ﾒｰｶｰを検索した場合、店舗コードの入力を無視する
        apstrTenpoCd_From = ""
        apstrTenpoCd_To = ""
    Else
        apstrTenpoCd_From   = Trim(CStr(Request("txtTenpoEigyoshoCDFrom"))) '開始店舗CD    
        apstrTenpoCd_To     = Trim(CStr(Request("txtTenpoEigyoshoCDTo")))   '終了店舗CD
        If apstrTenpoCd_From = "" And apstrTenpoCd_To <> "" Then
            apstrTenpoCd_From = apstrTenpoCd_To
        ElseIf apstrTenpoCd_From <> "" And apstrTenpoCd_To = "" Then
            apstrTenpoCd_To = apstrTenpoCd_From
        End If
    End If
    
	
    apstrInSeiNo_From   = Trim(CStr(Request("txtSeiNoFrom")))	'開始請求書番号
	apstrInSeiNo_To     = Trim(CStr(Request("txtSeiNoTo")))		'終了請求書番号
    If apstrInSeiNo_From = "" And apstrInSeiNo_To <> "" Then
        apstrInSeiNo_From = apstrInSeiNo_To
    ElseIf apstrInSeiNo_From <> "" And apstrInSeiNo_To = "" Then
        apstrInSeiNo_To = apstrInSeiNo_From
    End If

	apstrInKigyoNM      = Trim(CStr(Request("txtKana")))		'企業名称
	
	if Trim(CStr(Request("chkZero"))) = "on" then				'０円を含む
		apintZeroFlg	= "1"
	else
		apintZeroFlg	= "0"
	end if
	if Trim(CStr(Request("chkZeroNomi"))) = "on" then			'０円のみ
		apintZeroNomiFlg	= "1"
	else
		apintZeroNomiFlg	= "0"
	end if
	if Trim(CStr(Request("chkWebHakkouFukumu"))) = "on" then	'WEB発行含む
		apintWebFukumuFlg	= "1"
	else
		apintWebFukumuFlg	= "0"
	end if
	if Trim(CStr(Request("chkWebHakkouNomi"))) = "on" then		'WEB発行のみ
		apintWebNomiFlg		= "1"
	else
		apintWebNomiFlg		= "0"
	end if

    if Trim(CStr(Request("chkChangeMst"))) = "on" then          '請求マスタに変更ありのみ
		apintCahngeMstFlg		= "1"
	else
		apintCahngeMstFlg		= "0"
	end if
    apstrMstChangeKikan_From = Trim(CStr(Request("MstChangeKikanFrom_Year"))) & "/" & Trim(CStr(Request("MstChangeKikanFrom_Month"))) & "/" & Trim(CStr(Request("MstChangeKikanFrom_Day"))) '変更期間（From）
    apstrMstChangeKikan_To   = Trim(CStr(Request("MstChangeKikanTo_Year"))) & "/" & Trim(CStr(Request("MstChangeKikanTo_Month"))) & "/" & Trim(CStr(Request("MstChangeKikanTo_Day"))) '変更期間（To）

    if Trim(CStr(Request("chkDifferenceOfDeposit"))) = "on" then    '入金差異ありのみ
		apintDifferenceOfDepositFlg		= "1"
	else
		apintDifferenceOfDepositFlg		= "0"
	end if

    if Trim(CStr(Request("chkAutomaticWithdrawal"))) = "on" then    '自動引落分のみ
		apintAutomaticWithdrawalFlg		= "1"
	else
		apintAutomaticWithdrawalFlg		= "0"
	end if

    if Trim(CStr(Request("chkBankTransfer"))) = "on" then    '振込のみ
		apintBankTransferFlg		= "1"
	else
		apintBankTransferFlg		= "0"
	end if

	apintYusenzyuni		= Trim(CStr(Request("rdoYusenzyuni")))	'優先順位
	
	
	apintSelDispNum     = CInt(Trim(CStr(Request("selHyoujiKensuList"))))
	apRcdNum            = Request("hidRecNum")
	apWkTime            = Request("hidWkTime")
	If apWkTime = "" Or Request("hidHakkoKbn") = "0" Then
		apWkTime = cfSetDatetime()
	End If
	apZeroSeikyuSyoStopMonth = Request("hidZeroSeikyuSyoStopMonth")

	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gdr060")
		apintErrCd = 99
		Call csSetPGSTATUS_F()
		Call asMsgHTML()
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'ワークデータの更新処理
	Select Case Request("hidPhase")
		Case "1", "2"
			'ページ移動時、プレビュー押下時
			If Not afUpdData() Then
				Call csSetPGSTATUS_F()
				Call asMsgHTML()
				Exit Sub
			End If
		Case "99" '▼調整金額入力後▼
		Case Else
			'初期表示時
			If Not afSetData() Then
				Call csSetPGSTATUS_F()
				Call asMsgHTML()
				Exit Sub
			End If
	End Select
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'データ取得
	If Not afGetData() Then
		Call asMsgHTML()
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'HTML作成
	Call asEditHTML
	
	
End Sub
%>

<%
Function afUpdData()
'************************************************************************
'*  関数名　　: Function afUpdData() 
'*  版数　　　: 001
'*  機能概要　: 処理対象ﾃﾞｰﾀの更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2006/01/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afUpdData = False
	
	'表示された請求書の選択ﾌﾗｸﾞを一度全て"0"にする
	If Trim(CStr(Request("hidSentakuAll"))) <> "" Then
		xSql = ""
		xSql = xSql & "UPDATE WD_請求書再発行"
		xSql = xSql & "   SET 選択ﾌﾗｸﾞ = 0"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apWkTime & "'"
		xSql = xSql & "   AND 請求書番号 IN (" & Request("hidSentakuAll") & ")"
		'SQL実行
		objConn.execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(err.number, "afUpdData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr060")
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'選択された請求書の選択ﾌﾗｸﾞのみ"1"にする
	If Trim(CStr(Request("chkSentaku"))) <> "" Then
		xSql = ""
		xSql = xSql & "UPDATE WD_請求書再発行"
		xSql = xSql & "   SET 選択ﾌﾗｸﾞ = 1"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apWkTime & "'"
		xSql = xSql & "   AND 請求書番号 IN (" & Request("chkSentaku") & ")"
		'SQL実行
		objConn.execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(err.number, "afUpdData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr060")
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'正常終了
	afUpdData = True	
	
End Function
%>

<%
Function afSetData()
'************************************************************************
'*  関数名　　: Function afSetData()
'*  機能概要　: 企業食材マスタよりデータ取得しワークへ格納
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: 2006/01/25 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2011/05/30 Rev 11.5.30 Web発行ﾁｪｯｸ時に個別設定が加味されていなかったﾊﾞｸﾞ修正 by 土井
'*            : Rev 15.7.22 請求業務改善対応 by 森川
'*            : Rev 15.8.19 請求業務改善（二次）検索条件追加、請求マスタ履歴保持対応 by 森川
'*            : Rev 23.07.26 適格請求書対応 by 山下
'*            : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xSql
    Dim apstrSeiYMDF		'開始請求対象月末日
    Dim apstrSeiYMDT		'終了請求対象月末日
    Dim aplngSeiMonths		'請求対象月数
    Dim apstrSeiYMD			'請求対象月末日(ループ用)
    Dim aplngSimeIDF		'開始締ID(企業区分&請求対象月&末日)
    Dim aplngSimeIDT		'終了締ID(企業区分&請求対象月&末日)
    Dim aplngSimeID			'締ID(ループ用)
    Dim xstrDepositYMD      '入金合計金額集計日（システム日付の前月末日）
    Dim ix

On Error Resume Next
	
	afSetData = False
	
	'M_コントロール.適格請求書開始日取得
	Call afGetInvoiceStartDate()
	
	apstrSeiYMDF = cstr(DATEADD("d",-1,cstr(DATEADD("m",1,apstrSelYM_From & "/01"))))	'開始請求対象月末日
	apstrSeiYMDT = cstr(DATEADD("d",-1,cstr(DATEADD("m",1,apstrSelYM_To & "/01"))))	'終了請求対象月末日
	aplngSeiMonths = DATEDIFF("m",apstrSeiYMDF,apstrSeiYMDT)
	aplngSimeIDF = apintSelDispKbn & LEFT(apstrSelYM_From,4) & MID(apstrSelYM_From,6,2) _
				  & RIGHT(DATEADD("d",-1,DATEADD("m",1,apstrSelYM_From & "/01")),2)	'開始締ID
	aplngSimeIDT = apintSelDispKbn & LEFT(apstrSelYM_To,4) & MID(apstrSelYM_To,6,2) _
				  & RIGHT(DATEADD("d",-1,DATEADD("m",1,apstrSelYM_To & "/01")),2)	'終了締ID
    xstrDepositYMD = cfGetLastDate(DateAdd("m", -1, Date()))    '入金合計金額集計日
	
	apstrSeiYMD = apstrSeiYMDF	'まずは開始請求対象月末日をセット
	aplngSimeID = aplngSimeIDF	'まずは開始締IDをセット
	for ix=0 to aplngSeiMonths

	'SQL文
	xSql=""
	xSql=xSql & "INSERT INTO WD_請求書再発行"
	xSql=xSql & "     ( SESSIONID"
	xSql=xSql & "     , 作成日時"
	xSql=xSql & "     , 請求書番号"
	xSql=xSql & "     , 締ID"
	xSql=xSql & "     , 企業CD"
	xSql=xSql & "     , 店舗CD"
	xSql=xSql & "     , 企業名称"
	xSql=xSql & "     , 店舗名称"
	xSql=xSql & "     , 請求金額"
	xSql=xSql & "     , 選択ﾌﾗｸﾞ"
	xSql=xSql & "     , 残高"
	xSql=xSql & "     , WEB発行済ﾌﾗｸﾞ"
	xSql=xSql & "     , ゼロ円請求書ﾌﾗｸﾞ"
	xSql=xSql & "     ) "
	'================■D_請求の請求書情報■=================
    If ((apstrTenpoCd_From = "" And apstrTenpoCd_To = "") or apstrTenpoCd_From = "0") Then
    '（店舗/営業所コードの指定が無い、もしくは0を指定した場合に取得する）
        xSql=xSql & "SELECT '" & Session.SessionID & "' "
        xSql=xSql & "     , '" & apWkTime & "'"
        xSql=xSql & "     , D_請求書履歴.請求書番号"
        xSql=xSql & "     , D_請求書履歴.締ID"
        xSql=xSql & "     , D_請求書履歴.企業CD"
        xSql=xSql & "     , D_請求書履歴.店舗CD"
        Select Case apintSelDispKbn
		    Case 3
			    xSql=xSql & "     , 企業略称"
			    xSql=xSql & "     , 店舗名称"
		    Case 2
			    xSql=xSql & "     , 仕入先略称"
			    xSql=xSql & "     , 営業所名称"
		    Case Else
			    xSql=xSql & "     , ﾒｰｶｰ略称"
			    xSql=xSql & "     , ''"
        End Select
            xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
            xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
            xSql=xSql & " ELSE "
		    xSql=xSql & "     D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
		    xSql=xSql & " End AS 請求金額 "
		    xSql=xSql & ",0 "
		    xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		    xSql=xSql & "     IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
	        xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
	        xSql=xSql & " IsNull(D_入金.値引金額,0) +"
	        xSql=xSql & " IsNull(D_入金.振込手数料金額,0))"
	        xSql=xSql & " + D_請求書履歴.計算列_標準税率対象合計 "
	        xSql=xSql & " + D_請求書履歴.計算列_標準税率消費税"
		    xSql=xSql & " ELSE "
	        xSql=xSql & "     IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
	        xSql=xSql & "+ D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
	        xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
	        xSql=xSql & "IsNull(D_入金.値引金額,0) +"
	        xSql=xSql & "IsNull(D_入金.振込手数料金額,0))"
	        xSql=xSql & " + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税"
	        xSql=xSql & " End AS 残高 "
		    xSql=xSql & "     , D_請求書履歴.WEB発行済ﾌﾗｸﾞ"
			xSql=xSql & "     , D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"
    	    
	        xSql=xSql & " FROM D_請求"
	        xSql=xSql & " LEFT JOIN (SELECT * FROM D_請求書履歴 "
	        xSql=xSql & "            WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID=" & aplngSimeID & " AND 店舗CD=0"
	        xSql=xSql & " ) D_請求書履歴"
	        xSql=xSql & "   ON D_請求.企業区分 = D_請求書履歴.企業区分"
	        xSql=xSql & "  AND D_請求.企業CD = D_請求書履歴.企業CD"
    '入金データ取得方法修正 2006/12/06 --s
	        xSql=xSql & " LEFT JOIN "
		    xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	        xSql=xSql & "       FROM D_入金 "
	        xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	        xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD=0"
	        xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	        xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	        xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
	        xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金前回"
	        xSql=xSql & "   ON  D_請求.企業CD = D_入金前回.企業CD"
	        xSql=xSql & "  AND D_請求.企業区分 = D_入金前回.企業区分"
            xSql=xSql & " LEFT JOIN "
		    xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
            xSql=xSql & "       FROM D_入金 "
	        xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	        xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD=0"
	        xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	        xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	        xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & apstrSeiYMD & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金"
            xSql=xSql & "   ON  D_請求.企業CD = D_入金.企業CD"
            xSql=xSql & "  AND D_請求.企業区分 = D_入金.企業区分"
    '入金データ取得方法修正 2006/12/06 --e
	        xSql=xSql & " LEFT JOIN ( "
	        xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	        xSql=xSql & "      (SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.当月請求金額 "
	        xSql=xSql & "       End ) "
	        xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "           D_請求書履歴.計算列_標準税率消費税 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.当月消費税 "
	        xSql=xSql & "       End ) "
	        xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "       0 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.前月課金差額 "
	        xSql=xSql & "       End ) "
	        xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "       0 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.前月課金税差額 "
	        xSql=xSql & "       End )) AS 前月残高 "
	        xSql=xSql & "   FROM D_請求書履歴 "
	        xSql=xSql & "   WHERE D_請求書履歴.締日<'" & apstrSeiYMD & "' AND 店舗CD=0"
	        xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	        xSql=xSql & " ) AS WK_請求書履歴 "
	        xSql=xSql & " ON  D_請求.企業区分 = WK_請求書履歴.企業区分"
	        xSql=xSql & " AND D_請求.企業CD = WK_請求書履歴.企業CD"
            If apintDifferenceOfDepositFlg = "1" Then
                '入金差異ありのみ
                '【入金合計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "    SELECT"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "      , SUM(D_入金.入金金額) AS 入金合計金額 "
                xSql = xSql & "    FROM"
                xSql = xSql & "      D_入金 "
                xSql = xSql & "    WHERE"
                xSql = xSql & "      D_入金.店舗CD = 0 "
                xSql = xSql & "      AND D_入金.入金日付 <= '" & xstrDepositYMD & "' "
                xSql = xSql & "    GROUP BY"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "  ) AS D_入金_入金合計 "
                xSql = xSql & "    ON D_請求.企業区分 = D_入金_入金合計.企業区分 "
                xSql = xSql & "    AND D_請求.企業CD = D_入金_入金合計.企業CD "
                '【請求累計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "  	SELECT "
                xSql = xSql & "	       D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "      ,(SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月請求金額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率消費税 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月消費税 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金差額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金税差額 "
                xSql = xSql & "       End )) AS 請求累計金額 "
                xSql = xSql & "	  FROM D_請求書履歴"
                xSql = xSql & "	  LEFT JOIN D_請求"
                xSql = xSql & "	  ON D_請求.企業区分 = D_請求書履歴.企業区分"
                xSql = xSql & "	  AND  D_請求.企業CD = D_請求書履歴.企業CD"
                xSql = xSql & "	  WHERE D_請求書履歴.店舗CD = 0"
                'D_請求.請求予定月(0:翌月/1:翌々月/2:翌々々月)の設定から、検索実行時の請求累計金額の累計期間（To）を求める
                xSql = xSql & "	  AND D_請求書履歴.締日 <= LEFT(CONVERT(VARCHAR,DATEADD(month, (D_請求.請求予定月+1)*-1,'" & xstrDepositYMD & "'),111),7) + '/99'"
                xSql = xSql & "	  GROUP BY "
                xSql = xSql & "	  D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "	  ,D_請求.請求予定月"
                xSql = xSql & "	  ) AS D_請求書履歴_請求累計"
                xSql = xSql & "	  ON D_請求.企業区分 = D_請求書履歴_請求累計.企業区分 "
                xSql = xSql & "    AND D_請求.企業CD = D_請求書履歴_請求累計.企業CD  "
            End If
		    Select Case apintSelDispKbn
			    Case 3
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_企業 "
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_企業.企業CD "
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_店舗"
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_店舗.企業CD "
				    xSql=xSql & "   AND D_請求書履歴.店舗CD = M_店舗.店舗CD "
			    Case 2
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_仕入先"
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_仕入先.仕入先CD "
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_仕入先営業所"
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_仕入先営業所.仕入先CD "
				    xSql=xSql & "   AND D_請求書履歴.店舗CD = M_仕入先営業所.営業所CD "
			    Case Else
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_ﾒｰｶｰ "
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD "
		    End Select
	        xSql=xSql & " WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " "
		    xSql=xSql & "   AND D_請求書履歴.締ID    >= " & aplngSimeIDF & " "
		    xSql=xSql & "   AND D_請求書履歴.締ID    <= " & aplngSimeIDT & " "

		    xSql=xSql & " AND D_請求書履歴.発行ﾌﾗｸﾞ=1 "
            'コード
		    if apstrInKigyoCd_From <>"" and apstrInKigyoCd_To <> "" then
			    xSql=xSql & " AND   D_請求書履歴.企業CD BETWEEN " & apstrInKigyoCd_From & " AND " & apstrInKigyoCd_To & " "
		    end if
            '請求書番号
		    if apstrInSeiNo_From <>"" and apstrInSeiNo_To <>"" then
			    xSql=xSql & " AND   CONVERT(numeric,D_請求書履歴.請求書番号) BETWEEN " & apstrInSeiNo_From & " AND " & apstrInSeiNo_To & " "
		    end if
            '名称
		    if apstrInKigyoNM <>"" then
			    if apintSelDispKbn = "3" then	'企業
				    xSql=xSql & " AND   M_企業.企業略称 LIKE '%" & apstrInKigyoNM & "%' "
			    elseif apintSelDispKbn = "2" then	'業者
				    xSql=xSql & " AND   仕入先略称 LIKE '%" & apstrInKigyoNM & "%' "
			    else 'ﾒｰｶｰ
				    xSql=xSql & " AND   ﾒｰｶｰ略称 LIKE '%" & apstrInKigyoNM & "%' "
			    end if
		    end if
		    'ZEROを含まない
		    If apintZeroFlg = "0" AND apintZeroNomiFlg = "0" Then
			    xSql=xSql & " AND (( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			    xSql=xSql & "         IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			    xSql=xSql & "      - (IsNull(D_入金.入金金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.値引金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "       + D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税  "
			    xSql=xSql & "     ELSE "
			    xSql=xSql & "        IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			    xSql=xSql & "      - (IsNull(D_入金.入金金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.値引金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "       + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
			    xSql=xSql & "       + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & "   End ) <> 0 "
			    xSql=xSql & " OR CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			    xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			    xSql=xSql & "    ELSE "
			    xSql=xSql & "     (D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税)"
			    xSql=xSql & "     + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & "    End <> 0) "
		    End If
		    'ZEROのみ
		    If apintZeroNomiFlg = "1" Then
		        xSql=xSql & " AND (( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		        xSql=xSql & "             IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
		        xSql=xSql & "          - (IsNull(D_入金.入金金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.値引金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "          +  D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税  "
			    xSql=xSql & "        ELSE "
			    xSql=xSql & "             IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
		        xSql=xSql & "          - (IsNull(D_入金.入金金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.値引金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "          +  D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
			    xSql=xSql & "          +  D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & " End ) = 0 "
			    xSql=xSql & " AND CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			    xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			    xSql=xSql & " ELSE "
			    xSql=xSql & "     (D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税)"
			    xSql=xSql & "     + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & " End = 0) "
		    End If
		    'WEB発行含む
		    if apintWebFukumuFlg = "0" AND apintWebNomiFlg = "0" then
			    xSql=xSql & " AND   D_請求.WEB発行 = 0 "
		    end if
		    'WEB発行のみ
		    if apintWebNomiFlg = "1" then
			    xSql=xSql & " AND   D_請求.WEB発行 = 1 "
		    end if
            '期間内に請求マスタ変更ありのみ
            If apintCahngeMstFlg = "1" Then
                xSql=xSql & " AND ("
                xSql=xSql & "   EXISTS ( "
                '--L_請求マスタ変更日の情報
                xSql=xSql & "       SELECT * "
                xSql=xSql & "       FROM L_請求マスタ変更日"
                xSql=xSql & "       WHERE L_請求マスタ変更日.企業区分 = " & apintSelDispKbn
                xSql=xSql & "       AND L_請求マスタ変更日.企業CD = D_請求.企業CD"
                xSql=xSql & "       AND L_請求マスタ変更日.店舗CD = 0"
                xSql=xSql & "       AND L_請求マスタ変更日.変更日付 BETWEEN '" & apstrMstChangeKikan_From & "' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "   )"
                xSql=xSql & " OR EXISTS ("
                '--D_請求の契約開始日等変更分（請求集計企業の設定があればそちらが対象）
                xSql=xSql & "       SELECT * "
                xSql=xSql & "       FROM D_請求 AS TEMP_請求_変更分"
                xSql=xSql & "       WHERE TEMP_請求_変更分.企業区分 = " & apintSelDispKbn
                xSql=xSql & "       AND D_請求.企業CD = (CASE WHEN TEMP_請求_変更分.上位企業CD = 0 THEN TEMP_請求_変更分.企業CD ELSE TEMP_請求_変更分.上位企業CD END)"
                xSql=xSql & "       AND TEMP_請求_変更分.上位店舗CD = 0"
                xSql=xSql & "       AND ("
                xSql=xSql & "        TEMP_請求_変更分.契約開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "        OR TEMP_請求_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "       )"            
                xSql=xSql & "   )"
                xSql=xSql & " OR EXISTS ("
                '--D_請求個別の新課金開始日変更分（個別発行なしのもの）
                xSql=xSql & "       SELECT * "
                xSql=xSql & "       FROM D_請求個別 AS TEMP_請求個別_変更分"
                xSql=xSql & "       WHERE TEMP_請求個別_変更分.企業区分 = " & apintSelDispKbn
                xSql=xSql & "       AND D_請求.企業CD = (CASE WHEN TEMP_請求個別_変更分.上位企業CD = 0 THEN TEMP_請求個別_変更分.企業CD ELSE TEMP_請求個別_変更分.上位企業CD END)"
                xSql=xSql & "       AND TEMP_請求個別_変更分.上位店舗CD = 0"
                xSql=xSql & "       AND TEMP_請求個別_変更分.請求書発行区分 = 0"
                xSql=xSql & "       AND TEMP_請求個別_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "   )"
                xSql=xSql & ")"              
                
            End If
            '入金差異ありのみ
            If apintDifferenceOfDepositFlg = "1" Then
                    xSql=xSql & "       AND IsNull(D_入金_入金合計.入金合計金額,0) <> IsNull(D_請求書履歴_請求累計.請求累計金額,0) "
            End If
            '自動引落分のみ
            If apintAutomaticWithdrawalFlg = "1" And apintBankTransferFlg = "0" Then
                xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求.自動引落区分) = 1"
            End If
            '振込のみ
            If apintAutomaticWithdrawalFlg = "0" And apintBankTransferFlg = "1" Then
                xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求.自動引落区分) = 0"
            End If
		    '優先順位
		    if apintYusenzyuni <> "3" then
			    xSql=xSql & " AND   D_請求.優先順位 = " & apintYusenzyuni & " "
		    end if

	        xSql=xSql & " GROUP BY D_請求書履歴.請求書番号,D_請求書履歴.締ID,D_請求書履歴.締日,D_請求書履歴.当月請求金額,D_請求書履歴.当月消費税,D_請求書履歴.入金予定日"
	        xSql=xSql & ",WK_請求書履歴.前月残高,D_請求書履歴.当月請求金額,D_請求書履歴.当月消費税"
	        xSql=xSql & ",D_請求書履歴.備考1,D_請求書履歴.備考2,D_請求書履歴.備考3"
	        xSql=xSql & ",D_請求.社名,D_請求書履歴.課金区分 "
	        xSql=xSql & ",D_請求書履歴.前月請求金額,D_請求書履歴.前月再計算請求金額,D_請求書履歴.前月課金差額,D_請求書履歴.前月課金税差額 "
	        xSql=xSql & ",D_入金前回.入金金額,D_入金前回.値引金額,D_入金前回.振込手数料金額 "
	        xSql=xSql & ",D_入金.入金金額,D_入金.値引金額,D_入金.振込手数料金額 "
	        xSql=xSql & ",D_請求.自動引落区分,D_請求書履歴.店舗CD,D_請求書履歴.企業CD "
	        xSql=xSql & ",D_請求.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ "
	        xSql=xSql & ",D_請求.得意先CD "
		    Select Case apintSelDispKbn
			    Case 3
				    xSql=xSql & "     , 企業略称"
				    xSql=xSql & "     , 店舗名称"
			    Case 2
				    xSql=xSql & "     , 仕入先略称"
				    xSql=xSql & "     , 営業所名称"
			    Case Else
				    xSql=xSql & "     , ﾒｰｶｰ略称"
		    End Select
		    xSql=xSql & "     , WEB発行済ﾌﾗｸﾞ"
	        xSql=xSql & "     , D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"
		    xSql=xSql & "     , D_請求書履歴.計算列_標準税率対象合計"
		    xSql=xSql & "     , D_請求書履歴.計算列_標準税率消費税"
        End If
        If ((apstrTenpoCd_From = "" And  apstrTenpoCd_To = "") _
            Or (apstrTenpoCd_From = "0" And apstrTenpoCd_To <> "0")) Then
            '店舗/営業所コードが指定無し もしくは 0～Nで範囲指定された場合のみD_請求、D_請求個別を共に取得する
            xSql=xSql & " UNION "
        End If
        '================■D_請求個別の請求書情報■=================
        If Not (apstrTenpoCd_From = "0" And apstrTenpoCd_To = "0") Then
        '（店舗/営業所コードが0を指定された場合以外に取得する）
		    xSql=xSql & "SELECT '" & Session.SessionID & "' "
		    xSql=xSql & "     , '" & apWkTime & "'"
		    xSql=xSql & "     , D_請求書履歴.請求書番号"
		    xSql=xSql & "     , D_請求書履歴.締ID"
		    xSql=xSql & "     , D_請求書履歴.企業CD"
		    xSql=xSql & "     , D_請求書履歴.店舗CD"
		    Select Case apintSelDispKbn
			    Case 3
				    xSql=xSql & "     , 企業略称"
				    xSql=xSql & "     , 店舗名称"
			    Case 2
				    xSql=xSql & "     , 仕入先略称"
				    xSql=xSql & "     , 営業所名称"
			    Case Else
				    xSql=xSql & "     , ﾒｰｶｰ略称"
				    xSql=xSql & "     , ''"
		    End Select
	        xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
	        xSql=xSql & " ELSE "
	        xSql=xSql & "     D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
	        xSql=xSql & " End AS 請求金額 "
	        xSql=xSql & ",0 "
	        xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "     IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
	        xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
	        xSql=xSql & " IsNull(D_入金.値引金額,0) +"
	        xSql=xSql & " IsNull(D_入金.振込手数料金額,0))"
	        xSql=xSql & " + D_請求書履歴.計算列_標準税率対象合計 "
	        xSql=xSql & " + D_請求書履歴.計算列_標準税率消費税"
		    xSql=xSql & " ELSE "
	        xSql=xSql & "     IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
	        xSql=xSql & "+ D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
	        xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
	        xSql=xSql & "IsNull(D_入金.値引金額,0) +"
	        xSql=xSql & "IsNull(D_入金.振込手数料金額,0))"
	        xSql=xSql & " + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税"
	        xSql=xSql & " End  AS 残高 "
		    xSql=xSql & "     , D_請求書履歴.WEB発行済ﾌﾗｸﾞ"
			xSql=xSql & "     , D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"

	        xSql=xSql & "  FROM D_請求個別"
	        xSql=xSql & " INNER JOIN"
	        xSql=xSql & "       D_請求"
	        xSql=xSql & "    ON D_請求個別.企業区分 = D_請求.企業区分"
	        xSql=xSql & "   AND D_請求個別.企業CD = D_請求.企業CD"
	        xSql=xSql & "  LEFT JOIN"
	        xSql=xSql & "       (SELECT *"
	        xSql=xSql & "          FROM D_請求書履歴 "
	        xSql=xSql & "         WHERE D_請求書履歴.企業区分 = " & apintSelDispKbn
	        xSql=xSql & "           AND 締ID = " & aplngSimeID
	        xSql=xSql & "           AND 店舗CD <> 0"
	        xSql=xSql & "       ) D_請求書履歴"
	        xSql=xSql & "    ON D_請求個別.企業区分 = D_請求書履歴.企業区分"
	        xSql=xSql & "   AND D_請求個別.企業CD = D_請求書履歴.企業CD"
	        xSql=xSql & "   AND D_請求個別.店舗CD = D_請求書履歴.店舗CD"
    '入金データ取得方法修正 2006/12/06 --s
	        xSql=xSql & "  LEFT JOIN "
		    xSql=xSql & "       (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	        xSql=xSql & "       FROM D_入金 "
	        xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	        xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD<>0"
	        xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	        xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	        xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
	        xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金前回"
	        xSql=xSql & "   ON  D_請求個別.企業CD = D_入金前回.企業CD"
	        xSql=xSql & "  AND D_請求個別.企業区分 = D_入金前回.企業区分"
	        xSql=xSql & "  AND D_請求個別.店舗CD = D_入金前回.店舗CD"
            xSql=xSql & " LEFT JOIN "
		    xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
            xSql=xSql & "       FROM D_入金 "
	        xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	        xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD<>0"
	        xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	        xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	        xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	        xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	        xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & apstrSeiYMD & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金"
            xSql=xSql & "   ON  D_請求個別.企業CD = D_入金.企業CD"
            xSql=xSql & "  AND D_請求個別.企業区分 = D_入金.企業区分"
            xSql=xSql & "  AND D_請求個別.店舗CD = D_入金.店舗CD"
    '入金データ取得方法修正 2006/12/06 --e
	        xSql=xSql & " LEFT JOIN ( "
	        xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	        xSql=xSql & "      (SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.当月請求金額 "
	        xSql=xSql & "       End ) "
	        xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "           D_請求書履歴.計算列_標準税率消費税 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.当月消費税 "
	        xSql=xSql & "       End ) "
	        xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "       0 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.前月課金差額 "
	        xSql=xSql & "       End ) "
	        xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
	        xSql=xSql & "       0 "
	        xSql=xSql & "       ELSE "
	        xSql=xSql & "           D_請求書履歴.前月課金税差額 "
	        xSql=xSql & "       End )) AS 前月残高 "
	        xSql=xSql & "   FROM D_請求書履歴 "
	        xSql=xSql & "   WHERE D_請求書履歴.締日<'" & apstrSeiYMD & "' AND 店舗CD<>0"
	        xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	        xSql=xSql & " ) AS WK_請求書履歴 "
	        xSql=xSql & " ON  D_請求個別.企業区分 = WK_請求書履歴.企業区分"
	        xSql=xSql & " AND D_請求個別.企業CD = WK_請求書履歴.企業CD"
	        xSql=xSql & " AND D_請求個別.店舗CD = WK_請求書履歴.店舗CD"
            If apintDifferenceOfDepositFlg = "1" Then
                '入金差異ありのみ
                '【入金合計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "    SELECT"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "      , SUM(D_入金.入金金額) AS 入金合計金額 "
                xSql = xSql & "    FROM"
                xSql = xSql & "      D_入金 "
                xSql = xSql & "    WHERE"
                xSql = xSql & "      D_入金.入金日付 <= '" & xstrDepositYMD & "' "
                xSql = xSql & "    GROUP BY"
                xSql = xSql & "      D_入金.企業区分"
                xSql = xSql & "      , D_入金.企業CD"
                xSql = xSql & "      , D_入金.店舗CD"
                xSql = xSql & "  ) AS D_入金_入金合計 "
                xSql = xSql & "    ON D_請求個別.企業区分 = D_入金_入金合計.企業区分 "
                xSql = xSql & "    AND D_請求個別.企業CD = D_入金_入金合計.企業CD "
                xSql = xSql & "    AND D_請求個別.店舗CD = D_入金_入金合計.店舗CD "
                '【請求累計金額】
                xSql=xSql & " LEFT JOIN ( "
                xSql = xSql & "  	SELECT "
                xSql = xSql & "	       D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "      ,(SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月請求金額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "           D_請求書履歴.計算列_標準税率消費税 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.当月消費税 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金差額 "
                xSql = xSql & "       End ) "
                xSql = xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
                xSql = xSql & "       0 "
                xSql = xSql & "       ELSE "
                xSql = xSql & "           D_請求書履歴.前月課金税差額 "
                xSql = xSql & "       End )) AS 請求累計金額 "
                xSql = xSql & "	  FROM D_請求書履歴"
                xSql = xSql & "	  LEFT JOIN D_請求"
                xSql = xSql & "	  ON D_請求.企業区分 = D_請求書履歴.企業区分"
                xSql = xSql & "	  AND  D_請求.企業CD = D_請求書履歴.企業CD"
                'D_請求.請求予定月(0:翌月/1:翌々月/2:翌々々月)の設定から、検索実行時の請求累計金額の累計期間（To）を求める
                xSql = xSql & "	  WHERE D_請求書履歴.締日 <= LEFT(CONVERT(VARCHAR,DATEADD(month, (D_請求.請求予定月+1)*-1,'" & xstrDepositYMD & "'),111),7) + '/99'"
                xSql = xSql & "	  GROUP BY "
                xSql = xSql & "	       D_請求書履歴.企業区分"
                xSql = xSql & "      , D_請求書履歴.企業CD"
                xSql = xSql & "      , D_請求書履歴.店舗CD"
                xSql = xSql & "	     , D_請求.請求予定月"
                xSql = xSql & "	  ) AS D_請求書履歴_請求累計"
                xSql = xSql & "	  ON D_請求個別.企業区分 = D_請求書履歴_請求累計.企業区分 "
                xSql = xSql & "   AND D_請求個別.企業CD = D_請求書履歴_請求累計.企業CD  "
                xSql = xSql & "   AND D_請求個別.店舗CD = D_請求書履歴_請求累計.店舗CD  "
            End If
		    Select Case apintSelDispKbn
			    Case 3
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_企業 "
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_企業.企業CD "
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_店舗"
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_店舗.企業CD "
				    xSql=xSql & "   AND D_請求書履歴.店舗CD = M_店舗.店舗CD "
			    Case 2
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_仕入先"
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_仕入先.仕入先CD "
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_仕入先営業所"
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_仕入先営業所.仕入先CD "
				    xSql=xSql & "   AND D_請求書履歴.店舗CD = M_仕入先営業所.営業所CD "
			    Case Else
				    xSql=xSql & "  LEFT JOIN"
				    xSql=xSql & "       M_ﾒｰｶｰ "
				    xSql=xSql & "    ON D_請求書履歴.企業CD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD "
		    End Select
	        xSql=xSql & " WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " "
		    xSql=xSql & "   AND D_請求書履歴.締ID    >= " & aplngSimeIDF & " "
		    xSql=xSql & "   AND D_請求書履歴.締ID    <= " & aplngSimeIDT & " "
	        xSql=xSql & " AND 請求書発行区分=1"

		    xSql=xSql & " AND D_請求書履歴.発行ﾌﾗｸﾞ=1 "
        
            'コード
		    if apstrInKigyoCd_From <>"" and apstrInKigyoCd_To <> "" then
			    xSql=xSql & " AND   D_請求書履歴.企業CD BETWEEN " & apstrInKigyoCd_From & " AND " & apstrInKigyoCd_To & " "
		    end if
            '店舗/営業所コード
            if apstrTenpoCd_From <> "" and apstrTenpoCd_To <> "" then
                xSql=xSql & " AND   D_請求書履歴.店舗CD BETWEEN " & apstrTenpoCd_From & " AND " & apstrTenpoCd_To & " "
            end if
            '請求書番号
		    if apstrInSeiNo_From <>"" and apstrInSeiNo_To <>"" then
			    xSql=xSql & " AND   CONVERT(numeric,D_請求書履歴.請求書番号) BETWEEN " & apstrInSeiNo_From & " AND " & apstrInSeiNo_To & " "
		    end if
            '名称
		    if apstrInKigyoNM <>"" then
			    if apintSelDispKbn = "3" then	'企業
				    xSql=xSql & " AND   企業略称 LIKE '%" & apstrInKigyoNM & "%' "
			    elseif apintSelDispKbn = "2" then	'業者
				    xSql=xSql & " AND   仕入先略称 LIKE '%" & apstrInKigyoNM & "%' "
			    else 'ﾒｰｶｰ
				    xSql=xSql & " AND   ﾒｰｶｰ略称 LIKE '%" & apstrInKigyoNM & "%' "
			    end if
		    end if
		    'ZEROを含まない
		    If apintZeroFlg = "0" AND apintZeroNomiFlg = "0" Then
			    xSql=xSql & " AND (( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			    xSql=xSql & "         IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			    xSql=xSql & "      - (IsNull(D_入金.入金金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.値引金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "       + D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税  "
			    xSql=xSql & "     ELSE "
			    xSql=xSql & "        IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
			    xSql=xSql & "      - (IsNull(D_入金.入金金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.値引金額,0) +"
			    xSql=xSql & "         IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "       + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
			    xSql=xSql & "       + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & "   End ) <> 0 "
			    xSql=xSql & " OR CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			    xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			    xSql=xSql & "    ELSE "
			    xSql=xSql & "     (D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税)"
			    xSql=xSql & "     + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & "    End <> 0) "
		    End If
		    'ZEROのみ
		    If apintZeroNomiFlg = "1" Then
		        xSql=xSql & " AND (( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		        xSql=xSql & "             IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
		        xSql=xSql & "          - (IsNull(D_入金.入金金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.値引金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "          +  D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税  "
			    xSql=xSql & "        ELSE "
			    xSql=xSql & "             IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
		        xSql=xSql & "          - (IsNull(D_入金.入金金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.値引金額,0) +"
		        xSql=xSql & "             IsNull(D_入金.振込手数料金額,0))"
			    xSql=xSql & "          +  D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
			    xSql=xSql & "          +  D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & " End ) = 0 "
			    xSql=xSql & " AND CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
			    xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
			    xSql=xSql & " ELSE "
			    xSql=xSql & "     (D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税)"
			    xSql=xSql & "     + D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
			    xSql=xSql & " End = 0) "
		    End If
		    'WEB発行含む
		    if apintWebFukumuFlg = "0" AND apintWebNomiFlg = "0" then
		    'Rev 11.5.30 請求個別も加味するよう修正 by doi		
			    'xSql=xSql & " AND   D_請求.WEB発行 = 0 "
			    xSql=xSql & " AND   D_請求個別.WEB発行 = 0 "
		    end if
		    'WEB発行のみ
		    if apintWebNomiFlg = "1" then
		    'Rev 11.5.30 請求個別も加味するよう修正 by doi		
			    'xSql=xSql & " AND   D_請求.WEB発行 = 1 "
			    xSql=xSql & " AND   D_請求個別.WEB発行 = 1 "
		    end if
            '期間内に請求マスタ変更ありのみ(企業区分=6(メーカー)の場合、D_請求個別は設定できないので取得しない)
            If apintCahngeMstFlg = "1" AND apintSelDispKbn <> 6 Then
                xSql=xSql & " AND ("
                xSql=xSql & "   EXISTS ("
                '--L_請求マスタ変更日の情報
                xSql=xSql & "       SELECT *"
                xSql=xSql & "       FROM L_請求マスタ変更日"
                xSql=xSql & "       WHERE L_請求マスタ変更日.企業区分 = " & apintSelDispKbn
                xSql=xSql & "       AND L_請求マスタ変更日.企業CD = D_請求個別.企業CD"
                xSql=xSql & "       AND L_請求マスタ変更日.店舗CD = D_請求個別.店舗CD"
                xSql=xSql & "       AND L_請求マスタ変更日.変更日付 BETWEEN '" & apstrMstChangeKikan_From & "' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "   )"
                xSql=xSql & "   OR EXISTS ("
                '--D_請求の契約開始日等の変更分（上位集計店舗の設定がある場合）
                xSql=xSql & "       SELECT *"
                xSql=xSql & "       FROM D_請求 AS TEMP_請求_変更分"
                xSql=xSql & "       WHERE TEMP_請求_変更分.企業区分 = " & apintSelDispKbn
                xSql=xSql & "       AND TEMP_請求_変更分.上位企業CD = D_請求個別.企業CD"
                xSql=xSql & "       AND TEMP_請求_変更分.上位店舗CD = D_請求個別.店舗CD"
                xSql=xSql & "       AND ("
                xSql=xSql & "        TEMP_請求_変更分.契約開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "        OR TEMP_請求_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "       )" 
                xSql=xSql & "   ) "
                xSql=xSql & "   OR EXISTS ("
                '--D_請求個別の新課金開始日変更分（個別発行なし分　上位集計店舗の設定がある場合）
                xSql=xSql & "       SELECT *"
                xSql=xSql & "       FROM D_請求個別 AS TEMP_請求個別_変更分"
                xSql=xSql & "       WHERE TEMP_請求個別_変更分.企業区分 = " & apintSelDispKbn
                xSql=xSql & "       AND TEMP_請求個別_変更分.上位企業CD = D_請求個別.企業CD"
                xSql=xSql & "       AND TEMP_請求個別_変更分.上位店舗CD = D_請求個別.店舗CD"
                xSql=xSql & "       AND TEMP_請求個別_変更分.請求書発行区分 = 0"
                xSql=xSql & "       AND TEMP_請求個別_変更分.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"
                xSql=xSql & "   ) "            
                xSql=xSql & "   OR "
                '--D_請求個別の新課金開始日変更分（個別発行分）
                xSql=xSql & "       D_請求個別.新課金開始日 BETWEEN '" & apstrMstChangeKikan_From  &"' AND '" & apstrMstChangeKikan_To & "'"              
                xSql=xSql & ")"
            End If
            '入金差異ありのみ
            If apintDifferenceOfDepositFlg = "1" Then
                    xSql=xSql & "       AND IsNull(D_入金_入金合計.入金合計金額,0) <> IsNull(D_請求書履歴_請求累計.請求累計金額,0) "
            End If
            '自動引落分のみ
            If apintAutomaticWithdrawalFlg = "1" And apintBankTransferFlg = "0" Then
                xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求個別.自動引落区分) = 1"
            End If
            '振込のみ
            If apintAutomaticWithdrawalFlg = "0" And apintBankTransferFlg = "1" Then
                xSql=xSql & " AND   IsNull(D_請求書履歴.自動引落区分,D_請求個別.自動引落区分) = 0"
            End If
		    '優先順位
		    if apintYusenzyuni <> "3" then
		    'Rev 11.5.30 請求個別も加味するよう修正 by doi		
			    'xSql=xSql & " AND   D_請求.優先順位 = " & apintYusenzyuni & " "
			    xSql=xSql & " AND   D_請求個別.優先順位 = " & apintYusenzyuni & " "
		    end if
	        xSql=xSql & " GROUP BY"
	        xSql=xSql & "       D_請求書履歴.請求書番号,D_請求書履歴.締ID,D_請求書履歴.締日,D_請求書履歴.当月請求金額,D_請求書履歴.当月消費税,D_請求書履歴.入金予定日"
	        xSql=xSql & "     , D_請求書履歴.当月請求金額,D_請求書履歴.当月消費税"
	        xSql=xSql & "     , D_請求書履歴.備考1,D_請求書履歴.備考2,D_請求書履歴.備考3"
	        xSql=xSql & "     , CASE WHEN IsNull(D_請求個別.社名, '') = '' THEN D_請求.社名 ELSE D_請求個別.社名 END"
	        xSql=xSql & "     , D_請求書履歴.課金区分 "
	        xSql=xSql & "     , WK_請求書履歴.前月残高,D_請求書履歴.前月請求金額,D_請求書履歴.前月再計算請求金額,D_請求書履歴.前月課金差額,D_請求書履歴.前月課金税差額 "
	        xSql=xSql & "     , D_入金.入金金額,D_入金.値引金額,D_入金.振込手数料金額 "
            xSql=xSql & "     , D_入金前回.入金金額,D_入金前回.値引金額,D_入金前回.振込手数料金額 "
	        xSql=xSql & "     , D_請求個別.自動引落区分,D_請求書履歴.店舗CD,D_請求書履歴.企業CD "
	        xSql=xSql & "     , D_請求個別.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ "
	        xSql=xSql & "     , CASE WHEN D_請求個別.得意先CD IS NULL THEN IsNull(D_請求.得意先CD,0) ELSE D_請求個別.得意先CD END "
		    Select Case apintSelDispKbn
			    Case 3
				    xSql=xSql & "     , 企業略称"
				    xSql=xSql & "     , 店舗名称"
			    Case 2
				    xSql=xSql & "     , 仕入先略称"
				    xSql=xSql & "     , 営業所名称"
			    Case Else
				    xSql=xSql & "     , ﾒｰｶｰ略称"
		    End Select
		    xSql=xSql & "     , WEB発行済ﾌﾗｸﾞ"
	        xSql=xSql & "     , D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"
		    xSql=xSql & "     , D_請求書履歴.計算列_標準税率対象合計"
		    xSql=xSql & "     , D_請求書履歴.計算列_標準税率消費税"
        End If
	    xSql=xSql & " ORDER BY 7"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afSetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr060")
		'Call asDisplayMsg(99)
		apintErrCd = 99
		Exit Function
	End If
		'請求対象月末日の次月をセット
		apstrSeiYMD = cstr(DATEADD("d",-1,cstr(DATEADD("m",2,LEFT(apstrSeiYMD,7) & "/01"))))
		'締IDの次月をセット
		aplngSimeID = apintSelDispKbn & LEFT(apstrSeiYMD,4) & MID(apstrSeiYMD,6,2) & RIGHT(apstrSeiYMD,2)
	next
	
	'正常終了
	afSetData = True

End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: ワークよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql
	
	afGetData = False
	
	xSql=""
	xSql=xSql & "SELECT *"
	xSql=xSql & "  FROM WD_請求書再発行 "
	xSql=xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	xSql=xSql & "   AND 作成日時  = '" & apWkTime & "'" 
	'SQL実行
	agintResultFlg = cfMkSearchTbl(xSql, Request("hidPageHoukou"), CInt(apintSelDispNum), apRcdNum, agintRcdCnt, agvalTblData, False)

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
'☆☆☆　Satus表示　☆☆☆☆

	Select Case agintResultFlg
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr060")
			apintErrCd = 99
			Exit Function
	End Select
	
	afGetData = True

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*  　　　　　: Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	Dim xWidth
	Dim xSeikyusyo

	'改ページボタン表示判別
	select case agintResultFlg
		case BUTTON_NONE	'ボタン無し
			xButtonBack = "&nbsp;"
			xButtonNext = "&nbsp;"
		case BUTTON_NEXT	'次へボタン
			xButtonBack = "&nbsp;"
			xButtonNext = "<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
		case BUTTON_BACK	'前へボタン
			xButtonBack = "<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext = "&nbsp;"
		case BUTTON_BOTH	'両ボタン
			xButtonBack = "<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext = "<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
	end select
	
	'HTML作成
%>
<%If Request("hidPhase") = "2" Then%>
<body onload="ajButtonOn();asOpenRpt();" onUnload="asWindowChk();">
<%Else%>
<body onload="ajButtonOn();" onUnload="asWindowChk();">
<%End If%>
<script language="JavaScript">
<!--

function afPreview()
{
	frmIchiran.hidPhase.value=2;
	MovePage(frmIchiran.selPage.value);
}
	
function afSetCnt()
{
	var apintCnt
	apintCnt = 0

	if (frmMeisai.chkSentaku.length == null) {
		if (frmMeisai.chkSentaku.checked == true) {
			apintCnt=1;
		}
	}else{
		for (var i = 0;i<=<%=ubound(agvalTblData,2)%>;i++){
			if (frmMeisai.chkSentaku[i].checked == true){
				apintCnt = apintCnt + 1
			}
		}		
	}
		
	if (apintCnt==0){
		alert("出力明細を選択してください")
		return false;
	}else{
		frmMeisai.hidMeisaiCnt.value = apintCnt
		if(apintCnt>300){
			alert("明細は300件以内で選択してください");
			return false;}

		parent.fraCommand.document.imgHakko.disabled=true;
		parent.fraCommand.document.imgHakko.src="images/hakko_disable.gif";
		parent.fraCommand.document.imgSaihakko.disabled=true;
		parent.fraCommand.document.imgSaihakko.src="images/saihakko_disable.gif";
		frmMeisai.btnUp(2).disabled=true;
		return true;
	}
}

//出力用aspをオープンする
function asOpenRpt()
{	
	var url;

	url = 'crw.asp?hidPage='+ csGetCookie('hidPage') + 
		'&hidDate=' + csGetCookie('hidDate') + 
		'&hidTime=' + csGetCookie('hidTime') + 
		'&hidSessionId=<%=Request("hidSessionId")%>' + 
		'&hidWkTime=<%=Request("hidWkTime")%>' + 
		'&hidHakkoKbn=1' + 
		'&hidUserId=<%=Request("hidUserId")%>' + 
		'&hidKigyoKbn=<%=apintSelDispKbn%>' + 
		'&hidSeiYMF=<%=apstrSelYM_From%>' + 
		'&hidSeiYMT=<%=apstrSelYM_To%>' + 
		'&hidKigyoCdF=<%=apstrInKigyoCd_From%>' + 
		'&hidKigyoCdT=<%=apstrInKigyoCd_To%>' + 
		'&hidSeiNoF=<%=apstrInSeiNo_From%>' + 
		'&hidSeiNoT=<%=apstrInSeiNo_To%>' + 
		'&hidKigyoNM=<%=apstrInKigyoNM%>' + 
		'&hidZero=<%=apintZeroFlg%>' + 
		'&hidZeroNomi=<%=apintZeroNomiFlg%>' + 
		'&hidWebHakkouFukumu=<%=apintWebFukumuFlg%>' + 
		'&hidWebHakkouNomi=<%=apintWebNomiFlg%>' + 
		'&hidYusenzyuni=<%=apintYusenzyuni%>';
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open(url,"RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
//		window.location.target = 'RptFrame';
}

//指定ページへ移動
function MovePage(xNum)
{
	frmIchiran.action="meisai.asp";
	frmIchiran.hidPageHoukou.value=1;
	frmIchiran.hidRecNum.value=<% = apintSelDispNum%> * (xNum - 2);
	frmIchiran.submit();
}

//全選択解除
function Sentakukaisyo()
{
	if (<% = ubound(agvalTblData,2) + 1%>==1){
		document.frmIchiran.elements["chkSentaku"].checked = false;
	}else{
		for (i=0; i<<% = ubound(agvalTblData,2) + 1%>; i++){
		document.frmIchiran.elements["chkSentaku"][i].checked = false;}
	}
}
//全選択
function Sentaku()
{
	if (<% = ubound(agvalTblData,2) + 1%>==1){
		document.frmIchiran.elements["chkSentaku"].checked = true;
	}else{
		for (i=0; i<<% = ubound(agvalTblData,2) + 1%>; i++){
		document.frmIchiran.elements["chkSentaku"][i].checked = true;}
	}
}
//-->
</script>
<center>
<table WIDTH="100%" ALIGN="center" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr height="23px">
	<td>
		<!--データ更新フォーム-->
		<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
			<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:2;top: 0px;left:0px;">
				<table WIDTH="100%" ALIGN="left" BORDER="0" CELLSPACING="1" CELLPADDING="0">
				<tr height="28px" valign="bottom">
					<!-- ボタン表示(ボタン全使用可) -->
					<td width="35%" align="left">
						
							<input type="button" value="ﾌﾟﾚﾋﾞｭｰ"    name="btnUp" style="WIDTH:55px" onclick="hidPhase.value=2;MovePage(frmIchiran.selPage.value);">
							&nbsp;
							<input type="button" value="全選択"     name="button2"  style="WIDTH:50px" onclick="Sentaku();">
							&nbsp;
							<INPUT type="button" value="全選択解除" name="button1"  style="WIDTH:70px" onclick="Sentakukaisyo();">
							<input type="hidden" name="hidPageHoukou" value="0">
							<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
							<input type="hidden" name="hidPhase" value="1">
							<input type="hidden" name="hidRecNum" value="<%=apRcdNum%>">
							<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
					</td>
					<td width="15%" align="right">
						<%=xButtonBack%>
					</td>
					<td nowrap align="center" width="35%">
						<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
						<tr>
							<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" height="21px" align="center">
								<font color="white">件数：</font>
								<font color="white"><strong><% = agintRcdCnt %></strong></font>
								<font color="white">件（</font>
								<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmIchiran.selPage.value);">
									<%For xIdx = 1 To (CLng(agintRcdCnt)+CLng(apintSelDispNum)-1)\CLng(apintSelDispNum)%>
									<%If xIdx = CLng(apRcdNum)/CLng(apintSelDispNum)+1 Then%>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<%Else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
									<%End If%>
									<%Next%>
								</select>
								<font color="white"> / <% = (CLng(agintRcdCnt)+CLng(apintSelDispNum)-1)\CLng(apintSelDispNum) %>ページ）
								</font>
							</td>
						</tr>
						</table>
					</td>
					<td align="left" width="15%">
						<%=xButtonNext%>
					</td>
				</tr>
				<tr height="20px" valign="bottom">
					<td nowrap align="left" width="100%" colspan="4">
						<!--見出し・明細部-->
						<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
						<tr bgcolor="<% = GD_TABLE_TITLE %>">
							<td width="4%" height="14px" align="center">
								<font color="white">出力</font>
							</td>
							<td width="9%" height="14px" align="center">
								<font color="white">請求書番号</font>
							</td>
							<td width="5%" height="14px" align="center">
								<font color="white">締ID</font>
							</td>
							<TD width="9%" height="14px" align="center">
								<FONT color="white">企業CD</FONT>
							</TD>
							<td width="25%" height="14px" align="center">
								<font color="white">企業名</font>
							</td>
							<TD width="6%" height="14px" align="center">
								<FONT color="white">店舗CD</FONT>
							</TD>
							<td width="22%" height="14px" align="center">
								<font color="white">店舗名</font>
							</td>
							<td width="10%" height="14px" align="center">
								<font color="white">請求金額</font>
							</td>			
							<td width="10%" height="14px" align="center">
								<font color="white">残高</font>
							</td>			
						</tr>
						<%For xIdx = 0 To UBound(agvalTblData,2)%>
						<%
								If agvalTblData(11,xIdx)<>"1" Then
									'請求額があり、今回締年月が検索年月以降の場合
									xSeikyusyo="<a href='Javascript:ajPopWin(" & agvalTblData(2,xIdx) & "," & """" & agvalTblData(3,xIdx) & """" & "," & """" & apWkTime & """" & "," & """" & "GDR060" & """" & ")'>" & agvalTblData(2,xIdx) & "</a>"
								Else
									xSeikyusyo=cfSetSpace(agvalTblData(2,xIdx))
								End If	

						%>
						<tr height="10px" bgcolor="<% = GD_TABLE_FIELD %>">
							<!--出力-->
							<td width="4%" align="center">
							<%If afZeroSeikyuCheck(CInt(agvalTblData(12,xIdx)), agvalTblData(3,xIdx)) Then%>
							    <%Response.Write "&nbsp;"%>
							<%Else%>
								<%If CInt(agvalTblData(9,xIdx)) = 0 then %>
								<input name="chkSentaku" type="checkbox" value="'<% = agvalTblData(2,xIdx) %>'">
								<%Else%>
								<input name="chkSentaku" type="checkbox" value="'<% = agvalTblData(2,xIdx) %>'" checked>
								<%End If %>
								<input type="hidden" name="hidSentakuAll" value="'<% = agvalTblData(2,xIdx) %>'"></td>
							<%End If %>
							<!--請求書番号-->
							<td width="9%" align="right" ><%= xSeikyusyo %></td>
							<!--締ID-->
							<td width="5%" align="center"><%= agvalTblData(3,xIdx) %></td>
							<!--企業CD-->
							<td width="9%" align="right" ><%= agvalTblData(4,xIdx) %></td>
							<!--企業名-->
							<td width="25%"><%= cfSetSpace(agvalTblData(5,xIdx)) %></td>
							<!--店舗CD-->
							<td width="6%" align="right">
								<%If agvalTblData(6,xIdx) = "0" Then%>
								&nbsp;</td>
								<%Else %>
								<%= agvalTblData(6,xIdx)%></td>
								<%End If%>
							<!--店舗名-->
							<td width="22%"><%= cfSetSpace(agvalTblData(7,xIdx)) %></td>
							<!--請求金額-->
							<td width="10%" align="right"><%= formatnumber(CLng(agvalTblData(8,xIdx)),0,-1,0,-1) %></td>
							<!--残高-->
							<td width="20%" align="right"><%= formatnumber(CLng(agvalTblData(10,xIdx)),0,-1,0,-1) %></td>
						</tr>
						<%Next%>
						</table>
					</td>
				</tr>
				</table>
			</div>
			<input type="hidden" name="hidSessionId" value="<%= Request("hidSessionId")%>">
			<input type="hidden" name="hidUserId"    value="<%= Request("hidUserId")%>">
			<input type="hidden" name="hidHakkoKbn"  value="1">
			<input type="hidden" name="rdoKbn"       value="<%= apintSelDispKbn%>">
			<input type="hidden" name="hidSeiYMF"    value="<%= apstrSelYM_From%>">
			<input type="hidden" name="hidSeiYMT"    value="<%= apstrSelYM_To%>">
			<input type="hidden" name="txtFrom"      value="<%= apstrInKigyoCd_From%>">
			<input type="hidden" name="txtTo"        value="<%= apstrInKigyoCd_To%>">
			<input type="hidden" name="txtSeiNoFrom" value="<%= apstrInSeiNo_From%>">
			<input type="hidden" name="txtSeiNoTo"   value="<%= apstrInSeiNo_To%>">
			<input type="hidden" name="txtKana"      value="<%= apstrInKigyoNM%>">
			
			<input type="hidden" name="chkZero"      value="<%= apintZeroFlg%>">
			<input type="hidden" name="chkZeroNomi"      value="<%= apintZeroNomiFlg%>">
			<input type="hidden" name="chkWebHakkouFukumu" value="<%= apintWebFukumuFlg%>">
			<input type="hidden" name="chkWebHakkouNomi"   value="<%= apintWebNomiFlg%>">
			<input type="hidden" name="rdoYusenzyuni"      value="<%= apintYusenzyuni%>">
			<input type="hidden" name="hidZeroSeikyuSyoStopMonth" value="<%=Request("hidZeroSeikyuSyoStopMonth")%>">

			<input type="hidden" name="hidMeisaiCnt">
		</form>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%

	Call csChkChgVal("frmMeisai.chkSentaku")

End Sub
%>

<%
Function afGetInvoiceStartDate()
'************************************************************************
'*  関数名    : Function afGetInvoiceStartDate() 
'*  機能概要  : [M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日]を取得
'*  引数      : 無し
'*  戻り値    : True:成功 False:失敗
'*  備考      : 無し
'*  更新履歴  : Rev 23.07.26 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) by 山下
'************************************************************************
    Dim xSql
    
    afGetInvoiceStartDate = False
    
    xSql = "SELECT CONVERT(Varchar, DATEADD(Month, -1, 適格請求書開始日), 111) FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) WHERE [ID] = 1"
    Call csWriteDebugLog("afGetInvoiceStartDate(meisai.asp)", "【SQL】" & xSql)
    
    'SQL実行
    Select Case cfGetSearchData(xSql, apstrInvoiceStartDate, False)
    Case SQL_SUCCESS
        'OK
        apstrInvoiceStartDate = CStr(apstrInvoiceStartDate)
    Case Else
        'SQL_DATA_NONE,SQL_NG
        apintErrCd = 99
        Call csOutputLogTxt(err.number, "afGetInvoiceStartDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gdr060")
        Exit Function
    End Select
    
    afGetInvoiceStartDate = True
    
End Function
%>

<%
Sub asMsgHTML()
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データがありません"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
<body onload="ajButtonOn();">
<center>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
	<center>
		<font color="red"><strong><%= xMsg%></strong></font>
	</center>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>

<%
function afZeroSeikyuCheck(vZeroSeikyuFlg, vSeikyuDate)
'************************************************************************
'*  関数名　　: afZeroSeikyuCheck 
'*  機能概要　: ゼロ円請求書かつゼロ円請求書発行停止年月以降の請求書か判定を行う
'*  引数　　　: vZeroSeikyuFlg ゼロ円請求書ﾌﾗｸﾞ
'*  　　　　　: vSeikyuDate 締ID
'*  戻り値　　: True ゼロ円請求書かつゼロ円請求書発行停止年月以降の請求書
'*  　　　　　: False それ以外
'*  備考　　　:
'*  更新履歴　: Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************

    Dim xSeikyuNengetsu
	Dim xSeikyuNen
	Dim xSeikyuTsuki
	Dim xSeikyuDate

    xSeikyuDate = LEFT (RIGHT (vSeikyuDate, 8), 6)
	xSeikyuNen = LEFT(xSeikyuDate, 4)
	xSeikyuTsuki = RIGHT(xSeikyuDate, 2)
	xSeikyuNengetsu = xSeikyuNen & "/" & xSeikyuTsuki

	If vZeroSeikyuFlg = 1 And apZeroSeikyuSyoStopMonth <= apstrSelYM_From Then
		afZeroSeikyuCheck = True
	ElseIf vZeroSeikyuFlg = 1 And apZeroSeikyuSyoStopMonth > apstrSelYM_From And apZeroSeikyuSyoStopMonth <= apstrSelYM_To Then
	    If apZeroSeikyuSyoStopMonth <= xSeikyuNengetsu Then
		    afZeroSeikyuCheck = True
		End If
	Else
		afZeroSeikyuCheck = False
	End If

End function
%>
