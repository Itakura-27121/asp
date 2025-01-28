<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  機能概要		: 請求対象一覧表示
'*  備考			:
'*  更新履歴　　	: 2004/12/22 Ver 001 版数を001とする  by 山村
'*  　　　　　　	: 2005/03/02 Ver 002 停止中企業に対する初期表示処理変更  by toho大森
'*           　　	: 2005/11/29 Ver 003 システム明細対応  by toho大森
'*  　　　　　　                      実行ボタン制御バグ対応  by toho大森
'*                  : 2006/06/20 Rev 6.6.22 検索条件追加に対応 by 安倍
'*                  : 2008/01/11 Rev 8.1.11 新環境バグ対応＊請求書がない場合、削除処理しないよう修正 by 飯塚
'*                  : 2009/05/08 Rev 9.5.8 請求先にメーカーを追加 by 鈴木
'*                  : 2010/10/25 Rev 10.10.14 WEB発行処理、優先順位追加　by東嶋
'*                  : 2011/05/16 Rev 11.5.16 表示条件に「振込」追加、WEB発行確定時のﾒｰﾙ送信処理追加　by 高木
'*                  : Rev 14.5.28 メール署名変更対応 by 土井
'*                  : 2014/07/15 Rev 14.7.15 表示条件項目変更、WEB発行確定全選択,全選択解除ボタン追加　by 酒匂
'*                  : Rev 15.3.16  2件目以降の出力時かつ請求書番号無しの場合、請求金額に1件前の請求金額が表示される不具合を修正 by 田坂
'*                  : Rev 15.4.15 企業単位に個別設定を行っている場合は、ﾒｰﾙｱﾄﾞﾚｽを個別ではなく、元のﾃﾞｰﾀ(D_請求)から取得する様修正 by tamura
'*                  : Rev 17.1.30 WEB請求お知らせメールの文言変更 by 末永
'*                  : Rev 17.3.30 請求モジュール名称変更に伴う、WEB請求お知らせメールの文言変更 by 末永
'*                  : Rev 19.1.4  【保守対応】WEB請求お知らせメールの文言変更 by tamura
'*                  : Rev 19.4.5 【保守対応】請求処理済正常化対応 by tamura
'*                  : Rev 20.1.10 No.76【保守】請求処理操作ログ追加 by 西野
'*                  : Rev 20.8.4 【保守対応】タイムアウト対応 タイムアウト時間変更(help-5844) by tamura
'*                  : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                  : Rev 23.7.12　V2A9-467 アスピットからの請求書におけるレイアウト変更（s-1211） by 横尾
'*                  : Rev 23.12.7  V2A9-98  食の安心情報サービス　リニューアル（s-1162） by 松尾
'*                  : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'*                  : Rev 25.1.28 V2A9-1181 WEB発行確定時に送信されるメールの文言変更の件（s-1401） by 鈴木隆士
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin;
function ajPopWin(jNo, apWkTime, apCallProgramId){
	asWindowClose();
	subWin = window.open('pop.asp?hidNo='+jNo+'&hidKbn='+<%=Request("rdoSeikyu") %>+'&hidMonth='+<%=Request("selYear") & Request("selMonth")%>+'&apWkTime='+apWkTime+'&apCallProgramId='+apCallProgramId,'winMeisai','Width=600,Height=710,toolbar=no,menubar=no,scrollbars=1,status=no,location=no,resizable=yes');
	subWin.moveTo(0,0);
}

function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

function ajCommandOk()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif"
	parent.fraCommand.imgExec.disabled=false;
	parent.fraCommand.imgExec.src="../images/jikko.gif"
}

function ajCommandNo()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraCommand.imgKensaku.disabled=true;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disble.gif"
	parent.fraCommand.imgExec.disabled=true;
	parent.fraCommand.imgExec.src="../images/jikko_disble.gif"
}

//-->
</SCRIPT>
</HEAD>

<%
	'■変数宣言
	Dim apResult
	Dim apCnt
	Dim apListDat()
	Dim apRcdNum
	Dim apWkTime
	'検索条件
	Dim apDispKensu			        '表示件数
	Dim apCdFrom			        'コードFrom
	Dim apCdTo				        'コードTo
	Dim apSeikyuFlg			        '請求先
	Dim apLikeName			        '名称
	Dim apMonth				        '請求年月
	Dim apMonthPrev			        '請求年月の前月
	Dim apDispFlg			        '処理(0:未、1:済、2:全て)
	Dim apKaikakeShime		        '表示条件(買掛締)
	Dim apUrikakeSagaku		        '表示条件(売掛差額無)
	Dim apMikenpin			        '表示条件(未検品無)
	Dim apNyukinZumi		        '表示条件(入金済)
	Dim apJidouHikiotoshi	        '表示条件(自動引落分)
	Dim apSeikyuType		        '請求処理(1:本請求処理、0:仮請求処理)

	Dim apWebhakou			        'WEB発行区分
	Dim apWebhakoumikaku	        'WEB発行未確定分
	Dim apZeroNo                    '0円含まない
	Dim apZeroOnly                  '0円のみ
	Dim apYuusenjyuni		        '優先順位（０：選択無し　１：高　２：中　３：低）
    Dim apTekikakuSeikyuStartMonth	'適格請求書開始年月
    Dim apZeroSeikyuSyoStopMonth	'ゼロ円請求書発行停止年月
	
	Dim apHurikomi			'--- 表示条件(振込)
	
	Dim apStrMailSendErr	'--- メール送信失敗時のメッセージ
	
	Const P_CON_SIGNATURE1 = "ご利用ありがとうございました"					'--- 署名1
	Const P_CON_SIGNATURE2 = "************************************************************"	'--- 署名2
	'Const P_CON_SIGNATURE3 = "**　株式会社ＡＳＰＩＴ"					'--- 署名3
	'Const P_CON_SIGNATURE4 = "**  問合せURL ： https://faspi824.securesites.net/contact/"	'--- 署名4
	Const P_CON_SIGNATURE3 = "**  お問い合わせにつきましては、"
	Const P_CON_SIGNATURE4 = "**  株式会社アスピット"
	Const P_CON_SIGNATURE5 = "**  aspit.ml@f-aspit.com　までお問い合わせ下さい"
	
	Server.ScriptTimeout=600
	
	'ﾒｲﾝ
	Call Main
	
	Call cfCloseDataBase

%>

<%
Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*              : 2009/05/08 Rev 9.5.8 請求先にメーカーを追加 by 鈴木
'*              : 2011/05/16 Rev 11.5.16 表示条件に「振込」追加、WEB発行確定時のﾒｰﾙ送信処理追加　by 高木
'*              : Rev 20.1.10 No.76【保守】請求処理操作ログ追加 by 西野
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim wshShell
	Dim xSql

'On Error Resume Next
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(999)
		Exit Sub
	End If
	
	'変数に値を設定
	apRcdNum                 = Request("hidRecNum")
	apWkTime                 = Request("hidWkTime")
	If apWkTime = "" Then
		apWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	End If
	'変数に値を設定（検索条件）
	apDispKensu              = Request("selHyoujiKensuList")
	apCdFrom                 = Request("txtCdF")
	apCdTo                   = Request("txtCdT")
	apSeikyuFlg              = Request("rdoSeikyu")
	apLikeName               = Request("txtLikeName")
	apMonth                  = Request("selYear") & "/" & Request("selMonth")
	apMonthPrev              = Format(DateAdd("m", -1, CDate(apMonth & "/01")), "yyyy/mm")
	apDispFlg                = Request("rdoSyori")
	apKaikakeShime           = Request("chkKaikakeShime")
	apUrikakeSagaku          = Request("chkUrikakeSagaku")
	apMikenpin               = Request("chkMikenpin")
	apNyukinZumi             = Request("chkNyukinZumi")
	apJidouHikiotoshi        = Request("chkJidouHikiotoshi")
	apSeikyuType             = Request("rdoSeikyuType")
	apWebhakou               = Request("chkWebhakkou")
	apWebhakoumikaku         = Request("chkWebhakkoumikakute")
	apZeroNo                 = Request("chkZeroNo")
	apZeroOnly               = Request("chkZeroOnly")
	apYuusenjyuni            = Request("chkYusenzyuni")
	apHurikomi		         = Request("chkHurikomi")
	apZeroSeikyuSyoStopMonth = Request("hidZeroSeikyuSyoStopMonth")
	
	apStrMailSendErr = ""
    '適格請求書開始年月を取得
    If Not(afGetTekikakuSeikyuStartMonth(apTekikakuSeikyuStartMonth)) Then	
        Exit Sub
    End If

	'処理分岐
	Select Case CStr(Request("hidPhase"))
		Case "0"	'▼検索結果取得▼
			'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_H()
			apcntStatus = 20
			'☆☆☆　Satus表示　☆☆☆☆

            Call csOutputLogTxt("【検索結果取得】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
			'ワークに請求データを登録
			If Not(afSetData) Then
				Exit Sub
				Call csClsPGSTATUS()	
			End If
			
		Case "1"	'▼明細ページ遷移▼
            Call csOutputLogTxt("【明細ページ遷移】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
			'処理対象データの更新
			If Not(afUpdData) Then
				Exit Sub
			End If
		
		Case "2"	'▼請求締処理実行開始▼
            Call csOutputLogTxt("【請求締処理実行開始】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
            '処理対象データの更新
			If Not(afUpdData) Then
				Exit Sub
			End If
			'処理ステータスをセット
			xSql = ""
			xSql = xSql & "UPDATE WD_請求処理"
			xSql = xSql & "   SET 処理ｽﾃｰﾀｽ = 0"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時 = '" & apWkTime & "'"
			xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ = 1"
            Call csOutputLogTxt("【請求締EXE起動前　処理対象の更新】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
			objConn.execute xSql
			If Err<>0 Then
				'エラー
				Call asDisplayMsg(99)
				Exit Sub
			End If
			
			'請求締EXEを起動
			Set wshShell = Server.CreateObject("WScript.Shell")
            
			'請求年月が適格請求書開始年月以降かどうかで分岐
            If apTekikakuSeikyuStartMonth <= apMonth Then 
			    wshShell.Run SERVER_EXEPATH & "gdp031.exe " & apWkTime & "," & Session.SessionID & "," & ASPIT_TYPE
            Else
			    wshShell.Run SERVER_EXEPATH & "gdp030.exe " & apWkTime & "," & Session.SessionID & "," & ASPIT_TYPE
            End If

			Set wshShell=Nothing
			'処理中ﾃﾞｰﾀ取得
			Call asGetSyoriData
			Exit Sub
			
		Case "3"	'▼請求締処理実行中▼
            Call csOutputLogTxt("【請求締処理実行中】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
			'処理中ﾃﾞｰﾀ取得
			Call asGetSyoriData
			Exit Sub
			
		Case "5"	'▼請求書削除▼
            Call csOutputLogTxt("【請求書削除】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
			'処理フラグを更新して、企業単位に削除
			if afUpdData then
				'選択した請求書を削除
				If afDeleteSeikyusyo = True Then
					asDisplayMsg(10)
				End If
			end if
		
		Case "7"	'▼WEB請求確定▼
            Call csOutputLogTxt("【WEB請求確定】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
			if Not(afUpdData) then
				asDisplayMsg(99)
				exit sub
			end if
			
			If afWebhakkoukakutei = True Then				
				asDisplayMsg(12)
			else
				asDisplayMsg(99)
			End If
			Exit Sub
		Case "99"  '▼調整金額入力後▼
			Call csOutputLogTxt("【調整金額入力】Main(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
			'処理対象データの更新
			If Not(afUpdData) Then
				Exit Sub
			End If
			
	End Select
		
	'ﾃﾞｰﾀ取得
	If Not(afGetData) Then
		Exit Sub
	End If
	
	'明細HTML表示
	Call asEditHTMLHed

End Sub
%>

<%
Function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: 処理対象ﾃﾞｰﾀの更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*            : 2009/05/08 Rev 9.5.8 請求先が仕入先の場合、前月再集計チェックを追加 by 鈴木
'*            : 2014/07/15 Rev 14.7.15 ﾍﾟｰｼﾞ遷移した際、Web発行ﾌﾗｸﾞのﾁｪｯｸﾎﾞｯｸｽが全行に表示されるバグ修正 by 酒匂
'*            : Rev 20.1.10 No.76【保守】請求処理操作ログ追加 by 西野
'************************************************************************
	Dim xSql
	Dim xOutCnt
	Dim xInnerCnt
	Dim xCheckd
	Dim xKigyoCd
	Dim xSeikyuNo
	Dim iFlg
	dim xwebCheckd
	
On Error Resume Next
	
	afUpdData = False

    Call  csOutputLogTxt("【処理対象ﾃﾞｰﾀの更新】afUpdData(list.asp)：チェックされた項目の処理対象ﾌﾗｸﾞをｵﾝにしてそれ以外はオフに設定",  xSql, "Error", "gdf020_" & Session("LOGONID"))

	'チェックされた項目を配列に格納
	xCheckd = Split(Request("chkSeikyu"), ",")
	'企業CDを配列に格納
	xKigyoCd = Split(Request("hidKigyo"), ",")
	'請求書番号を配列に格納
	'xSeikyuNo = Split(Request("hidSeikyu"), ",")
	
	'チェックされた項目の処理対象ﾌﾗｸﾞをｵﾝにしてそれ以外はオフに設定
	For xOutCnt = 0 To UBound(xKigyoCd)
		iFlg = 0
		For xInnerCnt = 0 To UBound(xCheckd)
			If CLng(xKigyoCd(xOutCnt)) = CLng(Left(Trim(xCheckd(xInnerCnt)), 8)) Then
				iFlg = 1
				Exit For
			End If
		Next
		
		xSql = ""
		xSql = xSql & "UPDATE WD_請求処理"
		xSql = xSql & "   SET 処理対象ﾌﾗｸﾞ = " & iFlg
		xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時     = '" & apWkTime & "'"
		xSql = xSql & "   AND 請求先企業CD = " & Trim(xKigyoCd(xOutCnt))
		xSql = xSql & "   AND 企業CD       = 0"
        Call  csOutputLogTxt(Err.number,  xSql, "Error", "gdf020_" & Session("LOGONID"))
		
		objConn.execute xSql
		If Err <> 0 Then
			Call asDisplayMsg(99)
			Exit Function
		End if
	Next

    '*******  web発行ﾌﾗｸﾞチェック
	'チェックされた項目を配列に格納
	'xwebCheckd = Split(Request("chkwebhakou"), ",")
	'企業CDを配列に格納
	'xKigyoCd = Split(Request("hidKigyo"), ",")
	'請求書番号を配列に格納
	xSeikyuNo = Split(Request("hidSeikyu"), ",")

	'チェックされた項目の処理対象ﾌﾗｸﾞをｵﾝにしてそれ以外はオフに設定
'	For xOutCnt = 0 To UBound(xKigyoCd)
'		iFlg = 2
'		For xInnerCnt = 0 To UBound(xwebCheckd)
'			If CLng(xKigyoCd(xOutCnt)) = CLng(Left(Trim(xwebCheckd(xInnerCnt)), 8)) Then
'				iFlg = 1
'				Exit For
'			End If
'		Next
		
'		xSql = ""
'		xSql = xSql & "UPDATE WD_請求処理"
'		xSql = xSql & "   SET Web発行ﾌﾗｸﾞ = " & iFlg
'		xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
'		xSql = xSql & "   AND 作成日時     = '" & apWkTime & "'"
'		xSql = xSql & "   AND 請求先企業CD = " & Trim(xKigyoCd(xOutCnt))
'		xSql = xSql & "   AND 企業CD       = 0"
'		xSql = xSql & "   AND Web発行ﾌﾗｸﾞ   <> 0"
'		objConn.execute xSql
'		If Err <> 0 Then
'			Call asDisplayMsg(99)
'			Exit Function
'		End if
'	Next
	
	'伝票単位にループ
	If Trim(CStr(Request("hidSeikyu"))) <> "" Then
		xSeikyuNo = Split(Request("hidSeikyu"), ",")
		
		For xIdx = 0 To UBound(xSeikyuNo)		
			xFlag=2
			If Trim(CStr(Request("chkwebhakou"))) <> "" Then
				' チェックされた項目を配列に格納
				xwebCheckd = Split(Request("chkwebhakou"), ",")
				For xJdx = 0 To UBound(xwebCheckd)
					If Trim(xSeikyuNo(xIdx)) = Mid(Trim(CStr(xwebCheckd(xJdx))), 9) Then
						'チェックあり
						xFlag = 1
						Exit For
					End If
				Next
			end if
		
			xSql = ""
			xSql = xSql & "UPDATE WD_請求処理"
			'xSql = xSql & "   SET Web発行ﾌﾗｸﾞ = " & xFlag
			xSql = xSql & "   SET Web発行ﾌﾗｸﾞ = " 
			xSql = xSql & "     CASE WHEN WD_請求処理.Web発行ﾌﾗｸﾞ=0 THEN 0 ELSE " & xFlag & " END"
			xSql = xSql & " FROM WD_請求処理"
			xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時     = '" & apWkTime & "'"
			xSql = xSql & "   AND 請求書番号 = '" & Trim(xSeikyuNo(xIdx)) & "'"
			xSql = xSql & "   AND 企業CD       = 0"
		    Call  csOutputLogTxt("【WEB発行ﾌﾗｸﾞの更新】afUpdData(list.asp)" & Err.number,  xSql, "Error", "gdf020_" & Session("LOGONID"))
			objConn.execute xSql
			If Err <> 0 Then
				Call asDisplayMsg(99)
				Exit Function
			End if
		Next
	end if

	
	If (apSeikyuFlg = "2") Then
		'請求先が仕入先の場合、前月再集計ﾌﾗｸﾞのチェックを更新
		Dim xIdx
		Dim xJdx
		Dim xkdx
		Dim xFlag
		Dim xKeyZengetsu
		Dim xKeyChecked
		xKeyZengetsu = Split(Request("hidZengetsuKey"), ",")
		xKeyChecked  = Split(Request("chkZengetsu"), ",")
		For xIdx = 0 To UBound(xKeyZengetsu)
			xFlag = 0
			For xJdx = 0 To UBound(xKeyChecked)
				If (Trim(xKeyZengetsu(xIdx)) = Trim(xKeyChecked(xJdx))) Then
					'チェックあり
					xFlag = 1
					Exit For
				End If
			Next
			'SQL作成
			xSql = ""
			xSql = xSql & "UPDATE WD_請求処理"
			xSql = xSql & "   SET 前月再集計ﾌﾗｸﾞ =  " & xFlag
			xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時       = '" & apWkTime & "'"
			xSql = xSql & "   AND 請求先企業CD   =  " & Trim(Split(xKeyZengetsu(xIdx), "|")(0))
			xSql = xSql & "   AND 企業CD         =  " & Trim(Split(xKeyZengetsu(xIdx), "|")(1))
			'SQL実行
			objConn.execute xSql
            Call  csOutputLogTxt( Err.number,  xSql, "Error", "gdf020_" & Session("LOGONID"))
			If Err <> 0 Then
				Call asDisplayMsg(99)
				Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
				Exit Function
			End If
		Next
	End If
	
	afUpdData = True	

End Function
%>

<%
Function afDeleteSeikyusyo()
'************************************************************************
'*  関数名　　: afDeleteSeikyusyo() 
'*  版数　　　: 001
'*  機能概要　: 選択された請求書を削除する
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/06/21 Rev 6.6.22 新規作成 by 安倍
'*            : 2008/01/11 Rev 8.1.11 請求書がない場合、削除処理しないよう修正 by 飯塚
'*            : 2011/06/04 Rev 11.6.4 チェックされているデータをすべて削除するように修正 by 山村
'************************************************************************
	Dim xSql
	Dim xCheck
	Dim xIdx
	Dim xSeikyuNo()
	Dim xCnt

On Error Resume Next
	
	afDeleteSeikyusyo = False

	'◆◇◆◇ 削除対象を取得 ◇◆◇◆
	xSql = ""
	xSql = xSql & "SELECT 請求書番号"
	xSql = xSql & "  FROM WD_請求処理"
	xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時       = '" & apWkTime & "'"
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ=1"
	Select Case cfMkArraySearchData(xSql, xCnt, xSeikyuNo, False)
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		Call asDisplayMsg(13)
		Exit Function
	Case SQL_NG
		'エラー
		Call asDisplayMsg(99)
		Call csOutputLogTxt(Err.number,  xSql, "Error", "gdf020")
		Exit Function
	End Select
    Call  csOutputLogTxt("【請求書削除】afDeleteSeikyusyo(list.asp)",  "請求書番号=【" & xSeikyuNo(0,0) & "】", "Error", "gdf020_" & Session("LOGONID"))

'	If Trim(CStr(Request("chkSeikyu"))) <> "" Then
		' チェックされた項目を配列に格納
'		xCheck = Split(Request("chkSeikyu"), ",")
		objConn.BeginTrans

'		For xIdx = 0 To UBound(xCheck)
		For xIdx = 0 To UBound(xSeikyuNo,2)
			' 請求書番号を取得(企業CD8桁＋請求書番号)
'			xSeikyuNo = Mid(Trim(CStr(xCheck(xIdx))), 9)
			'If xSeikyuNo <> "" Then
				' D_請求書履歴から該当請求書の情報を削除
				xSql = "DELETE FROM D_請求書履歴 WHERE 請求書番号 = '" & xSeikyuNo(0,xIdx) & "'"
				objConn.Execute xSql
				If Err <> 0 Then
					objConn.RollbackTrans
					Call asDisplayMsg(99)
					Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
					Exit Function
				End If

				' D_請求書履歴明細から該当請求書の情報を削除
				xSql = "DELETE FROM D_請求書履歴明細 WHERE 請求書番号 = '" & xSeikyuNo(0,xIdx)& "'"
				objConn.Execute xSql
				If Err <> 0 Then
					objConn.RollbackTrans
					Call asDisplayMsg(99)
					Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
					Exit Function
				End If

				' D_仕入伝票HFから該当請求書の情報を削除
				xSql = "DELETE FROM D_仕入伝票HF WHERE 請求書番号 = '" & xSeikyuNo(0,xIdx)& "'"
				objConn.Execute xSql
				If Err <> 0 Then
					objConn.RollbackTrans
					Call asDisplayMsg(99)
					Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
					Exit Function
				End If
				
				' D_仕入伝票MFから該当請求書の情報を削除
				xSql = "DELETE FROM D_仕入伝票MF WHERE 請求書番号 = '" & xSeikyuNo(0,xIdx) & "'"
				objConn.Execute xSql
				If Err <> 0 Then
					objConn.RollbackTrans
					Call asDisplayMsg(99)
					Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
					Exit Function
				End If
				
			'End If
		Next
		objConn.CommitTrans
	'Else
		' チェックされた請求書が無ければ処理は行わない
	'	asDisplayMsg(8)
	'End If
	
	afDeleteSeikyusyo = True
	
End Function
%>

<%
Function afWebhakkoukakutei()
'************************************************************************
'*  関数名　　: afWebhakkoukakutei() 
'*  版数　　　: 001
'*  機能概要　: 選択された請求書（ＷＥＢ発行が立っているもののみ）のＷＥＢ発行済みにする
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Rev 6.6.22 新規作成 by 東嶋
'*            : 2011/05/16 Rev 11.5.16 表示条件に「振込」追加、WEB発行確定時のﾒｰﾙ送信処理追加　by 高木
'*            : 2011/06/04 Rev 11.6.4 画面単位でなく、チェック単位(WK内)で確定できるように修正　by 山村
'*            : Rev 20.1.10 No.76【保守】請求処理操作ログ追加 by 西野
'************************************************************************
	Dim xSql
	Dim xCheck
	Dim xIdx
	Dim xSeikyuNo()
	Dim xwebflgwk
	Dim xCnt
	
On Error Resume Next
	
	afWebhakkoukakutei = False
	
	'◆◇◆◇ WEB発行確定対象を取得 ◇◆◇◆
	xSql = ""
	xSql = xSql & "SELECT 請求書番号"
	xSql = xSql & "  FROM WD_請求処理"
	xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時       = '" & apWkTime & "'"
	xSql = xSql & "   AND Web発行ﾌﾗｸﾞ=1"
	xSql = xSql & "   AND 企業CD=0"

	Select Case cfMkArraySearchData(xSql, xCnt, xSeikyuNo, False)
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		Call asDisplayMsg(14)
		Exit Function
	Case SQL_NG
		'エラー
		Call asDisplayMsg(99)
		Call csOutputLogTxt(Err.number,  xSql, "Error", "gdf020")
		Exit Function
	End Select
    Call  csOutputLogTxt("【WEB発行済み対象】afWebhakkoukakutei(list.asp)",  "請求書番号=【" & xSeikyuNo(0,0) & "】", "Error", "gdf020_" & Session("LOGONID"))
	
	'If Trim(CStr(Request("chkwebhakou"))) <> "" Then
		
		' チェックされた項目を配列に格納
		'xCheck = Split(Request("chkwebhakou"), ",")

		'For xIdx = 0 To UBound(xCheck)
		For xIdx = 0 To UBound(xSeikyuNo,2)
			' 請求書番号を取得(企業CD8桁＋請求書番号)
			'xSeikyuNo = Mid(Trim(CStr(xCheck(xIdx))), 9)
			'If xSeikyuNo <> ""  Then
				' D_請求書履歴から該当請求書の情報をweb発行済みﾌﾗｸﾞを更新
				xSql = "UPDATE D_請求書履歴 SET WEB発行済ﾌﾗｸﾞ = 1 WHERE 請求書番号 = '" & xSeikyuNo(0,xIdx) & "' "		
                Call  csOutputLogTxt("【WEB発行済ﾌﾗｸﾞの更新】afWebhakkoukakutei(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
				objConn.Execute xSql
				If Err <> 0 Then
					'--- 上位処理にてメッセージ表示
''					Call asDisplayMsg(99)
					Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
					Exit Function
				End If
								
				'--- ﾒｰﾙ送信処理
				Dim xErrorMsg
				if not afSendMail(xSeikyuNo(0,xIdx), xErrorMsg) Then 
					apStrMailSendErr = apStrMailSendErr & xErrorMsg
					Call csOutputLogTxt(err.number, "afSendMail(Toukou.asp):メール送信失敗 " & apStrMailSendErr, "Error","GDF020")
					'Exit Function
				end if
			'End If
		Next
	'Else
		' チェックされた請求書が無ければ処理は行わない
		'asDisplayMsg(8)
	'End If
	
	afWebhakkoukakutei = True

End Function
%>

<%
Function afSendMail(pstrSeikyuNo, xErrorMsg)
'************************************************************************
'*  関数名　　: afSendMail() 
'*  版数　　　: 001
'*  機能概要　: 選択された請求書の相手先にﾒｰﾙ送信処理を行う
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2011/05/16 Rev 11.5.16 新規作成 by 高木
'*            : Rev 15.4.15 企業単位に個別設定を行っている場合は、ﾒｰﾙｱﾄﾞﾚｽを個別ではなく、元のﾃﾞｰﾀ(D_請求)から取得する様修正 by tamura
'*            : Rev 17.1.30 WEB請求お知らせメールの文言変更 by 末永
'*            : Rev 17.3.30 請求モジュール名称変更に伴う、WEB請求お知らせメールの文言変更 by 末永
'*            : Rev 19.1.4  【保守対応】WEB請求お知らせメールの文言変更 by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xUser()
Dim objBASP
Dim xBody
Dim xResult
Dim xFrom_Mail
Dim xRply_To
Dim xTitle

Dim xUserName
Dim xWEBTsuuchi
Dim xMail

'Dim xErrorMsg

	afSendMail = false
	
	'--- 情報取得
	xSql = ""
	xSql = xSql & " SELECT D_請求書履歴.請求書番号, D_請求書履歴.締日, D_請求.社名, D_請求.WEB請求確定通知, D_請求.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ,"
	xSql = xSql &		 " D_請求個別.社名, "
	xSql = xSql &		 " case when D_請求書履歴.企業区分 = 2 and D_請求個別.業者企業CD <> 0 then D_請求.WEB請求確定通知 else D_請求個別.WEB請求確定通知 end as WEB請求確定通知,"
	xSql = xSql &		 " case when D_請求書履歴.企業区分 = 2 and D_請求個別.業者企業CD <> 0 then D_請求.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ else D_請求個別.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ end as WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ,"
	xSql = xSql &		 " case when D_請求書履歴.企業区分 = 3 then M_企業.企業名称"
	xSql = xSql &			  " when D_請求書履歴.企業区分 = 2 then M_仕入先.仕入先名称"
	xSql = xSql &			  " when D_請求書履歴.企業区分 = 6 then M_ﾒｰｶｰ.ﾒｰｶｰ名称 end"
	
	xSql = xSql & " FROM D_請求書履歴"
	xSql = xSql &" left JOIN"
	xSql = xSql &	   " D_請求"
	xSql = xSql &	" ON D_請求書履歴.企業区分 = D_請求.企業区分"
	xSql = xSql &  " AND D_請求書履歴.企業CD = D_請求.企業CD"
	xSql = xSql &" left JOIN"
	xSql = xSql &	   " D_請求個別"
	xSql = xSql &	" ON D_請求書履歴.企業区分 = D_請求個別.企業区分"
	xSql = xSql &  " AND D_請求書履歴.企業CD = D_請求個別.企業CD"
	xSql = xSql &  " AND D_請求書履歴.店舗CD = D_請求個別.店舗CD"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql &	   " M_企業"
	xSql = xSql &	" ON D_請求書履歴.企業CD = M_企業.企業CD"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql &	   " M_仕入先"
	xSql = xSql &	" ON D_請求書履歴.企業CD = M_仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql &	   " M_ﾒｰｶｰ"
	xSql = xSql &	" ON D_請求書履歴.企業CD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"

	xSql = xSql &" WHERE D_請求書履歴.請求書番号 = '" & pstrSeikyuNo & "' "
	
	xSql = xSql & " GROUP BY D_請求書履歴.請求書番号, D_請求書履歴.締日, D_請求.社名, D_請求.WEB請求確定通知, D_請求.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ,"
	xSql = xSql &		 " D_請求個別.社名, "
	xSql = xSql &		 " case when D_請求書履歴.企業区分 = 2 and D_請求個別.業者企業CD <> 0 then D_請求.WEB請求確定通知 else D_請求個別.WEB請求確定通知 end,"
	xSql = xSql &		 " case when D_請求書履歴.企業区分 = 2 and D_請求個別.業者企業CD <> 0 then D_請求.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ else D_請求個別.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ end,"
	xSql = xSql &		 " case when D_請求書履歴.企業区分 = 3 then M_企業.企業名称"
	xSql = xSql &			  " when D_請求書履歴.企業区分 = 2 then M_仕入先.仕入先名称"
	xSql = xSql &			  " when D_請求書履歴.企業区分 = 6 then M_ﾒｰｶｰ.ﾒｰｶｰ名称 end"

	Select Case cfMkArraySearchData(xSql,xCnt,xUser,false)
	Case SQL_NG	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afSendMail(list.asp):【エラー(SQL_NG)】" & xsql , "Error","GDF020")
''		Call asDisplayMsg(99)
		Exit Function
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
''		afSendMail = True
		Call csOutputLogTxt(err.number, "afSendMail(list.asp):【データなし(SQL_DATA_NONE)】" & xsql , "Error","GDF020")
		Exit Function
	End Select
	
	'--- D_請求個別にデータがあれば、D_請求個別情報が対象
	if not isnull(xUser(6,0)) or xUser(6,0) <> "" then
		'--- D_請求個別情報が対象
		xUserName = xUser(5,0)
		xWEBTsuuchi = xUser(6,0)
		xMail = xUser(7,0)
	else
		'--- D_請求情報が対象
		xUserName = xUser(2,0)
		xWEBTsuuchi = xUser(3,0)
		xMail = xUser(4,0)
	end if	
	
	'■処理終了条件
	if xWEBTsuuchi <> "1" then
	'--- 請求確定通知を配信しない
		afSendMail = True
		Exit Function
	elseif isnull(xMail) or xMail = "" then
	'--- ﾒｰﾙｱﾄﾞﾚｽ情報がない
''		afSendMail = True
		apStrMailSendErr = apStrMailSendErr & "【請求番号】：" & pstrSeikyuNo & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;【仕入先名称】：" & xUser(8,0) & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
		apStrMailSendErr = apStrMailSendErr & "【送信先ﾒｰﾙｱﾄﾞﾚｽ】：" & xMail  & "<br><br>"
		Exit Function
	end if	

	'■相手先名
	if xUserName = "" or isnull(xUserName) then
		xUserName = xUser(8,0)
	end if
	
	'■送信元情報
	xFrom_Mail = "<" & MAIL_ADDRESS_FROM & ">"
	xRply_To = "<" & MAIL_ADDRESS_FROM & ">"

	'■表示するﾃﾞｰﾀをｾｯﾄ
	'***** ﾀｲﾄﾙをｾｯﾄ *****
	xTitle = "【ASPIT】請求書確認のお知らせ"
			
	'***** 本文 *****
	xBody = ""
	xBody = xBody & vbCrlf & xUserName & "　御中" & vbCrlf & vbCrlf
	xBody = xBody & "WEB発行が確定されました。請求書発行画面にて請求書を確認してください。" & vbCrlf & vbCrlf
	xBody = xBody & "【請求書情報】" & vbCrlf
	xBody = xBody & "　（請求月）　　" & Left(xUser(1,0),7) & vbCrlf
	xBody = xBody & "　（請求書№）　" & xUser(0,0) & vbCrlf & vbCrlf
    xBody = xBody & "請求書は以下手順でご確認ください。" & vbCrlf & vbCrlf
    xBody = xBody & "ASPITシステムログオン後" & vbCrlf
    xBody = xBody & "①TOPページ画面上部にあるアプリケーションメニュー「アスピットからの請求書」ボタン押下（オレンジ色の四角いボタンです）" & vbCrlf
    xBody = xBody & " 　↓" & vbCrlf
    xBody = xBody & "②「請求書発行」ボタン押下" & vbCrlf
    xBody = xBody & " 　↓" & vbCrlf
    xBody = xBody & "③（画面右上）請求年月を指定し検索ボタン押下" & vbCrlf
    xBody = xBody & " 　※もしくは確定通知メールに記載されている請求書番号を指定" & vbCrlf
    xBody = xBody & " 　↓" & vbCrlf
    xBody = xBody & "④「出力」のチェックボックスにチェックを入れプレビューボタン押下" & vbCrlf
    xBody = xBody & " 　↓" & vbCrlf
    xBody = xBody & "請求書が表示されます。" & vbCrlf & vbCrlf
    xBody = xBody & "何かご不明な点がございましたらお問い合わせください。" & vbCrlf & vbCrlf
    xBody = xBody & "問合せ窓口：管理グループ　050-2030-6789" & vbCrlf & vbCrlf

	xBody = xBody & P_CON_SIGNATURE1 & vbCrlf
	xBody = xBody & P_CON_SIGNATURE2 & vbCrlf
	xBody = xBody & P_CON_SIGNATURE3 & vbCrlf
	xBody = xBody & P_CON_SIGNATURE4 & vbCrlf
	xBody = xBody & P_CON_SIGNATURE5 & vbCrlf
	xBody = xBody & P_CON_SIGNATURE2 & vbCrlf
	
	'■該当者へメール送信
	Set objBASP = Server.CreateObject("BASP21")
	'エラー対応用にエラーメッセージを作成
	xErrorMsg = ""
	xErrorMsg = xErrorMsg & "【請求番号】：" & pstrSeikyuNo & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;【仕入先名称】：" & xUser(8,0) & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
	xErrorMsg = xErrorMsg & "【送信先ﾒｰﾙｱﾄﾞﾚｽ】：" & xMail  & "<br><br>"
	
	'送信処理
	xResult = objBASP.SendMail(MAIL_SV_ADDRESS, xMail & vbTab & "reply-to" & vbTab & xRply_To, xFrom_Mail, xTitle, xBody,"")
	xResult = objBASP.Result

'	'エラーメッセージセット
'	if xResult < 0 then
'		apStrMailSendErr = apStrMailSendErr & xErrorMsg
'	end if
	
	Set objBASP=Nothing

	afSendMail = true

End Function
%>

<%
Function afGetFlgKaikakejime(vstrSeikyuNo)
'************************************************************************
'*  関数名　　: afGetFlgKaikakejime() 
'*  版数　　　: 001
'*  機能概要　: 指定請求番号の買掛締フラグを取得する
'*  引数　　　: vstrSeikyuNo:請求書番号
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/06/21 Rev 6.6.22 新規作成 by 安倍
'*            : 2008/01/11 Rev 8.1.11 請求書がない場合、削除処理しないよう修正 by 飯塚
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xCnt

On Error Resume Next
	
	afGetFlgKaikakejime = 0
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 買掛締ﾌﾗｸﾞ"
	xSql = xSql & "  FROM D_請求書履歴"
	xSql = xSql & " WHERE 請求書番号 = '" & vstrSeikyuNo & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
			'データ無し処理
			Exit Function
	End Select
	
	afGetFlgKaikakejime = xTemp(0,0)
End Function
%>

<%
Sub asGetSyoriData()
'************************************************************************
'*  関数名　　: asGetSyoriData() 
'*  版数　　　: 001
'*  機能概要　: 処理中ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xCnt
	Dim xRate

On Error Resume Next
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 請求先企業CD"
	xSql = xSql & "     , 請求先企業名称"
	xSql = xSql & "     , TBL_件数.件数"
	xSql = xSql & "  FROM WD_請求処理"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "             , COUNT(請求先企業CD) 件数"
	xSql = xSql & "          FROM WD_請求処理"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時 = '" & apWkTime & "'"
	xSql = xSql & "           AND 処理対象ﾌﾗｸﾞ = 1"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "       ) TBL_件数"
	xSql = xSql & "    ON WD_請求処理.SESSIONID = TBL_件数.SESSIONID"
	xSql = xSql & "   AND WD_請求処理.作成日時 = TBL_件数.作成日時"
	xSql = xSql & " WHERE WD_請求処理.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND WD_請求処理.作成日時 = '" & apWkTime & "'"
	xSql = xSql & "   AND WD_請求処理.処理ｽﾃｰﾀｽ IN (1,0)"
	xSql = xSql & "   AND WD_請求処理.企業CD = 0 "
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ = 1"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       WD_請求処理.処理ｽﾃｰﾀｽ DESC"
	xSql = xSql & "     , WD_請求処理.請求先企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
		Case SQL_DATA_NONE, SQL_DATA_DEL
			If Request("hidPhase")="3" Then
				xSql = ""
				xSql = xSql & "SELECT *"
				xSql = xSql & "  FROM WD_請求処理"
				xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
				xSql = xSql & "   AND 作成日時 = '" & apWkTime & "'"
				xSql = xSql & "   AND 処理ｽﾃｰﾀｽ = 3"
				Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
					Case SQL_DATA_NONE,SQL_DATA_DEL
						Call asDisplayMsg(9)
					Case SQL_SUCCESS
						Call asDisplayMsg(11)
					Case SQL_NG
						Call asDisplayMsg(99)
						Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
				End select
			Else
				Call asDisplayMsg(8)
			End If
			Exit Sub
	
		Case SQL_NG
			Call asDisplayMsg(99)
			Exit Sub
			
	End Select
	
	xRate=100-Int((CInt(xCnt)/CInt(xTemp(2,0)))*100)
	
%>
<body>
<meta HTTP-EQUIV="Refresh" CONTENT="5;URL=list.asp?hidPhase=3&selHyoujiKensuList=<%=Request("selHyoujiKensuList")%>&rdoSeikyu=<%=Request("rdoSeikyu")%>&selYear=<%=Request("selYear")%>&selMonth=<%=Request("selMonth")%>&hidWkTime=<%=apWkTime%>">
<table WIDTH="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr height="100%" valign="middle">
	<td WIDTH="100%" align="center">
		<form name="frmSeikyu" action="list.asp" target="_self" method="post">
			<font color="red"><b>5秒毎に画面は更新されます(終了まで画面は閉じないでください)</b></font>
			<table WIDTH="500px" height="60px" BORDER="1" CELLSPACING="1" CELLPADDING="1">
			<tr height="50%" bgcolor="<% = GD_TABLE_FIELD %>">
				<td WIDTH="100%" colspan="2">
					<MARQUEE><B>[<%=xTemp(0,0) & "]　" & xTemp(1,0) & "　処理中"%></B></MARQUEE>
				</td>
			</tr>
			<tr height="50%">
				<%If CInt(xRate)=0 Then%>
				<td WIDTH="*"></td>
				<%Else%>
				<td WIDTH="<%=xRate%>%" bgcolor="<% = GD_TABLE_TITLE %>" align="center">
					<font color="white"><%=xRate%>%</font>
				</td>
				<td WIDTH="*"></td>
				<%End If%>
			</tr>
			</table>
		</form>
	</td>
</tr>
</table>
</meta>
</body>
<%	
End Sub
%>

<%
Function afSetData()
'************************************************************************
'*  関数名　　: afSetData() 
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀの取得(WK INS)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*            : 2009/05/08 Ver 002 請求先にメーカーを追加 by 鈴木
'*            : 2011/05/16 Rev 11.5.16 表示条件に「振込」追加、WEB発行確定時のﾒｰﾙ送信処理追加　by高木
'*            : 2014/07/15 Rev 14.7.15 表示条件項目変更、WEB発行確定全選択,全選択解除ボタン追加　by 酒匂
'*            : Rev 19.4.5 【保守対応】請求処理済正常化対応 by tamura
'*            : Rev 20.1.10 No.76【保守】請求処理操作ログ追加 by 西野
'*            : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	Dim xIdx
	Dim xDenp()
	Dim xTmpCnt
	Dim xFromDay
	Dim xToDay
	Dim xEndDay
	Dim xFromDay2
	Dim xDayTemp()
	
'On Error Resume Next

	afSetData = False

	Call  csOutputLogTxt("【検索実行】afSetData(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
	
	'◆◇◆◇ 他ユーザーによる請求処理をチェック ◇◆◇◆
	xSql = ""
	xSql = xSql & "SELECT 請求先企業CD"
	xSql = xSql & "  FROM WD_請求処理"
	xSql = xSql & " WHERE 処理ｽﾃｰﾀｽ IN (0,1)"
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ=1"
	Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
		Case SQL_SUCCESS
			'データ有（他ユーザが請求処理実行中）
			Call asDisplayMsg(7)
			Exit Function
		Case SQL_NG
			'エラー
			Call asDisplayMsg(99)
			Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
			Call csOutputLogTxt(Err.number,  xSql, "Error", "gdf020")
			Exit Function
	End Select

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'◆◇◆◇ 同一キーのワークデータ削除(キー違反エラー防止) ◇◆◇◆
	'SQL作成
	xSql = ""
	xSql = xSql & "DELETE"
	xSql = xSql & "  FROM WD_請求処理"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apWkTime & "'"
	'SQL実行
	xCnt=0
	objConn.execute xSql,xCnt	
	'エラーの場合、メッセージ表示
	If Err<>0 Then
		Call asDisplayMsg(99)
		Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
		Exit Function
	End If
	
	'◆◇◆◇ ワークデータ作成(請求先ごとに分岐) ◇◆◇◆
	Select Case apSeikyuFlg
		
		Case "3"	'▼▼▼▼企業請求▼▼▼▼
			'SQL作成
			xSql = ""
			xSql = xSql & "INSERT INTO WD_請求処理"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 企業区分"
			xSql = xSql & "     , 請求先企業CD"
			xSql = xSql & "     , 請求先企業名称"
			xSql = xSql & "     , 店舗件数"
			xSql = xSql & "     , 請求額"
			xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
			xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
			xSql = xSql & "     , 請求書発行"
			xSql = xSql & "     , 請求書番号"
			xSql = xSql & "     , 請求年月"
			xSql = xSql & "     , 請求対象年月日F"
			xSql = xSql & "     , 請求対象年月日T "
			xSql = xSql & "     , Web発行ﾌﾗｸﾞ "
			xSql = xSql & "     , Web発行済ﾌﾗｸﾞ "
			xSql = xSql & "     , 締区分 "
			xSql = xSql & "     , ゼロ円請求書ﾌﾗｸﾞ )"
			xSql = xSql & "SELECT '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apWkTime & "'"
			xSql = xSql & "     , 3"
			xSql = xSql & "     , TBL_請求.企業CD"
			xSql = xSql & "     , M_企業.企業名称 + IsNull('　【' + M_店舗.店舗名称 + '】','')"
			xSql = xSql & "     , CASE WHEN TBL_履歴.店舗CD <> 0 THEN 1 ELSE TBL_請求.現店舗数 + IsNull(TBL_店舗数.件数, 0) END"
			'請求年月が適格請求書開始年月以降かどうかで分岐
            If apTekikakuSeikyuStartMonth <= apMonth Then 
                xSql = xSql & "     , 計算列_標準税率対象合計 + 計算列_標準税率消費税"
			Else
                xSql = xSql & "     , 当月請求金額 + 当月消費税"
			End If     
			xSql = xSql & "     , 9"
			If CInt(apDispFlg) = 0 Then
				'未処理分で検索
				xSql = xSql & ", 1 "
			Else
				'処理分で検索
				xSql = xSql & ", 0 "
			End If
			xSql = xSql & "     , IsNull(TBL_履歴.発行ﾌﾗｸﾞ, 0)"
			xSql = xSql & "     , IsNull(TBL_履歴.請求書番号, '')"
			xSql = xSql & "     , '" & apMonth & "'"
			xSql = xSql & "     , CASE TBL_請求.請求期間区分 "
			xSql = xSql & "       WHEN 0 THEN '" & apMonth & "/01'"
			xSql = xSql & "       WHEN 1 THEN (CASE TBL_請求.請求開始月 "
			xSql = xSql & "                    WHEN 1  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 1 THEN '" & CInt(left(apMonth,4)-1) & "/08/01' "
			xSql = xSql & "                                  WHEN 7 THEN '" & CInt(left(apMonth,4)) & "/02/01' END) "
			xSql = xSql & "                    WHEN 2  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/09/01' "
			xSql = xSql & "                                  WHEN 8 THEN '" & CInt(left(apMonth,4)) & "/03/01' END) "
			xSql = xSql & "                    WHEN 3  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 3 THEN '" & CInt(left(apMonth,4)-1) & "/10/01' "
			xSql = xSql & "                                  WHEN 9 THEN '" & CInt(left(apMonth,4)) & "/04/01' END) "
			xSql = xSql & "                    WHEN 4  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 4  THEN '" & CInt(left(apMonth,4)-1) & "/11/01' "
			xSql = xSql & "                                  WHEN 10 THEN '" & CInt(left(apMonth,4)) & "/05/01' END) "
			xSql = xSql & "                    WHEN 5  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 5  THEN '" & CInt(left(apMonth,4)-1) & "/12/01' "
			xSql = xSql & "                                  WHEN 11 THEN '" & CInt(left(apMonth,4)) & "/06/01' END) "
			xSql = xSql & "                    WHEN 6  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 6  THEN '" & CInt(left(apMonth,4)) & "/01/01' "
			xSql = xSql & "                                  WHEN 12 THEN '" & CInt(left(apMonth,4)) & "/07/01' END) "
			xSql = xSql & "                    WHEN 7  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 7 THEN '" & CInt(left(apMonth,4)) & "/02/01' "
			xSql = xSql & "                                  WHEN 1 THEN '" & CInt(left(apMonth,4)-1) & "/08/01' END) "
			xSql = xSql & "                    WHEN 8  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 8 THEN '" & CInt(left(apMonth,4)) & "/03/01' "
			xSql = xSql & "                                  WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/09/01' END) "
			xSql = xSql & "                    WHEN 9  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 9 THEN '" & CInt(left(apMonth,4)) & "/04/01' "
			xSql = xSql & "                                  WHEN 3 THEN '" & CInt(left(apMonth,4)-1) & "/10/01' END) "
			xSql = xSql & "                    WHEN 10 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 10 THEN '" & CInt(left(apMonth,4)) & "/05/01' "
			xSql = xSql & "                                  WHEN 4  THEN '" & CInt(left(apMonth,4)-1) & "/11/01' END) "
			xSql = xSql & "                    WHEN 11 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 11 THEN '" & CInt(left(apMonth,4)) & "/06/01' "
			xSql = xSql & "                                  WHEN 5  THEN '" & CInt(left(apMonth,4)-1) & "/12/01' END) "
			xSql = xSql & "                    WHEN 12 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                  WHEN 12 THEN '" & CInt(left(apMonth,4)) & "/07/01' "
			xSql = xSql & "                                  WHEN 6  THEN '" & CInt(left(apMonth,4)-1) & "/01/01' END) "
			xSql = xSql & "                     END) "
			xSql = xSql & "       WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/" & right(apMonth,2) & "/01' END "
			xEndDay = Datepart("yyyy",DateAdd("m", 1, apMonth & "/01")) & "/" & right("0" & Datepart("m",DateAdd("m", 1, apMonth & "/01")),2) & "/01"
			xEndDay = Datepart("yyyy",DateAdd("d", -1, xEndDay)) & "/" & _
					  right("0" & Datepart("m",DateAdd("d", -1, xEndDay)),2) & "/" & _
					  right("0" & Datepart("d",DateAdd("d", -1, xEndDay)),2)
			xSql = xSql & "     , '" & xEndDay & "' "
'--start 2011/05/28 edit by doi
'			xSql = xSql & "     , CASE WHEN TBL_WEB発行.企業CD Is Not Null THEN 1 ELSE 0 END AS WEB発行ﾌﾗｸﾞ"
			xSql = xSql & "     , CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN IsNull(TBL_WEB発行.Web発行,0)*2"
			xSql = xSql & "			ELSE IsNull(TBL_WEB発行個別.Web発行,0)*2 END AS WEB発行ﾌﾗｸﾞ"
'--end
			xSql = xSql & "     , IsNull(TBL_履歴.WEB発行済ﾌﾗｸﾞ, 0)"
			xSql = xSql & "     , " & apSeikyuType
			xSql = xSql & "     , IsNull(TBL_履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ, 0)"
			'*********** ↓From句↓ ***********
			xSql = xSql & "  FROM (SELECT *"
			xSql = xSql & "          FROM D_請求"
			xSql = xSql & "         WHERE 企業区分 = 3"
			xSql = xSql & "           AND 契約開始日 Is Not Null"
			xSql = xSql & "           AND 上位企業CD = 0 "
			xSql = xSql & "       ) TBL_請求"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_企業"
			xSql = xSql & "    ON TBL_請求.企業CD = M_企業.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT *"
			xSql = xSql & "          FROM D_請求書履歴"
			xSql = xSql & "         WHERE 企業区分 = 3"
			xSql = xSql & "           AND LEFT(締日,7) = '" & apMonth & "'"
			xSql = xSql & "       ) TBL_履歴"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_履歴.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , COUNT(店舗CD) AS 件数"
			xSql = xSql & "          FROM D_請求個別"
			xSql = xSql & "         WHERE 企業区分 = 3"
			xSql = xSql & "           AND 請求書発行区分 = 0"
			xSql = xSql & "         GROUP BY 企業CD"
			xSql = xSql & "       ) TBL_店舗数"
			xSql = xSql & "    ON TBL_請求.企業CD=TBL_店舗数.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , SUM(自動引落区分) AS 自動引落区分"
			xSql = xSql & "          FROM D_請求個別"
			xSql = xSql & "         WHERE 企業区分 = 3"
			xSql = xSql & "           AND 請求書発行区分 = 1"
			xSql = xSql & "         GROUP BY 企業CD"
			xSql = xSql & "       ) TBL_引落"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_引落.企業CD"
'--start 2011/05/28 edit by doi
'			xSql = xSql & "  LEFT JOIN"
'			xSql = xSql & "       (SELECT 企業CD"
'			xSql = xSql & "          FROM D_請求"
'			xSql = xSql & "         WHERE 企業区分 = 3"
'			xSql = xSql & "           AND Web発行 = 1"
'			xSql = xSql & "         UNION "
'			xSql = xSql & "        SELECT DISTINCT 企業CD"
'			xSql = xSql & "          FROM D_請求個別"
'			xSql = xSql & "         WHERE 企業区分 = 3"
'			xSql = xSql & "           AND Web発行 = 1"
'			xSql = xSql & "       ) TBL_WEB発行"
'			xSql = xSql & "    ON TBL_請求.企業CD = TBL_WEB発行.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD, Web発行, 自動引落区分, 優先順位"
			xSql = xSql & "          FROM D_請求"
			xSql = xSql & "         WHERE 企業区分 = 3"
			xSql = xSql & "       ) TBL_WEB発行"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_WEB発行.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT DISTINCT 企業CD, 店舗CD, Web発行, 自動引落区分, 優先順位"
			xSql = xSql & "          FROM D_請求個別"
			xSql = xSql & "         WHERE 企業区分 = 3"
			xSql = xSql & "       ) TBL_WEB発行個別"
			xSql = xSql & "    ON TBL_履歴.企業CD = TBL_WEB発行個別.企業CD AND TBL_履歴.店舗CD = TBL_WEB発行個別.店舗CD"
'--end
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗"
			xSql = xSql & "    ON TBL_履歴.企業CD=M_店舗.企業CD"
			xSql = xSql & "   AND TBL_履歴.店舗CD=M_店舗.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業区分, 企業CD, max(入金日付) as 入金日付"
			xSql = xSql & "          FROM D_入金"
			xSql = xSql & "         WHERE 企業区分 = 3"
			xSql = xSql & "           AND 対象締年月 = '" & apMonth & "'"
			xSql = xSql & "         GROUP BY 企業区分, 企業CD"
			xSql = xSql & "       ) AS TBL_入金"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_入金.企業CD "
			If apNyukinZumi = "on" Then
				' 表示条件に入金済が設定されている場合
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (SELECT D_請求書履歴.企業CD, max(締日) as 前回締日"
				xSql = xSql & "          FROM D_請求書履歴"
				xSql = xSql & "          LEFT JOIN"
				xSql = xSql & "               D_入金"
				xSql = xSql & "            ON D_請求書履歴.企業CD = D_入金.企業CD "
				xSql = xSql & "         WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' "
				xSql = xSql & "         GROUP BY D_請求書履歴.企業CD"
				xSql = xSql & "       ) AS TBL_前回締日"
				xSql = xSql & "    ON TBL_入金.企業CD = TBL_前回締日.企業CD"
				xSql = xSql & "   AND TBL_入金.入金日付 > TBL_前回締日.前回締日 "
			End If
'--start 2014/07/15 add by sako
			If apZeroNo = "on" or apZeroOnly = "on" Then
				' 表示条件に0円含まない、0円のみが設定されている場合
			
	            xSql=xSql & " LEFT JOIN ( "
	            xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	            xSql=xSql & "   (SUM(D_請求書履歴.当月請求金額) + SUM(D_請求書履歴.当月消費税) + SUM(D_請求書履歴.前月課金差額) + SUM(D_請求書履歴.前月課金税差額)) 前月残高"
	            xSql=xSql & "   FROM D_請求書履歴 "
	            xSql=xSql & "   WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	            xSql=xSql & " ) AS WK_請求書履歴 "
	            xSql=xSql & " ON  TBL_請求.企業区分 = WK_請求書履歴.企業区分"
	            xSql=xSql & " AND TBL_請求.企業CD = WK_請求書履歴.企業CD"	
	            
	            xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	            xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 3 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
	            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金前回"
	            xSql=xSql & "   ON TBL_請求.企業CD = WK_入金前回.企業CD"
	            xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金前回.企業区分"
	            
                xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
                xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 3 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & xEndDay & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
                xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金"
                xSql=xSql & "   ON TBL_請求.企業CD = WK_入金.企業CD"
                xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金.企業区分"			

	            xSql=xSql & " LEFT JOIN ( "
	            xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	            xSql=xSql & "   (SUM(D_請求書履歴.当月請求金額) + SUM(D_請求書履歴.当月消費税) + SUM(D_請求書履歴.前月課金差額) + SUM(D_請求書履歴.前月課金税差額)) 前月残高"
	            xSql=xSql & "   FROM D_請求書履歴 "
	            xSql=xSql & "   WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	            xSql=xSql & " ) AS WK_請求書履歴個別 "
	            xSql=xSql & " ON  TBL_請求.企業区分 = WK_請求書履歴個別.企業区分"
	            xSql=xSql & " AND TBL_請求.企業CD = WK_請求書履歴個別.企業CD"	
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_請求書履歴個別.店舗CD"	
	            
	            xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	            xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 3 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
	            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金前回個別"
	            xSql=xSql & "   ON TBL_請求.企業CD = WK_入金前回個別.企業CD"
	            xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金前回個別.企業区分"
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_入金前回個別.店舗CD"	
	            
                xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
                xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 3 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & xEndDay & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
                xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金個別"
                xSql=xSql & "   ON TBL_請求.企業CD = WK_入金個別.企業CD"
                xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金個別.企業区分"	
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_入金個別.店舗CD"			
			End If
'--end			
			'*********** ↓Where句↓ ***********
			xSql = xSql & " WHERE TBL_請求.契約開始日<='" & apMonth & "/99'"
			xSql = xSql & "   AND LEFT(TBL_請求.契約終了日,7)>='" & apMonth & "'"
			xSql = xSql & "   AND LEFT(TBL_請求.停止日付,7)>'" & apMonth & "'"
			xSql = xSql & "   AND (   TBL_請求.請求期間区分=0 "
			xSql = xSql & "        OR (    TBL_請求.請求期間区分=1"
			xSql = xSql & "            AND (   CASE TBL_請求.請求開始月 "
			xSql = xSql & "                    WHEN 1 THEN 7 WHEN 2 THEN 8 WHEN 3 THEN 9 WHEN 4 THEN 10 "
			xSql = xSql & "                    WHEN 5 THEN 11 WHEN 6 THEN 12 WHEN 7 THEN 1 WHEN 8 THEN 2 "
			xSql = xSql & "                    WHEN 9 THEN 3 WHEN 10 THEN 4 WHEN 11 THEN 5 WHEN 12 THEN 6 END = " & cint(right(apMonth,2)) & " "
			xSql = xSql & "                 OR TBL_請求.請求開始月 = " & right(apMonth,2)
			xSql = xSql & "                )"
			xSql = xSql & "           )"
			xSql = xSql & "        OR (    TBL_請求.請求期間区分 = 2"
			xSql = xSql & "            AND TBL_請求.請求開始月  = " & right(apMonth,2)
			xSql = xSql & "           )"
			xSql = xSql & "       )"
			'表示条件 -- 自動引落分
			If apJidouHikiotoshi = "on" and apHurikomi <> "on" Then
				xSql = xSql & "   AND (   (TBL_請求.自動引落区分 = 1 AND M_店舗.企業CD IS NULL)"
				xSql = xSql & "        OR (TBL_引落.自動引落区分 > 0 AND M_店舗.企業CD IS NOT NULL)"
				xSql = xSql & "        OR (TBL_引落.自動引落区分 > 0 AND TBL_履歴.企業CD IS NULL)) "
			End If
			'表示条件 -- 入金済
			If apNyukinZumi = "on" Then
				xSql = xSql & " AND (TBL_前回締日.企業CD IS NOT NULL OR (left(TBL_入金.入金日付, 7) = '" & apMonth & "')) "
			End If
			'処理
			Select Case CInt(apDispFlg)
				Case 0	' 未処理分
					xSql = xSql & " AND (TBL_履歴.企業CD IS NULL OR TBL_履歴.処理区分 = 0) "
				Case 1	' 処理済
					xSql = xSql & " AND (TBL_履歴.処理区分 = 1) "
			End Select
			'コードFrom
			If apCdFrom<>"" Then
				xSql = xSql & " AND TBL_請求.企業CD >=" & apCdFrom
			End If
			'コードTo	
			If apCdTo<>"" Then
				xSql = xSql & " AND TBL_請求.企業CD <=" & apCdTo
			End If
			'企業名称		
			If apLikeName<>"" Then
				xSql = xSql & " AND M_企業.企業名称 Like '%" & apLikeName & "%'"
			End If
			'WEB発行		
			If apWebhakou = "on" Or apWebhakoumikaku = "on"  Then
			'--start 2011/05/28 edit by doi
				'xSql = xSql & " AND TBL_WEB発行.企業CD Is Not Null"
				xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.Web発行 ELSE TBL_WEB発行個別.Web発行 END) = 1"
			'--end
			End If
			'WEB発行未確定
			If apWebhakoumikaku = "on" Then
				xSql = xSql & " AND TBL_履歴.WEB発行済ﾌﾗｸﾞ = 0 "
			End If
			'--- 表示条件(振込)
			If apHurikomi = "on" and apJidouHikiotoshi <> "on" Then
			'--start 2011/05/28 edit by doi
				'xSql = xSql & " AND (TBL_請求.自動引落区分 = 0) "
				xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.自動引落区分 ELSE TBL_WEB発行個別.自動引落区分 END) = 0"
			'--end
			End If
			'優先順位
			Select Case CInt(apYuusenjyuni)
				Case 0	' 低
				'--start 2011/05/28 edit by doi
					'xSql = xSql & " AND (TBL_請求.優先順位 IS NULL OR TBL_請求.優先順位 = 0) "
					xSql = xSql & " AND ((CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) IS NULL"
					xSql = xSql & " OR (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) = 0) "
				Case 1	' 中
				'--start 2011/05/28 edit by doi
					'xSql = xSql & " AND (TBL_請求.優先順位 = 1) "
					xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) = 0"
				Case 2	' 高
				'--start 2011/05/28 edit by doi
					'xSql = xSql & " AND (TBL_請求.優先順位 = 2) "
					xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) = 0"
			End Select
			
'--start 2014/07/15 add by sako			
			'--- 表示条件(0円含まない)
			If apZeroNo = "on" Then
		        xSql=xSql & " AND ((TBL_履歴.店舗CD=0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 <> 0)"
			    xSql=xSql & "         OR (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 <> 0)))"		
			    xSql=xSql & " OR  (TBL_履歴.店舗CD<>0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴個別.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金個別.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 <> 0)"
			    xSql=xSql & "         OR (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 <> 0))))"	
			End If	
			'--- 表示条件(0円のみ)
			If apZeroOnly = "on" Then
		        xSql=xSql & " AND ((TBL_履歴.店舗CD=0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 = 0)"
			    xSql=xSql & "         AND (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 = 0)))"		
			    xSql=xSql & " OR  (TBL_履歴.店舗CD<>0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴個別.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金個別.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 = 0)"
			    xSql=xSql & "         AND (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 = 0))))"	
			End If	
'--end				
		
			'************** SQL実行
			xCnt=0
			objConn.execute xSql,xCnt

	        Call  csOutputLogTxt("【企業：WD_請求処理登録】afSetData(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))

'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
			
			'エラーの場合、メッセージ表示
			If Err<>0 Then
				Call asDisplayMsg(99)
				Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
				Exit Function
			End If
			
			'データ無しの場合、メッセージ表示
			If xCnt=0 Then
				Call asDisplayMsg(1)
				Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
				Exit Function
			End If
		
		Case "2"	'▼▼▼▼仕入先請求▼▼▼▼
			xEndDay = Datepart("yyyy",DateAdd("m", 1, apMonth & "/01")) & "/" & right("0" & Datepart("m",DateAdd("m", 1, apMonth & "/01")),2) & "/01"
			xEndDay = Datepart("yyyy",DateAdd("d", -1, xEndDay)) & "/" & _
					  right("0" & Datepart("m",DateAdd("d", -1, xEndDay)),2) & "/" & _
					  right("0" & Datepart("d",DateAdd("d", -1, xEndDay)),2)
			xSql = ""
			xSql = xSql & "SELECT TBL_請求.企業CD"
			xSql = xSql & "     , M_仕入先.仕入先名称 + IsNull('　【' + M_仕入先営業所.営業所名称 + '】','')"
			'請求年月が適格請求書開始年月以降かどうかで分岐
            If apTekikakuSeikyuStartMonth <= apMonth Then 
                xSql = xSql & "     , TBL_履歴.計算列_標準税率対象合計 + TBL_履歴.計算列_標準税率消費税"
			Else
			    xSql = xSql & "     , TBL_履歴.当月請求金額 + TBL_履歴.当月消費税"
			End If  
			xSql = xSql & "     , 0"
			If CInt(apDispFlg) = 0 Then
				'未処理分で検索
				xSql = xSql & " , 1 "
			Else
				'処理済分で検索
				xSql = xSql & ", 0 "
			End If
			xSql = xSql & "     , IsNull(TBL_履歴.発行ﾌﾗｸﾞ, 0) "
			xSql = xSql & "     , IsNull(TBL_履歴.請求書番号,'')"
			xSql = xSql & "     , M_企業選択.企業CD"
			xSql = xSql & "     , M_企業仕入先.締日"
			xSql = xSql & "     , TBL_請求.請求期間区分"
			xSql = xSql & "     , TBL_請求.請求開始月 "
			xSql = xSql & "     , IsNull(CONVERT(varchar,TBL_履歴.店舗CD),'')"
			xSql = xSql & "     , IsNull(CONVERT(varchar,TBL_個別.企業CD),'')"
			xSql = xSql & "     , IsNull(TBL_前回履歴.買掛締ﾌﾗｸﾞ, 1) "
'--start 2011/05/28 edit by doi
'			xSql = xSql & "     , CASE WHEN TBL_WEB発行.企業CD Is Not Null THEN 1 ELSE 0 END AS WEB発行ﾌﾗｸﾞ"
			xSql = xSql & "     , CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN IsNull(TBL_WEB発行.Web発行,0)*2"
			xSql = xSql & "			ELSE IsNull(TBL_WEB発行個別.Web発行,0)*2 END AS WEB発行ﾌﾗｸﾞ"
'--end
			xSql = xSql & "     , IsNull(TBL_履歴.WEB発行済ﾌﾗｸﾞ, 0)"
			xSql = xSql & "     , IsNull(TBL_履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ, 0)"
			'*********** ↓From句↓ ***********
			xSql = xSql & "  FROM (SELECT *"
			xSql = xSql & "          FROM D_請求"
			xSql = xSql & "         WHERE 企業区分 = 2"
			xSql = xSql & "           AND 契約開始日 IS NOT NULL"
			xSql = xSql & "           AND 上位企業CD = 0 "
			xSql = xSql & "       ) TBL_請求"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_仕入先"
			xSql = xSql & "    ON TBL_請求.企業CD = M_仕入先.仕入先CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT *"
			xSql = xSql & "          FROM D_請求書履歴"
			xSql = xSql & "         WHERE 企業区分 = 2"
			xSql = xSql & "           AND LEFT(締日,7) = '" & apMonth & "'"
			xSql = xSql & "       ) TBL_履歴"
			xSql = xSql & "    ON TBL_請求.企業CD=TBL_履歴.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , Max(締日) AS 前回締日"
			xSql = xSql & "          FROM D_請求書履歴"
			xSql = xSql & "         WHERE 企業区分 = 2"
			xSql = xSql & "           AND LEFT(締日,7) < '" & apMonth & "'"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               企業CD"
			xSql = xSql & "       ) TBL_前回履歴締日"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_前回履歴締日.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , 締日"
			xSql = xSql & "             , Min(買掛締ﾌﾗｸﾞ) AS 買掛締ﾌﾗｸﾞ"
			xSql = xSql & "          FROM D_請求書履歴"
			xSql = xSql & "         WHERE 企業区分 = 2"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               企業CD"
			xSql = xSql & "             , 締日"
			xSql = xSql & "       ) TBL_前回履歴"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_前回履歴.企業CD"
			xSql = xSql & "   AND TBL_前回履歴締日.前回締日 = TBL_前回履歴.締日"
'--start 2011/05/28 edit by doi
'			xSql = xSql & "  LEFT JOIN"
'			xSql = xSql & "       (SELECT 企業CD"
'			xSql = xSql & "          FROM D_請求"
'			xSql = xSql & "         WHERE 企業区分 = 2"
'			xSql = xSql & "           AND Web発行 = 1"
'			xSql = xSql & "         UNION "
'			xSql = xSql & "        SELECT DISTINCT 企業CD"
'			xSql = xSql & "          FROM D_請求個別"
'			xSql = xSql & "         WHERE 企業区分 = 2"
'			xSql = xSql & "           AND Web発行 = 1"
'			xSql = xSql & "       ) TBL_WEB発行"
'			xSql = xSql & "    ON TBL_請求.企業CD = TBL_WEB発行.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD, Web発行, 自動引落区分, 優先順位"
			xSql = xSql & "          FROM D_請求"
			xSql = xSql & "         WHERE 企業区分 = 2"
			xSql = xSql & "       ) TBL_WEB発行"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_WEB発行.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT DISTINCT 企業CD, 店舗CD, Web発行, 自動引落区分, 優先順位"
			xSql = xSql & "          FROM D_請求個別"
			xSql = xSql & "         WHERE 企業区分 = 2"
			xSql = xSql & "       ) TBL_WEB発行個別"
			xSql = xSql & "    ON TBL_履歴.企業CD = TBL_WEB発行個別.企業CD AND TBL_履歴.店舗CD = TBL_WEB発行個別.店舗CD"
'--end
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業選択"
			xSql = xSql & "    ON TBL_請求.企業CD=M_企業選択.仕入先CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業仕入先"
			xSql = xSql & "    ON M_企業選択.企業CD=M_企業仕入先.企業CD"
			xSql = xSql & "   AND M_企業選択.仕入先CD=M_企業仕入先.仕入先CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , SUM(自動引落区分) AS 自動引落区分"
			xSql = xSql & "          FROM D_請求個別"
			xSql = xSql & "         WHERE 企業区分 = 2"
			xSql = xSql & "           AND 請求書発行区分 = 1"
			xSql = xSql & "         GROUP BY 企業CD"
			xSql = xSql & "       ) TBL_引落"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_引落.企業CD "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_仕入先営業所"
			xSql = xSql & "    ON TBL_履歴.企業CD=M_仕入先営業所.仕入先CD"
			xSql = xSql & "   AND TBL_履歴.店舗CD=M_仕入先営業所.営業所CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD FROM D_請求個別 WHERE 企業区分=2 AND 店舗CD<>0 AND 請求書発行区分=1 GROUP BY 企業CD"
			xSql = xSql & "       ) TBL_個別"
			xSql = xSql & "    ON TBL_請求.企業CD=TBL_個別.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業区分, 企業CD, max(入金日付) as 入金日付 FROM D_入金 WHERE 企業区分 = 2 AND 対象締年月 = '" & apMonth & "' "
			xSql = xSql & "         GROUP BY 企業区分, 企業CD"
			xSql = xSql & "       ) TBL_入金"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_入金.企業CD "
			If apNyukinZumi = "on" Then
				' 表示条件に入金済が設定されている場合
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (SELECT D_請求書履歴.企業CD, max(締日) as 前回締日"
				xSql = xSql & "          FROM D_請求書履歴"
				xSql = xSql & "          LEFT JOIN"
				xSql = xSql & "               D_入金"
				xSql = xSql & "            ON D_請求書履歴.企業CD = D_入金.企業CD "
				xSql = xSql & "         WHERE LEFT(D_請求書履歴.締日, 7) <= '" & apMonth & "'"
				xSql = xSql & "         GROUP BY D_請求書履歴.企業CD"
				xSql = xSql & "       ) TBL_前回締日"
				xSql = xSql & "    ON TBL_入金.企業CD = TBL_前回締日.企業CD"
				xSql = xSql & "   AND TBL_入金.入金日付 > TBL_前回締日.前回締日"
			End If

'--start 2014/07/15 add by sako
			If apZeroNo = "on" or apZeroOnly = "on" Then
				' 表示条件に0円含まない、0円のみが設定されている場合
			
	            xSql=xSql & " LEFT JOIN ( "
	            xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	            xSql=xSql & "   (SUM(D_請求書履歴.当月請求金額) + SUM(D_請求書履歴.当月消費税) + SUM(D_請求書履歴.前月課金差額) + SUM(D_請求書履歴.前月課金税差額)) 前月残高"
	            xSql=xSql & "   FROM D_請求書履歴 "
	            xSql=xSql & "   WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	            xSql=xSql & " ) AS WK_請求書履歴 "
	            xSql=xSql & " ON  TBL_請求.企業区分 = WK_請求書履歴.企業区分"
	            xSql=xSql & " AND TBL_請求.企業CD = WK_請求書履歴.企業CD"	
	            
	            xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	            xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 2 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
	            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金前回"
	            xSql=xSql & "   ON TBL_請求.企業CD = WK_入金前回.企業CD"
	            xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金前回.企業区分"
	            
                xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
                xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 2 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & xEndDay & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
                xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金"
                xSql=xSql & "   ON TBL_請求.企業CD = WK_入金.企業CD"
                xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金.企業区分"			

	            xSql=xSql & " LEFT JOIN ( "
	            xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	            xSql=xSql & "   (SUM(D_請求書履歴.当月請求金額) + SUM(D_請求書履歴.当月消費税) + SUM(D_請求書履歴.前月課金差額) + SUM(D_請求書履歴.前月課金税差額)) 前月残高"
	            xSql=xSql & "   FROM D_請求書履歴 "
	            xSql=xSql & "   WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	            xSql=xSql & " ) AS WK_請求書履歴個別 "
	            xSql=xSql & " ON  TBL_請求.企業区分 = WK_請求書履歴個別.企業区分"
	            xSql=xSql & " AND TBL_請求.企業CD = WK_請求書履歴個別.企業CD"	
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_請求書履歴個別.店舗CD"	
	            
	            xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	            xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 2 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
	            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金前回個別"
	            xSql=xSql & "   ON TBL_請求.企業CD = WK_入金前回個別.企業CD"
	            xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金前回個別.企業区分"
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_入金前回個別.店舗CD"	
	            
                xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
                xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 2 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & xEndDay & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
                xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金個別"
                xSql=xSql & "   ON TBL_請求.企業CD = WK_入金個別.企業CD"
                xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金個別.企業区分"	
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_入金個別.店舗CD"			
			End If
'--end						
			'*********** ↓Where句↓ ***********
			xSql = xSql & " WHERE TBL_請求.契約開始日 <= '" & apMonth & "/99'"
			xSql = xSql & "   AND LEFT(TBL_請求.契約終了日,7) >= '" & apMonth & "'"
			xSql = xSql & "   AND LEFT(TBL_請求.停止日付,7) > '" & apMonth & "'"
			xSql = xSql & "   AND (   TBL_請求.請求期間区分 = 0 "
			xSql = xSql & "        OR (    TBL_請求.請求期間区分 = 1"
			xSql = xSql & "            AND (   CASE TBL_請求.請求開始月 "
			xSql = xSql & "                    WHEN 1 THEN 7 WHEN 2 THEN 8 WHEN 3 THEN 9 WHEN 4 THEN 10 "
			xSql = xSql & "                    WHEN 5 THEN 11 WHEN 6 THEN 12 WHEN 7 THEN 1 WHEN 8 THEN 2 "
			xSql = xSql & "                    WHEN 9 THEN 3 WHEN 10 THEN 4 WHEN 11 THEN 5 WHEN 12 THEN 6 END = " & CInt(right(apMonth,2))
			xSql = xSql & "                 OR TBL_請求.請求開始月  = " & CInt(right(apMonth,2))
			xSql = xSql & "                )"
			xSql = xSql & "           )"
			xSql = xSql & "        OR (    TBL_請求.請求期間区分=2"
			xSql = xSql & "            AND TBL_請求.請求開始月  = " & right(apMonth,2)
			xSql = xSql & "           )"
			xSql = xSql & "       )"
			If apJidouHikiotoshi = "on" and apHurikomi <> "on" Then
				'表示条件に自動引落が設定されている場合
				xSql = xSql & " AND (   (TBL_請求.自動引落区分 = 1 AND M_仕入先営業所.仕入先CD IS NULL) "
				xSql = xSql & "      OR (TBL_引落.自動引落区分 > 0 AND M_仕入先営業所.仕入先CD IS NOT NULL) "
				xSql = xSql & "      OR (TBL_引落.自動引落区分 > 0 AND TBL_履歴.企業CD IS NULL)) "
			End If
			If apNyukinZumi = "on" Then
				' 表示条件に入金済が設定されている場合
				xSql = xSql & " AND (TBL_前回締日.企業CD is not null or (left(TBL_入金.入金日付, 7) = '" & apMonth & "')) "
			End If
			Select Case CInt(apDispFlg)
				Case 0	'未処理分
					xSql = xSql & " and (TBL_履歴.企業CD is null or TBL_履歴.処理区分 = 0) "
				Case 1	'処理済み
					xSql = xSql & " and (TBL_履歴.処理区分 = 1) "
			End Select
			If apCdFrom<>"" Then
				xSql = xSql & " AND TBL_請求.企業CD>=" & apCdFrom
			End If			
			If apCdTo<>"" Then
				xSql = xSql & " AND TBL_請求.企業CD<=" & apCdTo
			End If			
			If apLikeName<>"" Then
				xSql = xSql & " AND M_仕入先.仕入先名称 Like '%" & apLikeName & "%'"
			End If			
			'WEB発行		
			If apWebhakou = "on" or apWebhakoumikaku = "on"  Then
			'--start 2011/05/28 edit by doi
				'xSql = xSql & " AND TBL_WEB発行.企業CD Is Not Null"
				xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.Web発行 ELSE TBL_WEB発行個別.Web発行 END) = 1"
			'--end
			End If
			'WEB発行未確定		
			If apWebhakoumikaku = "on" Then
				xSql = xSql & " AND TBL_履歴.WEB発行済ﾌﾗｸﾞ = 0 "
			End If
			'--- 表示条件(振込)
			If apHurikomi = "on" and apJidouHikiotoshi <> "on" Then
			'--start 2011/05/28 edit by doi
				'xSql = xSql & " AND (TBL_請求.自動引落区分 = 0) "
				xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.自動引落区分 ELSE TBL_WEB発行個別.自動引落区分 END) = 0"
			'--end
			End If
			'優先順位
			Select Case CInt(apYuusenjyuni)
				Case 0	' 低
			'--start 2011/05/28 edit by doi
					'xSql = xSql & " AND (TBL_請求.優先順位 IS NULL OR TBL_請求.優先順位 = 0) "
				xSql = xSql & " AND ((CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) IS NULL"
				xSql = xSql & " OR (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) = 0)"
				Case 1	' 中
			'--start 2011/05/28 edit by doi
					'xSql = xSql & " AND (TBL_請求.優先順位 = 1) "
				xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) = 1"
				Case 2	' 高
			'--start 2011/05/28 edit by doi
					'xSql = xSql & " AND (TBL_請求.優先順位 = 2) "
					xSql = xSql & " AND (CASE WHEN IsNull(TBL_履歴.店舗CD,0) = 0 THEN TBL_WEB発行.優先順位 ELSE TBL_WEB発行個別.優先順位 END) = 2"
			End Select
'--start 2014/07/15 add by sako			
			'--- 表示条件(0円含まない)
			If apZeroNo = "on" Then
		        xSql=xSql & " AND ((TBL_履歴.店舗CD=0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 <> 0)"
			    xSql=xSql & "         OR (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 <> 0)))"		
			    xSql=xSql & " OR  (TBL_履歴.店舗CD<>0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴個別.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金個別.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 <> 0)"
			    xSql=xSql & "         OR (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 <> 0))))"	
			End If	
			'--- 表示条件(0円のみ)
			If apZeroOnly = "on" Then
		        xSql=xSql & " AND ((TBL_履歴.店舗CD=0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 = 0)"
			    xSql=xSql & "         AND (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 = 0)))"		
			    xSql=xSql & " OR  (TBL_履歴.店舗CD<>0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴個別.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金個別.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 = 0)"
			    xSql=xSql & "         AND (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 = 0))))"	
			End If	
'--end	
			
			xSql = xSql & " ORDER BY TBL_請求.企業CD,M_企業選択.企業CD"
			
			'☆SQL実行
			Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
				Case SQL_DATA_NONE,SQL_DATA_DEL
					'データ無し処理
					Call asDisplayMsg(1)
					Exit Function
				Case SQL_NG
					'エラー時
					Call asDisplayMsg(99)
					Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
					Exit Function
			End Select

			' 日付保持用配列の領域を確保
			Redim xDayTemp(1, xCnt - 1)

			for xIdx=0 to xCnt-1
				if xTemp(8,xIdx)<>"" then
					'請求期間区分
					select case cint(xTemp(9,xIdx))
					case 0
						call csGetGetudoDate(apMonth,cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
						xFromDay2 = xFromDay
					case 1
						'請求開始月
						select case cint(xTemp(10,xIdx))
						case 1
							if cint(right(apMonth,2)) = 1 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/08",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 7 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/02",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 2
							if cint(right(apMonth,2)) = 2 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/09",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 8 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/03",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 3
							if cint(right(apMonth,2)) = 3 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/10",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 9 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/04",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 4
							if cint(right(apMonth,2)) = 4 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/11",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 10 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/05",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 5
							if cint(right(apMonth,2)) = 5 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/12",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 11 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/06",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 6
							if cint(right(apMonth,2)) = 6 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/01",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 12 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/07",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 7
							if cint(right(apMonth,2)) = 7 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/02",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 1 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/08",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 8
							if cint(right(apMonth,2)) = 8 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/03",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 2 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/09",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 9
							if cint(right(apMonth,2)) = 9 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/04",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 3 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/10",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 10
							if cint(right(apMonth,2)) = 10 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/05",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 4 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/11",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 11
							if cint(right(apMonth,2)) = 11 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/06",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 5 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/12",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						case 12
							if cint(right(apMonth,2)) = 12 then
								call csGetGetudoDate(cint(left(apMonth,4)) & "/07",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							elseif cint(right(apMonth,2)) = 6 then
								call csGetGetudoDate(cint(left(apMonth,4)-1) & "/01",cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
							end if
						end select
						xFromDay2 = xFromDay
						call csGetGetudoDate(apMonth,cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
					case 2
						call csGetGetudoDate(cint(left(apMonth,4)-1) & "/" & right(apMonth,2),cint(xTemp(8,xIdx)),1,xFromDay,xToDay)
						xFromDay2 = xFromDay
					end select

					' 検索用日付範囲を配列に格納
					xDayTemp(0, xIdx) = xFromDay
					xDayTemp(1, xIdx) = xToDay
					
					xSql = ""
					xSql = xSql & "SELECT M_企業.企業略称"
					xSql = xSql & "     , 検品済"
					xSql = xSql & "     , 未検品"
					xSql = xSql & "     , 売掛"
					xSql = xSql & "     , 買掛締"
					xSql = xSql & "  FROM (SELECT * "
					xSql = xSql & "          FROM M_企業"
					xSql = xSql & "         WHERE M_企業.企業CD = " & xTemp(7,xIdx)
					xSql = xSql & "       ) M_企業"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       (SELECT SUM(CASE WHEN 伝票区分=1 THEN -伝票合計金額 ELSE 伝票合計金額 END) 検品済"
					xSql = xSql & "             , 企業CD"
					xSql = xSql & "          FROM S_仕入伝票HF"
					xSql = xSql & "         WHERE 企業CD   = " & xTemp(7,xIdx)
					xSql = xSql & "           AND 仕入先CD = " & xTemp(0,xIdx)
					If CStr(xTemp(11,xIdx))<>"" Then
						If xTemp(11,xIdx)="0" Then
							If xTemp(12,xIdx)<>"" Then
								xSql = xSql & " AND 仕入先営業所CD NOT IN (SELECT 店舗CD FROM D_請求個別 WHERE 企業区分=2 AND 企業CD=" & xTemp(0,xIdx) & " AND 請求書発行区分=1)"
							End If
						Else
							xSql = xSql & " AND 仕入先営業所CD=" & xTemp(11,xIdx)
						End If
					End If
					xSql = xSql & "           AND 精算仕入日>='" & xFromDay & "'"
					xSql = xSql & "           AND 精算仕入日<='" & xToDay & "'"
					xSql = xSql & "         GROUP BY 企業CD"
					xSql = xSql & "       ) TBL_検品済"
					xSql = xSql & "    ON M_企業.企業CD = TBL_検品済.企業CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       (SELECT SUM(CASE WHEN 伝票区分=1 THEN -伝票合計金額 ELSE 伝票合計金額 END) 未検品"
					xSql = xSql & "             , 企業CD"
					xSql = xSql & "          FROM S_入出荷予定伝票HF"
					xSql = xSql & "         WHERE 企業CD   = " & xTemp(7,xIdx)
					xSql = xSql & "           AND 仕入先CD = " & xTemp(0,xIdx)
					If CStr(xTemp(11,xIdx))<>"" Then
						If xTemp(11,xIdx)="0" Then
							If xTemp(12,xIdx)<>"" Then
								xSql = xSql & " AND 仕入先営業所CD NOT IN (SELECT 店舗CD FROM D_請求個別 WHERE 企業区分=2 AND 企業CD=" & xTemp(0,xIdx) & " AND 請求書発行区分=1)"
							End If
						Else
							xSql = xSql & " AND 仕入先営業所CD=" & xTemp(11,xIdx)
						End If
					End If
					xSql = xSql & "           AND 検品ﾌﾗｸﾞ=0"
					xSql = xSql & "           AND 精算仕入日>='" & xFromDay & "'"
					xSql = xSql & "           AND 精算仕入日<='" & xToDay & "'"
					xSql = xSql & "         GROUP BY 企業CD"
					xSql = xSql & "       ) TBL_未検品"
					xSql = xSql & "    ON M_企業.企業CD = TBL_未検品.企業CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       (SELECT SUM(CASE WHEN 伝票区分=1 THEN -伝票合計金額 ELSE 伝票合計金額 END) 売掛"
					xSql = xSql & "             , 企業CD"
					xSql = xSql & "          FROM S_売上伝票HF"
					xSql = xSql & "         WHERE 企業CD=" & xTemp(7,xIdx)
					xSql = xSql & "           AND 仕入先CD=" & xTemp(0,xIdx)
					If CStr(xTemp(11,xIdx))<>"" Then
						If xTemp(11,xIdx)="0" Then
							If xTemp(12,xIdx)<>"" Then
								xSql = xSql & " AND 仕入先営業所CD NOT IN (SELECT 店舗CD FROM D_請求個別 WHERE 企業区分=2 AND 企業CD=" & xTemp(0,xIdx) & " AND 請求書発行区分=1)"
							End If
						Else
							xSql = xSql & " AND 仕入先営業所CD=" & xTemp(11,xIdx)
						End If
					End If
					xSql = xSql & "          AND 売上日>='" & xFromDay & "'"
					xSql = xSql & "          AND 売上日<='" & xToDay & "'"
					xSql = xSql & "        GROUP BY 企業CD"
					xSql = xSql & "       ) TBL_売掛"
					xSql = xSql & "    ON M_企業.企業CD=TBL_売掛.企業CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       (SELECT 当月仕入高 AS 買掛締"
					xSql = xSql & "             , 企業CD"
					xSql = xSql & "          FROM S_買掛締F"
					xSql = xSql & "         WHERE 企業CD   = " & xTemp(7,xIdx)
					xSql = xSql & "           AND 仕入先CD = " & xTemp(0,xIdx)
					xSql = xSql & "           AND LEFT(買掛締年月日,7) = '" & apMonth & "'"
					xSql = xSql & "       ) TBL_買掛締"
					xSql = xSql & "    ON M_企業.企業CD=TBL_買掛締.企業CD"

					Select Case cfMkArraySearchData(xSql,xTmpCnt,xDenp,False)
					Case SQL_SUCCESS
						'データ取得
						If IsNull(xDenp(1,0)) Or xDenp(1,0)="" Then
							' 検品済み金額(仕入伝票の金額)が0円
							xDenp(1,0)=0
						End If
						If IsNull(xDenp(2,0)) Or xDenp(2,0)="" Then
							' 未検品金額(入出荷予定伝票の金額)が0円
							xDenp(2,0)=0
						End If
						If IsNull(xDenp(3,0)) Or xDenp(3,0)="" Then
							' 売掛金額(売上伝票の金額)が0円
							xDenp(3,0)=0
						End If
						If IsNull(xDenp(4,0)) Or xDenp(4,0)="" Then
							' 買掛締されていない
							xDenp(4,0)=0
						Else
							' 買掛締済み
							xDenp(4,0)=1
						End If
						If xTemp(2,xIdx)="" or IsNull(xTemp(2,xIdx)) Then
							' 請求額(当月請求金額 + 当月消費税)が未設定の場合
							xTemp(2,xIdx)="Null"
						End If
						xSql = ""
						xSql = xSql & "INSERT INTO WD_請求処理 ("
						xSql = xSql & "       SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 企業区分"
						xSql = xSql & "     , 請求先企業CD"
						xSql = xSql & "     , 請求先企業名称"
						xSql = xSql & "     , 請求額"
						xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
						xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
						xSql = xSql & "     , 請求書発行"
						xSql = xSql & "     , 請求書番号"
						xSql = xSql & "     , 企業CD"
						xSql = xSql & "     , 企業名称"
						xSql = xSql & "     , 検品済金額"
						xSql = xSql & "     , 未検品金額"
						xSql = xSql & "     , 合計金額"
						xSql = xSql & "     , 売掛差額"
						xSql = xSql & "     , 買掛締ﾌﾗｸﾞ"
						xSql = xSql & "     , 前月再集計ﾌﾗｸﾞ"
						xSql = xSql & "     , 請求年月"
						xSql = xSql & "     , 請求対象年月日F"
						xSql = xSql & "     , 請求対象年月日T"
						xSql = xSql & "     , Web発行ﾌﾗｸﾞ "
						xSql = xSql & "     , Web発行済ﾌﾗｸﾞ "
						xSql = xSql & "     , 締区分"
						xSql = xSql & "     , ゼロ円請求書ﾌﾗｸﾞ"
						xSql = xSql & " ) VALUES ("
						xSql = xSql & "       '" & Session.SessionID & "'"
						xSql = xSql & "     , '" & apWkTime & "'"
						xSql = xSql & "     , 2"
						xSql = xSql & "     ,  " & xTemp(0,xIdx)
						xSql = xSql & "     , '" & xTemp(1,xIdx) & "'"
						xSql = xSql & "     ,  " & xTemp(2,xIdx)
						xSql = xSql & "     , 9"
						xSql = xSql & "     ,  " & xTemp(4,xIdx)
						xSql = xSql & "     ,  " & xTemp(5,xIdx)
						xSql = xSql & "     , '" & xTemp(6,xIdx) & "'"
						xSql = xSql & "     ,  " & xTemp(7,xIdx)
						xSql = xSql & "     , '" & xDenp(0,0) & "'"
						xSql = xSql & "     ,  " & xDenp(1,0)
						xSql = xSql & "     ,  " & xDenp(2,0)
						xSql = xSql & "     ,  " & CCur(xDenp(1,0)) + CCur(xDenp(2,0))
						xSql = xSql & "     ,  " & CCur(xDenp(1,0)) + CCur(xDenp(2,0)) - CCur(xDenp(3,0))
						xSql = xSql & "     ,  " & xDenp(4,0)
						If (CInt(xTemp(13,xIdx)) = 1) Then
							xSql = xSql & "     , 0"
						Else
							xSql = xSql & "     , 1"
						End If
						xSql = xSql & "     , '" & apMonth & "'"
						xSql = xSql & "     , '" & xFromDay2 & "'"
						xSql = xSql & "     , '" & xToDay & "'"
						xSql = xSql & "     ,  " & xTemp(14,xIdx)
						xSql = xSql & "     ,  " & xTemp(15,xIdx)
						xSql = xSql & "     ,  " & apSeikyuType
						xSql = xSql & "     ,  " & xTemp(16,xIdx) & ")"
						objConn.execute xSql
'☆☆☆　Satus表示　☆☆☆☆
						Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	                  
        	            Call  csOutputLogTxt("【仕入先：WD_請求処理登録】afSetData(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))

						If Err<>0 Then
							Call asDisplayMsg(99)
							Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
							Exit Function
						End If
					Case SQL_NG
						'エラー時
						Call asDisplayMsg(99)
						Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
						Exit Function
						
					End Select
				End If	
			Next

			If apKaikakeShime = "on" Or apMikenpin = "on" Or apUrikakeSagaku = "on" Then
				' チェック条件に該当しないデータはワークから削除する
				If afDeleteNotTarget(xTemp, xDayTemp) = False Then
					Call asDisplayMsg(99)
					Exit Function
				End If
			End If
			
			xSql = ""
			xSql = xSql & "INSERT INTO WD_請求処理 ("
			xSql = xSql & "       SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 企業区分"
			xSql = xSql & "     , 請求先企業CD"
			xSql = xSql & "     , 請求先企業名称"
			xSql = xSql & "     , 請求額"
			xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
			xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
			xSql = xSql & "     , 請求書発行"
			xSql = xSql & "     , 請求書番号"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 企業名称"
			xSql = xSql & "     , 検品済金額"
			xSql = xSql & "     , 未検品金額"
			xSql = xSql & "     , 合計金額"
			xSql = xSql & "     , 売掛差額"
			xSql = xSql & "     , 買掛締ﾌﾗｸﾞ"
			xSql = xSql & "     , 前月再集計ﾌﾗｸﾞ"
			xSql = xSql & "     , 請求年月"
			xSql = xSql & "     , 請求対象年月日F"
			xSql = xSql & "     , 請求対象年月日T"
			xSql = xSql & "     , 締区分"
			xSql = xSql & "     , 商品数"
			xSql = xSql & "     , 前月商品数 "
			xSql = xSql & "     , Web発行ﾌﾗｸﾞ "
			xSql = xSql & "     , Web発行済ﾌﾗｸﾞ"
			xSql = xSql & "     , ゼロ円請求書ﾌﾗｸﾞ) "
			xSql = xSql & "SELECT SESSIONID"
			xSql = xSql & "     , WD_請求処理.作成日時"
			xSql = xSql & "     , WD_請求処理.企業区分"
			xSql = xSql & "     , WD_請求処理.請求先企業CD"
			xSql = xSql & "     , WD_請求処理.請求先企業名称"
			xSql = xSql & "     , WD_請求処理.請求額"
			xSql = xSql & "     , 9"
			xSql = xSql & "     , WD_請求処理.処理対象ﾌﾗｸﾞ "
			xSql = xSql & "     , WD_請求処理.請求書発行"
			xSql = xSql & "     , WD_請求処理.請求書番号"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , SUM(WD_請求処理.検品済金額)"
			xSql = xSql & "     , SUM(WD_請求処理.未検品金額)"
			xSql = xSql & "     , SUM(WD_請求処理.合計金額)"
			xSql = xSql & "     , SUM(WD_請求処理.売掛差額)"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 1"
			xSql = xSql & "     , WD_請求処理.請求年月"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , " & apSeikyuType
			xSql = xSql & "     , ISNULL(WK_商品数.商品数,0)"
			xSql = xSql & "     , ISNULL(WK_前月商品数.商品数,0)"
			xSql = xSql & "     , WD_請求処理.Web発行ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.Web発行済ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.ゼロ円請求書ﾌﾗｸﾞ"
			xSql = xSql & "  FROM WD_請求処理"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT WK_請求.請求先企業CD"
			xSql = xSql & "             , WK_請求.請求対象年月日F"
			xSql = xSql & "             , WK_請求.請求対象年月日T"
			xSql = xSql & "             , COUNT(M_FDB商品情報_商品基本他.業者CD) AS 商品数"
			xSql = xSql & "          FROM (SELECT DISTINCT"
			xSql = xSql & "                       WD_請求処理.請求先企業CD"
			xSql = xSql & "                     , CASE D_請求.請求期間区分 "
			xSql = xSql & "                       WHEN 0 THEN '" & apMonth & "/01'"
			xSql = xSql & "                       WHEN 1 THEN (CASE D_請求.請求開始月 "
			xSql = xSql & "                                    WHEN 1  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonth,4)-1) & "/08/01' "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonth,4)) & "/02/01' END) "
			xSql = xSql & "                                    WHEN 2  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/09/01' "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonth,4)) & "/03/01' END) "
			xSql = xSql & "                                    WHEN 3  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonth,4)-1) & "/10/01' "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonth,4)) & "/04/01' END) "
			xSql = xSql & "                                    WHEN 4  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonth,4)-1) & "/11/01' "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonth,4)) & "/05/01' END) "
			xSql = xSql & "                                    WHEN 5  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonth,4)-1) & "/12/01' "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonth,4)) & "/06/01' END) "
			xSql = xSql & "                                    WHEN 6  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonth,4)) & "/01/01' "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonth,4)) & "/07/01' END) "
			xSql = xSql & "                                    WHEN 7  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonth,4)) & "/02/01' "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonth,4)-1) & "/08/01' END) "
			xSql = xSql & "                                    WHEN 8  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonth,4)) & "/03/01' "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/09/01' END) "
			xSql = xSql & "                                    WHEN 9  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonth,4)) & "/04/01' "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonth,4)-1) & "/10/01' END) "
			xSql = xSql & "                                    WHEN 10 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonth,4)) & "/05/01' "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonth,4)-1) & "/11/01' END) "
			xSql = xSql & "                                    WHEN 11 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonth,4)) & "/06/01' "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonth,4)-1) & "/12/01' END) "
			xSql = xSql & "                                    WHEN 12 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonth,4)) & "/07/01' "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonth,4)-1) & "/01/01' END) "
			xSql = xSql & "                                     END) "
			xSql = xSql & "                       WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/" & right(apMonth,2) & "/01' END AS 請求対象年月日F"
			xEndDay = Datepart("yyyy",DateAdd("m", 1, apMonth & "/01")) & "/" & right("0" & Datepart("m",DateAdd("m", 1, apMonth & "/01")),2) & "/01"
			xEndDay = Datepart("yyyy",DateAdd("d", -1, xEndDay)) & "/" & _
					  right("0" & Datepart("m",DateAdd("d", -1, xEndDay)),2) & "/" & _
					  right("0" & Datepart("d",DateAdd("d", -1, xEndDay)),2)
			xSql = xSql & "                     , '" & xEndDay & "' AS 請求対象年月日T"
			xSql = xSql & "                  FROM (SELECT DISTINCT 請求先企業CD"
			xSql = xSql & "                          FROM WD_請求処理"
			xSql = xSql & "                         WHERE WD_請求処理.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "                           AND WD_請求処理.作成日時 = '" & apWkTime & "'"
			xSql = xSql & "                       ) WD_請求処理"
			xSql = xSql & "                  LEFT JOIN"
			xSql = xSql & "                       D_請求"
			xSql = xSql & "                    ON D_請求.企業区分 = 2"
			xSql = xSql & "                   AND WD_請求処理.請求先企業CD = D_請求.企業CD"
			xSql = xSql & "               ) WK_請求"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDB商品情報_商品基本他"
			xSql = xSql & "            ON WK_請求.請求先企業CD = M_FDB商品情報_商品基本他.業者CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDBASPIT使用期間"
			xSql = xSql & "            ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
			xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
			xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
			xSql = xSql & "           AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
			xSql = xSql & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= WK_請求.請求対象年月日F"
			xSql = xSql & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= WK_請求.請求対象年月日T"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               WK_請求.請求先企業CD"
			xSql = xSql & "             , WK_請求.請求対象年月日F"
			xSql = xSql & "             , WK_請求.請求対象年月日T"
			xSql = xSql & "       ) WK_商品数"
			xSql = xSql & "    ON WD_請求処理.請求先企業CD = WK_商品数.請求先企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT WK_請求.請求先企業CD"
			xSql = xSql & "             , WK_請求.請求対象年月日F"
			xSql = xSql & "             , WK_請求.請求対象年月日T"
			xSql = xSql & "             , COUNT(M_FDB商品情報_商品基本他.業者CD) AS 商品数"
			xSql = xSql & "          FROM (SELECT DISTINCT"
			xSql = xSql & "                       WD_請求処理.請求先企業CD"
			xSql = xSql & "                     , CASE D_請求.請求期間区分 "
			xSql = xSql & "                       WHEN 0 THEN '" & apMonthPrev & "/01'"
			xSql = xSql & "                       WHEN 1 THEN (CASE D_請求.請求開始月 "
			xSql = xSql & "                                    WHEN 1  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonthPrev,4)-1) & "/08/01' "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonthPrev,4)) & "/02/01' END) "
			xSql = xSql & "                                    WHEN 2  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonthPrev,4)-1) & "/09/01' "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonthPrev,4)) & "/03/01' END) "
			xSql = xSql & "                                    WHEN 3  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonthPrev,4)-1) & "/10/01' "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonthPrev,4)) & "/04/01' END) "
			xSql = xSql & "                                    WHEN 4  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonthPrev,4)-1) & "/11/01' "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonthPrev,4)) & "/05/01' END) "
			xSql = xSql & "                                    WHEN 5  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonthPrev,4)-1) & "/12/01' "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonthPrev,4)) & "/06/01' END) "
			xSql = xSql & "                                    WHEN 6  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonthPrev,4)) & "/01/01' "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonthPrev,4)) & "/07/01' END) "
			xSql = xSql & "                                    WHEN 7  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonthPrev,4)) & "/02/01' "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonthPrev,4)-1) & "/08/01' END) "
			xSql = xSql & "                                    WHEN 8  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonthPrev,4)) & "/03/01' "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonthPrev,4)-1) & "/09/01' END) "
			xSql = xSql & "                                    WHEN 9  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonthPrev,4)) & "/04/01' "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonthPrev,4)-1) & "/10/01' END) "
			xSql = xSql & "                                    WHEN 10 THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonthPrev,4)) & "/05/01' "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonthPrev,4)-1) & "/11/01' END) "
			xSql = xSql & "                                    WHEN 11 THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonthPrev,4)) & "/06/01' "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonthPrev,4)-1) & "/12/01' END) "
			xSql = xSql & "                                    WHEN 12 THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonthPrev,4)) & "/07/01' "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonthPrev,4)-1) & "/01/01' END) "
			xSql = xSql & "                                     END) "
			xSql = xSql & "                       WHEN 2 THEN '" & CInt(left(apMonthPrev,4)-1) & "/" & right(apMonthPrev,2) & "/01' END AS 請求対象年月日F"
			xEndDay = Datepart("yyyy",DateAdd("m", 1, apMonthPrev & "/01")) & "/" & right("0" & Datepart("m",DateAdd("m", 1, apMonthPrev & "/01")),2) & "/01"
			xEndDay = Datepart("yyyy",DateAdd("d", -1, xEndDay)) & "/" & _
					  right("0" & Datepart("m",DateAdd("d", -1, xEndDay)),2) & "/" & _
					  right("0" & Datepart("d",DateAdd("d", -1, xEndDay)),2)
			xSql = xSql & "                     , '" & xEndDay & "' AS 請求対象年月日T"
			xSql = xSql & "                  FROM (SELECT DISTINCT 請求先企業CD"
			xSql = xSql & "                          FROM WD_請求処理"
			xSql = xSql & "                         WHERE WD_請求処理.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "                           AND WD_請求処理.作成日時 = '" & apWkTime & "'"
			xSql = xSql & "                       ) WD_請求処理"
			xSql = xSql & "                  LEFT JOIN"
			xSql = xSql & "                       D_請求"
			xSql = xSql & "                    ON D_請求.企業区分 = 2"
			xSql = xSql & "                   AND WD_請求処理.請求先企業CD = D_請求.企業CD"
			xSql = xSql & "               ) WK_請求"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDB商品情報_商品基本他"
			xSql = xSql & "            ON WK_請求.請求先企業CD = M_FDB商品情報_商品基本他.業者CD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDBASPIT使用期間"
			xSql = xSql & "            ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
			xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
			xSql = xSql & "           AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
			xSql = xSql & "           AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
			xSql = xSql & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= WK_請求.請求対象年月日F"
			xSql = xSql & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= WK_請求.請求対象年月日T"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               WK_請求.請求先企業CD"
			xSql = xSql & "             , WK_請求.請求対象年月日F"
			xSql = xSql & "             , WK_請求.請求対象年月日T"
			xSql = xSql & "       ) WK_前月商品数"
			xSql = xSql & "    ON WD_請求処理.請求先企業CD = WK_前月商品数.請求先企業CD"
			xSql = xSql & " WHERE WD_請求処理.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND WD_請求処理.作成日時 = '" & apWkTime & "'"
			xSql = xSql & " GROUP BY"
			xSql = xSql & "       WD_請求処理.SESSIONID"
			xSql = xSql & "     , WD_請求処理.作成日時"
			xSql = xSql & "     , WD_請求処理.企業区分"
			xSql = xSql & "     , WD_請求処理.請求先企業CD"
			xSql = xSql & "     , WD_請求処理.請求先企業名称"
			xSql = xSql & "     , WD_請求処理.請求額"
			xSql = xSql & "     , WD_請求処理.処理ｽﾃｰﾀｽ"
			xSql = xSql & "     , WD_請求処理.処理対象ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.請求書発行"
			xSql = xSql & "     , WD_請求処理.請求書番号"
			xSql = xSql & "     , WD_請求処理.請求年月"
			xSql = xSql & "     , WD_請求処理.締区分"
			xSql = xSql & "     , WK_商品数.商品数"
			xSql = xSql & "     , WK_前月商品数.商品数"
			xSql = xSql & "     , WD_請求処理.Web発行ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.Web発行済ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.ゼロ円請求書ﾌﾗｸﾞ"
			objConn.execute xSql
'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_Bar(1)

            Call  csOutputLogTxt("【仕入先：WD_請求処理登録】afSetData(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
'☆☆☆　Satus表示　☆☆☆☆
	
			If Err<>0 Then
				Call asDisplayMsg(99)
				Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
				Exit Function
			End If
			
		Case "6"	'▼▼▼▼メーカー請求▼▼▼▼
			'SQL作成
			xSql = ""
			xSql = xSql & "INSERT INTO WD_請求処理"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 企業区分"
			xSql = xSql & "     , 請求先企業CD"
			xSql = xSql & "     , 請求先企業名称"
			xSql = xSql & "     , 商品数"
			xSql = xSql & "     , 前月商品数"
			xSql = xSql & "     , 請求額"
			xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
			xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
			xSql = xSql & "     , 請求書発行"
			xSql = xSql & "     , 請求書番号"
			xSql = xSql & "     , 請求年月"
			xSql = xSql & "     , 請求対象年月日F"
			xSql = xSql & "     , 請求対象年月日T "
			xSql = xSql & "     , Web発行ﾌﾗｸﾞ "
			xSql = xSql & "     , Web発行済ﾌﾗｸﾞ "
			xSql = xSql & "     , 締区分 "
			xSql = xSql & "     , ゼロ円請求書ﾌﾗｸﾞ ) "
			xSql = xSql & "SELECT '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apWkTime & "'"
			xSql = xSql & "     , 6"
			xSql = xSql & "     , TBL_請求.企業CD"
			xSql = xSql & "     , M_ﾒｰｶｰ.ﾒｰｶｰ名称"
			xSql = xSql & "     , ISNULL(TBL_商品数.商品数, 0)"
			xSql = xSql & "     , ISNULL(TBL_前月商品数.商品数, 0)"
			'請求年月が適格請求書開始年月以降かどうかで分岐
            If apTekikakuSeikyuStartMonth <= apMonth Then 
                xSql = xSql & "     , 計算列_標準税率対象合計 + 計算列_標準税率消費税"
			Else
                xSql = xSql & "     , 当月請求金額 + 当月消費税"
			End If  
			xSql = xSql & "     , 9"
			If CInt(apDispFlg) = 0 Then
				'未処理分で検索
				xSql = xSql & ", 1 "
			Else
				'処理分で検索
				xSql = xSql & ", 0 "
			End If
			xSql = xSql & "     , IsNull(TBL_履歴.発行ﾌﾗｸﾞ, 0)"
			xSql = xSql & "     , IsNull(TBL_履歴.請求書番号, '')"
			xSql = xSql & "     , '" & apMonth & "'"
			xSql = xSql & "     , TBL_商品数.請求対象年月日F"
			xEndDay = Datepart("yyyy",DateAdd("m", 1, apMonth & "/01")) & "/" & right("0" & Datepart("m",DateAdd("m", 1, apMonth & "/01")),2) & "/01"
			xEndDay = Datepart("yyyy",DateAdd("d", -1, xEndDay)) & "/" & _
					  right("0" & Datepart("m",DateAdd("d", -1, xEndDay)),2) & "/" & _
					  right("0" & Datepart("d",DateAdd("d", -1, xEndDay)),2)
			xSql = xSql & "     , '" & xEndDay & "' "
			xSql = xSql & "     , IsNull(TBL_請求.Web発行, 0)*2"
			xSql = xSql & "     , IsNull(TBL_履歴.WEB発行済ﾌﾗｸﾞ, 0)"
			xSql = xSql & "     , " & apSeikyuType
			xSql = xSql & "     , IsNull(TBL_履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ, 0)"
			'*********** ↓From句↓ ***********
			xSql = xSql & "  FROM (SELECT *"
			xSql = xSql & "          FROM D_請求"
			xSql = xSql & "         WHERE 企業区分 = 6"
			xSql = xSql & "           AND 契約開始日 Is Not Null"
			xSql = xSql & "           AND 上位企業CD = 0 "
			xSql = xSql & "       ) TBL_請求"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT TBL_請求.企業CD"
			xSql = xSql & "             , TBL_請求.請求対象年月日F"
			xSql = xSql & "             , COUNT(TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD) AS 商品数"
			xSql = xSql & "          FROM (SELECT D_請求.*"
			xSql = xSql & "                     , CASE D_請求.請求期間区分 "
			xSql = xSql & "                       WHEN 0 THEN '" & apMonth & "/01'"
			xSql = xSql & "                       WHEN 1 THEN (CASE D_請求.請求開始月 "
			xSql = xSql & "                                    WHEN 1  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonth,4)-1) & "/08/01' "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonth,4)) & "/02/01' END) "
			xSql = xSql & "                                    WHEN 2  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/09/01' "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonth,4)) & "/03/01' END) "
			xSql = xSql & "                                    WHEN 3  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonth,4)-1) & "/10/01' "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonth,4)) & "/04/01' END) "
			xSql = xSql & "                                    WHEN 4  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonth,4)-1) & "/11/01' "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonth,4)) & "/05/01' END) "
			xSql = xSql & "                                    WHEN 5  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonth,4)-1) & "/12/01' "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonth,4)) & "/06/01' END) "
			xSql = xSql & "                                    WHEN 6  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonth,4)) & "/01/01' "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonth,4)) & "/07/01' END) "
			xSql = xSql & "                                    WHEN 7  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonth,4)) & "/02/01' "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonth,4)-1) & "/08/01' END) "
			xSql = xSql & "                                    WHEN 8  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonth,4)) & "/03/01' "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/09/01' END) "
			xSql = xSql & "                                    WHEN 9  THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonth,4)) & "/04/01' "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonth,4)-1) & "/10/01' END) "
			xSql = xSql & "                                    WHEN 10 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonth,4)) & "/05/01' "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonth,4)-1) & "/11/01' END) "
			xSql = xSql & "                                    WHEN 11 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonth,4)) & "/06/01' "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonth,4)-1) & "/12/01' END) "
			xSql = xSql & "                                    WHEN 12 THEN (CASE " & CInt(right(apMonth,2)) & " "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonth,4)) & "/07/01' "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonth,4)-1) & "/01/01' END) "
			xSql = xSql & "                                     END) "
			xSql = xSql & "                       WHEN 2 THEN '" & CInt(left(apMonth,4)-1) & "/" & right(apMonth,2) & "/01' END AS 請求対象年月日F"
			xSql = xSql & "                  FROM D_請求"
			xSql = xSql & "                 WHERE 企業区分 = 6"
			xSql = xSql & "                   AND 契約開始日 Is Not Null"
			xSql = xSql & "                   AND 上位企業CD = 0 "
			xSql = xSql & "               ) TBL_請求"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               (SELECT DISTINCT"
			xSql = xSql & "                       ASPITﾒｰｶｰCD"
			xSql = xSql & "                     , メーカーコード"
			xSql = xSql & "                     , メーカープライベートコード"
			xSql = xSql & "                     , 共通商品コード"
			xSql = xSql & "                  FROM VM_FDBﾒｰｶｰ登録商品"
			xSql = xSql & "               ) TBL_ﾒｰｶｰ登録商品"
			xSql = xSql & "            ON TBL_請求.企業CD = TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDBASPIT使用期間"
			'xSql = xSql & "            ON TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD = M_FDBASPIT使用期間.業者CD"
			xSql = xSql & "            ON M_FDBASPIT使用期間.業者CD = 0"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
			xSql = xSql & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= TBL_請求.請求対象年月日F"
			xSql = xSql & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= '" & xEndDay & "'"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD IS NOT NULL"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               TBL_請求.企業CD"
			xSql = xSql & "             , TBL_請求.請求対象年月日F"
			xSql = xSql & "       ) TBL_商品数"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_商品数.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT TBL_請求.企業CD"
			xSql = xSql & "             , TBL_請求.請求対象年月日F"
			xSql = xSql & "             , COUNT(TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD) AS 商品数"
			xSql = xSql & "          FROM (SELECT D_請求.*"
			xSql = xSql & "                     , CASE D_請求.請求期間区分 "
			xSql = xSql & "                       WHEN 0 THEN '" & apMonthPrev & "/01'"
			xSql = xSql & "                       WHEN 1 THEN (CASE D_請求.請求開始月 "
			xSql = xSql & "                                    WHEN 1  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonthPrev,4)-1) & "/08/01' "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonthPrev,4)) & "/02/01' END) "
			xSql = xSql & "                                    WHEN 2  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonthPrev,4)-1) & "/09/01' "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonthPrev,4)) & "/03/01' END) "
			xSql = xSql & "                                    WHEN 3  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonthPrev,4)-1) & "/10/01' "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonthPrev,4)) & "/04/01' END) "
			xSql = xSql & "                                    WHEN 4  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonthPrev,4)-1) & "/11/01' "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonthPrev,4)) & "/05/01' END) "
			xSql = xSql & "                                    WHEN 5  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonthPrev,4)-1) & "/12/01' "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonthPrev,4)) & "/06/01' END) "
			xSql = xSql & "                                    WHEN 6  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonthPrev,4)) & "/01/01' "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonthPrev,4)) & "/07/01' END) "
			xSql = xSql & "                                    WHEN 7  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 7 THEN '" & CInt(left(apMonthPrev,4)) & "/02/01' "
			xSql = xSql & "                                                  WHEN 1 THEN '" & CInt(left(apMonthPrev,4)-1) & "/08/01' END) "
			xSql = xSql & "                                    WHEN 8  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 8 THEN '" & CInt(left(apMonthPrev,4)) & "/03/01' "
			xSql = xSql & "                                                  WHEN 2 THEN '" & CInt(left(apMonthPrev,4)-1) & "/09/01' END) "
			xSql = xSql & "                                    WHEN 9  THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 9 THEN '" & CInt(left(apMonthPrev,4)) & "/04/01' "
			xSql = xSql & "                                                  WHEN 3 THEN '" & CInt(left(apMonthPrev,4)-1) & "/10/01' END) "
			xSql = xSql & "                                    WHEN 10 THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 10 THEN '" & CInt(left(apMonthPrev,4)) & "/05/01' "
			xSql = xSql & "                                                  WHEN 4  THEN '" & CInt(left(apMonthPrev,4)-1) & "/11/01' END) "
			xSql = xSql & "                                    WHEN 11 THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 11 THEN '" & CInt(left(apMonthPrev,4)) & "/06/01' "
			xSql = xSql & "                                                  WHEN 5  THEN '" & CInt(left(apMonthPrev,4)-1) & "/12/01' END) "
			xSql = xSql & "                                    WHEN 12 THEN (CASE " & CInt(right(apMonthPrev,2)) & " "
			xSql = xSql & "                                                  WHEN 12 THEN '" & CInt(left(apMonthPrev,4)) & "/07/01' "
			xSql = xSql & "                                                  WHEN 6  THEN '" & CInt(left(apMonthPrev,4)-1) & "/01/01' END) "
			xSql = xSql & "                                     END) "
			xSql = xSql & "                       WHEN 2 THEN '" & CInt(left(apMonthPrev,4)-1) & "/" & right(apMonthPrev,2) & "/01' END AS 請求対象年月日F"
			xSql = xSql & "                  FROM D_請求"
			xSql = xSql & "                 WHERE 企業区分 = 6"
			xSql = xSql & "                   AND 契約開始日 Is Not Null"
			xSql = xSql & "                   AND 上位企業CD = 0 "
			xSql = xSql & "               ) TBL_請求"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               (SELECT DISTINCT"
			xSql = xSql & "                       ASPITﾒｰｶｰCD"
			xSql = xSql & "                     , メーカーコード"
			xSql = xSql & "                     , メーカープライベートコード"
			xSql = xSql & "                     , 共通商品コード"
			xSql = xSql & "                  FROM VM_FDBﾒｰｶｰ登録商品"
			xSql = xSql & "               ) TBL_ﾒｰｶｰ登録商品"
			xSql = xSql & "            ON TBL_請求.企業CD = TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDBASPIT使用期間"
			'xSql = xSql & "            ON TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD = M_FDBASPIT使用期間.業者CD"
			xSql = xSql & "            ON M_FDBASPIT使用期間.業者CD = 0"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
			xSql = xSql & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= TBL_請求.請求対象年月日F"
			xSql = xSql & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= '" & xEndDay & "'"
			xSql = xSql & "           AND TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD IS NOT NULL"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               TBL_請求.企業CD"
			xSql = xSql & "             , TBL_請求.請求対象年月日F"
			xSql = xSql & "       ) TBL_前月商品数"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_前月商品数.企業CD"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_ﾒｰｶｰ"
			xSql = xSql & "    ON TBL_請求.企業CD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT *"
			xSql = xSql & "          FROM D_請求書履歴"
			xSql = xSql & "         WHERE 企業区分 = 6"
			xSql = xSql & "           AND LEFT(締日,7) = '" & apMonth & "'"
			xSql = xSql & "       ) TBL_履歴"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_履歴.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT COUNT(店舗CD) 件数"
			xSql = xSql & "             , 企業CD"
			xSql = xSql & "          FROM D_請求個別"
			xSql = xSql & "         WHERE 企業区分 = 6"
			xSql = xSql & "           AND 請求書発行区分 = 0"
			xSql = xSql & "         GROUP BY 企業CD"
			xSql = xSql & "       ) TBL_店舗数"
			xSql = xSql & "    ON TBL_請求.企業CD=TBL_店舗数.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , SUM(自動引落区分) AS 自動引落区分"
			xSql = xSql & "          FROM D_請求個別"
			xSql = xSql & "         WHERE 企業区分 = 6"
			xSql = xSql & "           AND 請求書発行区分 = 1"
			xSql = xSql & "         GROUP BY 企業CD"
			xSql = xSql & "       ) TBL_引落"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_引落.企業CD "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗"
			xSql = xSql & "    ON TBL_履歴.企業CD=M_店舗.企業CD"
			xSql = xSql & "   AND TBL_履歴.店舗CD=M_店舗.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業区分, 企業CD, max(入金日付) as 入金日付"
			xSql = xSql & "          FROM D_入金"
			xSql = xSql & "         WHERE 企業区分 = 6"
			xSql = xSql & "           AND 対象締年月 = '" & apMonth & "'"
			xSql = xSql & "         GROUP BY 企業区分, 企業CD"
			xSql = xSql & "       ) AS TBL_入金"
			xSql = xSql & "    ON TBL_請求.企業CD = TBL_入金.企業CD "
			If apNyukinZumi = "on" Then
				' 表示条件に入金済が設定されている場合
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (SELECT D_請求書履歴.企業CD, max(締日) as 前回締日"
				xSql = xSql & "          FROM D_請求書履歴"
				xSql = xSql & "          LEFT JOIN"
				xSql = xSql & "               D_入金"
				xSql = xSql & "            ON D_請求書履歴.企業CD = D_入金.企業CD "
				xSql = xSql & "         WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' "
				xSql = xSql & "         GROUP BY D_請求書履歴.企業CD"
				xSql = xSql & "       ) AS TBL_前回締日"
				xSql = xSql & "    ON TBL_入金.企業CD = TBL_前回締日.企業CD"
				xSql = xSql & "   AND TBL_入金.入金日付 > TBL_前回締日.前回締日 "
			End If

'--start 2014/07/15 add by sako
			If apZeroNo = "on" or apZeroOnly = "on" Then
				' 表示条件に0円含まない、0円のみが設定されている場合
			
	            xSql=xSql & " LEFT JOIN ( "
	            xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	            xSql=xSql & "   (SUM(D_請求書履歴.当月請求金額) + SUM(D_請求書履歴.当月消費税) + SUM(D_請求書履歴.前月課金差額) + SUM(D_請求書履歴.前月課金税差額)) 前月残高"
	            xSql=xSql & "   FROM D_請求書履歴 "
	            xSql=xSql & "   WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	            xSql=xSql & " ) AS WK_請求書履歴 "
	            xSql=xSql & " ON  TBL_請求.企業区分 = WK_請求書履歴.企業区分"
	            xSql=xSql & " AND TBL_請求.企業CD = WK_請求書履歴.企業CD"	
	            
	            xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	            xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 6 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
	            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金前回"
	            xSql=xSql & "   ON TBL_請求.企業CD = WK_入金前回.企業CD"
	            xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金前回.企業区分"
	            
                xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
                xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 6 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD=0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & xEndDay & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
                xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金"
                xSql=xSql & "   ON TBL_請求.企業CD = WK_入金.企業CD"
                xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金.企業区分"			

	            xSql=xSql & " LEFT JOIN ( "
	            xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
	            xSql=xSql & "   (SUM(D_請求書履歴.当月請求金額) + SUM(D_請求書履歴.当月消費税) + SUM(D_請求書履歴.前月課金差額) + SUM(D_請求書履歴.前月課金税差額)) 前月残高"
	            xSql=xSql & "   FROM D_請求書履歴 "
	            xSql=xSql & "   WHERE LEFT(D_請求書履歴.締日, 7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
	            xSql=xSql & " ) AS WK_請求書履歴個別 "
	            xSql=xSql & " ON  TBL_請求.企業区分 = WK_請求書履歴個別.企業区分"
	            xSql=xSql & " AND TBL_請求.企業CD = WK_請求書履歴個別.企業CD"	
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_請求書履歴個別.店舗CD"	
	            
	            xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
	            xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 6 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
	            xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金前回個別"
	            xSql=xSql & "   ON TBL_請求.企業CD = WK_入金前回個別.企業CD"
	            xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金前回個別.企業区分"
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_入金前回個別.店舗CD"	
	            
                xSql=xSql & " LEFT JOIN "
		        xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
                xSql=xSql & "       FROM D_入金 "
	            xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
	            xSql=xSql & "                  WHERE D_請求書履歴.企業区分= 6 AND LEFT(D_請求書履歴.締日,7) < '" & apMonth & "' AND 店舗CD<>0"
	            xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
	            xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
	            xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
	            xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
	            xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & xEndDay & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD<>0"
                xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS WK_入金個別"
                xSql=xSql & "   ON TBL_請求.企業CD = WK_入金個別.企業CD"
                xSql=xSql & "  AND TBL_請求.企業区分 = WK_入金個別.企業区分"	
	            xSql=xSql & " AND TBL_履歴.店舗CD = WK_入金個別.店舗CD"			
			End If
'--end						
			'*********** ↓Where句↓ ***********
			xSql = xSql & " WHERE TBL_請求.契約開始日<='" & apMonth & "/99'"
			xSql = xSql & "   AND LEFT(TBL_請求.契約終了日,7)>='" & apMonth & "'"
			xSql = xSql & "   AND LEFT(TBL_請求.停止日付,7)>'" & apMonth & "'"
			xSql = xSql & "   AND (   TBL_請求.請求期間区分=0 "
			xSql = xSql & "        OR (    TBL_請求.請求期間区分=1"
			xSql = xSql & "            AND (   CASE TBL_請求.請求開始月 "
			xSql = xSql & "                    WHEN 1 THEN 7 WHEN 2 THEN 8 WHEN 3 THEN 9 WHEN 4 THEN 10 "
			xSql = xSql & "                    WHEN 5 THEN 11 WHEN 6 THEN 12 WHEN 7 THEN 1 WHEN 8 THEN 2 "
			xSql = xSql & "                    WHEN 9 THEN 3 WHEN 10 THEN 4 WHEN 11 THEN 5 WHEN 12 THEN 6 END = " & cint(right(apMonth,2)) & " "
			xSql = xSql & "                 OR TBL_請求.請求開始月 = " & right(apMonth,2)
			xSql = xSql & "                )"
			xSql = xSql & "           )"
			xSql = xSql & "        OR (    TBL_請求.請求期間区分 = 2"
			xSql = xSql & "            AND TBL_請求.請求開始月  = " & right(apMonth,2)
			xSql = xSql & "           )"
			xSql = xSql & "       )"
			If apJidouHikiotoshi = "on" and apHurikomi <> "on" Then
				'表示条件に自動引落が設定されている場合
				xSql = xSql & "   AND (   (TBL_請求.自動引落区分 = 1 AND M_店舗.企業CD IS NULL)"
				xSql = xSql & "        OR (TBL_引落.自動引落区分 > 0 AND M_店舗.企業CD IS NOT NULL)"
				xSql = xSql & "        OR (TBL_引落.自動引落区分 > 0 AND TBL_履歴.企業CD IS NULL)) "
			End If
			If apNyukinZumi = "on" Then
				'表示条件に入金済が設定されている場合
				xSql = xSql & " AND (TBL_前回締日.企業CD IS NOT NULL OR (left(TBL_入金.入金日付, 7) = '" & apMonth & "')) "
			End If
			Select Case CInt(apDispFlg)
				Case 0	' 未処理分
					xSql = xSql & " AND (TBL_履歴.企業CD IS NULL OR TBL_履歴.処理区分 = 0) "
				Case 1	' 処理済
					xSql = xSql & " AND (TBL_履歴.処理区分 = 1) "
			End Select
			If apCdFrom<>"" Then
				xSql = xSql & " AND TBL_請求.企業CD >=" & apCdFrom
			End If			
			If apCdTo<>"" Then
				xSql = xSql & " AND TBL_請求.企業CD <=" & apCdTo
			End If			
			If apLikeName<>"" Then
				xSql = xSql & " AND M_ﾒｰｶｰ.ﾒｰｶｰ名称 Like '%" & apLikeName & "%'"
			End If
			
					'* 2010/10/14　検索条件追加　higashijima
			'WEB発行		
			If apWebhakou = "on" or apWebhakoumikaku = "on"  Then
				xSql = xSql & " AND TBL_請求.Web発行 = 1 "
			End If
			'WEB発行未確定		
			If apWebhakoumikaku = "on" Then
				xSql = xSql & " AND TBL_履歴.WEB発行済ﾌﾗｸﾞ = 0 "
			End If
			'--- 表示条件(振込)
			If apHurikomi = "on" and apJidouHikiotoshi <> "on" Then
				xSql = xSql & " AND (TBL_請求.自動引落区分 = 0) "
			End If
			'優先順位
			Select Case CInt(apYuusenjyuni)
				Case 0	' 低
					xSql = xSql & " AND (TBL_請求.優先順位 IS NULL OR TBL_請求.優先順位 = 0) "
				Case 1	' 中
					xSql = xSql & " AND (TBL_請求.優先順位 = 1) "
				Case 2	' 高
					xSql = xSql & " AND (TBL_請求.優先順位 = 2) "
			End Select
            '--start 2014/07/15 add by sako			
			'--- 表示条件(0円含まない)
			If apZeroNo = "on" Then
		        xSql=xSql & " AND ((TBL_履歴.店舗CD=0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 <> 0)"
			    xSql=xSql & "         OR (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 <> 0)))"		
			    xSql=xSql & " OR  (TBL_履歴.店舗CD<>0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴個別.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金個別.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 <> 0)"
			    xSql=xSql & "         OR (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 <> 0))))"	
			End If	
			'--- 表示条件(0円のみ)
			If apZeroOnly = "on" Then
		        xSql=xSql & " AND ((TBL_履歴.店舗CD=0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 = 0)"
			    xSql=xSql & "         AND (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 = 0)))"		
			    xSql=xSql & " OR  (TBL_履歴.店舗CD<>0 "
		        xSql=xSql & "      AND ((IsNull(WK_請求書履歴個別.前月残高,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.入金金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.値引金額,0)"
		        xSql=xSql & "           -IsNull(WK_入金前回個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.前月課金差額 "
		        xSql=xSql & "           +TBL_履歴.前月課金税差額 "
		        xSql=xSql & "           -IsNull(WK_入金個別.入金金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.値引金額,0) "
		        xSql=xSql & "           -IsNull(WK_入金個別.振込手数料金額,0)"
		        xSql=xSql & "           +TBL_履歴.当月請求金額"
		        xSql=xSql & "           +TBL_履歴.当月消費税 = 0)"
			    xSql=xSql & "         AND (TBL_履歴.当月請求金額+TBL_履歴.当月消費税 = 0))))"	
			End If	
'--end	

            Call  csOutputLogTxt("【メーカー：WD_請求処理登録】afSetData(list.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))
		
			'SQL実行
			xCnt=0
			objConn.execute xSql,xCnt

'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
			
			'エラーの場合、メッセージ表示
			If Err<>0 Then
				Call asDisplayMsg(99)
				Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
				Exit Function
			End If
			
			'データ無しの場合、メッセージ表示
			If xCnt=0 Then
				Call asDisplayMsg(1)
				Exit Function
			End If
			
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	
	afSetData = True

End Function
%>

<%
Function afDeleteNotTarget(xData(), xDayData())
'************************************************************************
'*  関数名　　: afDeleteNotTarget() 
'*  版数　　　: 001
'*  機能概要　: 買掛締、未検品無、売掛差額無チェックがされている場合該当するデータを削除する
'*  引数　　　: xData: 検索条件データ配列, xDayData:検索条件日付データ配列
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/06/21 Rev6.6.21 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xWhere
	Dim xIdx
	Dim xTemp()
	Dim xCnt
	Dim xDelete()
	Dim xDeleteCnt
	Dim xShiiresakiCd

On Error Resume Next
	
	afDeleteNotTarget = False
	Redim xDelete(0)
	xDeleteCnt = 0
	xShiiresakiCd = 0

	For xIdx = 0 To UBound(xData, 2)
		xSql = " SELECT M_企業.企業略称,検品済,未検品,売掛,買掛締"
		xSql = xSql & " FROM (SELECT * FROM M_企業 WHERE M_企業.企業CD=" & xData(7,xIdx) & ") M_企業"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT SUM(CASE WHEN 伝票区分=1 THEN -伝票合計金額 ELSE 伝票合計金額 END) 検品済,企業CD FROM S_仕入伝票HF"
		xSql = xSql & " WHERE 企業CD=" & xData(7,xIdx)
		xSql = xSql & " AND 仕入先CD=" & xData(0,xIdx)
		If cstr(xData(11,xIdx))<>"" then
			If xData(11,xIdx)="0" then
				If xData(12,xIdx)<>"" then
					xSql = xSql & " AND 仕入先営業所CD NOT IN (SELECT 店舗CD FROM D_請求個別 WHERE 企業区分=2 AND 企業CD=" & xData(0,xIdx) & " AND 請求書発行区分=1)"
				End If
			Else
				xSql = xSql & " AND 仕入先営業所CD=" & xData(11,xIdx)
			End If
		End If
		xSql = xSql & " AND 精算仕入日>='" & xDayData(0, xIdx) & "'"
		xSql = xSql & " AND 精算仕入日<='" & xDayData(1, xIdx) & "'"
		xSql = xSql & " GROUP BY 企業CD) TBL_検品済"
		xSql = xSql & " ON M_企業.企業CD=TBL_検品済.企業CD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT SUM(CASE WHEN 伝票区分=1 THEN -伝票合計金額 ELSE 伝票合計金額 END) 未検品,企業CD FROM S_入出荷予定伝票HF"
		xSql = xSql & " WHERE 企業CD=" & xData(7,xIdx)
		xSql = xSql & " AND 仕入先CD=" & xData(0,xIdx)
		If cstr(xData(11,xIdx))<>"" then
			If xData(11,xIdx)="0" then
				If xData(12,xIdx)<>"" then
					xSql = xSql & " AND 仕入先営業所CD NOT IN (SELECT 店舗CD FROM D_請求個別 WHERE 企業区分=2 AND 企業CD=" & xData(0,xIdx) & " AND 請求書発行区分=1)"
				End If
			Else
				xSql = xSql & " AND 仕入先営業所CD=" & xData(11,xIdx)
			End If
		End If
		xSql = xSql & " AND 検品ﾌﾗｸﾞ=0"
		xSql = xSql & " AND 精算仕入日>='" & xDayData(0, xIdx) & "'"
		xSql = xSql & " AND 精算仕入日<='" & xDayData(1, xIdx) & "'"
		xSql = xSql & " GROUP BY 企業CD) TBL_未検品"
		xSql = xSql & " ON M_企業.企業CD=TBL_未検品.企業CD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT SUM(CASE WHEN 伝票区分=1 THEN -伝票合計金額 ELSE 伝票合計金額 END) 売掛,企業CD FROM S_売上伝票HF"
		xSql = xSql & " WHERE 企業CD=" & xData(7,xIdx)
		xSql = xSql & " AND 仕入先CD=" & xData(0,xIdx)
		If cstr(xData(11,xIdx))<>"" then
			If xData(11,xIdx)="0" then
				If xData(12,xIdx)<>"" then
					xSql = xSql & " AND 仕入先営業所CD NOT IN (SELECT 店舗CD FROM D_請求個別 WHERE 企業区分=2 AND 企業CD=" & xData(0,xIdx) & " AND 請求書発行区分=1)"
				End If
			Else
				xSql = xSql & " AND 仕入先営業所CD=" & xData(11,xIdx)
			End If
		End If
		xSql = xSql & " AND 売上日>='" & xDayData(0, xIdx) & "'"
		xSql = xSql & " AND 売上日<='" & xDayData(1, xIdx) & "'"
		xSql = xSql & " GROUP BY 企業CD) TBL_売掛"
		xSql = xSql & " ON M_企業.企業CD=TBL_売掛.企業CD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT 当月仕入高 買掛締,企業CD FROM S_買掛締F"
		xSql = xSql & " WHERE 企業CD=" & xData(7,xIdx)
		xSql = xSql & " AND 仕入先CD=" & xData(0,xIdx)
		xSql = xSql & " AND LEFT(買掛締年月日,7)='" & apMonth & "') TBL_買掛締"
		xSql = xSql & " ON M_企業.企業CD=TBL_買掛締.企業CD"

		xWhere = ""
		If apKaikakeShime = "on" Then
			' 表示条件に買掛締がチェックされている場合
			xWhere = " where ( (検品済 is null and 未検品 is null and 売掛 is null) "
			xWhere = xWhere & " or ((TBL_検品済.企業CD is not null and TBL_買掛締.企業CD is not null) "
			xWhere = xWhere & " or (TBL_未検品.企業CD is not null and TBL_買掛締.企業CD is not null)) ) "
		End If
		If apMikenpin = "on" Then
			If xWhere <> "" Then
				xWhere = xWhere & " and "
			Else
				xWhere = " where "
			End If
			' 表示条件に未検品無がチェックされている場合
			xWhere = xWhere & " (未検品 is null) "
		End If
		If apUrikakeSagaku = "on" Then
			If xWhere <> "" Then
				xWhere = xWhere & " and "
			Else
				xWhere = " where "
			End If
			' 表示条件に売掛差額無がチェックされている場合
			xWhere = xWhere & " (isnull(検品済, 0) + isnull(未検品, 0) = isnull(売掛, 0)) "
		End If
		xSql = xSql & xWhere

		Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
			Case SQL_SUCCESS
			Case SQL_DATA_NONE
				If CStr(xShiiresakiCd) <> CStr(xData(0, xIdx)) Then
					' 見つかったので請求先仕入先を削除対象とする
					xDelete(xDeleteCnt) = xData(0, xIdx)
					xDeleteCnt = xDeleteCnt + 1
					Redim Preserve xDelete(xDeleteCnt)
					xShiiresakiCd = xData(0, xIdx)
				End If
			Case SQL_NG
				Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
				Exit Function
		End Select
	Next

	If xDeleteCnt > 0 Then
		' 削除対象のデータをワークテーブルから削除
		xSql = "delete from WD_請求処理 "
		xSql = xSql & " where SESSIONID = " & Session.SessionID
		xSql = xSql & " and 作成日時 = '" & apWkTime & "' "
		If xDeleteCnt > 0 Then
			xSql = xSql & " and 請求先企業CD in (" 
			For xIdx = 0 To UBound(xDelete) - 1
				If xIdx > 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & xDelete(xIdx)
			Next
			xSql = xSql & ") "
		End If
		objConn.Execute xSql
	
		If Err <> 0 Then
			Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
			Exit Function
		End If
	End If

	afDeleteNotTarget = True
	Exit Function
End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*           : 2009/05/08 Rev 9.5.8 請求対象にﾒｰｶｰを追加、商品数を項目に追加 by 鈴木
'*           : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afGetData=false
	
	'SQL文作成
	Select Case apSeikyuFlg
		Case "3"	'企業請求
			xSql = ""
			xSql = xSql & "SELECT WD_請求処理.請求先企業CD"
			xSql = xSql & "     , WD_請求処理.請求先企業名称"
			xSql = xSql & "     , WD_請求処理.店舗件数"
			xSql = xSql & "     , WD_請求処理.請求額"
			xSql = xSql & "     , WD_請求処理.処理ｽﾃｰﾀｽ"
			xSql = xSql & "     , WD_請求処理.処理対象ﾌﾗｸﾞ"
			xSql = xSql & "     , D_請求ｺﾝﾄﾛｰﾙ.企業今回締年月"
			xSql = xSql & "     , WD_請求処理.請求書発行"
			xSql = xSql & "     , WD_請求処理.請求書番号"
			xSql = xSql & "     , WD_請求処理.Web発行ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.Web発行済ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.ゼロ円請求書ﾌﾗｸﾞ"
			xSql = xSql & "     , ISNULL(VD_請求残照会_適格請求書.残高, 0) AS ゼロ円請求書判定用残高"
			xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ"
			xSql = xSql & "     , WD_請求処理"
			xSql = xSql & "  LEFT JOIN VD_請求残照会_適格請求書"
			xSql = xSql & "       ON WD_請求処理.請求書番号 = VD_請求残照会_適格請求書.請求書番号"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時 = '" & apWkTime & "'"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       請求先企業CD"
			xSql = xSql & "     , 請求書番号"
		Case "2"	'仕入先請求
			xSql = ""
			xSql = xSql & "SELECT WD_請求処理.請求先企業CD"
			xSql = xSql & "     , WD_請求処理.請求先企業名称"
			xSql = xSql & "     , WD_請求処理.企業CD"
			xSql = xSql & "     , WD_請求処理.企業名称"
			xSql = xSql & "     , CASE WHEN WD_請求処理.買掛締ﾌﾗｸﾞ=0 THEN '&nbsp;' ELSE '済' END"
			xSql = xSql & "     , WD_請求処理.検品済金額"
			xSql = xSql & "     , WD_請求処理.未検品金額"
			xSql = xSql & "     , WD_請求処理.合計金額"
			xSql = xSql & "     , WD_請求処理.売掛差額"
			xSql = xSql & "     , WD_請求処理.請求額"
			xSql = xSql & "     , WD_請求処理.処理ｽﾃｰﾀｽ"
			xSql = xSql & "     , WD_請求処理.処理対象ﾌﾗｸﾞ"
			xSql = xSql & "     , D_請求ｺﾝﾄﾛｰﾙ.取引先今回締年月"
			xSql = xSql & "     , WD_請求処理.請求書発行"
			xSql = xSql & "     , WD_請求処理.請求書番号"
			xSql = xSql & "     , WD_請求処理.商品数"
			xSql = xSql & "     , WD_請求処理.買掛締ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.前月再集計ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.Web発行ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.Web発行済ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.ゼロ円請求書ﾌﾗｸﾞ"
			xSql = xSql & "     , ISNULL(VD_請求残照会_適格請求書.残高, 0) AS ゼロ円請求書判定用残高"
			xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ"
			xSql = xSql & "     , WD_請求処理"
			xSql = xSql & "  LEFT JOIN VD_請求残照会_適格請求書"
			xSql = xSql & "       ON WD_請求処理.請求書番号 = VD_請求残照会_適格請求書.請求書番号"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時 = '" & apWkTime & "'"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       請求先企業CD"
			xSql = xSql & "     , 請求書番号"
			xSql = xSql & "     , 企業CD"
		Case "6"	'メーカー請求
			xSql = ""
			xSql = xSql & "SELECT WD_請求処理.請求先企業CD"
			xSql = xSql & "     , WD_請求処理.請求先企業名称"
			xSql = xSql & "     , WD_請求処理.商品数"
			xSql = xSql & "     , WD_請求処理.請求額"
			xSql = xSql & "     , WD_請求処理.処理ｽﾃｰﾀｽ"
			xSql = xSql & "     , WD_請求処理.処理対象ﾌﾗｸﾞ"
			xSql = xSql & "     , D_請求ｺﾝﾄﾛｰﾙ.ﾒｰｶｰ今回締年月"
			xSql = xSql & "     , WD_請求処理.請求書発行"
			xSql = xSql & "     , WD_請求処理.請求書番号"
			xSql = xSql & "     , WD_請求処理.Web発行ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.Web発行済ﾌﾗｸﾞ"
			xSql = xSql & "     , WD_請求処理.ゼロ円請求書ﾌﾗｸﾞ"
			xSql = xSql & "     , ISNULL(VD_請求残照会_適格請求書.残高, 0) AS ゼロ円請求書判定用残高"
			xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ"
			xSql = xSql & "     , WD_請求処理"
			xSql = xSql & "  LEFT JOIN VD_請求残照会_適格請求書"
			xSql = xSql & "       ON WD_請求処理.請求書番号 = VD_請求残照会_適格請求書.請求書番号"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時 = '" & apWkTime & "'"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       請求先企業CD"
			xSql = xSql & "     , 請求書番号"
	End Select
	'SQL実行
	apResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),CInt(apDispKensu),apRcdNum,apCnt,apListDat,False)
	Select Case apResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asDisplayMsg(1)
			Exit Function
			
		Case SQL_NG
			'エラー時
			Call asDisplayMsg(99)
			Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
			Exit Function
			
	End Select
	
	'正常終了
	afGetData = True
	
End Function
%>

<%
Function afGetTekikakuSeikyuStartMonth(rstrTekikakuSeikyuStartMonth)
'************************************************************************
'*  関数名      : Function afGetTekikakuSeikyuStartMonth
'*  機能概要    : 適格請求書開始日-1か月から適格請求書開始年月を取得
'*  引数        : rstrTekikakuSeikyuStartMonth：適格請求書開始年月(OUT)
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : Rev 23.7.12   V2A9-467 アスピットからの請求書におけるレイアウト変更（s-1211） by 横尾
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xCnt

On Error Resume Next
	
	afGetTekikakuSeikyuStartMonth = False
	
	'SQL作成
    xSql =  " SELECT CONVERT(Varchar, DATEADD(Month, -1, 適格請求書開始日), 111) FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1 "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
			'データ無し処理
			Exit Function
	End Select
	
	rstrTekikakuSeikyuStartMonth = Mid(xTemp(0,0),1,7)
    afGetTekikakuSeikyuStartMonth = True
    
End Function
%>

<%
Sub asEditHTMLHed()
'************************************************************************
'*  関数名　　: asEditHTMLHed() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*  　　　　　: Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	Dim xWidth
	
	'表タイプ別にテーブルの横幅を設定
	Select Case apSeikyuFlg
		Case "3"
			xWidth = "650px"
		Case "2"
			xWidth = "1000px"
		Case "6"
			xWidth = "650px"
	End Select
	
	'改ページボタン表示判別
	Select Case apResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
	End Select
	
%>
<SCRIPT Language="JavaScript">
//指定ページへ移動
function MovePage(xNum)
{
	frmIchiran.action="list.asp";
	frmIchiran.hidPageHoukou.value=1;
	frmIchiran.hidRecNum.value=<% = apDispKensu%> * (xNum - 2);
	frmIchiran.submit();
}
function cfChangeAllCheckbox(vFlg) {

    for (xIdx=0;xIdx<document.getElementsByName("chkwebhakou").length;xIdx++){
        document.getElementsByName("chkwebhakou")[xIdx].checked=vFlg
    }	
}


//-->
</SCRIPT>

<BODY onload="ajCommandOk();">
	<FORM action="list.asp" method="post" name="frmIchiran" target="fraList" onsubmit="return false">
		<DIV id="Layer_ALL" style="position:relative; width:100%; height:100%; overflow-y:hidden;overflow-x:auto;">
		<TABLE WIDTH="<%=xWidth%>" ALIGN="center" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR height="23px" WIDTH="">
			<TD align="right">
			    <TABLE  BORDER="0" ><TR><TD>
			    <TABLE WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
			        <TR>
						<TD WIDTH="80px" bgcolor="<% = GD_TABLE_TITLE %>" align="center">
							<FONT color="white">WEB発行確定</FONT>
			            </TD>
						<TD height="" bgcolor="<% = GD_TABLE_FIELD %>" align="center">
							<INPUT type="button" value='全選択' name="btnZenSentaku" onclick = "cfChangeAllCheckbox(true)" style='HEIGHT: 23px; WIDTH: 80px'>
							<INPUT type="button" value='全選択解除' name="btnZenKaijyo" onclick = "cfChangeAllCheckbox(false)" style='HEIGHT: 23px; WIDTH: 80px'>
			            </TD>
			        </TR>			            
			        </TABLE>
			        </TD><TD WIDTH="12px"></TD></TR>			            
			    </TABLE>
			</TD>
		</TR>
		<TR height="23px">
			<TD>
				<DIV id="Layer_Top" style="position:relative; width:100%; height:100%; z-index:2;top: 0px;left:0px;">
					<TABLE WIDTH="100%" ALIGN="left" BORDER="0" CELLSPACING="1" CELLPADDING="0">
					<TR height="28px" valign="bottom">
						<TD NOWRAP align="center" width="2%">
							<INPUT type="hidden" name="hidPageHoukou" value="0">
							<INPUT type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
							<INPUT type="hidden" name="hidPhase" value="1">
							<INPUT type="hidden" name="hidRecNum" value="<%=apRcdNum%>">
							<INPUT type="hidden" name="rdoSeikyu" value="<%=apSeikyuFlg%>">
							<INPUT type="hidden" name="selYear" value="<%=Request("selYear")%>">
							<INPUT type="hidden" name="selMonth" value="<%=Request("selMonth")%>">
							<INPUT type="hidden" name="hidWkTime" value="<%=apWkTime%>">
							<INPUT type="hidden" name="hidZeroSeikyuSyoStopMonth" value="<%=Request("hidZeroSeikyuSyoStopMonth")%>">
						</TD>
						<TD width="25%" align="right"><%=xButtonBack%></TD>
						<TD NOWRAP align="center" width="40%">
							<TABLE align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
							<TR>
								<TD NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" height="21px" align="center">
									<FONT color="white">件数：</FONT>
									<FONT color="white"><STRONG><% = apCnt %></STRONG></FONT>
									<FONT color="white">件（</FONT>
									<SELECT name="selPage" style="WIDTH: 45px" onchange="MovePage(frmIchiran.selPage.value);">
									<%For xIdx=1 To (CLng(apCnt) + CLng(apDispKensu) - 1) \ CLng(apDispKensu)%>
										<%If xIdx = (CLng(apRcdNum) / CLng(apDispKensu)) + 1 Then%>
										<OPTION value="<%=xIdx%>" selected><%=xIdx%></OPTION>
										<%Else%>
										<OPTION value="<%=xIdx%>"><%=xIdx%></OPTION>
										<%End If%>
									<%Next%>
									</SELECT>
									<FONT color="white"> / <% = (CLng(apCnt) + CLng(apDispKensu) - 1) \ CLng(apDispKensu) %>ページ）</FONT>
								</TD>
							</TR>
							</TABLE></TD>
						<TD align="left" width="33%"><%=xButtonNext%></TD>
					</TR>
<%
	'以降の表をタイプ別に表示
	Select Case apSeikyuFlg
		Case "3"
			Call asEditHTML()
		Case "2"
			Call asEditHTMLSIIRE()
		Case "6"
			Call asEditHTMLMAKER()
	End Select
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成(企業）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*           : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xIdx
	Dim xMoney
	Dim xColor
	Dim xChecked
	Dim xwebChecked	
	Dim xSeikyusyo
%>
					<TR height="20px" valign="bottom">
						<TD NOWRAP align="left" width="100%" colspan="4">
							<TABLE WIDTH="920px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
							<TR height="20px" bgcolor="<% = GD_TABLE_TITLE %>">
								<TD NOWRAP WIDTH="5%" align="center">
									<FONT color="white">発行</FONT></TD>
								<TD NOWRAP WIDTH="7%" align="center">
									<FONT color="white">処理</FONT></TD>
								<!-- add-sta 2006/01/22 by Abe -->
								<TD NOWRAP WIDTH="9%" align="center">
									<FONT color="white">請求書番号</FONT></TD>
								<!-- add-end 2006/01/22 by Abe -->
								<TD NOWRAP WIDTH="12%" align="center">
									<FONT color="white">企業ｺｰﾄﾞ</FONT></TD>
								<TD NOWRAP WIDTH="37%" align="center">
									<FONT color="white">名称</FONT></TD>
								<TD NOWRAP WIDTH="7%" align="center">
									<FONT color="white">店舗数</FONT></TD>
								<TD NOWRAP WIDTH="13%" align="center">
									<FONT color="white">請求予定額</FONT></TD>
								<TD NOWRAP WIDTH="10%" align="center">
									<FONT color="white">WEB発行確定</FONT></TD>
							</TR>
							</TABLE>
						</TD>
					</TR>
					</TABLE>
				</DIV>
			</TD>
		</TR>
		<TR>
			<TD>
				<DIV id="Layer_Bottom" style="position:relative; width:100%; height:100%; overflow:auto;overflow-x:hidden;z-index:1; top:0px; left:0px;">
					<TABLE style="margin-right:20px;" WIDTH="920px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
<%
	For xIdx=0 To Ubound(apListDat,2)
		If apListDat(3,xIdx)<>"" And apListDat(6, xIdx) <= apMonth  Then
			'請求額があり、今回締年月が検索年月以降の場合
			if CInt(apListDat(10,xIdx)) = 0 then
				xMoney="<a href='Javascript:ajPopWin(" & apListDat(8,xIdx) & "," & """" & apWkTime & """" & "," & """" & "GDF020" & """" & ")'>" & FormatNumber(apListDat(3,xIdx),0,-1,0,-1) & "</a>"
				xSeikyusyo="<a href='Javascript:ajPopWin(" & apListDat(8,xIdx) & "," & """" & apWkTime & """" & "," & """" & "GDF020" & """" & ")'>" & apListDat(8, xIdx) & "</a>"
				xColor=GD_TABLE_FIELD
			else
				xMoney=FormatNumber(apListDat(3,xIdx),0,-1,0,-1)
				xSeikyusyo=cfSetSpace(apListDat(8,xIdx))
				xColor=GD_TABLE_SUBFIELD
			end if
		Else
			xMoney=cfSetSpace(apListDat(3,xIdx))
			xSeikyusyo=cfSetSpace(apListDat(8,xIdx))
			xColor=GD_TABLE_SUBFIELD
		End If	
		If apListDat(5,xIdx)<>"1" Then
			xChecked=""
		Else
			xChecked="checked"
		End If
		'***** web発行チェック切り替え　　0=ＷＥＢ発行外　1=ＷＥＢ発行対象（チェックＯＮ）　２＝ＷＥＢ発行対象（チェックＯＦＦ	
		If apListDat(9,xIdx)="2" Then
			xwebChecked=""
		Else
			xwebChecked="checked"
		End If
%>
					<TR height="23px" bgcolor="<% = xColor %>">
						<%'====発行====%>
						<TD WIDTH="5%" align="center">
<%
		If CInt(apListDat(7,xIdx))=1 Then
			Response.Write "済"
		ElseIf afZeroSeikyuCheck(CInt(apListDat(11,xIdx)), apListDat(12,xIdx)) Then
			'ゼロ円請求書かつゼロ円請求書発行停止年月以降の場合
			Response.Write "不可"
		Else			
			Response.Write "&nbsp;"
		End If
%>
						</TD>
						<%'====処理====%>
						<TD WIDTH="7%" align="center">
<%
		If apListDat(6,xIdx)>apMonth Then	
			If CInt(apListDat(7,xIdx))=1 Then
				Response.Write "済"
			Else
				Response.Write "&nbsp;"
			End If
		Else
			if CInt(apListDat(10,xIdx))=1  Then  'WEB発行済の場合はチェックボックス無し
				Response.Write "&nbsp;"
			Else

%>
							<INPUT type="checkbox" name="chkSeikyu"
								value="<%=Right("00000000" & apListDat(0,xIdx), 8) & apListDat(8,xIdx)%>" <%=xChecked%>>
								
<%
			end if
		End If
%>			
						</TD>
						<%'====請求書番号====%>
						<TD WIDTH="9%" align="right"><%=xSeikyusyo%></TD>
						<%'====企業ｺｰﾄﾞ====%>
						<TD WIDTH="12%" align="right"><%=apListDat(0,xIdx)%>
							<INPUT type="hidden" name="hidKigyo" value="<%=apListDat(0,xIdx)%>">
		<%If CStr(apListDat(8, xIdx)) <> "" Then%>
							<INPUT type="hidden" name="hidSeikyu" value="<%=apListDat(8,xIdx)%>"></TD>
		<%Else%>
							<INPUT type="hidden" name="hidSeikyu" value="0"></TD>
		<%End If%>
						<%'====名称====%>
						<TD WIDTH="37%" align="left"><%=apListDat(1,xIdx)%></TD>
						<%'====店舗数====%>
						<TD WIDTH="7%" align="right"><%=apListDat(2,xIdx)%></TD>
						<%'====請求予定額====%>
						<TD WIDTH="13%" align="right"><%=xMoney%></TD>
						<%'====WEB発行確定====%>
						<TD WIDTH="10%" align="center">
<%
		If apListDat(3,xIdx)<>"" And apListDat(6, xIdx) <= apMonth  Then

			If CInt(apListDat(10,xIdx))=1 or CInt(apListDat(9,xIdx))=0 Then
				If CInt(apListDat(10,xIdx))=1 Then
					Response.Write "済"
				Else
					Response.Write "&nbsp;"
				End If
			ElseIf afZeroSeikyuCheck(CInt(apListDat(11,xIdx)), apListDat(12,xIdx)) Then
				'ゼロ円請求書かつゼロ円請求書発行停止年月以降の場合
				Response.Write "&nbsp;"
			Else
%>
							
							<INPUT type="checkbox" name="chkwebhakou" id="chkwebhakou"
								value="<%=Right("00000000" & apListDat(0,xIdx), 8) & apListDat(8,xIdx)%>" <%=xwebChecked%>>
								
								
<%
							
			end if
		Else
				If CInt(apListDat(10,xIdx))=1 Then
					Response.Write "済"
				Else
					Response.Write "&nbsp;"
				End If

		end if
%>
						
						</TD>
					</TR>
	<%Next%>
					</TABLE>
				</DIV>
			</TD>
		</TR>
		</TABLE>
		</DIV>
	</FORM>
</BODY>
</HTML>

<%
End Sub
%>

<%
Sub asEditHTMLSIIRE()
'************************************************************************
'*  関数名　　: Sub asEditHTMLSIIRE() 
'*  機能概要　: 検索データ表示HTML文作成(仕入先用)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*            : 2009/05/08 Rev 9.5.8 商品数を項目に追加 by 鈴木
'*			  : 2011/05/24 Rev 11.5.24 請求金額の枠が表示されないバグ対応 by 高木
'*            : Rev 15.3.16  2件目以降の出力時かつ請求書番号無しの場合、請求金額に1件前の請求金額が表示される不具合を修正 by 田坂
'*            : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xIdx
	Dim xMoney
	Dim xSeikyusyo
	Dim xColor
	Dim xChecked
	Dim xwebChecked

%>
					<TR height="20px" valign="bottom">
						<TD NOWRAP align="left" width="100%" colspan="4">
							<TABLE style="margin-right:20px; table-layout:fixed; WIDTH:1383px;" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>overflow:auto;overflow-x:hidden;z-index:1; top:0px; left:0px;" >
							<TR height="20px" bgcolor="<% = GD_TABLE_TITLE %>">
								<TD NOWRAP WIDTH="40px" align="center">
									<FONT color="white">発行</FONT></TD>
								<TD NOWRAP WIDTH="40px" align="center">
									<FONT color="white">処理</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">請求書番号</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">仕入先ｺｰﾄﾞ</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">仕入先名称</FONT></TD>
								<TD NOWRAP WIDTH="70px" align="center">
									<FONT color="white">企業ｺｰﾄﾞ</FONT></TD>
								<TD NOWRAP WIDTH="165px" align="center">
									<FONT color="white">取引企業略称</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">買掛締</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">前月再集計</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">検品済金額</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">未検品金額</FONT></TD>
								<TD NOWRAP WIDTH="70px" align="center">
									<FONT color="white">売掛差額</FONT></TD>
								<TD NOWRAP WIDTH="70px" align="center">
									<FONT color="white">合計金額</FONT></TD>
								<TD NOWRAP WIDTH="70px" align="center">
									<FONT color="white">商品数</FONT></TD>
								<TD NOWRAP WIDTH="85px" align="center">
									<FONT color="white">請求金額</FONT></TD>
								<TD NOWRAP WIDTH="95px" align="center">
									<FONT color="white">WEB発行確定</FONT></TD>
							</TR>
							</TABLE>
						</TD>
					</TR>
					</TABLE>
				</DIV>
			</TD>
		</TR>
		<TR>
			<TD>
				<DIV id="Layer_Bottom" style="position:relative; width:100%; height:100%;">
					<TABLE style="margin-right:20px; table-layout:fixed; WIDTH:1310px;" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
                    <colgroup>
                    <col style="width:44px;">
                    <col style="width:44px;">
                    <col style="width:89px;">
                    <col style="width:89px;">
                    <col style="width:89px;">
                    <col style="width:74px;">
                    <col style="width:169px;">
                    <col style="width:89px;">
                    <col style="width:89px;">
                    <col style="width:89px;">
                    <col style="width:89px;">
                    <col style="width:74px;">
                    <col style="width:74px;">
                    <col style="width:74px;">
                    <col style="width:89px;">
                    <col style="width:99px;">
                    </colgroup>
<%
	'取得データごとに表示
	Dim xintFlgKaikakejike
	For xIdx=0 To Ubound(apListDat,2)
		If apListDat(14,xIdx) <> "" And Not IsNull(apListDat(14,xIdx)) Then
			If apListDat(12,xIdx) > apMonth  Then
				
				xMoney     = FormatNumber(apListDat(9,xIdx),0,-1,0,-1)
				xSeikyusyo = cfSetSpace(apListDat(14,xIdx))
				
			Else
			
				If CInt(apListDat(19,xIdx)) = 0 Then
					xMoney     = "<a href='Javascript:ajPopWin(" & apListDat(14,xIdx) & "," & """" & apWkTime & """" & "," & """" & "GDF020" & """" & ")'>" & FormatNumber(apListDat(9,xIdx),0,-1,0,-1) & "</a>"
					xSeikyusyo = "<a href='Javascript:ajPopWin(" & apListDat(14,xIdx) & "," & """" & apWkTime & """" & "," & """" & "GDF020" & """" & ")'>" & apListDat(14,xIdx) & "</a>"
					
				else
					xMoney     = FormatNumber(apListDat(9,xIdx),0,-1,0,-1)
					xSeikyusyo = cfSetSpace(apListDat(14,xIdx))
					xColor     = GD_TABLE_SUBFIELD
				end if
			
			
			End If
			xColor = GD_TABLE_FIELD
			
		Else

			xMoney     = cfSetSpace(apListDat(9,xIdx))
			xSeikyusyo = cfSetSpace(apListDat(14,xIdx))
			xColor     = GD_TABLE_SUBFIELD
		End If	
		If apListDat(11,xIdx)<>"1" Then
			xChecked=""
		Else
			xChecked="checked"
		End If	
		'***** web発行チェック切り替え
		If apListDat(18,xIdx)="2" Then
			xwebChecked=""
		Else
			xwebChecked="checked"
		End If
		
		If CCur(apListDat(2,xIdx))=0 Then
			'■仕入先単位情報
%>
					<TR height="40px" bgcolor="<% = xColor %>">
						<%'====発行====%>
						<TD NOWRAP WIDTH="40px" align="center">
<%
			If CInt(apListDat(13,xIdx))=1 Then
				Response.Write "済"
			ElseIf afZeroSeikyuCheck(CInt(apListDat(20,xIdx)), apListDat(21,xIdx)) Then
				'ゼロ円請求書かつゼロ円請求書発行停止年月以降の場合
				Response.Write "不可"
			Else
				Response.Write "&nbsp;"
			End If
%>
						</TD>
						<%'====処理====%>
						<TD NOWRAP WIDTH="40px" align="center">
<%
			If apListDat(12,xIdx)>apMonth Then	
				If CInt(apListDat(13,xIdx))=1 Then
					Response.Write "済"
				Else
					Response.Write "&nbsp;"
				End If
			Else
			If CInt(apListDat(19,xIdx))=1  Then  'WEB発行済の場合はチェックボックス無し
				Response.Write "&nbsp;"
			Else

%>
				<%If Trim(apListDat(14, xIdx)) <> "" Then%>
							<INPUT type="checkbox" name="chkSeikyu"
								value="<%=Right("00000000" & apListDat(0,xIdx), 8) & apListDat(14, xIdx)%>" <%=xChecked%>>
				<%Else%>
							<INPUT type="checkbox" name="chkSeikyu"
								value="<%=Right("00000000" & apListDat(0,xIdx), 8) & "0" %>" <%=xChecked%>>
				<%End If%>
<%
			end if
%>
			<%End If%>			
						</TD>
						<%'====請求書番号====%>
						<TD WIDTH="85px" align="right"><%=xSeikyusyo%></TD>
						<%'====仕入先ｺｰﾄﾞ====%>
						<TD WIDTH="85px" align="right"><%=apListDat(0,xIdx)%>
							<INPUT type="hidden" name="hidKigyo" value="<%=apListDat(0,xIdx)%>">
			<%If Trim(CStr(apListDat(14, xIdx))) <> "" Then%>
							<INPUT type="hidden" name="hidSeikyu" value="<%=apListDat(14, xIdx)%>"></TD>
			<%Else%>
							<INPUT type="hidden" name="hidSeikyu" value="0"></TD>
			<%End If%>
						<%'====仕入先名称====%>
						<TD WIDTH="420px" align="left" colspan="4"><%=apListDat(1,xIdx)%></TD>
						<%'====前月再集計====%>
						<TD WIDTH="85px" align="center">&nbsp;</TD>
						<%'====検品済金額====%>
						<TD WIDTH="85px" align="right"><%=FormatNumber(apListDat(5,xIdx),0,-1,0,-1)%></TD>
						<%'====未検品金額====%>
						<TD WIDTH="85px" align="right"><%=FormatNumber(apListDat(6,xIdx),0,-1,0,-1)%></TD>
						<%'====売掛差額====%>
						<TD WIDTH="70px" align="right"><%=FormatNumber(apListDat(8,xIdx),0,-1,0,-1)%></TD>
						<%'====合計金額====%>
						<TD WIDTH="70px" align="right"><%=FormatNumber(apListDat(7,xIdx),0,-1,0,-1)%></TD>
						<%'====商品数====%>
						<TD WIDTH="70px" align="right"><%=FormatNumber(apListDat(15,xIdx),0,-1,0,-1)%></TD>
						<%'====請求金額====%>
			<%if xMoney <> "" then
			  else
				xMoney = "&nbsp;"
			  end if%>	
						<TD WIDTH="85px" align="right"><%=xMoney%></TD>
						<%'====WEB発行確定====%>
						<TD WIDTH="95px" align="center">

<%
		If apListDat(14,xIdx) <> "" And Not IsNull(apListDat(14,xIdx)) Then

			If CInt(apListDat(19,xIdx))=1 or CInt(apListDat(18,xIdx))=0 Then	
				If CInt(apListDat(19,xIdx))=1 Then
					Response.Write "済"
				Else
					Response.Write "&nbsp;"
				End If
			ElseIf afZeroSeikyuCheck(CInt(apListDat(20,xIdx)), apListDat(21,xIdx)) Then
				'ゼロ円請求書かつゼロ円請求書発行停止年月以降の場合
				Response.Write "&nbsp;"
			Else
%>
							<INPUT type="checkbox" name="chkwebhakou" id="chkwebhakou"
								value="<%=Right("00000000" & apListDat(0,xIdx), 8) & apListDat(14, xIdx)%>" <%=xwebChecked%>>
							
							
<%
			end if
		
		Else
					If CInt(apListDat(19,xIdx))=1 Then
						Response.Write "済"
					Else
						Response.Write "&nbsp;"
					End If		
		end if
%>


					</TR>
<%		
		Else
			'■企業単位情報
			If xIdx=0 Then
				xChecked=apListDat(1,xIdx)
			Else
				xChecked="&nbsp;"
			End if	%>
					<TR height="23px" bgcolor="Lavender">
						<TD WIDTH="355px" align="center" colspan="5"><%=xChecked%></TD>
						<%'====企業ｺｰﾄﾞ====%>
						<TD WIDTH="70px" align="right"><%=apListDat(2,xIdx)%></TD>
						<%'====取引先企業略称====%>
						<TD WIDTH="165px" align="left"><%=apListDat(3,xIdx)%></TD>
						<%'====買掛締====%>
						<TD WIDTH="85px" align="center"><%=apListDat(4,xIdx)%></TD>
						<%'====前月再集計====%>
						<TD WIDTH="85px" align="center">
						<%If CInt(apListDat(17,xIdx)) = 0 Then%>
							<%'再集計ﾌﾗｸﾞが"0"の場合、前月再集計は不可%>
							<INPUT type="checkbox" name="chkZengetsu" value="<%=apListDat(0,xIdx) & "|" & apListDat(2,xIdx) %>" disabled>
						<%Else%>
							<INPUT type="checkbox" name="chkZengetsu" value="<%=apListDat(0,xIdx) & "|" & apListDat(2,xIdx) %>" checked>
						<%End If%>
							<INPUT type="hidden" name="hidZengetsuKey" value="<%=apListDat(0,xIdx) & "|" & apListDat(2,xIdx) %>">
						</TD>
						<%'====検品済金額====%>
						<TD WIDTH="85px" align="right"><%=FormatNumber(apListDat(5,xIdx),0,-1,0,-1)%></TD>
						<%'====未検品金額====%>
						<TD WIDTH="85px" align="right"><%=FormatNumber(apListDat(6,xIdx),0,-1,0,-1)%></TD>
						<%'====売掛差額====%>
						<TD WIDTH="70px" align="right"><%=FormatNumber(apListDat(8,xIdx),0,-1,0,-1)%></TD>
						<%'====合計金額====%>
						<TD WIDTH="70px" align="right"><%=FormatNumber(apListDat(7,xIdx),0,-1,0,-1)%></TD>
						<TD WIDTH="70px" align="right">&nbsp;</TD>
						<TD WIDTH="85px" align="right">&nbsp;</TD>
						<TD WIDTH="95px" align="center">&nbsp;</TD>
					</TR>
		<%End if%>
	<%Next%>
                        </TABLE>
				</DIV>
			</TD>
		</TR>
		</TABLE>
		</DIV>
	</FORM>
</BODY>
</HTML>

<%
End Sub
%>

<%
Sub asEditHTMLMAKER()
'************************************************************************
'*  関数名　　: Sub asEditHTMLMAKER() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成(メーカー用)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/08 Ver 001 版数を001とする  by 鈴木 
'*           : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xIdx
	Dim xMoney
	Dim xColor
	Dim xChecked
	Dim xwebChecked
	Dim xSeikyusyo
%>
					<TR height="20px" valign="bottom">
						<TD NOWRAP align="left" width="100%" colspan="4">
							<TABLE WIDTH="920px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
							<TR height="20px" bgcolor="<% = GD_TABLE_TITLE %>">
								<TD NOWRAP WIDTH="5%" align="center">
									<FONT color="white">発行</FONT></TD>
								<TD NOWRAP WIDTH="7%" align="center">
									<FONT color="white">処理</FONT></TD>
								<!-- add-sta 2006/01/22 by Abe -->
								<TD NOWRAP WIDTH="9%" align="center">
									<FONT color="white">請求書番号</FONT></TD>
								<!-- add-end 2006/01/22 by Abe -->
								<TD NOWRAP WIDTH="12%" align="center">
									<FONT color="white">ﾒｰｶｰｺｰﾄﾞ</FONT></TD>
								<TD NOWRAP WIDTH="37%" align="center">
									<FONT color="white">ﾒｰｶｰ名称</FONT></TD>
								<TD NOWRAP WIDTH="7%" align="center">
									<FONT color="white">商品数</FONT></TD>
								<TD NOWRAP WIDTH="13%" align="center">
									<FONT color="white">請求予定額</FONT></TD>
								<TD NOWRAP WIDTH="10%" align="center">
									<FONT color="white">WEB発行確定</FONT></TD>
							</TR>
							</TABLE>
						</TD>
					</TR>
					</TABLE>
				</DIV>
			</TD>
		</TR>
		<TR>
			<TD>
				<DIV id="Layer_Bottom" style="position:relative; width:100%; height:100%; overflow:auto;overflow-x:hidden;z-index:1; top:0px; left:0px;">
					<TABLE style="margin-right:20px;" WIDTH="920px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
<%
	For xIdx=0 To Ubound(apListDat,2)
		If apListDat(3,xIdx)<>"" And apListDat(6, xIdx) <= apMonth  Then
			'請求額があり、今回締年月が検索年月以降の場合
			If  CInt(apListDat(10,xIdx))= 0 Then
				xMoney="<a href='Javascript:ajPopWin(" & apListDat(8,xIdx) & "," & """" & apWkTime & """" & "," & """" & "GDF020" & """" & ")'>" & FormatNumber(apListDat(3,xIdx),0,-1,0,-1) & "</a>"
				xSeikyusyo="<a href='Javascript:ajPopWin(" & apListDat(8,xIdx) & "," & """" & apWkTime & """" & "," & """" & "GDF020" & """" & ")'>" & apListDat(8, xIdx) & "</a>"
				xColor=GD_TABLE_FIELD
			else
				
				xMoney=FormatNumber(apListDat(3,xIdx),0,-1,0,-1)
				xSeikyusyo=cfSetSpace(apListDat(8,xIdx))
				xColor=GD_TABLE_FIELD
			end if
			
		Else
			xMoney=cfSetSpace(apListDat(3,xIdx))
			xSeikyusyo=cfSetSpace(apListDat(8,xIdx))
			xColor=GD_TABLE_SUBFIELD
		End If	
		If apListDat(5,xIdx)<>"1" Then
			xChecked=""
		Else
			xChecked="checked"
		End If
		'***** web発行チェック切り替え
		If apListDat(9,xIdx)="2" Then
			xwebChecked=""
		Else
			xwebChecked="checked"
		End If
%>
					<TR height="23px" bgcolor="<% = xColor %>">
						<%'====発行====%>
						<TD WIDTH="5%" align="center">
<%
		If CInt(apListDat(7,xIdx))=1 Then
			Response.Write "済"
		ElseIf afZeroSeikyuCheck(CInt(apListDat(11,xIdx)), apListDat(12,xIdx)) Then
			'ゼロ円請求書かつゼロ円請求書発行停止年月以降の場合
			Response.Write "不可"
		Else
			Response.Write "&nbsp;"
		End If
%>
						</TD>
						<%'====処理====%>
						<TD WIDTH="7%" align="center">
<%
		If apListDat(6,xIdx)>apMonth Then	
			If CInt(apListDat(7,xIdx))=1  Then
				Response.Write "済"
			Else
				Response.Write "&nbsp;"
			End If
		Else
			If CInt(apListDat(10,xIdx))=1  Then  'WEB発行済の場合はチェックボックス無し
				Response.Write "&nbsp;"
			Else

%>

							<INPUT type="checkbox" name="chkSeikyu"
								value="<%=Right("00000000" & apListDat(0,xIdx), 8) & apListDat(8,xIdx)%>" <%=xChecked%>>
								
<%
			end if
		End If
%>			
						</TD>
						<%'====請求書番号====%>
						<TD WIDTH="9%" align="right"><%=xSeikyusyo%></TD>
						<%'====ﾒｰｶｰｺｰﾄﾞ====%>
						<TD WIDTH="12%" align="right"><%=apListDat(0,xIdx)%>
							<INPUT type="hidden" name="hidKigyo" value="<%=apListDat(0,xIdx)%>">
		<%If CStr(apListDat(8, xIdx)) <> "" Then%>
							<INPUT type="hidden" name="hidSeikyu" value="<%=apListDat(8,xIdx)%>"></TD>
		<%Else%>
							<INPUT type="hidden" name="hidSeikyu" value="0"></TD>
		<%End If%>
						<%'====ﾒｰｶｰ名称====%>
						<TD WIDTH="37%" align="left"><%=apListDat(1,xIdx)%></TD>
						<%'====商品数====%>
						<TD WIDTH="7%" align="right"><%=apListDat(2,xIdx)%></TD>
						<%'====請求予定額====%>
						<TD WIDTH="13%" align="right"><%=xMoney%></TD>
						<%'====WEB発行確定====%>
						<TD WIDTH="10%" align="center">
<%
	If apListDat(3,xIdx)<>"" And apListDat(6, xIdx) <= apMonth  Then

		If CInt(apListDat(10,xIdx))=1 or CInt(apListDat(9,xIdx))=0 Then	
			If CInt(apListDat(10,xIdx))=1 Then
				Response.Write "済"
			Else
				Response.Write "&nbsp;"
			End If
		ElseIf afZeroSeikyuCheck(CInt(apListDat(11,xIdx)), apListDat(12,xIdx)) Then
			'ゼロ円請求書かつゼロ円請求書発行停止年月以降の場合
			Response.Write "&nbsp;"
		Else
%>
							<INPUT type="checkbox" name="chkwebhakou" id="chkwebhakou"
								value="<%=Right("00000000" & apListDat(0,xIdx), 8) & apListDat(8,xIdx)%>" <%=xwebChecked%>>
<%

		end if
	Else
			If CInt(apListDat(10,xIdx))=1 Then
				Response.Write "済"
			Else
				Response.Write "&nbsp;"
			End If
		
	end if
%>						</TD>
					</TR>
	<%Next%>
					</TABLE>
				</DIV>
			</TD>
		</TR>
		</TABLE>
		</DIV>
	</FORM>
</BODY>
</HTML>

<%
End Sub
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg
	DIM xhight

	Select Case pErr
	Case 1
		xMsg = "該当データがありません"
'☆☆☆　Satus表示　☆☆☆☆
		Call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	Case 2
		xMsg = "データが削除されています。再度、検索からやり直してください"
'☆☆☆　Satus表示　☆☆☆☆
		Call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	Case 7
		xMsg = "現在、他のユーザが請求締処理実行中です。終了までお待ちください<br>"
		xMsg = xMsg & "長時間終了しない場合は管理者にご連絡ください"
'☆☆☆　Satus表示　☆☆☆☆
		Call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	Case 8
		xMsg = "請求処理対象が選択されていません"
	Case 9
		xMsg = "請求処理が終了しました。調整金額等ある場合は修正してください"
	Case 10
		xMsg = "削除が完了しました"
	Case 11
		xMsg = "請求処理が正常に終了していないデータがあります<br>再度実行後も正常終了しない場合はシステム管理者にご連絡ください"
	Case 12
		xMsg = "WEB発行確定が完了しました"
	Case 13
		xMsg = "削除対象が選択されていません"
	Case 14
		xMsg = "WEB発行確定対象が選択されていません"
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	Case 999
		xMsg = "データベースの接続に失敗しました。管理者にご連絡ください"
	End Select

	if apStrMailSendErr = "" then
		xhight = "100%"
	else
		xhight = "30%"
	end if
%>
<BODY onload="ajCommandNo();">
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<TR align="center" height="<%=xhight%>">
		<TD NOWRAP align="center" colspan="2">
			<CENTER><FONT color="red"><STRONG><%=xMsg%></STRONG></FONT>
			</CENTER></TD>
  <%if apStrMailSendErr <> "" then%>
	</tr>
	<tr align="center" height="10%">
		<TD NOWRAP align="center" colspan="2">
			<CENTER><FONT color="red"><STRONG>以下の請求先へのメール送信に失敗しました</STRONG></FONT>
			</CENTER></TD>
	</tr>
	<TR height="*" valign="top">
		<TD width="25%"></TD>
		<TD align="left" >
			<div style="height:100%; width:100%; overflow-y:scroll;">
			<FONT color="red"><%=apStrMailSendErr%></FONT></TD>
  <%end if%>
	</TR>	
	</table>
</BODY>
</HTML>

<%
End Sub
%>

<%
function afZeroSeikyuCheck(vZeroSeikyuFlg, vZeroSeikyuZandaka)
'************************************************************************
'*  関数名　　: afZeroSeikyuCheck 
'*  機能概要　: ゼロ円請求書かつゼロ円請求書発行停止年月以降の請求書か判定を行う
'*  引数　　　: vZeroSeikyuFlg ゼロ円請求書ﾌﾗｸﾞ
'*  　　　　　: vZeroSeikyuZandaka VD_請求残照会_適格請求書.残高
'*  戻り値　　: True ゼロ円請求書かつゼロ円請求書発行停止年月以降の請求書
'*  　　　　　: False それ以外
'*  備考　　　:
'*  更新履歴　: Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************

	afZeroSeikyuCheck = False
	
	If vZeroSeikyuFlg = 1 And apZeroSeikyuSyoStopMonth <= apMonth Then
		If vZeroSeikyuZandaka <> "0" Then
			Exit Function
		End If
	    afZeroSeikyuCheck = True
	End if

End function
%>
