<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  ファイル名  : meisai.asp
'*  機能概要    : ???a?`?[?I???×?a?E?d?i?￢
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする      by ?a?J
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2001/04/26 Ver 003 ?d???E?X?U?d?C?A   ?@by ?a?J
'*              : 2006/06/01 Ver 004 一覧表示をWKを利用するように変更
'*              : 2007/05/14 Ver 7.5.14 FAX業者は出荷確定済み時も入出荷予定伝票から取得するように変更  by yamamura
'*              : 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応  by katahira
'*              : 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 業者情報の出力選択を追加 by 鈴木
'*              : 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'*              : 2011/09/14 Rev 11.9.14 仕入先ログイン時の金額非表示対応 by y.ikematsu
'*              : Rev 13.2.4 納品先名の追加（広島駅弁対応）、WITH (NOLOCK)追加 by 高木
'*              : Rev 21.10.22 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
'変数宣言
Dim apintPhase          'フェーズ(1:発行 2:再発行 3:プレビュー)
Dim agvalTblData()		'検索結果データ
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Const P_CON_KIGYOCD		= 0	'企業CD
Const P_CON_KIGYONM		= 1	'企業名
Const P_CON_DENPYONO	= 2	'伝票番号
Const P_CON_TENPOCD		= 3	'店舗CD
Const P_CON_TENPONM		= 4	'店舗名
Const P_CON_BUMONCD		= 5	'部門CD
Const P_CON_BUMONNM		= 6	'部門名称
Const P_CON_DENPYOSUM	= 7	'伝票合計金額
Const P_CON_URIAGEDATE	= 8	'売上日
Const P_CON_DENPYOKBN	= 9	'伝票区分
Const P_CON_FCFLG		= 10'FCｵｰﾅｰ企業優先ﾌﾗｸﾞ
Const P_CON_FCKIGYOCD	= 11'FCｵｰﾅｰ企業CD
Const P_CON_FCKIGYONM	= 12'FCｵｰﾅｰ企業名
Const P_CON_SELECTFLG	= 13'選択ﾌﾗｸﾞ
Const P_CON_SHIIRENM	= 14'仕入先名
' --- add sta Rev 11.9.14 ---
Const P_CON_TENPOTANKAKBN = 15 '店舗仕入単価設定区分
' --- add end Rev 11.9.14 ---
Const P_CON_NOHINSAKINM = 16 '納品先名

Dim apintGyoshaCd		'業者CD
Dim apintGyoshaEigyoCd	'営業所CD
Dim apintKigyoCd		'ログオン企業CD
Dim apstrShukkabiF		'出荷日FROM
Dim apstrShukkabiT		'出荷日TO
Dim apintSelKigyoCd		'選択企業CD
Dim apintSelTenpoCd		'選択店舗CD
Dim apintSelKamokuCd	'選択科目CD
Dim apintSelShiireCd	'選択仕入先CD

Dim apstrOutputflg		'出力ﾌﾗｸﾞ
Dim apintHikaeInfo		'出力情報(控)
Dim apintShutsuryokuKbn	'出力区分
Dim apstrHacchuKbn()	'発注区分配列

Dim apstrSessionID		'ｾｯｼｮﾝID
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apintKidouFlg		'起動元ﾌﾗｸﾞ(0:仕入先起動 , 9:企業起動)

Dim apintNohinUseFlg	'-- 納品先使用ﾌﾗｸﾞ（0:使用しない、1:使用する）

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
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

//出力用aspをオープンする
function asOpenRpt(){
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	document.frmMeisai.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	document.frmMeisai.target = "RptFrame";
	frmMeisai.submit();
}

function afPreview()
{
	document.frmMeisai.hidPhase.value = 3;
	document.frmMeisai.action='meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	document.frmMeisai.target = "fraMeisai";
	frmMeisai.submit();
}

function ajButtonOn(){
	parent.fraCommand.imgHakko.disabled=false;
	parent.fraCommand.imgHakko.src="images/hakko.gif";
	parent.fraCommand.imgSaihakko.disabled=false;
	parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
}

function afSetCnt(){
	var apintCnt
	apintCnt = 0

	if (frmMeisai.chkSentaku.length == null) {
		if (frmMeisai.chkSentaku.checked == true) {
			apintCnt=1;
		}
	}else{
		for (var i = 0;i<frmMeisai.chkSentaku.length;i++){
			if (frmMeisai.chkSentaku[i].checked == true){
				apintCnt = apintCnt + 1
			}
		}		
	}
		
	if (apintCnt==0){
		alert("出力明細を選択してください")
		return false;
	}else{
		parent.fraCommand.document.imgHakko.disabled=true;
		parent.fraCommand.document.imgHakko.src="images/hakko_disable.gif";
		parent.fraCommand.document.imgSaihakko.disabled=true;
		parent.fraCommand.document.imgSaihakko.src="images/saihakko_disable.gif";
		frmMeisai.btnUp[2].disabled=true;
		return true;
	}
}		
	
//-->
</script>
</head>

<%
	Call csGetCookie

	'メイン
	call asMain
	
    'データベース接続解除
	call cfCloseDatabase

'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆

Sub asMain()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応  by 片平
'*		　　  : Rev 13.2.4 WITH (NOLOCK)追加 by 高木
'************************************************************************
Dim xSql
Dim xCnt
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if Not(cfConnectDatabase) then 
		agintError=99
		Call csOutputLogTxt(Err.Number, "Main(meisai.asp):" & "ﾃﾞｰﾀﾍﾞｰｽ接続失敗" ,"Error", SESSION("PROCID"))
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit sub
	end if

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆


	'値の設定
	apintKidouFlg = Cint(Right(Trim(SESSION("PROCID")),1))'起動元ﾌﾗｸﾞ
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

	apintPhase          = Request("hidPhase")				    'フェーズ(1:発行 2:再発行 3:プレビュー)
	apstrShukkabiF      = cfFormatDate(Request("TaishoFrom_Year"),Request("TaishoFrom_Month"),Request("TaishoFrom_Day"))	'出荷日FROM
	apstrShukkabiT      = cfFormatDate(Request("TaishoTo_Year"),Request("TaishoTo_Month"),Request("TaishoTo_Day"))		'出荷日TO
	apintSelKigyoCd     = Request("selKigyo")					'企業コード
	apstrOutputflg      = Request("hidOutput")					'出力ﾌﾗｸﾞ
	apintHikaeInfo      = Request("hidHikaeInfo")				'出力情報(控)
	apintShutsuryokuKbn = Request("selKbn")						'出力区分
	apintSelTenpoCd     = Request("selTenpo")					'店舗CD
	apintSelKamokuCd    = Request("selKamoku")					'科目CD
	apintSelShiireCd    = Request("selShiire")					'仕入先CD
	If CStr(Request("hidSessionId")) = "" Then
		apstrSessionID = Session.SessionID
	Else
		apstrSessionID = Request("hidSessionId")
	End If
	'システム日付取得(yyyy/mm/dd hh:mm:dd)
	If CStr(Request("hidSysTime")) = "" Then
		apstrSysDate = cfSetDatetime()
	Else
		apstrSysDate = Request("hidSysTime")
	End If


	'------------------------------------
	'----- 仕入先発注区分取得 -----------
	'------------------------------------
	If Cint(apintGyoshaEigyoCd)=0 Then
		xSql = "SELECT 仕入先CD,発注区分 FROM M_仕入先 WITH (NOLOCK) WHERE 仕入先CD IN (" & apintGyoshaCd & ")"
	Else
		xSql = "SELECT 仕入先CD,発注区分 FROM M_仕入先営業所 WITH (NOLOCK) WHERE 仕入先CD = " & apintGyoshaCd & " AND 営業所CD = " & apintGyoshaEigyoCd
	End If
	
	If (cfMkArraySearchData(xSql,xCnt,apstrHacchuKbn,false)<>SQL_SUCCESS) Then
		Call csOutputLogTxt(Err.Number, "Main(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		Exit Sub
	End If
			
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	Select Case CStr(apintPhase)
		Case "2" '再発行
			Call afInsertData
			Call afGetData
		Case "3" 'プレビュー
			Call afUpdateData
			Call afGetData
	End Select
	
End Sub
%>

<%
Sub afInsertData()
'************************************************************************
'*  関数名　　: sub afInsertData()
'*  版数　　　: 001
'*  機能概要　: 売上伝票よりワークデータ作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/03/20 Ver 10.3.20 新規作成 by M.Iiduka
'*  　　　　　: 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'************************************************************************
Dim xSql
Dim xIdx

	On error Resume next
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'ワーク削除
	xSql = "DELETE FROM SVJ_売上伝票"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afInsertData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		Exit Sub
	End If

	'ワーク作成
	For xIdx = 0 To Ubound(apstrHacchuKbn,2)
		'SQL作成
		If Not(afWorkInsertSql(apstrOutputflg,apintShutsuryokuKbn,apstrHacchuKbn(1,xIdx),2,apintKidouFlg,apstrHacchuKbn(0,xIdx),xSql)) Then 
			Call csOutputLogTxt(Err.Number, "afInsertData(meisai.asp)内afWorkInsertSql:SQL分作成失敗 " & Err.Description, "Error", SESSION("PROCID"))
			Call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			Exit Sub
		End If
		'SQL実行
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(Err.Number, "afInsertData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			Exit Sub
		End If
	Next

End Sub
%>
<%
sub afUpdateData()
'************************************************************************
'*  関数名　　: sub afUpdateData()
'*  版数　　　: 001
'*  機能概要　: 選択ﾌﾗｸﾞの更新（選択された伝票のﾌﾗｸﾞ=1）
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/03/20 Ver 10.3.20 新規作成 by M.Iiduka
'************************************************************************
Dim xSql
Dim agArrayDenpyo
Dim xRow

	On error Resume next
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	agArrayDenpyo = Split(Request("chkSentaku"),",") '選択伝票番号

	xSql = "UPDATE SVJ_売上伝票 SET 選択ﾌﾗｸﾞ=0"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afUpdateData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit sub
	end if
	
	xSql = "UPDATE SVJ_売上伝票 SET 選択ﾌﾗｸﾞ=1"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	For xRow = 0 To CInt(ubound(agArrayDenpyo,1))
		'最初
		if xRow = 0 then
			xSql = xSql & " AND ("
		else
			xSql = xSql & " OR"
		end if
		
		'選択伝票を特定
		xSql = xSql & " (企業CD = " & Left(Trim(agArrayDenpyo(xRow)),8)
		xSql = xSql & "   AND 伝票番号 = " & Right(Trim(agArrayDenpyo(xRow)),8) & ")"			
		
		'最後
		if xRow = CInt(ubound(agArrayDenpyo,1)) then
			xSql = xSql & ")"
		end if
	Next
	
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afUpdateData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit sub
	end if

end sub
%>
<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*			  : 2001/04/12 Ver 002 仕入先営業所の追加 By 山村
'*			  : 2001/04/26 Ver 003 店舗CDの追加		By 大谷
'*  　　　　　: 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応  by 片平
'*  　　　　　: 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*            : 2011/09/14 Rev 11.9.14 仕入先ログイン時の金額非表示対応 by y.ikematsu
'*		　　  : Rev 13.2.4 納品先名の追加（広島駅弁対応）、WITH (NOLOCK)追加 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

	On error Resume next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'■納品先使用ﾌﾗｸﾞから納品先名の表示を制御（取得データが存在する場合、納品先名を表示する）
	xSql = ""
	xSql = xSql & " SELECT 納品先使用フラグ FROM M_発注基本 WITH (NOLOCK)"
	xSql = xSql & " WHERE 企業CD IN ( "
	xSql = xSql & "			SELECT 企業CD FROM SVJ_売上伝票 WITH (NOLOCK) "
	xSql = xSql & "			WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "			AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql & "			GROUP BY 企業CD ) "
	xSql = xSql & " AND 納品先使用フラグ = 1 "
	xSql = xSql & " GROUP BY 納品先使用フラグ "
	
	SELECT CASE cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
	case SQL_SUCCESS
		'-- 納品先名表示
		apintNohinUseFlg = 1
	case else	'-- データなし
		'-- 納品先名非表示
		apintNohinUseFlg = 0
	end select


	'■表示データ取得
	xSql = " SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",企業名"
	xSql = xSql & ",伝票番号"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",伝票合計金額"
	xSql = xSql & ",売上日"
	xSql = xSql & ",伝票区分"
	xSql = xSql & ",FCｵｰﾅｰ企業優先ﾌﾗｸﾞ"
	xSql = xSql & ",FCｵｰﾅｰ企業CD"
	xSql = xSql & ",FCｵｰﾅｰ企業名"
	xSql = xSql & ",選択ﾌﾗｸﾞ"
	xSql = xSql & ",仕入先名"
' --- add sta Rev 11.9.14 ---
	xSql = xSql & ",ISNULL(店舗仕入単価設定区分, 0)"
' --- add end Rev 11.9.14 ---
	xSql = xSql & ",納品先名称"

	xSql = xSql & " FROM SVJ_売上伝票 WITH (NOLOCK)"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",企業名"
	xSql = xSql & ",伝票番号"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",伝票合計金額"
	xSql = xSql & ",売上日"
	xSql = xSql & ",伝票区分"
	xSql = xSql & ",FCｵｰﾅｰ企業優先ﾌﾗｸﾞ"
	xSql = xSql & ",FCｵｰﾅｰ企業CD"
	xSql = xSql & ",FCｵｰﾅｰ企業名"
	xSql = xSql & ",選択ﾌﾗｸﾞ"
	xSql = xSql & ",仕入先名"
' --- add sta Rev 11.9.14 ---
	xSql = xSql & ",店舗仕入単価設定区分"
' --- add end Rev 11.9.14 ---
	xSql = xSql & ",納品先名称"

	xSql = xSql & " ORDER BY 企業CD,伝票番号"
	
	'検索データの取得
	'cfMkArraySearchData(SQL文、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkArraySearchData(xSQL,agintRcdCnt,agvalTblData,false)

	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML("検索データがありません","")
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
	'HTML文作成
	case else
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

		call asEditHTML
	end select

end sub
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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*			  : 2001/04/09 Ver 002 画面レイアウト変更　by 山村
'*  　　　　　: 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*            : 2011/09/14 Rev 11.9.14 仕入先ログイン時の金額非表示対応 by y.ikematsu
'************************************************************************
Dim apintI
Dim apintCnt
Dim xChecked
Dim xTblWidth

'HTML作成
%>
<body onload="if(<%=CStr(apintPhase)%>=='3'){asOpenRpt();}else{ajButtonOn();}" onUnload="asWindowChk();">

	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
	
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="2" CELLPADDING="2" width="200">
	<tr height="25px">
		<td>
			<input type="button" value="全選択" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);">
		</td>
		<td>
			<input type="button" value="選択解除" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);">
		</td>
		<td>
			<input type="button" value="プレビュー" name="btnUp" style="WIDTH: 75px" width="75" onclick="if(afSetCnt()){afPreview();}">
		</td>
		<input type="hidden" name="hidPhase"			value="0">
		<input type="hidden" name="hidSessionId"		value="<%=apstrSessionID%>">
		<input type="hidden" name="hidSysTime"			value="<%=apstrSysDate%>">
		<input type="hidden" name="hidHakkoKbn"			value="1">
		<input type="hidden" name="hidShukkabiF"		value="<%=apstrShukkabiF%>">
		<input type="hidden" name="hidShukkabiT"		value="<%=apstrShukkabiT%>">
		<input type="hidden" name="hidShutsuryokuKbn"	value="<%=apintShutsuryokuKbn%>">
		<input type="hidden" name="hidGyoshaEigyoCd"	value="<%=apintGyoshaEigyoCd %>">
		<input type="hidden" name="selKigyo"			value="<%=apintSelKigyoCd %>">
		<input type="hidden" name="chkOutput"			value="<%=apstrOutputflg %>">
		<input type="hidden" name="hidHikaeInfo"		value="<%=apintHikaeInfo %>">
		<input type="hidden" name="selTenpo"			value="<%=apintSelTenpoCd %>">
		<input type="hidden" name="selKamoku"			value="<%=apintSelKamokuCd%>">
		<input type="hidden" name="hidSelShiireCd"		value="<%=Request("hidSelShiireCd")%>">
	</tr>
	</table>
	<%
	if apintNohinUseFlg = 1 then
		xTblWidth = "900px"
	else
		xTblWidth = "755px"
	end if
	%>
	<!--見出し・明細部-->
	<table WIDTH="<%= xTblWidth %>" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = REFER_TABLE_TITLE %>">
		<td width="35px" height="14px" align="center">
			<font color="white">出力</font>
		</td>
		<td width="60px" height="14px" align="center">
			<font color="white">伝票№</font>
		</td>
		<td width="35px" height="14px" align="center">
			<font color="white">区分</font>
		</td>
		<td width="45px" height="14px" align="center">
			<font color="white">売上日</font>
		</td>
<%	If apintKidouFlg = 0 Then%>
		<td width="175px" height="14px" align="center">
			<font color="white">企業名</font>
		</td>
<%		If Cstr(agvalTblData(P_CON_FCFLG,apintI)) = "1" Then%>
		<td width="175px" height="14px" align="center">
			<font color="white">FCｵｰﾅｰ企業名</font>
		</td>
<%		End If%>
<%	End If%>				
		<td width="175px" height="14px" align="center">
			<font color="white">店舗名</font>
		</td>
		<td width="165px" height="14px" align="center">
			<font color="white">部門名</font>
		</td>
<%	If apintKidouFlg = 9 Then%>
		<td width="165px" height="14px" align="center">
			<font color="white">仕入先名</font>
		</td>
<%	End If%>
<%	If apintNohinUseFlg = 1 Then%>
		<td width="165px" height="14px" align="center">
			<font color="white">納品先名</font>
		</td>
<%	End If%>
		<td width="70px" height="14px" align="center">
			<font color="white">出荷金額</font>
		</td>
	</tr>
<%
apintI = 0
Do until apintI > ubound(agvalTblData,2)
	select case cstr(agvalTblData(P_CON_DENPYOKBN,apintI))
	case "1"
		agvalTblData(P_CON_DENPYOKBN,apintI)="返品"
	case else
		agvalTblData(P_CON_DENPYOKBN,apintI)="　"
	end select

	if cstr(agvalTblData(P_CON_SELECTFLG,apintI)) = 1 then
		xChecked = "checked"
	else
		xChecked = ""
	end if
%>
	<tr height="10px" bgcolor="<% = REFER_TABLE_FIELD %>">
		<!--出力-->
		<td width="35px" align="center">
			<input name="chkSentaku" type="checkbox"
			value="<% = Right("00000000" & agvalTblData(P_CON_KIGYOCD,apintI),8) & Right("00000000" & agvalTblData(P_CON_DENPYONO,apintI),8) %>" <%=xChecked%>>
		</td>
		<!--伝票№-->
		<td width="60px" align="right"><%= agvalTblData(P_CON_DENPYONO,apintI) %></td>
		<!--伝票区分-->
		<td width="35px" align="center"><%= agvalTblData(P_CON_DENPYOKBN,apintI) %>
		<!--売上日-->
		<td width="40px" align="center"><%= Right(agvalTblData(P_CON_URIAGEDATE,apintI),5) %></td>
<%	If apintKidouFlg = 0 Then%>
		<!--企業名-->
		<td width="175px"><%= cfSetSpace(agvalTblData(P_CON_KIGYONM,apintI)) %></td>
<%		If agvalTblData(P_CON_FCFLG,apintI) = "1" Then%>
		<!--FCｵｰﾅｰ企業名-->
		<td width="175px"><%= cfSetSpace(agvalTblData(P_CON_FCKIGYONM,apintI)) %></td>
<%		End If%>
<%	End If%>			
		<!--店舗名-->
		<td width="175px"><%= cfSetSpace(agvalTblData(P_CON_TENPONM,apintI)) %></td>
		<!--部門名-->
		<td width="165px"><%= cfSetSpace(agvalTblData(P_CON_BUMONNM,apintI)) %></td>
<%	If apintKidouFlg = 9 Then%>
		<!--仕入先名-->
		<td width="165px"><%= cfSetSpace(agvalTblData(P_CON_SHIIRENM,apintI)) %></td>
<%	End If%>
<%	If apintNohinUseFlg = 1 Then%>
		<!--納品先名-->
		<td width="165px"><%= cfSetSpace(agvalTblData(P_CON_NOHINSAKINM,apintI)) %></td>
<%	End If%>
		<!--出荷金額-->
<%		' --- upd sta Rev 11.9.14 ---
		'仕入先ログインかつ店舗仕入単価設定区分が業者閲覧不可時、出荷金額を非表示とする
		If apintKidouFlg = 0 and CStr(agvalTblData(P_CON_TENPOTANKAKBN,apintI)) = "1" Then %>
		    <td width="70px" align="right">&nbsp;</td>
<%		Else %>
			<td width="70px" align="right"><%= formatnumber(agvalTblData(P_CON_DENPYOSUM,apintI),0) %></td>
<%      End If			 
        ' --- upd end Rev 11.9.14 --- %>
	</tr>
<%
	apintI = apintI + 1
Loop
%>
	</table>
		
	</form>
	</center>
</body>
</html>

<%
	call csChkChgVal("frmMeisai.chkSentaku")

end sub
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/23 Ver 001 版数を001とする  by 大谷
'************************************************************************

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

'HTML作成
%>
<body onload="ajButtonOn();">
<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><strong><%=apstrMsg1%><br><%=apstrMsg2%></strong></font>
		</td>
	</tr>
	</table>
</center>
</body>
</html>
<%
end sub
%>
