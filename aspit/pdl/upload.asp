<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload.asp
'*  機能概要    : 新規投稿処理
'*  備考        : 
'*  更新履歴    : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>アップロード</title>
</head>

<%
Dim agstrSessionID          'セッションID
Dim agStrCreateDate         'システム日付
Dim agstrSessionIDBefore    'セッションID(複写時用)
Dim agStrCreateDateBefore   'システム日付(複写時用)
Dim agstrPhase              'フェーズ
Dim agstrYear               'システム日付(年)
Dim agstrMonth              'システム日付(月)
Dim agstrDay                'システム日付(日)
Dim agstrSysDate2           'システム日付2
Dim agstrYear2              'システム日付(年)2
Dim agstrMonth2             'システム日付(月)2
Dim agstrDay2               'システム日付(日)2

Dim agstrFileKbn()		    'ﾌｧｲﾙ区分配列
Dim agintFileKbnCnt		    'ﾌｧｲﾙ区分数
Dim agstrDownload()		    'ダウンロード配列
Dim agintDownloadCnt		'ダウンロード数
Dim agstrToukousaki()	    '投稿先件数配列
Dim agintToukousakiCnt		'投稿先件数配列数

Dim agstrToukou             'お知らせへの投稿
Dim aglngFileCnt            '添付ファイル数
Dim agstrFileKbnBefore      'ﾌｧｲﾙ区分(変更前)

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(upload.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		call asErrorHTML(99)
		exit sub
	end if

	'セッションID
	agstrSessionID = session.SessionID
	'システム日付
	agStrCreateDate = cfSetDatetime()
	'フェーズ
	agstrPhase = Request("hidPhase")

	agstrYear = left(Left(cfSetDatetime(),10),4)
	agstrMonth = mid(Left(cfSetDatetime(),10),6,2)
	agstrDay = right(Left(cfSetDatetime(),10),2)
	
	'システム日付 + 1ヶ月 - 1日
	agstrSysDate2 = Dateadd("d",-1,(Dateadd("m",1,Left(cfSetDatetime(),10))))
	agstrYear2 = left(agstrSysDate2,4)
	agstrMonth2 = mid(agstrSysDate2,6,2)
	agstrDay2 = right(agstrSysDate2,2)

	select case CStr(agstrPhase)
	case "1" '修正
		'WKポータル投稿先の登録
		if not afInsToukousakiWk() then exit sub
		'WM_ファイルアップロードの登録
		if not afInsFileUploadWk() then exit sub
		'ダウンロードマスタ情報取得
		if not afGetDownloadData() then exit sub
	case "4","5" '確認からの戻り
		'セッションID
		agstrSessionID = Request("hidSessionId")
		'システム日付
		agStrCreateDate = Request("hidCreateDate")

		redim agstrDownload(9,0)
		agstrYear = Request("hidKeisaiKikanYFrom")        '掲載開始日
		agstrMonth = Request("hidKeisaiKikanMFrom")
		agstrDay = Request("hidKeisaiKikanDFrom")
		agstrYear2 = Request("hidKeisaiKikanYTo")         '掲載終了日
		agstrMonth2 = Request("hidKeisaiKikanMTo")
		agstrDay2 = Request("hidKeisaiKikanDTo")
		agstrDownload(0,0) = Request("selFileKbn")        'ファイル区分
		agstrDownload(1,0) = Request("hidHyouzijun")      '表示順
		agstrDownload(2,0) = Request("hidKoumokuNm")      '項目名
		agstrDownload(5,0) = Request("selToukoutaishou")  '投稿対象
		agstrDownload(6,0) = Request("hidGaiyou")         '概要
		agstrDownload(7,0) = Request("hidKousinrireki")   '更新履歴
		agstrDownload(8,0) = Request("hidToukou")         'ASPITお知らせ投稿フラグ
		agstrDownload(9,0) = Request("hidFileKbnNm")      'ファイル区分名
		
		'お知らせ投稿ﾌﾗｸﾞ
		agstrToukou = Request("hidToukou") '表示用
		
		'ファイル区分(変更前保持用)
		agstrFileKbnBefore = Request("hidBeforeFileKbn")
		
		if CStr(agstrPhase) = 5 then
			agstrPhase = 1 '更新モード
		else
			agstrPhase = 0 '登録モード
		end if
	case "6" '複写
		'セッションID
		agstrSessionIDBefore = Request("hidSessionId")
		'システム日付
		agStrCreateDateBefore = Request("hidCreateDate")
		
		redim agstrDownload(9,0)
		agstrYear = Request("selKeisaiKikanYFrom")        '掲載開始日
		agstrMonth = Request("selKeisaiKikanMFrom")
		agstrDay = Request("selKeisaiKikanDFrom")
		agstrYear2 = Request("selKeisaiKikanYTo")         '掲載終了日
		agstrMonth2 = Request("selKeisaiKikanMTo")
		agstrDay2 = Request("selKeisaiKikanDTo")
		agstrDownload(0,0) = Request("selFileKbn")        'ファイル区分
		agstrDownload(1,0) = Request("txtHyouzijun")      '表示順
		agstrDownload(2,0) = Request("txtKoumokuNm")      '項目名
		agstrDownload(5,0) = Request("selToukoutaishou")  '投稿対象
		agstrDownload(6,0) = Request("txtGaiyou")         '概要
		agstrDownload(7,0) = Request("txtKousinrireki")   '更新履歴
		agstrDownload(8,0) = Request("hidToukou")         'ASPITお知らせ投稿フラグ
		agstrDownload(9,0) = Request("hidFileKbnNm")      'ファイル区分名
		
		'お知らせ投稿ﾌﾗｸﾞ
		agstrToukou = Request("hidToukou") '表示用
		
		'ファイル区分(変更前保持用)
		agstrFileKbnBefore = Request("selFileKbn")
		
		'WKポータル投稿先の登録
		if not afInsToukousakiWk2() then exit sub
	case else
		redim agstrDownload(9,0)
		agstrDownload(0,0) = 0                            'ファイル区分
		agstrDownload(1,0) = ""                           '表示順
		agstrDownload(2,0) = ""                           '項目名
		agstrDownload(3,0) = ""                           '掲載開始日
		agstrDownload(4,0) = ""                           '掲載終了日
		agstrDownload(5,0) = 0                            '投稿対象
		agstrDownload(6,0) = ""                           '概要
		agstrDownload(7,0) = ""                           '更新履歴
		agstrDownload(8,0) = 0                            'ASPITお知らせ投稿フラグ
		agstrDownload(9,0) = ""                           'ファイル区分名
		
		agstrToukou = 0
		agstrFileKbnBefore = 0
	end select
	
	'ファイル区分マスタ情報取得
	if not afGetFileKbnData() then exit sub

	'投稿先件数取得
	if not afGetToukousakiKensu() then exit sub
	
	'登録画面表示
	call asHTML()

End Sub
%>
<%
Function afInsToukousakiWk()
'************************************************************************
'*  関数名　　: Function afInsToukousakiWk() 
'*  版数　　　: 001
'*  機能概要　: WKポータル投稿先の登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next

	afInsToukousakiWk = false
	
	objConn.BeginTrans	'トランザクション開始
	
	xSql = "INSERT INTO WM_ポータル投稿先 ("
	xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
	xSql = xSql & "SELECT '" & agStrSessionId & "','" & agStrCreateDate & "',1 "
	xSql = xSql & ",M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.利用区分,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分"
	xSql = xSql & ",M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.店舗CD,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾒﾆｭｰ番号,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾕｰｻﾞID "
	xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞ INNER JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 "
	xSql = xSql & "ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号=M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
	xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号='" & Request("hidToukouNo") & "' "
	
	objConn.EXECUTE xSql

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsToukousakiWk(upload.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
       objConn.RollbackTrans 'ロールバック
		exit function
	end if

	objConn.CommitTrans 'コミット
	
	afInsToukousakiWk = true

End Function
%>
<%
Function afInsToukousakiWk2()
'************************************************************************
'*  関数名　　: Function afInsToukousakiWk2() 
'*  版数　　　: 001
'*  機能概要　: WKポータル投稿先の登録(複写時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/10/05 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next

	afInsToukousakiWk2 = false
	
	objConn.BeginTrans	'トランザクション開始
	
	xSql = "INSERT INTO WM_ポータル投稿先 ("
	xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
	xSql = xSql & "SELECT '" & agStrSessionId & "','" & agStrCreateDate & "',1 "
	xSql = xSql & ",投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID "
	xSql = xSql & "FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID = '" & agStrSessionIDBefore & "' AND 作成日時 = '" & agStrCreateDateBefore & "' "
	xSql = xSql & "AND 確定ﾌﾗｸﾞ = 1 AND 投稿対象区分 = " & agstrDownload(5,0)
	
	objConn.EXECUTE xSql

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsToukousakiWk2(upload.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
       objConn.RollbackTrans 'ロールバック
		exit function
	end if

	objConn.CommitTrans 'コミット
	
	afInsToukousakiWk2 = true

End Function
%>
<%
Function afInsFileUploadWk()
'************************************************************************
'*  関数名　　: Function afInsFileUploadWk() 
'*  版数　　　: 001
'*  機能概要　: WKファイルアップロード先の登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next

	afInsFileUploadWk = false
	
	objConn.BeginTrans	'トランザクション開始
	
	xSql = "INSERT INTO WM_ファイルアップロード ("
	xSql = xSql & "SESSIONID,作成日時,ファイル名,ファイル) "
	xSql = xSql & "SELECT '" & agStrSessionId & "','" & agStrCreateDate & "',ファイル名,ファイル "
	xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ "
	xSql = xSql & "WHERE 投稿番号='" & Request("hidToukouNo") & "' "
	
	objConn.EXECUTE xSql,aglngFileCnt

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsFileUploadWk(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
       objConn.RollbackTrans 'ロールバック
		exit function
	end if

	objConn.CommitTrans 'コミット
	
	afInsFileUploadWk = true

End Function
%>
<%
Function afGetFileKbnData()
'************************************************************************
'*  関数名　　: Function afGetFileKbnData() 
'*  版数　　　: 001
'*  機能概要　: ファイル区分マスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetFileKbnData = false
	
	xSql = " SELECT ﾌｧｲﾙ区分,ﾌｧｲﾙ区分名称 "
	xSql = xSql & " FROM M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分 "
	xSql = xSql & " ORDER BY ﾌｧｲﾙ区分"
	select case cfMkArraySearchData(xSql,agintFileKbnCnt,agstrFileKbn,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetFileKbnData(upload.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintFileKbnCnt = 0
	end select

	afGetFileKbnData = true

End Function
%>
<%
Function afGetDownloadData()
'************************************************************************
'*  関数名　　: Function afGetDownloadData() 
'*  版数　　　: 001
'*  機能概要　: ダウンロードマスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetDownloadData = false
	
	xSql = "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分,表示順,項目名,掲載開始日,掲載終了日,投稿対象区分,概要 "
	xSql = xSql & ",更新履歴,お知らせ投稿ﾌﾗｸﾞ,M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分.ﾌｧｲﾙ区分名称 "
	xSql = xSql & " FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分 "
	xSql = xSql & " ON M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分 = M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分.ﾌｧｲﾙ区分  "
	xSql = xSql & " WHERE 投稿番号='" & Request("hidToukouNo") & "' "
	
	select case cfMkArraySearchData(xSql,agintDownloadCnt,agstrDownload,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetDownloadData(upload.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		call asErrorHTML(9)
		exit function
	end select
	
	'掲載開始日
	agstrYear = left(agstrDownload(3,0),4)
	agstrMonth = mid(agstrDownload(3,0),6,2)
	agstrDay = mid(agstrDownload(3,0),9,2)
	'掲載終了日
	agstrYear2 = left(agstrDownload(4,0),4)
	agstrMonth2 = mid(agstrDownload(4,0),6,2)
	agstrDay2 = mid(agstrDownload(4,0),9,2)
	'お知らせ投稿ﾌﾗｸﾞ
	agstrToukou = 0 '"1"でも初期時はチェック無し
	'ファイル区分(変更前保持用)
	agstrFileKbnBefore = agstrDownload(0,0)

	afGetDownloadData = true

End Function
%>
<%
Function afGetToukousakiKensu()
'************************************************************************
'*  関数名　　: Function afGetCategoryData() 
'*  版数　　　: 001
'*  機能概要　: 投稿先件数取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetToukousakiKensu = false

	xSql = " SELECT 投稿対象区分,COUNT(投稿対象区分) FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	xSql = xSql & "AND 確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "GROUP BY 投稿対象区分 "
	
	select case cfMkArraySearchData(xSql,agintToukousakiCnt,agstrToukousaki,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetToukousakiKensu(upload.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
		exit function
	end select
	
	afGetToukousakiKensu = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名      : asHTML() 
'*  機能概要    : お知らせ情報表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xChecked
Dim xChecked2()
Dim xDisabled
Dim xData()

%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "アップロード" %>
	return true;
}
function afAskExit()
{
	//中断確認
	<% csAskEnd "アップロード" %>
	return true;
}
//投稿対象変更時処理
function asChgToukoutaishou(xCode){
	if(xCode==99){
		xCode=frmUpLoad.selToukoutaishou.value;
	}
	if(xCode==0 || xCode==1){//空白or全利用者
		frmUpLoad.btnSentaku.disabled = true;
	}else{
		frmUpLoad.btnSentaku.disabled = false;
	}

}

//投稿先ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

//投稿先ウインドウを開く
function asOpenWinToukousaki(xSessionId,xCreateDate)
{
	var apstrUrl;
	 
	apstrUrl="../inf/pop/default.asp";
	xToukoutaishou=frmUpLoad.selToukoutaishou.value;
	
    subWin = window.open(apstrUrl + "?hidSessionId=" + xSessionId + "&hidCreateDate=" + xCreateDate + "&hidToukoutaishou=" + xToukoutaishou + "&hidProc='pdl'"
    ,"subWin"
    ,"toolbar=no,width=900,height=680,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
}

//投稿時入力チェック
function afChkToukou()
{  
	//カテゴリ
	if (frmUpLoad.selFileKbn.value=='0') {
		alert("ファイル区分を選択してください");
		frmUpLoad.selFileKbn.focus();
		return false;
	}
	//表示順
	<% csIsBlank "document.frmUpLoad.txtHyouzijun","表示順" %>
	<% csIsCode "document.frmUpLoad.txtHyouzijun" %>
	//項目名
	<% csIsBlank "document.frmUpLoad.txtKoumokuNm","項目名" %>
	<% csChkLength "document.frmUpLoad.txtKoumokuNm",100 %>
	//添付ファイル
	if (ifra_File.frmUpLoad.hidUploadFileCnt.value == 0){
		alert("ファイルを添付してください");
		return false;
	}
	//掲載日(From,To)妥当チェック
	if (frmUpLoad.selKeisaiKikanYFrom.value == 9999){
		alert("日付の設定が誤っています");
		frmUpLoad.selKeisaiKikanYFrom.focus();
		return false;
	}
	<% csChkDate "frmUpLoad.selKeisaiKikanYFrom", "frmUpLoad.selKeisaiKikanMFrom", "frmUpLoad.selKeisaiKikanDFrom" %>
	
	if (frmUpLoad.selKeisaiKikanYTo.value != 9999 || frmUpLoad.selKeisaiKikanMTo.value != 99
	    || frmUpLoad.selKeisaiKikanDTo.value != 99){
	    if (frmUpLoad.selKeisaiKikanYTo.value == 9999){
			alert("日付の設定が誤っています");
			frmUpLoad.selKeisaiKikanYTo.focus();
			return false;
		}
	    if (frmUpLoad.selKeisaiKikanMTo.value == 99){
			alert("日付の設定が誤っています");
			frmUpLoad.selKeisaiKikanYTo.focus();
			return false;
		}
	    if (frmUpLoad.selKeisaiKikanDTo.value == 99){
			alert("日付の設定が誤っています");
			frmUpLoad.selKeisaiKikanYTo.focus();
			return false;
		}
		<% csChkDate "frmUpLoad.selKeisaiKikanYTo", "frmUpLoad.selKeisaiKikanMTo", "frmUpLoad.selKeisaiKikanDTo" %>
	}
	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmUpLoad.selKeisaiKikanYFrom", "frmUpLoad.selKeisaiKikanMFrom", "frmUpLoad.selKeisaiKikanDFrom", _
					 "frmUpLoad.selKeisaiKikanYTo","frmUpLoad.selKeisaiKikanMTo","frmUpLoad.selKeisaiKikanDTo" %>
	//概要
	<% csIsBlank "document.frmUpLoad.txtGaiyou","概要" %>
	<% csChkSQL "document.frmUpLoad.txtGaiyou" %>
	<% csChkLength "document.frmUpLoad.txtGaiyou",1024 %>
	//更新履歴
	<% csIsBlank "document.frmUpLoad.txtKousinrireki","更新履歴" %>
	<% csChkSQL "document.frmUpLoad.txtKousinrireki" %>
	<% csChkLength "document.frmUpLoad.txtKousinrireki",2048 %>
	//投稿対象
	if (frmUpLoad.selToukoutaishou.value=='0') {
		alert("投稿対象を選択してください");
		frmUpLoad.selToukoutaishou.focus();
		return false;
	}
	//投稿対象件数チェック
	if (frmUpLoad.selToukoutaishou.value=='2' && frmCheck.hidToukousakiRiyou.value==0) {//利用区分選択
		alert("投稿先を選択してください");
		frmUpLoad.btnSentaku.focus();
		return false;
	}
	if (frmUpLoad.selToukoutaishou.value=='3' && frmCheck.hidToukousakiKigyou.value==0) {//企業選択
		alert("投稿先を選択してください");
		frmUpLoad.btnSentaku.focus();
		return false;
	}
	if (frmUpLoad.selToukoutaishou.value=='4' && frmCheck.hidToukousakiMenu.value==0) {//ﾒﾆｭｰ選択
		alert("投稿先を選択してください");
		frmUpLoad.btnSentaku.focus();
		return false;
	}
	if (frmUpLoad.selToukoutaishou.value=='5' && frmCheck.hidToukousakiUser.value==0) {//ﾕｰｻﾞ選択
		alert("投稿先を選択してください");
		frmUpLoad.btnSentaku.focus();
		return false;
	}
		 
	return true;
}

//-->
</script>

<body onload="asChgToukoutaishou(99);" onunload="afjWinClose();" style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750px">
	<tr><td>
	<img Src="../image/header/upload.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmTop" target="_parent">
			<td width="15%" align="center">	
				<img src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85" 
				onclick="if(afAskEnd()){frmTop.submit();}" style="cursor:pointer;">
			</td>
			<td width="85%">&nbsp;</td>
			</form>
		</tr>
	</table>
	</td></tr>
</table>
<br>
<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
	<tr>
		<% if CStr(agstrPhase) = "1" then %>
			<td align="right" width="40%">
			    <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
			    onclick="if(afChkToukou()){frmUpLoad.submit();}">
			</td>
			<td width="5%"></td>
			<td align="center" width="10%">				
			    <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
			</td>
			<td width="5%"></td>
			<td align="left" width="40%">				
			    <img src="../Image/button/fukusha.gif" name="Return" value="複写登録" style="cursor:pointer;" alt="複写登録"
			    onclick="frmUpLoad.hidPhase.value=6;frmUpLoad.action='upload.asp';frmUpLoad.submit();" WIDTH="85" HEIGHT="27">
			</td>
		<% else %>
			<td align="right" width="47%">
			    <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
			    onclick="if(afChkToukou()){frmUpLoad.submit();}">
			</td>
			<td width="6%"></td>
			<td align="left" width="47%">				
			    <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
			</td>
		<% end if %>
		<form action="default.asp" method="post" name="frmBack" target="_parent">
			<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
			<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
			<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↓-->
			<input type="hidden" name="hidHoziFileKbn" value="<%=Request("hidHoziFileKbn")%>">
			<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
			<input type="hidden" name="hidHoziKeywordKoumoku" value="<%=Request("hidHoziKeywordKoumoku")%>">
			<input type="hidden" name="hidHoziKeywordGaiyou" value="<%=Request("hidHoziKeywordGaiyou")%>">
			<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
			<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
			<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
			<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
			<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
			<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
			<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
			<input type="hidden" name="hidHoziNew" value="<%=Request("hidHoziNew")%>">
			<input type="hidden" name="hidHoziTaishou" value="<%=Request("hidHoziTaishou")%>">
			<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↑-->
			<input type="hidden" name="hidMeisaiFlg" value="1"> <% '明細、登録画面からの戻り（一覧画面用）%>
		</form>
	</tr>
</table>
<table width="750px" cellspacing="20" border="0">
<form action="kakunin.asp" method="post" id="frmUpLoad" name="frmUpLoad" target="_parent">
	<!-- ファイル区分 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/file-kubun.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="200px">
			<select size="1" id="selFileKbn" name="selFileKbn" style="WIDTH:100%" onchange="frmUpLoad.hidFileKbnNm.value=selFileKbn[this.selectedIndex].text;">
			 <option value="0"></option>
<%
			call csMakeList(agstrFileKbn,0,1,agstrDownload(0,0),false,agintFileKbnCnt)
%>
			</select>
			<input type="hidden" name="hidFileKbnNm" value="<%=agstrDownload(9,0)%>">
			<input type="hidden" name="hidBeforeFileKbn" value="<%=agstrFileKbnBefore%>">
		</td>
		<td width="5px">&nbsp;</td>
		<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
		<td>&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- 表示順 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/hyouzijun.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="40px">
			<input type="text" name="txtHyouzijun" value="<%=agstrDownload(1,0)%>" size="4" maxlength="3" style="text-align:right;">
		</td>
		<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- 項目名 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/koumokumei.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="320px">
			<input type="text" name="txtKoumokuNm" value="<%=agstrDownload(2,0)%>" size="60" maxlength="100">
		</td>
		<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
    </table>
    </td></tr>
 	<!-- 添付ファイル -->
	<tr><td>
		<iframe src="file.asp?hidSessionId='<%=agStrSessionId%>'&hidCreateDate='<%=agStrCreateDate%>'"	
		name="ifra_File" id="ifra_File" scrolling="no" frameborder="0" width="750px" height="28px"　marginheight=0 marginwidth=0 framespacing=0>
		</iframe>
    </td></tr>
	<!-- 掲載期間 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/keisai_kikan.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
	  	<td width="440px">
	  		<select name="selKeisaiKikanYFrom">
	  		<option value="9999">
			<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
			<% if cint(xIdx) = cint(agstrYear) then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		年
	  		<select name="selKeisaiKikanMFrom">
	  		<option value="99">		
			<% for xIdx = 1 to 12 %>
			<% if cint(xIdx) = cint(agstrMonth) then%>
				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		月
	  		<select name="selKeisaiKikanDFrom">
	  		<option value="99">
			<% for xIdx = 1 to 31 %>
			<% if cint(xIdx) = cint(agstrDay) then%>
				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		日&nbsp;～
	  		<select name="selKeisaiKikanYTo">
	  		<option value="9999">
			<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
			<% if cint(xIdx) = cint(agstrYear2) then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		年
	  		<select name="selKeisaiKikanMTo">
	  		<option value="99">
			<% for xIdx = 1 to 12 %>
			<% if cint(xIdx) = cint(agstrMonth2) then%>
				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		月
	  		<select name="selKeisaiKikanDTo">
	  		<option value="99">
			<% for xIdx = 1 to 31 %>
			<% if cint(xIdx) = cint(agstrDay2) then%>
				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		日
	  	</td>
	  	<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
	    </tr>
    </table>
    </td></tr>
	<!-- 概要 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/gaiyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="500px" NOWRAP align="left">
			<textarea name="txtGaiyou" rows="7" align="left" wrap="soft" style="WIDTH: 500px"><%=agstrDownload(6,0)%></textarea>
		</td>
		<td width="5px">&nbsp;</td>
		<td valign="top"><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- 更新履歴 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/kousinrireki.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="500px" NOWRAP align="left">
			<textarea name="txtKousinrireki" rows="7" align="left" wrap="soft" style="WIDTH: 500px"><%=agstrDownload(7,0)%></textarea>
		</td>
		<td width="5px">&nbsp;</td>
		<td valign="top"><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- 投稿対象 -->
	<%
	redim xChecked2(5)
	for xIdx = 0 to 5
		if CStr(agstrDownload(5,0))=CStr(xIdx) then
			xChecked2(xIdx) = " selected "
			'メール送信チェックボックスのDISABLED制御
			select case xIdx
			case 1,2
				xDisabled=""
			case else	
				xDisabled="disabled"
			end select
		else
			xChecked2(xIdx) = ""
		end if
	next%>
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/keisai_taishou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="200px">
			<select size="1" name="selToukoutaishou" style="WIDTH:100%" onchange="asChgToukoutaishou(this.value);afjWinClose();">
				<option value="0" <%=xChecked2(0)%>></option>
				<option value="1" <%=xChecked2(1)%>>全利用者</option>
				<option value="2" <%=xChecked2(2)%>>利用区分選択投稿</option>
				<option value="3" <%=xChecked2(3)%>>企業選択投稿</option>
				<option value="4" <%=xChecked2(4)%>>メニュー選択投稿</option>
				<option value="5" <%=xChecked2(5)%>>ユーザ選択投稿</option>
			</select>
		</td>
		<td width="5px"></td>
		<td width="50px">
			<input type="button" value="選択" style="width:55;height:auto;font-size:13;"
			onclick="afjWinClose();asOpenWinToukousaki('<%=agstrSessionID%>','<%=agStrCreateDate%>');" name="btnSentaku" disabled>
		</td>
		<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
        <tr>
		<td colspan="2"></td>
		<%
		xChecked = ""
		if CStr(agstrToukou)="1" then 
			xChecked = " checked "
		end if%>
		<td colspan="4">
			<input type="checkbox" name="chkToukou" value="0" <%=xChecked%> 
			onclick="if(this.checked==true){frmUpLoad.hidToukou.value=1}else{frmUpLoad.hidToukou.value=0}">アスピットからのお知らせに投稿する
			<input type="hidden" name="hidToukou" value="<%=agstrToukou%>">
		</td></tr>
    </table>
    </td></tr>
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidPhase" value="<%=agstrPhase%>">
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">
	<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↓-->
	<input type="hidden" name="hidHoziFileKbn" value="<%=Request("hidHoziFileKbn")%>">
	<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
	<input type="hidden" name="hidHoziKeywordKoumoku" value="<%=Request("hidHoziKeywordKoumoku")%>">
	<input type="hidden" name="hidHoziKeywordGaiyou" value="<%=Request("hidHoziKeywordGaiyou")%>">
	<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
	<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
	<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
	<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
	<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
	<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
	<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
	<input type="hidden" name="hidHoziNew" value="<%=Request("hidHoziNew")%>">
	<input type="hidden" name="hidHoziTaishou" value="<%=Request("hidHoziTaishou")%>">
	<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↑-->
	
</form>
<form action="toukou.asp" method="post" id="frmCheck" name="frmCheck" target="_parent">
	<!--投稿先設定件数-->
	<%
	redim xData(3)
	xData(0) = 0
	xData(1) = 0
	xData(2) = 0
	xData(3) = 0
	for xIdx = 0 to agintToukousakiCnt - 1
		select case CStr(agstrToukousaki(0,xIdx))
		case 2
			xData(0) = agstrToukousaki(1,xIdx)
		case 3
			xData(1) = agstrToukousaki(1,xIdx)
		case 4
			xData(2) = agstrToukousaki(1,xIdx)
		case 5
			xData(3) = agstrToukousaki(1,xIdx)
		end select
	next
	%>
	<input type="hidden" name="hidToukousakiRiyou" value=<%=xData(0)%>>
	<input type="hidden" name="hidToukousakiKigyou" value=<%=xData(1)%>>
	<input type="hidden" name="hidToukousakiMenu" value=<%=xData(2)%>>
	<input type="hidden" name="hidToukousakiUser" value=<%=xData(3)%>>
</form>
</table>
<br>
<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
	<tr>
		<% if CStr(agstrPhase) = "1" then %>
		<td align="right" width="40%">
            <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
            onclick="if(afChkToukou()){frmUpLoad.submit();}">
		</td>
		<td width="5%"></td>
		<td align="center" width="10%">				
            <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
		</td>
		<td width="5%"></td>
		<td align="left" width="40%">				
            <img src="../Image/button/fukusha.gif" name="Return" value="複写登録" style="cursor:pointer;" alt="複写登録"
            onclick="frmUpLoad.hidPhase.value=6;frmUpLoad.action='upload.asp';frmUpLoad.submit();" WIDTH="85" HEIGHT="27">
		</td>
		<% else %>
		<td align="right" width="47%">
            <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
            onclick="if(afChkToukou()){frmUpLoad.submit();}">
		</td>
		<td width="6%"></td>
		<td align="left" width="47%">				
            <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
		</td>
		<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
		<% end if %>
	</tr>
</table>
</body>
</html>
<%
End Sub
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>


