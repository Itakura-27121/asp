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
'*  ファイル名　  : toukou.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 新規投稿処理
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ＡＳＰＩＴからのお知らせ</title>
</head>

<%
Dim agstrSessionID          'セッションID
Dim agstrCreateDate         'システム日付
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

Dim agstrCategory()		    'お知らせカテゴリ配列
Dim agintCategoryCnt		'お知らせカテゴリ数
Dim agstrOshirase()		    'お知らせ配列
Dim agintOshiraseCnt		'お知らせ数
Dim agstrToukousaki()	    '投稿先件数配列
Dim agintToukousakiCnt		'投稿先件数配列数
Dim agstrHoziJouken         '保持条件

Dim agintShokiFlg           '修正モード専用初期フラグ(1:修正時で初期表示時)
Dim agstrUserAdress         'ログインユーザアドレス

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(toukou.asp):データベース接続エラー " &  err.Description, "Error","inf")
		call asErrorHTML(99)
		exit sub
	end if
		
	'セッションID
	agstrSessionID = session.SessionID
	'システム日付
	agstrCreateDate = cfSetDatetime()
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

	agstrHoziJouken = Request("hidHoziJouken")
	agintShokiFlg= 0 '修正初期モードではない
	select case CStr(agstrPhase)
	case "1" '修正
		'WKポータル投稿先の登録
		if not afInsToukousakiWk() then exit sub
		'WM_ファイルアップロードの登録
		if not afInsFileUploadWk() then exit sub
		'お知らせマスタ情報取得
		if not afGetOshiraseData() then exit sub
		
		agintShokiFlg = 1 '修正初期モード
		
	case "4","5" '確認からの戻り
		'セッションID
		agstrSessionID = Request("hidSessionId")
		'システム日付
		agstrCreateDate = Request("hidCreateDate")
  
		redim agstrOshirase(13,0)
		agstrYear = Request("hidToukouKikanYFrom")        '掲載開始日
		agstrMonth = Request("hidToukouKikanMFrom")
		agstrDay = Request("hidToukouKikanDFrom")
		agstrYear2 = Request("hidToukouKikanYTo")         '掲載終了日
		agstrMonth2 = Request("hidToukouKikanMTo")
		agstrDay2 = Request("hidToukouKikanDTo")
		agstrOshirase(2,0) = Request("hidTitle")          'タイトル
		agstrOshirase(3,0) = Request("hidGaiyou")         '概要
		agstrOshirase(4,0) = Request("hidNaiyou")         '内容
		agstrOshirase(5,0) = Request("hidEMail")          'E-Mail
		agstrOshirase(6,0) = Request("hidCategoryCd")     'カテゴリCD
		agstrOshirase(7,0) = Request("hidJuyo")           '重要フラグ
		agstrOshirase(8,0) = Request("hidPopupDisp")      'ポップアップフラグ
		agstrOshirase(9,0) = Request("hidSoushin")        'メール送信フラグ
		agstrOshirase(10,0) = Request("selToukoutaishou") '投稿対象
		agstrOshirase(11,0) = Request("hidCategoryNm")    'カテゴリ名称
		agstrOshirase(12,0) = Request("hidFileNmOld")     '旧ファイル名
		agstrOshirase(13,0) = Request("hidFileRealOld")   '旧ファイル名(実体)
		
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
			
		redim agstrOshirase(13,0)
		agstrYear = Request("selToukouKikanYFrom")        '掲載開始日
		agstrMonth = Request("selToukouKikanMFrom")
		agstrDay = Request("selToukouKikanDFrom")
		agstrYear2 = Request("selToukouKikanYTo")         '掲載終了日
		agstrMonth2 = Request("selToukouKikanMTo")
		agstrDay2 = Request("selToukouKikanDTo")
		agstrOshirase(2,0) = Request("txtTitle")          'タイトル
		agstrOshirase(3,0) = Request("txtGaiyou")         '概要
		agstrOshirase(4,0) = Request("txtNaiyou")         '内容
		agstrOshirase(5,0) = Request("txtEMail")          'E-Mail
		agstrOshirase(6,0) = Request("hidCategoryCd")     'カテゴリCD
		agstrOshirase(7,0) = Request("hidJuyo")           '重要フラグ
		agstrOshirase(8,0) = Request("hidPopupDisp")      'ポップアップフラグ
		agstrOshirase(9,0) = Request("hidSoushin")        'メール送信フラグ
		agstrOshirase(10,0) = Request("selToukoutaishou") '投稿対象
		agstrOshirase(11,0) = Request("hidCategoryNm")    'カテゴリ名称
		agstrOshirase(12,0) = ""                          '旧ファイル名
		agstrOshirase(13,0) = ""                          '旧ファイル名(実体)
		'WKポータル投稿先の登録
		if not afInsToukousakiWk2() then exit sub
	case else
		'ログインユーザアドレス取得
		if not afGetUserAdressData() then exit sub
		
		redim agstrOshirase(13,0)
		agstrOshirase(0,0) = ""                           '掲載開始日
		agstrOshirase(1,0) = ""                           '掲載終了日
		agstrOshirase(2,0) = ""                           'タイトル
		agstrOshirase(3,0) = ""                           '概要
		agstrOshirase(4,0) = ""                           '内容
		agstrOshirase(5,0) = ""                           'E-Mail(初期値：ﾛｸﾞｲﾝﾕｰｻﾞのｱﾄﾞﾚｽ)
		agstrOshirase(6,0) = 0                            'カテゴリCD
		agstrOshirase(7,0) = 0                            '重要フラグ
		agstrOshirase(8,0) = 0                            'ポップアップフラグ
		agstrOshirase(9,0) = 0                            'メール送信フラグ
		agstrOshirase(10,0) = 0                           '投稿対象
		agstrOshirase(11,0) = ""                          'カテゴリ名称
		agstrOshirase(12,0) = ""                          '旧ファイル名
		agstrOshirase(13,0) = ""                          '旧ファイル名(実体)
	end select
	
	'お知らせカテゴリマスタ情報取得
	if not afGetCategoryData() then exit sub
	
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
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next

	afInsToukousakiWk = false
	
	objConn.BeginTrans	'トランザクション開始
	
	xSql = "INSERT INTO WM_ポータル投稿先 ("
	xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
	xSql = xSql & "SELECT '" & agStrSessionId & "','" & agstrCreateDate & "',1 "
	xSql = xSql & ",MP_お知らせ.投稿対象区分,M_お知らせ投稿先.利用区分,M_お知らせ投稿先.企業区分"
	xSql = xSql & ",M_お知らせ投稿先.企業CD,M_お知らせ投稿先.店舗CD,M_お知らせ投稿先.ﾒﾆｭｰ番号,M_お知らせ投稿先.ﾕｰｻﾞID "
	xSql = xSql & "FROM MP_お知らせ INNER JOIN M_お知らせ投稿先 "
	xSql = xSql & "ON MP_お知らせ.投稿番号=M_お知らせ投稿先.投稿番号 "
	xSql = xSql & "WHERE MP_お知らせ.投稿番号='" & Request("hidToukouNo") & "' "
	
	objConn.EXECUTE xSql

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsToukousakiWk(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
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
'*  機能概要　: WKポータル投稿先の登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/10/05 Rev 9.8.27 新規作成  by M.Iiduka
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
	xSql = xSql & "AND 確定ﾌﾗｸﾞ = 1 AND 投稿対象区分 = " & agstrOshirase(10,0)
	
	objConn.EXECUTE xSql

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsToukousakiWk2(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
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
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next

	afInsFileUploadWk = false
	
	objConn.BeginTrans	'トランザクション開始
	
	xSql = "INSERT INTO WM_ファイルアップロード ("
	xSql = xSql & "SESSIONID,作成日時,ファイル名,ファイル) "
	xSql = xSql & "SELECT '" & agStrSessionId & "','" & agstrCreateDate & "',ファイル名1K,添付ファイル "
	xSql = xSql & "FROM MP_お知らせ "
	xSql = xSql & "WHERE 投稿番号='" & Request("hidToukouNo") & "' "
	xSql = xSql & "AND isnull(ファイル名1K,'') <> '' "
	xSql = xSql & "AND isnull(ファイル名1,'') = '' "
	
	objConn.EXECUTE xSql

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsFileUploadWk(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
       objConn.RollbackTrans 'ロールバック
		exit function
	end if

	objConn.CommitTrans 'コミット
	
	afInsFileUploadWk = true

End Function
%>
<%
Function afGetCategoryData()
'************************************************************************
'*  関数名　　: Function afGetCategoryData() 
'*  版数　　　: 001
'*  機能概要　: お知らせカテゴリマスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
	
	afGetCategoryData = false
	
	xSql = " SELECT ｶﾃｺﾞﾘCD,ｶﾃｺﾞﾘ名称,初期値_ﾀｲﾄﾙ,初期値_重要ﾒｯｾｰｼﾞﾌﾗｸﾞ,初期値_ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ,初期値_概要,初期値_内容 "
	xSql = xSql & " FROM M_お知らせｶﾃｺﾞﾘ "
	xSql = xSql & " ORDER BY ｶﾃｺﾞﾘCD"
	select case cfMkArraySearchData(xSql,agintCategoryCnt,agstrCategory,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetCategoryData(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintCategoryCnt = 0
	end select
%>
	<script Language="JavaScript">
	<!--
		wkCategoryMTbl = new Array;
		for (i=0;i < 7;i++){wkCategoryMTbl[i] = new Array;}
		<%for xIdx=0 to agintCategoryCnt - 1 %>
			wkCategoryMTbl[0][<%=xIdx%>] = "<% = agstrCategory(0,xIdx) %>"; //ｶﾃｺﾞﾘCD
			wkCategoryMTbl[1][<%=xIdx%>] = "<% = agstrCategory(1,xIdx) %>"; //ｶﾃｺﾞﾘ名称
			wkCategoryMTbl[2][<%=xIdx%>] = "<% = agstrCategory(2,xIdx) %>"; //初期値_ﾀｲﾄﾙ
			wkCategoryMTbl[3][<%=xIdx%>] = "<% = agstrCategory(3,xIdx) %>"; //初期値_重要ﾒｯｾｰｼﾞﾌﾗｸﾞ
			wkCategoryMTbl[4][<%=xIdx%>] = "<% = agstrCategory(4,xIdx) %>"; //初期値_ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ
			wkCategoryMTbl[5][<%=xIdx%>] = "<% = agstrCategory(5,xIdx) %>"; //初期値_概要
			wkCategoryMTbl[6][<%=xIdx%>] = "<% = agstrCategory(6,xIdx) %>"; //初期値_内容
		<%next%>
	-->
	</script>
<%
	afGetCategoryData = true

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
Function afGetOshiraseData()
'************************************************************************
'*  関数名　　: Function afGetOshiraseData() 
'*  版数　　　: 001
'*  機能概要　: お知らせマスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/07 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
	
	afGetOshiraseData = false
	
	xSql = "SELECT 掲載開始日,掲載終了日,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ,MP_お知らせ.ｶﾃｺﾞﾘCD "
	xSql = xSql & ",isnull(重要ﾌﾗｸﾞ,0),isnull(ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ,0),isnull(ﾒｰﾙ送信ﾌﾗｸﾞ,0)"
	xSql = xSql & ",isnull(投稿対象区分,0),M_お知らせｶﾃｺﾞﾘ.ｶﾃｺﾞﾘ名称,isnull(ファイル名1K,''),isnull(ファイル名1,'')"
	xSql = xSql & "FROM MP_お知らせ LEFT JOIN M_お知らせｶﾃｺﾞﾘ ON MP_お知らせ.ｶﾃｺﾞﾘCD=M_お知らせｶﾃｺﾞﾘ.ｶﾃｺﾞﾘCD "
	xSql = xSql & "WHERE 投稿番号='" & Request("hidToukouNo") & "' "
	select case cfMkArraySearchData(xSql,agintOshiraseCnt,agstrOshirase,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetOshiraseData(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintCategoryCnt = 0
	end select
	
	agstrYear = left(agstrOshirase(0,0),4)
	agstrMonth = mid(agstrOshirase(0,0),6,2)
	agstrDay = mid(agstrOshirase(0,0),9,2)
	agstrYear2 = left(agstrOshirase(1,0),4)
	agstrMonth2 = mid(agstrOshirase(1,0),6,2)
	agstrDay2 = mid(agstrOshirase(1,0),9,2)
	
	agstrOshirase(12,0)=Trim(agstrOshirase(12,0))
	agstrOshirase(13,0)=Trim(agstrOshirase(13,0))

	afGetOshiraseData = true

End Function
%>
<%
Function afGetUserAdressData()
'************************************************************************
'*  関数名　　: Function afGetUserAdressData() 
'*  版数　　　: 001
'*  機能概要　: ログインユーザアドレス取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/29 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCount
	
	afGetUserAdressData = false
	
	xSql = "SELECT メールアドレス FROM M_ﾕｰｻﾞ "
	xSql = xSql & "WHERE ﾕｰｻﾞID='" & Session("LogonID") & "' "
	xSql = xSql & "AND 企業CD=" & Session("ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & Session("BrcCD") & " "
	select case cfMkArraySearchData(xSql,xCount,xTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetUserAdressData(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	end select
	
	agstrUserAdress = xTemp(0,0)

	afGetUserAdressData = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: お知らせ情報表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
Dim xChecked
Dim xChecked2()
Dim xDisabled
Dim xData
Dim xData2()

%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "ASPITからのお知らせ" %>
	return true;
}
function afAskExit()
{
	//中断確認
	if (confirm("投稿を中止してよろしいですか？")==true) {
		return true;
	}
	return false;
}
//カテゴリ変更時処理
function asChgCategory(xCode){
	var xCategoryIdx;
	
	if(xCode!=0){
		if (confirm("入力されている値を選択ｶﾃｺﾞﾘの初期値で上書きしてよろしいですか？")==true){
		//上書きセット
		<%for xIdx=0 to agintCategoryCnt - 1 %>
			if(wkCategoryMTbl[0][<%=xIdx%>]==xCode){
				xCategoryIdx = <%=xIdx%>;
			}
		<%next%>
		frmToukou.txtTitle.value = wkCategoryMTbl[2][xCategoryIdx];   //ﾀｲﾄﾙ
		if(wkCategoryMTbl[3][xCategoryIdx]==1){                       //重要ﾒｯｾｰｼﾞ
			frmToukou.chkJuyo.value = 1;
			frmToukou.chkJuyo.checked = true;
		}else{
			frmToukou.chkJuyo.value = 0;
			frmToukou.chkJuyo.checked = false;
		}
		if(wkCategoryMTbl[4][xCategoryIdx]==1){                       //ﾎﾟｯﾌﾟｱｯﾌﾟ
			frmToukou.chkPopupDisp.value = 1;
			frmToukou.chkPopupDisp.checked = true;
		}else{
			frmToukou.chkPopupDisp.value = 0;
			frmToukou.chkPopupDisp.checked = false;
		}
		frmToukou.txtGaiyou.value = wkCategoryMTbl[5][xCategoryIdx];   //概要
		frmToukou.txtNaiyou.value = wkCategoryMTbl[6][xCategoryIdx];   //内容
		}
	}
}

//投稿対象変更時処理
function asChgToukoutaishou(xCode){
	if(xCode==99){
		xCode=frmToukou.selToukoutaishou.value;
	}
	if(xCode==0 || xCode==1){//空白or全利用者
		frmToukou.btnSentaku.disabled = true;
	}else{
		frmToukou.btnSentaku.disabled = false;
	}
	
	//メール送信チェックボックスのDISABLED制御
	if(xCode==1 || xCode==2){
		frmToukou.chkSoushin.disabled=false;
	}else{
		frmToukou.chkSoushin.disabled=true;
		frmToukou.chkSoushin.checked=false;
		frmToukou.hidSoushin.value=0;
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
	 
	apstrUrl="pop/default.asp";
	xToukoutaishou=frmToukou.selToukoutaishou.value;
	
    subWin = window.open(apstrUrl + "?hidSessionId=" + xSessionId + "&hidCreateDate=" + xCreateDate + "&hidToukoutaishou=" + xToukoutaishou + "&hidProc='inf'"
    ,"subWin"
    ,"toolbar=no,width=900,height=680,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
}

//投稿時入力チェック
function afChkToukou()
{  
	//カテゴリ
	if (frmToukou.selCategory.value=='0') {
		alert("カテゴリを選択してください");
		frmToukou.selCategory.focus();
		return false;
	}
	//タイトル
	<% csIsBlank "document.frmToukou.txtTitle","タイトル" %>
	<% csChkSQL "document.frmToukou.txtTitle" %>
	<% csChkLength "document.frmToukou.txtTitle",100 %>
	//概要
	<% csIsBlank "document.frmToukou.txtGaiyou","概要" %>
	<% csChkSQL "document.frmToukou.txtGaiyou" %>
	<% csChkLength "document.frmToukou.txtGaiyou",1024 %>
	//内容
	<% csIsBlank "document.frmToukou.txtNaiyou","内容" %>
	<% csChkSQL "document.frmToukou.txtNaiyou" %>
	<% csChkLength "document.frmToukou.txtNaiyou",1024 %>
	//掲載日(From,To)妥当チェック
	<% csChkDate "frmToukou.selToukouKikanYFrom", "frmToukou.selToukouKikanMFrom", "frmToukou.selToukouKikanDFrom" %>
	<% csChkDate "frmToukou.selToukouKikanYTo", "frmToukou.selToukouKikanMTo", "frmToukou.selToukouKikanDTo" %>			     
	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmToukou.selToukouKikanYFrom", "frmToukou.selToukouKikanMFrom", "frmToukou.selToukouKikanDFrom", _
					 "frmToukou.selToukouKikanYTo","frmToukou.selToukouKikanMTo","frmToukou.selToukouKikanDTo" %>
	//E-mail
	if (afChkStrBlk(frmToukou.txtEMail,'E-mail',50)==false){return false;}
	
	//投稿対象
	if (frmToukou.selToukoutaishou.value=='0') {
		alert("投稿対象を選択してください");
		frmToukou.selToukoutaishou.focus();
		return false;
	}
	//投稿対象件数チェック
	if (frmToukou.selToukoutaishou.value=='2' && frmCheck.hidToukousakiRiyou.value==0) {//利用区分選択
		alert("投稿先を選択してください");
		frmToukou.btnSentaku.focus();
		return false;
	}
	if (frmToukou.selToukoutaishou.value=='3' && frmCheck.hidToukousakiKigyou.value==0) {//企業選択
		alert("投稿先を選択してください");
		frmToukou.btnSentaku.focus();
		return false;
	}
	if (frmToukou.selToukoutaishou.value=='4' && frmCheck.hidToukousakiMenu.value==0) {//ﾒﾆｭｰ選択
		alert("投稿先を選択してください");
		frmToukou.btnSentaku.focus();
		return false;
	}
	if (frmToukou.selToukoutaishou.value=='5' && frmCheck.hidToukousakiUser.value==0) {//ﾕｰｻﾞ選択
		alert("投稿先を選択してください");
		frmToukou.btnSentaku.focus();
		return false;
	}
	
	//■■■ﾒｰﾙ送信確認（投稿開始日が明日以降の場合）■■■
	var xDate;
	xDate = frmToukou.selToukouKikanYFrom.value + "/" + frmToukou.selToukouKikanMFrom.value + "/" + frmToukou.selToukouKikanDFrom.value;
	if(frmToukou.hidSoushin.value==1){
		if(frmToukou.hidCreateDate.value.substr(0,10)<xDate){
			alert("投稿期間にかかわらず、メールは送信されますのでご注意ください");
		}
	}
					 
	return true;
}

//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk)
{
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (csFuncChkZenkaku(apCtlNm)==false){return false};			    //全角チェック
}
<% call csFuncChkSQL %>
<% call csFuncChkLength %>
<% call csFuncChkZenkaku %>

//内容確認
function afKakunin()
{
	if(ifra_File.frmUpLoad.hidUploadFileCnt.value==0){	
		ifra_File.frmUpLoad.submit();
	}else{
		frmToukou.submit();
	}
}

//form onsubmit時の関数 add Rev 11.1.26
function csjOnSubmitChk(){

	if (afChkToukou()){
		if(ifra_File.frmUpLoad.hidUploadFileCnt.value==0){
			ifra_File.frmUpLoad.submit();
		}
		return true;
	}else{
		return false;
	}
}
//-->
</script>

<body onload="asChgToukoutaishou(99);" onunload="afjWinClose();" style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750px">
	<tr><td>
	<img Src="../image/header/aspit-osi-toukou.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../portal/default.asp" method="post" name="frmTop" target="_parent">
			<td width="15%" align="center">	
				<img src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85" 
				onclick="if(afAskEnd()){frmTop.submit();}" style="cursor:pointer;">
			</td>
			<td width="85%">&nbsp;</td>
			</form>
		</tr>
	</table>
	<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
		<tr><td width="100%" align="center" style="color='purple'">
			投稿者&nbsp;&nbsp;<%=Session("ComName") & " " & Session("BrcName")%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%=format(now(),"yyyy年mm月dd日")%>
		</td></tr>
	</table>
	</td></tr>
</table>
<br>
<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
	<tr>
		<% if CStr(agstrPhase) = "1" then %>
			<td align="right" width="40%">
			    <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
			    onclick="if(afChkToukou()){afKakunin();}">
			</td>
			<td width="5%"></td>
			<td align="center" width="10%">				
			    <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
			</td>
			<td width="5%"></td>
			<td align="left" width="40%">				
			    <img src="../Image/button/fukusha.gif" name="Return" value="複写登録" style="cursor:pointer;" alt="複写登録"
			    onclick="frmToukou.hidPhase.value=6;frmToukou.action='toukou.asp';frmToukou.submit();" WIDTH="85" HEIGHT="27">
			</td>
		<% else %>
			<td align="right" width="47%">
			    <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
			    onclick="if(afChkToukou()){afKakunin();}">
			</td>
			<td width="6%"></td>
			<td align="left" width="47%">				
			    <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
			</td>
		<% end if %>
		<form action="default.asp" method="post" name="frmBack" target="_parent">
			<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
			<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
			<input type="hidden" name="hidHoziJouken" value="<%=agstrHoziJouken%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↓-->
			<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
			<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
			<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
			<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
			<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
			<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
			<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
			<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
			<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
			<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
			<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
			<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
			<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
			<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
			<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
			<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↑-->
			<% if CStr(Request("hidDtlFlg")) = "1" then 'TOP明細からの遷移%>
				<input type="hidden" name="hidListPhase" value="0">
			<% else %>
				<input type="hidden" name="hidListPhase" value="9">
			<% end if %>
		</form>
	</tr>
</table>
<table width="750px" cellspacing="20" border="0">
<form action="kakunin.asp" method="post" id="frmToukou" name="frmToukou" target="_parent" onsubmit="return csjOnSubmitChk();">
	<!-- カテゴリ -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/category.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="200px">
			<select size="1" id="selCategory" name="selCategory" style="WIDTH:100%" onchange="asChgCategory(this.value);frmToukou.hidCategoryNm.value=selCategory[this.selectedIndex].text;">
			 <option value="0"></option>
<%
			call csMakeList(agstrCategory,0,1,agstrOshirase(6,0),false,agintCategoryCnt)
%>
			</select>
			<input type="hidden" name="hidCategoryCd" value="<%=agstrOshirase(6,0)%>">
			<input type="hidden" name="hidCategoryNm" value="<%=agstrOshirase(11,0)%>">
		</td>
		<td width="5px">&nbsp;</td>
		<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
		<td>&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- タイトル -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/title.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="500px">
			<input type="text" name="txtTitle" value="<%=agstrOshirase(2,0)%>" size="90" maxlength="100">
		</td>
		<td width="5px">&nbsp;</td>
		<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
		<tr>
		<td colspan="2"></td>
		<td colspan="3">
		<%
		xChecked = ""
		if CStr(agstrOshirase(7,0))="1" then
			xChecked = " checked "
		end if%>
			<input type="checkbox" name="chkJuyo" value="<%=agstrOshirase(7,0)%>" <%=xChecked%> onclick="if(this.checked==true){frmToukou.hidJuyo.value=1}else{frmToukou.hidJuyo.value=0}">重要&nbsp;&nbsp;
			<input type="hidden" name="hidJuyo" value="<%=agstrOshirase(7,0)%>">
		<%
		xChecked = ""
		if CStr(agstrOshirase(8,0))="1" then
			xChecked = " checked "
		end if%>
			<input type="checkbox" name="chkPopupDisp" value="<%=agstrOshirase(8,0)%>" <%=xChecked%> onclick="if(this.checked==true){frmToukou.hidPopupDisp.value=1}else{frmToukou.hidPopupDisp.value=0}">ポップアップ表示&nbsp;&nbsp;
			<input type="hidden" name="hidPopupDisp" value="<%=agstrOshirase(8,0)%>">
		</td></tr>
    </table>
    </td></tr>
	<!-- 概要 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/gaiyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="500px" NOWRAP align="left">
			<textarea name="txtGaiyou" rows="7" align="left" wrap="soft" style="WIDTH: 500px"><%=agstrOshirase(3,0)%></textarea>
		</td>
		<td width="5px">&nbsp;</td>
		<td valign="top"><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- 内容 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/naiyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="500px" NOWRAP align="left">
			<textarea name="txtNaiyou" rows="7" align="left" wrap="soft" style="WIDTH: 500px"><%=agstrOshirase(4,0)%></textarea>
		</td>
		<td width="5px">&nbsp;</td>
		<td valign="top"><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- 投稿期間 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/toukoukikan.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
	  	<td width="500px">
	  		<select name="selToukouKikanYFrom">
	  		<option value="0">
			<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
			<% if cint(xIdx) = cint(agstrYear) then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		年
	  		<select name="selToukouKikanMFrom">
	  		<option value="0">		
			<% for xIdx = 1 to 12 %>
			<% if cint(xIdx) = cint(agstrMonth) then%>
				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		月
	  		<select name="selToukouKikanDFrom">
	  		<option value="0">
			<% for xIdx = 1 to 31 %>
			<% if cint(xIdx) = cint(agstrDay) then%>
				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		日&nbsp;～
	  		<select name="selToukouKikanYTo">
	  		<option value="0">
			<% for xIdx = Year(now)-2 to Year(now)+1 step 1 %>
			<% if cint(xIdx) = cint(agstrYear2) then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		年
	  		<select name="selToukouKikanMTo">
	  		<option value="0">
			<% for xIdx = 1 to 12 %>
			<% if cint(xIdx) = cint(agstrMonth2) then%>
				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
			<% else%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
			<% end if%>
			<% next %>
	  		</select>
	  		月
	  		<select name="selToukouKikanDTo">
	  		<option value="0">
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
	  	<td width="5px">&nbsp;</td>
	  	<td><img src="../image/mark/Hs-8pt.gif" width="30" height="15">&nbsp;</td>
	    </tr>
    </table>
    </td></tr>
	<!-- 添付ファイル -->
	<tr><td>
		<% if Trim(CStr(agstrOshirase(13,0)))="" then %>
			<iframe src="file.asp?hidSessionId='<%=agStrSessionId%>'&hidCreateDate='<%=agstrCreateDate%>'"	
			name="ifra_File" scrolling="no" frameborder="0" width="750px" height="22px"　marginheight=0 marginwidth=0 framespacing=0>
			</iframe>
		<% else  '旧形式でファイルが保存されていた場合%>
			<iframe src="file.asp?hidToukouNo=<%=Request("hidToukouNo")%>&hidFileNmOld=<%=agstrOshirase(12,0)%>&hidFileRealOld=<%=agstrOshirase(13,0)%>"	
			name="ifra_File" scrolling="no" frameborder="0" width="750px" height="22px"　marginheight=0 marginwidth=0 framespacing=0>
			</iframe>
		<% end if%>
    </td></tr>
	<!-- E-mail -->
	<%
	xData = ""
	if CStr(agstrUserAdress) = "" then
		xData = agstrOshirase(5,0)
	else
		xData = agstrUserAdress
	end if
	%>
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/e-mail.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="300px">
			<input type="text" name="txtEMail" size="50" maxlength="100" value="<%=xData%>">
		</td>
		<td>&nbsp;</td>
        </tr>
    </table>
    </td></tr>
	<!-- 投稿対象 -->
	<%
	redim xChecked2(5)
	for xIdx = 0 to 5
		if CStr(agstrOshirase(10,0))=CStr(xIdx) then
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
        <td width="85px" align="right"><img Src="../image/midashi/toukoutaishou.gif" WIDTH="73" HEIGHT="17"></td>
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
		<td width="300px">
			<input type="button" value="選択" style="width:55;height:19;font-size:13;"
			onclick="afjWinClose();asOpenWinToukousaki('<%=agstrSessionID%>','<%=agstrCreateDate%>');" name="btnSentaku" disabled>
		</td>
		<td>&nbsp;</td>
        </tr>
        <tr>
		<td colspan="2"></td>
		<%
		xChecked = ""
		if CStr(agstrOshirase(9,0))="1" then
			xChecked = " checked "
		end if
		xData = agstrOshirase(9,0)
		if CStr(agstrPhase)="1" and CStr(agintShokiFlg)="1" then '修正モードで初期表示時
		'□□メール送信なし□□
			xChecked = ""
			xData = 0
		end if
		%>
		<td colspan="4">
			<input type="checkbox" name="chkSoushin" value="0" <%=xDisabled%> <%=xChecked%> 
			onclick="if(this.checked==true){frmToukou.hidSoushin.value=1}else{frmToukou.hidSoushin.value=0}">投稿先の緊急連絡先へメールを送信する
			<input type="hidden" name="hidSoushin" value="<%=xData%>">
		</td></tr>
    </table>
    </td></tr>
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agstrCreateDate%>">
	<input type="hidden" name="hidPhase" value="<%=agstrPhase%>">
	<input type="hidden" name="hidFileNmOld" value="<%=agstrOshirase(12,0)%>">
	<input type="hidden" name="hidFileRealOld" value="<%=agstrOshirase(13,0)%>">
	<input type="hidden" name="hidFileNm" value="<%=agstrOshirase(12,0)%>">
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">
	<input type="hidden" name="hidHoziJouken" value="<%=agstrHoziJouken%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↓-->
	<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
	<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
	<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
	<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
	<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
	<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
	<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
	<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
	<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
	<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
	<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
	<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
	<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
	<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
	<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
	<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↑-->
	
	<% if CStr(Request("hidDtlFlg")) = "1" then 'TOP明細からの遷移%>
		<input type="hidden" name="hidListPhase" value="0">
	<% else %>
		<input type="hidden" name="hidListPhase" value="9">
	<% end if %>
</form>
<form action="toukou.asp" method="post" id="frmCheck" name="frmCheck" target="_parent">
	<!--投稿先設定件数-->
	<%
	redim xData2(3)
	xData2(0) = 0
	xData2(1) = 0
	xData2(2) = 0
	xData2(3) = 0
	for xIdx = 0 to agintToukousakiCnt - 1
		select case CStr(agstrToukousaki(0,xIdx))
		case 2
			xData2(0) = agstrToukousaki(1,xIdx)
		case 3
			xData2(1) = agstrToukousaki(1,xIdx)
		case 4
			xData2(2) = agstrToukousaki(1,xIdx)
		case 5
			xData2(3) = agstrToukousaki(1,xIdx)
		end select
	next
	%>
	<input type="hidden" name="hidToukousakiRiyou" value=<%=xData2(0)%>>
	<input type="hidden" name="hidToukousakiKigyou" value=<%=xData2(1)%>>
	<input type="hidden" name="hidToukousakiMenu" value=<%=xData2(2)%>>
	<input type="hidden" name="hidToukousakiUser" value=<%=xData2(3)%>>
</form>
</table>
<br>
<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
	<tr>
		<% if CStr(agstrPhase) = "1" then %>
		<td align="right" width="40%">
            <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
            onclick="if(afChkToukou()){afKakunin();}">
		</td>
		<td width="5%"></td>
		<td align="center" width="10%">				
            <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
		</td>
		<td width="5%"></td>
		<td align="left" width="40%">				
            <img src="../Image/button/fukusha.gif" name="Return" value="複写登録" style="cursor:pointer;" alt="複写登録"
            onclick="frmToukou.hidPhase.value=6;frmToukou.action='toukou.asp';frmToukou.submit();" WIDTH="85" HEIGHT="27">
		</td>
		<% else %>
		<td align="right" width="47%">
            <img src="../Image/button/kakunin.gif" name="Send" value="内容確認" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="内容確認"
            onclick="if(afChkToukou()){afKakunin();}">
		</td>
		<td width="6%"></td>
		<td align="left" width="47%">				
            <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="if(afAskExit()){frmBack.submit();}" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
		</td>
		<input type="hidden" name="hidHoziJouken" value="<%=agstrHoziJouken%>">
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
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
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


