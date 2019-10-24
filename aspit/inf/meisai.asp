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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細処理
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/09 Rev 9.8.27 新規作成  by M.Iiduka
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
Dim agstrYear               'システム日付(年)
Dim agstrMonth              'システム日付(月)
Dim agstrDay                'システム日付(日)
Dim agstrYear2              'システム日付(年)2
Dim agstrMonth2             'システム日付(月)2
Dim agstrDay2               'システム日付(日)2

Dim agstrCategory()		    'お知らせカテゴリ配列
Dim agintCategoryCnt		'お知らせカテゴリ数
Dim agstrOshirase()		    'お知らせ配列
Dim agintOshiraseCnt		'お知らせ数

Dim agstrToukousaki()		'投稿先選択配列
Dim agintToukousakiCnt		'投稿先選択配列数
Dim agstrToukousakiResult   '投稿先選択結果

Dim agstrToukouNo()		    '投稿番号配列
Dim agintToukouNoCnt		'投稿番号配列数
Dim agstrToukouNoResult     '投稿番号結果

Dim agstrUploadFile()		'ファイル情報配列
Dim agintUploadFileCnt		'ファイル情報数
Dim agstrImageFlg           '画像ファイルフラグ(1:画像ファイル)
Dim agstrPdfFlg             'PDFファイルフラグ(1:PDFファイル)

Dim agstrPhase              'フェーズ
Dim agstrToukouNumber       '投稿番号
Dim agstrHoziJouken         '保持条件

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	agstrPhase = Request("hidPhase")
	agstrToukouNumber = Request("hidToukouNo")
	agstrHoziJouken = Replace(Request("hidHoziJouken"),"％","%")

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(meisai.asp):データベース接続エラー " &  err.Description, "Error","inf")
		call asErrorHTML(99)
		exit sub
	end if
	
	if CStr(Request("hidDtlFlg")) = "1" then 'TOP明細からの遷移
		agstrPhase = 1
	end if
	
	select case CStr(agstrPhase)
	case "1","3" '一覧からの遷移、次へ・前へ
		'お知らせマスタ情報取得
		if not afGetOshiraseData() then exit sub
		'お知らせマスタ情報取得（ファイル）
		if not afGetOshiraseFileData() then exit sub
		'投稿先情報取得
		if not afGetDataToukousaki() then exit sub
		'投稿番号配列取得
		if not afGetToukouNo() then exit sub	
	case "2" '削除
		'お知らせデータ削除
		if not afDeleteOshiraseData() then exit sub
		'結果画面表示
		call asErrorHTML(2)
		exit sub
	end select
	
	'登録画面表示
	call asHTML()
	
End Sub
%>
<%
Function afGetDataToukousaki()
'************************************************************************
'*  関数名　　: Function afGetDataToukousaki() 
'*  版数　　　: 001
'*  機能概要　: 投稿先情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/09 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetDataToukousaki = false

	'【SQL】
	select case CStr(agstrOshirase(10,0))
	case 2
		xSql = "SELECT M_お知らせ投稿先.利用区分 FROM M_お知らせ投稿先 "
	case 3
		xSql = "SELECT convert(varchar,M_お知らせ投稿先.企業CD) + ':'"
		xSql = xSql & " + CASE WHEN M_お知らせ投稿先.企業区分=3 THEN convert(varchar,M_企業.企業名称) ELSE "
		xSql = xSql & " (CASE WHEN M_お知らせ投稿先.企業区分=2 THEN convert(varchar,M_仕入先.仕入先名称) ELSE convert(varchar,M_メーカー.メーカー名称) END) END "
		xSql = xSql & "FROM M_お知らせ投稿先 "
		xSql = xSql & "LEFT JOIN M_企業 ON M_お知らせ投稿先.企業CD = M_企業.企業CD "
		xSql = xSql & "LEFT JOIN M_仕入先 ON M_お知らせ投稿先.企業CD = M_仕入先.仕入先CD "
		xSql = xSql & "LEFT JOIN M_メーカー ON M_お知らせ投稿先.企業CD = M_メーカー.ASPITメーカーCD "
	case 4
		xSql = "SELECT convert(varchar,M_お知らせ投稿先.ﾒﾆｭｰ番号) + ':' + convert(varchar,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名) FROM M_お知らせ投稿先 "
		xSql = xSql & "LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ ON M_お知らせ投稿先.ﾒﾆｭｰ番号 = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
	case 5
		xSql = "SELECT convert(varchar,M_お知らせ投稿先.企業CD) + ':' + convert(varchar,M_お知らせ投稿先.店舗CD) + ':'"
		xSql = xSql & "+ convert(varchar,CASE WHEN isnull(M_ユーザ.ユーザ名,'') = '' THEN isnull(M_ユーザ.企業名称,'') + ' ' + isnull(M_ユーザ.店舗名称,'') ELSE M_ユーザ.ユーザ名 END) "
		xSql = xSql & "FROM M_お知らせ投稿先 "
		xSql = xSql & "LEFT JOIN M_ユーザ ON M_お知らせ投稿先.ユーザID = M_ユーザ.ユーザID "
		xSql = xSql & "AND M_お知らせ投稿先.企業CD = M_ユーザ.企業CD "
		xSql = xSql & "AND M_お知らせ投稿先.店舗CD = M_ユーザ.店舗CD "
	case else
		xSql = "SELECT * FROM M_お知らせ投稿先 "
	end select
	xSql = xSql & "WHERE 投稿番号='" & agstrToukouNumber & "' "
	select case CStr(agstrOshirase(10,0))
	case 2
		xSql = xSql & "ORDER BY M_お知らせ投稿先.利用区分"
	case 3
		xSql = xSql & "ORDER BY M_お知らせ投稿先.企業区分,M_お知らせ投稿先.企業CD"
	case 4
		xSql = xSql & "ORDER BY M_お知らせ投稿先.ﾒﾆｭｰ番号 "	
	case 5
		xSql = xSql & "ORDER BY M_お知らせ投稿先.企業CD,M_お知らせ投稿先.店舗CD"
	end select

	agstrToukousakiResult = cfMkArraySearchData(xSql,agintToukousakiCnt,agstrToukousaki,false)
	select case agstrToukousakiResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetDataToukousaki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		exit function
	end select

	afGetDataToukousaki = true

End Function
%>
<%
Function afGetOshiraseFileData()
'************************************************************************
'*  関数名　　: Function afGetOshiraseFileData() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xFileNm
Dim xIdx

	afGetOshiraseFileData = false

	'【SQL】
	xSql = "SELECT isnull(ファイル名1K,''),isnull(ファイル名1,'') FROM MP_お知らせ "
	xSql = xSql & "WHERE 投稿番号='" & agstrToukouNumber & "' "
	xSql = xSql & "AND isnull(ファイル名1K,'') <> '' "
	select case cfMkArraySearchData(xSql,agintUploadFileCnt,agstrUploadFile,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetOshiraseFileData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintUploadFileCnt = 0
		redim agstrUploadFile(1,0)
		agstrUploadFile(0,0) = ""
		agstrUploadFile(1,0) = ""
	case SQL_SUCCESS
		for xIdx = 0 to Len(agstrUploadFile(0,0)) - 1 
			if CStr(mid(agstrUploadFile(0,0),Len(agstrUploadFile(0,0))-xIdx,1))="." then
				exit for
			end if
			xFileNm = mid(agstrUploadFile(0,0),Len(agstrUploadFile(0,0))-xIdx,1) & xFileNm
		next
		agstrImageFlg = 0
		agstrPdfFlg = 0
		for xIdx = 0 to UBound(agarrPouUpFileExtentionsImage)
			if LCase(agarrPouUpFileExtentionsImage(xIdx))=LCase(xFileNm) then 
				agstrImageFlg = 1 '画像ファイル
				exit for
			end if
		next
		for xIdx = 0 to UBound(agarrPouUpFileExtentionsPdf)
			if LCase(agarrPouUpFileExtentionsPdf(xIdx))=LCase(xFileNm) then 
				agstrPdfFlg = 1 'PDFファイル
				exit for
			end if
		next
		if Trim(CStr(agstrUploadFile(1,0))) <> "" then '旧ファイル形式
			agstrImageFlg = 0
			agstrPdfFlg = 0
		end if
	end select

	afGetOshiraseFileData = true

End Function
%>
<%
Function afGetToukouNo()
'************************************************************************
'*  関数名　　: Function afGetToukouNo() 
'*  版数　　　: 001
'*  機能概要　: 投稿番号取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/09 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetToukouNo = false

	'【SQL】
	xSql = "SELECT row_number() over(order by 掲載開始日,更新日付),投稿番号 FROM MP_お知らせ "
	xSql = xSql & " WHERE LEFT(投稿番号,3) = 'OSI'"
	'管理者でない場合
	if Session("ComType") <> 1 then
		xSql = xSql & " AND 投稿番号 IN ("
		xSql = xSql & "SELECT MP_お知らせ.投稿番号 FROM MP_お知らせ WHERE 投稿対象区分 = 1 "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=2 AND M_お知らせ投稿先.利用区分 = " & Session("ComType") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		if CStr(Session("ComType")) = "4" then '店舗ログイン時は企業区分=3として検索
			xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=3 AND M_お知らせ投稿先.企業区分 = 3 "
		else
			xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=3 AND M_お知らせ投稿先.企業区分 = " & Session("ComType") & " "
		end if
		xSql = xSql & "AND M_お知らせ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰ管理 ON M_お知らせ投稿先.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=4 AND M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		xSql = xSql & "WHERE MP_お知らせ.投稿対象区分 = 5 AND M_お知らせ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_お知らせ投稿先.店舗CD = " & Session("BrcCD") & " "
		xSql = xSql & ") "
	end if
	xSql = xSql & agstrHoziJouken

	if ((CStr(Request("hidHoziDateFromY"))="" or CStr(Request("hidHoziDateFromY"))="0") and _
			(CStr(Request("hidHoziDateToY"))="" or CStr(Request("hidHoziDateToY"))="0")) then
		xSql = xSql & " AND 掲載開始日<=convert(datetime,'" & left(cfSetDatetime(),10) & "') "
		xSql = xSql & " AND 掲載終了日 >= convert(datetime,'" & left(cfSetDatetime(),10) & "')"
	end if
		
	agstrToukouNoResult = cfMkArraySearchData(xSql,agintToukouNoCnt,agstrToukouNo,false)
	select case agstrToukouNoResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetToukouNo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		exit function
	end select

	afGetToukouNo = true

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
	
	xSql = "SELECT 掲載開始日,掲載終了日,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ,内容,isnull(ﾒｰﾙｱﾄﾞﾚｽ,''),MP_お知らせ.ｶﾃｺﾞﾘCD "
	xSql = xSql & ",isnull(重要ﾌﾗｸﾞ,0),isnull(ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ,0),isnull(ﾒｰﾙ送信ﾌﾗｸﾞ,0)"
	xSql = xSql & ",isnull(投稿対象区分,0),M_お知らせｶﾃｺﾞﾘ.ｶﾃｺﾞﾘ名称,投稿者名称,ファイル名1K,MP_お知らせ.更新日付 "
	xSql = xSql & "FROM MP_お知らせ LEFT JOIN M_お知らせｶﾃｺﾞﾘ ON MP_お知らせ.ｶﾃｺﾞﾘCD=M_お知らせｶﾃｺﾞﾘ.ｶﾃｺﾞﾘCD "
	xSql = xSql & "WHERE 投稿番号='" & agstrToukouNumber & "' "
	
	select case cfMkArraySearchData(xSql,agintOshiraseCnt,agstrOshirase,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetOshiraseData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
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

	afGetOshiraseData = true

End Function
%>
<%
Function afDeleteOshiraseData()
'************************************************************************
'*  関数名　　: Function afDeleteOshiraseData() 
'*  版数　　　: 001
'*  機能概要　: お知らせデータ削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/09 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim aplngRecCnt

on error resume next

	afDeleteOshiraseData = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'【削除】MP_お知らせ
	xSql = "DELETE FROM MP_お知らせ WHERE 投稿番号 = '" & agstrToukouNumber & "'" 

	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteOshiraseData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	'【削除】MP_お知らせ
	xSql = "DELETE FROM M_お知らせ投稿先 WHERE 投稿番号 = '" & agstrToukouNumber & "'" 

	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteOshiraseData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	objConn.CommitTrans 'コミット

	afDeleteOshiraseData = true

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
Dim xData
Dim xChecked
Dim xChecked2()
Dim xTsugiToukouNo '次投稿番号
Dim xMaeToukouNo   '前投稿番号

'前、次データ（投稿番号セット）
for xIdx=0 to agintToukouNoCnt-1 
	if CStr(agstrToukouNo(1,xIdx)) = CStr(agstrToukouNumber) then
		if CStr(agstrToukouNo(0,xIdx)) = 1 then
			xMaeToukouNo = "なし"
		else
			xMaeToukouNo = agstrToukouNo(1,CInt(agstrToukouNo(0,xIdx))-2)
		end if
		if CStr(xIdx) = CStr(agintToukouNoCnt-1) then
			xTsugiToukouNo = "なし"
		else
			xTsugiToukouNo = agstrToukouNo(1,agstrToukouNo(0,xIdx))
		end if
		exit for
	end if
next
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//削除処理実行
function afDelete()
{
	if (confirm("削除してもよろしいですか？")==true) {
		frmMeisai.hidPhase.value=2;
		frmMeisai.hidDtlFlg.value=0;
		frmMeisai.action="meisai.asp";
		frmMeisai.submit();
	}
}
//修正処理実行
function afUpdate()
{
	frmMeisai.hidPhase.value=1;
	frmMeisai.action="toukou.asp";
	frmMeisai.submit();
}
//次へ前へ
function afSenni(xToukouNo)
{
	frmMeisai.hidPhase.value=3;
	frmMeisai.hidToukouNo.value=xToukouNo;
	frmMeisai.action="meisai.asp";
	frmMeisai.submit();
}

var subWin;
//詳細画面ﾎﾟｯﾌﾟｱｯﾌﾟ
function afjDetailPopUp(){

<%Select Case Cstr(Trim(Session("LogonDevice")))%>
	<%Case G_CON_IPAD,G_CON_IPHONE%>
	//iPad・iPhoneﾛｸﾞｵﾝ時は全ﾌｧｲﾙをﾎﾟｯﾌﾟｱｯﾌﾟ表示
		if (frmDownLoad.hidImageFlg.value=='1' || frmDownLoad.hidPdfFlg.value=='1'){
			//画像系ﾎﾟｯﾌﾟｱｯﾌﾟ
			asjCloseWindow();	
			var option
			option = 'width=850,status=0,resizable=1';
			option = option + ',toolbar=0,scrollbars=1';
			option = option + ',location=0,menubar=0,directories=0';

			subWin = window.open('','subWin',option);
			frmDownLoad.target="subWin"
		}
		frmDownLoad.submit();
	<%Case Else%>
		if (frmDownLoad.hidImageFlg.value=='1' || frmDownLoad.hidPdfFlg.value=='1'){
			//画像系ﾎﾟｯﾌﾟｱｯﾌﾟ
			asjCloseWindow();	
			var option
			option = 'width=850,status=0,resizable=1';
			option = option + ',toolbar=0,scrollbars=1';
			option = option + ',location=0,menubar=0,directories=0';

			subWin = window.open('','subWin',option);
			frmDownLoad.target="subWin"
		}else{
			//画像以外ダウンロード
			frmDownLoad.target="_self"
		}
		frmDownLoad.submit();
<%End Select%>
}

//サブウィンドウクローズ
function asjCloseWindow(){
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}	
}
//-->
</script>

<body onunload="asjCloseWindow();" style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750px">
	<tr><td>
	<img Src="../image/header/aspit-osi-dtl.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<td width="20px">&nbsp;</td>
			<form action="../portal/default.asp" method="post" name="frmTop" target="_parent">
			<td width="730px" align="left">	
				<img src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85" alt="TOPへ戻る" 
				onclick="frmTop.submit();" style="cursor:pointer;">
			</td>
			</form>
		</tr>
	</table>
	</td></tr>
</table>
<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
	<tr>
		<td width="20px"></td>
		<form action="default.asp" method="post" name="frmBack" target="_parent">
		<% if CStr(Request("hidDtlFlg")) = "1" then 'TOP明細からの遷移%>
			<input type="hidden" name="hidListPhase" value="0">
		<% else %>
			<input type="hidden" name="hidListPhase" value="9">
		<% end if %>
			<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
			<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
			<input type="hidden" name="hidHoziJouken" value="<%=Replace(agstrHoziJouken,"%","％")%>">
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
		</form>
		<td align="left" width="280px">				
            <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="frmBack.submit();" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
		</td>
		<td align="left" width="100px">
			<% if CStr(xMaeToukouNo) = "なし" then %>
				&nbsp;
			<% else %>	
				<img src="../Image/button/front.gif" name="Return" value="前へ" onclick="afSenni('<%=xMaeToukouNo%>');" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="前へ">
			<% end if %>	
		</td>
		<td align="left" width="150px">
			<% if CStr(xTsugiToukouNo) = "なし" then %>
				&nbsp;
			<% else %>				
				<img src="../Image/button/next.gif" name="Return" value="次へ" onclick="afSenni('<%=xTsugiToukouNo%>');" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="次へ">
			<% end if %>	
		</td>
		<% if Session("ComType") = 1 then '管理者のみ表示 %>
		<td align="left" width="100px">				
            <img src="../Image/button/shuusei.gif" name="Return" value="修正" onclick="afUpdate();" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="修正">
		</td>
		<td align="left" width="100px">				
            <img src="../Image/button/delete.gif" name="Return" value="削除" onclick="afDelete();" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="削除">
		</td>
		<% else %>
		<td align="left" width="200px">&nbsp;</td>
		<% end if %>
	</tr>
</table>
<br>
<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
	<tr>
		<td width="500px" align="center" style="color='purple'">
		<% if CStr(agstrOshirase(5,0))<>"" then %>
			投稿者：<%=agstrOshirase(12,0)%>＜<a href="Mailto:%20<%=agstrOshirase(5,0)%>"><%=agstrOshirase(5,0)%></a>＞
		<% else %>
			投稿者：<%=agstrOshirase(12,0)%>
		<% end if %>
		</td>
		<td width="250px" align="center" style="color='purple'">
		投稿日：<%=format(agstrOshirase(14,0),"yyyy年mm月dd日 hh時nn分")%>
		</td>
	</tr>
</table>
<table width="750px" cellspacing="20" border="0">
<form action="meisai.asp" method="post" id="frmMeisai" name="frmMeisai" target="_parent">
	<!-- カテゴリ -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/category.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="660px" align="left"><%=agstrOshirase(11,0)%></td>
        </tr>
    </table>
    </td></tr>
	<!-- タイトル -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/title.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="660px" align="left">
			<% if CStr(agstrOshirase(7,0))="1" then %>
			<img src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16">
			<% end if %>
			<%=agstrOshirase(2,0)%>
		</td>
		</td></tr>
    </table>
    </td></tr>
    <% if Session("ComType") = 1 then '管理者のみ表示 %>
	<!-- ポップアップ -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/popup.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="660px" align="left">
			<% if CStr(agstrOshirase(8,0))="1" then %>
			する
			<% else %>
			しない
			<% end if %>
		</td>
		</td></tr>
    </table>
    </td></tr>
    <% end if %>
	<!-- 概要 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/gaiyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="660px" align="left">
 		<% 
 		Dim xGaiyou
 		xGaiyou=Replace(agstrOshirase(3,0),vbCrLf,"<br>")%>
 		<%=xGaiyou%>
		</td>
        </tr>
    </table>
    </td></tr>
	<!-- 内容 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/naiyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="660px" align="left">
 		<% 
 		Dim xNaiyou
 		xNaiyou=Replace(agstrOshirase(4,0),vbCrLf,"<br>")%>
 		<%=xNaiyou%>
		</td>
        </tr>
    </table>
    </td></tr>
	<!-- 投稿期間 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right" valign="top"><img Src="../image/midashi/toukoukikan.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
	  	<td width="660px" align="left">
	  	<%=agstrYear%>年<%=agstrMonth%>月<%=agstrDay%>日 ～ 
	  	<%=agstrYear2%>年<%=agstrMonth2%>月<%=agstrDay2%>日</td>
	    </tr>
    </table>
    </td></tr>
	<!-- 添付ファイル -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
        <% if Trim(CStr(agstrUploadFile(1,0))) = "" then '新ファイル形式の場合 %>
			<% if CInt(agintUploadFileCnt) > 0 then %>
				<td width="660px" align="left">
					<a href="javascript:afjDetailPopUp();"><%=agstrUploadFile(0,0)%></a>
				</td>
			<% else %>
				<td width="660px" align="left">&nbsp;</td>
			<% end if %>     
        <% else %>
			<td width="660px" align="left">
				<a href="javascript:frmDownLoad.hidOldFlg.value=1;afjDetailPopUp();"><%=agstrUploadFile(0,0)%></a>
			</td>
		<% end if %>
        </tr>
    </table>
    </td></tr>
    <% if Session("ComType") = 1 then '管理者のみ表示 %>
	<!-- 投稿対象 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="85px" align="right"><img Src="../image/midashi/toukoutaishou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="660px" align="left">
		<% select case CStr(agstrOshirase(10,0)) %>
		<% case "1" %>
			全利用者
		<% case "2" %>
			利用区分選択投稿
		<% case "3" %>
			企業選択投稿
		<% case "4" %>
			メニュー選択投稿
		<% case "5" %>
			ユーザ選択投稿
		<% end select %>
		<% if CStr(agstrOshirase(9,0))="1" then %>
			（投稿先へメール送信済み）
		<% end if %>
		</td>
        </tr>
        <tr>
  		<% if CInt(agintToukousakiCnt) <> 0 then %>
			<td width="100px" align="left" colspan="2">&nbsp;</td>
			<td width="660px">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
							<select name="selColumn" style="WIDTH: 380px" multiple size="3">,
							<%	for xIdx=0 to agintToukousakiCnt-1 %>
								<% if CStr(agstrOshirase(10,0)) = "2" then
										select case CStr(agstrToukousaki(0,xIdx))
										case "1"
											xData = agstrToukousaki(0,xIdx) & ":ASPIT管理者"
										case "2"
											xData = agstrToukousaki(0,xIdx) & ":取引先"
										case "3"
											xData = agstrToukousaki(0,xIdx) & ":外食企業本部"
										case "4"
											xData = agstrToukousaki(0,xIdx) & ":外食企業本部・店舗"
										case "6"
											xData = agstrToukousaki(0,xIdx) & ":メーカー"
										end select
								   else
										xData = agstrToukousaki(0,xIdx)
								   end if%>
								<option value="<% = agstrToukousaki(0,xIdx)%>"><% = xData%></option>
							<%	next%>
							</select>
						</td>
					</tr>
				</table>
			</td>
	     </tr>
		<% end if %>
    </table>
    </td></tr>
    <% end if %>
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidPhase" value="<%=agstrPhase%>">
	<input type="hidden" name="hidToukouNo" value="<%=agstrToukouNumber%>">
	<input type="hidden" name="hidDtlFlg" value="<%=Request("hidDtlFlg")%>">
	<input type="hidden" name="hidHoziJouken" value="<%=Replace(agstrHoziJouken,"%","％")%>">
	<input type="hidden" name="hidListPhase" value="9">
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
</form>
<%'ファイルダウンロード用FORM%>
<form action="filedownload.asp" method="POST" name="frmDownLoad" target="subWin" onsubmit="return false">
	<input type="hidden" name="hidImageFlg" value=<%=agstrImageFlg%>>
	<input type="hidden" name="hidPdfFlg" value=<%=agstrPdfFlg%>>
	<input type="hidden" name="hidToukouNo" value="<%=agstrToukouNumber%>">
	<input type="hidden" name="hidFileNm" value="<%=agstrUploadFile(0,0)%>">
	<input type="hidden" name="hidFileNmOld" value="<%=agstrUploadFile(0,0)%>">
	<input type="hidden" name="hidFileRealOld" value="<%=Trim(agstrUploadFile(1,0))%>">
	<input type="hidden" name="hidGamenFlg" value=0><%'明細画面%>
	<input type="hidden" name="hidOldFlg" value=0>
</form>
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
'*  更新履歴　: 2009/09/07 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim apstrMsg

	select case apintError
	case 2
		apstrMsg = "削除が正常に完了しました"
	case 999
		apstrMsg = "データベース接続に失敗しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<body style="margin:0px;">
	<table width="750px" cellspacing="0" cellpadding="0" border="0"><tr><td>
		<table cellspacing="0" cellpadding="0" border="0" width="500px">
			<tr><td>
			<img Src="../image/header/OSI-AS-I.gif" WIDTH="776" HEIGHT="55">
			</td></tr>
			<tr><td width="100%">&nbsp;</td></tr>
			<tr><td>
			<table width="500px" border="0" cellspacing="0" cellpadding="0"> 
				<tr>
					<td width="10px">&nbsp;</td>
					<form action="../portal/default.asp" method="post" name="frmTop" target="_parent">
					<td width="490px" align="left">	
						<img Src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85" onclick="frmTop.submit();" style="cursor:pointer;">
					</td>
					</form>
				</tr>
			</table>
			</td></tr>
		</table>
		</td></tr>
		<tr><td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		<tr><td>&nbsp;</td></tr>
		<tr>
			<form action="default.asp" method="post" name="frmBack" target="_parent">
			<td align="center">				
				<img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="frmBack.submit();" WIDTH="85" HEIGHT="27" style="cursor:pointer;" alt="一覧へ">
			</td>
			<% if CStr(Request("hidDtlFlg")) = "1" then 'TOP明細からの遷移%>
				<input type="hidden" name="hidListPhase" value="0">
			<% else %>	
				<input type="hidden" name="hidListPhase" value="9">
			<% end if %>
			<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
			<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
			<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
			<input type="hidden" name="hidListPhase" value="<%=Request("hidListPhase")%>">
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
			</form>
		</tr>
		</table>
		</td></tr>
	</body>
	
	</html>
	<% 

End sub
%>

