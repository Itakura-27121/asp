<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/quaritycommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : service/apply.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 申し込み処理 + 結果表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm)
{
	vImg.src="../image/" + vNm + ".gif"
}

function afjClkBack(){

	frmBack.submit();
}
-->
</script>
</head>
<%
	
	Dim apstrSysDate_work
	Dim apstrSysDate	
	Dim apstrSessionId
	
	Dim	aplngSlipNo
	Dim	aplngCustomerCd
	Dim	apstrCustomerNm
	Dim	apstrCustomerComNm
	Dim	apStrTantoSubject
	Dim	apStrCustomerSubject
	Dim	apStrTantoSign
	Dim	apStrCustomerSign	
	Dim apstrPassword

	Dim apstrCustomer()
	Dim apintCustomer
	Dim apstrDelivery()
	Dim apintDeliveryCnt
	Dim apstrService()
	Dim apintServiceCnt
	
	Dim apintDaiBunrui
	Dim apintChuBunrui
	Dim apintPhase
	Dim apintUpdateFlg
		
	Dim apintErrorFlg 
	Dim apintHyojiFlg

	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate_work = request("hidSysDate")
	apstrSysDate = cfSetDateTime()
	apstrSessionId = Session.SessionID 
		
	'トランザクション開始
	objConn.BeginTrans	

	'M_品質管理の更新（ロック）＋情報取得
	if afGetMasterData() = false then
		objConn.RollbackTrans 'ロールバック
		exit sub
	end if

	'ワークから実テーブルに登録
	if afWorkToReal() = false then
		objConn.RollbackTrans 'ロールバック
		exit sub
	end if		

	'コミット
	objConn.CommitTrans 

	'メール送信
	if afSendMail() = false then
		exit sub
	end if	
	
	'HTML作成
	call asEditHtml
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetMasterData()
'************************************************************************
'*  関数名　　: afGetMasterData() 
'*  機能概要　: M_品質管理の更新（ロック）＋情報取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
	afGetMasterData = false
	
	on error resume next 
	
	'M_品質管理の更新（ロック）	
	xSql = "update M_品質管理 set" 
	xSql = xSql & " 依頼伝票番号=依頼伝票番号+1"
	if trim(request("hidCustomerCd")) = "" then
		xSql = xSql & ",顧客管理番号=顧客管理番号+1"
	end if
	xSql = xSql & " where REC_KEY=1"
	
	objConn.EXECUTE xSql
	
	if err <> 0 then
		call csOutputLogTxt(err.number, "afGetMasterData(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function	
	end if
	
	'データ取得
	xSql = "select 依頼伝票番号,"
	if trim(request("hidCustomerCd")) = "" then
		xSql = xSql & "顧客管理番号,"
	else
		xSql = xSql & "'" & trim(request("hidCustomerCd")) & "',"
	end if 
	xSql = xSql & " 担当申込みSubject,顧客申込みSubject,顧客申込み署名 "
	xSql = xSql & " from M_品質管理"
	xSql = xSql & " where REC_KEY=1"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetMasterData(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("品質管理マスタにデータがありません（管理者にお問い合わせください）")
	case SQL_SUCCESS
		aplngSlipNo = xTemp(0,0)
		aplngCustomerCd = xTemp(1,0)
		apStrTantoSubject = xTemp(2,0)
		apStrCustomerSubject = xTemp(3,0)
		apStrCustomerSign = xTemp(4,0)
	
	end select	
	
	afGetMasterData = true
end function
%>
<%
function afWorkToReal()
'************************************************************************
'*  関数名　　: afWorkToReal() 
'*  機能概要　: ワークから実テーブルに登録
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xPassWord()
	afWorkToReal = false
	
	on error resume next 

	'★顧客　既存
	if trim(request("hidCustomerCd")) <> "" then
		'ﾊﾟｽﾜｰﾄﾞ以外UPDATE
		xSql= "update M_品質管理顧客 set "
		xSql = xSql & "顧客CD=WM_品質管理顧客.顧客CD,"
		xSql = xSql & "会社名=WM_品質管理顧客.会社名,"
		xSql = xSql & "会社名ｶﾅ=WM_品質管理顧客.会社名ｶﾅ,"
		xSql = xSql & "郵便番号=WM_品質管理顧客.郵便番号,"
		xSql = xSql & "都道府県=WM_品質管理顧客.都道府県,"
		xSql = xSql & "住所1=WM_品質管理顧客.住所1,"
		xSql = xSql & "住所2=WM_品質管理顧客.住所2,"
		xSql = xSql & "ﾒｰﾙｱﾄﾞﾚｽ=WM_品質管理顧客.ﾒｰﾙｱﾄﾞﾚｽ,"
		xSql = xSql & "TEL=WM_品質管理顧客.TEL,"
		xSql = xSql & "FAX=WM_品質管理顧客.FAX,"
		xSql = xSql & "担当者名=WM_品質管理顧客.担当者名,"
		xSql = xSql & "所属=WM_品質管理顧客.所属,"
		xSql = xSql & "役職=WM_品質管理顧客.役職,"
		xSql = xSql & "請求先ﾌﾗｸﾞ=WM_品質管理顧客.請求先ﾌﾗｸﾞ,"
		xSql = xSql & "請求先=WM_品質管理顧客.請求先,"
		xSql = xSql & "ﾕｰｻﾞID='',"
		xSql = xSql & "更新日付='' "
		xSql = xSql & "from (select * from WM_品質管理顧客 "
		xSql = xSql & "      where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "        and 作成日時='" & apstrSysDate_work & "') WM_品質管理顧客 "
		xSql = xSql & "where M_品質管理顧客.顧客CD='" & aplngCustomerCd & "'"
	
		objConn.EXECUTE xSql
	
		if err <> 0 then
			call csOutputLogTxt(err.number, "afWorkToReal(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit function	
		end if
	else
	
	'★顧客　新規
		'仮パスワード生成
		apstrPassword = csCreatePassword(5)
		
		xSql = "insert into M_品質管理顧客 ("
		xSql = xSql & "顧客CD,ﾊﾟｽﾜｰﾄﾞ,会社名,会社名ｶﾅ,郵便番号,都道府県,"	
		xSql = xSql & "住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,請求先ﾌﾗｸﾞ,請求先,"
		xSql = xSql & "ﾕｰｻﾞID,更新日付) select "
		xSql = xSql & "'" & aplngCustomerCd & "',"
		xSql = xSql & "'" & apstrPassword & "' as ﾊﾟｽﾜｰﾄﾞ," 	
		xSql = xSql & "会社名,会社名ｶﾅ,郵便番号,都道府県,"
		xSql = xSql & "住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,請求先ﾌﾗｸﾞ,請求先,"
		xSql = xSql & "'','" & apstrSysDate & "' "
		xSql = xSql & "from WM_品質管理顧客 "
		xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "  and 作成日時='" & apstrSysDate_work & "'"
	
		objConn.EXECUTE xSql

		if err <> 0 then
			call csOutputLogTxt(err.number, "afWorkToReal(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit function	
		end if	
	end if

	'★品質管理依頼
	xSql = "insert into BZ_品質管理依頼 ("
	xSql = xSql & "依頼伝票番号,顧客CD,受付日,"
	xSql = xSql & "依頼目的,依頼目的備考,希望納期日,希望納期時間,結果速報,検査証発送,"
	xSql = xSql & "検査証発送備考,検査証発送着日,検査証発行単位,検査証発行単位備考,発行部数,備考,遷移元URL,"	
	xSql = xSql & "ﾕｰｻﾞID,更新日付) select "
	xSql = xSql & aplngSlipNo & ",'" & aplngCustomerCd & "',受付日,"	
	xSql = xSql & "依頼目的,依頼目的備考,希望納期日,希望納期時間,結果速報,検査証発送,"
	xSql = xSql & "検査証発送備考,検査証発送着日,検査証発行単位,検査証発行単位備考,発行部数,備考,'" &  request("hidRef") & "',"
	xSql = xSql & "'','" & apstrSysDate & "' "
	xSql = xSql & "from WBZ_品質管理依頼 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate_work & "'"
	
	objConn.EXECUTE xSql	
	
	if err <> 0 then
		call csOutputLogTxt(err.number, "afWorkToReal(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function	
	end if		

	'★品質管理依頼商品
	xSql = "insert into BZ_品質管理依頼商品 ("
	xSql = xSql & "依頼伝票番号,検査ﾌﾗｸﾞ,連番,商品名,ﾒｰｶｰ,備考,試料状態,試料返却,要望内容,概算見積,"
	xSql = xSql & "ﾕｰｻﾞID,更新日付) select "
	xSql = xSql & aplngSlipNo & ",検査ﾌﾗｸﾞ,連番,商品名,ﾒｰｶｰ,備考,試料状態,試料返却,要望内容,概算見積,"
	xSql = xSql & "'','" & apstrSysDate & "' "
	xSql = xSql & "from WBZ_品質管理依頼商品 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate_work & "'"
	
	objConn.EXECUTE xSql	
	
	if err <> 0 then
		call csOutputLogTxt(err.number, "afWorkToReal(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function	
	end if		

	'★品質管理依頼明細
	xSql = "insert into BZ_品質管理依頼明細 ("
	xSql = xSql & "依頼伝票番号,検査ﾌﾗｸﾞ,連番,小分類CD,ﾕｰｻﾞID,更新日付"
	xSql = xSql & ") select "
	xSql = xSql & aplngSlipNo & ",検査ﾌﾗｸﾞ,連番,小分類CD,"
	xSql = xSql & "'','" & apstrSysDate & "' "
	xSql = xSql & "from WBZ_品質管理依頼明細 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate_work & "'"
	
	objConn.EXECUTE xSql	
	
	if err <> 0 then
		call csOutputLogTxt(err.number, "afWorkToReal(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function	
	end if	
	afWorkToReal = true

end function
%>
<%
function afSendMail()
'************************************************************************
'*  関数名　　: afSendMail() 
'*  機能概要　: メール送信
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xResult
Dim objBASP
Dim xBody
Dim xSubjectToho
Dim xSubjectCustomer
Dim xSignature
Dim xSql
Dim xBodyToho
Dim xBodyCustomer
Dim xIdx
Dim xMailToho
Dim xCnt
Dim xTemp()
Dim xCustomer()
Dim xDelivery()
Dim xService()
Dim xSyoBunrui
Dim xOldKey

	afSendMail = false 
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'★品質管理マスタより情報取得
	xSql = "select 担当申込みSubject,顧客申込みSubject,顧客申込み署名 from M_品質管理 "
	xSql = xSql & "where Rec_Key=1 "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afSendMail(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function 
	case SQL_DATA_NONE
		call asEditErrorHtml("品質管理マスタが登録されていません（管理者にお問い合わせください）")
		exit function 
	case SQL_SUCCESS
		xSubjectToho=xTemp(0,0)
		xSubjectCustomer=xTemp(1,0)
		xSignature=xTemp(2,0)
	end select
	
	'★メールアドレス取得
	xSql = "select ﾒｰﾙｱﾄﾞﾚｽ from M_品質管理担当者ﾒｰﾙ "
	xSql = xSql & "where 分類CD in (2,3)"

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afSendMail(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function 
	case SQL_DATA_NONE
		call asEditErrorHtml("担当者メールマスタが登録されていません（管理者にお問い合わせください）")
		exit function 
	case SQL_SUCCESS
		'TBIZ担当者アドレス（複数指定可能）
		for xIdx = 0 to ubound(xTemp,2)
			xMailToho = xMailToho & xTemp(0,xIdx) & vbTab
		next
	end select
	
	'顧客情報取得
	xSql = "select ﾊﾟｽﾜｰﾄﾞ,会社名,会社名ｶﾅ,郵便番号,都道府県,"
	xSql = xSql & "住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,"
	xSql = xSql & "case when 請求先ﾌﾗｸﾞ=1 then '同上' else 請求先 end  "
	xSql = xSql & "from M_品質管理顧客 "
	xSql = xSql & "where 顧客CD='" & aplngCustomerCd & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xCustomer,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afSendMail(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS
		apstrCustomerNm=xCustomer(10,0)
		apstrCustomerComNm=xCustomer(1,0)
	end select

	'納品情報
	xSql = "select 依頼目的,依頼目的備考,希望納期日,希望納期時間,結果速報,検査証発送,"
	xSql = xSql & "検査証発送備考,検査証発送着日,検査証発行単位,検査証発行単位備考,発行部数,備考 "
	xSql = xSql & "from BZ_品質管理依頼 "
	xSql = xSql & "where 依頼伝票番号=" & aplngSlipNo
	
	Select Case cfMkArraySearchData(xSql,xCnt,xDelivery,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afSendMail(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS
	end select

	'検査サービス情報
	xSql = "select BZ_商品.検査ﾌﾗｸﾞ,BZ_商品.連番,商品名,ﾒｰｶｰ,BZ_商品.備考,試料状態,試料返却,"
	xSql = xSql & "要望内容,概算見積,BZ_明細.小分類CD,M_小分類.小分類名 "
	xSql = xSql & "from BZ_品質管理依頼商品 BZ_商品 "
	xSql = xSql & "left join BZ_品質管理依頼明細 BZ_明細"
	xSql = xSql & "  on BZ_商品.依頼伝票番号=BZ_明細.依頼伝票番号"
	xSql = xSql & "  and BZ_商品.検査ﾌﾗｸﾞ=BZ_明細.検査ﾌﾗｸﾞ"
	xSql = xSql & "  and BZ_商品.連番=BZ_明細.連番 "
	xSql = xSql & "left join M_品質管理小分類 M_小分類"
	xSql = xSql & "  on BZ_明細.小分類CD=M_小分類.小分類CD "
	xSql = xSql & "where BZ_商品.依頼伝票番号=" & aplngSlipNo & " "
	xSql = xSql & "order by BZ_商品.検査ﾌﾗｸﾞ,BZ_商品.連番,M_小分類.小分類CD"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xService,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afSendMail(apply.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS
	end select	
	
	
	'★本文作成（共通部）
	xBody = "<お申し込み内容>" & vbCrlf
	xBody = xBody & vbCrlf
	'お客様情報
	xBody = xBody & "▼お客様情報 " & vbCrlf
 	xBody = xBody & vbCrlf
	xBody = xBody & "[お客様番号]  " & aplngCustomerCd & vbCrlf
	xBody = xBody & "[会社名]  " & xCustomer(1,0) & vbCrlf
	xBody = xBody & "[会社名カナ]  " & xCustomer(2,0) & vbCrlf
	xBody = xBody & "[郵便番号]  " & xCustomer(3,0) & vbCrlf
	xBody = xBody & "[所在地]  " & xCustomer(4,0) & xCustomer(5,0)& xCustomer(6,0) & vbCrlf
	xBody = xBody & "[メールアドレス]  " & xCustomer(7,0) & vbCrlf
	xBody = xBody & "[TEL]  " & xCustomer(8,0) & vbCrlf
	xBody = xBody & "[FAX]  " & xCustomer(9,0) & vbCrlf
	xBody = xBody & "[ご担当者名]  " & xCustomer(10,0) & vbCrlf
	xBody = xBody & "[ご担当者所属]  " & xCustomer(11,0) & vbCrlf
	xBody = xBody & "[ご担当者役職]  " & xCustomer(12,0) & vbCrlf
	xBody = xBody & "[ご請求先]  " & xCustomer(13,0) & vbCrlf & vbCrlf
	
	'納品情報
	xBody = xBody & "▼ご依頼情報" & vbCrlf
 	xBody = xBody & vbCrlf
	xBody = xBody & "[ご依頼目的]  " & xDelivery(0,0) & " " & xDelivery(1,0) & vbCrlf
	xBody = xBody & "[希望納期]  " & xDelivery(2,0) & " " & xDelivery(3,0) & "時"  & vbCrlf
	xBody = xBody & "[結果速報]  " & xDelivery(4,0) & vbCrlf 
	xBody = xBody & "[検査証発送]  " & xDelivery(5,0) & " " & xDelivery(6,0) & vbCrlf 
	xBody = xBody & "[検査証発送着日]  " & xDelivery(7,0) & vbCrlf 
	xBody = xBody & "[検査証発行単位]  " & xDelivery(8,0) & " " & xDelivery(9,0) & vbCrlf 
	xBody = xBody & "[検査証発行部数]  " & xDelivery(10,0) & vbCrlf & vbCrlf
	
	'依頼サービス情報
	xBody = xBody & "▼ご依頼商品・サービス内容 " & vbCrlf
 	xBody = xBody & vbCrlf
 	
 	xOldKey = xService(0,0) & xService(1,0)
	for xIdx = 0 to ubound(xService,2)
	
		'キーブレイク
		if xOldKey <> xService(0,xIdx) & xService(1,xIdx) then
			'サービス部本文編集 
			call asEditServiceBody(xService,xIdx-1,xSyoBunrui,xBody)
			
			xOldKey = xService(0,xIdx) & xService(1,xIdx)
			xSyoBunrui = ""
		end if			
		'小分類格納
		xSyoBunrui = xSyoBunrui & " 　・" & xService(9,xIdx) & " " & xService(10,xIdx) & vbCrlf
	next 		
	'サービス部本文編集 
	call asEditServiceBody(xService,ubound(xService,2),xSyoBunrui,xBody)

	xBody = xBody & "▼その他情報" & vbCrlf
	xBody = xBody & "[備考]  " & xDelivery(11,0) & vbCrlf & vbCrlf
	
	'★TOHO本文
	xBodyToho = "品質管理代行サービス ご担当者様" & vbCrlf & vbCrlf
	xBodyToho = xBodyToho & "以下の通り、品質管理代行サービスの見積もり依頼を受け付けました。" & vbCrlf & vbCrlf
	xBodyToho = xBodyToho & "受付番号  [" & aplngSlipNo & "]" & vbCrlf & vbCrlf
	xBodyToho = xBodyToho & xBody   '共通本文
	xBodyToho = xBodyToho & vbCrlf & vbCrlf & "【遷移元】" & request("hidRef")
	
	'★TOHOへメール送信
	xResult = objBASP.SendMail(GCON_SERVER, xMailToho & "reply-to" & vbTab & GCON_REPLYTO, _
							   GCON_FROMMAIL, xSubjectToho, xBodyToho,"")
	xResult = objBASP.Result
	
	if xResult < 0 then
		call asEditErrorHtml("メールの送信に失敗しました。お手数ですが、再度送信してください。")
		exit function 
	end if
	
	'★お客様本文
	xBodyCustomer = agMailHeader
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & xCustomer(1,0) & "  " & xCustomer(10,0) & "様" & vbCrlf
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & "この度は、品質管理代行サービスサイトをご利用いただき" & vbCrlf
	xBodyCustomer = xBodyCustomer & "誠にありがとうございます。" & vbCrlf
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & "以下の通り、品質管理代行サービスの見積もり依頼を受け付けました。" & vbCrlf
	xBodyCustomer = xBodyCustomer & "お申し込み内容をご確認ください。" & vbCrlf & vbCrlf & vbCrlf
	xBodyCustomer = xBodyCustomer & "受付番号  [" & aplngSlipNo & "]" & vbCrlf
	xBodyCustomer = xBodyCustomer & "お客様番号[" & aplngCustomerCd & "]" & vbCrlf
	
	if trim(request("hidCustomerCd")) = "" then
		'新規顧客時
		xBodyCustomer = xBodyCustomer & "仮パスワード[" & apstrPassword & "]" & vbCrlf
		xBodyCustomer = xBodyCustomer & vbCrlf
		xBodyCustomer = xBodyCustomer & "----------------------------------------------" & vbCrlf
		xBodyCustomer = xBodyCustomer & "パスワードはご自由に変更してください。" & vbCrlf
		xBodyCustomer = xBodyCustomer & "  ⇒パスワード変更はこちら →  " & GCON_PWCHANGE_URL & vbCrlf
		xBodyCustomer = xBodyCustomer & "----------------------------------------------" & vbCrlf
		xBodyCustomer = xBodyCustomer & "----------------------------------------------" & vbCrlf
		xBodyCustomer = xBodyCustomer & "※次回お申し込みの際は、" & vbCrlf
		xBodyCustomer = xBodyCustomer & "お客様番号、パスワードをご入力頂くことにより" & vbCrlf
		xBodyCustomer = xBodyCustomer & "簡単にお申し込みができます。" & vbCrlf
		xBodyCustomer = xBodyCustomer & "----------------------------------------------" & vbCrlf
	end if	
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & xBody & vbCrlf & vbCrlf  '共通本文
	xBodyCustomer = xBodyCustomer & replace(xSignature,"$",vbCrlf) & vbCrlf & vbCrlf  '署名
	xBodyCustomer = xBodyCustomer & agMailFooter

	'★お客様へメール送信
	xResult = objBASP.SendMail(GCON_SERVER, xCustomer(7,0) & vbTab & "reply-to" & vbTab & GCON_REPLYTO, _
							   GCON_FROMMAIL, xSubjectCustomer, xBodyCustomer,"")
	xResult = objBASP.Result
	
	if xResult < 0 then
		call asEditErrorHtml("メールの送信に失敗しました。お手数ですが、再度送信してください。")
		exit function 
	end if
	
	set objBASP=nothing
	
	afSendMail = true

end function
%>
<%
sub asEditServiceBody(ByRef xService(),Byval xIdx,Byval xSyoBunrui,ByRef xBody)
'************************************************************************
'*  関数名　　: asEditServiceBody() 
'*  機能概要　: サービス情報部　本文編集
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************

	if trim(xService(0,xIdx)) = "1" then
	'検査サービス
		xBody = xBody & "○検査依頼商品" & xService(1,xIdx) & vbCrlf  
		xBody = xBody & "[商品名]  " & xService(2,xIdx) & vbCrlf  
		xBody = xBody & "[メーカー]  " & xService(3,xIdx) & vbCrlf  
		xBody = xBody & "[備考（消費賞味期限・LOT・製造日 等）]  " & xService(4,xIdx) & vbCrlf  
		xBody = xBody & "[試料状態]  " & xService(5,xIdx) & vbCrlf  
		xBody = xBody & "[試料返却]  " & xService(6,xIdx) & vbCrlf  
		xBody = xBody & "[依頼サービス]  " & vbCrlf & xSyoBunrui
		xBody = xBody & "[概算見積金額]  " & xService(8,xIdx) & "円" & vbCrlf & vbCrlf 
		
	else
	'その他サービス
		xBody = xBody & "○依頼サービス" & xService(1,xIdx) & vbCrlf  
		xBody = xBody & "[依頼サービス]  " & vbCrlf & xSyoBunrui
		xBody = xBody & "[ご要望内容]  " & xService(7,xIdx) & vbCrlf  
		xBody = xBody & "[概算見積金額]  " & xService(8,xIdx) & "円" & vbCrlf & vbCrlf 		

	end if

end sub
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<form action="main.asp" method="POST" name="frmBack" target="fraContent" onsubmit="return false">
<table align="center" height="100%">
	<tr height="100px" align="center">
		<td align="center" class="fontSuccess">
			お申し込みが完了しました。
			<br><br>
			詳細はメールにてお知らせいたします。			
			<br><br>
			ご利用ありがとうございました。
		</td>		
	</tr>	
	<tr height="100px" align="center" valign="TOP">
		<td>
			<a onclick="afjClkBack()"style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgToMain,'btnToMainOn')" onMouseOut="asjMouseEvent(imgToMain,'btnToMain')">
				<img id="imgToMain" src="../image/btnToMain.gif" width="140px" height="35px">
			</a>		
		</td>		
	</tr>
	<input type="hidden" name="hidLoginCustomerCd" value="<%=aplngCustomerCd%>">
	<input type="hidden" name="hidLoginCustomerNm" value="<%=apstrCustomerNm%>">
	<input type="hidden" name="hidLoginCustomerComNm" value="<%=apstrCustomerComNm%>">
</table>
</form>
</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml(byval vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>