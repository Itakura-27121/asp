<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : ichiranmeisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 会員情報検索結果画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/04/16 Rev 9.4.16 新規作成  by 土井
'*          　　  : 2009/09/01 Rev 9.9.1  ページジャンプ機能追加  by 清家
'*				  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　　　: 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*　　　　　　　　: Rev 11.8.9 Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*　　　　　　    : Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*                : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//利用停止･開始ボタン押下時
function afUserChkBtn(intKbn, intStart, intEnd)
{
	var apIdx;
	var apCnt;	//ﾕｰｻﾞ選択数
	//ﾕｰｻﾞ選択数チェック
	apIdx = 0;
	apCnt = 0;
	
	while (apIdx <= (intEnd - intStart)) {
		if (document.getElementsByName('RiyoChk')[apIdx].value != '0') {
			document.userdata.hidUserChkData[apCnt].value = document.getElementsByName('RiyoChk')[apIdx].value	
			apCnt++;
		}
		apIdx++;
	}

	document.userdata.hidUserChkCnt.value = apCnt	
	if (apCnt!=0) {
	    if (intKbn == 1) {
		    flag = confirm("利用停止処理を行いますか？");
		} else {
		    flag = confirm("利用開始処理を行いますか？");		
		} 
		if (flag == true){	
			document.userdata.hidUserUpdFlg.value = 'execute'
		} else {
			return false;
		}
	} else {
		alert('ユーザが選択されていません。')
		return false;
	}
	
	document.userdata.submit();
	return true;
}

//前へリンク押下時
function afUserChkPre(intKbn, intStart, intEnd)
{
	var apIdx;
	var apCnt;	//ﾕｰｻﾞ選択数
	
	if (intKbn == 0) {		//全ての場合は処理なし
		return true;
	}
	
	//ﾕｰｻﾞ選択数チェック
	apIdx = 0;
	apCnt = 0;
	while (apIdx <= (intEnd - intStart)) {
		if (document.getElementsByName('RiyoChk')[apIdx].value != '0') {
			document.beforedata.hidUserChkData[apCnt].value = document.getElementsByName('RiyoChk')[apIdx].value	
			apCnt++;
		}
		apIdx++;
	}
	document.beforedata.hidUserChkCnt.value = apCnt	
	if (apCnt!=0) {
	    if (intKbn == 1) {
		    flag = confirm("選択ユーザがあります。利用停止処理を行いますか？");
		} else {
		    flag = confirm("選択ユーザがあります。利用開始処理を行いますか？");		
		}
		if (flag == true){
			document.beforedata.hidUserUpdFlg.value = 'execute'
		}
	}
}

//次へリンク押下時
function afUserChkNext(intKbn, intStart, intEnd)
{
	var apIdx;
	var apCnt;	//ﾕｰｻﾞ選択数

	if (intKbn == 0) {		//全ての場合は処理なし
		return true;
	}
	
	//ﾕｰｻﾞ選択数チェック
	apIdx = 0;
	apCnt = 0;
	while (apIdx <= (intEnd - intStart)) {
		if (document.getElementsByName('RiyoChk')[apIdx].value != '0') {	
			document.nextdata.hidUserChkData[apCnt].value = document.getElementsByName('RiyoChk')[apIdx].value	
			apCnt++;
		}
		apIdx++;
	}
	document.nextdata.hidUserChkCnt.value = apCnt	
	if (apCnt!=0) {
	    if (intKbn == 1) {
		    flag = confirm("選択ユーザがあります。利用停止処理を行いますか？");
		} else {
		    flag = confirm("選択ユーザがあります。利用開始処理を行いますか？");		
		} 
		if (flag == true){	
			document.nextdata.hidUserUpdFlg.value = 'execute'
		}
	}
}

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	document.nextdata.hidKensakuHoukou.value = 1;
	document.nextdata.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.nextdata.submit();
}

function afMovePageMAE(apHyoujiKensu,apintPage)
{	
	document.beforedata.hidKensakuHoukou.value = 2;
	document.beforedata.hidRcdNumber.value = apHyoujiKensu * (apintPage);
	document.beforedata.submit();

}
//-->
</script>

<%
Dim agvalTblData()		'検索結果ユーザデータ
Dim agintRcdNum			'レコードナンバー
Dim agintTotalData		'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintIndex			'カウンタ
Dim agEigyoTantoCD		'引継ぎ営業担当者CD
Dim agKeyWord			'引継ぎキーワード
Dim agKigyoFlg			'引継ぎ企業チェックフラグ
Dim agTenpoFlg			'引継ぎ店舗チェックフラグ
'Rev9.9.1 add
'絞込みチェック
Dim agGkigyoFlg			'引継ぎ外食企業チェックフラグ
Dim agTorihikiFlg		'引継ぎ取引先チェックフラグ
Dim agMekaFlg			'引継ぎメーカチェックフラグ
Dim agEigyoFlg			'引継ぎ営業所チェックフラグ
Dim agUserFlg			'引継ぎユーザチェックフラグ
Dim agSeikyuFlg			'引継ぎ'請求のみ利用'チェックフラグ
'表示件数
Dim agHyoziKensu
'検索条件
Dim agKensakuHoho
'by Seike
Dim agHyojiTaisyo		'引継ぎ表示対象フラグ
Dim agShiborikomiFlg	'引継ぎ絞込みチェックフラグ
Dim agSuperUserKbn		'ｽｰﾊﾟｰ管理者区分(0:通常 1:ｽｰﾊﾟｰ)
Dim agUserChkFlg		'ﾕｰｻﾞﾁｪｯｸ有り
Dim agstrSQL1			'検索結果SQL(M_ﾕｰｻﾞ用)
'Dim agstrSQL2			'検索結果SQL(M_利用停止ﾕｰｻﾞ用)

	'引継ぎデータをセット

	'表示件数
	if Request("hidHyozikensu") <> "" then
		agHyoziKensu=Request("hidHyozikensu")
	else 
		agHyoziKensu=20
	end if
	
	'営業担当者
	if Request("hidEigyoTanto") <> "" then
		agEigyoTantoCD = Request("hidEigyoTanto")
	else 
		agEigyoTantoCD = "NOSELECT"
	end if
	
	'検索キーワード
	agKeyWord = Trim(Request("hidKeyword"))
	
	'検索方法
	if Request("hidKensakuHoho") = "" then
		agKensakuHoho = 1
	else
		agKensakuHoho = Request("hidKensakuHoho")
	end if
	
	'絞込み条件
	'Rev9.9.1 add
	if Request("hidSGkigyo") = "1" then
		agGkigyoFlg = 1
	else
		agGkigyoFlg = 0
	end if
	'取引先
	if Request("hidSTorihiki") = "1" then
		agTorihikiFlg = 1
	else
		agTorihikiFlg = 0
	end if
	'メーカー
	if Request("hidSMeka") = "1" then
		agMekaFlg = 1
	else
		agMekaFlg = 0
	end if
	'店舗
	if Request("hidSTenpo") = "1" then
		agTenpoFlg = 1
	else
		agTenpoFlg = 0
	end if
	'営業所
	if Request("hidSEigyo") = "1" then
		agEigyoFlg = 1
	else
		agEigyoFlg = 0
	end if
	'ユーザ
	if Request("hidSUser") = "1" then
		agUserFlg = 1
	else
		agUserFlg = 0
	end if
	'請求のみ利用
	if Request("hidSSeikyu") = "1" then
		agSeikyuFlg = 1
	else
		agSeikyuFlg = 0
	end if
	
	'表示対象
	if Request("hidHyojiTaisyo") = "" then
		agHyojiTaisyo = 1
	else
		agHyojiTaisyo = Request("hidHyojiTaisyo")
	end if
	
	
	'絞り込み検索フラグ
	if Request("hidSSentaku") = "1" then
		agShiborikomiFlg = 1
	else
		agShiborikomiFlg = 0
	end if
	
	agSuperUserKbn = Request("hidSuperUser")
	agstrSQL1 = Trim(Request("hidSQL1"))
	'agstrSQL2 = Trim(Request("hidSQL2"))
	
	'メイン処理
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

    If (Request("hidKensakuHoukou") = "") Then
        'アクセスログの出力
        Call csWriteAccessLog("会員情報")
    End If 
    	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(ichiranmeisai.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		asErrorHTML(999)
		exit sub
	end if
	
	'利用停止or開始処理実行
	select case Request("hidUserUpdFlg")
	case "execute"
		if not afUpdUserData then exit sub
	case else
	end select


	'if agShiborikomiFlg = 1 AND (agstrSQL1<>"" OR agstrSQL2<>"") then
	if agShiborikomiFlg = 1 AND (agstrSQL1<>"") then
		'絞込みユーザデータ取得
		if not afGetUserData2 then exit sub
	else
		'ユーザデータ取得
		if not afGetUserData then exit sub	
	end if
	
    If (Request("hidKensakuHoukou") = "") Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("会員情報")
    End If

	'検索画面表示
	call asEditHTML()

End Sub
%>

<%
Function afGetUserData()
'************************************************************************
'*  関数名　　: Function afGetUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1  検索条件追加  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xSql2
Dim xTemp
Dim xWhereFlg
'Rev9.9.1 add
Dim xKeywordTbl
Dim xKeywordNumber
Dim xIdx
Dim xOrflg
Dim xHoho
'by Seike

	'空白行でキーワードを区切っておく。
	
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	
	xKeywordNumber=ubound(xKeywordTbl)+1
	
	Do until xidx=xKeywordNumber
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"?","??")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"_","?_")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"%","?%")
		xIdx=xIdx+1
	loop
	
	if agKensakuHoho=1 then
		xHoho="OR"
	else
		xHoho="AND"
	end if

	afGetUserData = false

	xSql = ""
	xWhereFlg = 0
	
	xSql = " Select * from ( "
	'・企業CD
	'・企業名称
	'・店舗CD
	'・店舗名称
	'・ﾕｰｻﾞID
	'・更新日付
	'・停止ﾌﾗｸﾞ
	'・ユーザ名
	'・メールアドレス
	'・利用者区分
	'・SPﾕｰｻﾞ区分
	
	if agHyojiTaisyo <> "2" then
		xSql = xSql & " SELECT M_ユーザ.企業CD,M_ユーザ.企業名称,M_ユーザ.店舗CD,M_ユーザ.店舗名称,M_ユーザ.ﾕｰｻﾞID,M_ユーザ.更新日付,0 as 停止ﾌﾗｸﾞ "
		xSql = xSql & " ,M_ユーザ.ユーザ名,M_ユーザ.メールアドレス,M_ユーザ.利用者区分,M_ユーザ.SPﾕｰｻﾞ区分 "
		xSql = xSql & " FROM M_ユーザ "
	end if
	
	if agHyojiTaisyo = "0" then
		xSql = xSql & " UNION ALL "
	end if
	
	if agHyojiTaisyo <> "1" then
		xSql = xSql & " SELECT M_利用停止ﾕｰｻﾞ.企業CD,M_利用停止ﾕｰｻﾞ.企業名称,M_利用停止ﾕｰｻﾞ.店舗CD,M_利用停止ﾕｰｻﾞ.店舗名称,M_利用停止ﾕｰｻﾞ.ﾕｰｻﾞID,M_利用停止ﾕｰｻﾞ.更新日付,1 as 停止ﾌﾗｸﾞ "
		xSql = xSql & " ,M_利用停止ﾕｰｻﾞ.ユーザ名,M_利用停止ﾕｰｻﾞ.メールアドレス,M_利用停止ﾕｰｻﾞ.利用者区分,M_利用停止ﾕｰｻﾞ.SPﾕｰｻﾞ区分 "
		xSql = xSql & " FROM M_利用停止ﾕｰｻﾞ "
	end if
	
	xSql = xSql & ") as W_ユーザ検索 "
	'Whereを無理やり付ける
	xSql = xSql & " Where W_ユーザ検索.企業CD = W_ユーザ検索.企業CD "
	
	if agEigyoTantoCD <> "NOSELECT" then
		xSql = xSql & "AND W_ユーザ検索.企業CD IN ("
		xSql = xSql & "select 企業CD FROM M_企業営業担当者 where M_企業営業担当者.担当者CD=" & clng(agEigyoTantoCD) & " "
		xSql = xSql & "union select 仕入先CD FROM M_企業仕入先 inner join M_企業営業担当者 "
		xSql = xSql & "on M_企業仕入先.企業CD=M_企業営業担当者.企業CD where M_企業営業担当者.担当者CD=" & clng(agEigyoTantoCD) & ") "
	end if
	'ｽｰﾊﾟｰ管理者でない場合、ｽｰﾊﾟｰ管理者ﾕｰｻﾞは表示しない
	if agSuperUserKbn <> "1" then
		xSql = xSql & "AND isnull(W_ユーザ検索.SPﾕｰｻﾞ区分,0) = 0 "
	end if
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■キーワード検索部■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		'ｷｰﾜｰﾄﾞ入力有り
	if agKeyWord <> "" then
	xOrflg=0
		if agGkigyoFlg<>0 or agTorihikiFlg<>0 or agMekaFlg<>0 or agTenpoFlg<>0 or agEigyoFlg<>0 or agUserFlg<>0 or agSeikyuFlg<>0 then
			xSql = xSql & " AND ( "
			if agGkigyoFlg<>0 then      '外食企業 →企業名称をキーワード検索 ＆ 利用者区分 IN (3:本部, 4:店舗)
			xIdx=0
				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
						else
							xSql = xSql & xHoho & "(W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
					
			if agTorihikiFlg<>0 then    '取引先 →企業名称をキーワード検索 ＆ 利用者区分 = 2:仕入先
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if
				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
						else
							xSql = xSql & xHoho & "(W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			if agMekaFlg<>0 then        'メーカー →企業名称をキーワード検索 ＆ 利用者区分 = 6:メーカー
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if
				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 6) "
						else
							xSql = xSql & xHoho & "(W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 6) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			if agTenpoFlg<>0 then       '店舗 →店舗名称をキーワード検索 ＆ 利用者区分 IN (3:本部, 4:店舗)
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if

				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
						else
							xSql = xSql & xHoho & "(W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			if agEigyoFlg<>0 then       '営業所 →店舗名称をキーワード検索 ＆ 利用者区分 = 2:仕入先
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if

				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
						else
							xSql = xSql & xHoho & "(W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			if agSeikyuFlg<>0 then       '請求のみ利用 →企業名称または店舗名称をキーワード検索 ＆ 利用者区分 = 7:請求のみ利用
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if

				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ("
						else
							xSql = xSql & xHoho
						end if
						xSql = xSql & "((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' or W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') and W_ユーザ検索.利用者区分 = 7) "
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			if agUserFlg<>0 then       'ユーザ →ユーザ名またはユーザIDをキーワード検索
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if

				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_ユーザ検索.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' or W_ユーザ検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
						else
							xSql = xSql & xHoho & "(W_ユーザ検索.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' or W_ユーザ検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			xSql = xSql & ") "
		end if
	end if		
	agstrSQL1 = xSql

	xSql = xSql & "ORDER BY 1,3,5"
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'検索データの取得
	
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetUserData(ichiranmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		exit function
	end select

	afGetUserData = true

End Function
%>

<%
Function afGetUserData2()
'************************************************************************
'*  関数名　　: Function afGetUserData2() 
'*  版数　　　: 001
'*  機能概要　: 絞込みユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1  検索条件追加  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xSql2
Dim xTemp
Dim xWhereFlg

'Rev9.9.1 add
Dim xKeywordTbl
Dim xKeywordNumber
Dim xIdx
Dim xOrflg
Dim xHoho
'by Seike

	afGetUserData2 = false

	'空白行でキーワードを区切っておく。
	
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	xKeywordNumber=ubound(xKeywordTbl)+1
	
	Do until xidx=xKeywordNumber
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"?","??")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"_","?_")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"%","?%")
		xIdx=xIdx+1
	loop
	
	if agKensakuHoho=1 then
		xHoho="OR"
	else
		xHoho="AND"
	end if
	xSql = ""
	if agstrSQL1 = "" then
		if not afGetUserData then exit function
	else
		xSql = agstrSQL1
		if agHyojiTaisyo = "1" then
			xSql = xSql & " AND W_ユーザ検索.停止フラグ = 0"
		end if
		if agHyojiTaisyo = "2" then
			xSql = xSql & " AND W_ユーザ検索.停止フラグ = 1"
		end if
		if agEigyoTantoCD <> "NOSELECT" then
			xSql = xSql & "AND W_ユーザ検索.企業CD IN ("
			xSql = xSql & "select 企業CD FROM M_企業営業担当者 where M_企業営業担当者.担当者CD=" & clng(agEigyoTantoCD) & " "
			xSql = xSql & "union select 仕入先CD FROM M_企業仕入先 inner join M_企業営業担当者 "
			xSql = xSql & "on M_企業仕入先.企業CD=M_企業営業担当者.企業CD where M_企業営業担当者.担当者CD=" & clng(agEigyoTantoCD) & ") "
		end if
		'ｽｰﾊﾟｰ管理者でない場合、ｽｰﾊﾟｰ管理者ﾕｰｻﾞは表示しない
		if agSuperUserKbn <> "1" then
			xSql = xSql & "AND isnull(W_ユーザ検索.SPﾕｰｻﾞ区分,0) = 0 "
		end if
	'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■キーワード検索部■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		'ｷｰﾜｰﾄﾞ入力有り
		if agKeyWord <> "" then
			xOrflg=0
			if agGkigyoFlg<>0 or agTorihikiFlg<>0 or agMekaFlg<>0 or agTenpoFlg<>0 or agEigyoFlg<>0 or agUserFlg<>0 or agSeikyuFlg<>0 then
				xSql = xSql & " AND ( "
				'外食企業 →企業名称をキーワード検索 ＆ 利用者区分 IN (3:本部, 4:店舗)
				if agGkigyoFlg<>0 then
					xIdx=0
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
							else
								xSql = xSql & xHoho & "(W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'取引先 →企業名称をキーワード検索 ＆ 利用者区分 = 2:仕入先
				if agTorihikiFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
							else
								xSql = xSql & xHoho & "(W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'メーカー →企業名称をキーワード検索 ＆ 利用者区分 = 6:メーカー
				if agMekaFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 6) "
							else
								xSql = xSql & xHoho & "(W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 6) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'店舗 →店舗名称をキーワード検索 ＆ 利用者区分 IN (3:本部, 4:店舗)
				if agTenpoFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
							else
								xSql = xSql & xHoho & "(W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 IN (3,4)) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'営業所 →店舗名称をキーワード検索 ＆ 利用者区分 = 2:仕入先
				if agEigyoFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
							else
								xSql = xSql & xHoho & "(W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_ユーザ検索.利用者区分 = 2) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'請求のみ利用 →企業名称または店舗名称をキーワード検索 ＆ 利用者区分 = 7:請求のみ利用
				if agSeikyuFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ("
							else
								xSql = xSql & xHoho
							end if
							xSql = xSql & "((W_ユーザ検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' or W_ユーザ検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') and W_ユーザ検索.利用者区分 = 7) "
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'ユーザ →ユーザ名またはユーザIDをキーワード検索
				if agUserFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((W_ユーザ検索.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' or W_ユーザ検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							else
								xSql = xSql & xHoho & "(W_ユーザ検索.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' or W_ユーザ検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
			xSql = xSql & " ) "
			end if
		end if
	end if
	'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■キーワード検索部end■■■■■■■■■■■■■■■■■■■■■■■■■■■■

	xSql = xSql & " ORDER BY 1,3,5"

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetUserData2(ichiranmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		exit function
	end select

	afGetUserData2 = true

End Function
%>

<%
Function afUpdUserData()
'************************************************************************
'*  関数名　　: Function afUpdUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザ利用区分更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*			  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報を追加　by 神田
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'************************************************************************
Dim xSql
Dim xIdx
Dim xDelTbl		'削除元ﾃｰﾌﾞﾙ
Dim xInsTbl		'登録先ﾃｰﾌﾞﾙ
Dim xUserData
	
	afUpdUserData = false

	'処理ﾎﾞﾀﾝごとにﾃｰﾌﾞﾙ名ｾｯﾄ
	if agHyojiTaisyo = "1" then		'利用中→利用停止
		xDelTbl = "M_ユーザ "
		xInsTbl = "M_利用停止ﾕｰｻﾞ "
	else							'利用停止→利用開始
		xDelTbl = "M_利用停止ﾕｰｻﾞ "
		xInsTbl = "M_ユーザ "	
	end if
	
	xUserData = Split(Request("hidUserChkData"),",")
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ処理
	objConn.BeginTrans
	
	'対象ﾃｰﾌﾞﾙへ登録→削除
	for xIdx = 0 to cint(Request("hidUserChkCnt"))-1
		dim userkigyo
		userkigyo = Split(xUserData(xIdx),"&")
		'Insert
		xSql = "INSERT INTO " & xInsTbl
		xSql = xSql & "(ﾕｰｻﾞID "
		xSql = xSql & ",企業CD"
		xSql = xSql & ",店舗CD"
		xSql = xSql & ",企業名称"
		xSql = xSql & ",店舗名称"
		xSql = xSql & ",ﾕｰｻﾞ名"
		xSql = xSql & ",ﾊﾟｽﾜｰﾄﾞ"
		xSql = xSql & ",利用者区分"
		xSql = xSql & ",ﾒｰﾙｱﾄﾞﾚｽ"
		xSql = xSql & ",IPｱﾄﾞﾚｽ"
		xSql = xSql & ",権限区分"
		xSql = xSql & ",SPﾕｰｻﾞ区分"
		xSql = xSql & ",ﾏｲﾒﾆｭｰ使用区分"
		xSql = xSql & ",ﾛｸﾞｲﾝ履歴使用区分"
		xSql = xSql & ",Email公開"
		xSql = xSql & ",お客様情報更新"
		xSql = xSql & ",urlcheck"
		xSql = xSql & ",CXDネクストSSO使用区分"
		xSql = xSql & ",CXDネクスト顧客CD"
		xSql = xSql & ",CXDネクスト店舗CD"
		xSql = xSql & ",更新日付)"
		xSql = xSql & " SELECT"
		xSql = xSql & " ﾕｰｻﾞID"
		xSql = xSql & ",企業CD"
		xSql = xSql & ",店舗CD"
		xSql = xSql & ",企業名称"
		xSql = xSql & ",店舗名称"
		xSql = xSql & ",ﾕｰｻﾞ名"
		xSql = xSql & ",ﾊﾟｽﾜｰﾄﾞ"
		xSql = xSql & ",利用者区分"
		xSql = xSql & ",ﾒｰﾙｱﾄﾞﾚｽ"
		xSql = xSql & ",IPｱﾄﾞﾚｽ"
		xSql = xSql & ",権限区分"
		xSql = xSql & ",SPﾕｰｻﾞ区分"
		xSql = xSql & ",ﾏｲﾒﾆｭｰ使用区分"
		xSql = xSql & ",ﾛｸﾞｲﾝ履歴使用区分"
		xSql = xSql & ",Email公開"
	'add sta Rev 10.11.8
		xSql = xSql & ",お客様情報更新"
	'add end Rev 10.11.8
		xSql = xSql & ",urlcheck"
		xSql = xSql & ",CXDネクストSSO使用区分"
		xSql = xSql & ",CXDネクスト顧客CD"
		xSql = xSql & ",CXDネクスト店舗CD"
		xSql = xSql & ",'" & format(now,"yyyy/mm/dd") & " " & format(now,"hh:nn:ss") & "' "
		xSql = xSql & "FROM " & xDelTbl
		xSql = xSql & "WHERE ﾕｰｻﾞID='" & Trim(userkigyo(0)) & "' AND 企業CD=" & clng(userkigyo(1))
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdUserData(ichiranmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			call asErrorHTML(10)
			exit function
		end if
		'Delete
		xSql = "DELETE FROM " & xDelTbl
		xSql = xSql & "WHERE ﾕｰｻﾞID='" & Trim(userkigyo(0)) & "' AND 企業CD=" & clng(userkigyo(1))
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdUserData(ichiranmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			call asErrorHTML(10)
			exit function
		end if
	next

	'ｺﾐｯﾄ処理
	objConn.CommitTrans

	afUpdUserData = true

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目変更  by Seike
'************************************************************************
Dim xCnt1
Dim xCnt2

Dim xPagefirst
Dim xPagelast
xPagefirst=1

Dim xidx


xPagelast=(agintTotalData/agHyoziKensu)

'少数部での切り上げ処理
xPagelast=Fix((xPagelast + (9 * (10 ^ (-1 * (0 + 1))))) * (10 ^ 0)) / (10 ^ 0)

	xCnt1 = agintRcdNum + 1
	xCnt2 = agintRcdNum + agHyoziKensu
	if agintTotalData < xCnt2 then
		xCnt2 = agintTotalData
	end if

%>


<body onload="//asSqlSet();">
<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px" height="100%">	
	<tr height="20px">
		<td>
			<table border="0" align="left" width="750px">
				<tr>
					<td align="left" valign="bottom">&nbsp;<%=agintTotalData%>件(<%=xCnt1%>～<%=xCnt2%>件表示)</td>
				</tr>
			</table>
		</td>
	</tr>
	<tr  height="40px">
		<td>
			<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px">	
				<tr valign="bottom">
					<%if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_BACK then%>
					<td align="left" width="15%"><a href="javascript:afUserChkPre(<%=agHyojiTaisyo%>,<%=xCnt1%>,<%=xCnt2%>);beforedata.submit();">前の<%=agHyoziKensu%>件</a></td>
					<%else%>
					<td align="left" width="15%"></td>
					<%end if%>
					<%if agintResultFlg <> BUTTON_NONE then%>
					<TD width=40% >
						<TABLE width=100%>
								<TR>		
									<TD align="right">
										件数：
										<STRONG><% = agintTotalData %></STRONG>
										件 (
										<% if agintResultFlg <> BUTTON_BACK then%>
										<select name="selxPagefirst" onChange="javascript:afUserChkNext(<%=agHyojiTaisyo%>,<%=xCnt1%>,<%=xCnt2%>);afMovePage(<%=agHyoziKensu%>,this.value);">
										<%else%>
										<select name="selxPagefirst" onChange="javascript:afUserChkPre(<%=agHyojiTaisyo%>,<%=xCnt1%>,<%=xCnt2%>);afMovePageMAE(<%=agHyoziKensu%>,this.value);">
										<%end if%>
									<%	For xidx = 1 To CLng((CLng(agintTotalData) + agHyoziKensu - 1) \ agHyoziKensu) 
											If xidx = CLng(agintRcdNum / agHyoziKensu + 1) Then	
									%>			<option value="<%=xidx%>" selected><%=xidx%></option>
									<%		Else %>
												<option value="<%=xidx%>"><%=xidx%></option>
									<%		End If %>
									<%	Next %>
										</select> / <% = (Clng(agintTotalData)+agHyoziKensu-1)\agHyoziKensu %>ページ）
									</TD>
								</TR>
						</TABLE>
					</TD>
					<%else%>
					<TD width=40% align=center></TD>
					<%end if%>
					<%if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then%>
					<td align="right" width="15%">&nbsp;&nbsp;&nbsp;<a href="javascript:afUserChkNext(<%=agHyojiTaisyo%>,<%=xCnt1%>,<%=xCnt2%>);nextdata.submit();">次の<%=agHyoziKensu%>件</a></td>
					<%else%>
					<td align="left" width="15%"></td>
					<%end if%>
					<td align="right" width="20%">
					<% if agHyojiTaisyo = "0" then	'全て %>
					<% elseif agHyojiTaisyo = "1" then	'使用中ﾕｰｻﾞ %>
						<input type="image" src="../Image/button/uesr_stop.gif" name="stop" onclick="afUserChkBtn(<%=agHyojiTaisyo%>,<%=xCnt1%>,<%=xCnt2%>)" alt="ﾕｰｻﾞ利用停止" value="停止" WIDTH="104" HEIGHT="28">
					<% else		'使用停止ﾕｰｻﾞ %>
						<input type="image" src="../Image/button/user_start.gif" name="stop" onclick="afUserChkBtn(<%=agHyojiTaisyo%>,<%=xCnt1%>,<%=xCnt2%>)" alt="ﾕｰｻﾞ利用開始" value="開始" WIDTH="104" HEIGHT="28">
					<% end if %>
					</td>
				</tr>
			</table>
		</td>
	</tr>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditUserBtn
		
		if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_BACK then
			Call asEditBack
		end if
		
		if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then
			Call asEditNext
		end if
%>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl()
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目変更  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Const IchiranHeadColor = "#ffcc00"					'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
Const IchiranStopColor1 = "#cccccc"					'一覧行の背景色(利用停止偶数行)
Const IchiranStopColor2 = "#b2b2b2"					'一覧行の背景色(利用停止奇数行)

Dim apintIndex
Dim xChecked
%>
	<tr  height="22px">
		<td>
			<table width="750px">
				<tr bgcolor="<%=IchiranHeadColor%>" height="22px">
					<th width="30px" nowrap></th>
					<th width="200px" nowrap>企業／取引先／メーカー名称</th>
					<th width="150px" nowrap>店舗／営業所名称</th>
					<th width="100px" nowrap>会員様コード</th>
					<th width="100px" nowrap>ユーザ名</th>
					<th width="*" nowrap>メールアドレス</th>
				</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td valign="top">
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
			<div style="height:100%;overflow-y:auto;">
		<%End If%>
				<table width="750px" style="table-layout: fixed">
					<%
					apintIndex = 0
					Do until apintIndex> ubound(agvalTblData,2)
						xChecked = ""
						'1行ごとに色を変更(利用停止ﾕｰｻﾞ加味)
						Dim xTrBgColor
						if apintIndex mod 2 = 1 then
							if agvalTblData(6,apintIndex) = "0" then
								xTrBgColor = IchiranLineColor1
							else
								xTrBgColor = IchiranStopColor1
							end if
						else
							if agvalTblData(6,apintIndex) = "0" then
								xTrBgColor = IchiranLineColor2
							else
								xTrBgColor = IchiranStopColor2
							end if
						end if
					%>
						<tr bgcolor="<%=xTrBgColor%>" height="22px">
							<td width="30px" align="center" style="word-break:break-all;">
								<!-- 表示対象別に処理 -->
								<% if agHyojiTaisyo="0" then %>
									<!-- 全て -->
									<% if agvalTblData(6,apintIndex) = "0" then %>
									<% else %>
									停
									<% end if %>
								<% else %>
									<input type="checkbox" name="RiyoChk" value="0" onclick="if (this.checked) {getElementsByName('RiyoChk')[<%=apintIndex%>].value='<%=agvalTblData(4,apintIndex)%>&amp;<%=agvalTblData(0,apintIndex)%>';} else {getElementsByName('RiyoChk')[<%=apintIndex%>].value='0'}">
								<% end if %>
							</td>
							<td width="200px" style="word-break:break-all;">
							    <%'企業／取引先／メーカー名称'%>
								<%=agvalTblData(1,apintIndex)%>
							</td>
							<td width="150px" style="word-break:break-all;">
							    <%'店舗／営業所名称'%>
								<%=agvalTblData(3,apintIndex)%>
							</td>
							<td width="100px" style="word-break:break-all;">
							    <%'会員様コード'%>
								<a href="javascript:frmMeisai<%=apintIndex%>.submit();"><%=agvalTblData(4,apintIndex)%>
							</td>
							<td width="100px" style="word-break:break-all;">
							    <%'ユーザ名'%>
								<%=agvalTblData(7,apintIndex)%>
							</td>
							<td width="*" style="word-break:break-all;">
							    <%'メールアドレス'%>
								<A href="mailto:<%=agvalTblData(8,apintIndex)%>"><%=agvalTblData(8,apintIndex)%>
								<form action="meisai.asp" method="POST" name="frmMeisai<%=apintIndex%>" target="_parent">
									<input type="hidden" name="hidUserID" value="<%=agvalTblData(4,apintIndex)%>">
									<input type="hidden" name="hidKigyoCD" value="<%=agvalTblData(0,apintIndex)%>">
									<input type="hidden" name="hidTenpoCD" value="<%=agvalTblData(2,apintIndex)%>">
									<input type="hidden" name="hidSiyoKbn" value="<%=agvalTblData(6,apintIndex)%>">
									<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
									<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
									<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
									<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
									<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
									<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
									<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
									<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
									<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
									<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
									<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
									<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">			
									<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
									<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
									<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
									<input type="hidden" name="hidSSeikyu" value="<%=Request("hidSSeikyu")%>">
								</form> 
							</td>
						</tr>
						<%
						apintIndex = apintIndex + 1
					Loop
					%>
				    </tr>
				</table>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
			</div>
		<%End If%>
		</td>
	</tr>
<%
end sub
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: asEditBack 
'*  版数　　　: 001
'*  機能概要　: 前へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xIdx

	'HTML作成
%>
	<form action="ichiranmeisai.asp?hidSuperUser=<%=agSuperUserKbn%>" method="post" name="beforedata" target="fraMeisai">
	
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidEigyoTanto" value="<%=agEigyoTantoCD%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<!--Rev9.9.1-->
		<input type="hidden" name="hidKensakuHoho" value="<%=agKensakuHoho%>">
		<input type="hidden" name="hidSGkigyo" value="<%=agGkigyoFlg%>">
		<input type="hidden" name="hidSTorihiki" value="<%=agTorihikiFlg%>">
		<input type="hidden" name="hidSMeka" value="<%=agMekaFlg%>">
		<input type="hidden" name="hidSTenpo" value="<%=agTenpoFlg%>">
		<input type="hidden" name="hidSEigyo" value="<%=agEigyoFlg%>">
		<input type="hidden" name="hidSUser" value="<%=agUserFlg%>">
		<input type="hidden" name="hidSSeikyu" value="<%=agSeikyuFlg%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
		<input type="hidden" name="hidHyojiTaisyo" value="<%=agHyojiTaisyo%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidSuperUser" value="<%=agSuperUserKbn%>">
		<% for xIdx = 0 to agHyoziKensu - 1 %>
			<input type="hidden" name="hidUserChkData">
		<% next %>
		<input type="hidden" name="hidUserChkCnt">		
		<input type="hidden" name="hidUserUpdFlg">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">

	</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: asEditNext 
'*  版数　　　: 001
'*  機能概要　: 次へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xIdx

	'HTML作成
%>
	<form action="ichiranmeisai.asp?hidSuperUser=<%=agSuperUserKbn%>" method="post" name="nextdata" target="fraMeisai">
	
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidEigyoTanto" value="<%=agEigyoTantoCD%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<!--Rev9.9.1-->
		<input type="hidden" name="hidKensakuHoho" value="<%=agKensakuHoho%>">
		<input type="hidden" name="hidSGkigyo" value="<%=agGkigyoFlg%>">
		<input type="hidden" name="hidSTorihiki" value="<%=agTorihikiFlg%>">
		<input type="hidden" name="hidSMeka" value="<%=agMekaFlg%>">
		<input type="hidden" name="hidSTenpo" value="<%=agTenpoFlg%>">
		<input type="hidden" name="hidSEigyo" value="<%=agEigyoFlg%>">
		<input type="hidden" name="hidSUser" value="<%=agUserFlg%>">
		<input type="hidden" name="hidSSeikyu" value="<%=agSeikyuFlg%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
		<input type="hidden" name="hidHyojiTaisyo" value="<%=agHyojiTaisyo%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidSuperUser" value="<%=agSuperUserKbn%>">
		<% for xIdx = 0 to agHyoziKensu - 1 %>
			<input type="hidden" name="hidUserChkData">	
		<% next %>
		<input type="hidden" name="hidUserChkCnt">		
		<input type="hidden" name="hidUserUpdFlg">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">

	</form>
<%
End Sub
%>

<%
Sub asEditUserBtn()
'************************************************************************
'*  関数名　　: asEditUserBtn 
'*  版数　　　: 001
'*  機能概要　: 利用開始終了ボタン押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xIdx

	'HTML作成
%>
	<form action="ichiranmeisai.asp?hidSuperUser=<%=agSuperUserKbn%>" method="post" name="userdata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidEigyoTanto" value="<%=agEigyoTantoCD%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=agKensakuHoho%>">
		<input type="hidden" name="hidSGkigyo" value="<%=agGkigyoFlg%>">
		<input type="hidden" name="hidSTorihiki" value="<%=agTorihikiFlg%>">
		<input type="hidden" name="hidSMeka" value="<%=agMekaFlg%>">
		<input type="hidden" name="hidSTenpo" value="<%=agTenpoFlg%>">
		<input type="hidden" name="hidSEigyo" value="<%=agEigyoFlg%>">
		<input type="hidden" name="hidSUser" value="<%=agUserFlg%>">
		<input type="hidden" name="hidSSeikyu" value="<%=agSeikyuFlg%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
		<input type="hidden" name="hidHyojiTaisyo" value="<%=agHyojiTaisyo%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidSuperUser" value="<%=agSuperUserKbn%>">
		<% for xIdx = 0 to agHyoziKensu - 1 %>
			<input type="hidden" name="hidUserChkData">
		<% next %>
		<input type="hidden" name="hidUserChkCnt">		
		<input type="hidden" name="hidUserUpdFlg">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
	</form>
<%
End Sub
%>

<%
Sub asErrorHTML(apintErrCD)
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	'HTML作成
%>
<body>
<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="90%" width="400px">
	<tr align="left">
	<td>
		<% select case apintErrCD %>
		<% case "1" %>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<% case "2" %>
		<strong><font color="red">他のユーザによりデータが削除されています</font></strong>
		<% case "99" %>
		<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
		<% end select %>
	</td>
	</tr>
	</table>
</center>
</body>	
</html>
<%
End sub
%>