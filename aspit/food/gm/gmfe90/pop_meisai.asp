<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : pop_meisai.asp
'*  機能概要    : メニューマスタの明細表示
'*  備考        :
'*  更新履歴    : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
//削除ﾎﾞﾀﾝ押下時
function afClkDeleteBtn(apDelGTCode)
{
	document.frmMeisai.hidDelGTCode.value = apDelGTCode;
	document.frmMeisai.hidPhase.value = "2"
	document.frmMeisai.submit(); 
}

//戻るﾎﾞﾀﾝ押下時
function afClkModoruBtn()
{
	document.frmMeisai.hidPhase.value = "4"
	document.frmMeisai.submit(); 
}

//登録実行ﾎﾞﾀﾝ押下時
function afChkToroku()
{
	//ﾁｪｯｸ数＝0の場合登録不可

	document.frmMeisai.hidPhase.value = "3"
	return true;
}

//登録データチェック
function afChkFKakunin(xCnt)
{
	var apIdx;
	
	apIdx = 0;
	while (apIdx <= xCnt-1){
		//識別番号
		if (csFuncIsBlank(document.frmMeisai.elements["txtSikibetuCD" + apIdx],'識別番号')==false){return false;}
		<% csIsNumeric "document.frmMeisai.elements['txtSikibetuCD' + apIdx]" %>
		if (csFuncToHankaku(document.frmMeisai.elements["txtSikibetuCD" + apIdx])==false){return false;}
		if (ChkMinus(document.frmMeisai.elements["txtSikibetuCD" + apIdx])==false){return false;}
		if (csFuncChkLength(document.frmMeisai.elements["txtSikibetuCD" + apIdx],8)==false){return false;}
		if (eval(document.frmMeisai.elements["txtSikibetuCD" + apIdx].value)==0){
			alert("チラシ識別番号=0は設定できません");
			document.frmMeisai.elements["txtSikibetuCD" + apIdx].focus();
			return false;
		}
		//ﾁﾗｼ名称		
		if (csFuncIsBlank(document.frmMeisai.elements["txtSikibetuNm" + apIdx],'ﾁﾗｼ名称')==false){return false;}
		//年部分全角→半角
		if (csFuncToHankaku(document.frmMeisai.elements["txtYear_S" + apIdx])==false){return false;}
		if (csFuncToHankaku(document.frmMeisai.elements["txtYear_E" + apIdx])==false){return false;}
		//数値チェック
		<% csIsNumeric "document.frmMeisai.elements['txtYear_S' + apIdx]" %>
		<% csIsNumeric "document.frmMeisai.elements['txtYear_E' + apIdx]" %>
		<% csIsNumeric "document.frmMeisai.elements['txtOrderby' + apIdx]" %>
		//マイナス値チェック
		if (ChkMinus(document.frmMeisai.elements["txtYear_S" + apIdx])==false){return false;}
		if (ChkMinus(document.frmMeisai.elements["txtYear_S" + apIdx])==false){return false;}
		if (ChkMinus(document.frmMeisai.elements["txtOrderby" + apIdx])==false){return false;}
		//文字数制限
		if (csFuncChkLength(document.frmMeisai.elements["txtSikibetuNm" + apIdx],50)==false){return false;}	
		//日付入力有無チェック
		if (document.frmMeisai.elements["txtYear_S" + apIdx].value=="" || document.frmMeisai.elements["selMonth_S" + apIdx].value=="" || document.frmMeisai.elements["selDate_S" + apIdx].value==""){
			if (document.frmMeisai.elements["txtYear_S" + apIdx].value==""){
				alert("開始日付を入力して下さい");
				document.frmMeisai.elements["txtYear_S" + apIdx].focus();
				return false;
			}
			if (document.frmMeisai.elements["selMonth_S" + apIdx].value==""){
				alert("開始日付を選択して下さい");
				document.frmMeisai.elements["selMonth_S" + apIdx].focus();
				return false;
			}
			if (document.frmMeisai.elements["selDate_S" + apIdx].value==""){
				alert("開始日付を選択して下さい");
				document.frmMeisai.elements["selDate_S" + apIdx].focus();
				return false;
			}
		}
		//文字数チェック
		if (document.frmMeisai.elements["txtYear_S" + apIdx].value.length!=4){
			alert("開始年数が適切ではありません");
			document.frmMeisai.elements["txtYear_S" + apIdx].focus();	
			return false;
		}
		if (document.frmMeisai.elements["txtYear_E" + apIdx].value!="" || document.frmMeisai.elements["selMonth_E" + apIdx].value!="" || document.frmMeisai.elements["selDate_E" + apIdx].value!=""){
			if (document.frmMeisai.elements["txtYear_E" + apIdx].value==""){
				alert("終了日付を入力して下さい");
				document.frmMeisai.elements["txtYear_E" + apIdx].focus();
				return false;
			}
			if (document.frmMeisai.elements["selMonth_E" + apIdx].value==""){
				alert("終了日付を選択して下さい");
				document.frmMeisai.elements["selMonth_E" + apIdx].focus();
				return false;
			}
			if (document.frmMeisai.elements["selDate_E" + apIdx].value==""){
				alert("終了日付を選択して下さい");
				document.frmMeisai.elements["selDate_E" + apIdx].focus();
				return false;
			}
			//文字数チェック
			if (document.frmMeisai.elements["txtYear_E" + apIdx].value.length!=4){
				alert("終了年数が適切ではありません");
				document.frmMeisai.elements["txtYear_E" + apIdx].focus();
				return false;
			}
		}
		//日付妥当性チェック
		<% csChkDate "document.frmMeisai.elements['txtYear_S' + apIdx]","document.frmMeisai.elements['selMonth_S' + apIdx]","document.frmMeisai.elements['selDate_S' + apIdx]" %>
		if (document.frmMeisai.elements["txtYear_E" + apIdx].value!=""){
			<% csChkDate "document.frmMeisai.elements['txtYear_E' + apIdx]","document.frmMeisai.elements['selMonth_E' + apIdx]","document.frmMeisai.elements['selDate_E' + apIdx]" %>
		}
		//日付範囲チェック
		<% csDatecompare "document.frmMeisai.elements['txtYear_S' + apIdx]","document.frmMeisai.elements['selMonth_S' + apIdx]","document.frmMeisai.elements['selDate_S' + apIdx]","document.frmMeisai.elements['txtYear_E' + apIdx]","document.frmMeisai.elements['selMonth_E' + apIdx]","document.frmMeisai.elements['selDate_E' + apIdx]" %>
	
		apIdx++;
	} 
	
	document.frmMeisai.hidPhase.value = "1"
	
	return true;
}
<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>
<% call csFuncChkDate%>
<% call csFuncChkLength%>

//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}

//-->
</script>
</head>

<%
'************************************************************************
'*  ファイル名　  : pop_meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/25 Rev 9.6.25 新規作成(PF2次フェーズ対応) by 土井
'************************************************************************
	'ﾌｨｰﾙﾄﾞ用変数
Dim agintPhase					'ﾌｪｰｽﾞ
Dim aglngSikibetuCd				'ﾁﾗｼ識別番号
Dim agintSetteiTaisyo			'設定対象区分
Dim aglngGyotaiCD				'業態コード
Dim aglngTenpoCD				'店舗コード
Dim agstrUserID					'ユーザID
Dim agstrDateTime				'システム日付
Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
Dim agstrWKDatetime				'ﾜｰｸ作成時間
Dim agstrSessionID
Dim aglngTotalWorkData			'ワークデータレコード数
Dim agstrGetWorkData()			'ワークデータ（配列）
Dim agintSetteiTaisyoSyoki		'初期設定対象区分

	
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	agintSetteiTaisyo = Trim(Request("hidSetteiTaisyo"))		'設定対象
	aglngSikibetuCd = Trim(Request("hidSikibetuCd"))			'ﾁﾗｼ識別番号
	aglngGyotaiCD = Trim(Request("hidGyotaiCDMoto"))			'業態ｺｰﾄﾞ
	aglngTenpoCD = Trim(Request("hidTenpoCDMoto"))				'店舗ｺｰﾄﾞ
	aglngKigyoCd = Session("wk_ComCD")							'ログイン企業CD
	agstrSessionID = session.SessionID							'ｾｯｼｮﾝID
	if request("hidDateTime")<>"" then
		agstrWKDateTime = request("hidDateTime")				'ﾜｰｸ作成時間
	else
		agstrWKDateTime = cfSetDatetime
	end if
	if Request("hidSetteiTaisyoSyoki")<>"" then
		agintSetteiTaisyoSyoki = Trim(Request("hidSetteiTaisyoSyoki"))	
	else
		agintSetteiTaisyoSyoki = Trim(Request("hidSetteiTaisyo"))	
	end if

	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if
		
	select case Request("hidPhase")
	case 0		
	'*初期表示時
		'ﾜｰｸ作成
		if not (afWKInsert()) then exit sub
		'ﾜｰｸﾃﾞｰﾀ取得
		if not (afGetWKData()) then exit sub
		'入力画面表示
		call asEditHtml

	case 1 		
	'*登録ﾎﾞﾀﾝ
		'ﾜｰｸﾃｰﾌﾞﾙに更新
		if not (afWKUpdate()) then exit sub
		'ﾜｰｸﾃﾞｰﾀ取得
		if not (afGetWKData()) then exit sub
		call asKakuninHTML
		
	case 2
	'*削除ﾎﾞﾀﾝ
		'ﾜｰｸﾃﾞｰﾀ取得
		if not (afDeleteWKData()) then exit sub
		call asEditHtml2
	
	case 3		
	'*登録実行ﾎﾞﾀﾝ
		'ﾜｰｸﾃｰﾌﾞﾙに更新
		if not (afWKUpdate2()) then exit sub
		'ﾏｽﾀ登録
		if not (afDataInsert()) then exit sub
		'ﾒｯｾｰｼﾞ画面表示
		call asMsgHTML(10)

	case 4
	'*戻るﾎﾞﾀﾝ
		'ﾜｰｸﾃﾞｰﾀ取得
		if not (afGetWKData()) then exit sub
		call asEditHtml
	
	case else
	
	end select
	
	'ＤＢ切断
	call cfCloseDatabase	

end sub
%>

<%
Function afWKInsert()
'************************************************************************
'*  関数名      : function afWKInsert() 
'*  版数        : 001
'*  機能概要    : ﾜｰｸﾃﾞｰﾀ作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql
Dim xResult
Dim xTemp
Dim xTempData()
Dim xIdx
Dim xMeisaiTbl

	afWKInsert = false

	'複写元の販促ﾁﾗｼ情報を取得
	xSql = "SELECT 販促開始,販促終了,ﾁﾗｼ識別番号,ﾁﾗｼ名称,配布区分,表示優先順位 FROM M_販促ﾁﾗｼ"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND ﾁﾗｼ識別番号=" & aglngSikibetuCd
	xSql = xSql & " AND 業態CD=" & aglngGyotaiCD & " AND 店舗CD=" & aglngTenpoCD
	xResult = cfMkArraySearchData(xSql,xTemp,xTempData,false)
	select case xResult
	case SQL_NG
		'エラー
		call asMsgHTML(99)
		call csOutputLogTxt(err.number, "afGetGyotai(pop_kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe90")
		exit function
	case SQL_DATA_NONE
		'検索データ無し
		call asMsgHTML(0)
		exit function
	end select
		
	'同ｷｰﾃﾞｰﾀの削除
	xSql = "DELETE FROM WM_販促ﾁﾗｼ WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "'"
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(Err.Number,"afWKInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
		call asMsgHTML(2)
		exit function
	end if

	objConn.BeginTrans

	'ﾜｰｸにInsert(選択業態/店舗分)
	if agintSetteiTaisyo <> "2" then
		xMeisaiTbl = Split(Request("selMeisaiList"),", ")
		for xIdx = 0 to ubound(xMeisaiTbl)
			xSql = "INSERT INTO WM_販促ﾁﾗｼ(SESSIONID,作成日時,企業CD,業態CD,店舗CD,販促開始,販促終了,ﾁﾗｼ識別番号,ﾁﾗｼ名称,"
			xSql = xSql & "ﾁﾗｼ区分,配布区分,表示優先順位,重複ﾌﾗｸﾞ,登録ﾌﾗｸﾞ) VALUES('"
			xSql = xSql & agstrSessionID & "', '" & agstrWKDateTime & "'," & aglngKigyoCd & ","
			select case agintSetteiTaisyo
			case 0	'業態
				xSql = xSql & xMeisaiTbl(xIdx) & ",0,"
			case 1	'店舗
				xSql = xSql & "0," & xMeisaiTbl(xIdx) & ","
			case 2	'全店
				xSql = xSql & "0,0,"		
			end select 
			xSql = xSql & "'" & xTempData(0,0) & "','" & xTempData(1,0) & "'," & xTempData(2,0) & ","
			xSql = xSql & "'" & xTempData(3,0) & "',0," & xTempData(4,0) & "," & xTempData(5,0) & ",0,1)"
			objConn.execute xSql
			if err<>0 then
				call csOutputLogTxt(Err.Number,"afWKInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
				objConn.RollbackTrans
				call asMsgHTML(1)
				exit function
			end if
		next
	
	else
		'全店
		xSql = "INSERT INTO WM_販促ﾁﾗｼ(SESSIONID,作成日時,企業CD,業態CD,店舗CD,販促開始,販促終了,ﾁﾗｼ識別番号,ﾁﾗｼ名称,"
		xSql = xSql & "ﾁﾗｼ区分,配布区分,表示優先順位,重複ﾌﾗｸﾞ,登録ﾌﾗｸﾞ) VALUES('"
		xSql = xSql & agstrSessionID & "', '" & agstrWKDateTime & "'," & aglngKigyoCd & ","
		xSql = xSql & "0,0,"		
		xSql = xSql & "'" & xTempData(0,0) & "','" & xTempData(1,0) & "'," & xTempData(2,0) & ","
		xSql = xSql & "'" & xTempData(3,0) & "',0," & xTempData(4,0) & "," & xTempData(5,0) & ",0,1)"
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afWKInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
			objConn.RollbackTrans
			call asMsgHTML(1)
			exit function
		end if	
	end if

    objConn.CommitTrans
	
	afWKInsert = true

End Function
%>

<%
Function afWKUpdate()
'************************************************************************
'*  関数名      : function afWKUpdate() 
'*  版数        : 001
'*  機能概要    : ﾜｰｸﾃﾞｰﾀ更新
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql
Dim xResult
Dim xTemp
Dim xTempData()
Dim xIdx
Dim xMeisaiTbl
Dim apstrFromDate
Dim apstrToDate
Dim apintOrderby
Dim xJuhukuFlg
Dim xTorokuFlg
Dim xValue

	afWKUpdate = false

	objConn.BeginTrans
	
	'入力内容をUpdate and ｷｰ重複ﾁｪｯｸ
	for xIdx = 0 to Trim(clng(Request("hidDataCnt"))) - 1
		'ｷｰ存在ﾁｪｯｸその１
		xSql = "SELECT ﾁﾗｼ識別番号 FROM M_販促ﾁﾗｼ WHERE 企業CD=" & aglngKigyoCd & " AND ﾁﾗｼ識別番号=" & Trim(clng(Request("hidSikibetuCD" & xIdx)))
		select case agintSetteiTaisyo
		case 0
			xSql = xSql & " AND 業態CD=" & Trim(clng(Request("hidGTCd" & xIdx))) & " AND 店舗CD=0"				
		case 1
			xSql = xSql & " AND 業態CD=0 AND 店舗CD=" & Trim(clng(Request("hidGTCd" & xIdx)))				
		case 2
			xSql = xSql & " AND 業態CD=0 AND 店舗CD=0"		
		end select
		select case cfGetSearchData(xSql,xValue,false)
		case SQL_NG
			call csOutputLogTxt(Err.Number,"afWKUpdate(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
			objConn.RollbackTrans
			call asMsgHTML(4)
			exit function
		case SQL_DATA_NONE
			xJuhukuFlg = 0
			xTorokuFlg = 1
		case SQL_SUCCESS
			'ﾃﾞｰﾀ有り
			xJuhukuFlg = 1
			xTorokuFlg = 0		
		end select
		'ｷｰ存在ﾁｪｯｸその２
		if agintSetteiTaisyoSyoki <> agintSetteiTaisyo then
		 '*最初の設定対象区分に変更があった場合
			xSql = "SELECT ﾁﾗｼ識別番号 FROM M_販促ﾁﾗｼ WHERE 企業CD=" & aglngKigyoCd & " AND ﾁﾗｼ識別番号=" & Trim(clng(Request("hidSikibetuCD" & xIdx)))
			select case agintSetteiTaisyoSyoki
			case 0	'業態→他店舗の場合、業態で同じﾁﾗｼ識別番号があるとNG
				select case agintSetteiTaisyo
				case 1
					xSql = xSql & " AND ((業態CD=0 AND 店舗CD=0) OR (業態CD<>0 AND 店舗CD=0))"
				case 2
					xSql = xSql & " AND ((業態CD=0 AND 店舗CD=0) OR (業態CD=0 AND 店舗CD<>0))"				
				end select
			case 1
				xSql = xSql & " AND ((業態CD=0 AND 店舗CD=0) OR (業態CD<>0 AND 店舗CD=0))"
			case 2
				'全店からは、複写先の設定対象に応じて変更する
				select case agintSetteiTaisyo
				case 0
					xSql = xSql & " AND ((業態CD=0 AND 店舗CD=0) OR (業態CD=0 AND 店舗CD<>0))" 
				case 1
					xSql = xSql & " AND ((業態CD=0 AND 店舗CD=0) OR (業態CD<>0 AND 店舗CD=0))"
				end select
			end select
			select case cfGetSearchData(xSql,xValue,false)
			case SQL_NG
				call csOutputLogTxt(Err.Number,"afWKUpdate(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
				objConn.RollbackTrans
				call asMsgHTML(4)
				exit function
			case SQL_DATA_NONE
			case SQL_SUCCESS
				'ﾃﾞｰﾀ有り
				xJuhukuFlg = 2
				xTorokuFlg = 2		
			end select
		else
		 '*既にマスタに同識別番号が存在した場合
			xSql = "SELECT ﾁﾗｼ識別番号 FROM M_販促ﾁﾗｼ WHERE 企業CD=" & aglngKigyoCd
			xSql = xSql & " AND (ﾁﾗｼ識別番号=" & Trim(clng(Request("hidSikibetuCD" & xIdx))) & " AND ﾁﾗｼ識別番号<>" & aglngSikibetuCd & ")"
			select case agintSetteiTaisyo
			case 0
			
			case 1
				xSql = xSql & "	AND ((業態CD=0 AND 店舗CD=0) OR (業態CD<>0 AND 店舗CD=0))"		
			case 2
			
			end select
			select case cfGetSearchData(xSql,xValue,false)
			case SQL_NG
				call csOutputLogTxt(Err.Number,"afWKUpdate(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
				objConn.RollbackTrans
				call asMsgHTML(4)
				exit function
			case SQL_DATA_NONE
			case SQL_SUCCESS
				'ﾃﾞｰﾀ有り
				xJuhukuFlg = 2
				xTorokuFlg = 2		
			end select
		end if
		
		'ﾃﾞｰﾀｾｯﾄ
		apstrFromDate=Request("txtYear_S" & xIdx) & "/" & right("0" & request("selMonth_S" & xIdx),2) & "/" & right("0" & request("selDate_S" & xIdx),2)
		if request("txtYear_E" & xIdx)<>"" then
			apstrToDate=Request("txtYear_E" & xIdx) & "/" & right("0" & Request("selMonth_E" & xIdx),2) & "/" & right("0" & Request("selDate_E" & xIdx),2)
		else
			apstrToDate="9999/99/99"
		end if
		if Request("hidOrderby" & xIdx)<>"" then
			apintOrderby = clng(Request("hidOrderby" & xIdx))
		else
			apintOrderby = 9999
		end if
		'SQL文
		xSql = "UPDATE WM_販促ﾁﾗｼ SET ﾁﾗｼ識別番号=" & Trim(clng(Request("hidSikibetuCD" & xIdx))) 
		xSql = xSql & ",ﾁﾗｼ名称='" & Trim(Request("hidSikibetuNm" & xIdx)) & "'"
		xSql = xSql & ",配布区分=" & Trim(clng(Request("hidHaihuKbn" & xIdx)))
		xSql = xSql & ",販促開始='" & apstrFromDate & "'"
		xSql = xSql & ",販促終了='" & apstrToDate & "'"
		xSql = xSql & ",表示優先順位=" & apintOrderby
		xSql = xSql & ",重複ﾌﾗｸﾞ=" & xJuhukuFlg
		xSql = xSql & ",登録ﾌﾗｸﾞ=" & xTorokuFlg
		xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "' AND 企業CD=" & aglngKigyoCd
		select case agintSetteiTaisyo
		case 0
			xSql = xSql & " AND 業態CD=" & Trim(clng(Request("hidGTCd" & xIdx))) & " AND 店舗CD=0"				
		case 1
			xSql = xSql & " AND 業態CD=0 AND 店舗CD=" & Trim(clng(Request("hidGTCd" & xIdx)))				
		case 2
			xSql = xSql & " AND 業態CD=0 AND 店舗CD=0"		
		end select 
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afWKUpdate(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
			objConn.RollbackTrans
			call asMsgHTML(4)
			exit function
		end if
	next

    objConn.CommitTrans    
	
	afWKUpdate = true

End Function
%>

<%
Function afWKUpdate2()
'************************************************************************
'*  関数名      : function afWKUpdate2() 
'*  版数        : 001
'*  機能概要    : ﾜｰｸﾃﾞｰﾀ更新(登録ﾌﾗｸﾞ更新)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql
Dim xResult
Dim xTemp
Dim xTempData()
Dim xIdx
Dim xMeisaiTbl
Dim apstrFromDate
Dim apstrToDate
Dim apintOrderby
Dim xJuhukuFlg
Dim xTorokuFlg
Dim xValue

	afWKUpdate2 = false

	objConn.BeginTrans
	
	'入力内容をUpdate and ｷｰ重複ﾁｪｯｸ
	for xIdx = 0 to Trim(clng(Request("hidDataCnt"))) - 1
		'SQL文
		xSql = "UPDATE WM_販促ﾁﾗｼ SET 登録ﾌﾗｸﾞ=" & Trim(clng(Request("hidChk" & xIdx))) 
		xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "' AND 企業CD=" & aglngKigyoCd
		select case agintSetteiTaisyo
		case 0
			xSql = xSql & " AND 業態CD=" & Trim(clng(Request("hidGTCd" & xIdx))) & " AND 店舗CD=0"				
		case 1
			xSql = xSql & " AND 業態CD=0 AND 店舗CD=" & Trim(clng(Request("hidGTCd" & xIdx)))				
		case 2
			xSql = xSql & " AND 業態CD=0 AND 店舗CD=0"		
		end select
		xSql = xSql & " AND 重複ﾌﾗｸﾞ <> 2"
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afWKUpdate2(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
			objConn.RollbackTrans
			call asMsgHTML(4)
			exit function
		end if
	next

    objConn.CommitTrans    
	
	afWKUpdate2 = true

End Function
%>

<%
Function afDataInsert()
'************************************************************************
'*  関数名      : function afDataInsert() 
'*  版数        : 001
'*  機能概要    : マスタ登録
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql
Dim xResult
Dim xTemp
Dim xTempData()
Dim xIdx
Dim xCampData()
Dim xExistFlg

	afDataInsert = false

	'登録対象の販促ﾁﾗｼ情報を取得
	xSql = "SELECT WM_販促ﾁﾗｼ.業態CD,WM_販促ﾁﾗｼ.店舗CD,販促開始,販促終了,ﾁﾗｼ識別番号,ﾁﾗｼ名称,配布区分,表示優先順位,M_店舗.業態CD "
	xSql = xSql & "FROM WM_販促ﾁﾗｼ LEFT JOIN M_店舗 ON WM_販促ﾁﾗｼ.企業CD=M_店舗.企業CD AND WM_販促ﾁﾗｼ.店舗CD=M_店舗.店舗CD "
	xSql = xSql & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "' "
	xSql = xSql & "AND WM_販促ﾁﾗｼ.企業CD=" & aglngKigyoCd & " AND 登録ﾌﾗｸﾞ=1"
	xResult = cfMkArraySearchData(xSql,xTemp,xTempData,false)
	select case xResult
	case SQL_NG
		'エラー
		call asMsgHTML(99)
		call csOutputLogTxt(err.number, "afDataInsert(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe90")
		exit function
	case SQL_DATA_NONE
		'検索データ無し
		call asMsgHTML(5)
		exit function
	end select

	'登録対象のｷｬﾝﾍﾟｰﾝ商品情報を取得
	xSql = "SELECT 業態CD,店舗CD,ﾁﾗｼ識別番号,販促区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,設定CD1,設定CD2,ｷｬﾝﾍﾟｰﾝ価格,通常ﾒﾆｭｰ表示区分 FROM M_ｷｬﾝﾍﾟｰﾝ "
	xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCD & " AND 店舗CD=" & aglngTenpoCD & " AND ﾁﾗｼ識別番号=" & aglngSikibetuCd
	xResult = cfMkArraySearchData(xSql,xTemp,xCampData,false)
	select case xResult
	case SQL_NG
		'エラー
		call asMsgHTML(99)
		call csOutputLogTxt(err.number, "afDataInsert(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe90")
		exit function
	case SQL_DATA_NONE
		'検索データ無し
		xExistFlg = 0
	case SQL_SUCCESS
		'対象データ有り
		xExistFlg = 1
	end select

	objConn.BeginTrans

	'販促ﾁﾗｼﾏｽﾀ＆ｷｬﾝﾍﾟｰﾝ商品ﾏｽﾀ登録（Delete - Insert）
	for xIdx = 0 to ubound(xTempData,2)
	  '**販促ﾁﾗｼ
		'Delete文
		xSql = "DELETE FROM M_販促ﾁﾗｼ"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & xTempData(0,xIdx)
		xSql = xSql & " AND 店舗CD=" & xTempData(1,xIdx) & " AND ﾁﾗｼ識別番号=" & xTempData(4,xIdx)
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afDataInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
			objConn.RollbackTrans
			call asMsgHTML(1)
			exit function
		end if			
		'Insert文
		xSql = "INSERT INTO M_販促ﾁﾗｼ(企業CD,業態CD,店舗CD,販促開始,販促終了,ﾁﾗｼ識別番号,ﾁﾗｼ名称,"
		xSql = xSql & "ﾁﾗｼ区分,配布区分,表示優先順位,ﾕｰｻﾞID,更新日付) VALUES("
		xSql = xSql & aglngKigyoCd & ","
		xSql = xSql & xTempData(0,xIdx) & "," & xTempData(1,xIdx) & ",'" & xTempData(2,xIdx) & "','"
		xSql = xSql & xTempData(3,xIdx) & "'," & xTempData(4,xIdx) & ",'" & xTempData(5,xIdx) & "',0,"
		xSql = xSql & xTempData(6,xIdx) & "," & xTempData(7,xIdx) & ",'"
		xSql = xSql & Session("LogonID") & "','" & agstrWKDateTime & "')"
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afDataInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
			objConn.RollbackTrans
			call asMsgHTML(1)
			exit function
		end if
		
	  '**ｷｬﾝﾍﾟｰﾝ商品
		if xExistFlg = 1 then
			'複写元でない場合のみ、ｷｬﾝﾍﾟｰﾝ商品の複写処理を実行
			if clng(aglngGyotaiCD) = clng(xTempData(0,xIdx)) and clng(aglngTenpoCD) = clng(xTempData(1,xIdx)) and clng(xTempData(4,xIdx)) = clng(aglngSikibetuCd) then
			else
				'既にｷｬﾝﾍﾟｰﾝ商品ある場合はいったんDelete
				xSql = "DELETE FROM M_ｷｬﾝﾍﾟｰﾝ"
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & xTempData(0,xIdx)
				xSql = xSql & " AND 店舗CD=" & xTempData(1,xIdx) & " AND ﾁﾗｼ識別番号=" & xTempData(4,xIdx)
				objConn.execute xSql
				if err<>0 then
					call csOutputLogTxt(Err.Number,"afDataInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
					objConn.RollbackTrans
					call asMsgHTML(1)
					exit function
				end if
				'復元元のｷｬﾝﾍﾟｰﾝ商品をInsert（全店のときはキャンペーン複写しない）
				if agintSetteiTaisyo <> 2 then
					xSql = "INSERT INTO M_ｷｬﾝﾍﾟｰﾝ "
					xSql = xSql & "SELECT 企業CD," & xTempData(0,xIdx) & "," & xTempData(1,xIdx) & "," & xTempData(4,xIdx) & ","
					xSql = xSql & "販促区分,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,設定CD1,設定CD2,ｷｬﾝﾍﾟｰﾝ価格,通常ﾒﾆｭｰ表示区分,"
					xSql = xSql & "'" & Session("LogonID") & "','" & agstrWKDateTime & "' "
					xSql = xSql & "FROM M_ｷｬﾝﾍﾟｰﾝ "
					xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCD & " "
					xSql = xSql & "AND 店舗CD=" & aglngTenpoCD & " AND ﾁﾗｼ識別番号=" & aglngSikibetuCd
					objConn.execute xSql
					if err<>0 then
						call csOutputLogTxt(Err.Number,"afDataInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
						objConn.RollbackTrans
						call asMsgHTML(1)
						exit function
					end if
				end if
				'設定業態/店舗では使用できないｷｬﾝﾍﾟｰﾝ商品をDelete
				xSql = ""
				select case agintSetteiTaisyoSyoki	
				case 0	'初期設定区分：業態
					select case agintSetteiTaisyo
					case 0
						'業態→業態の場合、ｷｬﾝﾍﾟｰﾝ商品はﾒﾆｭｰCD同じものを複写
						xSql = "DELETE FROM M_ｷｬﾝﾍﾟｰﾝ WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & xTempData(0,xIdx) & " "
						xSql = xSql & "AND 店舗CD=" & xTempData(1,xIdx) & " AND ﾁﾗｼ識別番号=" & xTempData(4,xIdx) & " AND ﾒﾆｭｰCD NOT IN ("
						xSql = xSql & "SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ詳細 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & clng(xTempData(0,xIdx)) & ")"
					case 1
						'業態→店舗の場合、ｷｬﾝﾍﾟｰﾝ商品は業態を考慮したﾒﾆｭｰCD同じものを複写(M_店舗未使用ﾒﾆｭｰも考慮)
						xSql = "DELETE FROM M_ｷｬﾝﾍﾟｰﾝ WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & xTempData(0,xIdx) & " "
						xSql = xSql & "AND 店舗CD=" & xTempData(1,xIdx) & " AND ﾁﾗｼ識別番号=" & xTempData(4,xIdx) & " AND (ﾒﾆｭｰCD NOT IN ("
						xSql = xSql & "SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ詳細 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & clng(xTempData(8,xIdx)) & ") "
						xSql = xSql & "OR ﾒﾆｭｰCD IN (SELECT ﾒﾆｭｰCD FROM M_店舗未使用ﾒﾆｭｰ WHERE 企業CD=" & aglngKigyoCd & " "
						xSql = xSql & "AND 店舗CD=" & clng(xTempData(1,xIdx)) & "))"
					end select
				case 1		'初期設定区分：店舗
					'店舗→店舗の場合、ｷｬﾝﾍﾟｰﾝ商品はﾒﾆｭｰCD同じものを複写(M_店舗未使用ﾒﾆｭｰも考慮)
						xSql = "DELETE FROM M_ｷｬﾝﾍﾟｰﾝ WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & xTempData(0,xIdx) & " "
						xSql = xSql & "AND 店舗CD=" & xTempData(1,xIdx) & " AND ﾁﾗｼ識別番号=" & xTempData(4,xIdx) & " AND (ﾒﾆｭｰCD NOT IN ("
						xSql = xSql & "SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ詳細 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & clng(xTempData(8,xIdx)) & ") "
						xSql = xSql & "OR ﾒﾆｭｰCD IN (SELECT ﾒﾆｭｰCD FROM M_店舗未使用ﾒﾆｭｰ WHERE 企業CD=" & aglngKigyoCd & " "
						xSql = xSql & "AND 店舗CD=" & clng(xTempData(1,xIdx)) & "))"
				end select
				if xSql <> "" then	
					objConn.execute xSql
					if err<>0 then
						call csOutputLogTxt(Err.Number,"afDataInsert(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
						objConn.RollbackTrans
						call asMsgHTML(1)
						exit function
					end if
				end if
			end if
		end if
	next
	
    objConn.CommitTrans
	
	afDataInsert = true

End Function
%>

<%
Function afGetWKData()
'************************************************************************
'*  関数名      : Function afGetWKData() 
'*  版数        : 001
'*  機能概要    : ﾜｰｸﾃﾞｰﾀ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx

	afGetWKData = false
	
	'表示データ取得
	select case agintSetteiTaisyo
	case 0
		xSql = "SELECT WM_販促ﾁﾗｼ.業態CD,業態名称,ﾁﾗｼ識別番号,ﾁﾗｼ名称,配布区分,表示優先順位,販促開始,販促終了,重複ﾌﾗｸﾞ,登録ﾌﾗｸﾞ "
		xSql = xSql & "FROM WM_販促ﾁﾗｼ INNER JOIN M_業態 ON WM_販促ﾁﾗｼ.企業CD=M_業態.企業CD AND WM_販促ﾁﾗｼ.業態CD=M_業態.業態CD "
		xSql = xSql & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "'"
		xSql = xSql & " ORDER BY WM_販促ﾁﾗｼ.業態CD"
	case 1
		xSql = "SELECT WM_販促ﾁﾗｼ.店舗CD,店舗名称,ﾁﾗｼ識別番号,ﾁﾗｼ名称,配布区分,表示優先順位,販促開始,販促終了,重複ﾌﾗｸﾞ,登録ﾌﾗｸﾞ "	
		xSql = xSql & "FROM WM_販促ﾁﾗｼ INNER JOIN M_店舗 ON WM_販促ﾁﾗｼ.企業CD=M_店舗.企業CD AND WM_販促ﾁﾗｼ.店舗CD=M_店舗.店舗CD "
		xSql = xSql & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "'"
		xSql = xSql & " ORDER BY WM_販促ﾁﾗｼ.店舗CD"
	case 2
		xSql = "SELECT '','全店',ﾁﾗｼ識別番号,ﾁﾗｼ名称,配布区分,表示優先順位,販促開始,販促終了,重複ﾌﾗｸﾞ,登録ﾌﾗｸﾞ "	
		xSql = xSql & "FROM WM_販促ﾁﾗｼ "
		xSql = xSql & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "'"
	end select
	xResult = cfMkArraySearchData(xSql,aglngTotalWorkData,agstrGetWorkData,false)
	select case xResult
	case SQL_NG
		'エラー
		call asMsgHTML(99)
		call csOutputLogTxt(err.number, "afGetGyotai(pop_kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe90")
		exit function
	case SQL_DATA_NONE
		'検索データ無し
		call asMsgHTML(3)
		exit function
	end select
	
	afGetWKData = true

End Function
%>

<%
Function afDeleteWKData()
'************************************************************************
'*  関数名      : Function afDeleteWKData() 
'*  版数        : 001
'*  機能概要    : 削除ﾎﾞﾀﾝからの遷移
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx

	afDeleteWKData = false

	xSql = "DELETE FROM WM_販促ﾁﾗｼ "
	xSql = xSql & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrWKDateTime & "' AND WM_販促ﾁﾗｼ.企業CD=" & aglngKigyoCd 
	select case agintSetteiTaisyo
	case 0
		xSql = xSql & " AND WM_販促ﾁﾗｼ.業態CD=" & clng(Request("hidDelGTCode")) & " AND WM_販促ﾁﾗｼ.店舗CD=0"
	case 1
		xSql = xSql & " AND WM_販促ﾁﾗｼ.業態CD=0 AND WM_販促ﾁﾗｼ.店舗CD=" & clng(Request("hidDelGTCode"))		
	end select
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(Err.Number,"afDeleteWKData(pop_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfe90")
		call asMsgHTML(2)
		exit function
	end if	
	
	afDeleteWKData = true

End Function
%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名      : Sub asEditHtml() 
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xKomokuName
Dim xChek1
Dim xChek2
Dim xOrderby
Dim agintYear_S					'開始日付(年)
Dim agintMonth_S				'開始日付(月)
Dim agintDate_S					'開始日付(日)
Dim agintYear_E					'終了日付(年)
Dim agintMonth_E				'終了日付(月)
Dim agintDate_E					'終了日付(日)

	select case agintSetteiTaisyo
	case 0
		xKomokuName = "業態名称"
	case 1
		xKomokuName = "店舗名称"	
	case 2
		xKomokuName = "複写対象"	
	end select

%>
<!--HTML本文開始-->
<body onload="" onunload="">
<form action="pop_meisai.asp" method="POST" name="frmMeisai" onsubmit="return false" target="fraMeisaiPop">
<br>
<table border="0" cellPadding="0" cellSpacing="2" width="100%" height="30px">
	<tr>
		<td width="85%" align="right">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH:100px" 
				onclick="if (afChkFKakunin(<%=aglngTotalWorkData%>)){frmMeisai.submit();}" id="button1" name="button1">
		</td>
		<td align="center">
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH:100px" id="reset1" name="reset1">
		</td>
	</tr>
</table>

<table ALIGN="left" WIDTH="890px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
    <!--見出し-->
    <thead>
	    <tr HEIGHT="25px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		    <td WIDTH="50px" rowspan="2">&nbsp;&nbsp;&nbsp;&nbsp;</td>
		    <td WIDTH="60px" rowspan="2" ALIGN="center"><font color="white">コード</font></td>
		    <td WIDTH="160px" rowspan="2" ALIGN="center"><font color="white"><%=xKomokuName%></font></td>
		    <td WIDTH="100px" ALIGN="center"><font color="white">識別番号</font></td>
		    <td WIDTH="350px" ALIGN="center"><font color="white">チラシ名称</font></td>
		    <td WIDTH="170px" ALIGN="center"><font color="white">配布区分</font></td>
	    </tr>
	    <tr HEIGHT="25px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		    <td WIDTH="450px" ALIGN="center" colspan="2"><font color="white">期&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;間</font></td>
		    <td WIDTH="170px" ALIGN="center"><font color="white">表示優先順位</font></td>
	    </tr>
    </thead>
    <!--明細-->
    <tbody>
        <% for xIdx = 0 to aglngTotalWorkData-1 %>
	    <tr BGCOLOR="<% = MASTER_TABLE_FIELD %>">
		    <td width="50px" align="center" rowspan="2">
			    <input type="button" name="delete<%=xIdx%>" value="削除" onclick="if (afChkFKakunin(<%=aglngTotalWorkData%>)){afClkDeleteBtn(<%=agstrGetWorkData(0,xIdx)%>)}">
		    </td>
		    <td WIDTH="60px" ALIGN="right" rowspan="2">
			    <%=agstrGetWorkData(0,xIdx)%>&nbsp;
			    <input type="hidden" name="hidGTCd<%=xIdx%>" value="<%=agstrGetWorkData(0,xIdx)%>">
		    </td>
		    <td WIDTH="160px" rowspan="2">
			    &nbsp;<%=agstrGetWorkData(1,xIdx)%>			
			    <input type="hidden" name="hidGTCdName<%=xIdx%>" value="<%=agstrGetWorkData(1,xIdx)%>">
		    </td>
		    <td WIDTH="100px">
			    <input type="text" style="width:98%;text-align:right;" name="txtSikibetuCD<%=xIdx%>" value="<%=agstrGetWorkData(2,xIdx)%>" size="12" maxlength="8" onchange="hidSikibetuCD<%=xIdx%>.value=this.value">
			    <input type="hidden" name="hidSikibetuCD<%=xIdx%>" value="<%=agstrGetWorkData(2,xIdx)%>">
		    </td>
		    <td WIDTH="350px">
			    <input type="text" style="width:98%;" name="txtSikibetuNm<%=xIdx%>" value="<%=agstrGetWorkData(3,xIdx)%>" onchange="hidSikibetuNm<%=xIdx%>.value=this.value">
			    <input type="hidden" name="hidSikibetuNm<%=xIdx%>" value="<%=agstrGetWorkData(3,xIdx)%>">			
		    </td>
		    <td WIDTH="170px">
			    <%  '初期ﾁｪｯｸ対象セット
				    if agstrGetWorkData(4,xIdx)="0" then
					    xChek1 = "checked"
					    xChek2 = ""
				    else
					    xChek1 = ""
					    xChek2 = "checked"	
				    end if
			    %>
			    <input type="radio" name="rdoHaihuKbn<%=xIdx%>" value="0" <%=xChek1%> onclick="hidHaihuKbn<%=xIdx%>.value=this.value">配布する&nbsp;
			    <input type="radio" name="rdoHaihuKbn<%=xIdx%>" value="1" <%=xChek2%> onclick="hidHaihuKbn<%=xIdx%>.value=this.value">配布しない
			    <input type="hidden" name="hidHaihuKbn<%=xIdx%>" value="<%=agstrGetWorkData(4,xIdx)%>">						
		    </td>		
	    </tr>
	    <tr BGCOLOR="<% = MASTER_TABLE_FIELD %>">
		    <td WIDTH="450px" colspan="2">
			    <%  '期間from-toをセット
				    agintYear_S=cint(left(agstrGetWorkData(6,xIdx),4))
				    agintMonth_S=cint(mid(agstrGetWorkData(6,xIdx),6,2))
				    agintDate_S=cint(right(agstrGetWorkData(6,xIdx),2))
				    agintYear_E=cint(left(agstrGetWorkData(7,xIdx),4))
				    agintMonth_E=cint(mid(agstrGetWorkData(7,xIdx),6,2))
				    agintDate_E=cint(right(agstrGetWorkData(7,xIdx),2))
			    %>
			    <input type="text" name="txtYear_S<%=xIdx%>" value="<%=agintYear_S%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
			    <select name="selMonth_S<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				    <option value=""></option>
				    <% for xIdx2 = 1 to 12	%>
					    <% if (xIdx2 = cint(agintMonth_S)) then %>
						    <option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					    <%else%>
						    <option value="<%=xIdx2%>"><%=xIdx2%></option>
					    <% end if %>		
				    <% next %>
			    </select>&nbsp;月&nbsp;
			    <select name="selDate_S<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				    <option value=""></option>
				    <% for xIdx2 = 1 to 31	%>
					    <% if (xIdx2 = cint(agintDate_S)) then %>
						    <option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					    <%else%>
						    <option value="<%=xIdx2%>"><%=xIdx2%></option>
					    <% end if %>		
				    <% next %>
			    </select>&nbsp;日&nbsp;&nbsp;～&nbsp;&nbsp;
			    <% if cint(agintMonth_E)<>99 then	%>
			    <input type="text" name="txtYear_E<%=xIdx%>" value="<%=agintYear_E%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
			    <select name="selMonth_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				    <option value=""></option>
				    <% for xIdx2 = 1 to 12	%>
					    <% if (xIdx2 = cint(agintMonth_E)) then %>
						    <option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					    <%else%>
						    <option value="<%=xIdx2%>"><%=xIdx2%></option>
					    <% end if %>		
				    <% next %>
			    </select>&nbsp;月&nbsp;
			    <select name="selDate_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				    <option value=""></option>
				    <% for xIdx2 = 1 to 31	%>
					    <% if (xIdx2 = cint(agintDate_E)) then %>
						    <option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					    <%else%>
						    <option value="<%=xIdx2%>"><%=xIdx2%></option>
					    <% end if %>		
				    <% next %>
			    </select>&nbsp;日		
			    <% else	%>
			    <input type="text" name="txtYear_E<%=xIdx%>" value="" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">年&nbsp;
			    <select name="selMonth_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				    <option value=""></option>
				    <% for xIdx2 = 1 to 12	%>
					    <option value="<%=xIdx2%>"><%=xIdx2%></option>
				    <% next %>
			    </select>&nbsp;月&nbsp;
			    <select name="selDate_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				    <option value=""></option>
				    <% for xIdx2 = 1 to 31	%>
					    <option value="<%=xIdx2%>"><%=xIdx2%></option>
				    <% next %>							
			    </select>&nbsp;日	
			    <% end if	%>			
		    </td>
		    <td WIDTH="170px">
			    <%	'優先順位9999の場合はNull表示
				    if agstrGetWorkData(5,xIdx) = "9999" then
					    xOrderby = ""
				    else
					    xOrderby = agstrGetWorkData(5,xIdx)
				    end if
			    %>
			    <input type="text" name="txtOrderby<%=xIdx%>" value="<%=xOrderby%>" size="12" maxlength="4" onchange="hidOrderby<%=xIdx%>.value=this.value" style="text-align:right;">
			    <input type="hidden" name="hidOrderby<%=xIdx%>" value="<%=agstrGetWorkData(5,xIdx)%>">			
		    </td>
	    </tr>
	    <% next %>
    </tbody>
</table>
	
	<input type="hidden" name="hidSetteiTaisyo" value="<%=Request("hidSetteiTaisyo")%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrWKDateTime%>">
	<input type="hidden" name="hidDelGTCode">
	<input type="hidden" name="hidPhase">	
	<input type="hidden" name="hidSessionId" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSikibetuCd" value="<%=aglngSikibetuCd%>">
	<input type="hidden" name="hidDataCnt" value="<%=aglngTotalWorkData%>">
	<input type="hidden" name="hidSetteiTaisyoSyoki" value="<%=agintSetteiTaisyoSyoki%>">
	<input type="hidden" name="hidGyotaiCDMoto" value="<%=aglngGyotaiCD%>">
	<input type="hidden" name="hidTenpoCDMoto" value="<%=aglngTenpoCD%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditHtml2()
'************************************************************************
'*  関数名      : Sub asEditHtml2() 
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim xKomokuName
Dim xChek1
Dim xChek2
Dim xOrderby
Dim agintYear_S					'開始日付(年)
Dim agintMonth_S				'開始日付(月)
Dim agintDate_S					'開始日付(日)
Dim agintYear_E					'終了日付(年)
Dim agintMonth_E				'終了日付(月)
Dim agintDate_E					'終了日付(日)

	select case agintSetteiTaisyo
	case 0
		xKomokuName = "業態名称"
	case 1
		xKomokuName = "店舗名称"	
	case 2
		xKomokuName = "複写対象"	
	end select
	
	xIdx = -1

%>
<!--HTML本文開始-->
<body onload="" onunload="">
<form action="pop_meisai.asp" method="POST" name="frmMeisai" onsubmit="return false" target="fraMeisaiPop">
<br>
<table border="0" cellPadding="0" cellSpacing="2" width="100%" height="30px">
	<tr>
		<td width="85%" align="right">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH:100px" 
				onclick="if (afChkFKakunin(<%=Trim(clng(Request("hidDataCnt")))%>-1)){frmMeisai.submit();}" id="button1" name="button1">
		</td>
		<td align="center">
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH:100px" id="reset1" name="reset1">
		</td>
	</tr>
</table>
<!--見出し-->
<table ALIGN="left" WIDTH="890px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="25px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td WIDTH="50px" rowspan="2">&nbsp;&nbsp;&nbsp;&nbsp;</td>
		<td WIDTH="60px" rowspan="2" ALIGN="center"><font color="white">コード</font></td>
		<td WIDTH="160px" rowspan="2" ALIGN="center"><font color="white"><%=xKomokuName%></font></td>
		<td WIDTH="100px" ALIGN="center"><font color="white">識別番号</font></td>
		<td WIDTH="350px" ALIGN="center"><font color="white">チラシ名称</font></td>
		<td WIDTH="170px" ALIGN="center"><font color="white">配布区分</font></td>
	</tr>
	<tr HEIGHT="25px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td WIDTH="450px" ALIGN="center" colspan="2"><font color="white">期&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;間</font></td>
		<td WIDTH="170px" ALIGN="center"><font color="white">表示優先順位</font></td>
	</tr>
</table>
<!--明細-->
<div style="overflow-y: auto;width:100%;height:430px; position:absolute; left: 5px; top: 100px;">
<table ALIGN="left" WIDTH="890px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<% for xIdx3 = 0 to Trim(clng(Request("hidDataCnt")))-1 %>
	<% if Request("hidDelGTCode")=Request("hidGTCd" & xIdx3) or agintSetteiTaisyo=2 then %>

	<% else %>
		<% xIdx = xIdx + 1 %>
		<% 'xIdx = xIdx3 %>
	<tr BGCOLOR="<% = MASTER_TABLE_FIELD %>">
		<td width="50px" align="center" rowspan="2">
			<input type="button" name="delete<%=xIdx%>" value="削除" onclick="if (afChkFKakunin(<%=Trim(clng(Request("hidDataCnt")))%>-1)){afClkDeleteBtn(<%=Trim(clng(Request("hidGTCd" & xIdx3)))%>)}">
		</td>
		<td WIDTH="60px" ALIGN="right" rowspan="2">
			<%=Trim(clng(Request("hidGTCd" & xIdx3)))%>&nbsp;
			<input type="hidden" name="hidGTCd<%=xIdx%>" value="<%=Trim(clng(Request("hidGTCd" & xIdx3)))%>">
		</td>
		<td WIDTH="160px" rowspan="2">
			&nbsp;<%=Trim(Request("hidGTCdName" & xIdx3))%>			
			<input type="hidden" name="hidGTCdName<%=xIdx%>" value="<%=Trim(Request("hidGTCdName" & xIdx3))%>">
		</td>
		<td WIDTH="100px">
			<input type="text" style="width:98%;text-align:right;" name="txtSikibetuCD<%=xIdx%>" value="<%=Trim(clng(Request("hidSikibetuCD" & xIdx3)))%>" size="12" maxlength="8" onchange="hidSikibetuCD<%=xIdx%>.value=this.value">
			<input type="hidden" name="hidSikibetuCD<%=xIdx%>" value="<%=Trim(clng(Request("hidSikibetuCD" & xIdx3)))%>">
		</td>
		<td WIDTH="350px">
			<input type="text" style="width:98%;" name="txtSikibetuNm<%=xIdx%>" value="<%=Trim(Request("hidSikibetuNm" & xIdx3))%>" onchange="hidSikibetuNm<%=xIdx%>.value=this.value">
			<input type="hidden" name="hidSikibetuNm<%=xIdx%>" value="<%=Trim(Request("hidSikibetuNm" & xIdx3))%>">			
		</td>
		<td WIDTH="170px">
			<%  '初期ﾁｪｯｸ対象セット
				if Trim(clng(Request("hidHaihuKbn" & xIdx3)))="0" then
					xChek1 = "checked"
					xChek2 = ""
				else
					xChek1 = ""
					xChek2 = "checked"	
				end if
			%>
			<input type="radio" name="rdoHaihuKbn<%=xIdx%>" value="0" <%=xChek1%> onclick="hidHaihuKbn<%=xIdx%>.value=this.value">配布する&nbsp;
			<input type="radio" name="rdoHaihuKbn<%=xIdx%>" value="1" <%=xChek2%> onclick="hidHaihuKbn<%=xIdx%>.value=this.value">配布しない
			<input type="hidden" name="hidHaihuKbn<%=xIdx%>" value="<%=Trim(clng(Request("hidHaihuKbn" & xIdx3)))%>">						
		</td>		
	</tr>
	<tr BGCOLOR="<% = MASTER_TABLE_FIELD %>">
		<td WIDTH="450px" colspan="2">
			<%  '期間from-toをセット
				agintYear_S=cint(Request("txtYear_S" & xIdx3))
				agintMonth_S=cint(Request("selMonth_S" & xIdx3))
				agintDate_S=cint(Request("selDate_S" & xIdx3))
				if Request("txtYear_E" & xIdx3)<>"" then
					agintYear_E=cint(Request("txtYear_E" & xIdx3))
					agintMonth_E=cint(Request("selMonth_E" & xIdx3))
					agintDate_E=cint(Request("selDate_E" & xIdx3))
				else
					agintYear_E = 9999
					agintMonth_E = 99
					agintDate_E = 99
				end if
			%>
			<input type="text" name="txtYear_S<%=xIdx%>" value="<%=agintYear_S%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
			<select name="selMonth_S<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx2 = 1 to 12	%>
					<% if (xIdx2 = cint(agintMonth_S)) then %>
						<option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					<%else%>
						<option value="<%=xIdx2%>"><%=xIdx2%></option>
					<% end if %>		
				<% next %>
			</select>&nbsp;月&nbsp;
			<select name="selDate_S<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx2 = 1 to 31	%>
					<% if (xIdx2 = cint(agintDate_S)) then %>
						<option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					<%else%>
						<option value="<%=xIdx2%>"><%=xIdx2%></option>
					<% end if %>		
				<% next %>
			</select>&nbsp;日&nbsp;&nbsp;～&nbsp;&nbsp;
			<% if cint(agintMonth_E)<>99 then	%>
			<input type="text" name="txtYear_E<%=xIdx%>" value="<%=agintYear_E%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">年&nbsp;
			<select name="selMonth_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx2 = 1 to 12	%>
					<% if (xIdx2 = cint(agintMonth_E)) then %>
						<option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					<%else%>
						<option value="<%=xIdx2%>"><%=xIdx2%></option>
					<% end if %>		
				<% next %>
			</select>&nbsp;月&nbsp;
			<select name="selDate_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx2 = 1 to 31	%>
					<% if (xIdx2 = cint(agintDate_E)) then %>
						<option value="<%=xIdx2%>" selected><%=xIdx2%></option>
					<%else%>
						<option value="<%=xIdx2%>"><%=xIdx2%></option>
					<% end if %>		
				<% next %>
			</select>&nbsp;日		
			<% else	%>
			<input type="text" name="txtYear_E<%=xIdx%>" value="" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">年&nbsp;
			<select name="selMonth_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx2 = 1 to 12	%>
					<option value="<%=xIdx2%>"><%=xIdx2%></option>
				<% next %>
			</select>&nbsp;月&nbsp;
			<select name="selDate_E<%=xIdx%>" style="HEIGHT: 22px; WIDTH: 40px">
				<option value=""></option>
				<% for xIdx2 = 1 to 31	%>
					<option value="<%=xIdx2%>"><%=xIdx2%></option>
				<% next %>							
			</select>&nbsp;日	
			<% end if	%>			
		</td>
		<td WIDTH="170px">
			<%	'優先順位9999の場合はNull表示
				if Request("hidOrderby" & xIdx3) = "9999" then
					xOrderby = ""
				else
					xOrderby = Request("hidOrderby" & xIdx3)
				end if
			%>
			<input type="text" name="txtOrderby<%=xIdx%>" value="<%=xOrderby%>" size="12" maxlength="4" onchange="hidOrderby<%=xIdx%>.value=this.value" style="text-align:right;">
			<input type="hidden" name="hidOrderby<%=xIdx%>" value="<%=Request("hidOrderby" & xIdx3)%>">			
		</td>
	</tr>
	<% end if %>
	<% next %>
</table>
</div>		
	<input type="hidden" name="hidSetteiTaisyo" value="<%=Request("hidSetteiTaisyo")%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrWKDateTime%>">
	<input type="hidden" name="hidDelGTCode">
	<input type="hidden" name="hidPhase">	
	<input type="hidden" name="hidSessionId" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSikibetuCd" value="<%=aglngSikibetuCd%>">
	<input type="hidden" name="hidDataCnt" value="<%=Trim(clng(Request("hidDataCnt")))-1%>">
	<input type="hidden" name="hidSetteiTaisyoSyoki" value="<%=agintSetteiTaisyoSyoki%>">
	<input type="hidden" name="hidGyotaiCDMoto" value="<%=aglngGyotaiCD%>">
	<input type="hidden" name="hidTenpoCDMoto" value="<%=aglngTenpoCD%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asKakuninHTML()
'************************************************************************
'*  関数名      : Sub asKakuninHTML() 
'*  版数        : 001
'*  機能概要    : 確認HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xKomokuName
Dim xChek
Dim xJuhuku
Dim xHaihuKbn
Dim xOrderby
Dim xYear_S
Dim xMonth_S
Dim xDate_S
Dim xYear_E
Dim xMonth_E
Dim xDate_E
Dim xDateStart
Dim xDateEnd

	select case agintSetteiTaisyo
	case 0
		xKomokuName = "業態名称"
	case 1
		xKomokuName = "店舗名称"	
	case 2
		xKomokuName = "店舗名称"	
	end select

%>
<!--HTML本文開始-->
<body onload="" onunload="">
<form action="pop_meisai.asp" method="POST" name="frmMeisai" onsubmit="return false" target="fraMeisaiPop">
<br>
<table border="0" cellPadding="0" cellSpacing="2" width="100%" height="30px">
	<tr>
		<td width="85%" align="right">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH:100px" 
				onclick="if (afChkToroku()){frmMeisai.submit();}" id="button1" name="button1">
		</td>
		<td align="center">
		<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH:100px" id="button2" name="button2" onclick="afClkModoruBtn();">
		</td>
	</tr>
</table>
<!--見出し-->
<table ALIGN="left" WIDTH="890px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="25px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td WIDTH="80px" rowspan="2">&nbsp;&nbsp;&nbsp;&nbsp;</td>
		<td WIDTH="60px" rowspan="2" ALIGN="center"><font color="white">コード</font></td>
		<td WIDTH="160px" rowspan="2" ALIGN="center"><font color="white"><%=xKomokuName%></font></td>
		<td WIDTH="100px" ALIGN="center"><font color="white">識別番号</font></td>
		<td WIDTH="350px" ALIGN="center"><font color="white">チラシ名称</font></td>
		<td WIDTH="140px" ALIGN="center"><font color="white">配布区分</font></td>
	</tr>
	<tr HEIGHT="25px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td WIDTH="450px" ALIGN="center" colspan="2"><font color="white">期&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;間</font></td>
		<td WIDTH="140px" ALIGN="center"><font color="white">表示優先順位</font></td>
	</tr>
</table>
<div style="overflow-y: auto;width:100%;height:430px; position:absolute; left: 5px; top: 100px;">
<!--明細-->
<table ALIGN="left" WIDTH="890px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<% for xIdx = 0 to aglngTotalWorkData-1 %>
		<% if agstrGetWorkData(8,xIdx)="1" then 'ｷｰ重複の場合背景色変更 %>	
		<tr BGCOLOR="Gold">
		<% elseif agstrGetWorkData(8,xIdx)="2" then '更新不可の場合背景色変更 %>	
		<tr BGCOLOR="SandyBrown">
		<% else %>
		<tr BGCOLOR="<% = MASTER_TABLE_FIELD %>">
		<% end if %>
			<% '登録の場合ﾁｪｯｸをつける 
			if agstrGetWorkData(9,xIdx)="1" then 
				xChek="checked"
				xJuhuku = ""
			elseif agstrGetWorkData(9,xIdx)="2" then 
				xChek="disabled"
				xJuhuku = "<br>登録不可"
			else 
				xChek=""
				xJuhuku = "<br>上書き"
			end if
			%> 
			<td WIDTH="79px" align="center" rowspan="2">
				<input type="checkbox" name="chkbox<%=xIdx%>" value="<%=agstrGetWorkData(9,xIdx)%>" <%=xChek%> 
						onclick="if (this.checked){frmMeisai.hidChk<%=xIdx%>.value='1'} else {frmMeisai.hidChk<%=xIdx%>.value='0'}"><%=xJuhuku%>
				<input type="hidden" name="hidChk<%=xIdx%>" value="<%=agstrGetWorkData(9,xIdx)%>">
			</td>
			<td WIDTH="60px" ALIGN="right" rowspan="2">
				<%=agstrGetWorkData(0,xIdx)%>&nbsp;
				<input type="hidden" name="hidGTCd<%=xIdx%>" value="<%=agstrGetWorkData(0,xIdx)%>">
			</td>
			<td WIDTH="160px" rowspan="2">
				&nbsp;<%=agstrGetWorkData(1,xIdx)%>			
			</td>
			<td WIDTH="100px" align="right">
				<%=agstrGetWorkData(2,xIdx)%>&nbsp;
				<input type="hidden" name="hidSikibetuCD<%=xIdx%>" value="<%=agstrGetWorkData(2,xIdx)%>">
			</td>
			<td WIDTH="350px">
				&nbsp;<%=agstrGetWorkData(3,xIdx)%>
				<input type="hidden" name="hidSikibetuNm<%=xIdx%>" value="<%=agstrGetWorkData(3,xIdx)%>">			
			</td>
			<%
			if agstrGetWorkData(4,xIdx)="0" then
				xHaihuKbn="配布する"
			else
				xHaihuKbn="配布しない"			
			end if
			%>
			<td WIDTH="140px" align="center">
				<%=xHaihuKbn%>
				<input type="hidden" name="hidHaihuKbn<%=xIdx%>" value="<%=agstrGetWorkData(4,xIdx)%>">						
			</td>		
		</tr>
		<% if agstrGetWorkData(8,xIdx)="1" then 'ｷｰ重複の場合背景色変更 %>	
		<tr BGCOLOR="Gold">
		<% elseif agstrGetWorkData(8,xIdx)="2" then '更新不可の場合背景色変更 %>	
		<tr BGCOLOR="SandyBrown">
		<% else %>
		<tr BGCOLOR="<% = MASTER_TABLE_FIELD %>">
		<% end if %>
			<%  '期間from-toをセット
			xYear_S=cint(left(agstrGetWorkData(6,xIdx),4))
			xMonth_S=cint(mid(agstrGetWorkData(6,xIdx),6,2))
			xDate_S=cint(right(agstrGetWorkData(6,xIdx),2))
			xYear_E=cint(left(agstrGetWorkData(7,xIdx),4))
			xMonth_E=cint(mid(agstrGetWorkData(7,xIdx),6,2))
			xDate_E=cint(right(agstrGetWorkData(7,xIdx),2))
			xDateStart = xYear_S & "年&nbsp;" & xMonth_S & "月&nbsp;" & xDate_S & "日&nbsp;&nbsp;～&nbsp;&nbsp;"
			if xYear_E = "9999" then
				xDateEnd = "（終了指定なし）"
			else
				xDateEnd = xYear_E & "年&nbsp;" & xMonth_E & "月&nbsp;" & xDate_E & "日"
			end if
			%>
			<td WIDTH="450px" align="right" colspan="2">
				<%=xDateStart%><%=xDateEnd%>&nbsp;
				<input type="hidden" name="txtYear_S<%=xIdx%>" value="<%=xYear_S%>">
				<input type="hidden" name="selMonth_S<%=xIdx%>" value="<%=xMonth_S%>">
				<input type="hidden" name="selDate_S<%=xIdx%>" value="<%=xDate_S%>">
				<input type="hidden" name="txtYear_E<%=xIdx%>" value="<%=xYear_E%>">
				<input type="hidden" name="selMonth_E<%=xIdx%>" value="<%=xMonth_E%>">
				<input type="hidden" name="selDate_E<%=xIdx%>" value="<%=xDate_E%>">
			</td>
			<%	'優先順位9999の場合はNull表示
			if agstrGetWorkData(5,xIdx) = "9999" then
				xOrderby = ""
			else
				xOrderby = agstrGetWorkData(5,xIdx)
			end if
			%>
			<td WIDTH="140px" align="right">
				<%=xOrderby%>&nbsp;
				<input type="hidden" name="hidOrderby<%=xIdx%>" value="<%=agstrGetWorkData(5,xIdx)%>">			
			</td>
		</tr>
		<% next %>
</table>
</div>
	<input type="hidden" name="hidSetteiTaisyo" value="<%=Request("hidSetteiTaisyo")%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrWKDateTime%>">
	<input type="hidden" name="hidPhase">	
	<input type="hidden" name="hidSessionId" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSikibetuCd" value="<%=aglngSikibetuCd%>">
	<input type="hidden" name="hidDataCnt" value="<%=aglngTotalWorkData%>">
	<input type="hidden" name="hidSetteiTaisyoSyoki" value="<%=agintSetteiTaisyoSyoki%>">
	<input type="hidden" name="hidGyotaiCDMoto" value="<%=aglngGyotaiCD%>">
	<input type="hidden" name="hidTenpoCDMoto" value="<%=aglngTenpoCD%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asMsgHTML(apintMsgCd)
'************************************************************************
'*  関数名　　: asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "複写元の販促チラシは他のユーザによって既に削除されています"
	case 1
		apstrMsg = "ワークの作成処理に失敗しました"
	case 2
		apstrMsg = "ワークの削除処理に失敗しました"
	case 3
		apstrMsg = "複写先データが存在しません"
	case 4
		apstrMsg = "ワークの更新処理に失敗しました"
	case 5
		apstrMsg = "登録対象のデータが存在しません"
	case 6
		apstrMsg = "登録処理に失敗しました"
	case 10
		apstrMsg = "登録処理が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
%>
<body>
<form action="pop_meisai.asp" name="frmMeisai" method="post" target="fraMeisaiPop">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
	<tr align="center">
		<td>
			<font color="red"><strong><%=apstrMsg%></strong></font>
		</td>
	</tr>
	</table>
	</center>
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidSetteiTaisyo" value="<%=Request("hidSetteiTaisyo")%>">
	<input type="hidden" name="hidSikibetuCd" value="<%=Request("hidSikibetuCd")%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrWKDateTime%>">
	<input type="hidden" name="hidSetteiTaisyoSyoki" value="<%=agintSetteiTaisyoSyoki%>">
	<input type="hidden" name="hidGyotaiCDMoto" value="<%=aglngGyotaiCD%>">
	<input type="hidden" name="hidTenpoCDMoto" value="<%=aglngTenpoCD%>">
</form>
</body>
</html>
<% 
End sub
%>
