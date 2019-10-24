<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ?t?@?C?????@?@: meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?U?q?o?^?I???×?a?E?d?i?￢
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@	 :  2002/01/07 Ver 001 ?A???d001?A?・?e  by ?{?e
'*  更新履歴　　　: 2007/11/05 Rev 7.11.05 [M_店舗住所]レイアウト変更に伴う修正  by Iiduka
'*          　　　:                        (ポケットフーズ対応)
'************************************************************************
Response.Buffer = TRUE 
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
	function asWindowChk()
	{
		if (subWin==null){
			return true;
		}
		if (subWin.closed){
			return true;
		}else{
			subWin.close();
		}
	}
	<% call csFuncIsBlank %>
	<% call csFuncToHankaku %>
	<% call csFuncChkLength %>
	<% call csFuncIsNumeric %>
	//ブラウザの戻るボタンを無効化
		history.forward();
	function afKoushin_Chk(){
		if (afDataCheck()==false){return false;}
		if (confirm("更新しますか？")==false){return false;}
		return true
	}
	function afSakujyo_Chk(){
		if (confirm("削除しますか？")==false){return false;}else{return true}
	}	
	function afTouroku_Chk(){
		if (afDataCheck()==false){return false;}
		if (confirm("登録しますか？")==false){return false;}
		return true
	}	
	function afDataCheck(){
	//氏名チェック
	if (csFuncChkLength(document.frmMeisai.txtShimei,20)==false){return false;}
	if (csFuncIsBlank(document.frmMeisai.txtShimei,"氏名")==false){return false;}
	//カナ氏名チェック
	if (csFuncIsBlank(document.frmMeisai.txtKShimei,"カナ氏名")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKShimei)==false){return false;}
	//郵便番号
	if (csFuncToHankaku(document.frmMeisai.txtYubin)==false){return false;}
	//住所チェック
	if (csFuncChkLength(document.frmMeisai.txtJyusyo,50)==false){return false;}
	if ((document.frmMeisai.selDM.value==1)==true){
		if (csFuncIsBlank(document.frmMeisai.txtJyusyo,"住所")==false){return false};
	}
	//電話番号チェック
	if (csFuncToHankaku(document.frmMeisai.txtDenwa)==false){return false;}
	//FAX電話番号チェック
	if (csFuncToHankaku(document.frmMeisai.txtFAX)==false){return false;}
	//携帯電話番号チェック
	if (csFuncToHankaku(document.frmMeisai.txtKeitai)==false){return false;}
	//メールアドレスチェック
	if (csFuncToHankaku(document.frmMeisai.txtMail)==false){return false;}
	//会社名チェック
	if (csFuncChkLength(document.frmMeisai.txtKaisyamei,20)==false){return false;}
	if ((document.frmMeisai.selHouKojin.value==0)==true){
		if (csFuncIsBlank(document.frmMeisai.txtKaisyamei,"会社名")==false){return false};}
	//カナ会社名チェック	
	if ((document.frmMeisai.selHouKojin.value==0)==true){
		if (csFuncIsBlank(document.frmMeisai.txtKKaisyamei,"カナ会社名")==false){return false};}
	if (csFuncToHankaku(document.frmMeisai.txtKKaisyamei)==false){return false;}
	//肩書チェック
	if (csFuncChkLength(document.frmMeisai.txtKatagaki,20)==false){return false;}
	//部署チェック
	if (csFuncChkLength(document.frmMeisai.txtBusyo,20)==false){return false;}
	//役職チェック
	if (csFuncChkLength(document.frmMeisai.txtYakusyoku,20)==false){return false;}
	//メモチェック
	if (csFuncChkLength(document.frmMeisai.txtMemo,40)==false){return false;}
	//内線チェック
	if (csFuncToHankaku(document.frmMeisai.txtNaisen)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtNaisen)==false){return false;}
	//担当者コードチェック
	if (csFuncToHankaku(document.frmMeisai.txtTanto)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtTanto)==false){return false;}
	
	//記念日チェック
	if ((document.frmMeisai.selKinenMonth.value==99&&document.frmMeisai.selKinenDay.value!=99)
	||(document.frmMeisai.selKinenMonth.value!=99&&document.frmMeisai.selKinenDay.value==99)){
		alert("記念日が正しく設定されていません");
		document.frmMeisai.selKinenMonth.focus;
		return false;
	}
	//生年月日チェック
	if (csFuncToHankaku(frmMeisai.txtBirthYear)==false){return false;}
	if (csFuncToHankaku(frmMeisai.selBirthMonth)==false){return false;}
	if (csFuncToHankaku(frmMeisai.selBirthDay)==false){return false;}
	if (csFuncIsNumeric(frmMeisai.txtBirthYear)==false){return false}
	if (csFuncIsNumeric(frmMeisai.selBirthMonth)==false){return false}
	if (csFuncIsNumeric(frmMeisai.selBirthDay)==false){return false}
	frmMeisai.hidBirthday.value=SetDate(frmMeisai.selNengo.value,frmMeisai.txtBirthYear.value,frmMeisai.selBirthMonth.value,frmMeisai.selBirthDay.value);
	switch(ChkDate(document.frmMeisai.hidBirthday.value,frmMeisai.selNengo,true)){
		case 0: if (frmMeisai.selNengo.value=='' && frmMeisai.txtBirthYear.value=='' && frmMeisai.selBirthMonth.value=='' && frmMeisai.selBirthDay.value==''){
					break;
				}else{
					alert("生年月日の入力に誤りがあります");
					frmMeisai.selNengo.focus();return false;break;}
		case 99: return false;break;
		case 1: 
	}
	return true;
	}
//日付をセットする
function SetDate(xChkDate,xYear,xMonth,xDay)
{
	if (xChkDate.length == 0 || xYear.length == 0 || xMonth.length == 0 || xDay.length == 0){return('');}
	
	var xAddYear=eval(xChkDate.slice(0,4)) - 1;
	xYear = eval(xYear) + eval(xAddYear);
	if (xMonth.length == 1){xMonth = '0' + xMonth;}
	if (xDay.length == 1){xDay = '0' + xDay;}
	return(xYear + '/' + xMonth + '/' + xDay);
}
	//日付チェック
function ChkDate(xDate,xChkDate,xFlg)
{
	if (xDate.length == 0){return(0);}
	
	var xNumDate=xDate.replace('/','').replace('/','');
	var xChkFrom=xChkDate.value.slice(0,10).replace('/','').replace('/','');
	var xChkTo=xChkDate.value.slice(10,21).replace('/','').replace('/','');
	
	//妥当性チェック
	var xYear=xNumDate.slice(0,4);
	var xMonth=xNumDate.slice(4,6);
	var xDay=xNumDate.slice(6,8);
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	if (xYear==''){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
				return (99);
			}}
		
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
				return (99);
			}}
		
	}
	//年号チェック
	if ((eval(xNumDate) >= eval(xChkFrom)) && (eval(xNumDate) <= eval(xChkTo))){
		return (1);
	}else{
		if (xFlg==true){
			alert("年号が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
				return (99);
			}else{return (1);}
			}
	}
}
	-->
	</script>
	<%		
Dim agintError			'エラーコード
Dim aglngKigyoCD		'企業CD
Dim agintPhase			'フェイズ
Dim agintKokyakuCD		'顧客CD
Dim agstrSQL			
Dim agTemp
Dim agarrMeisai()
Dim agintPhaseIchiran	'遷移フェイズ
Dim agNewKokyakuCD		'新顧客CD
Dim agstrSysDate		'システム日付
Dim agstrSyainNM		'社員名
Dim agintKbn			'店舗区分
Dim agArrKinen()		'記念理由配列
Dim aglngTotalData		'検索件数
Dim agintKinenFLG		'区分の有り無し
Dim agintKiteichi		'規定値ﾌﾗｸﾞ
Dim agarrOya()
Dim agstrOya
Dim aglngOya
Dim agarrKo()
Dim agstrKo
Dim aglngKo
Dim agstrTenpoDataTbl()
Dim agstrTenpoDataCnt
Dim agNengoTbl()
Dim agNengoTbl_B()

	call asMain
	
Sub asMain()
'************************************************************
'ファイル名	 ：sub asmain
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apintidx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCD = Session("wk_ComCd")
	agintKokyakuCD = Request("hidCD")
	agintPhase		= Request("hidPhase")							'フェイズ(0:検索 1:登録 2:削除)
	agintPhaseIchiran = Request("hidPhaseIchiran")					'遷移フェイズ(0:新規 1:更新)
	agintError = 0

	if agintPhase = 0 then
		for apintidx = 0 to 6
			select case apintidx
			case 0
				call afGetKbn()
			case 1
				call afGetTenpo()
			case 2
				call afGetNengo()
			case 3
				call afGetKinen
			case 4
				call afSerchData()
			case 5
				call afSetJava
			case 6
				call asSetHTML
			end select	
			if agintError <> 0 then
				call asMsgHTML
				exit sub
			end if
		next
		call csOpenSyainSubWin()
		call csOpenJyusyoSubWin()
		call asJava
	else
		if agintPhaseIchiran = 0 then 
			if afGetCode = false then exit sub
		end if
		IF cfConnectDatabase = FALSE then
			agintError = SQL_NG
			call asMsgHTML
			exit sub
		END IF
		'ﾄﾗﾝｻﾞｸｼｮﾝ
		objConn.BeginTrans		
		for apintidx = 0 to 1
			select case apintidx
			case 0
				call afDeleteData
			case 1
				if agintPhase = 1 then call afInsertData
			end select
			if agintError <> 0 then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans		
				call cfCloseDatabase 
				call asMsgHTML
				exit sub
			end if
		next
		'ｺﾐｯﾄ
		objConn.CommitTrans	
		call cfCloseDatabase 
		
		agintError = SQL_SUCCESS
		call asMsgHTML
	end if
	
end sub

function afGetKbn
'************************************************************
'ファイル名	 ：function afGetKbn
'版数		 ：001
'機能概要	 ：店舗区分取得
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/08 Ver 001 版数を001とする  by 宮城
'*************************************************************
	agstrSQL = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCD & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfGetSearchData(agstrSQL,agTemp,True)	
	case SQL_SUCCESS
		agintKbn = agTemp
	case SQL_DATA_NONE
		agintError = 9999
		exit function
	case SQL_NG
		agintError = SQL_NG
		exit function
	end select
end function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/24 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	aplngTenpoCd = Session("wk_BrcCD")

	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	agstrSQL = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=0 "
			   			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		agstrSQL = agstrSQL & _
				   " and 店舗CD = " & aplngTenpoCd
	end if

	agstrSQL = agstrSQL & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(agstrSQL,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 9999
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function

function afGetNengo()
'************************************************************************
'*  関数名　　: function afGetNengo() 
'*  版数　　　: 001
'*  機能概要　: 年号を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
dim xTemp

on error resume next

	afGetNengo = false
	
	agstrSQL = "SELECT 元号名称,開始年月日,終了年月日 FROM M_元号 ORDER BY 並び順"
	select case cfMkArraySearchData(agstrSQL,xTemp,agNengoTbl,true)
	case SQL_DATA_NONE
		agintError = 9999
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		exit function	
	end select
	
	agstrSQL = "SELECT 元号名称,開始年月日,終了年月日 FROM M_元号 ORDER BY 生年月日並び順"
	select case cfMkArraySearchData(agstrSQL,xTemp,agNengoTbl_B,true)
	case SQL_DATA_NONE
		agintError = 9999
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		exit function	
	end select

	afGetNengo = true
	
End function

function afGetKinen
'************************************************************
'ファイル名	 ：function afGetKinen
'版数		 ：001
'機能概要	 ：記念日理由名称取得
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/08 Ver 001 版数を001とする  by 宮城
'*************************************************************
	
	agintKinenFLG = 0
	agstrSQL = "select CD,名称 from I_区分 where 企業CD = " & aglngKigyoCD & " AND 種別 = 0"
	
	select case cfMkArraySearchData(agstrSQL,aglngTotalData,agArrKinen,true)
	case SQL_NG
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE	
		agintKinenFLG = 1
	end select
	
end function

function afGetCode
'************************************************************
'ファイル名	 ：function afGetCode
'版数		 ：001
'機能概要	 ：顧客CDを連番でセット
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/08 Ver 001 版数を001とする  by 宮城
'*************************************************************
	afGetCode = false
	
	agstrSQL = "select max(顧客CD) from I_顧客 "
	agstrSQL = agstrSQL & " where 企業CD = " & aglngKigyoCD

	select case cfGetSearchData(agstrSQL,agTemp,True)	
	case SQL_NG
		agintError = SQL_NG
		call asMsgHTML
		exit function
	case SQL_DATA_NONE	
		agNewKokyakuCD = 1
	case SQL_SUCCESS
		agNewKokyakuCD = ccur(cfSetZero(agTemp)) + 1
	end select
	agintKokyakuCD = agNewKokyakuCD
	
	afGetCode = true
end function

function afDeleteData
'************************************************************
'ファイル名	 ：function afDeleteData
'版数		 ：001
'機能概要	 ：削除処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/08 Ver 001 版数を001とする  by 宮城
'*************************************************************
	afDeleteData = false 
	
	agstrsql = "delete from I_顧客 where 企業CD = " & Session("wk_ComCd") & " and 顧客CD = " & agintKokyakuCD
	
	select case cfExecSql(agstrSQL)
	case FALSE
		agintError = SQL_NG
		exit function
	case true	
	end select
	
	afDeleteData = true
	
end function

function afInsertData
'************************************************************
'ファイル名	 ：function afInsertData
'版数		 ：001
'機能概要	 ：登録処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/08 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apstrBirth
Dim apstrKinen
Dim apstrTanto
Dim apTemp
Dim apstrSetaiNushi
Dim apstrHoujinKojin
Dim apstrYubinNB

	afInsertData = false
	
	agstrSysDate = cfSetdatetime()				'更新日付
	
	apstrBirth = request("hidBirthday")
	if apstrBirth = "" then
		apstrbirth = "9999/99/99"
	end if
	'if request("txtKinenYear") <> "" then		'記念日
	'	apTemp = right("0000" & request("txtKinenYear"),4)
	'else
	'	apTemp = "9999"
	'end if
	apstrKinen = request("selKinenMonth") & "/" & request("selKinenDay")
	
	if request("txtTanto") = "" then			'担当者CD
		apstrTanto = "null"
	else
		apstrTanto = request("txtTanto")
	end if
	if request("txtYubin") <> "" then
		apstrYubinNB = left(request("txtYubin"),3) & "-" & right(request("txtYubin"),4)
	end if
	'if request("selSetai") = 0 then				'世帯主区分
	'	apstrSetaiNushi= "null"
	'else
	'	apstrSetaiNushi= request("selSetai")
	'end if
	
	'if request("selHouKojin") = 0 then			'法人個人区分
	'	apstrHoujinKojin= "null"
	'else
	'	apstrHoujinKojin= request("selHouKojin")
	'end if
	
	agstrsql = "insert into I_顧客 (企業CD,店舗CD,顧客CD,氏名,ｶﾅ氏名,性別,生年月日,郵便番号,住所,電話番号,FAX番号,"
	agstrsql = agstrsql & "携帯電話,メールアドレス,記念CD,記念日,法人個人区分,会社名,ｶﾅ会社名,肩書,部署,役職"
	agstrsql = agstrsql & ",内線,顧客区分,世帯主区分,DM区分,担当者CD,メモ,ﾕｰｻﾞID,更新日付) "
	agstrsql = agstrsql & "values(" & Session("wk_ComCd") & "," & request("selTenpo") & "," & agintKokyakuCD & ",'" & request("txtShimei") & "'" 
	agstrsql = agstrsql & ",'" & request("txtKShimei")  & "'," & request("selSeibetu")
	agstrsql = agstrsql & ",'" & apstrBirth & "'"
	agstrsql = agstrsql & ",'" & apstrYubinNB & "','" & request("txtJyusyo") & "','" & request("txtDenwa") & "'" 
	agstrsql = agstrsql & ",'" & request("txtFAX") & "','" & request("txtKeitai") & "','" & trim(request("txtMail")) & "'"
	agstrsql = agstrsql & ",'" & trim(request("selKinenRiyu")) & "','" & apstrKinen & "'"
	agstrsql = agstrsql & "," & request("selHouKojin") & ",'" & trim(request("txtKaisyamei")) & "','" & trim(request("txtKKaisyamei")) & "'"
	agstrsql = agstrsql & ",'" & trim(request("txtKatagaki")) & "','" & trim(request("txtBusyo")) & "','" & trim(request("txtYakusyoku")) & "'"
	agstrsql = agstrsql & ",'" & request("txtNaisen") & "'," & request("selKokyaku") & "," & request("selSetai")
	agstrsql = agstrsql & "," & request("selDM") & "," & apstrTanto & ",'" & request("txtMemo") & "'"
	agstrsql = agstrsql & ",'GIF190','" & agstrSysDate & "')" 
	
	select case cfExecSql(agstrSQL)
	case FALSE
		agintError = SQL_NG
		exit function
	case true	
	end select
	
	'agstrsql = "insert into I_顧客実績 (企業CD,顧客CD,来店店舗,ﾕｰｻﾞID,更新日付) "
	'agstrsql = agstrsql & " values(" & Session("wk_ComCd") & "," & Session("wk_BrcCD")  &"," & agintKokyakuCD
	'agstrsql = agstrsql & ",'GIF190','" & agstrSysDate & "')" 
	
	'select case cfExecSql(agstrSQL)
	'case FALSE
	'	agintError = SQL_NG
	'	exit function
	'case true	
	'end select
	
	afInsertData = true
	
end function

function afSerchData
'************************************************************
'ファイル名	 ：function afSetData
'版数		 ：001
'機能概要	 ：対象データ検索処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************

	afSerchData = false
	if agintPhaseIchiran <> 0 then
		agstrSQL = "select 企業CD,店舗CD,顧客CD,氏名,ｶﾅ氏名,性別,生年月日"
		agstrSQL = agstrSQL & ",郵便番号,住所,電話番号,FAX番号,携帯電話"
		agstrSQL = agstrSQL & ",ﾒｰﾙｱﾄﾞﾚｽ,記念CD,記念日,法人個人区分,会社名"
		agstrSQL = agstrSQL & ",ｶﾅ会社名,肩書,部署,役職,内線"
		agstrSQL = agstrSQL & ",顧客区分,世帯主区分,DM区分,担当者CD,ﾒﾓ"
		agstrSQL = agstrSQL & ",ﾕｰｻﾞID,更新日付"
		agstrSQL = agstrSQL & " from I_顧客 "
		agstrSQL = agstrSQL & " where 企業CD = " & aglngKigyoCD
		agstrSQL = agstrSQL & " AND 顧客CD = " & agintKokyakuCD

		select case cfMkArraySearchData(agstrSQL,agTemp,agarrMeisai,True)	
		case SQL_NG
			agintError = SQL_NG
			exit function
		case SQL_DATA_NONE	
			agintError = SQL_DATA_NONE
			exit Function
		end select
		if agarrMeisai(25,0) <> "" and not isnull(agarrMeisai(25,0)) then
			agstrSQL = "select 氏名 from M_社員 where 企業CD = " & aglngKigyoCD & " and 社員CD = " &	agarrMeisai(25,0)
			select case cfGetSearchData(agstrSQL,agTemp,True)	
			case SQL_NG
				agintError = SQL_NG
				exit function
			case SQL_DATA_NONE	
				agstrSyainNM = ""
			case SQL_SUCCESS
				agstrSyainNM = agTemp
			end select
		end if
	else
		redim preserve agarrMeisai(26,0)
		agarrMeisai(1,0) = 999999				'店舗CD
		agarrMeisai(2,0) = "*"					'顧客CD未設定
		agarrMeisai(6,0) = "9999/99/99"			'生年月日
		agarrMeisai(14,0) = "9999/99/99"		'記念日
	end if
	afSerchData = true
	
end function

function afSetJava
'************************************************************
'* ファイル名	  ：function afSetJava
'* 版数           ：001
'* 機能概要		  ：親子コンボ
'* 戻り値		  ：無し
'* 備考         　:
'* 更新履歴       : 2002/01/24 Ver 001 版数を001とする  by 宮城
'* 更新履歴 　　　: 2007/11/05 Rev 7.11.05 [M_店舗住所]レイアウト変更に伴う修正  by Iiduka
'*          　　　:                        (ポケットフーズ対応)
'************************************************************
	'60をとりあえずセット。後々顧客コントロールマスタより店舗別の郵便番号CDを取得??
	
	afSetJava = false
	
	agstrSQL = "select 着店CD,上位住所 from M_住所 left join M_店舗住所 on M_住所.上位住所 = M_店舗住所.都道府県名 + M_店舗住所.市区町村名"
	agstrSQL = agstrSQL & " where 企業CD = " & aglngKigyoCD & " AND 店舗CD = " & Session("WK_BrcCD")
	agstrSQL = agstrSQL & " group by 着店CD,上位住所"
	agstrSQL = agstrSQL & " order by 着店CD"
	
	agstrOya = cfMkArraySearchData(agstrSQL,aglngOya,agarrOya,true)
	select case agstrOya
	case SQL_NG
		agintError = SQL_NG
		exit function
	end select
	'-----第１階層
	call csMoveArray(agarrOya,cgintFirst)						'配列セット
	
	agstrSQL = "select 着店CD,新郵便番号,M_住所.町域名 from M_住所 left join M_店舗住所 on M_住所.上位住所 = M_店舗住所.都道府県名 + M_店舗住所.市区町村名"
	agstrSQL = agstrSQL & " where 企業CD = " & aglngKigyoCD & " AND 店舗CD = " & Session("WK_BrcCD")
	agstrSQL = agstrSQL & " order by 着店CD,新郵便番号"

	agstrKo = cfMkArraySearchData(agstrSQL,aglngKo,agarrKo,true)
	select case agstrKo
	case SQL_NG
		agintError = SQL_NG
		exit function
	end select
	'-------------第２階層
	cgstrSecondValueNm	= "valko"									'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtko"									'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntko"									'リストカウント JAVA格納配列名
	call csMoveArray(agarrKo,cgintSecond)							'配列セット
	call csMakeSecondArray(agstrKo,aglngOya,0,0,1,2)				'Java配列セット
	call csResetSel
			
	'関数呼出
	call csChgSecondListValue()
	
	agstrSQL = "SELECT 着店CD FROM M_住所 inner join M_店舗住所 on 上位住所 = 都道府県名 + 市区町村名 WHERE 企業CD = " & aglngKigyoCD & " AND 店舗CD = " & Session("WK_BrcCD") & " AND 規定ﾌﾗｸﾞ = 1"
	select case cfGetSearchData(agstrSQL,agTemp,True)	
	case SQL_SUCCESS
		agintKiteichi = agTemp
	case SQL_NG
		agintError = SQL_NG
		exit function
	end select
	
	afSetJava = true
	
end function

sub asSetHTML
'************************************************************
'*ファイル名		：sub asSetHTML
'*版数			：001
'*機能概要		：検索結果HTML表示
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim apintidx
Dim apFlg
Dim apstrDefNengo
Dim apstrDefYear
Dim apstrDefMonth
Dim apstrDefDay
Dim i
%>	<%if aglngOya <> "0" then%>
	<body onUnload="asWindowChk();" onload="document.frmMeisai.selKenmei.onchange();">
	<%else%>
	<body onUnload="asWindowChk();">
	<%end if%>
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp">
	<br>
	<table align="center" WIDTH="480px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">顧客コード</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<label style="height:20px;"><%=agarrMeisai(2,0)%></label>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名称</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<%if agintKBN <> "0" then%>
				<select name="selTenpo" style="WIDTH: 190px">
				<%
					for apintidx=0 to ubound(agstrTenpoDataTbl,2)
				%>
					<%if ccur(agarrMeisai(1,0)) = ccur(agstrTenpoDataTbl(0,apintidx)) then%>
						<option value="<% = agstrTenpoDataTbl(0,apintidx)%>" selected><% = agstrTenpoDataTbl(1,apintidx) %></option>
					<%else%>
						<option value="<% = agstrTenpoDataTbl(0,apintidx)%>"><% = agstrTenpoDataTbl(1,apintidx) %></option>
					<%end if %>
				<%
					next
				%>
				</select>
			<%else%>
				<label><% = agstrTenpoDataTbl(1,0)%></label>
				<input type="hidden" name="selTenpo" value="<%=agstrTenpoDataTbl(0,0) %>">
			<%end if%>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">氏名</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtShimei" maxlength="20" style="WIDTH: 250px" value="<%=agarrMeisai(3,0)%>">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">カナ氏名</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtKShimei" maxlength="20" style="WIDTH: 250px" value="<%=agarrMeisai(4,0)%>">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">性別</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selSeibetu">
					<%if cint(cfSetZero(agarrMeisai(5,0))) = 0 then %>
						<option value="0" selected>男性</option>
					<%else%>
						<option value="0">男性</option>
					<%end if%>
					<%if cint(cfSetZero(agarrMeisai(5,0))) = 1 then %>
						<option value="1" selected>女性</option>
					<%else%>
						<option value="1">女性</option>
					<%end if%>
				</select>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">生年月日</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
			
				<SELECT name="selNengo" style="HEIGHT: 21px;WIDTH: 55px;">
				<OPTION value=""></OPTION>
				<%call afSeekNengo(cstr(agarrMeisai(6,0)),apstrDefNengo,apstrDefYear,apstrDefMonth,apstrDefDay)
				Response.Write apstrDefNengo
				for i=0 to ubound(agNengoTbl_B,2)
					if agNengoTbl_B(1,i) <= cstr(agarrMeisai(6,0)) and agNengoTbl_B(2,i) >= cstr(agarrMeisai(6,0)) then%>
						<OPTION SELECTED value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
					<%else%>
						<OPTION value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
					<%end if
				next%></SELECT>
				<%if cstr(agarrMeisai(6,0)) = "9999/99/99" then%>
					<input type="text" style="text-align:right;HEIGHT: 21px;WIDTH: 25px;" name="txtBirthYear" value="" maxlength="2">年
					<input type="text" style="text-align:right;HEIGHT: 21px;WIDTH: 25px;" name="selBirthMonth" maxlength="2" value="">月
					<input type="text" style="text-align:right;HEIGHT: 21px;WIDTH: 25px;" name="selBirthDay" maxlength="2" value="">日
				<%else%>
					<input type="text" style="text-align:right;HEIGHT: 21px;WIDTH: 25px;" name="txtBirthYear" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" style="text-align:right;HEIGHT: 21px;WIDTH: 25px;" name="selBirthMonth" maxlength="2" value="<%=cstr(apstrDefMonth)%>">月
					<input type="text" style="text-align:right;HEIGHT: 21px;WIDTH: 25px;" name="selBirthDay" maxlength="2" value="<%=cstr(apstrDefDay)%>">日
				<%end if%>
			</td>	
		</tr>
		<%if aglngOya <> "0" then%>
		<tr>
			<td width="20%" align="center" bgcolor=<% = GI_TABLE_TITLE %>>
				<font color="white">上位住所検索</font>
			</td>
			<td width="80%" bgcolor=<% = GI_TABLE_FIELD %> colspan="2">
				<select name="selKenmei" onchange="csChgSecondListValue(frmMeisai.selCyo,frmMeisai.selKenmei.selectedIndex,
						null,false,false,valko,txtko,cntko);">
					<%call csMakeList(agarrOya,0,1,agintKiteichi,false,clng(aglngOya))%>
				</select>	
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor=<% = GI_TABLE_TITLE %>>
				<font color="white">町域名検索</font>
			</td>
			<td width="60%" bgcolor=<% = GI_TABLE_FIELD %> colspan="1">
				<select name="selCyo" style="width:200px;">
				</select>
			</td>
			<td width="20%" bgcolor=<% = GI_TABLE_FIELD %> colspan="1">
				<input type="button" value="住所反映" style="HEIGHT: 23px; width: 100px;" name="btnHanei"
				 onclick="document.frmMeisai.txtYubin.value=document.frmMeisai.selCyo.value;
				 if ((txtko[document.frmMeisai.selKenmei.selectedIndex][document.frmMeisai.selCyo.selectedIndex]=='他に掲載がない場合')==false){
				 document.frmMeisai.txtJyusyo.value=document.frmMeisai.selKenmei[document.frmMeisai.selKenmei.selectedIndex].innerText + txtko[document.frmMeisai.selKenmei.selectedIndex][document.frmMeisai.selCyo.selectedIndex];}
				 else{document.frmMeisai.txtJyusyo.value=document.frmMeisai.selKenmei[document.frmMeisai.selKenmei.selectedIndex].innerText;}
				 document.frmMeisai.txtJyusyo.focus();"> 
			</td>
		</tr>
		<%end if%>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">郵便番号</font>
			</td>
			<td width="60%" align="left" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type=text name='txtYubin' value=<%=agarrMeisai(7,0)%>>(例) 999-9999
			</td>
			<td width="20%" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
				<input type="button" value="住所検索" style="HEIGHT: 23px; WIDTH: 100px" name="JKensaku" onclick="afSearchJyusyo();">
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">住所</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtJyusyo" maxlength="50" style="WIDTH: 300px" value="<%=agarrMeisai(8,0)%>">
				<%if cint(cfSetZero(agarrMeisai(24,0))) = 1 then %>
					<label id="lblJyusyo"><img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17></label>
				<%else%>
					<label id="lblJyusyo"></label>
				<%end if%>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">方書</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtKatagaki" maxlength="20" style="WIDTH: 250px" value="<%=agarrMeisai(18,0)%>">
			</td>
		</tr>
		
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">電話番号</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtDenwa" maxlength="12" style="WIDTH: 150px" value="<%=agarrMeisai(9,0)%>">(例) 99-9999-9999
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">FAX番号</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtFAX" maxlength="12" style="WIDTH: 150px" value="<%=agarrMeisai(10,0)%>">(例) 99-9999-9999
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">携帯電話</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtKeitai" maxlength="13" style="WIDTH: 150px" value="<%=agarrMeisai(11,0)%>">(例) 999-9999-9999
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">メールアドレス</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtMail" maxlength="50" style="WIDTH: 350px" value="<%=agarrMeisai(12,0)%>">
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">記念日</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selKinenMonth">
				<option value="99"></option>
				<%	for apintIdx = 1 to 12		
						if cint(left(cstr(agarrMeisai(14,0)),2)) = apintidx then%>
							<option value="<% = right("00" & cstr(apintIdx),2) %>" selected><%=apintIdx%></option>
						<%else%>
							<option value="<% = right("00" & cstr(apintIdx),2) %>"><%=apintIdx%></option>
						<%end if
					next%>
				</select>月
				<select name="selKinenDay">
				<option value="99"></option>
				<%	for apintIdx = 1 to 31	
					if cint(right(cstr(agarrMeisai(14,0)),2)) = apintidx then%>
						<option value="<% = right("00" & cstr(apintIdx),2) %>" selected><%=apintIdx%></option>
					<%else%>
						<option value="<% = right("00" & cstr(apintIdx),2) %>"><%=apintIdx%></option>
					<%end if
					next%>	
				</select>日
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">記念理由</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selKinenRiyu">
				<%if agintKinenFLG = 0 then %>
					<option value="0"></option>
					<%call csMakeList(agArrKinen,0,1,agarrMeisai(13,0),false,clng(aglngTotalData))
				 else%>
					 <option value="0">　　　</option>
				<%end if%>
				</select>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">法人・個人区分</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selHouKojin" 
				onchange="if ((document.frmMeisai.selHouKojin.value==0)==true)
				{lblKaisya.innerHTML='<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>';
				lblKaisyaKN.innerHTML='<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>';}
				else{lblKaisya.innerHTML='';lblKaisyaKN.innerHTML='';}">
					<%if cint(cfSetZero(agarrMeisai(15,0))) = 0 then %>
						<option value="0" selected>法人</option>
					<%else%>
						<option value="0">法人</option>
					<%end if%>
					<%if cint(cfSetZero(agarrMeisai(15,0))) then %>
						<option value="1" selected>個人</option>
					<%else%>
						<option value="1">個人</option>
					<%end if%>
				</select>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">会社名</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtKaisyamei" maxlength="30" style="WIDTH: 250px" value="<%=agarrMeisai(16,0)%>">
				<%if cint(cfSetZero(agarrMeisai(15,0))) = 0 then %>
					<label id="lblKaisya"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></label>
				<%else%>
					<label id="lblKaisya"></label>
				<%end if%>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">カナ会社名</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtKKaisyamei" maxlength="30" style="WIDTH: 250px" value="<%=agarrMeisai(17,0)%>">
				<%if cint(cfSetZero(agarrMeisai(15,0))) = 0 then %>
					<label id="lblKaisyaKN"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></label>
				<%else%>
					<label id="lblKaisyaKN"></label>
				<%end if%>
			</td>
		</tr>

		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">部署</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtBusyo" maxlength="20" style="WIDTH: 250px" value="<%=agarrMeisai(19,0)%>">
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">役職</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtYakusyoku" maxlength="20" style="WIDTH: 250px" value="<%=agarrMeisai(20,0)%>">
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">内線</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtNaisen" maxlength="4" style="WIDTH: 50px" value="<%=agarrMeisai(21,0)%>">
			</td>
		</tr>
		<!--<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">顧客区分</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selKokyaku">
					<%if cint(cfSetZero(agarrMeisai(22,0))) = 0 then %>
						<option value="0" selected>団体</option>
					<%else%>
						<option value="0">団体</option>
					<%end if%>
					<%if cint(cfSetZero(agarrMeisai(22,0))) = 1 then %>
						<option value="1" selected>宴会</option>
					<%else%>
						<option value="1">宴会</option>
					<%end if%>
				</select>
			</td>
		</tr>-->
		<input type="hidden" name="selKokyaku" value="0">
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">世帯主区分</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selSetai">
					<%if cint(cfSetZero(agarrMeisai(23,0))) = 0 then %>
						<option value="0" selected></option>
					<%else%>
						<option value="0"></option>
					<%end if%>
					<%if cint(cfSetZero(agarrMeisai(23,0))) = 1 then %>
						<option value="1" selected>世帯主</option>
					<%else%>
						<option value="1">世帯主</option>
					<%end if%>
				</select>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">DM区分</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selDM" onchange="if ((document.frmMeisai.selDM.value==1)==true){
				lblJyusyo.innerHTML='<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>';
				}else{lblJyusyo.innerHTML='';}">
					<%if cint(cfSetZero(agarrMeisai(24,0))) = 0 then %>
						<option value="0" selected>不可</option>
					<%else%>
						<option value="0">不可</option>
					<%end if%>
					<%if cint(cfSetZero(agarrMeisai(24,0))) = 1 then %>
						<option value="1" selected>可</option>
					<%else%>
						<option value="1">可</option>
					<%end if%>
				</select>
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">担当者コード</font>
			</td>
			<td width="60%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
				<input type="text" name="txtTanto" maxlength="8" style="text-align:right;WIDTH: 100px" value="<%=agarrMeisai(25,0)%>">
				<label id="idSyainNm"><%=agstrSyainNM%></label>
			</td>
			<td width="20%" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
				<input type="button" value="担当者検索" style="HEIGHT: 25px; WIDTH: 100px" name="Kensaku" onclick="afSearchSyain();">
			</td>
		</tr>
		<tr>
			<td width="20%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">メモ</font>
			</td>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap colspan="2">
				<input type="text" name="txtMemo" maxlength="40" style="WIDTH: 350px" value="<%=agarrMeisai(26,0)%>">
			</td>
		</tr>
	</table>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<tr align="center">
		<%if agintPhaseIchiran = 0 then%>
		<td>
			<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="if (afTouroku_Chk()){frmMeisai.submit();}">
		</td>
		<%else%>
		<td>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="if (afKoushin_Chk()){frmMeisai.submit();}">
		</td>
		<td>
			<input type="button" value="削除" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="if (afSakujyo_Chk()){frmMeisai.hidPhase.value=2;frmMeisai.submit();}">
		</td>
		<%end if%>
		<td>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1" onclick="reset();document.frmMeisai.selDM.onchange();document.frmMeisai.selHouKojin.onchange();">
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidCD" value="<%=agarrMeisai(2,0)%>">
	<input type="hidden" name="hidSysdate" value="<%=format(now,"yyyy/mm/dd")%>">
	<input type="hidden" name="hidPhaseIchiran" value="<%=agintPhaseIchiran%>">
	<input type="hidden" name="hidBirthday" value="">
	</form>
	</body>
	</html>
<%
end sub

sub asJava
Dim apintIdx
%>
<script Language="JavaScript">
<!--
	//社員検索
	function afSearchSyain()
	{
	var xDate;
		xDate = frmMeisai.hidSysdate.value;
		csOpenSyainSubWin('idSyainNm','frmMeisai.txtTanto',<%=Session("wk_ComCd")%>,<%=Session("wk_BrcCd")%>,xDate,<%=agintKbn%>);
		}
	//住所検索
	function afSearchJyusyo()
	{
	var xDate;
		csOpenJyusyoSubWin('frmMeisai.txtJyusyo','frmMeisai.txtYubin','60')
		}

	var apHTML;
	function afsetHTML(xFlg)
	{
		if (xFlg==0){
			//apHTML = " <select name='txtYubin' onchange='csChgSecondListValue(frmMeisai.selKo,frmMeisai.txtYubin.selectedIndex,"
			//apHTML = apHTML + " null,true,false,valko,txtko,cntko);'><option value=''></option>"
			//<%'for apintIdx = 0 to ubound(agarrOya,2) %>
			//	<%'if cstr(agarrMeisai(6,0)) = cstr(agarrOya(1,apintIdx)) then%>
			//		apHTML = apHTML + " <option value=<%' = Replace(agarrMeisai(6,0),"-","")%>// selected><%'=agarrMeisai(6,0)%>//</option>"
			//	<%'else%>
			//		apHTML = apHTML + " <option value=<%' = agarrOya(0,apintIdx) %>//><%' = agarrOya(1,apintIdx) %>//</option>"
			//	<%'end if%>
			//<'%	next %>
			//apHTML = apHTML + " </select>"
			//idYubinBangou.innerHTML = apHTML;
		}
		else{
			//apHTML = "<input type=text name='txtYubin' value=<%'=agarrMeisai(6,0)%>>"
			//idYubinBangou.innerHTML = apHTML;
		}
	}
-->
</script>
<%
end sub

function afSeekNengo(xDate,ByRef xNengo,ByRef xYear,ByRef xMonth,ByRef xDay)
'************************************************************************
'*  関数名　　: function afSeekNengo() 
'*  版数　　　: 001
'*  機能概要　: 西暦から和暦のデータを得る
'*  引数　　　: xDate:9999/99/99,xNengo:年号,xYear:年,xMonth:月,xDay:日
'*  戻り値　　: xNengo:年号,xYear:年,xMonth:月,xDay:日
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/24 Ver 2.0.0 和暦換算を年月日から判断するように修正 by 山村
'************************************************************************
dim xTemp
dim i

	xNengo = ""
	xYear = ""
	xMonth = ""
	xDay = ""
	
	if isnull(xDate) then exit function
	if cstr(xDate) = "" then exit function
	
	xYear = left(xDate,4)
	xMonth = cint(mid(xDate,6,2))
	xDay = cint(right(xDate,2))
	'年号検索
	for i=0 to ubound(agNengoTbl,2)
		if xDate >= agNengoTbl(1,i) and xDate <= agNengoTbl(2,i) then
			xYear = cint(xYear) - cint(left(agNengoTbl(1,i),4)) + 1
			xNengo = agNengoTbl(0,i)
			exit for
		end if
	next

End function

sub asMsgHTML()
'***********************************************
'*ファイル名   ：sub asMsgHTML
'*版数　　　　　:001
'*機能概要　　　:メッセージ
'*戻り値　　　　:無し
'*備考　　　　　:
'*更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'***********************************************
dim apstrMsg


	select case agintError
	case 9999
		apstrMsg = "店舗マスタに必要なデータが存在しません"
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "他のユーザによってデータが削除されました"
	case SQL_DATA_NONE
		apstrMsg = "対象データが存在しません"
	case SQL_SUCCESS
		if agintPhase = 1 then
			if agintPhaseIchiran = 0 then
				apstrMsg = "正常に登録が終了しました"
			else
				apstrMsg = "正常に更新が終了しました"
			end if
		else
			apstrMsg = "正常に削除が終了しました"
		end if
	end select
	%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><strong><%=apstrMsg%></strong></font>
		</td>
	</tr>
	</table>
	</body>
	</html>
<%end sub%>