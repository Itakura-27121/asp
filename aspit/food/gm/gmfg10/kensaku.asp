<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 003
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　      : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>仕分グループ設定マスタ</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<script Language="JavaScript">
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
// 表示件数の規定値取得処理
function afGetDefaultKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=10;
	}
	for (var apIdx = 0; apIdx < frmKensaku.selKensu.length; apIdx++) {
		if (frmKensaku.selKensu[apIdx].value == apintKensu) {
			frmKensaku.selKensu[apIdx].selected = true;
		} else {
			frmKensaku.selKensu[apIdx].selected = false;
		}
	}
}
// 表示件数の規定値設定処理
function afSetDefaultKensu()
{
	var apintKensu = frmKensaku.selKensu[frmKensaku.selKensu.selectedIndex].value;
	csSetCookie("DefaultKensu",apintKensu);
	return apintKensu;
}

	//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}	
//対象日チェック
function afTaisyobiChk()
{	
	//システム日付以降はエラー
	if (!afNengetuChk()){
		return false;
	}
	if (document.frmKensaku.Taisyo_Year.value == 0) {
		if (document.frmKensaku.Taisyo_Month.value == 0) {
			if (document.frmKensaku.Taisyo_Day.value == 0) {
				//日付指定無し
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.Taisyo_Day.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.Taisyo_Month.focus();
			return false;
		}
	} else {
		if (document.frmKensaku.Taisyo_Month.value != 0) {
			if (document.frmKensaku.Taisyo_Day.value != 0) {
				//日付妥当性チェック<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>
				//日付妥当性チェックEND
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.Taisyo_Day.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.Taisyo_Month.focus();
			return false;
		}
	}
	
	if (document.frmKensaku.selTenpoList.value == "") {	
		alert("選択された営業所には仕分グループが設定されていません");
		return false;
	}

	// ついでにSQLチェック（txtShokuzaiCD_F）<%csChkSQL "parent.fraKensaku.frmKensaku.txtShokuzaiCD_F"%>
	// ついでにSQLチェック（txtShokuzaiCD_T）<%csChkSQL "parent.fraKensaku.frmKensaku.txtShokuzaiCD_T"%>
	// ついでに文字数チェック（txtShokuzaiNM）<%csChkLength "parent.fraKensaku.frmKensaku.txtShokuzaiNM", 50%>
	return true;
}
//年月チェック(検索ボタン押下時)
	function afNengetuChk()
	{
		var xDate;
		var xMonth = document.frmKensaku.Taisyo_Month.value;
		var xDay = document.frmKensaku.Taisyo_Day.value;
		
		xDate = document.frmKensaku.Taisyo_Year.value ;
		//月のフォーマット
		if (xMonth.length == 1){
			xDate = xDate + "0" + xMonth;
		}else{
			xDate = xDate + xMonth;
		}
		//日のフォーマット
		if (xDay.length == 1){
			xDate = xDate + "0" + xDay;
		}else{
			xDate = xDate + xDay;
		}
		//システム月以後はエラー
		if (frmKensaku.hidDate.value<xDate){
			alert("未来データの入力できません");
			return false;
		}
		
		return true;
	}
//-->
</script>

<%
	Call csSetCookie
	Call csGetCookie
'変数宣言
Dim aglngGyosyaCd						'所属業者CD
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID
Dim agstrHacchuDataTbl()				'発注分類保存配列
Dim agintHacchuDataCnt					'発注分類保存配列・件数
Dim agstrGyotaiHacchuDataTbl()			'業態発注分類保存配列
Dim agintGyotaiHacchuDataCnt			'業態発注分類保存配列・件数
Dim agstrDaibunruiDataTbl()				'大分類名保存配列
Dim agintDaibunruiDataCnt				'大分類名保存配列・件数
Dim agstrShiireDataTbl()				'店舗仕入先保存配列
Dim agintShiireDataCnt					'店舗仕入先保存配列・件数
Dim agstrKigyoShiireDataTbl()			'企業仕入先保存配列
Dim agintKigyoShiireDataCnt				'企業仕入先保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agstrGyotaiDataTbl()				'業態保存配列
Dim agintGyotaiDataCnt					'業態保存配列・件数
Dim agstrKigyoDataTbl()					'企業保存配列
Dim agintKigyoDataCnt					'企業保存配列・件数
Dim agintError							'エラー処理コード
Dim apintI								'カウンタ
Dim agstrSql
Dim agintTenpoKbn						'店舗区分
Dim agblnResultFlg_S					'仕入先検索結果フラグ
Dim agblnResultFlg_H					'発注分類検索結果フラグ
Dim agblnResultFlg_GH					'業態発注分類検索結果フラグ
Dim agblnResultFlg_M					'店舗検索結果フラグ
Dim agblnResultFlg_GM					'業態検索結果フラグ
Dim agblnResultFlg_K					'発注分類検索結果フラグ
Dim agblnResultFlg_D					'大分類検索結果フラグ

Dim agstrSessionID						'セッションID
Dim agintKidouFlg						'起動元フラグ
Dim agstrTopTbl()						'第一階層用配列	2001/11/16	miyagi

Dim cgstrValueNm
Dim cgstrCountNm

Dim apintLoopCnt

	call asMain()

	call csOpenSiireSubWin()
	call csOpenTenpoSubWin()
	'データベース接続解除
	Call cfCloseDatabase


Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	'DB接続
	call cfConnectDatabase	
	
	'☆☆☆☆☆☆☆☆☆☆☆  共通部分 START ☆☆☆☆☆☆☆☆☆☆
	agintKidouFlg = 0			
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID
			
	'仕入先起動 or 企業起動		
	if  Session("wk_ComType") = 2 then
		agintKidouFlg = 1
	end if
	

	'☆☆☆☆☆☆☆☆☆☆☆  共通部分 END  ☆☆☆☆☆☆☆☆☆☆☆☆
	
		agintKidouFlg = 1			'仕入先起動
		
		'仕入先企業から支店データ取得
		if Not (afGetKigyo()) then
			call asErrorHTML
			exit sub
		end if
		
		'検索条件の仕分グループデータ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
		
		'-----店舗第１階層
		call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
		
		
		'-------------店舗第２階層
		cgstrSecondValueNm	= "valMeisyo"									'名称リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtMeisyo"									'名称リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntMeisyo"									'名称リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrGyotaiDataTbl,cgintSecond)					'配列セット(業態)
		call csMakeSecondArray(agblnResultFlg_GM,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
		call csResetSel
		
				'関数呼出
		call csChgSecondListValue()
		call csChgThirdListValue()
		
		'HTML文作成
		call asGyosyaMakeHTML()

		
		exit sub
		
	
End Sub

Function afGetKigyo()
'************************************************************************
'*  関数名      : Function afGetKigyo()
'*  版数        : 001
'*  機能概要    : 検索条件の企業データ取得(仕入先起動時)
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋 1
'************************************************************************
Dim apblnResult
	
	dim xFlgint 
	xFlgint = clng(Session("wk_BrcCd"))
	
	afGetKigyo = false


	agstrSql = " SELECT 営業所CD, 営業所略称 FROM M_仕入先営業所 " & _
			   "WHERE 仕入先CD = " & aglngKigyoCd
	
	
	if xFlgint <> 0 then 
		agstrSql = agstrSql & " And 営業所CD=" & xFlgint
	else
		agstrSql = agstrSql &  " UNION SELECT    0 as 営業所CD, '未設定'  as  営業所略称"
	end if


	agstrSql = agstrSql &  " UNION SELECT 9999 as 営業所CD,'全営業所' as  営業所略称"
	
	
	agstrSql = agstrSql & " ORDER BY 営業所CD"

	apblnResult = cfMkArraySearchData(agstrSql,agintKigyoDataCnt,agstrKigyoDataTbl,false)
	select case apblnResult
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 7
		exit function
	case SQL_SUCCESS

	end select
	
	afGetKigyo = true
	
End function
%>
<%
Function afGetTenpo()
'************************************************************************
'*  関数名      : Function afGetTenpo()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ&業態データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴  　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrSql

	afGetTenpo= false
		
	agstrSql = " SELECT 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称 "
	agstrSql = agstrSql & " FROM M_仕分ｸﾞﾙｰﾌﾟ "
	agstrSql = agstrSql & " WHERE 仕入先CD=" & aglngKigyoCd

	agstrSql = agstrSql & " ORDER BY 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD"

	agblnResultFlg_GM = cfMkArraySearchData(agstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,false)
	
	select case agblnResultFlg_GM
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo= true
	
End function
%>


<%
Sub asGyosyaMakeHTML
'************************************************************************
'*  関数名      : Sub asGyosyaMakeHTML()
'*  版数        : 001
'*  機能概要    : 仕入先起動時HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xIdx
Dim apintidx
%>
	<!--HTML本文開始-->
	<body onUnload="asWindowChk();" onload="afGetDefaultKensu();afGetYoubi();afInnerHTML(1,0);
						Meisyo.innerHTML='<font color=white>仕分ｸﾞﾙｰﾌﾟ</font>';
						csChgSecondListValue(frmKensaku.selTenpoList,
												frmKensaku.aglngEigyoCd.selectedIndex,
												null,false,false,
												valMeisyo,
												txtMeisyo,
												cntMeisyo);">
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>

	<!--検索条件-->
	<table WIDTH="420px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>

	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
<%
	For xIdx = 5 To 25 Step 5
		Response.Write vbTab & vbTab & vbTab & vbTab & "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
	Next
%>			</select>件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
	<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" 
				onclick="reset();afGetDefaultKensu();Meisyo.innerHTML='<font color=white>仕分ｸﾞﾙｰﾌﾟ</font>';
						afInnerHTML(1,0);
						csChgSecondListValue(frmKensaku.selTenpoList,
												frmKensaku.aglngEigyoCd.selectedIndex,
												null,false,false,
												valMeisyo,
												txtMeisyo,
												cntMeisyo);">
	
		</td>
	</tr>
	<!--企業名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">営業所名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<div id="idEigyo"></div>
		</td>
	</tr>
	<!--名称-->
	<tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" style="WIDTH: 90px" width="60px" nowrap>
			<label id="Meisyo"></label>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=1>
			<div id="idMeisyo"></div></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=1><%'検索ボタン（検索共通画面へ%>
			<div id="idTenpoKensaku"></div> 
		
		</td>
	</tr>

	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
			<font color="white">最終更新日</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="230px" height="10px" nowrap>
		<select size='1' name='Taisyo_Year' style='HEIGHT: 15px; WIDTH: 55px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintidx = cint(year(now)) - SIWAKE_YEARRANGE to year(now)%>	
			<%if apintidx = year(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>年
		<select size='1' name='Taisyo_Month' style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 12%>
			<%if apintidx = Month(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>月
		<select size='1' name='Taisyo_Day' style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 31%>
			<%if apintidx = Day(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>日<font id='Youbi'></font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<INPUT type="button" value="指定なし" name=btnSearchblank style="HEIGHT: 22px; WIDTH: 90px" 
				onclick="document.frmKensaku.Taisyo_Year.value=0;
						 document.frmKensaku.Taisyo_Month.value=0;
						 document.frmKensaku.Taisyo_Day.value=0;">
		</td>
	</tr>
	<!--取扱食材-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">取扱食材</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			<input type="radio" value="0" name="rdoDispExpire" checked><label>取扱中</label>
			<input type="radio" value="1" name="rdoDispExpire"><label>全て</label>
			<input type="radio" value="2" name="rdoDispExpire"><label>取扱終了</label>
		</td>
	</tr>
	<!--食材コード-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材コード</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<INPUT type="text" name="txtShokuzaiCD_F" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength=13>
			～
			<INPUT type="text" name="txtShokuzaiCD_T" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength=13>
		</td>
	</tr>
	<!--食材名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			＊
			<INPUT type="text" name="txtShokuzaiNM" style="HEIGHT: 18px; WIDTH: 250px;" maxlength=50>
			＊
		</td>
	</tr>
	</table>	
	
	</td>
	</tr>
	</table>	
	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>
	<INPUT type="hidden" name="hidPhase" value=3>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<INPUT type="hidden" name="hidUpFlg" value=0>
	<INPUT type="hidden" name="hidBtnMode" value="">
	<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<INPUT type="hidden" name="hidBtnAllFlg">
	<INPUT type="hidden" name="hidFirstFlg" value="0">
	<INPUT type="hidden" name="hidKidou" value="<%=agintKidouFlg%>">
	<input type="hidden" name="hidDate" value="<%=cstr(YEAR(NOW)) & CSTR(MONTH(NOW)) & CSTR(DAY(NOW))%>">
	</form>
	</body>
	</html>
<%
call afInnerHTMLS()

End Sub


Function afInnerHTMLS()
'************************************************************************
'*  関数名      : Function afInnerHTMLS()
'*  版数        : 001
'*  機能概要    : 仕入先起動時innerHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--

function afInnerHTML(xFlg,xSelect)
{
	var apstrHTML = "";
	var apIndex = xSelect
	
	//xFlg=0 店舗
	//xFlg=1 業態
		//企業選択時イベント
		apstrHTML = "<select name='aglngEigyoCd' style='WIDTH:220px' onchange='"
		apstrHTML = apstrHTML + "csChgSecondListValue(frmKensaku.selTenpoList, "
		apstrHTML =	apstrHTML + "frmKensaku.aglngEigyoCd.selectedIndex,"
		apstrHTML =	apstrHTML + "null,false,false,valMeisyo,txtMeisyo,cntMeisyo);"
		//apstrHTML =	apstrHTML + "ajKousinDate();'>"
		apstrHTML =	apstrHTML + "'>"
		<%	for apintIdx = 0 to ubound(agstrKigyoDataTbl,2) %>
			apstrHTML = apstrHTML + "<option value=<% = agstrKigyoDataTbl(0,apintIdx) %>><%=agstrKigyoDataTbl(1,apintIdx)%></option>"
		<%	next %>
		apstrHTML = apstrHTML + "</select>"
		idEigyo.innerHTML = apstrHTML
		
		//企業選択
		document.frmKensaku.aglngEigyoCd.selectedIndex = apIndex;
		
		//業態選択時イベント	
		apstrHTML = "<select name='selTenpoList' style='WIDTH:220px' >"
		apstrHTML =	apstrHTML + "</select>"
		idMeisyo.innerHTML = apstrHTML;
		
		//店舗検索削除
		apstrHTML = "　";
		idTenpoKensaku.innerHTML = apstrHTML;
		
}
-->
</script>
<%
End Function

Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>