<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>取扱商品グループ設定マスタ</title>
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
	
	if (document.frmKensaku.selGroupList.value == "") {	
		alert("選択された物流センターには取扱商品グループが設定されていません");
		return false;
	}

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
		
		return true;
	}

function ajChkSQL()
{
	//不正文字チェック
	<% csChkSQL "document.frmKensaku.txtShokuzaiCD_F" %>
	<% csChkSQL "document.frmKensaku.txtShokuzaiCD_T" %>
	<% csChkSQL "document.frmKensaku.txtShokuzaiNM" %>

}
//-->
</script>


<%
	Call csSetCookie
	Call csGetCookie
'変数宣言
Dim aplngShiiresakiCd					'ﾛｸﾞｲﾝ企業コード
Dim agstrUserId							'ﾕｰｻﾞｰID
Dim agstrGroupDataTbl()					'グループ保存配列
Dim agintGroupDataCnt					'グループ保存配列・件数
Dim agblnResultFlg_Grp					'グループ取得結果
Dim apstrCenterTbl()					'物流ｾﾝﾀｰ保存配列
Dim apCenterCnt							'物流ｾﾝﾀｰ保存配列・件数
Dim agintError							'エラー処理コード

Dim agstrSessionID						'セッションID

	call asMain()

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
'*  更新履歴　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	'DB接続
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	aplngShiiresakiCd = Session("wk_ComCD")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID
			
		
	'物流ｾﾝﾀｰ取得
	if Not (afGetCenter()) then
		call asErrorHTML
		exit sub
	end if
		
	'取扱商品グループ取得
	if Not (afGetGroup()) then
		call asErrorHTML
		exit sub
	end if
	
	call asUpdateJava
		
	cgstrSecondValueNm	= "valMeisyo"									'名称リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtMeisyo"									'名称リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMeisyo"									'名称リストセンター毎カウント JAVA格納配列名
	call csMoveArray(apstrCenterTbl,cgintFirst)							'配列セット(物流ｾﾝﾀｰ)
	call csMoveArray(agstrGroupDataTbl,cgintSecond)						'配列セット(グループ)
	call csMakeSecondArray(agblnResultFlg_Grp,apCenterCnt,0,0,1,2)		'Java配列セット
	call csResetSel
		
			'関数呼出
	call csChgSecondListValue()
		
	'HTML文作成
	call asGyosyaMakeHTML()

	
End Sub

Function afGetCenter()
'************************************************************************
'*  関数名      : Function afGetCenter()
'*  版数        : 001
'*  機能概要    : 検索条件の物流ｾﾝﾀｰ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xSql

	afGetCenter = false

	xSql = "SELECT 10000,'全物流センター' UNION"
	xSql = xSql & " SELECT "
	xSql = xSql & " 物流ｾﾝﾀｰCD"
	xSql = xSql & ",物流ｾﾝﾀｰ名称"
	xSql = xSql & " FROM M_物流ｾﾝﾀｰ "
	xSql = xSql & " WHERE 仕入先CD = " & aplngShiiresakiCd 
	
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " and 物流ｾﾝﾀｰCD IN (SELECT 物流ｾﾝﾀｰCD FROM M_物流ｾﾝﾀｰ営業所関連 WHERE 仕入先CD=" & aplngShiiresakiCd & " AND 営業所CD=" & clng(Session("Wk_BrcCd")) & ")"
	end if

	xSql = xSql & " ORDER BY 1"
	
	Select Case cfMkArraySearchData(xSql,apCenterCnt, apstrCenterTbl, false)
	case SQL_NG
	'エラー
		agintError = 99
		Call csOutputLogtxt(Err.Number, Err.Description & "：" , "Error", "gmfi30")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 7
		exit function
	case SQL_SUCCESS
	end select
	
	afGetCenter = true
	
End function
%>
<%
Function afGetGroup()
'************************************************************************
'*  関数名      : Function afGetGroup()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ&業態データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xSql

	afGetGroup= false
		
	xSql = " SELECT Case when M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD=0 THEN 10000 else M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD end"
	xSql = xSql & ", M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & ", M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & ", IsNull(TBL_設定.更新日付,'') "
	xSql = xSql & ", RIGHT('0000'+CONVERT(varchar,M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD),4)+RIGHT('0000'+CONVERT(varchar,M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD),4)"
	xSql = xSql & " FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "
	xSql = xSql & " LEFT JOIN (SELECT 物流ｾﾝﾀｰ仕入先CD,物流ｾﾝﾀｰCD,仕分ｸﾞﾙｰﾌﾟCD,MAX(更新日付) 更新日付 FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 GROUP BY 物流ｾﾝﾀｰCD,仕分ｸﾞﾙｰﾌﾟCD,物流ｾﾝﾀｰ仕入先CD) TBL_設定"
	xSql = xSql & " ON M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD=TBL_設定.物流ｾﾝﾀｰCD"
	xSql = xSql & " AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD=TBL_設定.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & " AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD=TBL_設定.仕分ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & " WHERE M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd
	if clng(Session("Wk_BrcCd"))<>0 then 
		xSql = xSql & " AND (M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD IN (SELECT 物流ｾﾝﾀｰCD FROM M_物流ｾﾝﾀｰ営業所関連 WHERE 仕入先CD=" & aplngShiiresakiCd & " AND 営業所CD=" & clng(Session("Wk_BrcCd")) & ") or M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD=0)"
	end if
	xSql = xSql & " ORDER BY 1, 仕分ｸﾞﾙｰﾌﾟCD"

	agblnResultFlg_Grp = cfMkArraySearchData(xSql,agintGroupDataCnt,agstrGroupDataTbl,false)
	
	select case agblnResultFlg_Grp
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
	
	afGetGroup= true
	
End function
%>

<% 
Sub asUpdateJava
Dim xIdx
%>

<script Language="JavaScript">
<!--
function ajUpdateTime(){

	var jstrCenter="0000"+frmKensaku.selCenterList.value;
	var jstrGroup="0000"+frmKensaku.selGroupList.value;
	var jaryIndex;
	var now = new Date();
	
	if (frmKensaku.selGroupList.value==""){
		frmKensaku.Taisyo_Year.value="";
		frmKensaku.Taisyo_Month.value="";
		frmKensaku.Taisyo_Day.value="";
		return;
	}
	
	jaryIndex=jstrCenter.substr(jstrCenter.length-4,4)+jstrGroup.substr(jstrGroup.length-4,4);
	
	if (jAryDate[jaryIndex]!=""){
		frmKensaku.Taisyo_Year.value=eval(jAryDate[jaryIndex].substr(0,4));
		frmKensaku.Taisyo_Month.value=eval(jAryDate[jaryIndex].substr(5,2));
		frmKensaku.Taisyo_Day.value=eval(jAryDate[jaryIndex].substr(8,2));
	}else{
		frmKensaku.Taisyo_Year.value=now.getYear();
		frmKensaku.Taisyo_Month.value=now.getMonth()+1;
		frmKensaku.Taisyo_Day.value=now.getDate();
	}
		
}
//function ajUpdateTime(){

	jAryDate = new Array();
<%
	for xIdx=0 To agintGroupDataCnt-1
%>
	jAryDate["<%=agstrGroupDataTbl(4,xIdx) %>"] = "<%=agstrGroupDataTbl(3,xIdx) %>";
<%
	next
%>	

//}
//-->

</script>
<%
end sub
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
	<body onUnload="asWindowChk();" onload="afGetDefaultKensu();afGetYoubi();
											csChgSecondListValue(frmKensaku.selGroupList,
												frmKensaku.selCenterList.selectedIndex,
												null,false,false,
												valMeisyo,
												txtMeisyo,
												cntMeisyo);ajUpdateTime();">
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table height="100%" width="100%" align="center">
	<tr><td>

	<!--検索条件-->
	<table WIDTH="420px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">

	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selKensu" style="WIDTH:45px">
<%
	For xIdx = 5 To 25 Step 5
		Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" 
	Next
%>			</select>件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
	<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" onclick="reset();afGetDefaultKensu();
						csChgSecondListValue(frmKensaku.selGroupList,
												frmKensaku.selCenterList.selectedIndex,
												null,false,false,
												valMeisyo,
												txtMeisyo,
												cntMeisyo);ajUpdateTime();">
	
		</td>
	</tr>
	<!--企業名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" height="10px" nowrap>
			<font color="white">物流ｾﾝﾀｰ名称</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			<select size="1" id="idCenterList" name="selCenterList" style="WIDTH:270px"
									  onchange="csChgSecondListValue(frmKensaku.selGroupList,
												this.selectedIndex,
												null,false,false,
												valMeisyo,
												txtMeisyo,
												cntMeisyo);ajUpdateTime();">
			<%
				call csMakeList(apstrCenterTbl,0,1,null,false,apCenterCnt)
 			%>
			</select>
		</td>
	</tr>
	<!--名称-->
	<tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" nowrap>
			<font color="white">取扱商品ｸﾞﾙｰﾌﾟ</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" id="idGroupList" name="selGroupList" style="WIDTH:270px" onchange="ajUpdateTime();">
			</select>
		</td>
	</tr>

	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
			<font color="white">最終更新日</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="230px" height="10px" nowrap>
		<select size="1" name="Taisyo_Year" style="HEIGHT: 15px; WIDTH: 55px" onclick="afGetYoubi();">
			<option value="0">　</option>
		<%for apintidx = cint(year(now)) - SIWAKE_YEARRANGE to year(now)%>	
			<%if apintidx = year(now) then%>
			<option value="<% = apintIdx %>" selected><%=apintIdx%></option>
			<%else%>
			<option value="<% = apintIdx %>"><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>年
		<select size="1" name="Taisyo_Month" style="HEIGHT: 15px; WIDTH: 40px" onclick="afGetYoubi();">
			<option value="0">　</option>
		<%for apintIdx = 1 to 12%>
			<%if apintidx = Month(now) then%>
			<option value="<% = apintIdx %>" selected><%=apintIdx%></option>
			<%else%>
			<option value="<% = apintIdx %>"><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>月
		<select size="1" name="Taisyo_Day" style="HEIGHT: 15px; WIDTH: 40px" onclick="afGetYoubi();">
			<option value="0">　</option>
		<%for apintIdx = 1 to 31%>
			<%if apintidx = Day(now) then%>
			<option value="<% = apintIdx %>" selected><%=apintIdx%></option>
			<%else%>
			<option value="<% = apintIdx %>"><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>日<font id="Youbi"></font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<input type="button" value="指定なし" name="btnSearchblank" style="HEIGHT: 22px; WIDTH: 90px" onclick="document.frmKensaku.Taisyo_Year.value=0;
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
			<input type="radio" value="0" name="rdoDispExpire" checked id="rDsip1"><label for="rDsip1">取扱中</label>
			<input type="radio" value="1" name="rdoDispExpire" id="rDsip2"><label for="rDsip2">全て</label>
			<input type="radio" value="2" name="rdoDispExpire" id="rDsip3"><label for="rDsip3">取扱終了</label>
		</td>
	</tr>
	<!--食材コード-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材コード</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			<input type="text" name="txtShokuzaiCD_F" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength="13">
			～
			<input type="text" name="txtShokuzaiCD_T" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength="13">
		</td>
	</tr>
	<!--食材名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			＊
			<input type="text" name="txtShokuzaiNM" style="HEIGHT: 18px; WIDTH: 250px;" maxlength="50">
			＊
		</td>
	</tr>
	</table>	
	
	</td>
	</tr>
	</table>	
	<input type="hidden" name="hidKigyoCd" value="<% = aplngShiiresakiCd %>">
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
	<input type="hidden" name="hidPhase" value="3">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidBtnMode" value>
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidBtnAllFlg">
	<input type="hidden" name="hidFirstFlg" value="0">
	</form>
	</body>
	</html>
<%

End Sub


Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2011/06/20 rev 11.6.20 新規作成 山村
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