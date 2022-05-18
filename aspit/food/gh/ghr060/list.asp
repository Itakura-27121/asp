<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 本部受注照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/12 Ver 001 版数を001とする  by 田中
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*  　　　　		 : 2005/02/28 Ver 003 配送センター対応・AR2化  by toho大森
'*  　　　　		 : 2005/04/27 Ver 004 科目追加対応  by toho大森
'*                   : 2010/03/25 Rev 10.3.25 閉店店舗非表示対応 by 田中
'*                   : 2012/10/16 Rev 12.10.16 出力区分「食材別(店舗明細無)追加、CSVDL機能追加 by 酒匂
'*                   : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//指定日チェック(プレビューボタン押下時)
function afShiteiChk()
{
	//指定日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.Shitei_Year", _
			     "parent.fraList.document.frmSearch.Shitei_Month", _
			     "parent.fraList.document.frmSearch.Shitei_Day" %>		     
	return true;
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.Shitei_Year", _
					"document.frmSearch.Shitei_Month", _
					"document.frmSearch.Shitei_Day","Youbi" %>
	return true;
}
//選択した日付指定のデータを取得
function afSend_Day(apDay)
{
	document.frmSearch.radDay.value = apDay;
}
//選択した出力区分のデータを取得
function afSend_Kubun(apKubun)
{
	document.frmSearch.radKubun.value = apKubun;
	//食材別選択時、配送部門毎店舗毎は選択不可
	if(apKubun==0){
		document.frmSearch.radPage[1].removeAttribute("disabled");
	}else{
		document.frmSearch.radPage[0].checked = true;
		document.frmSearch.radPage[1].setAttribute("disabled", true);
	}
}
//選択した改ページ区分のデータを取得
function afSend_Page(apKubun)
{
	document.frmSearch.radPage.value = apKubun;
}
//******Windowの制御(start)******
var Win;

//出力用aspをオープンする
function afOpenRpt()
{
	//RptWin（Window名）
	Win = window.open("","RptWin","toolbar=no,menubar=no,scrollbars=no,statusbar=no,locationbar=no,resizable=yes");
	frmSearch.submit();	
}

function afPreview()
{

		Win = window.open("","RptWin","toolbar=no,menubar=no,scrollbars=no,statusbar=no,locationbar=no,resizable=yes");
		frmSearch.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
		frmSearch.submit();

}



//******Windowの制御(end)******
function afCloseWin()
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

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xradDay = csGetCookie("ghr060radDay");
	var xradKubun = csGetCookie("ghr060radKubun");
	var xradPage = csGetCookie("ghr060radPage");
	
	// 日付指定
	if (xradDay==""){xradDay=0}
	frmSearch.radDay[xradDay].checked = true
	// 出力区分
	if (xradKubun==""){xradKubun=0}
	frmSearch.radKubun[xradKubun].checked = true
	
	if(xradKubun==0){
		document.frmSearch.radPage[1].removeAttribute("disabled");
	}else{
		document.frmSearch.radPage[0].checked = true;
		document.frmSearch.radPage[1].setAttribute("disabled", true);
	}
	
	// 改ページ
	if (xradPage==""){xradPage=0}
	frmSearch.radPage[xradPage].checked = true
	
}

//クッキー保存
function asjSetCookie()
{
	var xradDay
	var xradKubun
	var xradPage
	
	if (frmSearch.radDay[0].checked==true){xradDay=0}
	if (frmSearch.radDay[1].checked==true){xradDay=1}
	if (frmSearch.radDay[2].checked==true){xradDay=2}
	csSetCookie("ghr060radDay",xradDay);
	
	if (frmSearch.radKubun[0].checked==true){xradKubun=0}
	if (frmSearch.radKubun[1].checked==true){xradKubun=1}
	if (frmSearch.radKubun[2].checked==true){xradKubun=2}
	csSetCookie("ghr060radKubun",xradKubun);

	if (frmSearch.radPage[0].checked==true){xradPage=0}
	if (frmSearch.radPage[1].checked==true){xradPage=1}
	csSetCookie("ghr060radPage",xradPage);
}
-->
</script>
<%
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>
</head>

<%
	Dim agstrTikuData()			'地区検索結果データ
	Dim aglngTotalData			'地区検索データ総数
	Dim agstrTenpoMData()		'店舗Mデータ
	Dim agTenpoTotalData		'店舗検索データ総数
	Dim agstrHaiSoData()		'配送部門(店舗M)データ
	Dim agHaiSoTotalData		'配送部門検索データ総数

	Dim agstrKamokuDataTbl()    '科目名保存配列
	Dim agintKamokuDataCnt      '科目名保存配列・件数

	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngTikuTotal			'地区検索データトータル件数

	Dim aglngKigyoCd			'引継企業コード
	
	Dim agintIndex1				'ループカウンタ１
	Dim agintIndex2				'ループカウンタ２

	Dim apstrBaseDate           '閉店非表示基点日

	call csGetCookie
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")

	if afGetHiduke() = false then exit sub

	'地区マスタを検索し、データを配列に格納
	if afGet_TikuM() = false then exit sub

	'店舗マスタを検索し、データを配列に格納
	if afSelect_TenpoM() = false then exit sub

	'店舗マスタを検索し、配送部門データを配列に格納
	if afSelect_HaisoD() = false then exit sub

	'科目マスタを検索し、科目データを配列に格納
	if afGetKamoku() = false then exit sub
	
	'店舗検索ｳｨﾝﾄﾞｳ関数の呼出
	Call csOpenTenpoSubWinS_multiChk
	
%>	

	<!--選択地区データ取得-->
	<script language="JavaScript">
	<!--
//		Tbl = new Array()
//		Tbl[0] = 0
	
		<%	
			for agintIndex1 = 1 to aglngTotalData
		%>
//				Tbl[<%=agintIndex1%>]="<%'Right("0000" & agstrTikuData(0,agintIndex1-1),4)%>"
		<%
			next
		%>	
		
		function afSelect_TikuM()
		{
			var apintCnt
			apintCnt = 0
		
			if (document.frmSearch.selTikuList.value=='NOSELECT'){
				for(var i=1;i<=document.frmSearch.selTikuList.length-1;i++){
//					document.frmSearch.hidSelectData[i].value = Tbl[i]
					apintCnt = apintCnt + 1
				}
			}else{
				for(var i=1;i<=document.frmSearch.selTikuList.length-1;i++){
					if (document.frmSearch.selTikuList[i].selected){
//						document.frmSearch.hidSelectData[i].value = Tbl[i]
						apintCnt = apintCnt + 1
					}
				}
			}
			
//			if (apintCnt>500){
//				alert("地区名は500件以内で選択してください")
//				return false;
//			}else{
				if (apintCnt==0){
					alert("地区名を選択してください")
					return false;
				}else{
					document.frmSearch.hidDataCnt.value = apintCnt
					return true;
				}
//			}
		}	
	-->
	</script>

	<!--選択店舗データ取得-->
	<script language="JavaScript">
	<!--
//		Tbl = new Array()
//		Tbl[0] = 0
	
		<%	
			'for agintIndex1 = 1 to agTenpoTotalData
		%>
//				Tbl[<%=agintIndex1%>]="<%'Right("0000" & agstrTenpoMData(0,agintIndex1-1),4)%>"
		<%
			'next
		%>	
		
		function afSelect_TenpoM()
		{
			var apintCnt
			apintCnt = 0
		
			if (document.frmSearch.selTenpoList.value=='NOSELECT'){
				for(var i=1;i<=document.frmSearch.selTenpoList.length-1;i++){
//					document.frmSearch.hidTenpoSelectData[i].value = Tbl[i]
					apintCnt = apintCnt + 1
				}
			}else{
				for(var i=1;i<=document.frmSearch.selTenpoList.length-1;i++){
					if (document.frmSearch.selTenpoList[i].selected){
//						document.frmSearch.hidTenpoSelectData[i].value = Tbl[i]
						apintCnt = apintCnt + 1
					}
				}
			}
			
//			if (apintCnt>500){
//				alert("店舗名は500件以内で選択してください")
//				return false;
//			}else{
				if (apintCnt==0){
					alert("店舗名を選択してください")
					return false;
				}else{
					document.frmSearch.hidTenpoDataCnt.value = apintCnt
					return true;
				}
//			}
		}	
		

		// 店舗検索ウィンドウclose
		function afjWinClose(){
			if(window.subWin){
				window.subWin.close();
			}
		}		
	-->
	</script>
	
	<!--HTML本文開始-->
	<center>
	<body onload="afGetYoubi();asjGetCookie();" onunload="afCloseWin();afjWinClose();">
	<form action="crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');" 
	method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	
	<p>
	
	<!--ボタン部
	<table align="center" width="385px" border="0" cellspacing="0" cellpadding="2">
		<tr align="center">
		<td>
			<input type="button" style="WIDTH: 100px" name="btnSearch" value="プレビュー" onclick="if (afShiteiChk())if (afSelect_TikuM()){afPreview();}">
		</td></tr>
	</table>
	-->

	<!--検索条件-->
	<table width="440px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">日付指定</font>
			</td>
			<td colspan=3 nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="radio" name="radDay" value="0" onclick="afSend_Day(0);" checked>出荷予定日
				<input type="radio" name="radDay" value="1" onclick="afSend_Day(1);">受注日
				<input type="radio" name="radDay" value="2" onclick="afSend_Day(2);">納品日
			</td>
			<td nowrap align=right width="80px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="btnReset" onclick="reset();afGetYoubi();asjGetCookie();afjWinClose();">
			</td>
		</tr>
		<tr>
			<%
				call asSet_Shitei
			%>
		</tr>
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">出力区分</font>
			</td>
			<td colspan=4 nowrap width="300px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="radio" name="radKubun" value="0" onclick="afSend_Kubun(0);" checked>店舗別
				<input type="radio" name="radKubun" value="1" onclick="afSend_Kubun(1);">食材別
				<input type="radio" name="radKubun" value="2" onclick="afSend_Kubun(2);">食材別（店舗明細無）
		</td></tr>	
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">改ページ</font>
			</td>
			<td colspan=4 nowrap width="300px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="radio" name="radPage" value="0" onclick="afSend_Page(0);" checked>配送部門毎
				<input type="radio" name="radPage" value="1" onclick="afSend_Page(1);">配送部門毎店舗毎
		</td></tr>	
		<%
		if Session("WK_ComType") = "3" then		'本部の場合のみ表示
		%>
			<tr>
				<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">配送部門</font>
				</td>
				<td nowrap width="160px" bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" id="HaisoList" name="selHaisoList" style="WIDTH:160px">
					<%
						call csMakeList(agstrHaiSoData,0,1,"NOSELECT",True,agHaiSoTotalData)
					%>
					</select>
				</td>
				<% '科目選択追加 %>
				<td width="50px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">科目名</font>
				</td>
				<td nowrap colspan=2 width="240px" bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" id="KamokuCdList" name="selKamokuList" style="WIDTH:240px" align="left">
					<%
						call csMakeList(agstrKamokuDataTbl,0,1,"NOSELECT",True,agintKamokuDataCnt)
					%>	
					</select>
					<input type="hidden" name="hidKamokuDataCnt">
				</td>
			</tr>
		<%
		else
		%>
			<input type="hidden" name="selHaisoList" value="<% = Session("wk_BrcCD") %>">
			<% '科目選択追加 %>
			<tr>
				<td width="50px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">科目名</font>
				</td>
				<td colspan=4 nowrap width="160px" bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" id="KamokuCdList" name="selKamokuList" style="WIDTH:160px" align="left">
					<%
						call csMakeList(agstrKamokuDataTbl,0,1,"NOSELECT",True,agintKamokuDataCnt)
					%>	
					</select>
					<input type="hidden" name="hidKamokuDataCnt">
				</td>
			</tr>
		<%
		end if
		%>
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">地区名</font>
			</td>
			<td nowrap width="160px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<select size="3" id="TikuCdList" name="selTikuList" style="WIDTH:160px" align="left" multiple>
				<%
					call csMakeList(agstrTikuData,0,1,"NOSELECT",True,aglngTotalData)
				%>	
				</select>
				<input type="hidden" name="hidDataCnt">
				<%	'選択した地区CDのvalueが設定
				'	for agintIndex2=0 to 500 %>
					<!--	<input type="hidden" name="hidSelectData">		-->
				<%'  next %>
			</td>
			<% '店舗選択追加 %>
			<td width="50px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
			</td>
			<td nowrap width="160px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:160px" align="left" multiple>
				<%
					call csMakeList(agstrTenpoMData,0,1,"NOSELECT",True,agTenpoTotalData)
				%>	
				</select>
				<input type="hidden" name="hidTenpoDataCnt">
				<%	'選択した店舗CDのvalueが設定
				'	for agintIndex2=0 to 500 %>
					<!--	<input type="hidden" name="hidTenpoSelectData">		-->
				<%'  next %>
			</td>
			<td nowrap width="80px" align="center" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="button" name="btnTenpo" value="店舗検索" style="width:100%" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',9,0);">
			</td>
		</tr>
	</table>
	
	<%'*****カレンダーページ*******************************************%>
	<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
	</div>
	<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
	</div>
	
	</form>	
    </body>
    </center>
    
    </html>

	<%
end sub
%>

<%
Sub asSet_Shitei()
'************************************************************************
'*  関数名　　    : Sub asSet_Shitei() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の指定日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2001/03/12 Ver 001 版数を001とする  by 田中
'*                : 2012/10/16 Rev 12.10.16 指定日カレンダー機能追加 by 酒匂
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))	'システム年 - 2年
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))		'システム年 + 2年

%>	
	<td nowrap width="70px" height="20px" bgcolor="<% = ORDER_TABLE_TITLE %>">
	 	<font color="white">指定日</font>
	</td>
	<td colspan=4 nowrap width="260px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
	<%'年セット%>
	 	<select size="1" id="Shitei_Year" name="Shitei_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
	 	<%
	 	for aplngIdx = aplngYear_First to  aplngYear_Last
	 		if aplngIdx = DatePart("yyyy",now) then		'システム年%>
	 			<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
	 		else
	 			%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
	 		end if			
	 	next 
	 	%>
	 	</select>
	 	年
			
	<%'月セット%>
	 	<select size="1" id="Shitei_Month" name="Shitei_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
	 	<%
	 	for aplngIdx = 1 to  12
	 		if aplngIdx = DatePart("m",now) then	'システム月%>
	 			<option value="<%= Right("0" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
	 		else
	 			%><option value="<%= Right("0" & aplngIdx,2)%>"><%=aplngIdx%></option><%
	 		end if			
	 	next 
	 	%>
	 	</select>
	 	月
			
	<%'日セット%>
	 	<select size="1" id="Shitei_Day" name="Shitei_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
	 	<%
	 	for aplngIdx = 1 to  31
	 		if aplngIdx = DatePart("d",now) then	'システム日%>
	 			<option value="<%= Right("0" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
	 		else
	 			%><option value="<%= Right("0" & aplngIdx,2)%>"><%=aplngIdx%></option><%
	 		end if			
	 	next 
	 	%>
	 	</select>
	 	日
	 	<font id="Youbi"></font>&nbsp;
		<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14"
		 onclick="csSetCalender('Shitei_Year','Shitei_Month','Shitei_Day','指定日',null,afGetYoubi,'<%=CCur(left(aplngYear_First,4))%>','<%=CCur(left(aplngYear_Last,4))%>',0,200);">
	 </td>

	<%
end sub
%>

<%
function afGet_TikuM()
'************************************************************************
'*  関数名　　: afGet_TikuM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の地区データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/12 Ver 001 版数を001とする  by 田中
'************************************************************************

	afGet_TikuM = false

	'M_地区検索
	'SQL文	
	xStr = "Select 地区CD,地区名称 from M_地区 where 企業CD = " & aglngKigyoCd
	xStr = xStr & " order by 地区CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTikuData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		aglngTikuTotal = 0
		call asErrorHTML_TikuM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		aglngTikuTotal = 0
		call csOutputLogTxt(err.number, "afGet_TikuM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","ghr060")
		call asErrorHTML_TikuM(SQL_NG)
		exit function
	end select

	afGet_TikuM = true

end function
%>

<%
Sub asErrorHTML_TikuM(apintError)
'************************************************************************
'*  関数名　　: asErrorHTML_TikuM() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/12 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afTikuM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="error.asp?xMsg=地区マスタに必要なデータがありませんでした";
		}else{
			parent.location.href="error.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="afTikuM_NONE_HTML(<% = apintError %>);">
	</body>
	</html>
<%	
end sub
%>

<%
function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2010/03/25 Ver 002 閉店店舗非表示対応  by 田中
'************************************************************************

	afSelect_TenpoM = false

	'店舗配列取得
	Select Case cfGetTenpo(aglngKigyoCd, apstrBaseDate, "", agTenpoTotalData, agstrTenpoMData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error","ghr060")
			call asErrorHTML_TenpoNM(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			call asErrorHTML_TenpoNM(SQL_DATA_NONE)
			Exit Function
	End Select

	afSelect_TenpoM = true
	
end function
%>

<%
Sub asErrorHTML_TenpoNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asTenpoM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="error.asp?xMsg=配送部門が登録されていません";
		}else{
			parent.location.href="error.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asTenpoM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/04/27 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 科目CD,科目名称"
	apstrSQL = apstrSQL & " FROM M_科目"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND   集計区分 <> 1"	
	apstrSQL = apstrSQL & " ORDER BY 科目CD"

	select case cfMkArraySearchData(apstrSQL,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_KamokuNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKamoku(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ghr060")
		call asErrorHTML_KamokuNM(SQL_NG)
		exit function
	end select
	
	afGetKamoku = true

End function
%>

<%
Sub asErrorHTML_KamokuNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_KamokuNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/27 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asKamokuM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="error.asp?xMsg=科目マスタにデータがありませんでした";
		}else{
			parent.location.href="error.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asKamokuM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

<%
function afSelect_HaisoD()
'************************************************************************
'*  関数名　　: afSelect_HaisoD() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2010/03/25 Ver 002 閉店店舗非表示対応  by 田中
'************************************************************************

	afSelect_HaisoD = false

	'配送配列取得
	Select Case cfGetTenpo(aglngKigyoCd, apstrBaseDate, 4, agHaiSoTotalData, agstrHaiSoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error","ghr060")
			call asErrorHTML_TenpoNM(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			call asErrorHTML_TenpoNM(SQL_DATA_NONE)
			Exit Function
	End Select

	afSelect_HaisoD = true
	
end function
%>

<%
Sub asErrorHTML_HaisoNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asHaisoD_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="error.asp?xMsg=配送部門が登録されていません";
		}else{
			parent.location.href="error.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asHaisoD_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>
<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/3/25 Ver 001 版数を001とする  by 田中
'************************************************************************

	Select Case cfGetKijunbi(aglngKigyoCd,apstrBaseDate,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number,"afGetHiduke(list.asp):" & "【Error】" & err.Description, "Error", "ghr060")
		call asErrorHTML_Hiduke(SQL_NG)
		exit function
	case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		call asErrorHTML_Hiduke(SQL_DATA_NONE)
		Exit Function
	case SQL_SUCCESS
	end select
	afGetHiduke = True

End Function
%>
<%
Sub asErrorHTML_Hiduke(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_Hiduke() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/26 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asHaisoD_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="error.asp?xMsg=企業マスタより決算月・決算日を取得できませんでした";
		}else{
			parent.location.href="error.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asHaisoD_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>
