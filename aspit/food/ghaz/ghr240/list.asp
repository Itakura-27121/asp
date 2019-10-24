<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 本部受注照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'*                : 2005/11/15         検索条件に「更新日時」を追加 by 安倍
'*                : 2010/03/16 Rev 10.3.16 SVF化対応 by 宮本
'************************************************************************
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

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
function afGetYoubi(apYoubi)
{
	if( apYoubi == "Youbi") {
	<%	csGetDayname "document.frmSearch.Shitei_Year", _
					"document.frmSearch.Shitei_Month", _
					"document.frmSearch.Shitei_Day","Youbi" %>
	} else {
	<%	csGetDayname "document.frmSearch.Koushinbi_Year", _
					"document.frmSearch.Koushinbi_Month", _
					"document.frmSearch.Koushinbi_Day","Koushin_Youbi" %>
	}
	return true;
}
//選択した日付指定のデータを取得
function afSend_Day(apDay)
{
//	document.frmSearch.radDay.value = apDay;
	document.frmSearch.hidDay.value = apDay;
}
//選択した出力区分のデータを取得
function afSend_Sort(apKubun)
{
//	document.frmSearch.radSort.value = apKubun;
	document.frmSearch.hidSort.value = apKubun;
}
//選択した改ページ区分のデータを取得
function afSend_Page()
{
	var total1;
	var total2;
	var total3;

	if (document.frmSearch.radPage(0).checked == true){
		total1 = 1;
	}else{
		total1 = 0;
	}
	if (document.frmSearch.radPage(1).checked == true){
		total2 = 10;
	}else{
		total2 = 0;
	}
	if (document.frmSearch.radPage(2).checked == true){
		total3 = 100;
	}else{
		total3 = 0;
	}

	document.frmSearch.hidKaiPage.value = total1 + total2 + total3;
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

-->
</script>
</head>

<%

	call csSetCookie
	call csGetCookie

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
	Dim agintTenpo			    '店舗ﾃﾞｰﾀ
	
	Dim agintIndex1				'ループカウンタ１
	Dim agintIndex2				'ループカウンタ２

	Dim agstrCenterMTbl()		'配送センター格納用配列
	Dim agintCenterCnt			'配送センター検索数
	Dim agbooCenterRes			'配送センター検索結果
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agintTenpo   = session("wk_BrcCD")	'店舗CD

	'店舗権限確認
	if afChkCenter = false then	exit sub

	'検索条件の配送センター取得
	if afGetCenter = false then	exit sub
	
	'地区マスタを検索し、データを配列に格納
	if afGet_TikuM() = false then exit sub

	'店舗マスタを検索し、データを配列に格納
	if afSelect_TenpoM() = false then exit sub

	'店舗マスタを検索し、配送部門データを配列に格納
	if afSelect_HaisoD() = false then exit sub

	'科目マスタを検索し、科目データを配列に格納
	if afGetKamoku() = false then exit sub
	
%>	

	<!--選択地区データ取得-->
	<script language="JavaScript">
	<!--
		Tbl = new Array()
		Tbl[0] = 0
	
		<%	
			for agintIndex1 = 1 to aglngTotalData
		%>
				Tbl[<%=agintIndex1%>]="<%=Right("0000" & agstrTikuData(0,agintIndex1-1),4)%>"
		<%
			next
		%>	
		
		function afSelect_TikuM()
		{
			var apintCnt
			apintCnt = 0
			
			if (document.frmSearch.selTikuList.value=='NOSELECT'){
				for(var i=1;i<=document.frmSearch.selTikuList.length-1;i++){
					document.frmSearch.hidSelectData[i].value = Tbl[i]
					apintCnt = apintCnt + 1
				}
			}else{
				for(var i=1;i<=document.frmSearch.selTikuList.length-1;i++){
					if (document.frmSearch.selTikuList[i].selected){
						document.frmSearch.hidSelectData[i].value = Tbl[i]
						apintCnt = apintCnt + 1
					}
				}
			}
			
			if (apintCnt>500){
				alert("地区名は500件以内で選択してください")
				return false;
			}else{
				if (apintCnt==0){
					alert("地区名を選択してください")
					return false;
				}else{
					document.frmSearch.hidDataCnt.value = apintCnt
					return true;
				}
			}
		}	
	-->
	</script>

	<!--選択店舗データ取得-->
	<script language="JavaScript">
	<!--
		Tbl = new Array()
		Tbl[0] = 0
	
		<%	
			for agintIndex1 = 1 to agTenpoTotalData
		%>
				Tbl[<%=agintIndex1%>]="<%=Right("0000" & agstrTenpoMData(0,agintIndex1-1),4)%>"
		<%
			next
		%>	
		
		function afSelect_TenpoM()
		{
			var apintCnt
			apintCnt = 0
			
			if (document.frmSearch.selTenpoList.value=='NOSELECT'){
				for(var i=1;i<=document.frmSearch.selTenpoList.length-1;i++){
					document.frmSearch.hidTenpoSelectData[i].value = Tbl[i]
					apintCnt = apintCnt + 1
				}
			}else{
				for(var i=1;i<=document.frmSearch.selTenpoList.length-1;i++){
					if (document.frmSearch.selTenpoList[i].selected){
						document.frmSearch.hidTenpoSelectData[i].value = Tbl[i]
						apintCnt = apintCnt + 1
					}
				}
			}
			
			if (apintCnt>500){
				alert("店舗名は500件以内で選択してください")
				return false;
			}else{
				if (apintCnt==0){
					alert("店舗名を選択してください")
					return false;
				}else{
					document.frmSearch.hidTenpoDataCnt.value = apintCnt
					return true;
				}
			}
		}	
	-->
	</script>
	
<script Language="JavaScript">
<!--
//日付・改頁・ソート順セット
function asSetCookie(){
	csSetCookie("DefaultDay",document.frmSearch.hidDay.value);
	csSetCookie("DefaultPage",document.frmSearch.hidKaiPage.value);
	csSetCookie("DefaultSort",document.frmSearch.hidSort.value);

//	alert("DefaultDay:"+document.frmSearch.hidDay.value);
//	alert("DefaultPage:"+document.frmSearch.hidKaiPage.value);
//	alert("DefaultSort:"+document.frmSearch.hidSort.value);

}

//デフォルト表示設定
function asGetJoken(){
	var jchkNo

	//日付取得
	jchkNo = csGetCookie("DefaultDay");
//	alert("DefaultDay:"+jchkNo);
	if (jchkNo==""){jchkNo=0;}
	if (jchkNo==0){
		frmSearch.radDay[0].checked=true;
	}else if (jchkNo==1){
		frmSearch.radDay[1].checked=true;
	}else{
		frmSearch.radDay[2].checked=true;
	}
	frmSearch.hidDay.value=jchkNo;

	//改頁取得
	jchkNo = csGetCookie("DefaultPage");
//	alert("DefaultPage:"+jchkNo);
	if (jchkNo==""){jchkNo=0;}
	if (jchkNo==1){
		frmSearch.radPage[0].checked=true;
	}else if (jchkNo==10){
		frmSearch.radPage[1].checked=true;
	}else if (jchkNo==100){
		frmSearch.radPage[2].checked=true;
	}else if (jchkNo==11){
		frmSearch.radPage[0].checked=true;
		frmSearch.radPage[1].checked=true;
	}else if (jchkNo==101){
		frmSearch.radPage[0].checked=true;
		frmSearch.radPage[2].checked=true;
	}else if (jchkNo==110){
		frmSearch.radPage[1].checked=true;
		frmSearch.radPage[2].checked=true;
	}else if (jchkNo==111){
		frmSearch.radPage[0].checked=true;
		frmSearch.radPage[1].checked=true;
		frmSearch.radPage[2].checked=true;
	}
	frmSearch.hidKaiPage.value=jchkNo;

	//ソート順取得
	jchkNo = csGetCookie("DefaultSort");
//	alert("DefaultSort:"+jchkNo);
	if (jchkNo==""){jchkNo=0;}
	if (jchkNo==0){
		frmSearch.radSort[0].checked=true;
	}else if (jchkNo==1){
		frmSearch.radSort[1].checked=true;
	}else{
		frmSearch.radSort[2].checked=true;
	}
	frmSearch.hidSort.value=jchkNo;

}
-->
</script>

	<!--HTML本文開始-->
	<center>
	<body onload="asGetJoken();afGetYoubi('Youbi');afGetYoubi('Koushin_Youbi');" onunload="afCloseWin();">
	<form action="crw.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	
	<p>
	
	<!--ボタン部	<table align="center" width="385px" border="0" cellspacing="0" cellpadding="2">		<tr align="center">		<td>			<input type="button" style="WIDTH: 100px" name="btnSearch" value="プレビュー" onclick="if (afShiteiChk())if (afSelect_TikuM()){afPreview();}">		</td></tr>	</table>	-->

	<!--検索条件-->
	<table width="540px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">日付指定</font>
			</td>
			<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="radio" name="radDay" value="0" onclick="afSend_Day(0);" checked>受注日
				<input type="radio" name="radDay" value="1" onclick="afSend_Day(1);">納品日
				<input type="radio" name="radDay" value="2" onclick="afSend_Day(2);">ﾋﾟｯｷﾝｸﾞ日
				<INPUT type="hidden" name="hidDay" value="0">
			</td>
			<td nowrap align="center" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="btnReset"
					onclick="reset();afGetYoubi('Youbi');afGetYoubi('Koushin_Youbi');">
			</td>
		</tr>
		<tr>
			<%
				call asSet_Shitei
			%>
		</tr>
		<tr>
			<% call asSet_Koushinbi %>
		</tr>
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">改ページ</font>
			</td>
			<td colspan="3" nowrap width="300px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="checkbox" name="radPage" value="0" onclick="afSend_Page()">科目
				<input type="checkbox" name="radPage" value="0" onclick="afSend_Page()">管理番号
				<input type="checkbox" name="radPage" value="0" onclick="afSend_Page()">納品日
				<INPUT type="hidden" name="hidKaiPage" value="0">
		</td></tr>	
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ソート順</font>
			</td>
			<td colspan="3" nowrap width="300px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="radio" name="radSort" value="0" onclick="afSend_Sort(0);" checked>棚番コード
				<input type="radio" name="radSort" value="1" onclick="afSend_Sort(1);">棚番名
				<input type="radio" name="radSort" value="2" onclick="afSend_Sort(2);">食材コード
				<INPUT type="hidden" name="hidSort" value="0">
		</td></tr>	
		<%
		if Session("WK_ComType") = "3" then		'本部の場合のみ表示
		%>
			<tr>
				<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">配送部門</font>
				</td>
				<td nowrap width="210px" bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" id="HaisoList" name="selHaisoList" style="WIDTH:210px">
					<%
						call csMakeList(agstrHaiSoData,0,1,"NOSELECT",True,agHaiSoTotalData)
					%>
					</select>
				</td>
				<% '科目選択追加 %>
				<td width="50px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">科目名</font>
				</td>
				<td nowrap width="210px" bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" id="KamokuCdList" name="selKamokuList" style="WIDTH:210px" align="left">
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
				<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">科目名</font>
				</td>
				<td colspan="3" nowrap width="210px" bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" id="KamokuCdList" name="selKamokuList" style="WIDTH:210px" align="left">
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
			<td nowrap width="210px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<select size="3" id="TikuCdList" name="selTikuList" style="WIDTH:210px" align="left" multiple>
				<%
					call csMakeList(agstrTikuData,0,1,"NOSELECT",True,aglngTotalData)
				%>	
				</select>
				<input type="hidden" name="hidDataCnt">
				<%	'選択した地区CDのvalueが設定
					for agintIndex2=0 to 500 %>
						<input type="hidden" name="hidSelectData">		
				<%  next %>
			</td>
			<% '店舗選択追加 %>
			<td width="50px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
			</td>
			<td nowrap width="210px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:210px" align="left" multiple>
				<%
					call csMakeList(agstrTenpoMData,0,1,"NOSELECT",True,agTenpoTotalData)
				%>	
				</select>
				<input type="hidden" name="hidTenpoDataCnt">
				<%	'選択した店舗CDのvalueが設定
					for agintIndex2=0 to 500 %>
						<input type="hidden" name="hidTenpoSelectData">		
				<%  next %>
			</td>
		</tr>
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">管理番号</font>
			</td>
			<td colspan="3" nowrap width="300px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="text" name="txtKanriNo" style="text-align:right" maxlength="10">
		</td></tr>	
	</table>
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
'*  更新履歴　    : 2005/10/14 Ver 001 版数を001とする  by toho大森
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
	<td colspan="3" nowrap width="300px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
	<%'年セット%>
	 	<select size="1" id="Shitei_Year" name="Shitei_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi('Youbi');">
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
	 	<select size="1" id="Shitei_Month" name="Shitei_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi('Youbi');">
	 	<%
	 	for aplngIdx = 1 to  12
	 		if aplngIdx = DatePart("m",now) then	'システム月%>
	 			<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
	 		else
	 			%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
	 		end if			
	 	next 
	 	%>
	 	</select>
	 	月
			
	<%'日セット%>
	 	<select size="1" id="Shitei_Day" name="Shitei_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi('Youbi');">
	 	<%
	 	for aplngIdx = 1 to  31
	 		if aplngIdx = DatePart("d",now) then	'システム日%>
	 			<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
	 		else
	 			%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
	 		end if			
	 	next 
	 	%>
	 	</select>
	 	日
	 	<font id="Youbi"></font>
	 </td>

	<%
end sub
%>

<%
Sub asSet_Koushinbi()
'************************************************************************
'*  関数名　　    : Sub asSet_Koushinbi() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の更新日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2005/11/15 Rev 5.11.16 版数を001とする  by 安倍
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))	'システム年 - 1年
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))		'システム年 + 1年
%>	
	<td nowrap width="70px" height="20px" bgcolor="<% = ORDER_TABLE_TITLE %>">
		<font color="white">更新日</font>
	</td>
	<td colspan="3" nowrap width="400px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
		<!-- 年セット -->
		<select size="1" id="Koushinbi_Year" name="Koushinbi_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi('Koushin_Youbi');">
		<option value="9999"></option>
	<%	for aplngIdx = aplngYear_First to  aplngYear_Last
		'	if aplngIdx = DatePart("yyyy",now) then		'システム年%>
<!--				<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>--><%
		'	else
				%><option value="<%=aplngIdx%>"><%=aplngIdx%></option>
	<%	'	end if
		next %>
		</select>
		年
			
		<!-- 月セット -->
		<select size="1" id="Koushinbi_Month" name="Koushinbi_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi('Koushin_Youbi');">
		<option value="99"></option>
	<%	for aplngIdx = 1 to  12
		'	if aplngIdx = DatePart("m",now) then	'システム月%>
<!--				<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>--><%
		'	else
				%><option value="<%=aplngIdx%>"><%=aplngIdx%></option>
	<%	'	end if
		next %>
		</select>
		月
			
		<!-- 日セット -->
		<select size="1" id="Koushinbi_Day" name="Koushinbi_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi('Koushin_Youbi');">
		<option value="99"></option>
	<%	for aplngIdx = 1 to  31
		'	if aplngIdx = DatePart("d",now) then	'システム日%>
<!--				<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>--><%
		'	else
				%><option value="<%=aplngIdx%>"><%=aplngIdx%></option>
	<%	'	end if
		next %>
		</select>
		日
		<font id="Koushin_Youbi"></font>
		&nbsp;
		<!-- 時セット -->
		<select size="1" id="Koushin_Hour" name="Koushin_Hour" style="HEGHT:20px; WIDTH:40px">
		<option value="99"></option>
	<%	For aplngIdx = 0 To 23 %>
	<%	'	If CLng(aplngIdx) = CLng(DatePart("h",now)) Then %>
<!--				<option value="<%=aplngIdx%>" selected><%= aplngIdx %>--></option>
	<%	'	Else %>
				<option value="<%=aplngIdx%>"><%= aplngIdx %></option>
	<%	'	End If %>
	<%	Next %>
		</select>
		時
		<!-- 分セット -->
		<select size="1" id="Koushin_Min" name="Koushin_Min" style="HEGHT:20px; WIDTH:40px">
		<option value="99"></option>
	<%	For aplngIdx = 0 To 59 %>
	<%	'	If CLng(aplngIdx) = CLng(DatePart("n",now)) Then %>
<!--				<option value="<%=aplngIdx%>" selected><%= aplngIdx %>--></option>
	<%	'	Else %>
				<option value="<%=aplngIdx%>"><%= aplngIdx %></option>
	<%	'	End If %>
	<%	Next %>
		</select>
		分
	</td>

	<%
end sub
%>

<%
function afGetCenter()
'************************************************************************
'*  関数名　　: function afGetCenter() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の配送センターデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'*            : 2010/03/16 Rev 10.3.16 閉店店舗対応 by 宮本
'************************************************************************

	afGetCenter = false
	
	'M_店舗からデータ取得
'	xStr = " SELECT 店舗CD,店舗名称"
'	xStr = xStr & "  FROM M_店舗"
'	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
'	xStr = xStr & "   AND 店舗区分=2"
'	xStr = xStr & " ORDER BY 店舗CD"

	xStr = " SELECT M_店舗.店舗CD,M_店舗.店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "		  M_店舗詳細"
	xStr = xStr & "	   ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "	  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "		  M_企業修正"
	xStr = xStr & "	   ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD =" & aglngKigyoCd
	xStr = xStr & "   AND 店舗区分=2"
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "				THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "				ELSE '9999/99/99' END) >= '" & left(cfSetDatetime(),10) & "' "
	xStr = xStr & " ORDER BY 店舗CD"
	
	agbooCenterRes=cfMkArraySearchData(xStr,agintCenterCnt,agstrCenterMTbl,True)
	
   	select case agbooCenterRes
	case SQL_NG
	'エラー
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asMessageHTML(0)
%>
		<script Language="JavaScript">
		<!--
			parent.fraCommand.location.href = "command.asp?preview=1";
		-->
		</script>
<%
		exit function
	end select
	
	afGetCenter = true
	
End function
%>

<%
function afChkCenter()
'************************************************************************
'*  関数名　　: function afChkCenter() 
'*  版数　　　: 001
'*  機能概要　: 本部ないし配送センターかのチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/12/26 Ver 001 版数を001とする  by toho大森
'************************************************************************

	afChkCenter = false
	
	'M_店舗からデータ取得：本部か配送部門
	xStr = " SELECT 店舗CD,店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "   AND 店舗CD=" & agintTenpo
	xStr = xStr & "   AND 店舗区分 IN(1,2)"
	xStr = xStr & " ORDER BY 店舗CD"
	
	agbooCenterRes=cfMkArraySearchData(xStr,agintCenterCnt,agstrCenterMTbl,True)
	
   	select case agbooCenterRes
	case SQL_NG
	'エラー
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asMessageHTML(4)
%>
		<script Language="JavaScript">
		<!--
			parent.fraCommand.location.href = "command.asp?preview=1";
		-->
		</script>
<%
		exit function
	end select
	
	afChkCenter = true
	
End function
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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'*            : 2010/03/16 Rev 10.3.16 閉店店舗対応 by 宮本
'************************************************************************

	afSelect_TenpoM = false

	'M_店舗から店舗CD、店舗名称取得		
'	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
'	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
'	xStr = xStr & " ORDER BY 店舗CD"

	xStr = " SELECT M_店舗.店舗CD,M_店舗.店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "		  M_店舗詳細"
	xStr = xStr & "	   ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "	  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "		  M_企業修正"
	xStr = xStr & "	   ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD =" & aglngKigyoCd
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "				THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "				ELSE '9999/99/99' END) >= '" & left(cfSetDatetime(),10) & "' "
	xStr = xStr & " ORDER BY 店舗CD"

	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,agTenpoTotalData,agstrTenpoMData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_TenpoNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_TenpoNM(SQL_NG)
		exit function
	end select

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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asTenpoM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="error.asp?xMsg=店舗マスタにデータがありませんでした";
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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 科目CD,科目名称"
	apstrSQL = apstrSQL & " FROM M_科目"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 科目CD"

	select case cfMkArraySearchData(apstrSQL,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_KamokuNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'*            : 2010/03/16 Rev 10.3.16 閉店店舗対応 by 宮本
'************************************************************************

	afSelect_HaisoD = false

	'M_店舗からデータ取得
'	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
'	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
'	xStr = xStr & " AND 店舗区分 = 2"
'	xStr = xStr & " ORDER BY 店舗CD"

	xStr = " SELECT M_店舗.店舗CD,M_店舗.店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "		  M_店舗詳細"
	xStr = xStr & "	   ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "	  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "		  M_企業修正"
	xStr = xStr & "	   ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD =" & aglngKigyoCd
	xStr = xStr & "   AND 店舗区分=2"
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "				THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "				ELSE '9999/99/99' END) >= '" & left(cfSetDatetime(),10) & "' "
	xStr = xStr & " ORDER BY 店舗CD"

	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,agHaiSoTotalData,agstrHaiSoData,True)

	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_HaisoNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_HaisoNM(SQL_NG)
		exit function
	end select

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
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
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
sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "配送センターが登録されていません"
		case 4
			apstrMsg = "本部または配送センター以外は利用できません"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
