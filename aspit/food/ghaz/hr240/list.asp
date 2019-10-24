<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 本部受注照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/14 Ver 001 版数を001とする  by toho大森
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
function afSend_Sort(apKubun)
{
	document.frmSearch.radSort.value = apKubun;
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

	call csGetCookie
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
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
	
	<!--HTML本文開始-->
	<center>
	<body onload="afGetYoubi();" onunload="afCloseWin();">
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
			</td>
			<td nowrap align="center" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="btnReset" onclick="reset();afGetYoubi();">
			</td>
		</tr>
		<tr>
			<%
				call asSet_Shitei
			%>
		</tr>
		<tr>
			<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">改ページ</font>
			</td>
			<td colspan="3" nowrap width="300px" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="checkbox" name="radPage" value="1" onclick="afSend_Page()">科目
				<input type="checkbox" name="radPage" value="10" onclick="afSend_Page()">管理番号
				<input type="checkbox" name="radPage" value="100" onclick="afSend_Page()">納品日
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
				<input type="text" name="txtKanriNo" maxlength="10">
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
	<td colspan="3" nowrap width="260px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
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
	 			<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
	 		else
	 			%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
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
'************************************************************************

	afSelect_TenpoM = false

	'HTML作成		
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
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
'************************************************************************

	afSelect_HaisoD = false

	'HTML作成		
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 店舗区分 = 2"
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
