<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->

<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 検索条件画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/01/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: Rev 13.2.25 曜日区分の追加
'*  　　　　　　  : URLの引数によりログイン無しで使用できるよう処理追加 by 神田
'*                 : Rev 17.4.24 No.17_023 発注締状況一覧のスマホ画面対応（s-694) by チュン
'************************************************************************

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>
<script language="javascript">
<!--
	history.forward();
	 
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.hidNen","document.frmSearch.hidTuki","document.frmSearch.hidHi","HattyuYoubi" %>
	return true;
}
function afGetYoubiT()
{
	<% csGetDayname "document.frmSearch.hidNenT","document.frmSearch.hidTukiT","document.frmSearch.hidHiT","HattyuYoubiT" %>
	return true;
}

function asOnLoad(){
  
    <%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
   
	//PC以外の場合
	document.getElementById("idhidNen").style.width   = "80px";
	document.getElementById("idhidTuki").style.width  = "60px";
	document.getElementById("idhidHi").style.width    = "60px";
	document.getElementById("idhidNenT").style.width  = "80px";
	document.getElementById("idhidTukiT").style.width = "60px";
	document.getElementById("idhidHiT").style.width   = "60px";
	<%End If%>
    
    <%If CStr(Trim(Request("hidAutoSession"))) = "1"Then%>       
        parent.fraKensaku.frmSearch.submit()              
    <%End If%>
}

//-->
</script>
<%
	Call Main()
	
Sub Main
Dim xIdx			'カウンタ
Dim xYear_First		'年始め
Dim xYear_Last		'年終わり
Dim xYear_Now       '現在の年
Dim xMonth_Now      '現在の月
Dim xDay_Now        '現在の日
Dim xYear_Shift 
Dim xMonth_Shift
Dim xDay_Shift
Dim xMinusDay
	
	'年月日セット
	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	xYear_Last  = DatePart("yyyy",now)
    xYear_Now   = DatePart("yyyy",now)
    xMonth_Now  = DatePart("m",now)
    xDay_Now    = DatePart("d",now)
    
    'ダイレクトアクセス時
    If CStr(Trim(Request("hidAutoSession"))) = "1"Then 
        xMinusDay = -8 
    Else
        xMinusDay = 0         
    End If

    xYear_Shift = DatePart("yyyy",dateadd("d",xMinusDay,now))
    xMonth_Shift = DatePart("m",dateadd("d",xMinusDay,now))
    xDay_Shift = DatePart("d",dateadd("d",xMinusDay,now))
%>
<body onload="afGetYoubi();afGetYoubiT();asOnLoad();">
	<form action="list.asp" method="POST" name="frmSearch" target="fraList">
	<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0">
	<tr align="center">
		<td width="100%">
		<table width="380px" border="1" cellspacing="1">
		<tr height="40px">
			<td nowrap width="60px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<font color="white">日付</font>
			</td>
			<td nowrap width="320px"bgcolor="<% = REFER_TABLE_FIELD %>">
				<select size="1" name="hidNen" id="idhidNen" style="height: 22px; width: 55px" onchange="afGetYoubi();">
			<%	For xIdx = xYear_First To xYear_Last
					If CStr(xIdx) = CStr(xYear_Shift) Then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%		Else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%		End If
				Next %>
				</select>年
				<select size="1" name="hidTuki" id="idhidTuki" style="height: 22px; width: 40px" onchange="afGetYoubi();">
			<%	For xIdx = 1 To  12
                
					If CStr(xIdx) = CStr(xMonth_Shift) Then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%		Else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%		End If
				Next %>
				</select>月
				<select size="1" name="hidHi" id="idhidHi" style="height: 22px; width: 40px" onchange="afGetYoubi();">
			<%	For xIdx = 1 To  31                
                    IF CStr(xIdx) = CStr(xDay_Shift) Then%> 
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
		    <%		Else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
		    <%		End If                                  
				Next %>
				</select>日<font id="HattyuYoubi"></font>～
				<br>
				<select size="1" name="hidNenT" id="idhidNenT" style="height: 22px; width: 55px" onchange="afGetYoubiT();">
			<%	For xIdx = xYear_First To xYear_Last
					If CStr(xIdx) = CStr(xYear_Now) Then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%		Else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%		End If
				Next %>
				</select>年
				<select size="1" name="hidTukiT" id="idhidTukiT" style="height: 22px; width: 40px" onchange="afGetYoubiT();">
			<%	For xIdx = 1 To  12
					If CStr(xIdx) = CStr(xMonth_Now) Then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%		Else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%		End If
				Next %>
				</select>月
				<select size="1" name="hidHiT" id="idhidHiT" style="height: 22px; width: 40px" onchange="afGetYoubiT();">
			<%	For xIdx = 1 To  31
					If CStr(xIdx) = CStr(xDay_Now) Then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%		Else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%		End If
				Next %>
				</select>日<font id="HattyuYoubiT"></font>
			</td>
		</tr>
		<tr height="20px">
			<td nowrap width="60px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<font color="white">曜日</font>
			</td>
			<td nowrap width="320px"bgcolor="<% = REFER_TABLE_FIELD %>">
				<input type="checkbox" id="idchkWeek_1" name="chkWeek" value="1" checked>
					<label for="idchkWeek_1">日</label>&nbsp;
				<input type="checkbox" id="idchkWeek_2" name="chkWeek" value="2" checked>
					<label for="idchkWeek_2">月</label>&nbsp;
				<input type="checkbox" id="idchkWeek_3" name="chkWeek" value="3" checked>
					<label for="idchkWeek_3">火</label>&nbsp;
				<input type="checkbox" id="idchkWeek_4" name="chkWeek" value="4" checked>
					<label for="idchkWeek_4">水</label>&nbsp;
				<input type="checkbox" id="idchkWeek_5" name="chkWeek" value="5" checked>
					<label for="idchkWeek_5">木</label>&nbsp;
				<input type="checkbox" id="idchkWeek_6" name="chkWeek" value="6" checked>
					<label for="idchkWeek_6">金</label>&nbsp;
				<input type="checkbox" id="idchkWeek_7" name="chkWeek" value="7" checked>
					<label for="idchkWeek_7">土</label>&nbsp;
			</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
	</form>

	<%'list.aspにてエラー画面遷移用のフォーム%>
	<form name="frmError" method="post" action="error.asp" target="">
		<input type="hidden" name="hidErrorCd"     value="">
		<input type="hidden" name="hidMenuDisplay" value=""><%'1:ﾒﾆｭｰに戻るボタンを表示する%>
	</form>
</body>
</html>

<%
End Sub
%>