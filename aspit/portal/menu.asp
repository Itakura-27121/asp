<%@ LANGUAGE = VBSCRIPT %>
<% Option Explicit %>
<% Response.Buffer = True %>

<!-- #include file="include/db.inc" -->
<!-- #include file="include/adovbs.inc" -->
<!-- #include file="include/errors.inc" -->

<html>
<head>
<style type="text/css"><!--td,th {font-size:8pt}--></style>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<!--<META NAME="GENERATOR" Content="UNISYS Bizaction 2.0">-->
<title>メニュー</title>
<%
    Dim strQA       ' QAページの場所指定

    Select Case Session("ComType")
        Case "4"
            strQA = "qa/tenqa.htm"
        Case "2"
            strQA = "qa/toriqa.htm"
        Case "3"
            strQA = "qa/honqa.htm"
    End Select

%>
<base target="main">
</head>
<body bgcolor="#FFCC00">
<center>
<% If Session("ComType") = "1" Then %>
<!--ASPIT管理者用-->
<span style="cursor:hand"><a href="nugget.asp#1"><img src="img/api.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#2"><img src="img/aspit.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#3"><img src="img/toi_torihiki.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#4"><img src="img/osi_gaishoku.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#5"><img src="img/osi_honbu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#6"><img src="img/kaigishitu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<% ElseIf Session("ComType") = "3" Then %>
<!--外食企業本部用-->
<span style="cursor:hand"><a href="nugget.asp#1"><img src="img/api.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#2"><img src="img/aspit.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#3"><img src="img/toi_torihiki.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#4"><img src="img/osi_torihiki.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#5"><img src="img/osi_honbu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#6"><img src="img/kaigishitu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<% ElseIf Session("ComType") = "5" Then %>
<!--外食企業本部用-->
<span style="cursor:hand"><a href="nugget.asp#1"><img src="img/api.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#2"><img src="img/aspit.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#3"><img src="img/toi_torihiki.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#4"><img src="img/osi_torihiki.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#5"><img src="img/osi_honbu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#6"><img src="img/kaigishitu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<% ElseIf Session("ComType") = "4" Then %>
<!--外食企業店舗用-->
<span style="cursor:hand"><a href="nugget.asp#1"><img src="img/api.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#2"><img src="img/aspit.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#3"><img src="img/osi_honbu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#4"><img src="img/kaigishitu.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<% ElseIf Session("ComType") = "2" Then %>
<!--取引先用-->
<span style="cursor:hand"><a href="nugget.asp#1"><img src="img/api.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#2"><img src="img/aspit.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#3"><img src="img/toi_gaishoku.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<span style="cursor:hand"><a href="nugget.asp#4"><img src="img/osi_gaishoku.gif" border="0" WIDTH="115" HEIGHT="17"></a></span>
<br>
<% End If %>
<hr color="#:639A9C">
<% If Session("ComType") = "1" Then %>
<!--ASPIT管理者用-->
<span style="cursor:hand"><img src="img/kojinjoho.gif" onclick="fnKojin();" alt="クリックすると会員様管理画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/address.gif" onclick="fnAddress();" alt="クリックするとアドレス帳を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/download.gif" onclick="fnDownLoad();" alt="クリックするとダウンロード画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/logoff.gif" onclick="fnLogoff();" alt="クリックするとログオフします。" WIDTH="116" HEIGHT="32"></span>
<br>
<% ElseIf Session("ComType") = "3" Then %>
<!--外食企業本部用-->
<span style="cursor:hand"><img src="img/kojinjoho.gif" onclick="fnKojin();" alt="クリックするとパスワード変更画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/address.gif" onclick="fnAddress();" alt="クリックするとアドレス帳を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/download.gif" onclick="fnDownLoad();" alt="クリックするとダウンロード画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/logoff.gif" onclick="fnLogoff();" alt="クリックするとログオフします。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/qa.gif" onclick="fnQA('<%= strQA %>');" alt="クリックするとよくあるＱ＆Ａ画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<% ElseIf Session("ComType") = "4" Then %>
<!--外食企業店舗用-->
<span style="cursor:hand"><img src="img/kojinjoho.gif" onclick="fnKojin();" alt="クリックするとパスワード変更画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/address.gif" onclick="fnAddress();" alt="クリックするとアドレス帳を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/download.gif" onclick="fnDownLoad();" alt="クリックするとダウンロード画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/logoff.gif" onclick="fnLogoff();" alt="クリックするとログオフします。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/qa.gif" onclick="fnQA('<%= strQA %>');" alt="クリックするとよくあるＱ＆Ａ画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<% ElseIf Session("ComType") = "2" Then %>
<!--取引先用-->
<span style="cursor:hand"><img src="img/kojinjoho.gif" onclick="fnKojin();" alt="クリックするとパスワード変更画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/address.gif" onclick="fnAddress();" alt="クリックするとアドレス帳を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/download.gif" onclick="fnDownLoad();" alt="クリックするとダウンロード画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/logoff.gif" onclick="fnLogoff();" alt="クリックするとログオフします。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/qa.gif" onclick="fnQA('<%= strQA %>');" alt="クリックするとよくあるＱ＆Ａ画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<% ElseIf Session("ComType") = "6" Then %>
<!--メーカー用 Rev 9.5.15-->
<span style="cursor:hand"><img src="img/kojinjoho.gif" onclick="fnKojin();" alt="クリックするとパスワード変更画面を表示します。" WIDTH="116" HEIGHT="32"></span>
<br>
<span style="cursor:hand"><img src="img/logoff.gif" onclick="fnLogoff();" alt="クリックするとログオフします。" WIDTH="116" HEIGHT="32"></span>
<br><br>
<% End If %>
<script language="JavaScript"> 
<!-- 
function fnLogoff()
{
    window.document.frmLogoff.submit() ;
}
function fnKojin()
{
    window.document.frmMenu.flg.value = '11' ;
    window.document.frmMenu.submit() ;
}
function fnAddress()
{
    window.document.frmMenu.flg.value = '12' ;
    window.document.frmMenu.submit() ;
}
function fnDownLoad()
{
    window.document.frmMenu.flg.value = '14' ;
    window.document.frmMenu.submit() ;
}
function fnQA(qa)
{
    nWin = window.open(qa,"QAWindow") ;
}

cldr = ""; 
day = new Date(); 
thisday = day.getDate();  //今日の日付 - 背景色を変更するため 
day.setDate(1);       //今月最初の日にセット 
month = day.getMonth() + 1; 
 
year = day.getYear(); 
if(year < 2000) year += 1900; 
numdays = new Array(31,28,31,30,31,30,31,31,30,31,30,31); 
 
// うるう年 
if((year%4 == 0) && (year%100 != 0) || (year%400 == 0)) numdays[1] = 29; 
 
// 休日の定義 
if(month == 1){holiday1 = 1; holiday2 = 14-(day.getDay()+5)%7; holiday3 = -1}  //成人の日 
else if(month == 2){holiday1 = 11; holiday2 = -1; holiday3 = -1} 
else if(month == 3){ 
  ed =  20.8431 + 0.242194 * (year - 1980) - Math.floor((year - 1980)/4);  //春分の日 
  holiday1 = Math.floor(ed); 
  holiday2 = -1; 
  holiday3 = -1; 
} 
else if(month == 4){holiday1 = 29; holiday2 = -1; holiday3 = -1} 
else if(month == 5){holiday1 = 3; holiday2 = 4; holiday3 = 5} 
else if(month == 6){holiday1 = -1; holiday2 = -1; holiday3 = -1} 
else if(month == 7){holiday1 = 18; holiday2 = -1; holiday3 = -1} 
else if(month == 8){holiday1 = -1; holiday2 = -1; holiday3 = -1} 
else if(month == 9){ 
  holiday1 = 15; 
  ed =  23.2488 + 0.242194 * (year - 1980) - Math.floor((year - 1980)/4);  //秋分の日 
  holiday2 = Math.floor(ed); 
  holiday3 = -1 
} 
else if(month == 10){holiday1 = 14-(day.getDay()+5)%7;; holiday2 = -1; holiday3 = -1}  //体育の日 
else if(month == 11){holiday1 = 3; holiday2 = 23; holiday3 = -1} 
else if(month == 12){holiday1 = 23; holiday2 = -1; holiday3 = -1} 
// 休日の定義終わり 
 
 
// カレンダー本体 
cldr += "<table border=\"0\">"; 
cldr += "<tr align=center><th colspan=7>"+month+"月</th></tr>"; 
cldr += "<tr align=center><th><font color=\"#ff0000\">日</a></th><th>月</th><th>火</th><th>水</th><th>木</th><th>金</th><th><font color=\"#0000ff\">土</a></th></tr>"; 
 
 
// 日付の書き込み 
for(sunday = 1-day.getDay(); sunday <= 31; sunday +=7){ 
  cldr += "<TR align=center>"; 
  for(i = sunday; i < sunday + 7; i++){ 
    if((i > 0) && (i <= numdays[month-1])){ 
      day.setDate(i); 
      today = day.getDay(); 
 
      if(thisday == i) cldr += "<td bgcolor='#:639A9C'>";    // 今日の背景色を緑にする 
        else cldr += "<td>"; 
 
      if(today == 0){ 
        cldr += "<font color=\"#ff0000\" style=\"font-size:8pt\">"+ i +"</font></td>"; 
      }else if((i == holiday1)||(i == holiday2)||(i == holiday3)){ 
        cldr += "<font color=\"#ff0000\" style=\"font-size:8pt\">"+ i +"</font></td>"; 
      }else if((today == 1)&&((i-1 == holiday1)||(i-1 == holiday2)||(i-1 == holiday3))){ 
        cldr += "<font color=\"#ff0000\" style=\"font-size:8pt\">"+ i +"</font></td>"; 
      }else if(today == 6){ 
        cldr += "<font color=\"#0000ff\" style=\"font-size:8pt\">"+ i +"</font></TD>"; 
      }else{ 
        cldr += ""+ i +"</td>"; 
      } 
 
    }else{ 
      cldr += "<td></td>"; 
    } 
  } 
  cldr += "</TR>"; 
} 
 
 
cldr += "</TABLE>"; 
 
document.write(cldr); 
 
// --> 
</script> 
<form method="post" action="logincheck.asp" name="frmLogoff" target="_top">
<input type="hidden" name="job" value="3">
</form>
<form method="post" action="nugget_sub.asp" name="frmMenu" target="_top">
<input type="hidden" name="flg" value="0">
</form>
</body> 
</html> 
