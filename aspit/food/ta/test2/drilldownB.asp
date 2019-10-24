<!--#INCLUDE FILE="../../../drillDown.asp"-->

<%
	Dim xIdx		'カウンタ
	Dim xStartY		'月度開始日(年)
    Dim xStartM		'月度開始日(月)
    Dim	xStartD		'月度開始日(日)
    Dim xKigyoTitle	'企業名ﾀｲﾄﾙ
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xRowSpan
	Dim xKensaku    '検索条件取得用(配列)
	Dim xBackFlg    '戻り遷移用
	Dim xDispCount  '画面遷移回数用
	Dim xCokkieCount'Cookie特定用
	Dim xKensakuOn  '検索実行判定
	Dim xBackurl    '戻り先URL
    Dim apintIdx
	Dim agintPageCount
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	'検索実行フラグ取得
	if request("hidKensakuOn") <> "" then
	    xKensakuOn = request("hidKensakuOn")
	else
	    xKensakuOn = 0
	end if
	
	'戻り遷移作URL設定
	if request("hidBackurl") <> "" then
	    xBackurl = request("hidBackurl")
	else
	    xBackurl = BACK_URL
	end if
		
    '画面遷移回数カウント,Cookie特定用カウント設定
	if request("hidDispCount") <> "" AND  xKensakuOn = 1 then
	    '検索実行の場合は変更なし
	    xDispCount = request("hidDispCount")
	    xCokkieCount = request("hidCookieCount")
	else if xBackFlg = 1 then
	       '戻り遷移時はカウント-1
	        xDispCount = cint(request("hidDispCount")) - 1
	        if request("hidCookieCount") = 0 then
	            'Cookie最大編数値は4のため、0→4に進む	        
				xCokkieCount = 4
			else
				xCokkieCount = cint(request("hidCookieCount")) -1
			end if
	     else 
	         if request("hidDispCount") <> "" then
	             if request("hidDispCount") =< 3 then
	                 '戻り遷移は最大5回までのため、最大値4まで設定
	                 xDispCount = cint(request("hidDispCount")) + 1
	             end if
				 xCokkieCount = request("hidCookieCount")
	         else
	             xDispCount = 0
	             xCokkieCount = 0
	         end if
	     end if	    
	end if
		
	xYear  = Year(Now)
	xMonth = Month(Now)
	xDay   = Day(Now)
	
	'年度指定時　デフォルト値
	xYear  = Cint(DatePart("yyyy",apstrMonth))
	xMonth = Month(apstrMonth)

	'日付範囲指定時　開始日デフォルト時	
	xStartY = Cint(DatePart("yyyy",agstrDefYear))
	xStartM = Cint(DatePart("m",agstrDefMonth))
	xStartD = Cint(DatePart("d",apstrShimeStartDate))

	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If
  
	Call ckGetCookie(xBackFlg,xCokkieCount,xDispCount,xKensaku)
			
	if request("hidDispCount") <> "" AND xKensakuOn <> 1 AND xBackFlg <> 1 then
	'通常画面遷移時は前の画面の値をGETした後に、カウントアップ
	     xCokkieCount = Cint(xCokkieCount) + 1
    end if
	Response.Write xCokkieCount
	    


%>
 <SCRIPT language="JavaScript">
  <!--

function jsGetCookie() {
        ckGetCookie();                  
//   	    frmKakunin.hidbackurl.value = xUrl;

	    document.getElementById("lblkakuTenpoCd").innerHTML = cookie['CkTenpoCd'];
	    frmKakunin.hidkakuTenpoCd.value = cookie['CkTenpoCd'];

	    document.getElementById("lblkakuTime").innerHTML = cookie['CkShainCd'];
	    frmKakunin.hidkakuTime.value = cookie['ShainCd'];
}

function jsSetCookie() {
    kensakudata = new Array();
    var  backflg 
    var  count 
    
    kensakudata['TenpoCd'] = frmKakunin.hidkakuTenpoCd.value;
    kensakudata['TenpoCd'] = "1111111";
    kensakudata['ShainCd'] = frmKakunin.hidkakuTime.value;
    kensakudata['ShainCd'] = "2222222";   
    backflg = 1;
    count = 1;

    ckSetCookie(kensakudata,backflg,count);
}


  //-->
  </SCRIPT>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</HEAD>
<BODY onload="">
<form action="meisai.asp" method="post" name="frmKakunin" target="_self" onsubmit="javascript:asjSetCookie();">
<P>画面遷移テスト(画面Ｂ)</P>
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
    <tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" style="HEIGHT:22px;WIDTH:25%"><font color="white">店舗CD</font></td>
 		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" style="HEIGHT:22px;WIDTH:25%">
			<input name="txtTenpoCd" value="<%= agintTenpoCd %>" style="HEIGHT:22px;WIDTH:100%" maxlength="30">
		</td>
		<td bgcolor="<%= GD_TABLE_TITLE %>" style="HEIGHT:22px;WIDTH:25%"><font color="white">時間</font></td>
 		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" style="HEIGHT:22px;WIDTH:25%">
			<input name="txtTime" value="<%= agstrTime %>" style="HEIGHT:22px;WIDTH:100%" maxlength="30">
		</td>
    </tr>
    <tr>
    	<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">確定店舗CD</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
	        <span id="lblkakuTenpoCd"><% = agintkakuTenpoCd %></span>
			<input type="hidden" name="hidkakuTenpoCd" value="<% = agintkakuTenpoCd %>"></td>
		</td>
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">確定時間</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
	        <span id="lblkakuTime"><% = agstrkakuTime %></span>
			<input type="hidden" name="hidkakuTime" value="<% = agstrkakuTime %>"></td>
		</td>
    </tr>
    </table>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
    <tr>
		<td align="right">
			<input type="button" value="検索" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="jsSetCookie()" id="btnKoushin"></td>

    </tr>
	</Table>
	<br>
	<br>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	    <tr>
		    <td align="right">
			    <input type="button" value="画面Bへ" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="nextPageB()" id="btnKoushin">
		    </td>
		    <td align="center">
			    <input type="button" value="画面Cへ" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="nextPageC()" id="btnKoushin">
		    </td>
		    <td align="left">
				<input type="button" value="戻る" name="btnback" style="HEIGHT:25px;WIDTH:110px" onclick="BackPage()" id="btnback"
				<% = agstrdisable %>></td>
		    </td>
		    <td align="left">
			    <input type="button" value="cookie値確認" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="DispCookie()" id="btnKoushin">
		    </td>
	    <tr>
	</table>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="470px">
	    <tr>
		    <td align="left" colspan="4">
			    ※画面遷移時は確定情報が保持され、次画面へ引き継がれます。</br>
			    ※戻り遷移の時は遷移前の確定情報が遷移先画面に表示されます。
		    </td>
	    <tr>	
	</table>
		<% if request("backflg") = 1 then %>
		    <input type="hidden" name="hidbackurl">
		<% else %>
		    <input type="hidden" name="hidbackurl" value="<%= request("hidbackurl") %>">
        <% end if %>
		<input type="hidden" name="backflg" value="<%= xBackurl %>">
		<input type="hidden" name="moveflg" value="<%= request("moveflg") %>">
		<input type="hidden" name="mvcount" value="<%= agintmvcount %>">		
        <input type=hidden name=hidSessionID value="<% = SESSION.SessionID %>">
        <input type=hidden name=hidgetcookie>
</form>
</BODY>
 <SCRIPT language="JavaScript">
  <!--

function nextPageB() {
//    csSetCookie('sess_' + frmKakunin.mvcount.value,frmKakunin.hidSessionID);          
    var url = "dispB.asp?hidbackurl=dispA.asp&backflg=0&hidkakuTenpoCd=" + frmKakunin.hidkakuTenpoCd.value +
              "&hidkakuTime=" + frmKakunin.hidkakuTime.value + "&mvcount=" + frmKakunin.mvcount.value;
 
    location.href= url;
}

function nextPageC() {
//    csSetCookie('sess_' + frmKakunin.mvcount.value,frmKakunin.hidSessionID);          
    var url = "dispC.asp?hidbackurl=dispA.asp&backflg=0&hidkakuTenpoCd=" + frmKakunin.hidkakuTenpoCd.value +
              "&hidkakuTime=" + frmKakunin.hidkakuTime.value + "&mvcount=" + frmKakunin.mvcount.value;

    location.href= url;
}
      
function BackPage() {
    var backurl = frmKakunin.hidbackurl.value + "?backflg=1&mvcount=" + frmKakunin.mvcount.value
    location.href=backurl;
}

// クッキー保存
function asjSetCookie(){
    if (frmKakunin.backflg.value != 1 || frmKakunin.backflg.value == "") {
	    // 戻り用URL
 	    if (frmKakunin.hidbackurl.value == "") { //値が存在しない場合はcookie情報削除
            deleteCookie('url_' + frmKakunin.mvcount.value);
        } else { 
 	        csSetCookie('url_' + frmKakunin.mvcount.value,frmKakunin.hidbackurl.value);
        }

/*
        //画面毎にcookie値を保存 	 
        if (frmKakunin.hidkakuTenpoCd.value == "") {//値が存在しない場合はcookie情報削除
            deleteCookie('TenpoCd_' + frmKakunin.mvcount.value);
        } else { 
 	        csSetCookie('TenpoCd_' + frmKakunin.mvcount.value,frmKakunin.hidkakuTenpoCd.value);
        }
 	    if (frmKakunin.hidkakuTime.value == "") {//値が存在しない場合はcookie情報削除
            deleteCookie('kakuTime_' + frmKakunin.mvcount.value);
        } else { 
            csSetCookie('kakuTime_' + frmKakunin.mvcount.value,frmKakunin.hidkakuTime.value);
        }
*/
         //画面毎にcookie値を保存 	 
 	    if (frmKakunin.hidkakuTenpoCd.value == "") {//値が存在しない場合はcookie情報削除
            deleteCookie('TenpoCd');
        } else { 
 	        csSetCookie('TenpoCd',frmKakunin.hidkakuTenpoCd.value);
        }
        if (frmKakunin.hidkakuTime.value == "") {//値が存在しない場合はcookie情報削除
            deleteCookie('kakuTime');
        } else { 
 	        csSetCookie('kakuTime',frmKakunin.hidkakuTime.value);
        }	
    }
}

function asjClearCookie(){
    var sess = csGetCookie('sess_' + frmKakunin.mvcount.value);    
    if (sess != "" ) { 
        if (frmKakunin.hidSessionID != csGetCookie('sess_' + frmKakunin.mvcount.value)) { 
            for (var i=0; i<frmKakunin.mvcount.value;i++) {
    	        csSetCookie('url_' + i,"");
   	            csSetCookie('TenpoCd_' + i,"");
	            csSetCookie('kakuTime_' + i,"");
             //createCookie(name,"",-1); ←cookieの変数自体削除する場合はこちら
             }
             frmKakunin.mvcount.value=0 
             frmKakunin.btnback.disabled = true;
         }
    }
}

// クッキー保存値取得
function asjGetCookie(){
    if (frmKakunin.backflg.value == 1) {
    	var xUrl = "";
	    xUrl = csGetCookie('url_' + frmKakunin.mvcount.value);
//	    xUrl = csGetCookie('url');
	    //if (xUrl == ""){xUrl = 'dispA.asp';}
	    frmKakunin.hidbackurl.value = xUrl;

    	var xTenpoCd = "";
//	    xTenpoCd = csGetCookie('TenpoCd_' + frmKakunin.mvcount.value);
	    xTenpoCd = csGetCookie('TenpoCd');
	    document.getElementById("lblkakuTenpoCd").innerHTML = xTenpoCd;
	    frmKakunin.hidkakuTenpoCd.value = xTenpoCd;

    	var xkakuTime = "";
//	    xkakuTime = csGetCookie('kakuTime_' + frmKakunin.mvcount.value);
	    xkakuTime = csGetCookie('kakuTime');
	    document.getElementById("lblkakuTime").innerHTML = xkakuTime;
	    frmKakunin.hidkakuTime.value = xkakuTime;
	}	
}

function DispCookie() {
//     alert('現在の画面のcookie値は : \n url =' + csGetCookie('url_' + frmKakunin.mvcount.value) +     
//     '\n店舗CD = ' + csGetCookie('TenpoCd_' + frmKakunin.mvcount.value) +
//     '\n時間 = ' + csGetCookie('kakuTime_' + frmKakunin.mvcount.value) +
//     '\n画面表示カウント = ' + frmKakunin.mvcount.value +
//     '\nです')
     alert('現在の画面のcookie値は : \n url =' + csGetCookie(frmKakunin.mvcount.value) +     
     '\n店舗CD = ' + csGetCookie('TenpoCd') +
     '\n時間 = ' + csGetCookie('kakuTime') +
     '\n画面表示カウント = ' + frmKakunin.mvcount.value +
     '\nです')
}

function kakutei() {

     
     frmKakunin.mvcount.value=0; 
     
     document.getElementById("lblkakuTenpoCd").innerHTML=frmKakunin.txtTenpoCd.value;
     document.getElementById("lblkakuTime").innerHTML=frmKakunin.txtTime.value;
     frmKakunin.hidkakuTenpoCd.value=frmKakunin.txtTenpoCd.value;
     frmKakunin.hidkakuTime.value=frmKakunin.txtTime.value;
     //cookieに確定情報保存    
 	 if (frmKakunin.txtTenpoCd.value == "") {//値が存在しない場合はcookie情報削除
//         deleteCookie('TenpoCd_' + frmKakunin.mvcount.value);
        deleteCookie('TenpoCd');
   } else { 
// 	     csSetCookie('TenpoCd_' + frmKakunin.mvcount.value,frmKakunin.txtTenpoCd.value);
 	     csSetCookie('TenpoCd',frmKakunin.txtTenpoCd.value);
   }
 	 if (frmKakunin.txtTime.value == "") {//値が存在しない場合はcookie情報削除
//         deleteCookie('kakuTime_' + frmKakunin.mvcount.value);
         deleteCookie('kakuTime');
     } else { 
// 	     csSetCookie('kakuTime_' + frmKakunin.mvcount.value,frmKakunin.txtTime.value);
  	     csSetCookie('kakuTime',frmKakunin.txtTime.value);
    }
         
	 //txt情報クリア
     frmKakunin.txtTenpoCd.value = "";
     frmKakunin.txtTime.value = "";
     frmKakunin.btnback.disabled = true;     
}

// クッキーの削除
function deleteCookie(uName) {
  cName = uName+"="; // 削除するクッキー名
  dTime = new Date();
  dTime.setYear(dTime.getYear() - 1);
  document.cookie = cName + ";expires=" + dTime.toGMTString();
}

  //-->
  </SCRIPT>

</HTML>
