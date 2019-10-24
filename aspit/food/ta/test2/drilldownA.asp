<%@ Language=VBScript %>
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../tar010/meisai.asp"-->
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="error.asp"-->


<%


Set kensakudata = CreateObject("Scripting.Dictionary")


kensakudata("TenpoCd") = "111111"
kensakudata("ShainCd") = "234567"

Response.Cookies("Knave")("ASP") = "222222"
Response.Cookies("Knave")("PERL") = "09876"


'Response.Write(Request.Cookies("Knave"))
'Response.Write(Request.Cookies("cssenisak2"))

dim cookiedata

cookiedata = Request.Cookies("cssenisak2")

dim result 
Set result = CreateObject("Scripting.Dictionary")

dim allcookies
dim cookies
dim cookie

allcookies = Request.Cookies("cssenisak2")
if allcookies <> "" then
    cookies = split(allcookies,"|")
    For a = 0 To UBound(cookies) Step 1
        cookie = split(cookies(a),"=")

        'クッキーの名前をキーとして 配列に追加する
        result(cookie(0)) = cookie(1)
    next
end if

call asMake_Meisai()

' Call ckGetCookie(1,2)
' call ckSetCookie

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


        ckSetCookie();                  
//        alert(cookie['CkTenpoCd']);
//   	    frmKakunin.hidbackurl.value = xUrl;

//	    document.getElementById("lblkakuTenpoCd").innerHTML = cookie['CkTenpoCd'];
//	    frmKakunin.hidkakuTenpoCd.value = cookie['CkTenpoCd'];;

//	    document.getElementById("lblkakuTime").innerHTML = cookie['CkShainCd'];
//	    frmKakunin.hidkakuTime.value = cookie['ShainCd'];


//        ckSetCookie();                  


}


  //-->
  </SCRIPT>


<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</HEAD>
<BODY onload="jsGetCookie();">
<form action="meisai.asp" method="post" name="frmKakunin" target="_self" onsubmit="javascript:asjSetCookie();">
<P>画面遷移テスト(画面Ａ)</P>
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
		<input type="hidden" name="backflg" value="<%= request("backflg") %>">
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
