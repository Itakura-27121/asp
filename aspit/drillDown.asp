<!-- Revision 11.06.06 javascript-->
<%
'************************************************************************
'*  モジュール名　: JavaScript文記述
'*  版数　　　　　: 11.06.06
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/06 Ver 11.06.06 新規作成  by T.Yamamura
'************************************************************************
%>
<% 
sub csSetCookieDdown()
'************************************************************************
'*  関数名　　: sub csSetCookieDdown(arrkensaku,backflg,count)
'*  版数　　　: 11.06.06
'*  機能概要　: 現在の画面の値を遷移先画面のcookieに保存する
'*  引数　　　: arrkensaku : 画面で設定えれた検索条件(連想配列)
'*              backflg    : 戻り遷移判定用フラグ
'*              count      : cookie特定用カウント
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　　　: 2011/06/06 Ver 11.06.06 新規作成  by T.Yamamura
'************************************************************************
%>
 <SCRIPT language="JavaScript">
  <!--
  function csSetCookieDdown(arrkensaku,backflg,count) {
      //遷移先用のcookie情報を配列に変換
      var result = new Array();

      var allcookies = csGetCookie('cssenisaki');
      if( allcookies != '' ) {
          var cookies = allcookies.split( '|' );

          for( var i = 0; i < cookies.length; i++ ) {
              var cookie = cookies[ i ].split( '=' );

              // クッキーの名前をキーとして 配列に追加する
              result[ cookie[ 0 ] ] = decodeURIComponent( cookie[ 1 ] );
          }
      }      
            
      //設定された検索条件のみを遷移先用配列に更新  
      for(key in arrkensaku){
          //遷移先用配列にキーが存在する場合更新、無い場合は追加
          result[key] = arrkensaku[key];
      }
	  var strsenisakidata = "";
      for(key in result){
		strsenisakidata += key + "=" + result[key] + "|";
	  }

      csSetCookie_Path('cssenisaki',strsenisakidata);

      //連想配列を文字列に変換しcookieに再設定
	  var strkensakudata = "";
      for(key in result){
		strkensakudata += key + "=" + result[key] + "|";
	  }
	  var kensaku = 'kensaku' + count
      csSetCookie_Path(kensaku,strkensakudata);
      //alert(csGetCookie('kensaku')); //クッキー値確認用
      
  }
function csSetCookie_Path(key,val){
        tmp = key+"="+escape(val)+ ";path=/;";
        tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
        document.cookie=tmp;
        if (document.cookie.length > 5000) {
			//alert('発生');
			document.cookie="cssenisaki=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku0=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku1=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku2=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku3=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
		}
}
  //-->
  </SCRIPT>

<%
end sub 
%>


<% 
sub csSetFixKeyCookieDdown()
'************************************************************************
'*  関数名　　: sub csSetCookieDdown(arrkensaku,backflg,count)
'*  版数　　　: 11.06.06
'*  機能概要　: 現在の画面の値を遷移先画面のcookieに保存する
'*  引数　　　: arrkensaku : 画面で設定えれた検索条件(連想配列)
'*              backflg    : 戻り遷移判定用フラグ
'*              count      : cookie特定用カウント
'*  戻り値　　: 
'*  備考　　　:csSetCookieDdownのコピー（csGetSingleKeyCookieのところだけ異なる）
'*  更新履歴　　　: 2015/03/26 Ver 15.06.26 新規作成  by 八太
'************************************************************************
%>
 <SCRIPT language="JavaScript">
  <!--
  function csSetCookieDdown(arrkensaku,backflg,count) {
      //遷移先用のcookie情報を配列に変換
      var result = new Array();

      var allcookies = csGetDirectCookie('cssenisaki');
      if( allcookies != '' ) {
          var cookies = allcookies.split( '|' );

          for( var i = 0; i < cookies.length; i++ ) {
              var cookie = cookies[ i ].split( '=' );

              // クッキーの名前をキーとして 配列に追加する
              result[ cookie[ 0 ] ] = decodeURIComponent( cookie[ 1 ] );
          }
      }      
            
      //設定された検索条件のみを遷移先用配列に更新  
      for(key in arrkensaku){
          //遷移先用配列にキーが存在する場合更新、無い場合は追加
          result[key] = arrkensaku[key];
      }
	  var strsenisakidata = "";
      for(key in result){
		strsenisakidata += key + "=" + result[key] + "|";
	  }

      csSetCookie_Path('cssenisaki',strsenisakidata);

      //連想配列を文字列に変換しcookieに再設定
	  var strkensakudata = "";
      for(key in result){
		strkensakudata += key + "=" + result[key] + "|";
	  }
	  var kensaku = 'kensaku' + count
      csSetCookie_Path(kensaku,strkensakudata);
      //alert(csGetCookie('kensaku')); //クッキー値確認用
      
  }
function csSetCookie_Path(key,val){
        tmp = key+"="+escape(val)+ ";path=/;";
        tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
        document.cookie=tmp;
        if (document.cookie.length > 5000) {
			//alert('発生');
			document.cookie="cssenisaki=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku0=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku1=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku2=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
			//document.cookie="kensaku3=;path=/;expires=Fri, 31-Dec-1999 23:59:59;";
		}
}
  //-->
  </SCRIPT>

<%
end sub 
%>

<% 
Function cfGetCookieDdown(backflg,ByRef cookiecount, ByVal senicount,ByRef result)
'************************************************************************
'*  関数名　　: function ckGetCookie(backflg,cookiecount,senicount,result)
'*  版数　　　: 11.06.06
'*  機能概要　: cookieから検索条件(文字列)を取得し、連想配列にして返す
'*  引数　　　: backflg     : 戻り遷移判定用フラグ
'*              cookiecount : cookie特定用カウント
'*              senicount   : 画面遷移数特定用カウント
'*  戻り値　　: result      : 取得したcookieより、検索条件の連想配列
'*  備考　　　:
'*  更新履歴　　　: 2011/06/06 Ver 11.06.06 新規作成  by T.Yamamura
'************************************************************************
    dim allcookies
    dim cookies
    dim cookie
    dim a
    dim i
    dim resultSenimae
    dim Cnt
    dim objDic
    Dim xCookieCount
    Dim xSeniCount

    xCookieCount = cookiecount
    xSeniCount = senicount

    Set result = CreateObject("Scripting.Dictionary")
    Set resultSenimae = CreateObject("Scripting.Dictionary")
    Set objDic = CreateObject("Scripting.Dictionary")
            
    if Cstr(backflg) = "1" then
        allcookies = Request("kensaku" & xCookieCount)
        'Response.Write allcookies '配列内容表示用
        if allcookies <> "" then
            cookies = split(allcookies,"|")
            For a = 0 To UBound(cookies) - 1 Step 1
                cookie = split(cookies(a),"=")

                'クッキーの名前をキーとして 配列に追加する
                result(cookie(0)) = cookie(1)
           next
        end if
        '遷移前画面のキーチェック
        Cnt = 0
        Do While Cnt < xSeniCount
            if xCookieCount = 0 then
                xCookieCount = 4
            else
                xCookieCount =  xCookieCount - 1                       
            end if
            allcookies = Request("kensaku" & xCookieCount)
            if allcookies <> "" then
                cookies = split(allcookies,"|")
                For a = 0 To UBound(cookies)-1 Step 1
                    cookie = split(cookies(a),"=")
                    If objDic.Exists(result(resultSenimae(cookie(0)))) Then
                        '現在の画面にキーが存在する場合は処理なし
                        'WScript.Echo "『" & strChkKey & "』は存在します。"
                    Else
                        'クッキーの名前をキーとして 配列に追加し、値を設定
                        result(resultSenimae(cookie(0))) = resultSenimae(1)
                    End If
                next
            end if
            Cnt = Cnt + 1
        Loop
    else
        allcookies = Request("kensaku" & xCookieCount)
        'Response.Write allcookies '配列内容表示用
        if allcookies <> "" then
           cookies = split(allcookies,"|")
            For a = 0 To UBound(cookies)-1 Step 1
                cookie = split(cookies(a),"=")
                'クッキーの名前をキーとして 配列に追加し、値を設定
                result(cookie(0)) = cookie(1)
            next
        end if    
    end if
    
	Call cfMoveCountAfter(backflg,cookiecount)
    
end Function 
%>

<% 
Function cfMoveCount(ByRef cookiecount, ByRef senicount)
'************************************************************************
'*  関数名　　: function cfMoveCount(backflg,cookiecount,senicount,result)
'*  版数　　　: 11.06.06
'*  機能概要　: クッキー取得前の画面遷移のカウントを設定する
'*  引数　　　: backflg     : 戻り遷移判定用フラグ
'*              cookiecount : cookie特定用カウント
'*              senicount   : 画面遷移数特定用カウント
'*  戻り値　　: result      : 取得したcookieより、検索条件の連想配列
'*  備考　　　:
'*  更新履歴　　　: 2011/06/06 Ver 11.06.06 新規作成  by T.Yamamura
'************************************************************************
  Dim xBackFlg
  Dim xKensakuOn

	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if

	'検索実行フラグ取得
	if request("hidKensakuOn")	 <> "" then
	    xKensakuOn = request("hidKensakuOn")	
	else
	    xKensakuOn = 0
	end if
		
	if Cstr(xBackFlg) = "1" then
	    '戻り遷移時はカウント-1
	    senicount = cint(request("hidDispCount")) - 1
	    if request("hidCookieCount") = 0 then
	        'Cookie最大編数値は4のため、0→4に進む	        
			cookiecount = 4
		else
			cookiecount = cint(request("hidCookieCount")) -1
		end if
	else 
	    if request("hidDispCount") <> "" and xKensakuOn = 1 then
			cookiecount = request("hidCookieCount")
			senicount = request("hidDispCount")
		else
			if request("hidDispCount") <> "" then
				if request("hidDispCount") < 4 then
					'戻り遷移は最大5回までのため、最大値4まで設定
					senicount = cint(request("hidDispCount")) + 1
				else 
					senicount = request("hidDispCount")
				end if
				cookiecount = request("hidCookieCount")
			else
				senicount = 0
				cookiecount = 0
			end if
		end if
	end if
end Function 
%>
<% 
Function cfMoveCountAfter(backflg,ByRef cookiecount)
'************************************************************************
'*  関数名　　: function cfMoveCount(backflg,cookiecount,senicount,result)
'*  版数　　　: 11.06.06
'*  機能概要　: クッキー取得前の画面遷移のカウントを設定する
'*  引数　　　: backflg     : 戻り遷移判定用フラグ
'*              cookiecount : cookie特定用カウント
'*              senicount   : 画面遷移数特定用カウント
'*  戻り値　　: result      : 取得したcookieより、検索条件の連想配列
'*  備考　　　:
'*  更新履歴　　　: 2011/06/06 Ver 11.06.06 新規作成  by T.Yamamura
'************************************************************************
   	If Cstr(backflg) <> "1" Then
		If request("hidDispCount") <> "" And Cstr(request("hidKensakuOn")) <> "1"  Then
			'通常画面遷移時は前の画面の値をGETした後に、カウントアップ
			If Cstr(request("hidCookieCount")) = "4" Then
				'Cookie最大編数値は4のため、4→0に進む	        
				cookiecount = 0
			Else
				cookiecount = Cint(cookiecount) + 1
			End if
		End If
	Else
		cookiecount = cookiecount
    End If
    
End Function
%>
<% 
sub csDelCookieDdown()
'************************************************************************
'*  関数名　　: sub csSetCookieDdown()
'*  版数　　　: 11.08.22
'*  機能概要　: 保存した画面遷移用cookieを削除する
'*  引数　　　: なし
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.8.22 新規作成  by T.Yamamura
'************************************************************************
%>
 <SCRIPT language="JavaScript">
  <!--
    function csDelCookieDdown(){
		cName = "cssenisaki=;path=/;";        // 削除するクッキー名
		dTime = new Date();
		dTime.setYear(dTime.getYear() - 1); //有効期限をマイナス１年に設定
		document.cookie = cName + ";expires=" + dTime.toGMTString();

          for( var i = 0; i < 5; i++ ) {
		cName = "kensaku" + i + "=;path=/;";        // 削除するクッキー名
		dTime = new Date();
		dTime.setYear(dTime.getYear() - 1); //有効期限をマイナス１年に設定
		document.cookie = cName + ";expires=" + dTime.toGMTString();
          }
    }
  //-->
  </SCRIPT>
<%
end sub 
%>