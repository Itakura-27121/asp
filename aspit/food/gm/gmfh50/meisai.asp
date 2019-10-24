 <%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化

// 登録データチェック
function afChkTouroku()
{
    var agIdx;

	// -------------- 【物流センターコード】 ----------------
	// 必須チェック
	if (document.frmKakunin.buturyuCd.value.length == 0){
		alert("物流センターコードを入力してください");
		document.frmKakunin.buturyuCd.focus();
		return false;
	}
	
	// 全角・半角チェック(全角から半角へ変更)
	<% csToHankaku "document.frmKakunin.buturyuCd" %>

	// 数値チェック
	<% csIsNumeric "document.frmKakunin.buturyuCd" %>

	// 桁数チェック
	<% csChkLength "document.frmKakunin.buturyuCd","4" %>

	// -------------- 【物流センター名称】 ----------------
	// 必須チェック
	if (document.frmKakunin.buturyuNm.value.length == 0){
		alert("物流センター名称を入力してください");
		document.frmKakunin.buturyuNm.focus();
		return false;
	}
	// SQLチェック
	<% csChkSQL "document.frmKakunin.buturyuNm" %>

	// 桁数チェック
	<% csChkLength "document.frmKakunin.buturyuNm","50" %>

	// -------------- 【リードタイム】 ----------------
   for(agIdx=0; agIdx < document.frmKakunin.hidIdx.value; agIdx++) {
       // データが2件以上であれば
       if(document.frmKakunin.hidIdx.value > 1) {
	       // 全角・半角チェック(全角から半角へ変更)
	       <% csToHankaku "document.frmKakunin.leadTm[agIdx]" %>

	       // 数値チェック
	       <% csIsNumeric "document.frmKakunin.leadTm[agIdx]" %>

	       // 桁数チェック
	       <% csChkLength "document.frmKakunin.leadTm[agIdx]","2" %>
       // データが1件の時は、[index] を使わない
       }else{
	       // 全角・半角チェック(全角から半角へ変更)
	       <% csToHankaku "document.frmKakunin.leadTm" %>

	       // 数値チェック
	       <% csIsNumeric "document.frmKakunin.leadTm" %>

	       // 桁数チェック
	       <% csChkLength "document.frmKakunin.leadTm","2" %>
       }
    }

	return true;
}

// 更新(削除)データチェック
function afChkKoushin()
{
    var agIdx;

	// -------------- 【物流センター名称】 ----------------
	// 必須チェック
	if (document.frmKakunin.buturyuNm.value.length == 0){
		alert("物流センター名称を入力してください");
		document.frmKakunin.buturyuNm.focus();
		return false;
	}
	// SQLチェック
	<% csChkSQL "document.frmKakunin.buturyuNm" %>

	// 桁数チェック
	<% csChkLength "document.frmKakunin.buturyuNm","50" %>

	// -------------- 【リードタイム】 ----------------
    for(agIdx=0; agIdx < document.frmKakunin.hidIdx.value; agIdx++) {
        // データが2件以上であれば
        if(document.frmKakunin.hidIdx.value > 1) {
            // 全角・半角チェック(全角から半角へ変更)
	        <% csToHankaku "document.frmKakunin.leadTm[agIdx]" %>

	        // 数値チェック
	        <% csIsNumeric "document.frmKakunin.leadTm[agIdx]" %>

	        // 桁数チェック
	        <% csChkLength "document.frmKakunin.leadTm[agIdx]","2" %>
        // データが1件の時は、[index] を使わない
        }else{
            // 全角・半角チェック(全角から半角へ変更)
	        <% csToHankaku "document.frmKakunin.leadTm" %>

	        // 数値チェック
	        <% csIsNumeric "document.frmKakunin.leadTm" %>

	        // 桁数チェック
	        <% csChkLength "document.frmKakunin.leadTm","2" %>       
        }
    }

	return true;
}
//-->




</SCRIPT>
</head>

<%

	Dim aglngButuryuCd							'物流センターコード
	Dim agstrButuryuNm							'物流センター名称
								                
	Dim agstrSettei 
    Dim agstrSettei2

	Dim agCount
	Dim agCount2
	 
    Dim aglngNum   
    Dim agstrSetteiAll    
    Dim agstrEigyoCd                            '営業所コード    
    Dim agstrEigyoNm                            '営業所名称
    Dim agstrLeadTm                             'リードタイム    
    Dim agstrDisable                            'Disable    

  	Dim agArySetteiCd                           '配列（設定）
  	Dim agArySetteiCd2                          '配列（設定2）

   	Dim agArySetteiAllCd                        '配列（設定ALL）
   	Dim agAryEigyoCd                            '配列（営業所コード）
   	Dim agAryEigyoNm                            '配列（営業所名称）
   	Dim agAryLeadTm                             '配列（リードタイム）
   	Dim agAryDisable                            '配列（Disable）

   	Dim agButtonNm                              '確認画面から戻る時のボタン名

	Dim apstrKigyoTbl()			'物流センター格納配列
	Dim aplngKigyoCnt			'仕入先データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
	Dim aplngShiireCd			'ASPITメーカーCD
	Dim aplngUserCd				'ユーザID


    '--------------------------------------------------------------
	'ﾌｨｰﾙﾄﾞ設定
    aglngButuryuCd = Request("hidButuryuCd")	 '物流センターコード
    agstrButuryuNm = Request("hidButuryuNm")	 '物流センター名称

	agstrEigyoCd = Request("hidEigyoCd")         '営業所コード
	agstrEigyoNm = Request("hidEigyoNm")         '営業所名
	agstrLeadTm = Request("hidLeadTm")           'リードタイム
	agstrSettei = Request("hidSettei")           '設定
    agstrSettei2 = Request("hidSettei2")         '設定2

    agCount = Request("hidInNum")				 '設定されたカウント
 
	aplngUserCd = Session("LogonID")			 'ユーザID
    aglngNum = Request("hidNum")				 '営業所選択配列の要素数
	agstrSetteiAll = Request("hidSetteiAll")     '設定

    agstrDisable = Request("hidDisable")          'Disable 

   	'文字列から一次元配列を作成し、返す
 	agArySetteiCd = Split(agstrSettei, ",")         '配列（チェック） 
    agCount = UBound(agArySetteiCd)                 '設定にチェック済のカウンタ

 	agArySetteiCd2 = Split(agstrSettei2, ",")       '配列2（チェック） 
    agCount2 = UBound(agArySetteiCd2)               '設定2にチェック済のカウンタ

	agArySetteiAllCd = Split(agstrSetteiAll, ",")   '配列（設定ALL）
	agAryEigyoCd = Split(agstrEigyoCd, ",")         '配列（営業所コード）
	agAryEigyoNm = Split(agstrEigyoNm, ",")         '配列（営業所名称）
	
    If agstrLeadTm = "" Then
	    agAryLeadTm = Split("0", ",")       '配列（リードタイム）    
        Else
	    agAryLeadTm = Split(agstrLeadTm, ",")       '配列（リードタイム）    
    End If
	
	
    agAryDisable = Split(agstrDisable, ",")         '配列（Disable）

    agButtonNm = Request("hidButtonNm")
	
	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()                        'メイン
			'DB切断
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()

    Dim apstrPhase
 	apstrPhase = Request("hidPhase")			 'フェイズ設定

	'セッションチェック
	if not cfSessionChk then exit sub
	
	select Case apstrPhase
	Case 0
	    '明細表示
		call asGetMeisai
	Case 1
	'更新(削除) キャンセル表示	
		call asKoushinCanHTML
	Case 2
	'登録
		call asShinkiHTML
	Case 3
	'登録 キャンセル表示
		call asShinkiCanHTML	
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub

%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************
Dim agIdx


	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xStr = " select M_仕入先営業所.営業所CD,M_仕入先営業所.営業所名称,M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD,M_物流ｾﾝﾀｰ営業所関連.ﾘｰﾄﾞﾀｲﾑ"
	xStr = xStr & "  from  M_仕入先営業所"
	xStr = xStr & "  LEFT JOIN M_物流ｾﾝﾀｰ営業所関連"
	xStr = xStr & "    ON M_仕入先営業所.仕入先CD = M_物流ｾﾝﾀｰ営業所関連.仕入先CD"
	xStr = xStr & "   AND M_仕入先営業所.営業所CD = M_物流ｾﾝﾀｰ営業所関連.営業所CD"
	xStr = xStr & "  LEFT JOIN M_物流ｾﾝﾀｰ"
	xStr = xStr & "    ON M_物流ｾﾝﾀｰ営業所関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD"
	xStr = xStr & "   AND M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	xStr = xStr & "  where M_仕入先営業所.仕入先CD = " & Session("Wk_ComCd") & ""
	xStr = xStr & "  order by M_仕入先営業所.営業所CD"

	'データ取得
	'SQL文、検索結果レコード数、格納配列、データベース接続解除
    apstrResult = cfMkArraySearchData(xStr,aplngKigyoCnt,apstrKigyoTbl,false)

	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(5)
        exit Sub
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfh50")		
		call asDispHtml(99)
	case else
	end select

%>
<body>

	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
				
		<table border="0" align="center" width="60%">
			<tr>
			  <td nowrap align="center">
				  <input type="button" value="登録" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				  onclick="frmKakunin.hidPhase.value=8;
				   if (afChkTouroku()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1">

			  </td>
			  <td nowrap align="center">
				  <input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1">
			  </td>
			</tr>
		</table>

		<br>

		<table border="1" align="center" width="60%">
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
                <font color="white">物流センターコード</font>
              </td>

			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			    <INPUT type="textbox" size="10" maxlength="4" style='text-align:right' name="buturyuCd" value=<% = aglngButuryuCd %>>
                <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			  </td>				
			</tr>
			
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
			    <font color="white">物流センター名称</font>
			  </td>
			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
				<INPUT type="textbox" size="60" name="buturyuNm" value=<% = agstrButuryuNm %>>		
                <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			  </td>			
			</tr>
			
		</table>

		<table border="0" align="center" width="60%">
 		    <tr>
              <td nowrap align="left">
                ■営業所選択
              </td>
		    </tr>
		</table>

		<table border="1" align="center" width="60%">
			<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			  <td nowrap width="10%" align="center"><font color="white">設定</font>
			  </td>
			  <td nowrap width="15%" align="center">
			    <font color="white">コード</font>
			  </td>
			  <td nowrap width="61%" align="center">
			    <font color="white">営業所名</font>
			  </td>
			  <td nowrap width="14%" align="center">
			    <font color="white">ﾘｰﾄﾞﾀｲﾑ</font>
			  </td>
			</tr>
<%
	for agIdx=0 to ubound(apstrKigyoTbl,2)
%>

		    <tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			  <td nowrap width="10%" align="center">
                  <%'物流センターCDのTBL に 値が入ってれば %>
		          <%If Not( IsNull(apstrKigyoTbl(2,agIdx)) ) Then%>
                      <%'物流センターCDのTBL と 選択物流センターCD が等しければ %>
                      <%If CStr(apstrKigyoTbl(2,agIdx)) = CStr(aglngButuryuCd) Then%>
				          <INPUT type="checkbox" name="chkSettei"value=<% = agIdx %> checked>
				          <!-- <input type="hidden"   name="chkSettei"> -->
                          <%'物流センターCDのTBL と 選択物流センターCD が異なれば %>
			          <%ElseIf CStr(apstrKigyoTbl(2,agIdx)) <> CStr(aglngButuryuCd) Then %>
				          <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %> disabled>
				          <!-- <input type="hidden"   name="chkSettei"> -->
			          <%Else %>
                      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %>>
			          <!-- <input type="hidden"   name="chkSettei"> -->
				      <%End If%>

                  <%'物流センターCDのTBL が NULLだったら %>
			      <%Else %>
                      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %>>
			      <%End If%>			      
				      <INPUT type="hidden" name="hidSettei" value="0">
			  </td>
			  <td nowrap width="15%" align="right"><% = apstrKigyoTbl(0,agIdx) %>
			      <input type="hidden" name="hidEigyoCd" value="<% = apstrKigyoTbl(0,agIdx)  %>"> 
			  </td>
			  <td nowrap width="61%" name="eigyoNm" align="left"><% = apstrKigyoTbl(1,agIdx) %>
			      <input type="hidden" name="hidEigyoNm" value="<% = apstrKigyoTbl(1,agIdx)  %>"> 
			  </td>
			  <td nowrap width="14%">
                  <%'物流センターCDのTBL に 値が入ってれば %>
			      <%If Not( IsNull(apstrKigyoTbl(2,agIdx)) ) Then%>
                      <%'物流センターCDのTBL と 選択物流センターCD が異なれば %>
                      <%If CStr(apstrKigyoTbl(2,agIdx)) <> CStr(aglngButuryuCd) Then%>
			              <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="" value="<% = apstrKigyoTbl(3,agIdx) %>" disabled>
			              <input type="hidden" name="leadTm">
			              <input type="hidden" name="hidDisable" value="1">
			          <%Else %>
		              <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="leadTm" value=<% = apstrKigyoTbl(3,agIdx) %>>
			              <input type="hidden" name="hidDisable" value="0">
				      <%End If%>
                  <%'物流センターCDのTBL が NULLだったら %>
		          <%Else %>
		              <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="leadTm" value=<% = apstrKigyoTbl(3,agIdx) %>>
			              <input type="hidden" name="hidDisable" value="0">
			      <%End If%>
				日
			  </td>
		    </tr>
<%
	next
%>  
	      <input type="hidden" name="hidIdx" value="<% = agIdx  %>"> 
		</table>
		
	</form>
</body>
</html>

<%
End sub
%>


<%
Sub asShinkiCanHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiCanHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録キャンセルのHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/09 Ver 001 版数を001とする  by 木下
'************************************************************************
Dim agIdx

%>
<body>

	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
				
		<table border="0" align="center" width="60%">
			<tr>
			  <td nowrap align="center">
				  <input type="button" value="登録" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				  onclick="frmKakunin.hidPhase.value=8;
				   if (afChkTouroku()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1">

			  </td>
			  <td nowrap align="center">
				  <input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1">
			  </td>
			</tr>
		</table>

		<br>

		<table border="1" align="center" width="60%">
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
                <font color="white">物流センターコード</font>
              </td>

			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			    <INPUT type="textbox" size="10" maxlength="4" style='text-align:right' name="buturyuCd" value=<% = aglngButuryuCd %>>
                <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			  </td>				
			</tr>
			
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
			    <font color="white">物流センター名称</font>
			  </td>
			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
				<INPUT type="textbox" size="60" name="buturyuNm" value=<% = agstrButuryuNm %>>		
                <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			  </td>			
			</tr>
			
		</table>

		<table border="0" align="center" width="60%">
 		    <tr>
              <td nowrap align="left">
                ■営業所選択
              </td>
		    </tr>
		</table>

		<table border="1" align="center" width="60%">
			<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			  <td nowrap width="10%" align="center"><font color="white">設定</font>
			  </td>
			  <td nowrap width="15%" align="center">
			    <font color="white">コード</font>
			  </td>
			  <td nowrap width="61%" align="center">
			    <font color="white">営業所名</font>
			  </td>
			  <td nowrap width="14%" align="center">
			    <font color="white">ﾘｰﾄﾞﾀｲﾑ</font>
			  </td>
			</tr>
<%

	for agIdx=0 to aglngNum
  
%>
		    <tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			  <td nowrap width="10%" align="center">
                  <!-- Disable制御が 有効 だったら、設定 を Disable -->
			      <%If agAryDisable(agIdx) = 1 Then%>
			          <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %> disabled>
 			      <%ElseIf Instr( "," & Replace(agstrSettei, " ", "") & ",", "," & agIdx & ",") = 0 Then%>
				      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %>>	
				  <%Else%>
				      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %> checked>	
				  <%End If%>			        
				  <input type="hidden" name="hidSettei" value=<% = agIdx %>>
			  </td>
			  <td nowrap width="15%" align="right"><% = agAryEigyoCd(agIdx) %>
			      <input type="hidden" name="hidEigyoCd" value="<% = agAryEigyoCd(agIdx)  %>"> 
			  </td>
			  <td nowrap width="61%" name="eigyoNm" align="left"><% = agAryEigyoNm(agIdx) %>
			      <input type="hidden" name="hidEigyoNm" value="<% = agAryEigyoNm(agIdx)  %>"> 
			  </td>
			  <td nowrap width="14%">          
                  <!-- Disable制御が 有効 だったら、ﾘｰﾄﾞﾀｲﾑ を Disable -->
			      <%If agAryDisable(agIdx) = 1 Then%>
                      <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="" value="<% = agAryLeadTm(agIdx) %>" disabled>
		              <input type="hidden" name="hidDisable" value="1">
                      <input type="hidden" name="leadTm">
				  <%Else%>
				  	  <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="leadTm" value=<% = agAryLeadTm(agIdx) %>>
		              <input type="hidden" name="hidDisable" value="0">
				  <%End If%>			        
				日
			      <input type="hidden" name="hidLeadTm" value="<% = agAryLeadTm(agIdx)  %>"> 
			  </td>
		    </tr>
<%
	next
%> 
			<input type="hidden" name="hidIdx" value="<% = agIdx  %>"> 
		</table>

	</form>
</body>
</html>

<%
End sub
%>



<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: Sub asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************
	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xStr = " select M_仕入先営業所.営業所CD,M_仕入先営業所.営業所名称,M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD,M_物流ｾﾝﾀｰ営業所関連.ﾘｰﾄﾞﾀｲﾑ"
	xStr = xStr & "  from  M_仕入先営業所"
	xStr = xStr & "  LEFT JOIN M_物流ｾﾝﾀｰ営業所関連"
	xStr = xStr & "    ON M_仕入先営業所.仕入先CD = M_物流ｾﾝﾀｰ営業所関連.仕入先CD"
	xStr = xStr & "   AND M_仕入先営業所.営業所CD = M_物流ｾﾝﾀｰ営業所関連.営業所CD"
	xStr = xStr & "  LEFT JOIN M_物流ｾﾝﾀｰ"
	xStr = xStr & "    ON M_物流ｾﾝﾀｰ営業所関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD"
	xStr = xStr & "   AND M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	xStr = xStr & "  where M_仕入先営業所.仕入先CD = " & Session("Wk_ComCd") & ""
	xStr = xStr & "  order by M_仕入先営業所.営業所CD"

	'データ取得
    'SQL文、検索結果レコード数、格納配列、データベース接続解除
	apstrResult = cfMkArraySearchData(xStr,aplngKigyoCnt,apstrKigyoTbl,false)

	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfh50")		
		call asDispHtml(99)
	case else
		'仕入先表示
		call asMeisaiMakeHTML()
	end select
End sub
%>

<%
Sub asMeisaiMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************
Dim btnNext
Dim btnBack
Dim agIdx

	'SQL文作成
	xStr ="select 物流ｾﾝﾀｰCD,物流ｾﾝﾀｰ名称 from M_物流ｾﾝﾀｰ" 
	xStr = xStr & " where 物流ｾﾝﾀｰCD = " & aglngButuryuCd
	xStr = xStr & " and 仕入先CD = " & Session("Wk_ComCd")
    objRS.Open xStr,objConn

	if objRS.EOF then
	    'データがすでに削除されている時の処理
		call asDispHtml(4)
	else
		agstrButuryuNm = objRS("物流センター名称")	'物流センター名称
	end if

%>	
<body>

	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">
		<input type="hidden" name="hidPhase">

	
		<table border="0" align="center" width="60%">
			<tr>
			  <td nowrap align="center">
				  <input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				  onclick="frmKakunin.hidPhase.value=9;
				   if (afChkKoushin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1">
			  </td>
			  <td nowrap align="center">
				  <input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1">
			  </td>
			  <td nowrap align="center">
				  <input type="button" value="削除" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				  onclick="frmKakunin.hidPhase.value=7;
				   if (afChkKoushin()){frmKakunin.hidPhase.value=7;frmKakunin.submit();}" id="button1" name="button1">
			  </td>
			</tr>
		</table>

		<br>

		<table border="1" align="center" width="60%">
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
                <font color="white">物流センターコード</font>
              </td>

			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>><% = aglngButuryuCd %>
				<input type="hidden" name="hidButuryuCd" value="<% = aglngButuryuCd %>"> 		  
			  </td>				
			</tr>
			
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
			    <font color="white">物流センター名称</font>
			  </td>
			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
				<INPUT type="textbox" size="60" name="buturyuNm" value=<% = agstrButuryuNm %>>		
                <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
				  <input type="hidden" name="hidButuryuNm" value="<% = agstrButuryuNm %>"> 
			  </td>			
			</tr>
			
		</table>

		<table border="0" align="center" width="60%">
 		    <tr>
              <td nowrap align="left">
                ■営業所選択
              </td>
		    </tr>
		</table>

		<table border="1" align="center" width="60%">
			<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			  <td nowrap width="10%" align="center"><font color="white">設定</font>
			  </td>
			  <td nowrap width="15%" align="center">
			    <font color="white">コード</font>
			  </td>
			  <td nowrap width="61%" align="center">
			    <font color="white">営業所名</font>
			  </td>
			  <td nowrap width="14%" align="center">
			    <font color="white">ﾘｰﾄﾞﾀｲﾑ</font>
			  </td>
			</tr>
<%
	for agIdx=0 to ubound(apstrKigyoTbl,2)
%>
		    <tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			  <td nowrap width="10%" align="center">
                  <%'物流センターCDのTBL に 値が入ってれば %>
		          <%If Not( IsNull(apstrKigyoTbl(2,agIdx)) ) Then%>
                      <%'物流センターCDのTBL と 選択物流センターCD が等しければ %>
                      <%If CStr(apstrKigyoTbl(2,agIdx)) = CStr(aglngButuryuCd) Then%>
				          <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %> checked>
				          <input type="hidden" name="hidChkSettei" value=<% = agIdx %>>
                          <%'物流センターCDのTBL と 選択物流センターCD が異なれば %>
			          <%ElseIf CStr(apstrKigyoTbl(2,agIdx)) <> CStr(aglngButuryuCd) Then %>
				          <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %> disabled>
			          <%Else %>
                          <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %>>
			              <input type="hidden" name="hidChkSettei" value=<% = agIdx %>>
				      <%End If%>
                  <%'物流センターCDのTBL が NULLだったら %>
			      <%Else %>
                      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %>>
			      <%End If%>			      
				      <INPUT type="hidden" name="hidSettei" value="0">
			  </td>
			  <td nowrap width="15%" align="right"><% = apstrKigyoTbl(0,agIdx) %>
			      <input type="hidden" name="hidEigyoCd" value="<% = apstrKigyoTbl(0,agIdx)  %>"> 
			  </td>
			  <td nowrap width="61%" name="eigyoNm" align="left"><% = apstrKigyoTbl(1,agIdx) %>
			      <input type="hidden" name="hidEigyoNm" value="<% = apstrKigyoTbl(1,agIdx)  %>"> 
			  </td>
			  <td nowrap width="14%">
                  <%'物流センターCDのTBL に 値が入ってれば %>
			      <%If Not( IsNull(apstrKigyoTbl(2,agIdx)) ) Then%>
                      <%'物流センターCDのTBL と 選択物流センターCD が異なれば %>
                      <%If CStr(apstrKigyoTbl(2,agIdx)) <> CStr(aglngButuryuCd) Then%>
			              <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="" value="<% = apstrKigyoTbl(3,agIdx) %>" disabled>
                          <input type="hidden" name="hidDisable" value="1">
			              <input type="hidden" name="leadTm">
			          <%Else %>
		                  <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="leadTm" value=<% = apstrKigyoTbl(3,agIdx) %>>
                          <input type="hidden" name="hidDisable" value="0">
				      <%End If%>
                  <%'物流センターCDのTBL が NULLだったら %>
		          <%Else %>
		              <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="leadTm" value=<% = apstrKigyoTbl(3,agIdx) %>>
                      <input type="hidden" name="hidDisable" value="0">
			      <%End If%>
				日
			  </td>
		    </tr>
<%
	next
%> 
			      <input type="hidden" name="hidIdx" value="<% = agIdx  %>"> 
		</table>
		
	</form>
</body>
	</html>
<%
End sub
%>


<%
Sub asKoushinCanHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinCanHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新から戻った時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/12 Ver 001 版数を001とする  by 木下
'************************************************************************
Dim btnNext
Dim btnBack
Dim agIdx

%>	
<body>

	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
	
		<table border="0" align="center" width="60%">
			<tr>
			  <td nowrap align="center">
				  <input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				  onclick="frmKakunin.hidPhase.value=9;
				   if (afChkKoushin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1">
			  </td>
			  <td nowrap align="center">
				  <input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1">
			  </td>
			  <td nowrap align="center">
				  <input type="button" value="削除" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				  onclick="frmKakunin.hidPhase.value=7;
				   if (afChkKoushin()){frmKakunin.hidPhase.value=7;frmKakunin.submit();}" id="button1" name="button1">
			  </td>
			</tr>
		</table>

		<br>

		<table border="1" align="center" width="60%">
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
                <font color="white">物流センターコード</font>
              </td>

			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			    <% = aglngButuryuCd %>
			    <input type="hidden" name="hidButuryuCd" value=<% = aglngButuryuCd %>>
			  </td>				
			</tr>
			
			<tr>
			  <td nowrap width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
			    <font color="white">物流センター名称</font>
			  </td>
			  <td nowrap width="65%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
				<INPUT type="textbox" size="60" name="buturyuNm" value=<% = agstrButuryuNm %>>		
			    <input type="hidden" name="hidButuryuNm" value=<% = agstrButuryuNm %>>
                <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			  </td>			
			</tr>
			
		</table>

		<table border="0" align="center" width="60%">
 		    <tr>
              <td nowrap align="left">
                ■営業所選択
              </td>
		    </tr>
		</table>

		<table border="1" align="center" width="60%">
			<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			  <td nowrap width="10%" align="center"><font color="white">設定</font>
			  </td>
			  <td nowrap width="15%" align="center">
			    <font color="white">コード</font>
			  </td>
			  <td nowrap width="61%" align="center">
			    <font color="white">営業所名</font>
			  </td>
			  <td nowrap width="14%" align="center">
			    <font color="white">ﾘｰﾄﾞﾀｲﾑ</font>
			  </td>
			</tr>
<%
	for agIdx=0 to aglngNum
	     
%>
		    <tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>

			  <td nowrap width="10%" align="center">			  
                  <!-- Disable制御が 有効 だったら、設定 を Disable -->
			      <%If agAryDisable(agIdx) = 1 Then%>
				      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %> disabled>				  
                  <!-- チェックボックスに設定したidxの値が、文字列agstrSetteiの何番目にあるか？ -->
                  <!-- 0の場合はチェックボックスにチェックされてない意味 -->
                  <!-- "," を入れてる理由は、(4,10,11)だった場合、1を検索した場合に10と11両方がhitする為 -->
			      <%ElseIf Instr( "," & Replace(agstrSettei, " ", "") & ",", "," & agIdx & ",") = 0 Then%>
				      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %>>	
    			  <%Else%>
				      <INPUT type="checkbox" name="chkSettei" value=<% = agIdx %> checked>	
 				  <%End If%>			        
				  <INPUT type="hidden" name="hidSettei" value=<% = agIdx %>>
			  </td>
			  
			  <td nowrap width="15%" align="right"><% = agAryEigyoCd(agIdx) %>
			      <input type="hidden" name="hidEigyoCd" value="<% = agAryEigyoCd(agIdx)  %>"> 
			  </td>
			  <td nowrap width="61%" name="eigyoNm" align="left"><% = agAryEigyoNm(agIdx) %>
			      <input type="hidden" name="hidEigyoNm" value="<% = agAryEigyoNm(agIdx)  %>"> 
			  </td>
			  <td nowrap width="14%">

            <!-- Disable制御が 有効 だったら、ﾘｰﾄﾞﾀｲﾑ を Disable -->
		    <%If agAryDisable(agIdx) = 1 Then%>
                <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="" value="<% = agAryLeadTm(agIdx) %>" disabled>
  		        <input type="hidden" name="leadTm"> 
                <input type="hidden" name="hidDisable" value="1">
 		    <%Else%>
                <INPUT type="textbox" size="7" maxlength="2" style='text-align:right' name="leadTm" value=<% = agAryLeadTm(agIdx) %>>
                <input type="hidden" name="hidDisable" value="0">
 		    <%End If%>			        
				日
			  </td>
		    </tr>
<%
	next
%> 

            <input type="hidden" name="hidChkSettei" value="<% = agstrSettei2 %>">
			<input type="hidden" name="hidIdx" value="<% = agIdx  %>"> 
		</table>
		
	</form>
</body>
	</html>
<%
End sub
%>


<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/05 Ver 001 版数を001とする  by 木下
'************************************************************************
	Dim apintValue
	
	'on Error Resume next

    'トランザクションの開始
    objConn.BeginTrans

	'●『M_物流ｾﾝﾀｰ』のデータ削除
	xStr ="DELETE from M_物流ｾﾝﾀｰ" 
	xStr = xStr & " where 仕入先CD = " & Session("Wk_ComCd") & " and 物流ｾﾝﾀｰCD = " & aglngButuryuCd
	
	'SQL実行に失敗？
	if cfExecSql(xStr) = false then
		call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
		objConn.RollbackTrans    'トランザクションのロールバック
		call asDispHtml(99)
		exit Sub
	else
		call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	'●『M_物流ｾﾝﾀｰ営業所関連』のデータ削除
	xStr ="DELETE from M_物流ｾﾝﾀｰ営業所関連" 
	xStr = xStr & " where 仕入先CD = " & Session("Wk_ComCd") & " and 物流ｾﾝﾀｰCD = " & aglngButuryuCd
	
	'SQL実行に失敗？
	if cfExecSql(xStr) = false then
		call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
		objConn.RollbackTrans    'トランザクションのロールバック
		call asDispHtml(99)
		exit Sub
	else
		call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	'●『M_物流ｾﾝﾀｰ営業所店舗関連』のデータ削除
	xStr ="DELETE from M_物流ｾﾝﾀｰ営業所店舗関連" 
	xStr = xStr & " where 仕入先CD = " & Session("Wk_ComCd") & " and 物流ｾﾝﾀｰCD = " & aglngButuryuCd
	
	'SQL実行に失敗？
	if cfExecSql(xStr) = false then
		call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
		objConn.RollbackTrans    'トランザクションのロールバック
		call asDispHtml(99)
		exit Sub
	else
		call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    'トランザクション の コミット
	objConn.CommitTrans
	
	call asDispHtml(3)

End sub
%>



<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/05 Ver 001 版数を001とする  by 木下
'************************************************************************
dim agIdx

    'トランザクションの開始
    objConn.BeginTrans
	
	'●『M_物流ｾﾝﾀｰ』にデータ登録
	xStr ="INSERT INTO M_物流ｾﾝﾀｰ (" & _
	      " 仕入先CD" & _
	      ",物流ｾﾝﾀｰCD" & _
	      ",物流ｾﾝﾀｰ名称" & _
	      ",ﾊﾞｯﾁ起動日時" & _
	      ",ﾊﾞｯﾁ終了日時" & _
	      ",ﾕｰｻﾞID" & _
	      ",更新日付" & _
		  ") VALUES (" & _
		  "" & Session("Wk_ComCd") & _
		  "," & aglngButuryuCd & _
		  ",'" & agstrButuryuNm & "'" & _
		  ",'" & NULL & "'" & _
		  ",'" & NULL & "'" & _
		  ",'" & Session("LogonID") & "'" & _
		  ",'" & cfSetdatetime() & "')"

		'SQL実行に失敗？
		if cfExecSql(xStr) = false then
			call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
			objConn.RollbackTrans    'トランザクションのロールバック
			call asDispHtml(99)
			exit Sub
		else
			call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

	'●『M_物流ｾﾝﾀｰ営業所関連』にデータ登録
	For agIdx=0 to agCount

        If agAryLeadTm(agArySetteiCd(agIdx)) = ""  Or agAryLeadTm(agArySetteiCd(agIdx)) = " " Then
            agAryLeadTm(agArySetteiCd(agIdx)) = 0
        End If

	    xStr ="INSERT INTO M_物流ｾﾝﾀｰ営業所関連 (" & _
	          " 物流ｾﾝﾀｰCD" & _
	          ",仕入先CD" & _
	          ",営業所CD" & _
	          ",ﾘｰﾄﾞﾀｲﾑ" & _
	          ",ﾕｰｻﾞID" & _
	          ",更新日付" & _
		      ") VALUES (" & _
		      "" & aglngButuryuCd & _
		      "," & Session("Wk_ComCd") &  _
		      "," & agAryEigyoCd(agArySetteiCd(agIdx)) & _	
		      "," & agAryLeadTm(agArySetteiCd(agIdx)) & _	
		      ",'" & Session("LogonID") & "'" & _
		      ",'" & cfSetdatetime() & "')"

        'SQL実行に失敗？
	    if cfExecSql(xStr) = false then
		    call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
			objConn.RollbackTrans    'トランザクションのロールバック
		    call asDispHtml(99)
		    exit Sub
	    else
		    call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)        
	    end if
    Next

    'トランザクション の コミット
	objConn.CommitTrans

	call asDispHtml(1)

End sub
%>


<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/05 Ver 001 版数を001とする  by 木下
'************************************************************************

dim apstrTemp
dim apstrChkNm
dim agIdx
dim aplngRecCnt		'更新件数

	'on Error Resume next
	
    'トランザクションの開始
    objConn.BeginTrans

	'●『M_物流センター』の更新
	xStr = " UPDATE M_物流ｾﾝﾀｰ SET" 
	xStr = xStr & " 物流ｾﾝﾀｰ名称 = '" & agstrButuryuNm & "',"
	xStr = xStr & " ﾕｰｻﾞID       = '" & Session("LogonID") & "',"
	xStr = xStr & " 更新日付     = '" & cfSetdatetime() & "'"
	xStr = xStr & " WHERE"
	xStr = xStr & " 仕入先CD     = " & Session("Wk_ComCd") & ""
	xStr = xStr & " AND"
	xStr = xStr & " 物流ｾﾝﾀｰCD     = " & aglngButuryuCd & ""
		
    'SQL実行に失敗？
    if cfExecSql(xStr) = false then
        call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
		objConn.RollbackTrans    'トランザクションのロールバック
	    call asDispHtml(99)
	    exit Sub
    else
	    call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)        
    end if

	'●『M_物流ｾﾝﾀｰ営業所関連』のデータ削除
	xStr = " DELETE FROM M_物流ｾﾝﾀｰ営業所関連" 
	xStr = xStr & " WHERE"
	xStr = xStr & " 仕入先CD   = " & Session("Wk_ComCd")
	xStr = xStr & " AND"
	xStr = xStr & " 物流ｾﾝﾀｰCD = " & aglngButuryuCd

    'SQL実行に失敗？
    if cfExecSql(xStr) = false then
        call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
		objConn.RollbackTrans    'トランザクションのロールバック
	    call asDispHtml(99)
	    exit Sub
    else
	    call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)        
    end if

	'●『M_物流ｾﾝﾀｰ営業所関連』にデータ登録
	For agIdx=0 to agCount
        If agAryLeadTm(agArySetteiCd(agIdx)) = "" Or agAryLeadTm(agArySetteiCd(agIdx)) = " " Then
            agAryLeadTm(agArySetteiCd(agIdx)) = 0
        End If

	    xStr = "INSERT INTO M_物流ｾﾝﾀｰ営業所関連"
	    xStr = xStr & " ( 物流ｾﾝﾀｰCD "
	    xStr = xStr & " ,仕入先CD "
	    xStr = xStr & " ,営業所CD "
	    xStr = xStr & " ,ﾘｰﾄﾞﾀｲﾑ "
	    xStr = xStr & " ,ﾕｰｻﾞID "
	    xStr = xStr & " ,更新日付 "
	    xStr = xStr & ") VALUES ( "
	    xStr = xStr & aglngButuryuCd & "," 
	    xStr = xStr & Session("Wk_ComCd") & "," 
	    xStr = xStr & agAryEigyoCd(agArySetteiCd(agIdx)) & "," 
	    xStr = xStr & agAryLeadTm(agArySetteiCd(agIdx)) & "," 
	    xStr = xStr & "'" & Session("LogonID") & "'," 
	    xStr = xStr & "'" & cfSetdatetime() & "')" 

        'SQL実行に失敗？
        if cfExecSql(xStr) = false then
            call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
			objConn.RollbackTrans    'トランザクションのロールバック
	        call asDispHtml(99)
	        exit Sub
        else
	        call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)        
        end if
    Next
	
	'●『M_物流ｾﾝﾀｰ営業所店舗関連』のデータ削除
	xStr = " DELETE FROM M_物流ｾﾝﾀｰ営業所店舗関連" 
	xStr = xStr & " FROM M_物流ｾﾝﾀｰ営業所店舗関連" 
	xStr = xStr & " LEFT JOIN M_物流ｾﾝﾀｰ営業所関連"
	xStr = xStr & "   ON M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ営業所関連.仕入先CD"
	xStr = xStr & "  AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD"
	xStr = xStr & "  AND M_物流ｾﾝﾀｰ営業所店舗関連.営業所CD = M_物流ｾﾝﾀｰ営業所関連.営業所CD"
	xStr = xStr & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = " & aglngButuryuCd & ""
	xStr = xStr & "   AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("Wk_ComCd") & ""
	xStr = xStr & "   AND M_物流ｾﾝﾀｰ営業所関連.営業所CD Is Null"

    'SQL実行に失敗？
    if cfExecSql(xStr) = false then
        call csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfh50")
		objConn.RollbackTrans    'トランザクションのロールバック
        call asDispHtml(99)
        exit Sub
    else
        call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)        
    end if

    'トランザクション の コミット
	objConn.CommitTrans

	call asDispHtml(2)

End sub
%>


<% 
Sub asDispHtml(pPhase)
'************************************************************************
'*  関数名　　: asDispHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "登録が終了しました"
	case 2
		xMsg = "更新が終了しました"
	case 3
		xMsg = "削除が終了しました"
	case 4
		xMsg = "物流センターコード「" & aglngButuryuCd & "」は、<br>データが削除されています"
	case 5
		xMsg = "仕入先営業所マスタが存在しません"
	case else
		xMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<font color="red"><b><%=xMsg%></b></font>
		<input type="hidden" name="hidErr" value="<%=err.Description%>"></td></tr>
	</table>

</body>
</html>
<%	
end Sub
%>