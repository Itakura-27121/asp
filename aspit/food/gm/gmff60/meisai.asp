<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面表示
'*  備考　　　　　:
'*  更新履歴　    : 2009/02/12 Ver 001 版数を001とする  by 片平
'*          　    : Rev 15.6.2  月末時のカレンダ表示バグ対応  by 土井
'************************************************************************
%>

<%
'共通変数
	dim agintPhase				'ﾌｪｰｽﾞ

'ﾌｨｰﾙﾄﾞ変数
	Dim agstrTblData()			'検索結果データ
	dim aglngTotalData			'データ件数
	
	Dim aglngSaijitsuDD    		'祭日
	Dim aglngHyojiYmd_before    '表示年月(先月)
	Dim aglngHyojiYmd_next    	'表示年月(翌月)	
	Dim aglngHyojiYmd    		'表示年月
	Dim aglngKigyoCd			'企業CD
	Dim aglngTenpoCd			'店舗CD
	Dim agstrTenpoNm			'店舗名称
	Dim aglngCnt				'カウンタ

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ項目取得
	if Request("hidPhase") = "2" then
		aglngHyojiYmd = Request("hidHyojiYmd_old")	'表示年月
	else
		aglngHyojiYmd = Request("hidHyojiYmd")		'表示年月
	end if
	

	aglngKigyoCd = Session("WK_ComCD")
	aglngTenpoCd = Request("hidTenCd")			'店舗CD
	agintPhase = Request("hidPhase")			'フェーズ設定		
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai

	Case 1,2
	'データ更新
		call asKoushin
	
	End select
End sub
%>

<%
sub asHTML_Headder()
'************************************************************************
'*  関数名　　: asHTML_Headder() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTMLﾍｯﾀﾞｰ部作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	//日付クリック
	function asClickday(pjIdx)
	{
　　if (document.getElementById("chkTenkyuDay" + pjIdx).checked==true) {
　　　　document.getElementById("tdTenkyuDay" + pjIdx).style.backgroundColor='#FFD700';
　　　　document.getElementById("tdTenkyuDay" + pjIdx).value = pjIdx;
　　} else {
　　　　document.getElementById("tdTenkyuDay" + pjIdx).style.backgroundColor='#FFFFCC';　
　　　　document.getElementById("tdTenkyuDay" + pjIdx).value = pjIdx;   
　　}

	}

	//リセットボタンクリック
	function asResetcolor()
	{
		for( cnt = 1 ; cnt <= 31 ; cnt++ ) {
　　		if (document.getElementById("chkTenkyuDay" + cnt).checked==true) {
　　		　　document.getElementById("tdTenkyuDay" + cnt).style.backgroundColor='#FFD700';
　　		　　document.getElementById("tdTenkyuDay" + cnt).value = cnt; 
　　		}else{
　　		　　document.getElementById("tdTenkyuDay" + cnt).style.backgroundColor='#FFFFCC';
　　		　　document.getElementById("tdTenkyuDay" + cnt).value = cnt; 
　　		}
		} 
	}

	//-->
	</script>
<%
end sub
%>


<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xTemp
Dim aglngFrom
Dim aglngTo
Dim agstrResultFlg

on error resume next
	'データベース接続
	if cfConnectDatabase=false then
		call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ" &  err.Description, "Error","gmff60")
		call asDisplayMsg(99)
		exit sub
	end if
	
	xStr = "select M_店舗.店舗名称 " 
	xStr = xStr & "from M_店舗 " 
	xStr = xStr & "where M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngTenpoCd
	

	objRS.Open xStr,objConn
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")
		call asDisplayMsg(99)
	end if

	if objRS.EOF then
		'データがすでに削除されている時の処理
		call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(8)
		exit sub
	else
		agstrTenpoNm = objRS("店舗名称")			'店舗名称
	end if
	


	aglngFrom = "'" & mid(aglngHyojiYmd,1,4) & "/"  & right("0" & mid(aglngHyojiYmd,5,2),2) &  "/01'"
	aglngTo = "'" & mid(aglngHyojiYmd,1,4) & "/"  & right("0" & mid(aglngHyojiYmd,5,2),2) &  "/31'"


	'SQL文
	xStr = "select right(M_店休日.年月日,2),'店休日' from M_店休日 where M_店休日.企業CD = " & aglngKigyoCd & " and M_店休日.店舗CD = " & aglngTenpoCd
	xStr = xStr & " and M_店休日.年月日 >= " & aglngFrom & " and M_店休日.年月日 <= " & aglngTo

	xStr = xStr & " UNION ALL "	

	xStr = xStr & "select right(M_祝祭日.年月日,2),M_祝祭日.名称 from M_祝祭日 where "
	xStr = xStr & " M_祝祭日.年月日 >= " & aglngFrom & " and M_祝祭日.年月日 <= " & aglngTo	
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")
		call asErrorHTML
	end select	

    'データベース接続解除
	call cfCloseDatabase
	
	call asMeisaiHTML

end sub
%>


<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xCheck
	
on error resume next
	
	call asHTML_Headder
		
	
%>
	<body OnLoad="">
		<center>
	    <form action="meisai.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">		
			<input type="hidden" name="hidPhase">
			<input type="hidden" name="hidTenCd" value="<% = aglngTenpoCd %>">   
			<input type="hidden" name="hidHyojiYmd"  value="<% = aglngHyojiYmd %>"> 
			<input type="hidden" name="hidHyojiYmd_old"  value="<% = aglngHyojiYmd %>"> 		
			<input type="hidden" name="aglngSaijitsuDD" value="<% = aglngSaijitsuDD %>">  
		     
			<TABLE WIDTH=100%>
				<TR>
					<td align="right">
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; background:#FF66FF; color:white; font-weight: bold; WIDTH: 150px" onclick="fnUpdData();" id="button1" name="button1">
					</td>
				</TR>					
			</TABLE>
			
<%
			'前月の場合はagstrSysDateに一ヶ月+する
			aglngHyojiYmd_before = DateAdd("m", -1, aglngHyojiYmd)

			'翌月の場合はagstrSysDateに一ヶ月+する
			aglngHyojiYmd_next = DateAdd("m", 1, aglngHyojiYmd)		
 %>	

			<TABLE WIDTH=100%>
				<br>
				<TR>
					<td align=left   style="font-weight:bold"><a href="javascript:afNextUpdateMsg(0);">&lt;&lt;前月</a></td>
					<td align=center style="font-weight:bold;color:#33CC66"><% = mid(aglngHyojiYmd,1,4) %>年<% = mid(aglngHyojiYmd,5,2) %>月</a></td>
					<td align=right  style="font-weight:bold"><a href="javascript:afNextUpdateMsg(1);">翌月&gt;&gt;</a></td>
					
				</TR>							
			</TABLE>


<script language="JavaScript"> 
<!-- 
//月遷移(前月、翌月)押下時の更新確認メッセージ jFlg:0=前月/1=翌月
function afNextUpdateMsg(jFlg)
{

	myYear = <%=mid(aglngHyojiYmd,1,4)%>;
	myMonth = <%=mid(aglngHyojiYmd,5,2)%>; 
	
	if(jFlg == 0){				// 前月データ表示
	
		if (myMonth == 1){				  //今月が1月なら12月へ
		   myYear = myYear-1 ;			  //去年
		   myMonth = 12;				  //先月（去年の12月)
		}else{
		   myMonth--;					  //先月
		}
			
	}else{						// 来月データ表示
		
		if (myMonth == 12){				 //今月が12月なら1月へ
		   myYear = myYear+1 ;			 //来年
		   myMonth = 1;					 //来月(来年の１月)
		}else{
		   myMonth++;					 //来月
		}
	}
			
	frmKakunin.hidHyojiYmd.value= myYear.toString() + myMonth.toString();


	
	if(frmKakunin.hidPhase.value==1){ //hidPhase=1の時はチェックボタンをクリックした場合
	
		if (confirm("編集されています、更新しますか？")){
			frmKakunin.hidPhase.value=2;		//更新して次のページへ
			frmKakunin.submit();
		}else{
												//何も行わない
		}
		
	}else{
		frmKakunin.hidPhase.value=0;			//次のページへ
		frmKakunin.submit();
	}

	

}

//更新ボタン押下時の更新確認メッセージ
function fnUpdData(){

	if (confirm("更新しますか？")){	
		frmKakunin.hidPhase.value=1;
		frmKakunin.submit();		
	}else{
		return false;
	}
}

//************************************************************************
//*  関数名　　: function fnCalendar() 
//*  版数　　　: 001
//*  機能概要　: カレンダーのHTML文作成
//*  引数 　　 : Hyojiymd		:年月日
//*  戻り値　　: 
//*  備考　　　:
//*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
//************************************************************************
function fnCalendar(Hyojiymd)
{


// ****************
// **   準備   **
// ****************
myYear = <%=mid(aglngHyojiYmd,1,4)%>;
myMonth = <%=mid(aglngHyojiYmd,5,2)-1%>; 

cldr = ""; 
day = new Date(); 

day.setDate(1)              // '日'を１日にして..
day.setFullYear(myYear);	// '年'を変更
day.setMonth(myMonth);		// '月'を変更
//day.setDate(1)              // '日'を１日にして..


thisday = day.getDate();	//今日の日付 - 背景色を変更するため 
day.setDate(1);				//今月最初の日にセット 

month = day.getMonth() + 1; 
year = day.getYear(); 
if(year < 2000) year += 1900; 
numdays = new Array(31,28,31,30,31,30,31,31,30,31,30,31); 
 
// うるう年 
if((year%4 == 0) && (year%100 != 0) || (year%400 == 0)) numdays[1] = 29; 
 
// カレンダー本体 
cldr += "<table WIDTH=100%  border=\"1\" CELLSPACING=\"1\" CELLPADDING=\"1\" bordercolor=\"DarkOrange\" bordercolordark=\"DarkGray\" bordercolorlight=\"Burlywood\">"; 
cldr += "<tr align=left><th bgcolor=\"Coral\"><font color=\"white\">店舗名</th><th colspan=100 bgcolor=\"Moccasin\"><%=aglngTenpoCd%>:<%=agstrTenpoNm%></th></tr>";
cldr += "<tr align=center bgcolor=\"LightSalmon\"><th style=\"WIDTH:10%\"><font color=\"#ff0000\">日</a></th><th style=\"WIDTH:10%\">月</th><th style=\"WIDTH:10%\">火</th><th style=\"WIDTH:10%\">水</th><th style=\"WIDTH:10%\">木</th><th style=\"WIDTH:10%\">金</th><th style=\"WIDTH:10%\"><font color=\"#0000ff\">土</a></th></tr>"; 
 
 
// 日付の書き込み 
//for(sunday = 1-day.getDay(); sunday <= 31; sunday +=7){ 
for(sunday = 1-day.getDay(); sunday <= 36; sunday +=7){ 
  cldr += "<TR align=center bgcolor=\"#FFFFCC\" style=\"HEIGHT:70px\">"; 
  for(i = sunday; i < sunday + 7; i++){ 
    if((i > 0) && (i <= numdays[month-1])){ 
        day.setDate(i); 
        today = day.getDay(); 

 	    tenkyuflg = false //店休日フラグ
   
<%
	    for aglngCnt = 0 to aglngTotalData - 1
%>
		if(i == <%=CInt(agstrTblData(0,aglngCnt))%> && '店休日' == '<%=agstrTblData(1,aglngCnt)%>'){
		   tenkyuflg = true
		}		
		
<%
	    next 
%> 

		if(tenkyuflg){
					 cldr += "<td id=\"tdTenkyuDay"+ i +"\" bgcolor='#FFD700'>"	
		}else{
					cldr += "<td id=\"tdTenkyuDay"+ i +"\" >"
		}

      
        saijitsuflg = false //祭日フラグ
<%
	    for aglngCnt = 0 to aglngTotalData - 1
%>
			if(i == <%=CInt(agstrTblData(0,aglngCnt))%> && !('店休日' == '<%=agstrTblData(1,aglngCnt)%>')){
			  cldr += "<font color=\"#33CC66\"><!--祝日--><%=agstrTblData(1,aglngCnt)%></font><br>"
			  saijitsuflg = true
			}	
<%
	    next 
%> 
		if(saijitsuflg == false){
		    cldr += "<br>"; //祭日ない場合用
		}


		//以下、各日付の数字とチェックボックスの設定(店休日フラグがtrueの場合はチェックをつける)
		 
		if(today == 0){ //日曜
			if(tenkyuflg){
				cldr += "<font color=\"#ff0000\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" checked ></td>"; 
			}else{
				cldr += "<font color=\"#ff0000\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" ></td>"; 
			}        
		}else if(today == 6){  //土曜
			if(tenkyuflg){
				if(saijitsuflg){ //祭日の場合は文字を赤くする。
					cldr += "<font color=\"#ff0000\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" checked ></TD>"; 
				}else{ //祭日でない土曜は青にする。
					cldr += "<font color=\"#0000ff\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" checked ></TD>"; 
				}  			
			}else{
				if(saijitsuflg){ //祭日の場合は文字を赤くする。
					cldr += "<font color=\"#ff0000\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" ></TD>"; 
				}else{ //祭日でない土曜は青にする。
					cldr += "<font color=\"#0000ff\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" ></TD>"; 
				} 
			}         
		}else{ //その他
			if(tenkyuflg){
				if(saijitsuflg){ //祭日の場合は文字を赤くする。
					cldr += "<font color=\"#ff0000\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" Checked ></td>"; 
				}else{ //祭日でない平日はfontの設定を行わない。
					cldr += ""+ i +"<br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" Checked ></td>"; 
				}  			
			}else{
				if(saijitsuflg){ //祭日の場合は文字を赤くする。
					cldr += "<font color=\"#ff0000\">"+ i +"</font><br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" ></td>"; 
				}else{ //祭日でない平日はfontの設定を行わない。
					cldr += ""+ i +"<br><input type=\"checkbox\" name=\"chkTenkyuDay"+ i +"\" onclick=\"frmKakunin.hidPhase.value=1;asClickday("+ i +");\" ></td>"; 
				}			
			}       
		} 
 
    }else{ //空白の行用(カレンダーの5行目以降に日付が存在しない場合のみ使用)
      cldr += "<td><br><br><br><br></td>"; 
    } 
  } 
  cldr += "</TR>"; 
} 

 
cldr += "</TABLE>"; 
 
document.write(cldr); 

} 
// --> 
</script>


			<TABLE WIDTH=100%>
				<TR>
					<td>
					<script language="JavaScript">
					<!--
					fnCalendar(<%= aglngHyojiYmd %>);
					// -->
					</script>
					</td>
				</TR>					
			</TABLE>

			<TABLE WIDTH=100%>
				<br>			
				<TR>
					<td align="right">
						<input type="button" value="リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
						 onclick="reset();asResetcolor();"></td>
				    <td>
				</TR>										
			</TABLE>			
		
					
		</form>
		</center>
	</body>
	</html>
		<%
End sub
%>


<%
Sub asKoushin()
'************************************************************************
'*  関数名　　: Sub asKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新処理（削除→登録）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
	dim gmMeisyo	'入力名称用変数
	dim flag		'エラーフラグ
	dim gmYear      '選択年
	dim gmYear_end  '月末	
	dim actYear		'入力年
	dim actMonth	'入力月
	dim actDay		'入力日
	dim gmYMD
	dim gmYYYY	
	dim gmMM
	dim apintRecCont	'更新レコード件数	
	

	gmYear  = "'" & mid(aglngHyojiYmd,1,4) & "/"  & right("0" & mid(aglngHyojiYmd,5,2),2) &  "/01'"

	gmYear_end  = "'" & mid(aglngHyojiYmd,1,4) & "/"  & right("0" & mid(aglngHyojiYmd,5,2),2) &  "/31'"
	
	apintRecCont = 0

	on error resume next
	flag = true                'エラーフラグＴＲＵＥ
		
	call cfConnectDatabase     'データベース接続 
	objConn.begintrans         'トランザクション開始
	
	'データ存在チェック
	xStr ="select * from M_店休日 where 企業CD = " & aglngKigyoCd & "and 店舗CD = " & aglngTenpoCd
	xStr = xStr & " AND 年月日 >= " & gmYear
	xStr = xStr & " AND 年月日 <= " & gmYear_end
	
	objRS.Open xStr,objConn
	
	if err <> 0 then
		call csOutputLogTxt(err.number, "asKoushin(meisai.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")		
	end if		
			
	if obJRS.eof or obJRS.bof then
		objRS.close
	else
		'更新時既存データ削除****************						
		objRS.close
		
		xstr ="delete from M_店休日 where 企業CD = " & aglngKigyoCd & "and 店舗CD = " & aglngTenpoCd
		xStr = xStr & " AND 年月日 >= " & gmYear
		xStr = xStr & " AND 年月日 <= " & gmYear_end			
			
		objConn.execute xStr,apintRecCont

		if err <> 0 then
			call csOutputLogTxt(err.number, "asKoushin(meisai.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")	
			CALL csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.RollBackTrans   'トランザクション処理失敗--ロールバック			
			call asDisplayMsg(99)
			exit sub
		else
		    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if			

	end if
	

	gmYYYY = mid(aglngHyojiYmd,1,4)
	gmMM = right("0" & mid(aglngHyojiYmd,5,2),2)	

	dim i
	
	i = 0
	do until i = 32	

        'チェックされている日のみ登録する****************
	    if Request("chkTenkyuDay" & i) = "on" then
	        
			gmYMD = gmYYYY & "/"  & gmMM & "/" & right("0" & i,2)	        

			xStr ="INSERT INTO M_店休日 (" & _
		      " 企業CD" & _
		      " ,店舗CD" & _
		      " ,年月日" & _
		      " ,納品区分" & _	      
		      ",ﾕｰｻﾞID" & _
		      ",更新日付" & _	      
			  ") VALUES (" & _
			  "'" & aglngKigyoCd & "'" & _
			  ",'" & aglngTenpoCd & "'" & _		  	  
			  ",'" & gmYMD & "'" & _
			  ",'1'" & _		  
			  ",'" & Session("LogonID") & "'" & _
			  ",'" & cfSetdatetime() & "')"

			  objConn.execute xStr
			  if err <> 0 then
				  flag = false
				  call csOutputLogTxt(err.number, "asKoushin(meisai.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")
				  CALL csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				  objConn.RollBackTrans   'トランザクション処理失敗--ロールバック			
				  call asDisplayMsg(99)
				  exit sub				  
			  else
			  	  CALL csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			  end if		  

	    end if
	    i = i + 1	
	loop	
	
	
	objConn.close
	
	if flag = false then         'エラーフラグチェック
		objConn.RollBackTrans   'トランザクション処理失敗--ロールバック
		'ﾒｯｾｰｼﾞ表示(失敗)
		call asDisplayMsg(99)				
	else

		objConn.committrans     'トランザクション処理成功

		'前月・翌月ボタン押下時は画面遷移する
		if agintPhase = "2" then	
			aglngHyojiYmd = Request("hidHyojiYmd")	'表示年月(絶対必要)
			call asGetMeisai
			
		'更新ボタン押下時はメッセージ表示	
		else	
			'ﾒｯｾｰｼﾞ表示(成功)
			call asDisplayMsg(6)
		end if		
			
	end if

	
End sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "業態マスタが登録されていません"
	case 2
		apstrMsg = "地区マスタが登録されていません"
	case 3
		apstrMsg = "組織下位マスタが登録されていません"
	case 4
		apstrMsg = "正常に登録されました"
	case 5
		apstrMsg = "正常に削除されました"
	case 6
		apstrMsg = "正常に更新されました"
	case 7
		apstrMsg = "店舗コード「" & aglngTenpoCd & "」は登録済みです"
	case 8
		apstrMsg = "店舗コード「" & aglngTenpoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
