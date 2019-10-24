<!-- calenderSet_js.asp -->
<%
'************************************************************************
'*	ファイル名　: calenderSet_js.asp
'*  機能概要　　: カレンダー画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>

<%
Sub asJavaScript_calenderSet()
'************************************************************************
'*  関数名　　: Sub asJavaScript_calenderSet()
'*  機能概要　: カレンダー画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>
<script type="text/javascript">
<!--
function asSetDateToDocument(vDate)
/************************************************************************
  関数名    : function asSetDateToDocument()
  版数      : 001
  機能概要  : 選択した日付をセレクトボックスに入力
  引数      : vDate : 選択した日付
  戻り値    : 無し
  備考      :
  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************/
{

	<%if apintSelCalender = 0 then%>
	//参照期間
		<%if apintSelFromTo = 0 then%>
		//From
			document.getElementById("idSelYearReferenceFrom").value = cfRight("000" + <%=apintSelYear%>,4);
			document.getElementById("idSelMonthReferenceFrom").value = cfRight("0" + <%=apintSelMonth%>,2);
			document.getElementById("idSelDayReferenceFrom").value = cfRight("0" + vDate,2);
			afGetYoubiReferenceFrom();
		<%else%>
		//To
			document.getElementById("idSelYearReferenceTo").value = cfRight("000" + <%=apintSelYear%>,4);
			document.getElementById("idSelMonthReferenceTo").value = cfRight("0" + <%=apintSelMonth%>,2);
			document.getElementById("idSelDayReferenceTo").value = cfRight("0" + vDate,2);
			afGetYoubiReferenceTo();
		<%end if%>
	<%else%>
	//予測期間
		<%if apintSelFromTo = 0 then%>
		//From
			document.getElementById("idSelYearCalculationFrom").value = cfRight("000" + <%=apintSelYear%>,4);
			document.getElementById("idSelMonthCalculationFrom").value = cfRight("0" + <%=apintSelMonth%>,2);
			document.getElementById("idSelDayCalculationFrom").value = cfRight("0" + vDate,2);
			afGetYoubiCalculationFrom();
		<%else%>
		//To
			document.getElementById("idSelYearCalculationTo").value = cfRight("000" + <%=apintSelYear%>,4);
			document.getElementById("idSelMonthCalculationTo").value = cfRight("0" + <%=apintSelMonth%>,2);
			document.getElementById("idSelDayCalculationTo").value = cfRight("0" + vDate,2);
			afGetYoubiCalculationTo();
		<%end if%>
	<%end if%>
	
	cfClosePopup();

	<%if request("hidDoubleCalUpFlg") = 1 then%>
	// コールバック関数呼出
		//Toのカレンダー立ち上げ
		afCalSelTo(<%=apintSelCalender%>,1, 0);
	<%end if%>
}
-->
</script>
<%
End Sub
%>