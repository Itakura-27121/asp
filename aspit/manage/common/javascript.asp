<!-- Revision 1.2.2 2002/07/31 javascript -->
<%
'************************************************************************
'*  モジュール名　: JavaScript文記述
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2000/11/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<% sub csOpenObjectSubWin()
'************************************************************************
'*  関数名　　: sub csOpenObjectSubWin()
'*  版数　　　: 002
'*  機能概要　: 企業検索SUB WINDOW を OPEN する。
'*  引数　　　: ByVal apstrTenpo 企業名称格納リストボックスコントロール名(フォーム名付) form名.selTenpo
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
<script language="JavaScript">
function csOpenObjectSubWin(apstrobject){
	var url	
	var option
	url = '../../subwin/object/object_serch.asp?selobject=' + apstrobject;

	option = 'width=350,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>
