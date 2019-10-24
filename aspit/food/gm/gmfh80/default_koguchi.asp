<%@ Language=VBScript %>
<% Option Explicit %>
<%	
'**********************************************************************
'*                         インクルード
'**********************************************************************　　
%>	
<!--#include File="../../common/include.asp"-->	

<%
'************************************************************************
'*  ファイル名      : default_koguchi.asp
'*  版数            : 002
'*  機能概要        : フレームを表示
'*  備考            :
'*  更新履歴　　　	: 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************
%>

<HTML>
<!-- Revision 11.4.8 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>小口仕入先設定</title>
</HEAD>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFH80"
	
    call asMain()

sub asMain()
    
    call cfSessionSet()
    
    if not cfSessionChk()=true then exit sub
%>	
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
			<frameset cols="*,120px" frameborder="YES" border="1" framespacing="1" rows="*">
		        <frame name="fraTitle" SRC="title_koguchi.asp" marginheight="5px" marginwidth="5px">
		        </frame>
		        <frame name="fraCommand" SRC="command_koguchi.asp" marginheight="5px" marginwidth="5px">
		        </frame>
		    </frameset>
		    <frameset cols="280px,*" frameborder="Yse" border="1" framespacing="1" rows="*" >
		        <frame name="fraList" SRC="list_koguchi.asp" marginheight="5px" marginwidth="5px">
		        </frame>
		        <frame name="fraMeisai" SRC="../null.asp" marginheight="5px" marginwidth="5px">
		        </frame>
		    </frameset>
		</frameset>

	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>

<%
end sub
%>
