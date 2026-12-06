/**
 * 标书工具箱 - 主加载器
 * 全部 ES5 语法；用 document.write 同步引入，保证 WPS 解析 ribbon.xml 时函数已定义。
 * 依赖顺序：config → utils → ribbon → 各功能类（互相独立）
 */
document.write('<script src="js/config.js"><\/script>');
document.write('<script src="js/utils.js"><\/script>');
document.write('<script src="js/ribbon.js"><\/script>');
document.write('<script src="js/ImageProcess.js"><\/script>');
document.write('<script src="js/TableProcess.js"><\/script>');
document.write('<script src="js/CleanProcess.js"><\/script>');
document.write('<script src="js/NumberProcess.js"><\/script>');
document.write('<script src="js/ChartProcess.js"><\/script>');
document.write('<script src="js/InsertProcess.js"><\/script>');
document.write('<script src="js/ExportProcess.js"><\/script>');
document.write('<script src="js/Convenient.js"><\/script>');
document.write('<script src="js/MdToWord.js"><\/script>');
document.write('<script src="js/WtzProcess.js"><\/script>');
document.write('<script src="js/Declaration.js"><\/script>');
