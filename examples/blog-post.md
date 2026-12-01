# 【40】Zotero的小插件——zotero-google-scholar-citation-count文献引用量
这篇更新一个Zotero文献管理器的小插件，能够显示文献在谷歌学术上总的引用量。
![文献列表里直接显示谷歌学术引用量](assets/blog/citation-column.png)
## 1. 插件zotero-scholar-citations
浏览器的小插件可以查看一篇文献的影响因子和分区，帮助我们筛选能够参考的文献，抓取文献至Zotero后，可以进一步通过zotero-google-scholar-citation-count插件查看文献在谷歌学术的引用量。
## 2. 注意
zotero-google-scholar-citation-count插件能够兼容Zotero 7 版本（我之前在使用Zotero 6时也使用过其他几个文献引用量的插件，但是都和Zotero 7 不兼容）。
## 3. 具体安装过程
很简单的Zotero插件安装方法，和其他插件都相同。
### 1. 下载
下载地址：https://github.com/justinribeiro/zotero-google-scholar-citation-count/releases/download/v4.2.1/zotero-google-scholar-citation-count-4.2.1.xpi
下载下图中红框的这个后缀是xpi的文件
![在 Releases 里选后缀为 xpi 的文件](assets/blog/release-xpi.png)
### 2. 安装
打开Zotero，点左上角，工具-插件（Zotero 6叫附加组件），进入插件页面
![工具 → 插件，进入插件管理页](assets/blog/zotero-addons.png)
然后把下载的xpi文件拖到这里面来
![把 xpi 文件拖进插件页面](assets/blog/drag-xpi.png)
就可以正常使用啦
### 3. 使用
首先让栏目条能展示“其他”，右键标题后方空白处（红框标注）
![右键标题栏空白处打开列菜单](assets/blog/column-menu.png)

勾选“其他”（其实还有“日期”“期刊”等选项建议开启）
![勾选「其他」列](assets/blog/enable-column.png)

一般到这步就可以在“其他”这一列展示文献引用量了，但是也可能因为没有刷新，导致弹不出来，所以这里可以随便算一个文献右键，点“更新Google学术引用次数”，就可以刷新了。
![右键更新谷歌学术引用次数](assets/blog/refresh-citations.png)
