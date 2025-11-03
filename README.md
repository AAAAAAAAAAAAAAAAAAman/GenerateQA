
## 安装说明
1. 请确保您的电脑有以下环境：python3
2. 在想要安装的文件夹下解压GenerateQA.zip，双击进入GenerateQA文件夹
3. 在该目录下进入cmd，输入指令“pip install -r requirement.txt”,安装需要的python库（ps:这个文件有冗余，也可以自己缺啥装啥）
4. 修改qa/views.py第221行（图示位置）的apikey，key从百炼大模型平台获取，也可自行换成其他模型
![image](img/4.png)
5. 在根目录下打开cmd界面，输入指令“python manage.py runserver”
6. 打开浏览器，进入http://127.0.0.1:8000/


## 截图
登录
![image](img/1.png)
QA对生成主页
![image](img/2.png)
下载生成的QA对，示例结果
![image](img/3.png)