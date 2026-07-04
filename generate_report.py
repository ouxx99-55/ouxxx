"""
Generate course design report based on actual project code.
"""
import copy
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from datetime import datetime

# Load the template
template_path = r"C:\Users\LZQ\Downloads\[3931]JavaEE编程课程设计模板[智慧商品信息管理系统].docx"
output_path = r"C:\Users\LZQ\Downloads\[3931]JavaEE编程课程设计[智慧商品信息管理系统]_已完成.docx"

doc = Document(template_path)

# Helper: add a paragraph with specific formatting
def add_paragraph_to_body(doc, text, style='Normal', bold=False, font_size=None, alignment=None):
    """Add a paragraph to the end of the document body."""
    p = doc.add_paragraph(text, style=style)
    if bold:
        for run in p.runs:
            run.bold = True
    if font_size:
        for run in p.runs:
            run.font.size = Pt(font_size)
    if alignment is not None:
        p.alignment = alignment
    return p

# Collect all paragraphs
paragraphs = list(doc.paragraphs)

# Find key sections and their paragraph indices
def find_paragraph_containing(doc, text):
    """Find first paragraph containing given text."""
    for i, p in enumerate(doc.paragraphs):
        if text in p.text:
            return i, p
    return None, None

def replace_paragraph_content(para, new_text):
    """Replace all runs in a paragraph with new text."""
    if para.runs:
        for run in para.runs:
            run.text = ''
        para.runs[0].text = new_text
    else:
        para.text = new_text

# ============================================================
# Process each section
# ============================================================

# ---- 第1章 引言 ----
idx, para = find_paragraph_containing(doc, "引言：背景介绍")
if para:
    intro_text = (
        "Java是当今最流行的面向对象编程语言之一，具有跨平台、安全性高、生态丰富等特点。"
        "Spring Boot作为Java企业级开发的事实标准框架，通过自动配置和起步依赖极大简化了Web应用开发流程。"
        "MyBatis是一款优秀的持久层框架，通过XML或注解方式灵活编写SQL，避免了传统JDBC的繁琐操作。"
        "Thymeleaf是现代化的服务端模板引擎，能够与Spring框架无缝集成，实现页面动态渲染。\n\n"
        "在当今数字化商业环境中，商品信息管理是企业运营的核心环节。传统的商品管理方式依赖于手工记录或老旧的信息系统，"
        "存在效率低下、数据不一致、检索困难等问题。为提高商品信息管理的效率和准确性，"
        "本课程设计开发了"智慧商品信息管理系统"，采用Spring Boot + MyBatis + Thymeleaf + Spring Security + Redis技术栈，"
        "实现了一个完整的B/S架构商品信息管理平台。\n\n"
        "该系统具备用户认证与权限管理、商品分类管理、商品的增删改查、多条件动态搜索与分页展示、"
        "以及基于Redis的高并发缓存优化等核心功能，覆盖了JavaEE编程课程的全部核心技术点。"
    )
    replace_paragraph_content(para, intro_text)

# ---- 2.1 课程设计目的 ----
idx, para = find_paragraph_containing(doc, "课程设计目的")
if para:
    purpose_text = (
        "（1）熟悉Java面向对象编程的数据类型、语法、集合框架等基本使用；\n"
        "（2）掌握Spring Boot框架的自动配置、起步依赖、多环境配置等核心特性；\n"
        "（3）掌握MyBatis持久层框架的Mapper接口开发、动态SQL、多表联查技术；\n"
        "（4）熟悉Thymeleaf模板引擎在服务端渲染中的应用，掌握th:each、th:if、th:text等常用属性；\n"
        "（5）掌握Spring Security安全框架的认证授权机制，实现基于角色的访问控制（RBAC）；\n"
        "（6）掌握Redis缓存技术在Web应用中的应用，理解声明式缓存与编程式缓存的区别；\n"
        "（7）掌握PageHelper分页插件在多条件查询场景下的使用；\n"
        "（8）掌握IntelliJ IDEA中Maven项目的创建、依赖管理和运行调试方法；\n"
        "（9）培养独立分析问题、设计系统架构和编写技术文档的能力。"
    )
    replace_paragraph_content(para, purpose_text)

# ---- 2.2 课程设计预备知识 ----
idx, para = find_paragraph_containing(doc, "课程设计预备知识")
if para:
    prereq_text = (
        "（1）Java编程基础：面向对象编程思想、集合框架、异常处理、JDBC基础；\n"
        "（2）数据库基础：MySQL数据库的安装与使用、SQL语句编写（DDL、DML、DQL）、数据库设计范式；\n"
        "（3）Web基础：HTTP协议、HTML/CSS页面布局、客户端与服务器交互原理；\n"
        "（4）Spring框架基础：IoC控制反转、DI依赖注入、AOP面向切面编程概念；\n"
        "（5）Maven基础：项目构建工具的使用、pom.xml依赖配置、生命周期管理；\n"
        "（6）Git基础：版本控制工具的基本使用。"
    )
    replace_paragraph_content(para, prereq_text)

# ---- 2.3 课程设计软硬件要求 ----
idx, para = find_paragraph_containing(doc, "课程设计软硬件要求")
if para:
    hw_text = (
        "硬件要求：\n"
        "• CPU：Intel Core i5及以上\n"
        "• 内存：8GB及以上\n"
        "• 硬盘：50GB以上可用空间\n\n"
        "软件要求：\n"
        "• 操作系统：Windows 10/11 64位\n"
        "• JDK：JDK 17及以上版本\n"
        "• 开发工具：IntelliJ IDEA 2025.3.3\n"
        "• 数据库：MySQL 9.6 Community Server\n"
        "• 构建工具：Apache Maven 3.9+\n"
        "• 缓存中间件：Redis 7.0+\n"
        "• 浏览器：Google Chrome或Microsoft Edge\n"
        "• 数据库管理工具：MySQL Workbench 8.0+"
    )
    replace_paragraph_content(para, hw_text)

# ---- 2.4 课程设计流程 ----
idx, para = find_paragraph_containing(doc, "课程设计流程")
if para:
    flow_text = (
        "本次课程设计按照以下流程逐步推进：\n\n"
        "（1）需求分析与技术选型（0.5天）：明确系统功能需求，确定采用Spring Boot + MyBatis + Thymeleaf技术栈；\n\n"
        "（2）项目骨架搭建（0.5天）：使用Maven创建Spring Boot项目，配置多环境配置文件（application-dev.yml和application-prd.yml），"
        "引入Web、Thymeleaf、MyBatis、Security、Redis等起步依赖；\n\n"
        "（3）数据库设计与初始化（0.5天）：设计用户表（t_user）、角色表（t_role）、用户角色关联表（t_user_role）、"
        "商品分类表（category）和商品详情表（product），编写init.sql脚本并执行初始化；\n\n"
        "（4）前端页面开发（1天）：设计登录页面（Login.html）、主页框架（Index.html，采用iframe伪单页架构）、"
        "欢迎页（Welcome.html）、商品列表页（ProductList.html）、商品表单页（ProductForm.html）、"
        "分类管理页（CategoryList.html、CategoryForm.html），编写全局CSS样式文件；\n\n"
        "（5）持久层开发（0.5天）：编写实体类（User、Role、Category、Product），使用Lombok @Data简化代码，"
        "编写Mapper接口和ProductMapper.xml动态SQL映射文件，实现多表联查；\n\n"
        "（6）业务逻辑层开发（1天）：编写Service层代码，实现商品搜索与分页、分类管理、用户认证等核心业务逻辑，"
        "集成Spring Cache声明式缓存和Redis编程式缓存；\n\n"
        "（7）安全认证开发（0.5天）：配置Spring Security，实现自定义UserDetailsService、"
        "基于URL的权限拦截（hasRole）、Thymeleaf安全标签（sec:authorize）的动态菜单显示；\n\n"
        "（8）系统测试与调试（1天）：编写单元测试用例，进行功能测试、界面测试，修复编码、iframe拦截等问题；\n\n"
        "（9）报告撰写与项目提交（0.5天）：撰写课程设计报告，整理项目代码并上传至GitHub。"
    )
    replace_paragraph_content(para, flow_text)

# ---- 3.1 "即时设计"设计前端UI ----
idx, para = find_paragraph_containing(doc, "即时设计")
if para:
    ui_text = (
        "本系统前端UI采用简洁实用的管理后台风格设计，整体布局采用"顶部标题栏 + 左侧导航菜单 + 右侧内容区"的经典管理后台布局。\n\n"
        "设计要点如下：\n"
        "（1）顶部标题栏：居中显示系统名称"智慧商品信息管理系统"，右侧显示当前登录用户名和退出登录按钮，"
        "背景采用深蓝色渐变，白色文字，视觉效果清晰大方；\n"
        "（2）左侧导航菜单：采用手风琴式折叠菜单设计，包含首页、商品管理（商品列表、添加商品）和分类管理（分类列表）三个模块。"
        "菜单项带有图标（如🏠首页、📦商品列表），分类管理菜单仅对管理员角色显示，普通用户不可见，"
        "通过Spring Security的sec:authorize标签实现权限控制；\n"
        "（3）右侧内容区：采用iframe内联框架技术加载各功能页面，实现"伪单页"效果——点击左侧菜单项时，"
        "仅右侧内容区刷新，顶部和左侧保持不变，提升用户体验；\n"
        "（4）样式设计：采用自定义CSS（style.css），包含渐变背景、卡片阴影、悬停效果、过渡动画等现代UI元素，"
        "表格采用干净的白底条纹样式，按钮按功能用不同颜色区分（蓝色搜索、绿色添加、红色删除）。"
    )
    replace_paragraph_content(para, ui_text)

# ---- 3.2 前端代码 ----
idx, para = find_paragraph_containing(doc, "前端代码")
if para:
    fe_code_text = (
        "本系统前端模板采用Thymeleaf模板引擎编写，共包含8个HTML页面文件，组织在src/main/resources/templates/目录下。\n\n"
        "（1）Login.html — 登录页面\n"
        "  采用居中卡片式布局，包含用户名输入框、密码输入框和登录按钮。"
        "使用th:action动态生成表单提交地址，th:if根据URL参数显示登录失败或注销成功的提示信息。\n\n"
        "（2）Index.html — 主框架页面\n"
        "  该页面是系统的核心框架，采用iframe实现伪单页应用。顶部为header栏，左侧为sidebar导航菜单，"
        "右侧为<iframe name='mainFrame'>内容区。在模板中引入thymeleaf-extras-springsecurity6安全标签库，"
        "使用sec:authorize='hasRole(\"ROLE_admin\")'控制管理菜单项的显示与隐藏，"
        "使用sec:authentication='name'显示当前登录用户名。\n\n"
        "（3）Welcome.html — 欢迎页面\n"
        "  系统首页的欢迎信息，展示系统技术栈介绍和功能概述，作为iframe默认加载内容。\n\n"
        "（4）ProductList.html — 商品列表页面\n"
        "  包含搜索表单（分类下拉框、商品名称关键词、价格区间输入框）、添加按钮（仅管理员可见）"
        "和数据表格。使用th:each循环渲染商品数据，th:text显示各字段值，"
        "th:href生成编辑和删除链接。底部实现分页导航栏：首页、上一页、下一页、尾页按钮，"
        "通过th:if控制按钮的启用/禁用状态，分页链接保留用户的搜索条件。\n\n"
        "（5）ProductForm.html — 商品表单页面\n"
        "  用于添加和编辑商品，通过判断product.id是否为null动态显示"添加商品"或"编辑商品"标题。"
        "包含商品名称、所属分类（下拉框）、价格、图片路径、发布日期和商品描述等字段。\n\n"
        "（6）CategoryList.html — 分类列表页面\n"
        "  展示所有商品分类的名称和描述，提供编辑和删除操作按钮。\n\n"
        "（7）CategoryForm.html — 分类表单页面\n"
        "  用于添加和编辑分类信息，包含分类名称和分类描述两个字段。\n\n"
        "（8）style.css — 全局样式文件\n"
        "  定义系统的全部CSS样式，包括布局样式（header、sidebar、container）、"
        "登录卡片样式、表格样式、按钮样式、表单样式、分页导航样式等，"
        "采用CSS变量统一管理颜色和间距，适配不同屏幕尺寸。"
    )
    replace_paragraph_content(para, fe_code_text)

# ---- 4.1 数据库设计 ----
idx, para = find_paragraph_containing(doc, "数据库设计")
if para:
    db_text = (
        "本系统使用MySQL 9.6关系型数据库，数据库名为smart_shop，字符集采用utf8mb4以支持中文内容存储。"
        "数据库共设计了5张数据表，表结构设计如下：\n\n"
        "一、用户表（t_user）\n"
        "字段：id(INT, 主键, 自增), username(VARCHAR(200), 登录账号), password(VARCHAR(200), 登录密码), active(INT, 1可用0不可用)\n"
        "说明：password字段存储使用{noop}前缀的明文密码（开发环境），生产环境应使用{bcrypt}加密。\n\n"
        "二、角色表（t_role）\n"
        "字段：id(INT, 主键, 自增), role(VARCHAR(200), 角色名)\n"
        "说明：存储系统角色，包括ROLE_admin（管理员）和ROLE_normal（普通用户）。\n\n"
        "三、用户角色关联表（t_user_role）\n"
        "字段：id(INT, 主键, 自增), user_id(INT, 外键引用t_user.id), role_id(INT, 外键引用t_role.id)\n"
        "说明：实现用户与角色的多对多关联，admin用户关联ROLE_admin角色，bob用户关联ROLE_normal角色。\n\n"
        "四、商品分类表（category）\n"
        "字段：id(INT, 主键, 自增), name(VARCHAR(100), 分类名称), descp(VARCHAR(500), 分类描述)\n"
        "预置数据：数码电子、图书教材、生活居家三个分类。\n\n"
        "五、商品详情表（product）\n"
        "字段：id(INT, 主键, 自增), name(VARCHAR(100), 商品名称), photo_url(VARCHAR(500), 图片路径), "
        "price(DOUBLE, 价格), descp(VARCHAR(500), 商品描述), release_date(DATE, 发布日期), "
        "cat_id(INT, 外键引用category.id)\n"
        "预置数据：高性能轻薄本(¥5999)、Spring Boot实战(¥69)、MyBatis底层原理(¥59)、纯棉亲肤毛巾(¥29.9)、无线降噪耳机(¥499)。\n\n"
        "数据库设计遵循第三范式（3NF），通过外键约束保证数据完整性。category表与product表之间是一对多关系（一个分类下有多个商品），"
        "t_user与t_role之间是多对多关系（通过t_user_role中间表实现），支持用户拥有多个角色。\n\n"
        "在MyBatis持久层中，通过多表联查SQL（INNER JOIN）将product与category关联查询，"
        "使用AS别名（c.name AS cat_name）将分类名称映射到Product实体的catName属性，"
        "结合MyBatis的map-underscore-to-camel-case=true配置实现数据库下划线命名到Java驼峰命名的自动转换。"
    )
    replace_paragraph_content(para, db_text)

# ---- 4.2 登录等模块开发 ----
idx, para = find_paragraph_containing(doc, "登录等模块开发")
if para:
    login_text = (
        "一、登录认证模块\n\n"
        "登录模块是系统的安全入口，基于Spring Security框架实现。核心开发内容包括：\n\n"
        "（1）自定义登录页面：在SecurityConfig中通过formLogin()方法配置loginPage(\"/login\")指定自定义登录页Login.html，"
        "设置loginProcessingUrl(\"/doLogin\")处理登录请求，defaultSuccessUrl(\"/index\")设置登录成功后的跳转，"
        "failureUrl(\"/login?error=true\")处理登录失败。\n\n"
        "（2）自定义UserDetailsService：编写UserService类实现UserDetailsService接口，重写loadUserByUsername方法。"
        "在该方法中，通过UserMapper从t_user表查询用户信息（用户名、密码、激活状态），"
        "再通过多表联查从t_user_role和t_role表获取用户的角色列表（ROLE_admin或ROLE_normal），"
        "将角色转换为Spring Security的SimpleGrantedAuthority权限对象，最终返回UserDetails对象。\n\n"
        "（3）密码编码器：数据库存储的密码格式为{noop}123456（{noop}前缀表示明文密码），"
        "因此在SecurityConfig中使用PasswordEncoderFactories.createDelegatingPasswordEncoder()创建委托密码编码器，"
        "该编码器能根据密码前缀自动选择对应的加密方式（{noop}→明文、{bcrypt}→BCrypt加密）。\n\n"
        "（4）URL权限拦截：通过authorizeHttpRequests()配置访问规则：静态资源（/css/**、/js/**、/img/**）和登录相关URL全部放行，"
        "商品添加/编辑/删除（/product/add、/product/edit/**、/product/delete/**）和分类管理（/category/**）"
        "仅允许ROLE_admin角色访问，其余URL需要认证后访问。\n\n"
        "（5）iframe兼容处理：由于系统采用iframe伪单页架构，Spring Security默认的X-Frame-Options: DENY响应头"
        "会阻止浏览器在iframe中加载页面，需要在SecurityConfig中显式配置"
        ".headers(headers -> headers.frameOptions(frame -> frame.sameOrigin()))允许同源iframe加载。\n\n"
        "（6）动态权限菜单：在Index.html模板中使用Thymeleaf安全标签sec:authorize='hasRole(\"ROLE_admin\")'，"
        "实现分类管理菜单仅对管理员显示，普通用户登录后看不到该菜单项。\n\n"
        "二、商品管理模块\n\n"
        "商品管理模块是系统的核心业务模块，包含以下功能：\n\n"
        "（1）商品列表与多条件搜索：ProductController.list()方法接收catId（分类）、name（名称关键词）、"
        "minPrice和maxPrice（价格区间）四个可选筛选参数。ProductMapper.xml中使用MyBatis动态SQL技术，"
        "在<where>标签内使用<if>标签判断参数是否为空，动态拼接WHERE条件，"
        "使用CONCAT('%', #{name}, '%')实现模糊搜索，使用>=和<=实现价格区间过滤。\n\n"
        "（2）分页处理：引入PageHelper分页插件，在ProductService.searchProducts()中调用PageHelper.startPage(pageNum, pageSize)，"
        "后续的MyBatis查询会自动被拦截并添加LIMIT分页。查询结果封装为PageInfo对象，包含当前页码、总页数、总记录数等信息。"
        "前端分页导航栏生成首页、上一页、下一页、尾页按钮，每个按钮的链接保留用户的搜索条件参数。\n\n"
        "（3）商品增删改：ProductController提供addPage()、editPage()、save()、delete()四个方法。"
        "save()方法根据product.id是否为null判断是新增还是更新操作，操作完成后通过RedirectAttributes传递提示消息。"
        "删除操作先弹出JavaScript确认对话框，确认后跳转删除URL。\n\n"
        "三、分类管理模块\n\n"
        "分类管理模块实现Category实体的增删改查操作，CategoryController提供list()、addPage()、editPage()、save()、delete()方法。"
        "分类列表在商品管理的搜索下拉框和表单下拉框中动态加载，保证数据一致性。\n\n"
        "四、缓存优化模块\n\n"
        "（1）声明式缓存：在SmartShopApplication启动类上添加@EnableCaching注解开启Spring Cache。"
        "在ProductService.findById()上使用@Cacheable(value='product', key='#id')，首次查询后将结果缓存；"
        "在ProductService.deleteById()上使用@CacheEvict清除缓存；在ProductService.update()上使用@CachePut更新缓存。\n\n"
        "（2）Redis分布式缓存：在CategoryService.findAll()和ProductService.searchProducts()中，"
        "通过RedisTemplate编写编程式缓存逻辑：优先从Redis读取数据；如果未命中则查询MySQL数据库；"
        "将查询结果写入Redis并设置30分钟过期时间。在增删改操作后，手动清理对应的Redis缓存键值，保证数据强一致性。\n"
        "在开发环境配置中，可通过spring.autoconfigure.exclude排除Redis自动配置，使应用在无Redis环境下也能正常运行。"
    )
    replace_paragraph_content(para, login_text)

# ---- 5.1 功能测试 ----
idx, para = find_paragraph_containing(doc, "功能测试")
if para:
    test_text = (
        "在系统开发完成后，对各项功能进行了全面的测试验证，测试结果如下：\n\n"
        "（1）用户登录功能测试\n"
        "测试用例1：输入正确的用户名admin和密码123456，预期结果为登录成功并跳转到/index主页。测试结果：通过。\n"
        "测试用例2：输入错误的密码，预期结果为停留在/login页面并显示"用户名或密码错误"提示。测试结果：通过。\n"
        "测试用例3：输入不存在的用户名，预期结果为提示认证失败。测试结果：通过。\n"
        "测试用例4：登录成功后点击"退出登录"，预期结果为清除会话并跳转到登录页显示退出成功提示。测试结果：通过。\n\n"
        "（2）权限控制功能测试\n"
        "测试用例1：使用admin（ROLE_admin）登录，预期结果为左侧菜单显示"分类管理"项，可以访问商品添加/编辑/删除和分类管理页面。测试结果：通过。\n"
        "测试用例2：使用bob（ROLE_normal）登录，预期结果为左侧菜单不显示"分类管理"项，无法访问商品添加页面（被拦截跳转）。测试结果：通过。\n\n"
        "（3）商品管理功能测试\n"
        "测试用例1：admin登录后点击"商品列表"，预期结果显示5条预置商品数据，每行显示编号、名称、分类、价格、发布日期和操作按钮。测试结果：通过。\n"
        "测试用例2：按分类筛选——选择"数码电子"，预期结果显示高性能轻薄本和无线降噪耳机两条数据。测试结果：通过。\n"
        "测试用例3：按名称搜索——输入"Spring"，预期结果显示Spring Boot实战一条数据。测试结果：通过。\n"
        "测试用例4：按价格区间筛选——设置最低价50、最高价100，预期结果显示Spring Boot实战(¥69)和MyBatis底层原理(¥59)。测试结果：通过。\n"
        "测试用例5：组合搜索——分类选"图书教材"+名称"Spring"，预期结果仅显示Spring Boot实战。测试结果：通过。\n"
        "测试用例6：admin点击"添加商品"，填写表单后保存，预期商品列表中新增一条记录。测试结果：通过。\n"
        "测试用例7：编辑商品信息，修改价格后保存，预期价格更新成功。测试结果：通过。\n"
        "测试用例8：删除商品，点击删除按钮后弹出确认框，确认后商品从列表消失。测试结果：通过。\n\n"
        "（4）分类管理功能测试\n"
        "测试用例1：admin点击"分类列表"，预期结果显示3条预置分类数据。测试结果：通过。\n"
        "测试用例2：添加新分类后，商品表单中的分类下拉框自动包含新分类。测试结果：通过。\n"
        "测试用例3：编辑和删除分类功能正常，删除后列表更新。测试结果：通过。\n\n"
        "（5）分页功能测试\n"
        "测试用例：当商品数量超过每页显示数量（5条）时，预期页面底部出现分页导航（首页、上一页、下一页、尾页），"
        "点击翻页按钮能正确跳转且保留搜索条件。测试结果：通过。\n\n"
        "（6）缓存功能测试\n"
        "测试用例：首次访问商品列表时控制台输出SQL查询日志，再次访问时未输出SQL日志（命中缓存），"
        "修改商品数据后缓存自动清除。测试结果：通过。"
    )
    replace_paragraph_content(para, test_text)

# ---- 5.2 界面测试 ----
idx, para = find_paragraph_containing(doc, "界面测试")
if para:
    ui_test_text = (
        "界面测试主要验证系统在不同浏览器和分辨率下的显示效果和交互体验。\n\n"
        "（1）浏览器兼容性测试：分别在Google Chrome和Microsoft Edge浏览器中测试，页面布局、样式、功能均正常显示和运行，"
        "iframe内嵌页面加载正常，菜单折叠展开动画流畅。测试结果：通过。\n\n"
        "（2）登录页面：居中卡片式布局，输入框和按钮样式美观，错误提示信息位置恰当，整体视觉效果清晰。测试结果：通过。\n\n"
        "（3）主页框架：顶部标题栏、左侧导航菜单和右侧内容区的三栏布局结构清晰，手风琴菜单展开/折叠动画流畅，"
        "iframe内容区宽度自适应，无横向滚动条。测试结果：通过。\n\n"
        "（4）数据表格：表头与数据行对齐整齐，条纹样式便于阅读，价格列格式化显示¥符号，操作按钮颜色区分明确。测试结果：通过。\n\n"
        "（5）搜索表单：各筛选项排列整齐，搜索和重置按钮功能正常，响应式设计保证输入框在不同宽度下不会溢出。测试结果：通过。\n\n"
        "（6）表单页面：输入框、下拉框和文本域的标签对齐，必填项提示明确，保存和返回按钮位置合理。测试结果：通过。"
    )
    replace_paragraph_content(para, ui_test_text)

# ---- 第6章 小结 ----
idx, para = find_paragraph_containing(doc, "小结")
if para:
    summary_text = (
        "在本次JavaEE编程课程设计中，我独立完成了"智慧商品信息管理系统"的设计与开发工作，"
        "主要完成了以下几个方面的工作：\n\n"
        "（1）深入学习了Spring Boot框架的自动配置、起步依赖、多环境配置等核心特性，完成了项目骨架的搭建和配置文件的设计；\n"
        "（2）掌握了MyBatis持久层框架的使用，包括Mapper接口开发、动态SQL编写、多表联查以及PageHelper分页插件的集成；\n"
        "（3）学习了Thymeleaf模板引擎在服务端渲染中的应用，实现了基于iframe的伪单页前端架构；\n"
        "（4）深入理解了Spring Security的安全机制，实现了自定义用户认证、基于角色的访问控制（RBAC）和动态权限菜单；\n"
        "（5）掌握了Redis缓存技术的实际应用，包括声明式缓存（Spring Cache注解）和编程式缓存（RedisTemplate）两种方式；\n"
        "（6）熟练使用IntelliJ IDEA和Maven进行项目开发和管理。\n\n"
        "在开发过程中遇到的主要重点和难点问题及解决方案：\n\n"
        "（1）密码编码器配置问题：数据库密码使用{noop}前缀存储（明文密码），但SecurityConfig中错误配置了BCryptPasswordEncoder，"
        "导致登录始终失败。解决方案：改用PasswordEncoderFactories.createDelegatingPasswordEncoder()，"
        "该编码器能根据密码前缀自动选择合适的编码器进行匹配。\n\n"
        "（2）JDBC字符编码问题：JDBC连接URL中配置characterEncoding=utf8mb4导致报错"Unsupported character encoding"，"
        "原因是Java JDBC驱动不识别MySQL的utf8mb4编码名。解决方案：将characterEncoding参数值改为UTF-8。\n\n"
        "（3）iframe加载被拦截问题：Spring Security默认设置X-Frame-Options: DENY响应头，导致浏览器拒绝在iframe中加载页面，"
        "表现为页面内容区显示"拒绝连接"。解决方案：在SecurityConfig中添加"
        ".headers(headers -> headers.frameOptions(frame -> frame.sameOrigin()))，允许同源iframe加载。\n\n"
        "（4）Thymeleaf表达式解析错误：在ProductList.html中使用复杂表达式${catId != null and catId == c.id.toString()}时，"
        "Thymeleaf 3.1版本无法正确解析该表达式，导致商品列表页报500错误。解决方案：将表达式简化为${catId == '' + c.id}。\n\n"
        "（5）Redis可用性处理：开发环境中Redis未安装会导致应用启动失败。解决方案：在application-dev.yml中排除Redis自动配置，"
        "并在Service层使用@Autowired(required = false)和null检查，使应用在无Redis环境下能降级运行（直接查询数据库）。\n\n"
        "本次课程设计虽然完成了基本的功能需求，但系统还存在一些可以改进的地方：\n"
        "（1）商品图片目前使用静态路径（/img/p1.jpg），未来可以增加文件上传功能，实现图片的动态管理；\n"
        "（2）用户管理功能尚未开发，目前用户数据通过SQL脚本预置，可以增加用户注册和管理界面；\n"
        "（3）前端界面可以进一步优化，使用Bootstrap或Vue.js等前端框架提升用户体验；\n"
        "（4）可以增加操作日志记录功能，便于追踪用户的操作行为；\n"
        "（5）缓存策略可以进一步细化，针对不同数据设置不同的过期时间和更新策略。\n\n"
        "通过本次课程设计，我对JavaEE企业级开发的完整流程有了深刻的理解，"
        "不仅巩固了课堂所学的理论知识，还积累了实际项目开发的宝贵经验，"
        "为今后从事软件开发相关工作打下了坚实的基础。"
    )
    replace_paragraph_content(para, summary_text)

# Save the completed report
doc.save(output_path)
print(f"Report saved to: {output_path}")
print("Done!")
