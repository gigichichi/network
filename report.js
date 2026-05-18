const fs = require("fs");
const path = require("path");
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  HeadingLevel,
  AlignmentType,
  BorderStyle,
  WidthType,
  ShadingType,
  PageBreak,
  TableOfContents,
  Header,
  Footer,
  PageNumber,
  NumberFormat,
  Style,
} = require("docx");

// ============================================================
// 数据定义
// ============================================================

const MODULE_LABELS = {
  announcement: "公告管理",
  info: "信息管理",
  message: "站内短信",
  personnel: "人员管理",
  department: "部门管理",
  position: "职位管理",
  permission: "权限管理",
  document: "公文管理",
  finance: "财务管理",
  backup: "数据备份",
};

const TABLES = [
  {
    name: "departments",
    label: "部门表",
    desc: "存储单位部门结构，支持自关联实现层级关系",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["name", "VARCHAR(120)", "部门名称，非空"],
      ["parent_id", "INTEGER", "上级部门ID，自关联外键，可空"],
    ],
  },
  {
    name: "positions",
    label: "职位表",
    desc: "存储职位信息",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["name", "VARCHAR(120)", "职位名称，非空"],
    ],
  },
  {
    name: "users",
    label: "用户表",
    desc: "系统用户，关联部门和职位",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["username", "VARCHAR(80)", "登录名，唯一，非空"],
      ["password_hash", "VARCHAR(256)", "密码哈希（Werkzeug），非空"],
      ["real_name", "VARCHAR(80)", "真实姓名"],
      ["phone", "VARCHAR(40)", "联系电话"],
      ["is_admin", "BOOLEAN", "是否超级管理员，默认否"],
      ["department_id", "INTEGER", "外键 → departments.id"],
      ["position_id", "INTEGER", "外键 → positions.id"],
    ],
  },
  {
    name: "module_permissions",
    label: "模块权限表",
    desc: "按职位配置各模块的读/写权限",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["position_id", "INTEGER", "外键 → positions.id"],
      ["module_key", "VARCHAR(64)", "模块标识（如 announcement）"],
      ["can_read", "BOOLEAN", "可读"],
      ["can_write", "BOOLEAN", "可写"],
    ],
  },
  {
    name: "announcements",
    label: "公告表",
    desc: "系统公告信息",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["title", "VARCHAR(200)", "公告标题，非空"],
      ["body", "TEXT", "正文内容"],
      ["author_id", "INTEGER", "外键 → users.id"],
      ["created_at", "DATETIME", "发布时间"],
    ],
  },
  {
    name: "info_posts",
    label: "信息发布表",
    desc: "内部信息发布，支持保密标记",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["title", "VARCHAR(200)", "标题，非空"],
      ["body", "TEXT", "正文"],
      ["author_id", "INTEGER", "外键 → users.id"],
      ["is_confidential", "BOOLEAN", "是否保密"],
      ["created_at", "DATETIME", "发布时间"],
    ],
  },
  {
    name: "info_viewers",
    label: "信息可见人表",
    desc: "保密信息的指定可见人",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["post_id", "INTEGER", "外键 → info_posts.id"],
      ["user_id", "INTEGER", "外键 → users.id"],
    ],
  },
  {
    name: "messages",
    label: "站内短信表",
    desc: "用户间一对一消息",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["sender_id", "INTEGER", "外键 → users.id（发送人）"],
      ["receiver_id", "INTEGER", "外键 → users.id（接收人）"],
      ["body", "TEXT", "消息内容，非空"],
      ["created_at", "DATETIME", "发送时间"],
      ["is_read", "BOOLEAN", "是否已读"],
    ],
  },
  {
    name: "documents",
    label: "公文表",
    desc: "上传的办公文档管理",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["title", "VARCHAR(200)", "公文标题，非空"],
      ["filename", "VARCHAR(260)", "服务器存储文件名"],
      ["uploader_id", "INTEGER", "外键 → users.id"],
      ["is_confidential", "BOOLEAN", "是否保密"],
      ["created_at", "DATETIME", "上传时间"],
    ],
  },
  {
    name: "document_viewers",
    label: "公文可见人表",
    desc: "保密公文的指定可见人",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["document_id", "INTEGER", "外键 → documents.id"],
      ["user_id", "INTEGER", "外键 → users.id"],
    ],
  },
  {
    name: "finance_entries",
    label: "财务记录表",
    desc: "财务收支记录",
    fields: [
      ["id", "INTEGER", "主键，自增"],
      ["item_name", "VARCHAR(120)", "项目名称，非空"],
      ["amount", "FLOAT", "金额"],
      ["category", "VARCHAR(80)", "分类"],
      ["entry_date", "DATE", "记账日期"],
      ["note", "VARCHAR(500)", "备注"],
      ["created_by", "INTEGER", "外键 → users.id"],
    ],
  },
];

// ============================================================
// 样式辅助
// ============================================================

const FONT = "Microsoft YaHei";
const FONT_SIZE_TITLE = 44; // 封面标题
const FONT_SIZE_H1 = 32; // 一级标题
const FONT_SIZE_H2 = 26; // 二级标题
const FONT_SIZE_H3 = 22; // 三级标题
const FONT_SIZE_BODY = 21; // 正文（半号 = 10.5pt）
const FONT_SIZE_SMALL = 18; // 小字
const FONT_SIZE_TABLE = 20; // 表格正文

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 200 },
    children: [new TextRun({ text, font: FONT, size: FONT_SIZE_H1, bold: true })],
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 160 },
    children: [new TextRun({ text, font: FONT, size: FONT_SIZE_H2, bold: true })],
  });
}

function heading3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 200, after: 120 },
    children: [new TextRun({ text, font: FONT, size: FONT_SIZE_H3, bold: true })],
  });
}

function para(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 120, line: 360 },
    indent: opts.indent ? { firstLine: 440 } : undefined,
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: [
      new TextRun({
        text,
        font: FONT,
        size: opts.size || FONT_SIZE_BODY,
        bold: opts.bold || false,
        color: opts.color || "333333",
      }),
    ],
  });
}

function emptyPara() {
  return new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text: "" })] });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function cell(text, opts = {}) {
  return new TableCell({
    width: opts.width ? { size: opts.width, type: WidthType.PERCENTAGE } : undefined,
    shading: opts.shading ? { type: ShadingType.SOLID, color: opts.shading } : undefined,
    borders: {
      top: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
      bottom: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
      left: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
      right: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
    },
    verticalAlign: "center",
    children: [
      new Paragraph({
        alignment: opts.align || AlignmentType.LEFT,
        spacing: { before: 60, after: 60 },
        children: [
          new TextRun({
            text: String(text),
            font: FONT,
            size: opts.size || FONT_SIZE_TABLE,
            bold: opts.bold || false,
            color: opts.color || "333333",
          }),
        ],
      }),
    ],
  });
}

// ============================================================
// 封面
// ============================================================

function buildCover() {
  return [
    emptyPara(),
    emptyPara(),
    emptyPara(),
    emptyPara(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [
        new TextRun({
          text: "简易网上办公系统",
          font: FONT,
          size: FONT_SIZE_TITLE,
          bold: true,
          color: "1a1a1a",
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 },
      children: [
        new TextRun({
          text: "项目设计报告",
          font: FONT,
          size: 32,
          color: "555555",
        }),
      ],
    }),
    emptyPara(),
    emptyPara(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: "基于 Flask + SQLAlchemy + SQLite 的办公自动化系统",
          font: FONT,
          size: FONT_SIZE_BODY,
          color: "777777",
        }),
      ],
    }),
    emptyPara(),
    emptyPara(),
    emptyPara(),
    emptyPara(),
    emptyPara(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: new Date().toISOString().slice(0, 10),
          font: FONT,
          size: FONT_SIZE_BODY,
          color: "999999",
        }),
      ],
    }),
    pageBreak(),
  ];
}

// ============================================================
// 项目简介
// ============================================================

function buildOverview() {
  return [
    heading1("一、项目简介"),
    heading2("1.1 项目背景"),
    para(
      "随着信息化建设的不断深入，传统纸质办公模式已无法满足现代组织高效协同的需求。" +
        "本项目旨在开发一套轻量级的网上办公系统，覆盖日常办公中的公告发布、信息管理、站内沟通、" +
        "人员管理、权限控制、公文流转及财务记录等核心场景，为小型团队或教学演示提供完整的信息化解决方案。"
    ),
    heading2("1.2 技术栈"),
    para("后端框架：Flask 3.0.3（Python Web 微框架）"),
    para("ORM 框架：Flask-SQLAlchemy 3.1.1"),
    para("数据库：SQLite（office.db），轻量级文件数据库"),
    para("密码加密：Werkzeug Security（generate_password_hash / check_password_hash）"),
    para("前端渲染：Jinja2 模板引擎（15 个 HTML 模板）"),
    para("文件存储：本地磁盘（uploads 目录）"),
    heading2("1.3 功能模块总览"),
    para("系统共包含 10 个功能模块："),
    ...Object.entries(MODULE_LABELS).map(
      ([key, label]) => para(`${label}（${key}）`, { indent: true })
    ),
  ];
}

// ============================================================
// 需求分析
// ============================================================

function buildRequirements() {
  return [
    pageBreak(),
    heading1("二、需求分析"),
    heading2("2.1 用户角色"),
    para("系统定义三种角色层级："),
    para("（1）超级管理员（is_admin=True）：拥有全部模块的完全访问权限，不受权限矩阵约束。"),
    para(
      "（2）普通用户（按职位授权）：通过职位关联的模块权限表（module_permissions）控制" +
        "每个模块的读/写权限，权限矩阵由管理员配置。"
    ),
    para("（3）未登录用户：仅可访问登录页面，其他操作均重定向至登录页。"),

    heading2("2.2 功能需求"),
    heading3("2.2.1 公告管理"),
    para("管理员或有写权限的用户可发布、删除公告。公告按时间倒序展示，所有有读权限的用户可见。"),

    heading3("2.2.2 信息管理"),
    para("支持发布内部信息，可标记为\"保密\"并指定可见人员。保密信息仅作者、管理员和指定的可见用户可查看。"),

    heading3("2.2.3 站内短信"),
    para("支持用户间一对一发送消息，可群发至多个收件人。收件箱和发件箱分离显示，支持标记已读。"),

    heading3("2.2.4 人员管理"),
    para("管理员可添加系统用户，设定用户名、密码、真实姓名、电话、所属部门、职位及管理员身份。"),

    heading3("2.2.5 部门与职位管理"),
    para("支持部门的增删（部门表支持 parent_id 自关联实现层级结构），支持职位的增删。"),

    heading3("2.2.6 权限管理"),
    para("按职位配置十个模块的读/写权限，形成权限矩阵。管理员可一键保存整个权限配置。"),

    heading3("2.2.7 公文管理"),
    para("支持上传各类办公文档（doc/docx/xls/xlsx/pdf/txt/ppt/pptx），可标记保密并指定可见人员。支持下载。"),

    heading3("2.2.8 财务管理"),
    para("记录收支项目，包含名称、金额、分类、日期和备注。支持按关键词和分类筛选，自动统计合计金额。"),

    heading3("2.2.9 数据备份"),
    para("管理员可将 SQLite 数据库文件复制备份，支持下载历史备份文件。"),

    heading3("2.2.10 工作流"),
    para("预留的工作流页面，当前为静态展示。"),

    heading2("2.3 非功能需求"),
    para("安全性：密码使用 Werkzeug 哈希加密存储，不保存明文。所有路由均通过 login_required 装饰器校验登录态。"),
    para("文件安全：上传文件扩展名校验白名单（仅允许办公格式），文件名经 secure_filename 处理防止路径穿越。"),
    para("权限控制：user_can() 函数结合职位权限矩阵进行细粒度模块级权限校验。"),
    para("数据一致性：使用 SQLAlchemy ORM 事务管理（db.session.commit / flush）。"),
    para("可用性：Bootstrap 风格前端界面，响应式布局，15 个模板统一继承 base.html。"),
  ];
}

// ============================================================
// 数据库设计
// ============================================================

function buildTableHeader() {
  return new TableRow({
    tableHeader: true,
    children: [
      cell("字段名", { width: 22, bold: true, shading: "2b579a", color: "ffffff", size: FONT_SIZE_TABLE }),
      cell("类型", { width: 20, bold: true, shading: "2b579a", color: "ffffff", size: FONT_SIZE_TABLE }),
      cell("说明", { width: 58, bold: true, shading: "2b579a", color: "ffffff", size: FONT_SIZE_TABLE }),
    ],
  });
}

function buildTableRows(fields) {
  return fields.map(
    (row, i) =>
      new TableRow({
        children: row.map((text, j) =>
          cell(text, {
            width: j === 0 ? 22 : j === 1 ? 20 : 58,
            shading: i % 2 === 1 ? "f5f5f5" : undefined,
          })
        ),
      })
  );
}

function buildDatabase() {
  const sections = [pageBreak(), heading1("三、数据库设计")];

  sections.push(heading2("3.1 数据库选型"));
  sections.push(
    para(
      "本系统采用 SQLite 作为数据库引擎，数据库文件为 office.db。SQLite 是轻量级的嵌入式关系数据库，" +
        "无需独立服务进程，部署简单，特别适合小型应用和教学演示场景。使用 SQLAlchemy ORM 进行数据库操作，" +
        "屏蔽底层 SQL 差异，提高开发效率和代码可维护性。"
    )
  );

  sections.push(heading2("3.2 E-R 模型"));
  sections.push(
    para(
      "核心实体关系：Department（部门）1:N User（用户）N:1 Position（职位）；" +
        "Position 1:N ModulePermission（模块权限）；User 1:N Announcement / InfoPost / Message / Document / FinanceEntry；" +
        "InfoPost N:M User（通过 InfoViewer 关联保密可见人）；Document N:M User（通过 DocumentViewer 关联保密可见人）。"
    )
  );

  sections.push(heading2("3.3 数据表详细设计"));
  sections.push(para(`系统共包含 ${TABLES.length} 张数据表，以下逐一说明。`));

  TABLES.forEach((t) => {
    sections.push(heading3(`3.3.${TABLES.indexOf(t) + 1} ${t.label}（${t.name}）`));
    sections.push(para(t.desc));
    sections.push(emptyPara());
    sections.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [buildTableHeader(), ...buildTableRows(t.fields)],
      })
    );
    sections.push(emptyPara());
  });

  sections.push(heading2("3.4 数据库初始化"));
  sections.push(
    para(
      "应用启动时自动调用 db.create_all() 建表，随后执行 seed() 函数写入种子数据：" +
        "教务处和学生处两个部门、科员和科长两个职位、" +
        "admin（管理员，密码 admin123）和 zhang（张三，密码 123456）两个用户、" +
        "按职位预设的完整权限矩阵，以及一条示例公告和一条示例消息。"
    )
  );

  return sections;
}

// ============================================================
// 设计总结
// ============================================================

function buildSummary() {
  return [
    pageBreak(),
    heading1("四、设计总结"),
    heading2("4.1 架构设计"),
    para(
      "系统采用经典的 MVC 分层架构：Model 层由 models.py 中 11 个 SQLAlchemy 模型类构成，" +
        "定义了完整的数据结构和关系映射；View 层由 templates 目录下 15 个 Jinja2 模板文件实现，" +
        "统一继承 base.html 提供一致的导航和样式；Controller 层由 app.py 中的路由函数实现，" +
        "处理 HTTP 请求、权限校验、业务逻辑和响应渲染。"
    ),
    heading2("4.2 权限设计"),
    para(
      "权限模型采用 RBAC（基于角色的访问控制）的简化版本：以职位（Position）为权限载体，" +
        "通过 ModulePermission 表为每个职位配置各模块的读/写权限。超级管理员角色（is_admin 字段）" +
        "绕过所有权限检查。路由层通过 login_required 确保认证，user_can() 函数确保模块级授权。"
    ),
    heading2("4.3 保密信息设计"),
    para(
      "公告和信息发布均支持\"保密\"标记。保密内容通过独立的关联表（InfoViewer / DocumentViewer）" +
        "建立 N:M 关系，指定可见用户。查询时服务端过滤：公开内容全员可见，保密内容仅作者、管理员和指定可见人可访问。" +
        "该设计将访问控制的粒度从模块级细化到记录级。"
    ),
    heading2("4.4 安全措施"),
    para("密码存储：使用 Werkzeug 的 generate_password_hash 进行哈希，不可逆。"),
    para("会话管理：基于 Flask Session（SECRET_KEY 签名 Cookie），登出时清除全部会话数据。"),
    para("文件上传：扩展名白名单机制，允许格式：.doc/.docx/.xls/.xlsx/.pdf/.txt/.ppt/.pptx。"),
    para("文件名安全：使用 Werkzeug secure_filename 过滤非法字符，防止路径穿越攻击。"),
    para("文件大小限制：MAX_CONTENT_LENGTH = 16MB。"),
    para("备份下载：白名单检查文件名前缀，防止目录穿越。"),

    heading2("4.5 技术特点"),
    para("零配置启动：SQLite 免安装，db.create_all() 自动建表，seed() 自动写入演示数据。"),
    para("装饰器模式：login_required 复用登录校验逻辑，user_can() 封装权限判断。"),
    para("上下文注入：@app.context_processor 向所有模板注入 current_user、unread_messages 等全局变量。"),
    para("RESTful 风格：GET 展示页面，POST 执行操作，DELETE 通过 POST 模拟。"),

    heading2("4.6 不足与改进方向"),
    para("（1）当前为单机文件数据库，多用户并发场景建议迁移至 MySQL/PostgreSQL。"),
    para("（2）权限模型可扩展为完整的 RBAC（用户→角色→权限），支持更灵活的授权组合。"),
    para("（3）缺少操作日志和审计功能。"),
    para("（4）财务模块可增加图表统计、导出 Excel 等功能。"),
    para("（5）工作流模块尚未实现实质功能，可作为后续开发重点。"),
  ];
}

// ============================================================
// 参考资料
// ============================================================

function buildReferences() {
  return [
    pageBreak(),
    heading1("五、参考资料"),
    para("[1] Flask 官方文档. https://flask.palletsprojects.com/", { indent: true }),
    para("[2] Flask-SQLAlchemy 官方文档. https://flask-sqlalchemy.palletsprojects.com/", { indent: true }),
    para("[3] Werkzeug 安全工具文档. https://werkzeug.palletsprojects.com/en/3.0.x/utils/", { indent: true }),
    para("[4] SQLAlchemy ORM 文档. https://docs.sqlalchemy.org/", { indent: true }),
    para("[5] SQLite 官方文档. https://www.sqlite.org/docs.html", { indent: true }),
    para("[6] Jinja2 模板引擎文档. https://jinja.palletsprojects.com/", { indent: true }),
    para("[7] Bootstrap 前端框架. https://getbootstrap.com/", { indent: true }),
    para("[8] Python 官方文档. https://docs.python.org/zh-cn/3/", { indent: true }),
  ];
}

// ============================================================
// 页眉页脚
// ============================================================

const defaultHeader = new Header({
  children: [
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 0 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 1, color: "cccccc" } },
      children: [
        new TextRun({
          text: "简易网上办公系统 · 项目设计报告",
          font: FONT,
          size: FONT_SIZE_SMALL,
          color: "999999",
          italics: true,
        }),
      ],
    }),
  ],
});

const defaultFooter = new Footer({
  children: [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0 },
      border: { top: { style: BorderStyle.SINGLE, size: 1, color: "cccccc" } },
      children: [
        new TextRun({
          text: "第 ",
          font: FONT,
          size: FONT_SIZE_SMALL,
          color: "999999",
        }),
        new TextRun({
          children: [PageNumber.TOTAL_PAGES],
          font: FONT,
          size: FONT_SIZE_SMALL,
          color: "999999",
        }),
        new TextRun({
          text: " 页 / 共 ",
          font: FONT,
          size: FONT_SIZE_SMALL,
          color: "999999",
        }),
        new TextRun({
          children: [PageNumber.CURRENT],
          font: FONT,
          size: FONT_SIZE_SMALL,
          color: "999999",
        }),
        new TextRun({
          text: " 页",
          font: FONT,
          size: FONT_SIZE_SMALL,
          color: "999999",
        }),
      ],
    }),
  ],
});

// ============================================================
// 组装文档
// ============================================================

async function main() {
  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: FONT, size: FONT_SIZE_BODY },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
          },
        },
        headers: { default: defaultHeader },
        footers: { default: defaultFooter },
        children: [
          ...buildCover(),
          ...buildOverview(),
          ...buildRequirements(),
          ...buildDatabase(),
          ...buildSummary(),
          ...buildReferences(),
        ],
      },
    ],
  });

  const outPath = path.join(__dirname, "项目设计报告.docx");
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outPath, buffer);
  console.log("报告已生成：" + outPath);
}

main().catch((err) => {
  console.error("生成失败：", err);
  process.exit(1);
});
