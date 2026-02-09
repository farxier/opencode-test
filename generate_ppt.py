#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成《构建分布式系统 - 架构师深度技术指南》PPT
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import nsmap
from pptx.oxml import parse_xml
import sys

# 设置颜色主题
COLORS = {
    'primary': RGBColor(0x1E, 0x3A, 0x5F),      # 深蓝
    'secondary': RGBColor(0x2E, 0x5C, 0x8A),    # 中蓝
    'accent': RGBColor(0xFF, 0x6B, 0x35),       # 橙色强调
    'light': RGBColor(0xF5, 0xF7, 0xFA),        # 浅灰背景
    'text_dark': RGBColor(0x2D, 0x37, 0x41),    # 深色文字
    'text_light': RGBColor(0xFF, 0xFF, 0xFF),   # 浅色文字
}

def set_slide_background(slide, color):
    """设置幻灯片背景色"""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_title_slide(prs, title, subtitle=""):
    """添加标题幻灯片"""
    slide_layout = prs.slide_layouts[0]  # Title slide layout
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, COLORS['primary'])
    
    # 设置标题
    title_box = slide.shapes.title
    title_box.text = title
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = COLORS['text_light']
    title_para.alignment = PP_ALIGN.CENTER
    
    # 设置副标题
    if subtitle:
        subtitle_box = slide.placeholders[1]
        subtitle_box.text = subtitle
        subtitle_frame = subtitle_box.text_frame
        subtitle_para = subtitle_frame.paragraphs[0]
        subtitle_para.font.size = Pt(24)
        subtitle_para.font.color.rgb = COLORS['text_light']
        subtitle_para.alignment = PP_ALIGN.CENTER
    
    return slide

def add_content_slide(prs, title, content_items, subtitle=""):
    """添加内容幻灯片"""
    slide_layout = prs.slide_layouts[1]  # Title and content layout
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, COLORS['light'])
    
    # 设置标题
    title_box = slide.shapes.title
    title_box.text = title
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = COLORS['primary']
    
    # 设置内容
    body_shape = slide.placeholders[1]
    tf = body_shape.text_frame
    tf.clear()
    
    for i, item in enumerate(content_items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        
        p.text = item
        p.font.size = Pt(18)
        p.font.color.rgb = COLORS['text_dark']
        p.level = 0
        p.space_after = Pt(12)
    
    return slide

def add_code_slide(prs, title, code_content, subtitle=""):
    """添加代码示例幻灯片"""
    slide_layout = prs.slide_layouts[5]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, COLORS['light'])
    
    # 添加标题
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(0.3), Inches(9), Inches(0.8)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = COLORS['primary']
    
    # 添加代码框
    code_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(1.2), Inches(9), Inches(5.5)
    )
    tf = code_box.text_frame
    tf.word_wrap = True
    
    # 设置代码样式
    p = tf.paragraphs[0]
    p.text = code_content[:3000] if len(code_content) > 3000 else code_content  # 限制长度
    p.font.size = Pt(11)
    p.font.name = "Consolas"
    p.font.color.rgb = RGBColor(0x2D, 0x2D, 0x2D)
    
    # 添加代码背景
    code_bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.4), Inches(1.1), Inches(9.2), Inches(5.7)
    )
    code_bg.fill.solid()
    code_bg.fill.fore_color.rgb = RGBColor(0xF0, 0xF0, 0xF0)
    code_bg.line.fill.background()
    
    # 将背景移到最底层
    slide.shapes._spTree.remove(code_bg._element)
    slide.shapes._spTree.insert(2, code_bg._element)
    
    return slide

def add_section_slide(prs, title):
    """添加章节标题幻灯片"""
    slide_layout = prs.slide_layouts[5]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, COLORS['secondary'])
    
    # 添加标题
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(2.5), Inches(9), Inches(2)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(48)
    p.font.bold = True
    p.font.color.rgb = COLORS['text_light']
    p.alignment = PP_ALIGN.CENTER
    
    return slide

def create_presentation():
    """创建完整的演示文稿"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # 封面
    add_title_slide(
        prs,
        "构建分布式系统",
        "架构师深度技术指南\n\nDistributed Systems Architecture\nfor Senior Architects"
    )
    
    # 目录
    add_content_slide(prs, "目录", [
        "第1部分：分布式系统基础理论（8章）",
        "  • CAP定理、一致性模型、分布式事务、共识算法",
        "",
        "第2部分：核心架构模式（10章）",
        "  • 微服务、API Gateway、Service Mesh、CQRS、Saga",
        "",
        "第3部分：技术实现与最佳实践（8章）",
        "  • K8s、监控、熔断器、限流、安全、CI/CD",
        "",
        "第4部分：实战案例分析（6章）",
        "  • Netflix、Google Spanner、DynamoDB、阿里、微信、金融系统",
        "",
        "第5部分：未来趋势与挑战（3章）",
        "  • Serverless、边缘计算、Web3.0"
    ])
    
    # 第1部分：分布式系统基础理论
    add_section_slide(prs, "第1部分：分布式系统基础理论")
    
    # Slide 1
    add_content_slide(prs, "Slide 1: CAP定理深度解析与PACELC扩展", [
        "CAP定理核心概念",
        "  • 一致性 (Consistency): 所有节点同时看到相同数据",
        "  • 可用性 (Availability)：系统保持可操作状态",
        "  • 分区容错性 (Partition Tolerance)：网络分区时系统继续运行",
        "",
        "PACELC扩展定理",
        "  • PA/EL：无分区时的性能/延迟权衡",
        "  • PC/EC：有分区时的一致性/可用性权衡",
        "",
        "架构选择矩阵",
        "  • 金融系统：CP（强一致性）",
        "  • 社交网络：AP（高可用性）",
        "  • 配置中心：AP（可用性优先）"
    ])
    
    # Slide 2
    add_content_slide(prs, "Slide 2: 一致性模型深度分析", [
        "强一致性模型",
        "  • 线性一致性 (Linearizability)：操作原子性，按实时顺序执行",
        "  • 顺序一致性 (Sequential Consistency)：相同操作顺序，不保证实时",
        "",
        "弱一致性模型",
        "  • 最终一致性 (Eventual Consistency)：更新最终到达所有节点",
        "  • 因果一致性 (Causal Consistency)：因果关系操作保持顺序",
        "",
        "一致性级别对比",
        "  • 强一致性：高延迟、低可用、高复杂度 → 金融交易",
        "  • 因果一致性：低延迟、高可用、中复杂度 → 社交网络",
        "  • 最终一致性：最低延迟、最高可用、低复杂度 → CDN缓存"
    ])
    
    # Slide 3
    add_content_slide(prs, "Slide 3: 分布式事务深度解析", [
        "两阶段提交 (2PC)",
        "  • 阶段1：准备阶段，协调者询问所有参与者",
        "  • 阶段2：提交阶段，全部同意则提交，否则回滚",
        "  • 问题：阻塞协议、单点故障、数据不一致风险",
        "",
        "三阶段提交 (3PC)",
        "  • 改进：增加预提交阶段，减少阻塞时间",
        "  • 超时机制：参与者可以自主决策",
        "",
        "Saga模式（推荐）",
        "  • 长事务拆分为本地事务序列",
        "  • 失败时执行补偿操作",
        "  • 编排式 vs 协作式"
    ])
    
    # Slide 4
    add_content_slide(prs, "Slide 4: 共识算法：Raft vs Paxos vs PBFT", [
        "Raft算法",
        "  • 领导者选举、日志复制、安全性",
        "  • 易于理解，广泛应用的实现",
        "  • etcd、Consul底层算法",
        "",
        "Paxos算法",
        "  • 理论基石，Multi-Paxos优化",
        "  • 实现复杂，容错性理论最优",
        "",
        "PBFT (拜占庭容错)",
        "  • 容忍1/3恶意节点",
        "  • 三阶段协议：Pre-prepare、Prepare、Commit",
        "  • 区块链、联盟链常用",
        "",
        "对比：Raft适合通用系统，PBFT适合高安全场景"
    ])
    
    # Slide 5
    add_content_slide(prs, "Slide 5: 时钟同步与向量时钟", [
        "物理时钟同步",
        "  • NTP协议原理与局限性",
        "  • 时钟漂移问题：石英晶体漂移率10^-6到10^-8",
        "",
        "逻辑时钟",
        "  • Lamport时钟：偏序关系，确定事件先后顺序",
        "  • 向量时钟：全序关系，检测并发事件",
        "",
        "混合逻辑时钟 (HLC)",
        "  • 结合物理时间和逻辑时间",
        "  • 用于分布式事务排序",
        "  • CockroachDB、Spanner使用",
        "",
        "应用场景：因果一致性、分布式快照、死锁检测"
    ])
    
    # Slide 6
    add_content_slide(prs, "Slide 6: 容错理论与拜占庭容错", [
        "故障模型分类",
        "  • 崩溃故障 (Crash)：节点突然停止",
        "  • 遗漏故障 (Omission)：丢失部分消息",
        "  • 时序故障 (Timing)：响应超时",
        "  • 拜占庭故障 (Byzantine)：发送任意错误消息",
        "",
        "容错策略",
        "  • 崩溃容错：(N-1)/2节点，O(N)通信复杂度",
        "  • 拜占庭容错：(N-1)/3节点，O(N²)通信复杂度",
        "",
        "实践案例",
        "  • ZooKeeper Zab协议",
        "  • 区块链PBFT共识",
        "  • 自稳定系统传感器网络"
    ])
    
    # Slide 7
    add_content_slide(prs, "Slide 7: 网络分区处理策略", [
        "分区类型",
        "  • 桥式分区：部分节点无法通信",
        "  • 割裂式分区：完全分裂为独立子网",
        "",
        "分区检测",
        "  • SWIM协议：Gossip-based成员管理",
        "  • 直接Ping + 间接Ping机制",
        "",
        "恢复策略",
        "  • 主从切换 (Failover)",
        "  • 多主模式 (Multi-Master)",
        "  • 冲突解决与数据同步",
        "",
        "CAP权衡实战",
        "  • CP系统：ZooKeeper、etcd",
        "  • AP系统：Cassandra、DynamoDB"
    ])
    
    # Slide 8
    add_content_slide(prs, "Slide 8: 负载均衡算法对比", [
        "静态算法",
        "  • 轮询 (Round Robin)：均匀分配",
        "  • 加权轮询：按权重分配",
        "  • 随机 (Random)：简单但可能不均",
        "  • 一致性哈希：缓存系统首选",
        "",
        "动态算法",
        "  • 最少连接 (Least Connections)：考虑连接数",
        "  • 最少响应时间：考虑性能",
        "  • 自适应：基于机器学习预测",
        "",
        "性能对比",
        "  • 轮询：O(1)时间，适合无状态",
        "  • 一致性哈希：O(log n)，适合缓存",
        "  • 最少连接：O(n)，适合长连接"
    ])
    
    # 第2部分：核心架构模式
    add_section_slide(prs, "第2部分：核心架构模式")
    
    # Slide 9
    add_content_slide(prs, "Slide 9: 微服务架构演进路径", [
        "单体架构阶段",
        "  • 所有功能在一个部署单元",
        "  • 扩展困难，耦合严重",
        "",
        "垂直拆分阶段",
        "  • 按业务领域拆分",
        "  • 共享数据库",
        "",
        "微服务架构",
        "  • 独立部署、独立扩展",
        "  • 数据库隔离",
        "  • 事件驱动通信",
        "",
        "演进策略",
        "  • 绞杀者模式 (Strangler Fig)",
        "  • 逐步迁移，平滑过渡"
    ])
    
    # Slide 10
    add_content_slide(prs, "Slide 10: API Gateway模式与BFF模式", [
        "API Gateway核心功能",
        "  • 统一入口：认证、限流、路由",
        "  • 协议转换：HTTP/gRPC/GraphQL",
        "  • 请求聚合：减少客户端调用",
        "",
        "BFF模式 (Backend for Frontend)",
        "  • 为不同客户端定制API",
        "  • Mobile BFF、Web BFF、Desktop BFF",
        "  • 数据裁剪与聚合",
        "",
        "技术选型",
        "  • Kong：功能丰富，插件生态",
        "  • Spring Cloud Gateway：Spring生态",
        "  • Envoy：高性能，Service Mesh"
    ])
    
    # Slide 11
    add_content_slide(prs, "Slide 11: Service Mesh架构深度解析", [
        "Sidecar模式",
        "  • 应用容器 + Sidecar代理",
        "  • 通信、发现、安全、监控",
        "",
        "Istio架构",
        "  • Pilot：服务发现、流量管理",
        "  • Citadel：证书管理、mTLS",
        "  • Galley：配置验证",
        "  • Envoy：数据平面代理",
        "",
        "核心能力",
        "  • 金丝雀发布、A/B测试",
        "  • 熔断、超时、重试",
        "  • 零信任安全",
        "",
        "性能考量：增加2-4ms延迟"
    ])
    
    # Slide 12
    add_content_slide(prs, "Slide 12: CQRS与事件溯源模式", [
        "CQRS (Command Query Responsibility Segregation)",
        "  • 读写分离：独立模型、独立存储",
        "  • 读模型：去规范化、查询优化",
        "  • 写模型：领域实体、业务规则",
        "",
        "事件溯源 (Event Sourcing)",
        "  • 状态由事件序列重建",
        "  • 审计追踪、时间旅行",
        "  • 事件存储 + 投影 (Projection)",
        "",
        "结合使用",
        "  • 命令端使用事件溯源",
        "  • 查询端使用投影更新",
        "  • 最终一致性读取"
    ])
    
    # Slide 13
    add_content_slide(prs, "Slide 13: Saga分布式事务模式", [
        "Saga概念",
        "  • 长事务分解为本地事务序列",
        "  • 每个事务有对应补偿操作",
        "  • 最终一致性保证",
        "",
        "编排式 (Orchestration)",
        "  • 中央协调器管理流程",
        "  • 适合复杂业务流程",
        "  • 单点协调器风险",
        "",
        "协作式 (Choreography)",
        "  • 事件驱动，无中央协调",
        "  • 松耦合，自治服务",
        "  • 流程可视化困难",
        "",
        "实践框架：Seata、Axon、Eventuate"
    ])
    
    # Slide 14
    add_content_slide(prs, "Slide 14: 异步消息队列模式", [
        "消息队列模式",
        "  • 点对点：任务队列",
        "  • 发布订阅：事件广播",
        "  • 请求响应：RPC通信",
        "",
        "Kafka架构",
        "  • Partition分区、Replication复制",
        "  • Producer/Consumer模型",
        "  • 持久化、高吞吐",
        "",
        "最佳实践",
        "  • 幂等性设计：防止重复消费",
        "  • 死信队列：处理失败消息",
        "  • 监控告警：积压、延迟",
        "",
        "其他选择：RabbitMQ、RocketMQ、Pulsar"
    ])
    
    # Slide 15
    add_content_slide(prs, "Slide 15: 数据分片与复制策略", [
        "分片策略",
        "  • 哈希分片：均匀分布",
        "  • 范围分片：按时间/地理",
        "  • 一致性哈希：减少数据迁移",
        "",
        "复制策略",
        "  • 主从复制：异步/同步",
        "  • 多主复制：冲突解决",
        "  • 链式复制：平衡读写",
        "",
        "读写一致性",
        "  • Read Preference：Primary/Secondary",
        "  • 读写分离：延迟容忍",
        "  • 因果一致性：客户端会话",
        "",
        "数据库选型：TiDB、CockroachDB、MongoDB"
    ])
    
    # Slide 16
    add_content_slide(prs, "Slide 16: 缓存架构模式", [
        "缓存策略",
        "  • Cache-Aside：旁路缓存",
        "  • Read-Through：直读缓存",
        "  • Write-Through：直写缓存",
        "  • Write-Behind：后写缓存",
        "",
        "多级缓存",
        "  • L1：本地缓存 (Caffeine)",
        "  • L2：分布式缓存 (Redis)",
        "  • L3：数据库",
        "",
        "缓存问题处理",
        "  • 缓存穿透：布隆过滤器",
        "  • 缓存击穿：分布式锁",
        "  • 缓存雪崩：随机TTL、熔断",
        "",
        "一致性策略：Cache-Aside + 删除缓存"
    ])
    
    # Slide 17
    add_content_slide(prs, "Slide 17: 事件驱动架构", [
        "事件总线模式",
        "  • 发布-订阅解耦",
        "  • 事件流处理拓扑",
        "  • 消息回溯与重放",
        "",
        "事件处理模式",
        "  • 简单事件处理",
        "  • 复杂事件处理 (CEP)",
        "  • 事件溯源聚合",
        "",
        "技术栈",
        "  • Kafka Streams",
        "  • Apache Flink",
        "  • EventStoreDB",
        "",
        "优势：松耦合、可扩展、审计追踪"
    ])
    
    # Slide 18
    add_content_slide(prs, "Slide 18: 领域驱动设计在分布式系统中的应用", [
        "限界上下文 (Bounded Context)",
        "  • 领域边界划分",
        "  • 上下文映射",
        "  • 共享内核、防腐化层",
        "",
        "聚合根设计",
        "  • 业务规则封装",
        "  • 事务边界",
        "  • 事件发布",
        "",
        "战术模式",
        "  • 实体、值对象",
        "  • 领域服务、领域事件",
        "  • 仓储、工厂",
        "",
        "实践：Axon Framework、EventStore"
    ])
    
    # 第3部分
    add_section_slide(prs, "第3部分：技术实现与最佳实践")
    
    # Slide 19-26 简化为要点
    add_content_slide(prs, "Slide 19: 容器化与Kubernetes编排", [
        "Docker最佳实践",
        "  • 多阶段构建减少镜像体积",
        "  • 非root用户运行",
        "  • 健康检查与资源限制",
        "",
        "Kubernetes核心概念",
        "  • Pod：最小调度单元",
        "  • Deployment：无状态应用",
        "  • StatefulSet：有状态应用",
        "  • Service：服务发现",
        "",
        "高级特性",
        "  • HPA：自动扩缩容",
        "  • ConfigMap/Secret：配置管理",
        "  • Ingress：流量入口"
    ])
    
    add_content_slide(prs, "Slide 20: 服务发现与配置管理", [
        "服务发现模式",
        "  • 客户端发现：直接查询注册中心",
        "  • 服务端发现：通过负载均衡器",
        "",
        "注册中心选型",
        "  • Consul：服务发现+健康检查+KV存储",
        "  • Nacos：动态配置+服务管理",
        "  • Eureka：Spring Cloud生态",
        "",
        "配置管理",
        "  • Spring Cloud Config",
        "  • Apollo配置中心",
        "  • 配置热更新与灰度发布"
    ])
    
    add_content_slide(prs, "Slide 21: 分布式追踪与监控", [
        "分布式追踪",
        "  • OpenTelemetry标准",
        "  • Trace、Span、Context传播",
        "  • Jaeger、Zipkin实现",
        "",
        "监控体系",
        "  • Metrics：Prometheus + Grafana",
        "  • Logging：ELK/EFK Stack",
        "  • Tracing：全链路追踪",
        "  • Alerting：Alertmanager",
        "",
        "黄金指标",
        "  • 延迟、流量、错误、饱和度"
    ])
    
    add_content_slide(prs, "Slide 22: 熔断器与舱壁模式", [
        "熔断器模式",
        "  • 关闭、打开、半开三状态",
        "  • Resilience4j、Hystrix实现",
        "  • 失败率/慢调用率阈值",
        "",
        "舱壁模式 (Bulkhead)",
        "  • 线程隔离：不同线程池",
        "  • 信号量隔离：限制并发数",
        "  • 防止故障扩散",
        "",
        "实践要点",
        "  • 合理设置熔断阈值",
        "  • 降级策略设计",
        "  • 监控与告警"
    ])
    
    add_content_slide(prs, "Slide 23: 限流与降级策略", [
        "限流算法",
        "  • 固定窗口：简单但有临界问题",
        "  • 滑动窗口：更精确",
        "  • 令牌桶：平滑限流",
        "  • 漏桶：匀速处理",
        "",
        "分布式限流",
        "  • Redis + Lua脚本原子操作",
        "  • Sentinel集群限流",
        "",
        "降级策略",
        "  • 功能降级：关闭非核心功能",
        "  • 数据降级：使用缓存数据",
        "  • 异步降级：延迟处理"
    ])
    
    add_content_slide(prs, "Slide 24: 数据库选型：SQL vs NoSQL vs NewSQL", [
        "SQL数据库",
        "  • PostgreSQL：扩展性强",
        "  • MySQL：生态完善",
        "  • 适用：复杂事务、强一致性",
        "",
        "NoSQL数据库",
        "  • MongoDB：文档存储",
        "  • Cassandra：宽列存储",
        "  • Redis：内存KV",
        "  • 适用：大数据量、高吞吐",
        "",
        "NewSQL数据库",
        "  • TiDB：分布式SQL",
        "  • CockroachDB：全球分布式",
        "  • 适用：水平扩展+强一致性"
    ])
    
    add_content_slide(prs, "Slide 25: 安全架构：OAuth2.0、JWT、服务间认证", [
        "OAuth2.0",
        "  • 授权码模式、简化模式",
        "  • 密码凭证、客户端凭证",
        "  • Token刷新机制",
        "",
        "JWT (JSON Web Token)",
        "  • Header、Payload、Signature",
        "  • 无状态认证",
        "  • 过期与刷新策略",
        "",
        "服务间安全",
        "  • mTLS双向认证",
        "  • Istio零信任网络",
        "  • Service Account认证"
    ])
    
    add_content_slide(prs, "Slide 26: CI/CD在微服务环境中的实践", [
        "CI/CD流水线",
        "  • GitLab CI、GitHub Actions",
        "  • 自动化测试、安全扫描",
        "  • 镜像构建、推送",
        "",
        "部署策略",
        "  • 蓝绿部署：零停机",
        "  • 金丝雀发布：渐进式",
        "  • 滚动更新：逐个替换",
        "",
        "ArgoCD GitOps",
        "  • 声明式配置管理",
        "  • 自动同步、回滚",
        "  • 多环境管理"
    ])
    
    # 第4部分：实战案例
    add_section_slide(prs, "第4部分：实战案例分析")
    
    add_content_slide(prs, "Slide 27: Netflix全球微服务架构", [
        "技术栈",
        "  • Zuul：API网关",
        "  • Eureka：服务注册",
        "  • Hystrix：熔断器",
        "  • Ribbon：负载均衡",
        "",
        "混沌工程",
        "  • Chaos Monkey：随机故障注入",
        "  • 生产环境测试",
        "  • 验证系统韧性",
        "",
        "关键经验",
        "  • 设计故障",
        "  • 降级优雅",
        "  • 监控一切"
    ])
    
    add_content_slide(prs, "Slide 28: Google Spanner的全球一致性", [
        "核心创新",
        "  • TrueTime API：原子钟+GPS",
        "  • 外部一致性：全局有序事务",
        "  • 2PC + Paxos混合架构",
        "",
        "架构特点",
        "  • 全球分布、自动分片",
        "  • 同步复制、强一致性",
        "  • SQL接口、水平扩展",
        "",
        "性能指标",
        "  • 读取：1-10ms",
        "  • 写入：5-20ms",
        "  • 跨洲复制：50-100ms"
    ])
    
    add_content_slide(prs, "Slide 29: Amazon DynamoDB的最终一致性", [
        "设计理念",
        "  • 完全托管、无服务器",
        "  • 自动分片、无限扩展",
        "  • 99.999%可用性SLA",
        "",
        "一致性模型",
        "  • 最终一致性：默认、低延迟",
        "  • 强一致性：可选、高延迟",
        "  • 会话一致性：写后读保证",
        "",
        "Streams与触发器",
        "  • CDC数据变更捕获",
        "  • Lambda函数触发",
        "  • 全局表跨区域复制"
    ])
    
    add_content_slide(prs, "Slide 30: 阿里巴巴分布式架构实践", [
        "双11演进",
        "  • 2009：单体应用，1000订单/秒",
        "  • 2020：云原生Serverless，5000万订单/秒",
        "",
        "核心技术",
        "  • Dubbo：RPC框架",
        "  • Sentinel：限流降级",
        "  • Seata：分布式事务",
        "  • Nacos：注册配置中心",
        "",
        "关键经验",
        "  • 流量预测与预案",
        "  • 全链路压测",
        "  • 单元化架构"
    ])
    
    add_content_slide(prs, "Slide 31: 微信分布式系统架构", [
        "架构特点",
        "  • 10万+接入服务器",
        "  • 长连接管理 (TCP/QUIC)",
        "  • 消息同步协议",
        "",
        "核心设计",
        "  • SyncKey：客户端状态同步",
        "  • 离线消息存储",
        "  • 多端同步",
        "",
        "红包系统",
        "  • 二倍均值算法",
        "  • Redis原子操作",
        "  • 异步记账"
    ])
    
    add_content_slide(prs, "Slide 32: 金融系统高可用架构设计", [
        "两地三中心",
        "  • 生产中心：同城双活",
        "  • 灾备中心：异地热备",
        "  • RPO=0，RTO<30秒",
        "",
        "强一致性保证",
        "  • 悲观锁并发控制",
        "  • 幂等性设计",
        "  • 交易流水完整性",
        "",
        "合规与风控",
        "  • 审计追踪",
        "  • 实时风控检查",
        "  • 多维度校验"
    ])
    
    # 第5部分：未来趋势
    add_section_slide(prs, "第5部分：未来趋势与挑战")
    
    add_content_slide(prs, "Slide 33: Serverless架构演进", [
        "函数计算",
        "  • 事件驱动、按需执行",
        "  • 自动扩缩容 0→1000→0",
        "  • 按调用次数+执行时间计费",
        "",
        "冷启动优化",
        "  • Provisioned Concurrency",
        "  • SnapStart快照启动",
        "  • GraalVM原生镜像",
        "",
        "应用场景",
        "  • 事件处理、ETL",
        "  • API后端、定时任务",
        "  • 不适合：长运行、大计算"
    ])
    
    add_content_slide(prs, "Slide 34: 边缘计算与分布式系统", [
        "Cloud-Edge-Device协同",
        "  • 云端：训练、协调",
        "  • 边缘：推理、缓存",
        "  • 设备：采集、执行",
        "",
        "技术栈",
        "  • KubeEdge：K8s边缘扩展",
        "  • EdgeX Foundry：IoT框架",
        "  • 5G MEC：移动边缘计算",
        "",
        "应用场景",
        "  • 工业物联网",
        "  • 自动驾驶",
        "  • AR/VR低延迟"
    ])
    
    add_content_slide(prs, "Slide 35: Web3.0与去中心化系统", [
        "区块链技术",
        "  • 共识机制：PoW/PoS/PoH",
        "  • 智能合约：Solidity",
        "  • 分布式存储：IPFS",
        "",
        "应用场景",
        "  • DeFi去中心化金融",
        "  • NFT数字资产",
        "  • DAO去中心化自治组织",
        "",
        "挑战与机遇",
        "  • 扩展性：分片、L2",
        "  • 能耗：PoS绿色共识",
        "  • 监管：合规框架"
    ])
    
    # 参考资料
    add_section_slide(prs, "参考资料与延伸阅读")
    
    add_content_slide(prs, "经典论文与书籍", [
        "经典论文",
        "  • The Google File System (2003)",
        "  • MapReduce (2004)",
        "  • Dynamo: Amazon's Key-value Store (2007)",
        "  • Spanner (2012)",
        "  • Raft共识算法 (2014)",
        "",
        "推荐书籍",
        "  • Designing Data-Intensive Applications",
        "  • Building Microservices",
        "  • Cloud Native Patterns",
        "  • Kubernetes in Action",
        "  • Site Reliability Engineering",
        "",
        "开源项目：K8s、Istio、etcd、Kafka、TiDB"
    ])
    
    # 结束页
    add_title_slide(prs, "谢谢观看", "构建分布式系统 - 架构师深度技术指南\n\nQ&A")
    
    return prs

def main():
    """主函数"""
    try:
        print("开始生成PPT...")
        prs = create_presentation()
        
        # 保存文件
        output_file = "分布式系统架构师指南.pptx"
        prs.save(output_file)
        print(f"[OK] PPT生成成功: {output_file}")
        print(f"[INFO] 总页数: {len(prs.slides)}")
        
    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()
