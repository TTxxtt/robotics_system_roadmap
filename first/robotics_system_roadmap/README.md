# robotics_system_roadmap

基于 ROS2 Jazzy + C++ 的机器人系统学习路线仓库。

**当前里程碑：v0.1 — ROS2 环境验证 + 第一个 C++ pub/sub 包（W1）**

## 开发环境

| 组件 | 版本 |
|---|---|
| 操作系统 | Ubuntu 24.04.4 LTS |
| ROS2 | Jazzy Jalisco（LTS 支持至 2029-05） |
| 编译器 | g++ 13.3.0（C++17） |
| 构建工具 | CMake 3.28.3 + colcon |
| GPU | NVIDIA RTX 5070（驱动 NVML 初始化异常，W17 TensorRT 前修复，见"已知问题"） |

## 仓库结构

```
robotics_system_roadmap/
├── src/
│   └── cpp_pubsub/          # W1：C++ 发布/订阅包
│       ├── src/
│       │   ├── state_publisher.cpp    # 发布带时间戳的状态
│       │   └── state_subscriber.cpp   # 订阅并打印状态
│       ├── CMakeLists.txt
│       └── package.xml
├── docs/
│   └── ros2_verify.txt      # ROS2 安装验证输出（talker/listener）
└── README.md
```

## 节点图

```
state_publisher ──(topic: system_state, std_msgs/String, 1Hz)──▶ state_subscriber
发布: "state: OK | ros_time_s: <秒> | seq: <序号>"                  打印收到的每条消息
```

## 快速开始

### 1. 安装依赖

```bash
# Ubuntu 24.04 + ROS2 Jazzy（安装步骤见官方文档）
source /opt/ros/jazzy/setup.bash
sudo apt install ros-jazzy-ros-base  # 如未安装
```

### 2. 构建

```bash
cd robotics_system_roadmap
colcon build --packages-select cpp_pubsub
source install/setup.bash
```

### 3. 运行（两个终端）

```bash
# 终端 1：发布者
source install/setup.bash
ros2 run cpp_pubsub state_publisher

# 终端 2：订阅者
source install/setup.bash
ros2 run cpp_pubsub state_subscriber
```

预期输出（订阅者）：

```
[INFO] [state_subscriber]: 收到: [state: OK | ros_time_s: 1787575550.791345 | seq: 2]
[INFO] [state_subscriber]: 收到: [state: OK | ros_time_s: 1787575551.791331 | seq: 3]
```

## 验证记录

- **ROS2 安装验证**：`demo_nodes_cpp` 的 talker/listener 双向通信正常，输出见 `docs/ros2_verify.txt`（2026-08-24）。
- **cpp_pubsub 端到端**：自研节点发布带时间戳状态，订阅端逐一接收，seq 连续无丢包（2026-08-24 实测）。

## 已知问题

1. **GPU 驱动异常**：`nvidia-smi` 报 `Failed to initialize NVML: Unknown Error`，但 `/dev/nvidia*` 设备节点存在。不影响前 16 周 CPU/仿真开发；W17 TensorRT 部署前必须修复（重装驱动或检查内核模块）。
2. **共享内存 SHM 警告**：沙箱/容器环境下 Fast DDS 无法创建共享内存段，自动回退 UDP 传输，功能正常，仅日志有 Warning。
3. `ros2 --version` 在 Jazzy 已移除，验证版本用 `ros2 doctor`。

## 路线图

- [x] W1：环境验证 + cpp_pubsub 包（v0.1）
- [ ] W2：configurable_publisher（参数控制频率/frame_id）+ 单测
- [ ] W3：Topic/Service/Action 与自定义消息
- [ ] W4：Launch/命名空间/日志/GDB 故障复盘（v0.4）

完整 24 周路线见《机器人系统开发与感知部署_24周学习与求职路线》。