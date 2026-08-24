// state_publisher.cpp — 发布带时间戳的系统状态（W1 验收：发布带时间戳的状态）
#include <chrono>
#include <memory>
#include <string>

#include "rclcpp/rclcpp.hpp"
#include "std_msgs/msg/string.hpp"

using namespace std::chrono_literals;

class StatePublisher : public rclcpp::Node {
public:
  StatePublisher() : Node("state_publisher"), seq_(0) {
    // 参数：发布频率（Hz），可在运行时动态修改（W2 会扩展为 configurable_publisher）
    declare_parameter<double>("publish_rate", 1.0);
    publisher_ = create_publisher<std_msgs::msg::String>("system_state", 10);
    timer_ = create_wall_timer(
        std::chrono::duration<double>(1.0 / get_parameter("publish_rate").as_double()),
        [this]() { publish_state(); });
    RCLCPP_INFO(get_logger(), "state_publisher 已启动，发布到 topic: system_state");
  }

private:
  void publish_state() {
    auto msg = std_msgs::msg::String();
    auto stamp = now();  // now() 是 Node 成员函数，变量名避开遮蔽
    // 带时间戳的状态：ROS 时间（秒）+ 消息序号
    msg.data = "state: OK | ros_time_s: " + std::to_string(stamp.seconds()) +
               " | seq: " + std::to_string(seq_);
    publisher_->publish(msg);
    RCLCPP_DEBUG(get_logger(), "发布: %s", msg.data.c_str());
    ++seq_;
  }

  rclcpp::Publisher<std_msgs::msg::String>::SharedPtr publisher_;
  rclcpp::TimerBase::SharedPtr timer_;
  uint64_t seq_;
};

int main(int argc, char* argv[]) {
  rclcpp::init(argc, argv);
  rclcpp::spin(std::make_shared<StatePublisher>());
  rclcpp::shutdown();
  return 0;
}