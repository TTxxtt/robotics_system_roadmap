// state_subscriber.cpp — 订阅 system_state 并打印（验证 pub/sub 端到端链路）
#include <memory>

#include "rclcpp/rclcpp.hpp"
#include "std_msgs/msg/string.hpp"

class StateSubscriber : public rclcpp::Node {
public:
  StateSubscriber() : Node("state_subscriber") {
    subscription_ = create_subscription<std_msgs::msg::String>(
        "system_state", 10,
        [this](const std_msgs::msg::String::SharedPtr msg) {
          RCLCPP_INFO(get_logger(), "收到: [%s]", msg->data.c_str());
        });
    RCLCPP_INFO(get_logger(), "state_subscriber 已启动，订阅 topic: system_state");
  }

private:
  rclcpp::Subscription<std_msgs::msg::String>::SharedPtr subscription_;
};

int main(int argc, char* argv[]) {
  rclcpp::init(argc, argv);
  rclcpp::spin(std::make_shared<StateSubscriber>());
  rclcpp::shutdown();
  return 0;
}