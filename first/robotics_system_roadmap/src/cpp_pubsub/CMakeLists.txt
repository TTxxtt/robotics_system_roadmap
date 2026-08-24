cmake_minimum_required(VERSION 3.8)
project(cpp_pubsub)

if(CMAKE_COMPILER_IS_GNUCXX OR CMAKE_CXX_COMPILER_ID MATCHES "Clang")
  add_compile_options(-Wall -Wextra -Wpedantic)
endif()

# find dependencies
find_package(ament_cmake REQUIRED)
find_package(rclcpp REQUIRED)
find_package(std_msgs REQUIRED)

# ---- state_publisher：发布带时间戳的状态 ----
add_executable(state_publisher src/state_publisher.cpp)
target_compile_features(state_publisher PUBLIC c_std_99 cxx_std_17)
ament_target_dependencies(state_publisher "rclcpp" "std_msgs")

# ---- state_subscriber：订阅并打印状态 ----
add_executable(state_subscriber src/state_subscriber.cpp)
target_compile_features(state_subscriber PUBLIC c_std_99 cxx_std_17)
ament_target_dependencies(state_subscriber "rclcpp" "std_msgs")

install(TARGETS state_publisher state_subscriber
  DESTINATION lib/${PROJECT_NAME})

if(BUILD_TESTING)
  find_package(ament_lint_auto REQUIRED)
  set(ament_cmake_copyright_FOUND TRUE)
  set(ament_cmake_cpplint_FOUND TRUE)
  ament_lint_auto_find_test_dependencies()
endif()

ament_package()
