cmake_minimum_required(VERSION 3.16)

project(cpp_perception_pipeline LANGUAGES CXX)

add_executable(detection_stats
    src/main.cpp
)

target_compile_features(detection_stats PRIVATE cxx_std_17)

target_compile_options(detection_stats PRIVATE
    -Wall
    -Wextra
    -Wpedantic
)