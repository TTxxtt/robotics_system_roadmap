#include <iostream>
#include <string>
#include <vector>

struct Detection {
    std::string class_name;
    double confidence;
    double latency_ms;
};

int main() {
    const std::vector<Detection> detections{
        {"person", 0.92, 18.5},
        {"car", 0.86, 21.3},
        {"person", 0.78, 19.7},
        {"dog", 0.81, 20.1}
    };

    double confidence_sum = 0.0;
    double latency_sum = 0.0;

    for (const Detection& detection : detections) {
        confidence_sum += detection.confidence;
        latency_sum += detection.latency_ms;

        std::cout << detection.class_name
                  << ", confidence: " << detection.confidence
                  << ", latency: " << detection.latency_ms
                  << " ms\n";
    }

    if (!detections.empty()) {
        std::cout << "\nTotal detections: " << detections.size() << '\n';
        std::cout << "Average confidence: "
                  << confidence_sum / detections.size() << '\n';
        std::cout << "Average latency: "
                  << latency_sum / detections.size() << " ms\n";
    }

    return 0;
}