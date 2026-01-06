
#pragma once 
#include "Include.h"


// ---------------- THREAD SAFE TASK QUEUE ----------------
class ThreadSafe {
private:
    std::queue<std::string> tasks;
    std::mutex mtx;
    std::condition_variable cv;
    bool stop = false;

public:
    void push(const std::string& task) {
        {
            std::lock_guard<std::mutex> lock(mtx);
            tasks.push(task);
        }
        cv.notify_one();
    }

    bool pop(std::string& task) {
        std::unique_lock<std::mutex> lock(mtx);
        cv.wait(lock, [this]() {
            return !tasks.empty() || stop;
            });

        if (stop && tasks.empty())
            return false;

        task = tasks.front();
        tasks.pop();
        return true;
    }

    void shutdown() {
        {
            std::lock_guard<std::mutex> lock(mtx);
            stop = true;
        }
        cv.notify_all();
    }
};

// ---------------- WORKER THREAD ----------------
void workerSafe(ThreadSafe& queue, int workerId) {
    std::string task;

    while (queue.pop(task)) {
        std::cout << "[Worker " << workerId << "] Running: " << task << std::endl;

        // Run Python EXE or script
        int result = system(task.c_str());

        if (result == 0)
            std::cout << "[Worker " << workerId << "] Finished OK\n";
        else
            std::cout << "[Worker " << workerId << "] Error running task\n";
    }

    std::cout << "[Worker " << workerId << "] Exiting\n";
}