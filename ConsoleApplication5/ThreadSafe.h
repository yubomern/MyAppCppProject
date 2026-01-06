#pragma once
#include "Include.h"



typedef struct AppRunner AppRunner;
struct AppRunner {
	std::atomic<bool> stopFlag;
	std::string command;
	std::thread runnerThread;
	AppRunner(const std::string& cmd) : command(cmd), stopFlag(false) {}
	void start() {
		runnerThread = std::thread(&AppRunner::run, this);
	}
	void run() {
		FILE* pipe = _popen(command.c_str(), "r");
		if (!pipe) {
			std::cerr << "Error launching command: " << command << std::endl;
			return;
		}
		std::array<char, 256> buffer{};
		while (fgets(buffer.data(), buffer.size(), pipe)) {
			if (stopFlag.load()) break;
			std::cout << "[AppRunner] " << buffer.data();
			std::this_thread::sleep_for(std::chrono::milliseconds(100));
		}
		_pclose(pipe);
	}
	void stop() {
		stopFlag.store(true);
		if (runnerThread.joinable())
			runnerThread.join();
	}
	~AppRunner() {
		stop();
	}
};