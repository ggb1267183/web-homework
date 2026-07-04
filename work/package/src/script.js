"use strict";

const USERS_STORAGE_KEY = "campusNetworkUsers";
const TRAFFIC_PER_SECOND_UNITS = 333;
const MAX_TRAFFIC_UNITS = 5000;

let activeUsername = "";
let connectionStartedAt = 0;
let initialTrafficUnits = 0;
let currentTrafficUnits = 0;
let connectionTimerId = null;

/**
 * 从 sessionStorage 读取用户数组。
 * Storage 只能保存字符串，因此读取后需要使用 JSON.parse() 还原。
 */
function loadUsers() {
  try {
    const savedUsers = sessionStorage.getItem(USERS_STORAGE_KEY);
    if (!savedUsers) {
      return [];
    }

    const parsedUsers = JSON.parse(savedUsers);
    return Array.isArray(parsedUsers) ? parsedUsers : [];
  } catch (error) {
    console.warn("读取用户数据失败，将使用空用户列表。", error);
    return [];
  }
}

/**
 * 将用户数组转换成 JSON 字符串后保存。
 */
function saveUsers(users) {
  try {
    sessionStorage.setItem(USERS_STORAGE_KEY, JSON.stringify(users));
    return true;
  } catch (error) {
    console.warn("保存用户数据失败。", error);
    alert("浏览器无法保存登录数据，请确认未禁用会话存储。");
    return false;
  }
}

function findUserByUsername(users, username) {
  return users.find((user) => user.username === username);
}

/**
 * 处理从连接页返回的最终流量。
 * 用户数据库只由 index.html 读写，避免依赖两个 file:// 页面共享 Storage。
 */
function processDisconnectResult() {
  const parameters = new URLSearchParams(window.location.search);

  if (parameters.get("action") !== "disconnect") {
    return;
  }

  const username = (parameters.get("username") || "").trim();
  const returnedTraffic = Number.parseInt(
    parameters.get("trafficUnits") || "0",
    10
  );
  const safeTrafficUnits = Number.isFinite(returnedTraffic)
    ? Math.min(MAX_TRAFFIC_UNITS, Math.max(0, returnedTraffic))
    : 0;

  const users = loadUsers();
  const user = findUserByUsername(users, username);

  if (user) {
    user.trafficUnits = safeTrafficUnits;
    saveUsers(users);
  }

  // 去掉地址栏中的断开参数，刷新时不会重复处理。
  try {
    window.history.replaceState({}, "", "index.html");
  } catch (error) {
    console.warn("浏览器未允许清理本地文件地址参数。", error);
  }
}

function buildConnectedUrl(username, trafficUnits) {
  const parameters = new URLSearchParams({
    username,
    trafficUnits: String(trafficUnits)
  });

  return `connected.html?${parameters.toString()}`;
}

/**
 * 登录表单提交逻辑：
 * 新用户名会创建记录；旧用户名必须通过密码验证。
 */
function handleLogin(event) {
  event.preventDefault();

  const usernameInput = document.querySelector("#username");
  const passwordInput = document.querySelector("#password");
  const username = usernameInput.value.trim();
  const rawPassword = passwordInput.value;
  const passwordIsEmpty = rawPassword.trim() === "";

  if (!username && passwordIsEmpty) {
    alert("请输入用户名和密码。");
    usernameInput.focus();
    return;
  }

  if (!username) {
    alert("用户名不能为空。");
    usernameInput.focus();
    return;
  }

  if (passwordIsEmpty) {
    alert("密码不能为空。");
    passwordInput.focus();
    return;
  }

  const users = loadUsers();
  let user = findUserByUsername(users, username);

  if (!user) {
    user = {
      username,
      password: rawPassword,
      trafficUnits: 0
    };
    users.push(user);

    if (!saveUsers(users)) {
      return;
    }
  } else if (user.password !== rawPassword) {
    alert("密码错误，请输入第一次连接时使用的密码。");
    passwordInput.focus();
    passwordInput.select();
    return;
  }

  window.location.href = buildConnectedUrl(username, user.trafficUnits);
}

function initializeLoginPage() {
  const loginForm = document.querySelector("#loginForm");
  if (!loginForm) {
    return;
  }

  processDisconnectResult();
  loginForm.addEventListener("submit", handleLogin);
}

/**
 * 将秒数格式化为 HH:MM:SS。
 * format 表示“格式化”，duration 表示“持续时间”。
 */
function formatTime(totalSeconds) {
  const hours = Math.floor(totalSeconds / 3600);
  const minutes = Math.floor(totalSeconds / 60) % 60;
  const seconds = totalSeconds % 60;

  return [hours, minutes, seconds]
    .map((value) => String(value).padStart(2, "0"))
    .join(":");
}

/**
 * trafficUnits 的一个单位代表 0.01G，使用整数可避免小数累加误差。
 */
function formatTraffic(trafficUnits) {
  if (trafficUnits <= 0) {
    return "0G";
  }

  if (trafficUnits >= MAX_TRAFFIC_UNITS) {
    return "50G";
  }

  return `${(trafficUnits / 100).toFixed(2)}G`;
}

/**
 * 根据“进入页面时显示的流量”设置条形图，50G 对应 100%。
 */
function updateTrafficBar(trafficUnits) {
  const safeTrafficUnits = Math.min(
    MAX_TRAFFIC_UNITS,
    Math.max(0, trafficUnits)
  );
  const percentage = (safeTrafficUnits / MAX_TRAFFIC_UNITS) * 100;
  const trafficBar = document.querySelector("#trafficBar");
  const trafficMeter = document.querySelector("#trafficMeter");

  trafficBar.style.width = `${percentage}%`;
  trafficMeter.setAttribute(
    "aria-label",
    `已使用流量 ${formatTraffic(safeTrafficUnits)}`
  );
}

function calculateElapsedSeconds() {
  return Math.floor((Date.now() - connectionStartedAt) / 1000);
}

/**
 * 每秒更新连接时间和内部流量。
 * 按题目要求，流量文字和条形图不会在当前连接期间实时刷新。
 */
function updateConnectionState() {
  const elapsedSeconds = calculateElapsedSeconds();
  const durationDisplay = document.querySelector("#durationDisplay");

  durationDisplay.textContent = formatTime(elapsedSeconds);
  currentTrafficUnits = Math.min(
    MAX_TRAFFIC_UNITS,
    initialTrafficUnits + elapsedSeconds * TRAFFIC_PER_SECOND_UNITS
  );
}

function buildDisconnectUrl() {
  const parameters = new URLSearchParams({
    action: "disconnect",
    username: activeUsername,
    trafficUnits: String(currentTrafficUnits)
  });

  return `index.html?${parameters.toString()}`;
}

/**
 * 断开时先计算并返回最新流量，再停止计时并回到登录页。
 */
function handleDisconnect() {
  updateConnectionState();

  if (connectionTimerId !== null) {
    window.clearInterval(connectionTimerId);
  }

  window.location.replace(buildDisconnectUrl());
}

function initializeConnectedPage() {
  const usernameElement = document.querySelector("#currentUsername");
  const durationDisplay = document.querySelector("#durationDisplay");
  const trafficDisplay = document.querySelector("#trafficDisplay");
  const disconnectButton = document.querySelector("#disconnectButton");

  if (
    !usernameElement ||
    !durationDisplay ||
    !trafficDisplay ||
    !disconnectButton
  ) {
    return;
  }

  const parameters = new URLSearchParams(window.location.search);
  activeUsername = (parameters.get("username") || "").trim();

  const parsedTraffic = Number.parseInt(
    parameters.get("trafficUnits") || "0",
    10
  );
  initialTrafficUnits = Number.isFinite(parsedTraffic)
    ? Math.min(MAX_TRAFFIC_UNITS, Math.max(0, parsedTraffic))
    : 0;

  if (!activeUsername) {
    window.location.replace("index.html");
    return;
  }

  currentTrafficUnits = initialTrafficUnits;
  connectionStartedAt = Date.now();

  usernameElement.textContent = activeUsername;
  durationDisplay.textContent = "00:00:00";
  trafficDisplay.textContent = formatTraffic(initialTrafficUnits);
  updateTrafficBar(initialTrafficUnits);

  connectionTimerId = window.setInterval(updateConnectionState, 1000);
  disconnectButton.addEventListener("click", handleDisconnect);
}

const currentPage = document.body.dataset.page;

if (currentPage === "login") {
  initializeLoginPage();
} else if (currentPage === "connected") {
  initializeConnectedPage();
}
