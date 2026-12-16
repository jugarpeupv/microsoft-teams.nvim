local tmp = vim.fn.tempname() .. "-ms-unread-syspreview"
vim.env.XDG_CACHE_HOME = tmp .. "/cache"
vim.env.XDG_DATA_HOME = tmp .. "/data"
local src = debug.getinfo(1, "S").source:sub(2)
local root = src:match("^(.*)/tests/[^/]+$") or vim.fn.getcwd()
package.path = root .. "/lua/?.lua;" .. root .. "/lua/?/init.lua;" .. package.path
require("ms-teams.config").setup()
local cache = require("ms-teams.cache")
local now_ts = os.time()
local function iso(ts) return os.date("!%Y-%m-%dT%H:%M:%SZ", ts) end
local me = "aaaaaaaa-1111-1111-1111-111111111111"
local other = "bbbbbbbb-2222-2222-2222-222222222222"
cache.save("me", { id = me, displayName = "Me" })
local function safe(id) return id:gsub("[^%w%-_:.]", "_"):sub(1, 60) end
local function sys_preview(ts)
  return {
    messageType = "unknownFutureValue",
    createdDateTime = iso(ts),
    body = { content = "<systemEventMessage/>", contentType = "html" },
    eventDetail = { ["@odata.type"] = "#microsoft.graph.membersAddedEventMessageDetail", members = {} },
  }
end
local function sys_msg(ts)
  return {
    id = "sys" .. ts, messageType = "unknownFutureValue", createdDateTime = iso(ts),
    body = { content = "<systemEventMessage/>" },
    eventDetail = { ["@odata.type"] = "#microsoft.graph.membersAddedEventMessageDetail" },
  }
end
local function real_msg(ts, from_id, name)
  return {
    id = "real" .. ts, messageType = "message", createdDateTime = iso(ts),
    from = { user = { id = from_id, displayName = name } },
    body = { content = "hola" },
  }
end
local function epoch_chat(id, topic)
  return {
    id = id, chatType = "group", topic = topic,
    viewpoint = { lastMessageReadDateTime = "0001-01-01T00:00:00Z" },
    lastMessagePreview = sys_preview(now_ts - 60),
  }
end

local SYSTEM_RECENT = "19:sysrecent@thread.v2"
local SYSTEM_OLD = "19:sysold@thread.v2"
local SYSTEM_AFTER_READ = "19:sysread@thread.v2"
local SYSTEM_ONLY = "19:sysonly@thread.v2"

cache.save("chats", { chats = {
  epoch_chat(SYSTEM_RECENT, "SystemRecentMsg"),
  epoch_chat(SYSTEM_OLD, "SystemOldMsg"),
  epoch_chat(SYSTEM_AFTER_READ, "SystemAfterRead"),
  epoch_chat(SYSTEM_ONLY, "SystemOnlyRecent"),
} })
cache.save("messages_" .. safe(SYSTEM_RECENT), { messages = {
  sys_msg(now_ts - 60),
  real_msg(now_ts - 120, other, "Other"),
} })
cache.save("messages_" .. safe(SYSTEM_OLD), { messages = {
  sys_msg(now_ts - 60),
  real_msg(now_ts - 60 * 86400, other, "Other"),
} })
cache.save("messages_" .. safe(SYSTEM_AFTER_READ), { messages = {
  sys_msg(now_ts - 60),
  real_msg(now_ts - 120, other, "Other"),
} })
cache.set_last_read(SYSTEM_AFTER_READ, iso(now_ts - 3600))
cache.save("messages_" .. safe(SYSTEM_ONLY), { messages = {
  sys_msg(now_ts - 60),
} })
cache.save("teams_associated", { source = "associated", teams = {} })
cache.save("teams_channels", {})
local graph = require("ms-teams.graph")
graph.list_teams = function(cb) cb({}, nil, {}) end
graph.list_channels = function(_, cb) cb({}, nil, false) end
graph.get_user_name = function(_, cb) cb(nil, "not found") end
local ui = require("ms-teams.ui")
ui.pick_chats()
local buf = vim.api.nvim_get_current_buf()
assert(vim.wait(5000, function()
  local ok, all = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
  return ok and type(all) == "table" and #all == 4
end, 50), "chat list did not render")
local ns = vim.api.nvim_create_namespace("ms_teams_unread")
local lit = {}
for _, m in ipairs(vim.api.nvim_buf_get_extmarks(buf, ns, 0, -1, {})) do
  local l = vim.api.nvim_buf_get_lines(buf, m[2], m[2] + 1, false)[1] or ""
  table.insert(lit, l)
end
local text = table.concat(lit, "\n")
assert(text:find("SystemRecentMsg", 1, true),
  "real unread message hidden behind a system preview was not highlighted")
assert(not text:find("SystemOldMsg", 1, true),
  "stale cached message behind a system preview lit up")
assert(text:find("SystemAfterRead", 1, true),
  "read-override chat with a newer unread message behind a system preview not highlighted")
assert(not text:find("SystemOnlyRecent", 1, true),
  "system-event-only chat was highlighted")
print("UNREAD_SYSTEM_PREVIEW_OK")
vim.fn.delete(tmp, "rf")
vim.cmd("qa!")
