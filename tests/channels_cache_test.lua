local tmp = vim.fn.tempname() .. "-ms-channels-cache-test"
vim.fn.delete(tmp, "rf")
vim.env.XDG_CACHE_HOME = tmp .. "/cache"
vim.env.XDG_DATA_HOME = tmp .. "/data"
local root = debug.getinfo(1, "S").source:sub(2):match("^(.*)/tests/[^/]+$") or vim.fn.getcwd()
package.path = root .. "/lua/?.lua;" .. root .. "/lua/?/init.lua;" .. package.path
require("ms-teams.config").setup()
local cache = require("ms-teams.cache")
local auth = require("ms-teams.auth")
auth.ensure_token_async = function(_, cb) cb("fake-token", nil) end

local calls = {}
local responses = {}
local function install_system()
  vim.system = function(cmd, _, cb)
    table.insert(calls, cmd)
    local out = table.remove(responses, 1) or "HTTP/1.1 200 OK\n\n"
      .. vim.json.encode({ value = {} }) .. "\n200"
    vim.schedule(function()
      cb({ code = 0, stdout = out, stderr = "" })
    end)
    return {}
  end
end
local function ok_body(chans)
  return "HTTP/1.1 200 OK\n\n" .. vim.json.encode({ value = chans }) .. "\n200"
end
local function throttle_body()
  return "HTTP/1.1 429 Too Many Requests\n\n"
    .. vim.json.encode({ error = { code = "TooManyRequests", message = "Too many requests" } })
    .. "\n429"
end
local function reset_graph()
  package.loaded["ms-teams.graph"] = nil
  calls = {}
  return require("ms-teams.graph")
end
local function wait_res(result)
  return vim.wait(2000, function() return result.done end, 20)
end
local function call_channels(g, team_id, opts)
  local result = { done = false }
  g.list_channels(team_id, function(chans, err, fetched, stale)
    result.chans, result.err, result.fetched, result.stale = chans, err, fetched, stale
    result.done = true
  end, opts)
  return result
end

install_system()

-- 1. normal fetch populates cache
cache.save("teams_channels", {})
local g = reset_graph()
responses = { ok_body({ { id = "c1", displayName = "General" } }) }
local r = call_channels(g, "t1", { force = true })
assert(wait_res(r), "channel fetch callback did not run")
assert(r.fetched == true and r.chans and r.chans[1].id == "c1", "channel fetch failed")
assert(#calls == 1, "expected one channels request")

-- 2. immediate forced refresh is debounced (R mashing)
responses = { ok_body({ { id = "c2", displayName = "Other" } }) }
r = call_channels(g, "t1", { force = true })
assert(wait_res(r), "debounced channels callback did not run")
assert(#calls == 1, "debounced forced channel refresh hit Graph")
assert(r.chans and r.chans[1].id == "c1" and not r.stale, "debounced force did not return cached channels")

-- 3. 429 sets cooldown; forced refresh during cooldown uses cache, no request
g = reset_graph()
responses = { throttle_body() }
r = call_channels(g, "t1", { force = true })
assert(wait_res(r), "429 channels callback did not run")
assert(#calls == 1, "429 should have hit endpoint once")
assert(r.chans and r.chans[1].id == "c1" and r.stale == true, "429 did not serve cached channels")
responses = { ok_body({ { id = "c3", displayName = "New" } }) }
r = call_channels(g, "t1", { force = true })
assert(wait_res(r), "cooldown channels callback did not run")
assert(#calls == 1, "forced channels refresh bypassed throttle cooldown")
assert(r.chans and r.chans[1].id == "c1" and r.stale == true, "cooldown did not return cached channels")

print("CHANNELS_CACHE_OK")
vim.fn.delete(tmp, "rf")
vim.cmd("qa!")
