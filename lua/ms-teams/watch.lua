local config = require("ms-teams.config")
local ui = require("ms-teams.ui")
local M = {}

local timer = nil
local polling = false
local seen = {} -- chat_id -> last preview id or createdDateTime
local initialized = false
local me_cache = nil
local me_fetching = false
local me_attempts = 0
local me_last_attempt = 0
local lock_owner = false

local function lock_path()
  return (config.options.data_dir or vim.fn.stdpath("data") .. "/ms-teams") .. "/watch.lock"
end

local function is_pid_alive(pid)
  if not pid or pid <= 0 then return false end
  local ok, uv = pcall(require, "vim.uv")
  if not ok then uv = vim.loop end
  if uv and uv.kill then
    -- uv.kill returns 0 on success; ESRCH = gone, EPERM = exists but not ours
    local ok2, ret, err = pcall(uv.kill, pid, 0)
    if not ok2 then return true end
    if ret == 0 then return true end
    if err and tostring(err):find("EPERM") then return true end
    return false
  end
  -- fallback: no kill support, assume alive if recent
  return true
end

local function read_lock()
  local p = lock_path()
  if vim.fn.filereadable(p) ~= 1 then return nil end
  local ok, data = pcall(vim.fn.readfile, p)
  if not ok or not data or #data == 0 then return nil end
  local ok2, j = pcall(vim.json.decode, table.concat(data, "\n"))
  if ok2 then return j end
  return nil
end

-- best-effort check that a lock pid is really an nvim (guards against
-- pid recycling: a dead editor + reused pid must not block a new watch)
local function lock_pid_is_nvim(pid)
  local out = vim.fn.system({ "ps", "-p", tostring(pid), "-o", "comm=" })
  if vim.v.shell_error ~= 0 then return nil end -- ps unavailable/failed: unknown
  out = ((out or ""):gsub("%s+", "")):lower()
  if out == "" then return nil end
  return out:find("nvim", 1, true) ~= nil
end

local function is_locked()
  local j = read_lock()
  if not j or not j.pid then return false, nil end
  local pid = tonumber(j.pid)
  if not pid then return false, nil end
  if pid == vim.fn.getpid() then return false, nil end
  if is_pid_alive(pid) then
    if lock_pid_is_nvim(pid) == false then return false, j end -- stale: pid recycled
    local age = os.time() - (tonumber(j.started_at) or 0)
    local interval = (config.options.watch and config.options.watch.interval_ms or 60000) / 1000
    if age < interval * 5 then
      return true, j
    end
  end
  return false, j
end

local function lock_desc(j)
  if not j then return "another Neovim instance" end
  return string.format("PID %s (%s) cwd=%s",
    tostring(j.pid or "?"),
    (j.proc and j.proc ~= "") and j.proc or "nvim",
    (j.cwd and j.cwd ~= "") and j.cwd or "?")
end

local function acquire_lock()
  local p = lock_path()
  local data = {
    pid = vim.fn.getpid(),
    started_at = os.time(),
    heartbeat = os.time(),
    proc = vim.fn.fnamemodify(vim.v.progpath or "nvim", ":t"),
    cwd = vim.fn.getcwd(),
  }
  pcall(vim.fn.mkdir, vim.fn.fnamemodify(p, ":h"), "p")
  pcall(vim.fn.writefile, { vim.json.encode(data) }, p)
  lock_owner = true
end

local function refresh_lock()
  if not lock_owner then return end
  local j = read_lock()
  if j and tonumber(j.pid) == vim.fn.getpid() then
    j.heartbeat = os.time()
    pcall(vim.fn.writefile, { vim.json.encode(j) }, lock_path())
  end
end

local function release_lock_if_owner()
  if not lock_owner then return end
  local j = read_lock()
  if j and tonumber(j.pid) == vim.fn.getpid() then
    pcall(vim.fn.delete, lock_path())
  end
  lock_owner = false
end

local function nv(v)
  if v == vim.NIL then return nil end
  return v
end

local function format_chat(chat)
  local topic = nv(chat.topic)
  if topic and topic ~= "" then return topic end
  if nv(chat.chatType) == "oneOnOne" then
    local members = nv(chat.members)
    if members and type(members) == "table" then
      for _, m in ipairs(members) do
        if m ~= vim.NIL then
          local name = nv(m.displayName)
          -- avoid hardcoding own name; just pick first non-empty
          if name and name ~= "" then
            -- try to skip self if we can detect: keep heuristic of 2 members pick the other
            -- without self detection, return first; caller will show something
            return name
          end
        end
      end
    end
    return "oneOnOne"
  end
  return nv(chat.chatType) or "chat"
end

local function strip_html(s)
  if type(s) ~= "string" or s == "" then return "" end
  s = s:gsub("<[^>]+>", ""):gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">")
  s = s:gsub("^%s+", ""):gsub("%s+$", "")
  if #s > 200 then s = s:sub(1, 197) .. "..." end
  return s
end

local function get_preview(chat)
  local p = nv(chat.lastMessagePreview)
  if not p then return nil end
  return p
end

local function preview_id(chat)
  local p = get_preview(chat)
  if not p then return nil end
  -- prefer id, fallback to createdDateTime
  local id = nv(p.id) or nv(chat.id) .. (nv(p.createdDateTime) or "")
  local ct = nv(p.createdDateTime) or ""
  -- combine to avoid collisions on same timestamp
  return (id or "") .. "|" .. ct
end

local function is_system_message(m)
  if not m then return false end
  if nv(m.eventDetail) then return true end
  local mt = nv(m.messageType)
  return mt ~= nil and mt ~= "" and mt ~= "message"
end

local EPOCH_UNREAD_MAX_AGE_DAYS = 30
local function recent_enough(iso)
  if not iso or iso == "" then return false end
  local cutoff = os.date("!%Y-%m-%dT%H:%M:%SZ",
    os.time() - EPOCH_UNREAD_MAX_AGE_DAYS * 86400)
  return iso > cutoff
end

local function has_unread(chat)
  local vp = nv(chat.viewpoint)
  local lr = vp and nv(vp.lastMessageReadDateTime)
  local epoch = not lr or lr == "" or lr:sub(1, 4) == "1970" or lr:sub(1, 4) == "0001"
  local p = get_preview(chat)
  if not p or is_system_message(p) then return false end
  local lu = nv(p.createdDateTime)
  if not lu then return false end
  if epoch then
    -- no read receipt: a recent real message from someone else is unread
    if not recent_enough(lu) then return false end
    local pFrom = nv(p.from) and nv(nv(p.from).user)
    local me_id = (me_cache and me_cache.id) or vim.g.ms_teams_me_id
    local me_name = (me_cache and me_cache.displayName) or vim.g.ms_teams_me_name
    if pFrom and ((pFrom.id and me_id and pFrom.id == me_id)
        or (pFrom.displayName and me_name and pFrom.displayName == me_name)) then
      return false
    end
    if nv(p.isOwned) == true then return false end
    return true
  end
  return lu > lr
end

local function is_mentioned(preview)
  if not config.options.watch.mentions_only then return true end
  if not preview then return false end
  local raw = nv(preview.body)
  if type(raw) == "table" then raw = nv(raw.content) end
  raw = raw or nv(preview.summary) or ""
  local low = type(raw) == "string" and raw:lower() or ""
  if low:find("everyone",1,true) or low:find("todos",1,true) or low:find("@channel",1,true) or low:find("@general",1,true) then
    return true
  end
  if me_cache and me_cache.displayName and low:find(me_cache.displayName:lower(),1,true) then
    return true
  end
  local mentions = nv(preview.mentions)
  if mentions and type(mentions)=="table" then
    for _, m in ipairs(mentions) do
      if m ~= vim.NIL then
        local mid = nv(m.id) or (nv(m.mentioned) and nv(nv(m.mentioned).id))
        if mid and me_cache and mid == me_cache.id then return true end
        local mname = nv(m.displayName)
        if mname and me_cache and mname == me_cache.displayName then return true end
      end
    end
  end
  return false
end

local function get_notifier()
  local w = config.options.watch or {}
  if w.notifier == false then return nil end
  if w.notifier and w.notifier ~= "auto" and w.notifier ~= "terminal-notifier" then
    return w.notifier
  end
  if vim.fn.executable("terminal-notifier") == 1 then
    return "terminal-notifier"
  end
  if vim.fn.executable("notify-send") == 1 then
    return "notify-send"
  end
  return nil
end

local function notify(chat, preview)
  local title = format_chat(chat)
  local raw = nv(preview.body)
  if type(raw) == "table" then raw = nv(raw.content) end
  local body = strip_html(raw or nv(preview.summary) or "")
  if body == "" then body = nv(preview.messageType) or "new message" end
  local sender = nil
  local pf = nv(preview.from)
  if pf then
    local pu = nv(pf.user) or pf
    sender = nv(pu.displayName) or nv(pf.displayName)
  end
  if not sender or sender == "" then
    local fp = nv(preview.fromUser) or nv(preview.sender)
    if fp then sender = nv(fp.displayName) or (type(fp)=="string" and fp or nil) end
  end
  if sender and sender ~= "" then body = sender .. ": " .. body end
  -- remember this notification for :MSTeamsNotifications
  pcall(function()
    local cache = require("ms-teams.cache")
    cache.add_notification({
      kind = (config.options.watch and config.options.watch.mentions_only) and "mention" or "activity",
      chat_id = nv(chat.id),
      chat_name = title,
      chat_type = nv(chat.chatType),
      team_id = nv(chat.teamId),
      message_id = nv(preview.id),
      created_at = nv(preview.createdDateTime),
      preview = body,
      ts = os.time(),
    })
  end)
  -- keep an open notifications buffer in sync with new watch activity
  vim.schedule(function()
    pcall(ui.reload_notifications_buffers)
  end)
  local is_meeting = nv(chat.chatType) == "meeting"
  local joinUrl = nv(chat.webUrl) or nv(chat.onlineMeetingUrl)
  if is_meeting and joinUrl and joinUrl ~= "" then
    body = body .. " — Join: " .. joinUrl
  end
  local w = config.options.watch or {}
  local notifier = get_notifier()

  local function do_notify(url)
    -- notifier=false: never touch the OS (no terminal-notifier/notify-send).
    -- vim_notify=false on top means fully silent: only cache + highlights.
    if w.notifier == false and w.vim_notify == false then return end
    if w.notifier == false then
      vim.schedule(function()
        vim.notify(string.format("Teams: %s — %s", title, body), vim.log.levels.INFO)
      end)
      return
    end
    if notifier == "terminal-notifier" then
      local args = { "terminal-notifier", "-title", title, "-message", body, "-group", nv(chat.id) or title }
      if url and url ~= "" then
        table.insert(args, "-open")
        table.insert(args, url)
      end
      if w.sound ~= false then
        table.insert(args, "-sound")
        table.insert(args, w.sound or "default")
      end
      local obj = vim.system(args, { text = true }, function() end)
      _ = obj
    elseif notifier == "notify-send" then
      vim.system({ "notify-send", title, body }, { text = true }, function() end)
    else
      -- no OS tool found: fallback is in-nvim, so respect vim_notify
      if w.vim_notify == false then return end
      local msg = string.format("%s: %s", title, body)
      vim.schedule(function()
        vim.notify(msg, vim.log.levels.INFO)
      end)
    end
    if w.vim_notify ~= false then
      vim.schedule(function()
        vim.notify(string.format("Teams: %s — %s", title, body), vim.log.levels.INFO)
      end)
    end
  end

  if is_meeting and not joinUrl then
    local graph = require("ms-teams.graph")
    graph.get_chat(nv(chat.id), function(full, _)
      local u = full and (nv(full.webUrl) or nv(full.onlineMeetingUrl)) or nil
      if u and u ~= "" then body = body .. " — Join: " .. u end
      do_notify(u)
    end)
    return
  end
  do_notify(joinUrl)
end

local function do_poll()
  if polling then return end
  -- the newest instance owns the watch: if someone stole it, stop here (and
  -- say who did it). A missing lock is re-claimed; a dead pid is stolen on
  -- the next M.start().
  if lock_owner then
    local j = read_lock()
    if j and tonumber(j.pid) and tonumber(j.pid) ~= vim.fn.getpid() then
      if timer then timer:stop(); timer:close(); timer = nil end
      polling = false
      lock_owner = false
      local desc = lock_desc(j)
      vim.schedule(function()
        vim.notify("MSTeams watch: lock taken over by " .. desc .. "; watch stopped here", vim.log.levels.WARN)
      end)
      return
    elseif not j then
      acquire_lock()
    else
      refresh_lock()
    end
  end
  local w0 = config.options.watch or {}
  if w0.mentions_only and not me_cache and not me_fetching then
    local now = os.time()
    -- bounded retries: up to 5 attempts per 60s window with backoff, then
    -- wait for the next scheduled poll (was an unbounded 1Hz get_me loop
    -- when /me kept failing)
    if now - me_last_attempt >= 60 then me_attempts = 0 end
    if me_attempts >= 5 then return end
    me_attempts = me_attempts + 1
    me_last_attempt = now
    me_fetching = true
    require("ms-teams.graph").get_me(function(j, _)
      if j then
        me_cache = j
        me_attempts = 0
      end
      me_fetching = false
      if not j then
        vim.defer_fn(function() do_poll() end, 1000 * me_attempts)
      else
        do_poll()
      end
    end)
    return
  end
  local auth = require("ms-teams.auth")
  -- Don't trigger background watch polling if user hasn't logged in yet
  local tok = auth.get_token("read")
  if not tok then
    return
  end
  polling = true
  local graph = require("ms-teams.graph")
  local cache = require("ms-teams.cache")
  local w = config.options.watch or {}
  local limit = w.limit or 100
  local top = w.top or config.options.chat_top or 50

  graph.list_chats(function(chats, err)
    polling = false
    if err then
      if w.debug then vim.schedule(function() vim.notify("MSTeams watch poll failed: " .. err, vim.log.levels.DEBUG) end) end
      return
    end
    if not chats or #chats == 0 then return end

    -- update cache every poll so :MSTeamsChats is instant + reflects new messages
    -- uses same key as ui.lua: cache.save("chats",{chats=...}) in cache.lua:23
    cache.save("chats", { chats = chats })
    -- reconcile open list highlights both ways (new unreads + stale ones)
    vim.schedule(function() pcall(ui.sync_list_highlights, chats) end)

    if not initialized then
      -- first poll: seed seen without notifying to avoid spam on startup
      for _, chat in ipairs(chats) do
        if chat ~= vim.NIL and nv(chat.id) then
          local pid = preview_id(chat)
          if pid then seen[nv(chat.id)] = pid end
        end
      end
      initialized = true
      if w.debug then
        vim.schedule(function() vim.notify(string.format("MSTeams watch started (%d chats)", #chats), vim.log.levels.INFO) end)
      end
      return
    end

    for _, chat in ipairs(chats) do
      if chat == vim.NIL then goto continue end
      local cid = nv(chat.id)
      if not cid then goto continue end
      local pid = preview_id(chat)
      if not pid then goto continue end
       local prev = seen[cid]
       if prev == nil then
         -- new chat appeared
         seen[cid] = pid
         if has_unread(chat) then
           ui.update_chat_list_unread_state(cid, true)
           local p = get_preview(chat)
           if p and is_mentioned(p) then notify(chat, p) end
         end
       elseif prev ~= pid then
         seen[cid] = pid
         if has_unread(chat) then
           ui.update_chat_list_unread_state(cid, true)
           local p = get_preview(chat)
           if p and is_mentioned(p) then notify(chat, p) end
         end
       end
      ::continue::
    end
  end, { all = true, limit = limit, top = top })
end

function M.start(opts)
  opts = opts or {}
  -- allow override interval for this start
  if opts.interval_ms then config.options.watch.interval_ms = opts.interval_ms end
  if timer then
    vim.notify("MSTeams watch already running", vim.log.levels.INFO)
    return timer
  end
  -- Steal the watch from any older instance: the editor the user just started
  -- becomes the poller; the previous one stops on its next tick and is told
  -- who took over.
  local prev = read_lock()
  if prev and tonumber(prev.pid) and tonumber(prev.pid) ~= vim.fn.getpid() then
    vim.notify("MSTeams watch: taking over from " .. lock_desc(prev), vim.log.levels.INFO)
  end
  local w = config.options.watch or {}
  local interval = w.interval_ms or 60000
  if interval < 10000 then interval = 10000 end -- clamp 10s min to avoid Graph throttling

  local uv = vim.uv or vim.loop
  timer = uv.new_timer()
  -- Poll is wrapped in vim.schedule_wrap -> runs on the main loop even when focus is in Chrome
  -- vim.uv timers keep firing while the nvim process is alive (no focus needed)
  timer:start(0, interval, vim.schedule_wrap(do_poll))
  acquire_lock()

  vim.notify(string.format("MSTeams watch started (every %ds) — notifier: %s", interval / 1000, get_notifier() or "vim.notify"), vim.log.levels.INFO)
  return timer
end

function M.stop(quiet)
  if not timer then
    if not quiet then vim.notify("MSTeams watch is not running", vim.log.levels.WARN) end
    return
  end
  timer:stop()
  timer:close()
  timer = nil
  polling = false
  release_lock_if_owner()
  if not quiet then vim.notify("MSTeams watch stopped", vim.log.levels.INFO) end
end

function M.restart()
  if timer then M.stop() end
  -- reset seen so next start no spam, but keep initialized false to reseed
  seen = {}
  initialized = false
  -- re-arm auth auto-heal silenced by the breaker: restart = user intent
  pcall(function() require("ms-teams.davmail_token").reset_auth_breaker() end)
  M.start()
end

function M.status()
  local on = timer ~= nil
  local msg = on and string.format("watch running (every %ds) notifier=%s", (config.options.watch.interval_ms or 60000)/1000, get_notifier() or "vim.notify")
    or "watch not running"
  vim.notify("MSTeams " .. msg, vim.log.levels.INFO)
  return on
end

function M.is_running()
  return timer ~= nil
end

-- for manual trigger without waiting interval
function M.poll_once(quiet)
  do_poll()
  if not quiet then vim.notify("MSTeams watch: manual poll triggered", vim.log.levels.INFO) end
end

-- reset internal seen (useful after :MSTeamsChats)
function M.reset_seen()
  seen = {}
  initialized = false
end

return M
