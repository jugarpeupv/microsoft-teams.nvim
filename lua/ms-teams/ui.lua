local graph = require("ms-teams.graph")

local M = {}

local function nv(v)
  if v == vim.NIL then return nil end
  return v
end

-- resolved keymap for a buffer/action from config.keymaps (setup deep-merges
-- defaults). nil/false/"" means "do not map it".
local function km(section, action)
  local cfg = require("ms-teams.config")
  local cur = cfg.options and cfg.options.keymaps and cfg.options.keymaps[section]
  local key = cur and cur[action]
  if key == nil and cfg.defaults and cfg.defaults.keymaps then
    local def = cfg.defaults.keymaps[section]
    key = def and def[action]
  end
  if key == nil or key == false or key == "" then return nil end
  return key
end

local function set_key(buf, section, action, rhs, opts, modes)
  local key = km(section, action)
  if not key then return nil end
  local o = vim.tbl_extend("force", opts or {}, { buffer = buf })
  vim.keymap.set(modes or "n", key, rhs, o)
  return key
end

-- "Hints: g? see keymaps" for sections with a help keymap.
local function keymap_hint(section)
  local key = km(section, "help")
  return key and ("Hints: " .. key .. " see keymaps") or nil
end

-- Filter an {action, label} list down to the keys that are actually mapped.
local function collect_keymap_items(section, actions)
  local items = {}
  for _, it in ipairs(actions) do
    local key = km(section, it[1])
    if key then table.insert(items, { key, it[2] }) end
  end
  return items
end

-- "Hints: <key> label | <key> label" for a list of actions.
local function keymap_actions_hint(section, actions)
  local items = collect_keymap_items(section, actions)
  if #items == 0 then return nil end
  local parts = {}
  for _, it in ipairs(items) do table.insert(parts, it[1] .. " " .. it[2]) end
  return "Hints: " .. table.concat(parts, " | ")
end

-- defined in the schedule section below; declared here so earlier buffers can
-- open the same floating keymap buffer.
local open_keymap_float

-- end column for whole-line highlights: explicit text length, NOT -1. A -1
-- end normalizes to the next line start, so clearing an adjacent line kills
-- the mark by range overlap (e.g. mr on Random cleared Core's highlight).
local function eol_col(buf, lnum)
  local ok, l = pcall(vim.api.nvim_buf_get_lines, buf, lnum - 1, lnum, false)
  if ok and l and l[1] then return #(l[1]) end
  return 0
end

-- circuit breaker: after a Graph 429 on tab resolution, stop trying for a while
local tab_throttle_until = 0
local refresh_inflight = false

-- associated teams change rarely; cache for a day and refresh only when stale.
-- R in the chats list reuses that cache; R in :MSTeamsTeams forces a refresh.
-- Kept in sync with graph.list_teams' TTL.
local TEAMS_TTL = graph.TEAMS_CACHE_TTL or 86400

-- channel unread probes: list_channels carries no preview/read state, so the
-- newest message must be fetched per channel. Those probes are paced and
-- throttled: a burst trips Graph 429 and retrying extends the penalty.
local channel_probe_busy = false
local channel_probe_cooldown_until = 0
local channel_probe_recent = {}
local CHANNEL_PROBE_INTERVAL_MS = 400
local CHANNEL_PROBE_TTL = 600

-- tabReference attachments carry {"tabId": "..."} JSON in content; the file
-- URL is resolved via GET /chats/{id}/tabs -> configuration.contentUrl
local function url_decode(s)
  if not s or s == "" then return "" end
  return (s:gsub("%%(%x%x)", function(h) return string.char(tonumber(h, 16)) end))
end
-- decode repeatedly until stable (handles double-encoded %2520 etc)
local function fully_decode(s)
  local prev, cur = nil, s or ""
  while cur ~= prev do
    prev = cur
    cur = url_decode(cur)
  end
  return cur
end
-- Teams tab launcher URLs (m365.cloud.microsoft/launch/...) embed the real
-- file in subEntityId.objectUrl (often double-encoded); unwrap to direct URL.
-- Also normalizes any double-encoded (%25...) URL to fixpoint.
local function unwrap_tab_url(url)
  if not url or url == "" then return url end
  local sub = url:match("[?&]subEntityId=([^&]+)")
  if sub then
    local decoded = url_decode(url_decode(sub))
    local obj = decoded:match('"objectUrl"%s*:%s*"([^"]+)"')
    if obj and obj ~= "" then url = obj end
  end
  if url:find("%%25") then
    local prev, cur = nil, url
    while cur ~= prev do
      prev = cur
      cur = url_decode(cur)
    end
    url = cur
  end
  return url
end
local function parse_tab_reference(content)
  if not content or content == "" then return nil, nil end
  local ok, j = pcall(vim.json.decode, content)
  if ok and type(j) == "table" then
    local tab_id = j.tabId or j.tabid or j.tab_id or j.id
    local tab_name = j.tabName or j.tabname or j.tab_name or j.name or j.displayName
    if tab_id == vim.NIL then tab_id = nil end
    if tab_name == vim.NIL then tab_name = nil end
    if tab_id then return tab_id, tab_name end
  end
  -- fallback: raw content may embed a GUID and/or "tabName":"..."
  local guid = content:match("(%x%x%x%x%x%x%x%x%-%x%x%x%x%-%x%x%x%x%-%x%x%x%x%-%x%x%x%x%x%x%x%x%x%x%x%x)")
  local tname = content:match('"tab[Nn]ame"%s*:%s*"([^"]+)"')
  return guid, tname
end
-- extract SharePoint drive/item ids from a Teams launcher websiteUrl
-- (subEntityId JSON carries driveId/docId)
local function parse_drive_ids(website_url)
  if not website_url or website_url == "" then return nil, nil end
  local sub = website_url:match("[?&]subEntityId=([^&]+)")
  if not sub then return nil, nil end
  local decoded = url_decode(url_decode(sub))
  local drive = decoded:match('"driveId"%s*:%s*"([^"]+)"')
  local doc = decoded:match('"docId"%s*:%s*"([^"]+)"')
  if drive == "" then drive = nil end
  if doc == "" then doc = nil end
  return drive, doc
end

local function get_unread_hl_group()
  local cfg = require("ms-teams.config").options
  if cfg and cfg.highlights and cfg.highlights.unread and cfg.highlights.unread ~= "" then
    return cfg.highlights.unread
  end
  return "DiagnosticInfo"
end

local function get_confirmed_hl_group()
  local cfg = require("ms-teams.config").options
  if cfg and cfg.highlights and cfg.highlights.meeting_confirmed
      and cfg.highlights.meeting_confirmed ~= "" then
    return cfg.highlights.meeting_confirmed
  end
  return "DiagnosticOk"
end

local function get_chat_type_icon(chat)
  local cfg = require("ms-teams.config").options
  if not cfg or not cfg.icons or not cfg.icons.enabled then return "" end
  local ct = nv(chat.chatType) or "default"
  local icons = cfg.icons.chatType or {}
  -- meeting takes precedence even if also groupChat
  if ct == "meeting" then return icons.meeting or "" end
  return icons[ct] or icons.default or ""
end

local function is_from_me(fromUser)
  if not fromUser or fromUser == vim.NIL then return false end
  local fid = nv(fromUser.id)
  local dname = nv(fromUser.displayName)
  -- dynamic me: from token or cache, fallback to not hardcoded
  local me_id, me_name
  local ok, cache_data = pcall(require("ms-teams.cache").load, "me")
  if ok and cache_data and cache_data.id then
    me_id = cache_data.id
    me_name = cache_data.displayName
  else
    -- fallback: try to read from token file (no hardcode)
    me_id = vim.g.ms_teams_me_id
    me_name = vim.g.ms_teams_me_name
  end
  if fid and me_id and fid == me_id then return true end
  if dname and me_name and dname == me_name then return true end
  -- if no cache, check isOwned flag
  return false
end

-- oneOnOne chat ids are 19:<aad-guid>_<aad-guid>@unq.gbl.spaces. Graph's
-- $expand=members often returns only the authenticated user, so derive the
-- other participant from the id.
local function one_on_one_other_id(chat)
  if nv(chat.chatType) ~= "oneOnOne" then return nil end
  local id = nv(chat.id) or ""
  local a, b = id:match("^19:([%x%-]+)_([%x%-]+)@")
  if not a or not b or a == b then return nil end
  local me_id = nil
  local ok, me = pcall(require("ms-teams.cache").load, "me")
  if ok and me and me.id then me_id = me.id end
  if not me_id then me_id = vim.g.ms_teams_me_id end
  if not me_id then
    local members = nv(chat.members)
    if type(members) == "table" then
      for _, m in ipairs(members) do
        local uid = nv(m.userId) or nv(m.id)
        if uid == a or uid == b then me_id = uid; break end
      end
    end
  end
  if me_id == a then return b end
  if me_id == b then return a end
  return nil
end

local function get_other_user_id(chat)
  if nv(chat.chatType) ~= "oneOnOne" then return nil end
  local derived = one_on_one_other_id(chat)
  if derived then return derived end
  local members = nv(chat.members)
  if members and type(members) == "table" and #members > 0 then
    local me = nil
    local ok, cache_data = pcall(require("ms-teams.cache").load, "me")
    if ok and cache_data and cache_data.id then me = cache_data.id end
    if not me then me = vim.g.ms_teams_me_id end
    for _, m in ipairs(members) do
      if m ~= vim.NIL then
        local uid = nv(m.userId) or nv(m.id)
        if uid and uid ~= me then return uid end
        local dname = nv(m.displayName)
        local me_name = cache_data and cache_data.displayName or vim.g.ms_teams_me_name
        if dname and me_name and dname ~= me_name then
          if uid and uid:match("^%x%x%x%x%x%x%x%x%-%x") then return uid end
        end
      end
    end
  end
  -- fallback: use lastMessagePreview.from when members not yet enriched (list_chats without $expand=members)
  local preview = nv(chat.lastMessagePreview)
  if preview then
    local from = nv(preview.from) and nv(nv(preview.from).user)
    if from and not is_from_me(from) then
      local fid = nv(from.id)
      if fid and fid:match("^%x%x%x%x%x%x%x%x%-%x") then return fid end
    end
  end
  return nil
end

local function is_epoch_read(iso)
  -- Graph uses 1970-01-01 (and sometimes 0001-01-01) as "no read receipt".
  -- Treat it (and an empty value) as unknown, not as "everything is unread".
  return type(iso) ~= "string" or iso == ""
    or iso:sub(1, 4) == "1970" or iso:sub(1, 4) == "0001"
end

local function is_system_message(m)
  if not m then return false end
  if nv(m.eventDetail) then return true end
  local mt = nv(m.messageType)
  return mt ~= nil and mt ~= "" and mt ~= "message"
end

-- ISO-8601 UTC timestamps compare lexicographically, but fractional seconds
-- break that ('.' sorts before 'Z'), so normalize to second precision first.
local function iso_gt(a, b)
  if type(a) ~= "string" or type(b) ~= "string" or a == "" or b == "" then return false end
  local na = a:gsub("%.%d+Z$", "Z")
  local nb = b:gsub("%.%d+Z$", "Z")
  return na > nb
end

-- Graph's epoch lastMessageReadDateTime means "no timestamp", not "read".
-- Without a local reference, a recent real message from someone else is
-- treated as unread; old history stays unknown so stale chats don't light up.
local EPOCH_UNREAD_MAX_AGE_DAYS = 30
local function recent_enough(iso)
  if not iso or iso == "" then return false end
  local cutoff = os.date("!%Y-%m-%dT%H:%M:%SZ",
    os.time() - EPOCH_UNREAD_MAX_AGE_DAYS * 86400)
  return iso_gt(iso, cutoff)
end

-- channel ids, including the historical @thread.v2 vs @thread.tacv2 variant
-- (that suffix change used to produce different cache keys)
local function channel_ids(cid)
  if not cid or cid == "" then return {} end
  local ids = { cid }
  if cid:sub(-13) == "@thread.tacv2" then
    table.insert(ids, cid:sub(1, -14) .. "@thread.v2")
  elseif cid:sub(-10) == "@thread.v2" then
    table.insert(ids, cid:sub(1, -11) .. "@thread.tacv2")
  end
  return ids
end

-- last-read override for either id variant
local function channel_last_read(cid)
  local cache = require("ms-teams.cache")
  local live = cache.get_last_read(cid)
  if live and live ~= "" then return live end
  for _, id in ipairs(channel_ids(cid)) do
    if id ~= cid then
      local v = cache.get_last_read(id)
      if v and v ~= "" then return v end
    end
  end
  return nil
end

local function is_message_unread(msg, chat)
  if is_system_message(msg) then return false end
  local cache = require("ms-teams.cache")
  local override = nv(chat.chatType) == "channel" and channel_last_read(nv(chat.id))
    or cache.get_last_read(nv(chat.id))
  local lr = override
  local from_viewpoint = false
  if not lr then
    local vp = nv(chat.viewpoint)
    lr = vp and nv(vp.lastMessageReadDateTime)
    from_viewpoint = lr ~= nil
  end
  if from_viewpoint and is_epoch_read(lr) then
    local ct = nv(msg.createdDateTime)
    if not ct or not recent_enough(ct) then return false end
    local from = nv(msg.from) and nv(nv(msg.from).user)
    if from and is_from_me(from) then return false end
    return true
  end
  local ct = nv(msg.createdDateTime)
  if not lr or not ct then return false end
  if ct <= lr then return false end
  local from = nv(msg.from) and nv(nv(msg.from).user)
  if from and is_from_me(from) then return false end
  return true
end

-- detail-only pending predicate: after an explicit mu, own messages past
-- the mu point also render highlighted (review mode). List-level
-- has_unread() intentionally keeps excluding self.
local function is_message_unread_or_review(msg, chat)
  if is_system_message(msg) then return false end
  if is_message_unread(msg, chat) then return true end
  local rf = require("ms-teams.cache").get_review_from(nv(chat.id))
  if not rf or rf == "" then return false end
  local ct = nv(msg.createdDateTime)
  if not ct then return false end
  return ct > rf
end

-- cache keys for a channel, across id variants
local function channel_cache_keys(cid)
  local keys, seen = {}, {}
  for _, id in ipairs(channel_ids(cid)) do
    local key = "messages_" .. id:gsub("[^%w%-_:.]", "_"):sub(1, 60)
    if not seen[key] then seen[key] = true; table.insert(keys, key) end
  end
  return keys
end

local function channel_cached_messages(cid)
  local cache = require("ms-teams.cache")
  local msgs, seen = {}, {}
  for _, key in ipairs(channel_cache_keys(cid)) do
    local okc, cc = pcall(cache.load, key)
    if okc and cc and type(cc.messages) == "table" then
      for _, m in ipairs(cc.messages) do
        if m ~= vim.NIL then
          local from = nv(m.from) and nv(nv(m.from).user)
          local mk = nv(m.id) or ((nv(m.createdDateTime) or "") .. "|"
            .. ((from and nv(from.id)) or ""))
          if not seen[mk] then
            seen[mk] = true
            table.insert(msgs, m)
          end
        end
      end
    end
  end
  return msgs
end

-- newest message date previously seen for a channel
local function channel_seen_newest(cid)
  local newest = nil
  for _, m in ipairs(channel_cached_messages(cid)) do
    local dt = nv(m.createdDateTime) or ""
    if dt ~= "" and (not newest or iso_gt(dt, newest)) then newest = dt end
  end
  return newest
end

-- a real (not system) message from someone else, newer than `ref`
local function message_unread_after(m, ref)
  if not m or not ref or ref == "" then return false end
  if is_system_message(m) then return false end
  local ct = nv(m.createdDateTime)
  if not ct or not iso_gt(ct, ref) then return false end
  local from = nv(m.from) and nv(nv(m.from).user)
  if from and is_from_me(from) then return false end
  return true
end

-- channel unread evidence already available locally (disk message cache and
-- open detail buffers). This lets the list agree with the detail pane without
-- waiting for the paced latest-message probe.
local function channel_unread_local(cid, ref)
  if not cid or not ref or ref == "" then return false end
  for _, m in ipairs(channel_cached_messages(cid)) do
    if message_unread_after(m, ref) then return true end
  end
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b) then
      local ok_id, bid = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat_id")
      if ok_id and bid == cid then
        local ok_raw, raw = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_raw_msgs")
        if ok_raw and type(raw) == "table" then
          for _, m in ipairs(raw) do
            if message_unread_after(m, ref) then return true end
          end
        end
      end
    end
  end
  return false
end

-- unread evidence in already-open detail buffers (fresher than the disk
-- cache, which may not exist yet if the chat was never opened to the end)
local function has_unread_in_open_buffers(chat)
  local cid = nv(chat.id)
  if not cid then return false end
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b) then
      local ok_id, bid = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat_id")
      if ok_id and bid == cid then
        local ok_raw, raw = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_raw_msgs")
        if ok_raw and type(raw) == "table" then
          for _, m in ipairs(raw) do
            if m ~= vim.NIL and is_message_unread(m, chat) then return true end
          end
        end
      end
    end
  end
  return false
end

-- Local unread evidence for a chat: open detail buffers are fresher than the
-- disk cache and win, then cached messages filtered through is_message_unread
-- (same predicate the detail pane uses, so list and detail agree).
local function has_unread_local_evidence(chat)
  if has_unread_in_open_buffers(chat) then return true end
  local ok, cached = pcall(require("ms-teams.cache").load, "messages_" .. (nv(chat.id) or ""):gsub("[^%w%-_:.]", "_"):sub(1,60))
  if ok and cached and cached.messages then
    for _, m in ipairs(cached.messages) do
      if m ~= vim.NIL and is_message_unread(m, chat) then return true end
    end
  end
  return false
end

local function has_unread(chat)
  local cache = require("ms-teams.cache")
  local override = nv(chat.chatType) == "channel" and channel_last_read(nv(chat.id))
    or cache.get_last_read(nv(chat.id))
  local lr = override
  local from_viewpoint = false
  if not lr then
    local vp = nv(chat.viewpoint)
    lr = vp and nv(vp.lastMessageReadDateTime)
    from_viewpoint = lr ~= nil
  end
  local preview = nv(chat.lastMessagePreview)
  if from_viewpoint and is_epoch_read(lr) then
    -- Graph uses the epoch placeholder when it has no read timestamp. For a
    -- real recent message from someone else, treat it as unread; old/absent
    -- previews stay unknown so stale history does not light up.
    if preview and not is_system_message(preview) then
      local lu = nv(preview.createdDateTime)
      if not lu or not recent_enough(lu) then return false end
      local pFrom = nv(preview.from) and nv(nv(preview.from).user)
      if (pFrom and is_from_me(pFrom)) or nv(preview.isOwned) == true then return false end
      return true
    end
    -- The preview can be a system event (member added, call, rename...) that
    -- replaced an earlier real unread message from someone else. Check local
    -- evidence before declaring the chat read.
    return has_unread_local_evidence(chat)
  end
  if preview and is_system_message(preview) then
    -- Member joined/left, call events, renames, etc. are not new messages in
    -- Teams; only honor an explicit local "mark unread" override, or real
    -- unread messages hidden behind the system preview in local evidence.
    if override and is_epoch_read(override) then return true end
    return has_unread_local_evidence(chat)
  end
  local lu = preview and nv(preview.createdDateTime)
  if not lu then
    -- No last message: lastUpdatedDateTime only reflects metadata/meeting
    -- changes and must not create unread state. Only an explicit local
    -- mark-unread (mu) wins.
    if override and is_epoch_read(override) then return true end
    return false
  end
  if lr then
    if lu <= lr then return false end
  else
    -- no lastRead: need to be conservative; check cached messages first
    if not preview then return false end
    local pFrom = preview and nv(preview.from) and nv(nv(preview.from).user)
    if pFrom and is_from_me(pFrom) then return false end
    if preview and nv(preview.isOwned) == true then return false end
    -- if sender unknown (previewFrom nil), don't assume unread; check cached messages
    if not pFrom then
      local ok, cached = pcall(require("ms-teams.cache").load, "messages_" .. (nv(chat.id) or ""):gsub("[^%w%-_:.]", "_"):sub(1,60))
      if ok and cached and cached.messages then
        for _, m in ipairs(cached.messages) do
          if m ~= vim.NIL and is_message_unread(m, chat) then return true end
        end
      end
      return false
    end
    return true
  end
  if preview then
    local pFrom = nv(preview.from) and nv(nv(preview.from).user)
    if (pFrom and is_from_me(pFrom)) or nv(preview.isOwned) == true then
      -- last is from self, check if any earlier message is unread via cache
      local ok, cached = pcall(require("ms-teams.cache").load, "messages_" .. (nv(chat.id) or ""):gsub("[^%w%-_:.]", "_"):sub(1,60))
      if ok and cached and cached.messages then
        for _, m in ipairs(cached.messages) do
          if m ~= vim.NIL and is_message_unread(m, chat) then return true end
        end
      end
      -- disk cache may not exist yet: check open detail buffers too,
      -- otherwise the chat looks read in list/picker while detail shows ●
      if has_unread_in_open_buffers(chat) then return true end
      return false
    end
  end
  return true
end

local function get_me()
  local ok, cache_data = pcall(require("ms-teams.cache").load, "me")
  if ok and cache_data and cache_data.displayName then return cache_data end
  -- fallback: try to get from token file
  local me_name = vim.g.ms_teams_me_name
  local me_id = vim.g.ms_teams_me_id
  if me_name and me_id then return {displayName=me_name, id=me_id} end
  return nil
end

-- aad user id -> displayName learned from any identity seen in chat
-- messages: Graph sends callStarted with only the user id (displayName
-- null), while callEnded participants / joined members carry the names
local identity_names = {}
local me_identity_done = false

-- Persisted id -> displayName. Directory lookups are this plugin's biggest
-- request source; names practically never change, so reusing them across
-- sessions keeps the users queue idle (fewer 429 bursts). Bounded file.
local USER_NAMES_CACHE = "user_names"
local names_persist_timer = nil
local function persist_identity_names()
  if names_persist_timer then return end
  names_persist_timer = vim.defer_fn(function()
    names_persist_timer = nil
    local out, n = {}, 0
    for id, name in pairs(identity_names) do
      if type(id) == "string" and type(name) == "string" and name ~= "" then
        out[id] = name
        n = n + 1
      end
    end
    if n > 5000 then
      local keep, i = {}, 0
      for id, name in pairs(out) do
        i = i + 1
        if i > 4000 then break end
        keep[id] = name
      end
      out = keep
    end
    pcall(require("ms-teams.cache").save, USER_NAMES_CACHE, out)
  end, 3000)
end

do
  local ok, saved = pcall(require("ms-teams.cache").load, USER_NAMES_CACHE)
  if ok and type(saved) == "table" then
    for id, name in pairs(saved) do
      if type(id) == "string" and type(name) == "string" and name ~= "" then
        identity_names[id] = name
      end
    end
  end
end

local function remember_identity(u)
  if type(u) ~= "table" then return end
  -- userId first: conversationMember.id is the MCM blob, not the AAD id
  local id = nv(u.userId) or nv(u.id)
  local dn = nv(u.displayName)
  if id and dn and dn ~= "" and not identity_names[id] then
    identity_names[id] = dn
    persist_identity_names()
  end
end

local function resolve_identity_name(id)
  if not id then return nil end
  if identity_names[id] then return identity_names[id] end
  -- memoize the me lookup: unknown ids are common, don't re-read me.json
  if not me_identity_done then
    local me = get_me()
    if me and me.id and me.displayName then
      identity_names[me.id] = me.displayName
      me_identity_done = true
    end
  end
  return identity_names[id]
end

-- last resort for names the member caches can't give (channels whose
-- members endpoint 404s, e.g. the new shared/incoming types): look each id
-- up in the directory via /users. One global FIFO with a gap between
-- requests (Graph 429s on burst lookups); each caller waits on its own uids,
-- so a second open while a lookup is in flight still gets the fill-in.
local users_unknown = {}
local users_queue = {}
local users_queued = {}
local users_waiters = {}
local users_running = false
-- Graph keeps charging usage while a client is throttled, so retrying during
-- a 429 extends the penalty. One short retry per uid after a global cooldown,
-- then give up for the session (names persist on disk for the next one).
local users_throttle_until = 0
local users_attempts = {}
local USERS_COOLDOWN = 60
local USERS_MAX_TRIES = 2

local function users_pump()
  if users_running then return end
  local now = os.time()
  if now < users_throttle_until then
    vim.defer_fn(users_pump, (users_throttle_until - now) * 1000 + 50)
    return
  end
  local uid = table.remove(users_queue, 1)
  if not uid then return end
  users_running = true
  require("ms-teams.graph").get_user_name(uid, function(name, err)
    vim.schedule(function()
      local settled = false
      if name then
        identity_names[uid] = name
        persist_identity_names()
        settled = true
      elseif err and (err:find("TooManyRequests") or err:find("429")) then
        users_throttle_until = os.time() + USERS_COOLDOWN
        users_attempts[uid] = (users_attempts[uid] or 0) + 1
        if users_attempts[uid] < USERS_MAX_TRIES then
          -- keep users_queued true and waiters pending: one more try later
          table.insert(users_queue, 1, uid)
        else
          users_unknown[uid] = true
          settled = true
        end
      else
        users_unknown[uid] = true
        settled = true
      end
      if settled then
        users_queued[uid] = nil
        local ws = users_waiters[uid]
        users_waiters[uid] = nil
        if ws then
          for _, w in ipairs(ws) do w() end
        end
      end
      users_running = false
      vim.defer_fn(users_pump, 350)
    end)
  end)
end

local function resolve_names_async(uids, cb)
  local wait_on, seen = {}, {}
  for _, uid in ipairs(uids) do
    if uid and uid ~= "" and not identity_names[uid] and not users_unknown[uid] and not seen[uid] then
      seen[uid] = true
      table.insert(wait_on, uid)
      if not users_queued[uid] then
        users_queued[uid] = true
        table.insert(users_queue, uid)
      end
    end
  end
  if #wait_on == 0 then cb(); return end
  local remaining = #wait_on
  local function one_done()
    remaining = remaining - 1
    if remaining == 0 then cb() end
  end
  for _, uid in ipairs(wait_on) do
    users_waiters[uid] = users_waiters[uid] or {}
    table.insert(users_waiters[uid], one_done)
  end
  users_pump()
end

-- chat members fetched via get_chat, shared across renders: chat objects
-- are rebuilt by watch refreshes, so keep a session-level cache by chat id
local chat_members_cache = {}
local members_fetching = {}
local members_failed = {} -- chat_id -> failed attempts (cap retries per session)
-- queue fallback for reactant ids members can't resolve (shared channels)
local names_fetching = {}
local names_tried = {}

-- members from every available source (chat expand, session, disk cache),
-- seeding the identity map each time so reaction names resolve in gr even
-- when only the disk cache knows the user. Returns first non-empty list.
local chat_members_loaded = {}
local function get_chat_members(chat)
  local function seed(ms)
    for _, m in ipairs(ms) do
      if m ~= vim.NIL then remember_identity(nv(m.user) or m) end
    end
  end
  local first = nil
  local id = nv(chat and chat.id)
  local cm = nv(chat and chat.members)
  if type(cm) == "table" and #cm > 0 then
    seed(cm)
    first = first or cm
  end
  if id then
    local cached = chat_members_cache[id]
    if type(cached) == "table" and #cached > 0 then
      seed(cached)
      first = first or cached
    end
    if not chat_members_loaded[id] then
      -- disk cache (7d TTL): load once per session, even when chat.members
      -- was only partially expanded -- names the reactants we never see
      chat_members_loaded[id] = true
      local ok, dm = pcall(require("ms-teams.cache").get_cached_members, id)
      if ok and type(dm) == "table" and #dm > 0 then
        chat_members_cache[id] = dm
        seed(dm)
        first = first or dm
      end
    end
  end
  return first
end

-- which identities we can see still lack a name:
--   need_repaint: a visible system-event line would change (initiator/members)
--   need_fetch:   members would resolve something (events OR reaction users;
--                 reaction names resolve live in the gr detail, no repaint)
local function messages_need_members(msgs)
  local need_repaint, need_fetch = false, false
  for _, sm in ipairs(msgs) do
    local rs = nv(sm.reactions)
    if type(rs) == "table" and #rs > 0 then
      for _, r in ipairs(rs) do
        if type(r) == "table" then
          local ru = nv(r.user)
          if type(ru) == "table" then ru = nv(ru.user) or ru end
          local uid = type(ru) == "table" and (nv(ru.userId) or nv(ru.id)) or nil
          if uid and not resolve_identity_name(uid) then
            -- single-reactor names render inline: repaint changes a visible line
            need_repaint, need_fetch = true, true
          end
        end
      end
    end
    local ed = nv(sm.eventDetail)
    if type(ed) == "table" then
      local hit = false
      local ini = nv(ed.initiator)
      if type(ini) == "table" then
        local iu = nv(ini.user) or ini
        local iid = type(iu) == "table" and (nv(iu.userId) or nv(iu.id)) or nil
        if iid and not resolve_identity_name(iid) then hit = true end
      end
      for _, mm in ipairs(nv(ed.members) or {}) do
        if type(mm) == "table" then
          local mu = nv(mm.user) or mm
          local mid = type(mu) == "table" and (nv(mu.userId) or nv(mu.id)) or nil
          if mid and not resolve_identity_name(mid) then hit = true end
        end
      end
      if hit then
        need_repaint = true
        need_fetch = true
        break
      end
    end
  end
  return need_repaint, need_fetch
end

-- reactant ids with no resolved name yet: the compact line shows them
-- inline for single-reactor groups, so they must be looked up
-- every identity id still lacking a name (reactions + system events), newest
-- message first: renders show oldest at top, so what the user is looking at
-- (the recent bottom) fills in before stale history.
local function missing_name_uids(msgs)
  local out, seen = {}, {}
  local function consider(u)
    local id = type(u) == "table" and (nv(u.userId) or nv(u.id)) or nil
    if id and not seen[id] and not resolve_identity_name(id) then
      seen[id] = true
      table.insert(out, id)
    end
  end
  for i = #msgs, 1, -1 do
    local sm = msgs[i]
    if sm ~= vim.NIL and type(sm) == "table" then
      local rs = nv(sm.reactions)
      if type(rs) == "table" then
        for _, r in ipairs(rs) do
          if type(r) == "table" then
            local ru = nv(r.user)
            if type(ru) == "table" then consider(nv(ru.user) or ru) end
          end
        end
      end
      local ed = nv(sm.eventDetail)
      if type(ed) == "table" then
        local ini = nv(ed.initiator)
        if type(ini) == "table" then consider(nv(ini.user) or ini) end
        for _, mm in ipairs(nv(ed.members) or {}) do
          if type(mm) == "table" then consider(nv(mm.user) or mm) end
        end
      end
    end
  end
  return out
end

-- keycap reactions (1️⃣ = digit + VS16 + U+20E3) break the terminal cell
-- grid: Neovim counts 1 cell, terminals draw a 2-cell emoji, so the glyph
-- renders blank/overlapped no matter the font. Normalize to single-codepoint
-- circled digits for display (raw reactionType data stays untouched).
local keycap_circled = {
  ["0"] = "⓪", ["1"] = "①", ["2"] = "②", ["3"] = "③", ["4"] = "④",
  ["5"] = "⑤", ["6"] = "⑥", ["7"] = "⑦", ["8"] = "⑧", ["9"] = "⑨",
}
-- Nerd Font style (md-numeric-N-box): only renders with a Nerd Font,
-- enabled via setup({ icons = { keycap_style = "nerd" } }).
local keycap_nerd = {
  ["0"] = "\243\176\142\161", -- U+F03A1
  ["1"] = "\243\176\142\164", -- U+F03A4
  ["2"] = "\243\176\142\167", -- U+F03A7
  ["3"] = "\243\176\142\170", -- U+F03AA
  ["4"] = "\243\176\142\173", -- U+F03AD
  ["5"] = "\243\176\142\177", -- U+F03B1
  ["6"] = "\243\176\142\179", -- U+F03B3
  ["7"] = "\243\176\142\182", -- U+F03B6
  ["8"] = "\243\176\142\185", -- U+F03B9
  ["9"] = "\243\176\142\188", -- U+F03BC
}
local function keycap_map()
  local ok, conf = pcall(require, "ms-teams.config")
  local ic = ok and conf and conf.options and conf.options.icons
  if type(ic) == "table" then
    if type(ic.keycap_icons) == "table" then return ic.keycap_icons end
    if ic.keycap_style == "nerd" then return keycap_nerd end
  end
  return keycap_circled
end
local function normalize_keycaps(s)
  if type(s) ~= "string" then return s end
  local map = keycap_map()
  local function pick(d) return map[d] or d end
  -- byte escapes: \239\184\143 = U+FE0F (VS16), \226\131\163 = U+20E3.
  -- (Lua patterns can't quantify a capture group, so with/without VS16
  -- are two passes.)
  s = s:gsub("([0-9])\239\184\143\226\131\163", pick)
  s = s:gsub("([0-9])\226\131\163", pick)
  return s
end

-- group a message's reactions by emoji, deduped per user, in order of
-- first appearance: returns order list + groups[emoji] = {{name, uid}, ...}
-- plus labels[emoji] = Graph displayName ("Keycap one") for normalized
-- (keycap) types, so the detail view can name glyphs that may not render.
local function group_reactions(m)
  local reactions = nv(m and m.reactions)
  local order, groups, seen, labels = {}, {}, {}, {}
  if type(reactions) ~= "table" then return order, groups, labels end
  for _, r in ipairs(reactions) do
    if type(r) == "table" then
      local raw_rt = nv(r.reactionType) or "?"
      local rt = normalize_keycaps(raw_rt)
      local ru = nv(r.user)
      if type(ru) == "table" then ru = nv(ru.user) or ru end
      local uid = type(ru) == "table" and (nv(ru.userId) or nv(ru.id)) or nil
      local key = rt .. "|" .. (uid or "?")
      if not seen[key] then
        seen[key] = true
        if not groups[rt] then
          groups[rt] = {}
          table.insert(order, rt)
        end
        -- remember the Graph displayName for keycap groups only: standard
        -- emoji render fine, and their headers must stay byte-identical
        if rt ~= raw_rt and labels[rt] == nil then
          local dl = nv(r.displayName)
          if dl and dl ~= "" then labels[rt] = dl end
        end
        local name = uid and resolve_identity_name(uid) or nil
        if (not name or name == "") and type(ru) == "table" then name = nv(ru.displayName) end
        if name == "" then name = nil end
        table.insert(groups[rt], { name = name, uid = uid })
      end
    end
  end
  return order, groups, labels
end

-- sender name for message headers: user displayName, else the posting app
-- (Power Automate "Workflows" bot etc.), else device. Returns nil when
-- nothing usable is present; callers map that to "unknown"/"System".
local function sender_display_name(f)
  f = nv(f)
  if type(f) ~= "table" then return nil end
  local u = nv(f.user)
  local dn = type(u) == "table" and nv(u.displayName) or nil
  if dn and dn ~= "" then return dn end
  local app = nv(f.application)
  dn = type(app) == "table" and nv(app.displayName) or nil
  if dn and dn ~= "" then return dn end
  local dev = nv(f.device)
  dn = type(dev) == "table" and nv(dev.displayName) or nil
  if dn and dn ~= "" then return dn end
  return nil
end

-- message under the cursor: nearest header from ms_teams_id_to_lnum
local function message_at_cursor(detail_buf)
  local ok_id, idmap = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_id_to_lnum")
  if not ok_id or type(idmap) ~= "table" then return nil end
  local ok_c, cur = pcall(function() return vim.api.nvim_win_get_cursor(0)[1] end)
  if not ok_c then return nil end
  local best_id, best_lnum = nil, -1
  for id, lnum in pairs(idmap) do
    if lnum <= cur and lnum > best_lnum then best_id, best_lnum = id, lnum end
  end
  if not best_id then return nil end
  local ok_m, msgs = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_raw_msgs")
  if not ok_m or type(msgs) ~= "table" then return nil end
  for _, msg in ipairs(msgs) do
    if msg ~= vim.NIL and nv(msg.id) == best_id then return msg end
  end
  return nil
end

local function get_last_read_iso(chat)
  local cache = require("ms-teams.cache")
  local override = nv(chat.chatType) == "channel" and channel_last_read(nv(chat.id))
    or cache.get_last_read(nv(chat.id))
  if override then
    if is_epoch_read(override) then return nil end
    return override
  end
  local vp = nv(chat.viewpoint)
  local lr = vp and nv(vp.lastMessageReadDateTime)
  if lr and not is_epoch_read(lr) then return lr end
  return nil
end

-- coalesce rapid re-renders (tab resolve + search + watch) into one per tick
local pending_detail_renders = {}
local detail_loading_ns = vim.api.nvim_create_namespace("ms_teams_loading")
-- search in chat (Option B: server-side) helpers
local function is_smart_case_sensitive(q)
  return q:find("%u") ~= nil
end
local function extract_message_plain(m)
  if not m or m == vim.NIL then return "" end
  local parts = {}
  local from = sender_display_name(nv(m.from))
  if from and from ~= "" then table.insert(parts, from) end
  local body = nv(m.body) and nv(m.body.content) or ""
  if body and body ~= "" and body ~= vim.NIL then
    -- strip html similar to build_message_lines but lightweight
    body = body:gsub("<[^>]+>", " ")
    body = body:gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"')
    body = body:gsub("%s+", " "):gsub("^%s+", ""):gsub("%s+$", "")
    if body ~= "" then table.insert(parts, body) end
  end
  -- include file names from attachments
  local atts = nv(m.attachments)
  if atts and type(atts) == "table" then
    for _, a in ipairs(atts) do
      if a ~= vim.NIL then
        local n = nv(a.name)
        if n and n ~= "" then table.insert(parts, n) end
      end
    end
  end
  return table.concat(parts, " ")
end
local function make_snippet(plain, q)
  if not plain or plain == "" or not q or q == "" then return plain or "", nil, nil end
  local sensitive = is_smart_case_sensitive(q)
  local hay = sensitive and plain or plain:lower()
  local needle = sensitive and q or q:lower()
  local s, e = hay:find(needle, 1, true)
  if not s then return plain:sub(1, 120) .. (#plain > 120 and "..." or ""), nil, nil end
  local ctx = 40
  local from = math.max(1, s - ctx)
  local to = math.min(#plain, e + ctx)
  local snippet = plain:sub(from, to)
  if from > 1 then snippet = "..." .. snippet end
  if to < #plain then snippet = snippet .. "..." end
  snippet = snippet:gsub("\n", " "):gsub("%s+", " ")
  local hl_s = s - from + 1 + (from > 1 and 3 or 0)
  local hl_e = hl_s + #q - 1
  return snippet, hl_s, hl_e
end

local function chat_short_id(chat)
  local id = nv(chat.id) or ""
  if id == "" then return "" end
  if nv(chat.chatType) == "oneOnOne" then
    local other = one_on_one_other_id(chat)
    if other and other ~= "" then return other:sub(-8) end
  end
  local base = id:gsub("@.*$", "")
  local s = base:sub(-8)
  if s == "" then s = id:sub(1, 8) end
  return s
end

-- ChatMessage.from can carry a user OR an application (bots such as
-- Workflows): Graph /users does not know those application ids, but the
-- message still has the display name we want for the 1:1 title.
local function message_sender_name(m)
  local from = nv(m and m.from)
  if type(from) ~= "table" then return nil end
  for _, key in ipairs({ "user", "application", "device", "conversation" }) do
    local who = nv(from[key])
    if type(who) == "table" then
      local name = nv(who.displayName)
      if name and name ~= "" then return name end
    end
  end
end

local chat_sender_name_memo = {}

-- newest non-self sender seen in cached/open messages (used when the other
-- 1:1 aad id cannot be resolved through /users, e.g. bot chats)
local function cached_other_sender_name(chat)
  local cid = nv(chat.id)
  if not cid then return nil end
  local memo = chat_sender_name_memo[cid]
  if memo and (os.time() - memo.at) < 60 then return memo.name end
  local function newest(msgs)
    local best, best_dt = nil, ""
    for _, m in ipairs(msgs or {}) do
      if m ~= vim.NIL and not is_system_message(m) then
        local from = nv(m.from)
        local user = type(from) == "table" and nv(from.user) or nil
        if not (type(user) == "table" and is_from_me(user)) then
          local name = message_sender_name(m)
          local dt = nv(m.createdDateTime) or ""
          if name and (best == nil or dt >= best_dt) then
            best, best_dt = name, dt
          end
        end
      end
    end
    return best
  end
  local name = nil
  local key = "messages_" .. cid:gsub("[^%w%-_:.]", "_"):sub(1, 60)
  local ok, cached = pcall(require("ms-teams.cache").load, key)
  if ok and cached and type(cached.messages) == "table" then
    name = newest(cached.messages)
  end
  if not name then
    local preview = nv(chat.lastMessagePreview)
    if preview and not is_system_message(preview) then
      name = newest({ preview })
    end
  end
  if not name then
    for _, b in ipairs(vim.api.nvim_list_bufs()) do
      if vim.api.nvim_buf_is_valid(b) then
        local ok_id, bid = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat_id")
        if ok_id and bid == cid then
          local ok_raw, raw = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_raw_msgs")
          if ok_raw and type(raw) == "table" then
            name = newest(raw)
            if name then break end
          end
        end
      end
    end
  end
  chat_sender_name_memo[cid] = { name = name, at = os.time() }
  return name
end

local function format_chat(chat)
  if nv(chat.id) == "48:notes" then
    local me = get_me()
    local name = me and me.displayName or "You"
    return name .. " (You) [Notes]"
  end
  local topic = nv(chat.topic)
  if topic and topic ~= "" then return topic end
  if nv(chat.chatType) == "oneOnOne" then
    local short = chat_short_id(chat)
    local members = nv(chat.members)
    local valid = {}
    if type(members) == "table" then
      for _, m in ipairs(members) do
        if m ~= vim.NIL and nv(m.displayName) then table.insert(valid, m) end
      end
    end
    local me = get_me()
    local me_name = me and me.displayName
    local me_mail = me and (me.mail or me.userPrincipalName)
    local function is_me_member(m)
      local name = nv(m.displayName)
      local email = nv(m.email)
      if me_name and name == me_name then return true end
      if me_mail and email and email ~= "" and email:lower() == me_mail:lower() then return true end
      return false
    end
    -- a real other member wins
    for _, m in ipairs(valid) do
      if not is_me_member(m) then return nv(m.displayName) end
    end
    -- members only contain self (Graph often truncates 1:1 members) or are
    -- missing: derive the other aad id from the chat id and resolve its name
    local other = one_on_one_other_id(chat)
    if other then
      local name = resolve_identity_name(other)
      if not name or name == "" then name = cached_other_sender_name(chat) end
      if name and name ~= "" then return name end
      return "oneOnOne [" .. short .. "]"
    end
    -- genuine self chat / unknown id layout
    if #valid == 1 then
      local n = nv(valid[1].displayName) or "oneOnOne"
      return n .. " (You) [" .. short .. "]"
    end
    return "oneOnOne [" .. short .. "]"
  end
  return (nv(chat.chatType) or "chat") .. (nv(chat.topic) and nv(chat.topic)~="" and (": "..nv(chat.topic)) or "")
end

-- chat names are not unique in Teams (two groups/meetings can share a topic);
-- when a name repeats in a list, suffix the short conversation id so rows are
-- distinguishable before opening them.
local function unique_chat_names(chats)
  local counts = {}
  for _, c in ipairs(chats or {}) do
    if c ~= vim.NIL then
      local n = format_chat(c)
      counts[n] = (counts[n] or 0) + 1
    end
  end
  return counts
end

local function chat_label(chat, counts)
  local base = format_chat(chat)
  if counts and (counts[base] or 0) > 1 then
    local short = chat_short_id(chat)
    if short ~= "" then return base .. " [" .. short .. "]" end
  end
  return base
end

-- Merge a freshly polled newest-N page into the loaded buffer messages by id.
-- Returns the merged list plus whether a message was added or updated.
local function merge_live_messages(existing, incoming)
  local by_id, order = {}, {}
  for _, m in ipairs(existing or {}) do
    if m ~= vim.NIL and type(m) == "table" then
      local id = nv(m.id)
      if id then
        if not by_id[id] then table.insert(order, id) end
        by_id[id] = m
      end
    end
  end
  local changed = false
  for _, m in ipairs(incoming or {}) do
    if m ~= vim.NIL and type(m) == "table" then
      local id = nv(m.id)
      if id then
        local old = by_id[id]
        if not old then
          by_id[id] = m
          table.insert(order, id)
          changed = true
        elseif nv(old.etag) ~= nv(m.etag)
            or nv(old.lastModifiedDateTime) ~= nv(m.lastModifiedDateTime) then
          by_id[id] = m
          changed = true
        end
      end
    end
  end
  if not changed then return existing, false end
  local out = {}
  for _, id in ipairs(order) do table.insert(out, by_id[id]) end
  return out, true
end

local date_cache = {}

local function format_date(iso)
  if not iso or iso == "" then return "" end
  if date_cache[iso] then return date_cache[iso] end

  local y, m, d, h, min, s = iso:match("^(%d%d%d%d)%-(%d%d)%-(%d%d)T(%d%d):(%d%d):(%d%d)")
  if not y then
    date_cache[iso] = iso
    return iso
  end
  -- explicit offset when present (Graph usually sends Z = UTC)
  local off_s = 0
  local zsign, zh, zm = iso:match("T%d%d:%d%d:%d%d%.?%d*([%+%-])(%d%d):?(%d%d)")
  if zsign then
    off_s = (tonumber(zh) * 3600 + tonumber(zm) * 60) * (zsign == "-" and -1 or 1)
  end
  -- interpret the wall components with isdst determined by the date itself;
  -- never feed os.date("!*t")'s isdst=false back into os.time (it forces
  -- standard time and shifted display by the DST hour)
  local wall = os.time({
    year = tonumber(y),
    month = tonumber(m),
    day = tonumber(d),
    hour = tonumber(h),
    min = tonumber(min),
    sec = tonumber(s),
  })
  local utc_tbl = os.date("!*t", wall)
  utc_tbl.isdst = nil
  local local_ahead = wall - os.time(utc_tbl)
  local formatted = os.date("%H:%M %d/%m/%Y", wall + local_ahead - off_s)
  date_cache[iso] = formatted
  return formatted
end

local function set_listed_scratch(buf, name)
  vim.bo[buf].buftype = "nofile"
  vim.bo[buf].bufhidden = "hide"
  vim.bo[buf].swapfile = false
  vim.bo[buf].buflisted = true
  local ok, err = pcall(vim.api.nvim_buf_set_name, buf, name)
  if not ok then
    pcall(vim.api.nvim_buf_set_name, buf, name .. " " .. vim.fn.strftime("%H%M%S"))
  end
end

local function to_ascii(s)
  s = s:gsub("á","a"):gsub("à","a"):gsub("ä","a"):gsub("â","a"):gsub("ã","a"):gsub("å","a")
       :gsub("Á","A"):gsub("À","A"):gsub("Ä","A"):gsub("Â","A"):gsub("Ã","A"):gsub("Å","A")
  s = s:gsub("é","e"):gsub("è","e"):gsub("ë","e"):gsub("ê","e"):gsub("É","E"):gsub("È","E"):gsub("Ë","E"):gsub("Ê","E")
  s = s:gsub("í","i"):gsub("ì","i"):gsub("ï","i"):gsub("î","i"):gsub("Í","I"):gsub("Ì","I"):gsub("Ï","I"):gsub("Î","I")
  s = s:gsub("ó","o"):gsub("ò","o"):gsub("ö","o"):gsub("ô","o"):gsub("õ","o"):gsub("Ó","O"):gsub("Ò","O"):gsub("Ö","O"):gsub("Ô","O"):gsub("Õ","O")
  s = s:gsub("ú","u"):gsub("ù","u"):gsub("ü","u"):gsub("û","u"):gsub("Ú","U"):gsub("Ù","U"):gsub("Ü","U"):gsub("Û","U")
  s = s:gsub("ñ","n"):gsub("Ñ","N"):gsub("ç","c"):gsub("Ç","C")
  return s
end

local function parse_html_table_to_markdown(tbl_html)
  local rows = {}
  for tr in tbl_html:gmatch("<tr[^>]*>(.-)</tr>") do
    local cells = {}
    for td in tr:gmatch("<t[hd][^>]*>(.-)</t[hd]>") do
      local c = td
      c = c:gsub("<strong[^>]*>(.-)</strong>", "**%1**")
      c = c:gsub("<b[^>]*>(.-)</b>", "**%1**")
      c = c:gsub("<em[^>]*>(.-)</em>", "_%1_")
      c = c:gsub("<i[^>]*>(.-)</i>", "_%1_")
      c = c:gsub("<code[^>]*>(.-)</code>", "`%1`")
      c = c:gsub("<br%s*/?>", " ")
      c = c:gsub("<[^>]+>", "")
      c = c:gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"')
      c = c:gsub("\226\128\131", " ")
      c = c:gsub("\n", " "):gsub("|", "\\|")
      c = c:gsub("^%s+", ""):gsub("%s+$", "")
      table.insert(cells, c)
    end
    if #cells > 0 then
      table.insert(rows, cells)
    end
  end

  if #rows == 0 then return "" end

  local max_cols = 0
  for _, r in ipairs(rows) do
    if #r > max_cols then max_cols = #r end
  end
  if max_cols == 0 then return "" end

  for _, r in ipairs(rows) do
    while #r < max_cols do table.insert(r, "") end
  end

  local md_lines = {}
  local header = rows[1]
  table.insert(md_lines, "| " .. table.concat(header, " | ") .. " |")
  local seps = {}
  for _ = 1, max_cols do table.insert(seps, "---") end
  table.insert(md_lines, "| " .. table.concat(seps, " | ") .. " |")

  for i = 2, #rows do
    table.insert(md_lines, "| " .. table.concat(rows[i], " | ") .. " |")
  end

  return "\n" .. table.concat(md_lines, "\n") .. "\n"
end

-- helper: ISO 8601 duration (PT29M10S, PT1H2M3S, P1DT2H...) -> hh:mm:ss.
-- returns nil when unparseable so callers can fall back to the raw string
local function format_iso_duration(s)
  if not s or type(s) ~= "string" then return nil end
  local date_part, time_part = s:match("^P([^T]*)(.*)$")
  if not date_part then return nil end
  local total = 0
  if date_part ~= "" then
    local weeks = tonumber(date_part:match("(%d+)W")) or 0
    local days = tonumber(date_part:match("(%d+)D")) or 0
    if weeks == 0 and days == 0 and date_part:find("%d") then return nil end
    total = total + weeks * 7 * 86400 + days * 86400
  end
  if time_part and time_part ~= "" then
    local t = time_part:gsub("^T", "")
    if t == "" then return nil end
    local h = tonumber(t:match("(%d+)H")) or 0
    local m = tonumber(t:match("(%d+)M")) or 0
    local sec = tonumber(t:match("(%d+)%.*%d*S")) or 0
    if h == 0 and m == 0 and sec == 0 and t:find("%d") then return nil end
    total = total + h * 3600 + m * 60 + sec
  elseif date_part == "" then
    return nil
  end
  local hh = math.floor(total / 3600)
  local mm = math.floor((total % 3600) / 60)
  local ss = math.floor(total % 60)
  return string.format("%02d:%02d:%02d", hh, mm, ss)
end

-- helper: build lines for a single message, returns { lines, is_unread, id, reply_target }
local function build_message_lines(m, chat)
  if m == vim.NIL or m == nil then return nil end
  local lines = {}
  local from = sender_display_name(nv(m.from)) or "unknown"
  if from == "unknown" then
    local mt = nv(m.messageType)
    if nv(m.eventDetail) or (mt and mt ~= "message") then
      from = "System"
    end
  end
  local body = ""
  local b = nv(m.body) and nv(m.body.content)
  if b then body = b end
  if body == vim.NIL then body = "" end
  -- detect <img> and replace with placeholders in-place to preserve position relative to text
  local img_srcs = {}
  body = body:gsub("<img[^>]+src=[\"']([^\"']+)[\"'][^>]*>", function(src)
    table.insert(img_srcs, src)
    return "\n\003IMG" .. #img_srcs .. "\003\n"
  end)

  -- 1. Extract and preserve tables: <table>...</table>
  local tables = {}
  body = body:gsub("<table[^>]*>(.-)</table>", function(tbl_content)
    local md_table = parse_html_table_to_markdown("<table>" .. tbl_content .. "</table>")
    table.insert(tables, md_table)
    return "\n\004TBL" .. #tables .. "\004\n"
  end)

  -- 2. Extract and preserve codeblocks: <codeblock class="Language"><code>...</code></codeblock>
  local codeblocks = {}
  body = body:gsub("<codeblock%s*class=[\"']([^\"']*)[\"'][^>]*>%s*<code>(.-)</code>%s*</codeblock>", function(lang, code)
    table.insert(codeblocks, { lang = lang or "", code = code })
    return "\001CB" .. #codeblocks .. "\001"
  end)
  body = body:gsub("<codeblock[^>]*>%s*<code>(.-)</code>%s*</codeblock>", function(code)
    table.insert(codeblocks, { lang = "", code = code })
    return "\001CB" .. #codeblocks .. "\001"
  end)

  -- 3. Extract and preserve inline code: <code>...</code>
  local inline_codes = {}
  body = body:gsub("<code>(.-)</code>", function(code)
    table.insert(inline_codes, code)
    return "\002IN" .. #inline_codes .. "\002"
  end)

  -- 3.5 Extract mentions: <at id="0">Name</at> → placeholder (restored as @Name)
  local mention_names = {}
  body = body:gsub("<at[^>]*>(.-)</at>", function(name)
    name = name:gsub("<[^>]+>", "")
    name = name:gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"')
    name = name:gsub("^%s+", ""):gsub("%s+$", "")
    if name == "" then return "" end
    table.insert(mention_names, name)
    return "\005MNT" .. #mention_names .. "\005"
  end)

  -- 4. Handle emojis & structure tags
  body = body:gsub('<emoji[^>]+alt="([^"]+)"[^>]*></emoji>', "%1")
  body = body:gsub("<emoji[^>]+alt='([^']+)'[^>]*></emoji>", "%1")
  body = body:gsub('<emoji[^>]+alt="([^"]+)"[^>]*/>', "%1")
  body = body:gsub("<br%s*/?>", "\n")
  body = body:gsub("</p>", "\n")
  body = body:gsub('<a[^>]*href="([^"]+)"[^>]*>(.-)</a>', function(url, txt)
    txt = txt:gsub("<[^>]+>", ""):gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"'):gsub("^%s+",""):gsub("%s+$","")
    if txt == "" then txt = url end
    return "[" .. txt .. "](" .. url .. ")"
  end)
  body = body:gsub("<a[^>]*href='([^']+)'[^>]*>(.-)</a>", function(url, txt)
    txt = txt:gsub("<[^>]+>", ""):gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"'):gsub("^%s+",""):gsub("%s+$","")
    if txt == "" then txt = url end
    return "[" .. txt .. "](" .. url .. ")"
  end)
  body = body:gsub("<[^>]+>", "")
  body = body:gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"')
  body = body:gsub("\226\128\131", " ") -- U+2003 em space
  -- keycap emoji (1️⃣…) break the terminal cell grid: normalize to circled
  -- digits here, while inline code / codeblocks / tables / images are still
  -- hidden behind placeholders, so code stays byte-exact
  body = normalize_keycaps(body)

  -- 5. Restore inline codes
  body = body:gsub("\002IN(%d+)\002", function(idx)
    local code = inline_codes[tonumber(idx)] or ""
    code = code:gsub("<[^>]+>", "")
    code = code:gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"')
    code = code:gsub("\226\128\131", " ")
    code = code:gsub("^%s+", ""):gsub("%s+$", "")
    return "`" .. code .. "`"
  end)

  -- 6. Restore codeblocks with markdown triple backticks
  body = body:gsub("\001CB(%d+)\001", function(idx)
    local item = codeblocks[tonumber(idx)]
    if not item then return "" end
    local code = item.code or ""
    local lang = (item.lang or ""):lower():gsub("^%s+", ""):gsub("%s+$", "")
    if lang == "plaintext" then
      lang = ""
    elseif lang == "shell" or lang == "sh" or lang == "zsh" then
      lang = "bash"
    elseif lang == "csharp" then
      lang = "cs"
    elseif lang == "javascript" then
      lang = "js"
    elseif lang == "typescript" then
      lang = "ts"
    elseif lang == "golang" then
      lang = "go"
    elseif lang == "" then
      -- Auto-detect language when Teams sends class=""
      local c_clean = code:gsub("<[^>]+>", ""):gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"')
      if c_clean:match("%f[%w]echo%f[%W]") or c_clean:match("%f[%w]ls%f[%W]") or c_clean:match("%f[%w]cd%f[%W]")
         or c_clean:match("%f[%w]git%f[%W]") or c_clean:match("%f[%w]curl%f[%W]") or c_clean:match("%f[%w]npm%f[%W]")
         or c_clean:match("%f[%w]export%f[%W]") or c_clean:match("%f[%w]sudo%f[%W]") then
        lang = "bash"
      elseif c_clean:match("^%s*[%{%[]") and (c_clean:match(":") or c_clean:match('"')) then
        lang = "json"
      elseif c_clean:match("^%s*<[%w_%-]+") or c_clean:match("</[%w_%-]+>%s*$") then
        lang = "html"
      elseif c_clean:match("%f[%w]local%f[%W]") or c_clean:match("%f[%w]require%f[%W]") or c_clean:match("%f[%w]function%f[%W]") then
        lang = "lua"
      elseif c_clean:match("%f[%w]def%f[%W]") or c_clean:match("%f[%w]import%f[%W]") then
        lang = "python"
      elseif c_clean:lower():match("%f[%w]select%f[%W]") or c_clean:lower():match("%f[%w]from%f[%W]") then
        lang = "sql"
      end
    end

    code = code:gsub("<br%s*/?>", "\n")
    code = code:gsub("<[^>]+>", "")
    code = code:gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<"):gsub("&gt;", ">"):gsub("&quot;", '"')
    code = code:gsub("\226\128\131", " ")
    code = code:gsub("^\n+", ""):gsub("\n+$", "")

    return "\n```" .. lang .. "\n" .. code .. "\n```\n"
  end)

  -- 7. Restore image tags in their exact position
  body = body:gsub("\003IMG(%d+)\003", function(idx)
    local i = tonumber(idx)
    local src = img_srcs[i] or ""
    local b64 = src:match("/hostedContents/([^/]+)/")
    local name = "image"
    if b64 then name = b64:sub(1, 20) end
    if src:lower():find("%.gif") then name = "gif" end
    return string.format("[Image: %s - press gx to open]", name)
  end)

  -- 8. Restore Markdown tables
  body = body:gsub("\004TBL(%d+)\004", function(idx)
    return tables[tonumber(idx)] or ""
  end)

  -- restore mentions as @Name (highlight pass matches "@name" per line)
  body = body:gsub("\005MNT(%d+)\005", function(idx)
    return "@" .. (mention_names[tonumber(idx)] or "")
  end)

  body = body:gsub("^%s+", ""):gsub("%s+$", "")
  local dt = format_date(nv(m.createdDateTime) or "")
  local is_unread = is_message_unread_or_review(m, chat)
  local header = string.format("**%s** (%s):", from, dt)
  if is_unread then header = "● " .. header end
  table.insert(lines, header)
  local mid = nv(m.id)
  -- capture reply info
  local reply_preview = nil
  local reply_target = nil
  local atts = nv(m.attachments)
  if atts and type(atts) == "table" and #atts > 0 then
    for _, a in ipairs(atts) do
      if a ~= vim.NIL and nv(a.contentType) == "messageReference" then
        local content = nv(a.content) or ""
        reply_preview = content:match('"messagePreview":"([^"]+)"') or "message"
        reply_target = content:match('"messageId":"([^"]+)"')
        break
      end
    end
  end
  local deleted = nv(m.deletedDateTime)
  local hosted = nv(m.hostedContents)
  local mtype = nv(m.messageType)
  local edetail = nv(m.eventDetail)
  local rendered_file = false
  -- Adaptive Cards (bots/workflows, link previews, meeting invites) arrive as
  -- an attachment whose JSON body is never shown by the raw Graph message.
  -- Flatten the common element types into markdown instead of printing the
  -- opaque "[Attachment: application/vnd.microsoft.card.adaptive]" line.
  local function render_adaptive_card(content)
    local card = content
    if type(card) == "string" then
      local raw = card:gsub("^\239\187\191", "")
      local ok, decoded = pcall(vim.json.decode, raw)
      if not ok or type(decoded) ~= "table" then return false end
      card = decoded
    end
    if type(card) ~= "table" or card == vim.NIL then return false end
    local added = false
    local function add(line)
      added = true
      table.insert(lines, line)
    end
    local walk
    local function add_actions(actions, depth)
      if depth > 8 or type(actions) ~= "table" then return end
      for _, a in ipairs(actions) do
        if type(a) == "table" and a ~= vim.NIL then
          local title = nv(a.title) or nv(a.text)
          local typ = nv(a.type) or ""
          local url = nv(a.url)
          if title and title ~= "" then
            if typ == "Action.OpenUrl" and url and url ~= "" then
              add("  [" .. title .. "](" .. url .. ")")
            elseif typ == "Action.ShowCard" and type(nv(a.card)) == "table" then
              add("  **" .. title .. "**")
              walk(nv(nv(a.card).body), depth + 1)
            else
              add("  [" .. title .. "]")
            end
          end
        end
      end
    end
    local function add_text(el)
      local text = nv(el.text)
      if not text and type(nv(el.inlines)) == "table" then
        local parts = {}
        for _, inl in ipairs(nv(el.inlines)) do
          if type(inl) == "table" and nv(inl.text) then table.insert(parts, nv(inl.text)) end
        end
        text = table.concat(parts)
      end
      if type(text) ~= "string" or text == "" then return end
      local size = nv(el.size) or ""
      local large = size == "large" or size == "extraLarge"
      local bold = large or nv(el.weight) == "bolder"
      local subtle = nv(el.isSubtle) == true
      if large and #lines > 0 and lines[#lines] ~= "" then add("") end
      for _, line in ipairs(vim.split(text:gsub("\r\n", "\n"), "\n", { plain = true })) do
        if line == "" then
          if #lines > 0 and lines[#lines] ~= "" then add("") end
        else
          local out = line
          if bold and not out:match("^%*%*") then out = "**" .. out .. "**" end
          if subtle and not bold then out = "_" .. out .. "_" end
          add("  " .. out)
        end
      end
      if large and #lines > 0 and lines[#lines] ~= "" then add("") end
    end
    local function add_image(url, alt)
      url = nv(url)
      if type(url) ~= "string" or url == "" or url:sub(1, 5) == "data:" then return end
      table.insert(img_srcs, url)
      local name = nv(alt)
      if not name or name == "" then name = url:sub(1, 40) end
      add(string.format("  [Image: %s - press gx to open]", name))
    end
    walk = function(items, depth)
      if depth > 8 or type(items) ~= "table" then return end
      for _, el in ipairs(items) do
        if type(el) == "table" and el ~= vim.NIL then
          local typ = nv(el.type) or ""
          if typ == "TextBlock" or typ == "RichTextBlock" then
            add_text(el)
          elseif typ == "FactSet" then
            for _, f in ipairs(nv(el.facts) or {}) do
              if type(f) == "table" then
                local name, value = nv(f.title), nv(f.value)
                if name or value then
                  add("  - **" .. tostring(name or "") .. "**: " .. tostring(value or ""))
                end
              end
            end
          elseif typ == "Image" then
            add_image(nv(el.url), nv(el.altText))
          elseif typ == "ActionSet" then
            add_actions(nv(el.actions), depth + 1)
          elseif typ == "Container" or typ == "Column" or typ == "ColumnSet" then
            local bg = nv(el.backgroundImage)
            if type(bg) == "table" then add_image(nv(bg.url), nil) end
            walk(nv(el.items) or nv(el.columns), depth + 1)
          elseif typ == "Table" then
            walk(nv(el.rows), depth + 1)
          elseif typ == "TableRow" then
            walk(nv(el.cells), depth + 1)
          elseif typ == "TableCell" then
            walk(nv(el.items), depth + 1)
          else
            walk(nv(el.items) or nv(el.columns), depth + 1)
          end
        end
      end
    end
    walk(nv(card.body), 0)
    add_actions(nv(card.actions), 0)
    local select = nv(card.selectAction)
    if type(select) == "table" and nv(select.url) then
      add("  [Open](" .. nv(select.url) .. ")")
    end
    return added
  end
  local function render_attachments()
    if atts and type(atts) == "table" and #atts > 0 then
      for _, a in ipairs(atts) do
        if a == vim.NIL then goto ac end
        local ct = nv(a.contentType) or "attachment"
        if ct == "reference" then
          local hid = hosted and hosted[1] and (nv(hosted[1].id) or nv(hosted[1].contentId)) or "0"
          local contentUrl = nv(a.contentUrl) or ""
          local src = contentUrl ~= "" and contentUrl or (is_channel and string.format("https://graph.microsoft.com/v1.0/teams/%s/channels/%s/messages/%s/hostedContents/%s/$value", team_id or "", chat_id, mid or "", hid) or string.format("https://graph.microsoft.com/v1.0/chats/%s/messages/%s/hostedContents/%s/$value", chat_id, mid or "", hid))
          table.insert(img_srcs, src)
          local fname = nv(a.name) or ""
          if fname == "" and contentUrl ~= "" then fname = contentUrl:match("/([^/%?]+)%??") or "" end
          fname = fully_decode(fname):gsub("%%20"," "):gsub("%%2E","."):gsub("%%5F","_")
          if fname == "" then fname = hid ~= "0" and hid:sub(1,20) or "file" end
          local host = contentUrl:match("https://([^/]+)/") or src:match("https://([^/]+)/") or "graph.microsoft.com"
          table.insert(lines, string.format("  [File: %s (%s) - press gx to open]", fname, host))
          rendered_file = true
        elseif ct == "tabReference" and (nv(a.contentUrl) or "") == "" then
          local tname = fully_decode(nv(a.name) or "")
          local tid, ttn = parse_tab_reference(nv(a.content) or "")
          if tname == "" then tname = (ttn and fully_decode(ttn)) or "tab" end
          if tid or tname ~= "tab" then
            table.insert(lines, string.format("  [Tab: %s - resolving file...]", tname))
          else
            table.insert(lines, string.format("  [Tab: %s]", tname))
          end
        elseif ct ~= "messageReference" and nv(a.contentUrl) ~= "" and nv(a.contentUrl) ~= nil then
          local contentUrl = nv(a.contentUrl) or ""
          local src = contentUrl
          local fname = nv(a.name) or ""
          if fname == "" and contentUrl ~= "" then fname = contentUrl:match("/([^/%?]+)%??") or "" end
          fname = fully_decode(fname):gsub("%%20"," "):gsub("%%2E","."):gsub("%%5F","_")
          local host = contentUrl:match("https://([^/]+)/") or "graph.microsoft.com"
          table.insert(img_srcs, src)
          table.insert(lines, string.format("  [File: %s (%s) - press gx to open]", fname, host))
          rendered_file = true
        elseif ct == "messageReference" then goto ac
        elseif ct == "application/vnd.microsoft.card.adaptive"
            or ct:find("adaptive", 1, true) then
          if not render_adaptive_card(nv(a.content)) then
            table.insert(lines, "  [Attachment: " .. ct .. "]")
          end
        else table.insert(lines, "  " .. string.format("[Attachment: %s]", ct)) end
        ::ac::
      end
    end
    if hosted and type(hosted) == "table" and #hosted > 0 and not rendered_file then
      local hid = nv(hosted[1].id) or nv(hosted[1].contentId) or "0"
      local src = is_channel and string.format("https://graph.microsoft.com/v1.0/teams/%s/channels/%s/messages/%s/hostedContents/%s/$value", team_id or "", chat_id, mid or "", hid) or string.format("https://graph.microsoft.com/v1.0/chats/%s/messages/%s/hostedContents/%s/$value", chat_id, mid or "", hid)
      table.insert(img_srcs, src)
      local host = src:match("https://([^/]+)/") or "graph.microsoft.com"
      table.insert(lines, string.format("  [File: %s (%s) - press gx to open]", hid:sub(1,20), host))
    end
  end
  if body ~= "" or #img_srcs > 0 then
    if reply_preview then
      table.insert(lines, "  " .. string.format("_↳ reply to: %s_", reply_preview))
    end
    if body ~= "" then
      for line in body:gmatch("[^\n]+") do
        table.insert(lines, "  " .. line)
      end
    end
    render_attachments()
  else
    if deleted then
      table.insert(lines, "  " .. string.format("_Message deleted on %s_", format_date(deleted)))
    elseif atts and type(atts) == "table" and #atts > 0 then
      render_attachments()
    elseif hosted and type(hosted) == "table" and #hosted > 0 then
      render_attachments()
    elseif mtype and mtype ~= "message" then
      local otype = edetail and nv(edetail["@odata.type"]) or ""
      if otype:find("callStarted") then
        -- Graph sends initiator.user.displayName = null; fall back to the
        -- id -> name map learned from callEnded participants / members / me
        local init = "unknown"
        local ini = edetail and nv(edetail.initiator)
        local u = ini and (nv(ini.user) or ini)
        if u then
          local dn = nv(u.displayName)
          if dn and dn ~= "" then init = dn end
          if init == "unknown" then init = resolve_identity_name(nv(u.id)) or "unknown" end
        end
        table.insert(lines, "  " .. string.format("[System: Call started by %s]", init))
      elseif otype:find("callEnded") then
        local dur = edetail and (nv(edetail.callDuration) or nv(edetail.duration)) or ""
        local dur_fmt = format_iso_duration(dur)
        if dur_fmt then
          table.insert(lines, string.format("  [System: Call ended - duration %s]", dur_fmt))
        elseif dur ~= "" then
          table.insert(lines, string.format("  [System: Call ended - duration %s]", dur))
        else
          table.insert(lines, "  [System: Call ended]")
        end
      elseif otype:find("membersAdded") or otype:find("membersJoined") then
        local joined = otype:find("membersJoined") ~= nil
        local initiator = edetail and nv(edetail.initiator) and nv(nv(edetail.initiator).user) and nv(nv(nv(edetail.initiator).user).displayName) or "unknown"
        if initiator == "unknown" or initiator == "" then
          local iid = edetail and nv(edetail.initiator) and nv(nv(edetail.initiator).user) and nv(nv(nv(edetail.initiator).user).id)
          if iid then
            -- try resolve via chat members
            for _, cm in ipairs(nv(chat.members) or {}) do
              if nv(cm.userId) == iid or nv(cm.id) == iid then
                initiator = nv(cm.displayName) or initiator
                break
              end
            end
            if initiator == "unknown" or initiator == "" then
              initiator = resolve_identity_name(iid) or initiator
            end
          end
        end
        local members = nv(edetail.members)
        local names = {}
        if members and type(members) == "table" then
          for _, m in ipairs(members) do
            if m ~= vim.NIL then
              local n = nv(m.displayName)
              if not n or n == "" then
                local mid = nv(m.id)
                -- try chat members
                for _, cm in ipairs(nv(chat.members) or {}) do
                  if nv(cm.userId) == mid or nv(cm.id) == mid then
                    n = nv(cm.displayName) or mid
                    break
                  end
                end
                -- session identity (seen in other chats) before raw id
                if mid and (n == nil or n == "" or n == mid) then
                  n = resolve_identity_name(mid) or n
                end
                n = n or mid or "unknown"
              end
              table.insert(names, n)
            end
          end
        end
        local nameStr = table.concat(names, ", ")
        local hist = nv(edetail.visibleHistoryStartDateTime) and nv(edetail.visibleHistoryStartDateTime) ~= "0001-01-01T00:00:00Z" and " and shared all chat history" or ""
        if joined then
          table.insert(lines, string.format("  [System: %s joined the chat%s]", nameStr ~= "" and nameStr or initiator, hist))
        else
          table.insert(lines, string.format("  [System: %s added %s to the chat%s]", initiator, nameStr, hist))
        end
      elseif otype:find("membersDeleted") or otype:find("membersLeft") then
        local members = nv(edetail.members)
        local names = {}
        if members and type(members) == "table" then
          for _, m in ipairs(members) do
            if m ~= vim.NIL then
              local n = nv(m.displayName)
              if not n or n == "" then
                local mid = nv(m.id)
                for _, cm in ipairs(nv(chat.members) or {}) do
                  if nv(cm.userId) == mid or nv(cm.id) == mid then
                    n = nv(cm.displayName) or mid
                    break
                  end
                end
                -- session identity (seen in other chats) before raw id;
                -- truly unknown ids resolve via the /users queue + repaint
                if mid and (n == nil or n == "" or n == mid) then
                  n = resolve_identity_name(mid) or n
                end
                n = n or mid or "unknown"
              end
              table.insert(names, n)
            end
          end
        end
        local nameStr = table.concat(names, ", ")
        -- check initiator vs nameStr to decide left vs removed
        local initiator = edetail and nv(edetail.initiator) and nv(nv(edetail.initiator).user) and nv(nv(nv(edetail.initiator).user).displayName)
        if not initiator or initiator == "" then
          local iid = edetail and nv(edetail.initiator) and nv(nv(edetail.initiator).user) and nv(nv(nv(edetail.initiator).user).id)
          if iid then
            for _, cm in ipairs(nv(chat.members) or {}) do
              if nv(cm.userId) == iid or nv(cm.id) == iid then
                initiator = nv(cm.displayName) or initiator
                break
              end
            end
            if not initiator or initiator == "" then
              initiator = resolve_identity_name(iid) or initiator
            end
          end
          if not initiator or initiator == "" then initiator = nameStr end
        end
        if #names == 1 and nameStr == initiator then
          table.insert(lines, string.format("  [System: %s left the chat]", nameStr))
        else
          initiator = initiator or "unknown"
          table.insert(lines, string.format("  [System: %s removed %s from the chat]", initiator, nameStr))
        end
      elseif otype:find("chatRenamed") then
        local new_name = nv(edetail.chatDisplayName) or ""
        local renamer = edetail and nv(edetail.initiator) and nv(nv(edetail.initiator).user) and nv(nv(nv(edetail.initiator).user).displayName) or nil
        if not renamer or renamer == "" then
          renamer = edetail and nv(edetail.initiator) and nv(edetail.initiator.displayName) or nil
        end
        renamer = (renamer and renamer ~= "") and renamer or "unknown"
        if new_name ~= "" then
          table.insert(lines, string.format("  [System: %s renamed the chat to \"%s\"]", renamer, new_name))
        else
          table.insert(lines, string.format("  [System: %s renamed the chat]", renamer))
        end
      elseif edetail and type(edetail) == "table" then
        table.insert(lines, "  " .. string.format("[System event: %s]", vim.inspect(edetail):gsub("\n"," "):sub(1,80)))
      else
        table.insert(lines, "  " .. string.format("[System message: %s]", mtype))
      end
    else
      table.insert(lines, "  _no body_ (empty)")
    end
    -- images handled as placeholder, gx will download on demand
  end
  -- reactions: compact [reactions: ❌ 2 ❤️ 1] block; per-user detail on gr
  local r_order, r_groups = group_reactions(m)
  if #r_order > 0 then
    local parts = {}
    for _, rt in ipairs(r_order) do
      local g = r_groups[rt]
      local p = rt .. " " .. #g
      -- single reactor: name inline, no need to open the detail buffer
      if #g == 1 and g[1].name then p = p .. " " .. g[1].name end
      table.insert(parts, p)
    end
    table.insert(lines, "  [reactions: " .. table.concat(parts, " ") .. "]")
  end
  table.insert(lines, "")
  return {
    lines = lines,
    is_unread = is_unread,
    id = mid,
    reply_preview = reply_preview,
    reply_target = reply_target,
    img_srcs = img_srcs,
    mention_names = mention_names,
  }
end

-- foldexpr for the chats list buffer: markdown-style headers fold
-- (# level 1, ## level 2), everything else inherits. Used as
-- v:lua.require'ms-teams.ui'.list_fold_expr(v:lnum)
function M.list_fold_expr(lnum)
  local ok, line = pcall(vim.fn.getline, lnum)
  if not ok or not line then return "=" end
  local hashes = line:match("^(#+)%s")
  if hashes then
    return ">" .. math.min(#hashes, 7)
  end
  return "="
end

function M.pick_chats()
  local cache = require("ms-teams.cache")
  local buf = vim.api.nvim_create_buf(true, false)
  vim.bo[buf].filetype = "ms-teams"
  set_listed_scratch(buf, "ms-teams://list-chats")
  vim.bo[buf].modifiable = false
  -- all writes go through here: with nomodifiable, stray keystrokes can no
  -- longer shift lines and desync line_to_chat/line_to_entry maps
  local function set_list_lines(new_lines)
    vim.bo[buf].modifiable = true
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, new_lines)
    vim.bo[buf].modifiable = false
  end
  local cached = cache.load("chats", 300)
  local current_filter = nil -- shown in header
  local show_all_limit = false -- toggled by gS
  local show_unread_only = false -- toggled by U
  local enriching = false
  local enriched = {}
  -- channel latest-message probes run in the background after a render. A
  -- plain open only probes channels that already have a local read reference;
  -- R forces a round for every channel missing from list_chats.
  local channel_probe_force_next = false
  local teams_data = nil
  local teams_partial_reason = nil
  local channels_map = {}
  -- last channels load cycle hit errors (e.g. throttling): teams render a
  -- retry hint instead of a bare, ambiguous (0)
  local channels_error = false
  -- per-channel unread state from latest-message enrichment (list_channels
  -- has no preview data): cid -> {dt, ref, from_self, known_other}
  local channel_state = {}
  local function clean(s) local t = (nv(s) or ""):gsub("\n"," "):gsub("\r"," "); return t end
  -- one team at a time with a gap between requests: the old concurrent
  -- fan-out burst-tripped Graph throttling (429). cb(fetched_any); callers
  -- re-save the channels cache only when something was actually fetched,
  -- otherwise the save would keep the TTL fresh forever and plain opens
  -- would never pick up new channels.
  local function load_all_channels(teams, cb, opts)
    opts = opts or {}
    local fetched_any = false
    local had_error = false
    local i = 0
    local function next_team()
      i = i + 1
      if i > #teams then if cb then cb(fetched_any, had_error) end; return end
      local team = teams[i]
      require("ms-teams.graph").list_channels(team.id, function(channels, err, fetched, stale)
        channels_map[team.id] = channels or {}
        if fetched then fetched_any = true end
        if err or stale then had_error = true end
        vim.defer_fn(next_team, 400)
      end, opts.force and { force = true } or nil)
    end
    if #teams == 0 then if cb then cb(false, false) end; return end
    next_team()
  end
  local render_and_bind
  -- coalesce rapid background re-renders into one trailing paint: on open,
  -- cache/teams/network/channels/enrichment fire within seconds and each
  -- full set_lines + cursor reset + ts restart flickers. Explicit renders
  -- (open, R, search, :e) stay immediate and cancel any pending paint.
  local render_seq = 0
  -- boot hold: on open, background completions (teams, channels, list refresh,
  -- both enrichment batches) arrive bursting over seconds; painting each one
  -- flickers. Hold them and paint once when the burst settles (or the hold
  -- expires, so throttled stragglers can't block the paint forever).
  local uv_now = (vim.uv or vim.loop).now
  local boot_hold_until = uv_now() + 3000
  local boot_pending_args = nil
  local function request_render(chats, all_chats, is_cached, filter_term, opts)
    opts = opts or {}
    if not opts.background then
      render_seq = render_seq + 1 -- invalidate pending background paint
      boot_pending_args = nil
      render_and_bind(chats, all_chats, is_cached, filter_term)
      return
    end
    if uv_now() < boot_hold_until then
      -- still in open burst: remember latest, single paint at hold expiry
      boot_pending_args = { chats, all_chats, is_cached, filter_term }
      return
    end
    render_seq = render_seq + 1
    local my_seq = render_seq
    local args = { chats, all_chats, is_cached, filter_term }
    vim.defer_fn(function()
      if my_seq ~= render_seq then return end -- superseded
      if not vim.api.nvim_buf_is_valid(buf) then return end
      render_and_bind(args[1], args[2], args[3], args[4])
    end, 150)
  end
  vim.defer_fn(function()
    if not vim.api.nvim_buf_is_valid(buf) then return end
    local args = boot_pending_args
    boot_pending_args = nil
    if args then
      request_render(args[1], args[2], args[3], args[4]) -- immediate + invalidates
    end
  end, 3000)
  -- single-paint open gate: the first paint waits for chats AND
  -- teams/channels behind one barrier (overall timeout below) instead of
  -- painting chats instantly and repainting when teams/names/highlights
  -- trickle in. Post-paint completions keep the usual trailing-coalesce
  -- background path. Teams freshness after open is R's job (no 5s probe).
  local gate_fired = false
  local gate_chats_payload = nil
  local gate_teams_ready = false
  local function gate_fire()
    if gate_fired then return end
    gate_fired = true
    vim.schedule(function()
      if not vim.api.nvim_buf_is_valid(buf) then return end
      if gate_chats_payload then
        if gate_chats_payload.save then
          cache.save("chats", { chats = gate_chats_payload.chats })
        end
        render_and_bind(gate_chats_payload.chats, gate_chats_payload.chats, gate_chats_payload.is_cached)
      end
    end)
  end
  local function gate_check(kind, payload)
    if gate_fired then return end
    if kind == "chats" and payload then gate_chats_payload = payload end
    if kind == "teams" then gate_teams_ready = true end
    if gate_chats_payload and gate_teams_ready then gate_fire() end
  end
  -- overall timeout: paint with chats once ready even if teams lag behind;
  -- without chats there is nothing to paint (fetch error path as before)
  vim.defer_fn(function()
    if not gate_fired and gate_chats_payload and vim.api.nvim_buf_is_valid(buf) then
      gate_fire()
    end
  end, 4000)
  local function ensure_teams_open()
    local tc = cache.load("teams_associated")
    if tc and tc.teams and #tc.teams > 0 and tc.source == "associated" then
      teams_data = tc.teams
      local cm = cache.load("teams_channels")
      if cm then channels_map = cm end
      gate_check("teams")
      local fresh = tc._ts and (os.time() - tc._ts) < TEAMS_TTL
      if not fresh then
        -- stale: paint the cached list immediately and refresh once in the
        -- background (never block the first paint, never warn)
        vim.defer_fn(function()
          if not vim.api.nvim_buf_is_valid(buf) then return end
          local function repaint()
            if not vim.api.nvim_buf_is_valid(buf) then return end
            local ok, all = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
            if ok and all then
              request_render(all, all, false, current_filter or "", { background = true })
            end
          end
          require("ms-teams.graph").list_teams(function(nt, err, meta)
            if err or not nt or #nt == 0 then return end
            if meta and (meta.stale or meta.partial or meta.cached) then
              if meta and meta.stale then
                teams_partial_reason = "teams list cached; refresh unavailable (throttled)"
                repaint()
              end
              return
            end
            teams_data = nt
            teams_partial_reason = nil
            load_all_channels(nt, function(fetched, had_error)
              if fetched then cache.save("teams_channels", channels_map) end
              channels_error = had_error or false
              repaint()
            end)
          end)
        end, 1000)
      end
      return
    end
    require("ms-teams.graph").list_teams(function(nt, err, meta)
      if nt and #nt > 0 and not err then
        teams_data = nt
        teams_partial_reason = (meta and meta.partial)
          and ("teams list partial: associated teams unavailable (" .. tostring(meta.reason or "throttled") .. "); retry later")
          or nil
        if not (meta and (meta.partial or meta.cached)) then
          cache.save("teams_associated", { teams = nt, source = "associated" })
        end
        load_all_channels(nt, function(fetched, had_error)
          if fetched then cache.save("teams_channels", channels_map) end
          channels_error = had_error or false
          vim.schedule(function()
            if not vim.api.nvim_buf_is_valid(buf) then return end
            local was_fired = gate_fired
            gate_check("teams")
            if was_fired then
              -- gate already painted chats-only on timeout: fold teams in
              -- via one background repaint instead of dropping them
              local ok, all = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
              if ok and all then request_render(all, all, false, current_filter or "", { background = true }) end
            end
          end)
        end)
      else
        -- no teams (or fetch failed): open proceeds chats-only
        if vim.api.nvim_buf_is_valid(buf) then gate_check("teams") end
      end
    end)
  end
  ensure_teams_open()
  render_and_bind = function(chats, all_chats, is_cached, filter_term)
    render_seq = render_seq + 1 -- any direct paint invalidates pending background paints
    if filter_term ~= nil then current_filter = filter_term end
    if not chats or #chats == 0 then
      -- keep header with filter info even when empty
      local empty_header = "# Teams chats (0/" .. #(all_chats or chats) .. " shown"
        .. (current_filter and current_filter ~= "" and ' | filter: "' .. current_filter .. '"' or "")
        .. (is_cached and " - cached" or "") .. ")"
      local empty_lines = {
        empty_header,
        "",
        "_no matches_ — / to search, R refresh, q close",
        "",
      }
      set_list_lines(empty_lines)
      -- still bind vars so / can be retried
      pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_all_chats", all_chats or chats)
      pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_line_to_entry", {})
      vim.notify("no chats found" .. (current_filter and ' for "' .. current_filter .. '"' or ""), vim.log.levels.WARN)
      return
    end
    local hidden_path = require("ms-teams.config").options.data_dir .. "/hidden.json"
    local function load_hidden()
      if vim.fn.filereadable(hidden_path) ~= 1 then return {} end
      local ok, j = pcall(vim.json.decode, table.concat(vim.fn.readfile(hidden_path), "\n"))
      if ok and j then return j end
      return {}
    end
    local function save_hidden(ids)
      vim.fn.mkdir(vim.fn.fnamemodify(hidden_path, ":h"), "p")
      vim.fn.writefile({ vim.json.encode(ids) }, hidden_path)
      pcall(vim.fn.system, { "chmod", "600", hidden_path })
    end
    local hidden = load_hidden()
    local hidden_set = {}
    for _, id in ipairs(hidden) do hidden_set[id] = true end
    local filtered = {}
    for _, c in ipairs(chats) do
      if c ~= vim.NIL and nv(c.id) and not hidden_set[nv(c.id)] then table.insert(filtered, c) end
    end
    chats = filtered
    -- Teams' "Unread first" section sort: unread chats before read ones,
    -- then most recent activity inside each group. Compute once so the
    -- comparator does not hit the cache/unread heuristics repeatedly.
    local sort_unread = {}
    for _, c in ipairs(chats) do
      local cid = nv(c.id)
      if cid then sort_unread[cid] = has_unread(c) end
    end
    table.sort(chats, function(a, b)
      -- pin 48:notes always on top like in Teams
      if nv(a.id)=="48:notes" then return true end
      if nv(b.id)=="48:notes" then return false end
      local au = sort_unread[nv(a.id)] == true
      local bu = sort_unread[nv(b.id)] == true
      if au ~= bu then return au end
      local ap = nv(a.lastMessagePreview) and nv(nv(a.lastMessagePreview).createdDateTime)
      local bp = nv(b.lastMessagePreview) and nv(nv(b.lastMessagePreview).createdDateTime)
      local al = ap or nv(a.lastUpdatedDateTime) or ""
      local bl = bp or nv(b.lastUpdatedDateTime) or ""
      return al > bl
    end)
    -- if 48:notes was missing, graph.lua:70 already injected it, but make sure it stays inside the top 30
    do
      local idx=nil; for i,c in ipairs(chats) do if nv(c.id)=="48:notes" then idx=i; break end end
      if idx and idx>1 then local n=table.remove(chats, idx); table.insert(chats,1,n) end
    end
    local all_for_search = all_chats or vim.deepcopy(chats)
    local display = {}
    local is_filtering = current_filter and current_filter ~= ""
    for _, c in ipairs(chats) do
      local pass_unread = true
      if show_unread_only then
        local cid = nv(c.id)
        local u = cid and sort_unread[cid]
        if u == nil then u = has_unread(c) end
        pass_unread = u == true
      end
      if pass_unread then table.insert(display, c) end
    end
    -- when filtering, prioritize self-chat (1 member) > oneOnOne > rest, then by recency
    if is_filtering then
      local function is_self(chat)
        local members = nv(chat.members)
        if not members or type(members)~="table" then return false end
        local valid = 0
        for _,m in ipairs(members) do if m~=vim.NIL and nv(m.displayName) then valid=valid+1 end end
        return valid==1 and nv(chat.chatType)=="oneOnOne"
      end
      table.sort(display, function(a, b)
        local a_self = is_self(a) and 2 or 0
        local b_self = is_self(b) and 2 or 0
        if a_self ~= b_self then return a_self > b_self end
        local a_one = nv(a.chatType) == "oneOnOne" and 1 or 0
        local b_one = nv(b.chatType) == "oneOnOne" and 1 or 0
        if a_one ~= b_one then return a_one > b_one end
        local ap = nv(a.lastMessagePreview) and nv(nv(a.lastMessagePreview).createdDateTime)
        local bp = nv(b.lastMessagePreview) and nv(nv(b.lastMessagePreview).createdDateTime)
        local al = ap or nv(a.lastUpdatedDateTime) or ""
        local bl = bp or nv(b.lastUpdatedDateTime) or ""
        return al > bl
      end)
    end
    if not is_filtering and not show_all_limit and #display > 30 then
      local t = {}
      for i=1,30 do t[i]=display[i] end
      display = t
    end
    local unread_by_id = {}
    for _, c in ipairs(all_for_search) do
      local cid = nv(c.id)
      if cid then
        local u = sort_unread[cid]
        if u == nil then u = has_unread(c) end
        if u then unread_by_id[cid] = true end
      end
    end
    -- channel unread: list_channels objects carry no preview/viewpoint. Prefer
    -- the paced latest-message probe state; when it is missing or stale, local
    -- evidence (last_read override + cached/open messages) still has to win,
    -- otherwise the list disagrees with the detail pane.
    local channel_unread_memo = {}
    local function channel_is_unread(cid)
      if not cid then return false end
      local memo = channel_unread_memo[cid]
      if memo ~= nil then return memo end
      local result = false
      if unread_by_id[cid] then
        result = true
      else
        local live = channel_last_read(cid)
        local st = channel_state[cid]
        if st then
          local other_dt = st.newest_other_dt
            or ((not st.from_self) and st.dt or nil)
          if live and live ~= "" then
            -- live mr/mu override always wins over stored state
            if is_epoch_read(live) then
              result = (other_dt ~= nil and other_dt ~= "") or st.known_other == true
            else
              result = other_dt ~= nil and other_dt ~= "" and iso_gt(other_dt, live)
            end
          elseif st.ref and other_dt then
            result = iso_gt(other_dt, st.ref)
          else
            result = st.known_other == true
          end
        end
        if not result and live and live ~= "" then
          result = channel_unread_local(cid, live)
        end
      end
      channel_unread_memo[cid] = result
      return result
    end
    local header = "# Teams chats (" .. #display .. "/" .. #all_for_search .. " shown"
      .. (current_filter and current_filter ~= "" and ' | filter: "' .. current_filter .. '"' or "")
      .. (show_unread_only and " - unread only" or "")
      .. (is_cached and " - cached" or "") .. ")"
    local lines = {}
    local line_to_chat = {}
    local line_to_entry = {}
    table.insert(lines, header)
    local unread_lines = {}
    local name_counts = unique_chat_names(display)
      for _, chat in ipairs(display) do
        local base = chat_label(chat, name_counts)
        local type_icon = get_chat_type_icon(chat)
        local line = type_icon ~= "" and (type_icon .. "  " .. base) or base
        table.insert(lines, line)
      local lnum = #lines
      line_to_chat[lnum] = chat
      line_to_entry[lnum] = {type="chat", chat=chat}
      local chat_cid = nv(chat.id)
      local chat_unread = chat_cid and sort_unread[chat_cid]
      if chat_unread == nil then chat_unread = has_unread(chat) end
      if chat_unread then unread_lines[lnum] = true end
    end
    -- Teams section at bottom
    local sorted_teams = nil
    -- per-channel unread snapshot for live mr/mu updates (see update fn)
    local channel_unread = {}
    if teams_data and #teams_data > 0 then
      table.insert(lines, "")
      table.insert(lines, "# Teams (" .. #teams_data .. ")")
      if teams_partial_reason then
        table.insert(lines, "  _" .. teams_partial_reason .. "_")
      end
      sorted_teams = vim.deepcopy(teams_data)
      table.sort(sorted_teams, function(a,b) return (a.displayName or ""):lower() < (b.displayName or ""):lower() end)
      for _, team in ipairs(sorted_teams) do
        local channels = channels_map[team.id] or {}
        -- build map from channel id -> chat entry for has_unread check
        local chat_by_chid = {}
        for _, c in ipairs(all_for_search) do
          if nv(c.chatType) == "channel" and nv(c.teamId) == nv(team.id) then
            chat_by_chid[nv(c.id)] = c
          end
        end
        table.insert(lines, "## " .. clean(team.displayName) .. " (" .. #channels .. ")")
        if #channels == 0 and channels_error then
          table.insert(lines, "  _channels unavailable (throttled?) — press R to retry_")
        end
        local t_lnum = #lines
        line_to_entry[t_lnum] = {type="team", team=team}
        -- render individual channels under team (no indent, channel icon
        -- prefix like chats) with per-channel highlight
        table.sort(channels, function(a,b) return (nv(a.displayName) or ""):lower() < (nv(b.displayName) or ""):lower() end)
        local channel_icon = get_chat_type_icon({ chatType = "channel" })
        for _, ch in ipairs(channels) do
          if ch ~= vim.NIL then
            local cid = nv(ch.id)
            local cc = chat_by_chid[cid]
            local is_unread = false
            if cc then is_unread = has_unread(cc) end
            if not is_unread then is_unread = channel_is_unread(cid) end
            local ch_name = clean(nv(ch.displayName) or cid or "channel")
            local ch_line = channel_icon ~= "" and (channel_icon .. "  " .. ch_name) or ch_name
            table.insert(lines, ch_line)
            local c_lnum = #lines
            line_to_entry[c_lnum] = {type="channel", channel=ch, team=team}
            if cid then channel_unread[cid] = is_unread end
            if is_unread then unread_lines[c_lnum] = true end
          end
        end
      end
    end
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_channel_unread", channel_unread)
    -- enrich team channels missing from list_chats (e.g. Random): list_channels
    -- carries no preview/read state, so the newest message per channel must be
    -- fetched. Probes are paced; a plain open only probes channels that already
    -- have a local read reference, while R forces every missing channel.
    do
      local chat_by_chid_all = {}
      for _, c in ipairs(all_for_search) do
        if nv(c.chatType) == "channel" then
          local cid = nv(c.id)
          if cid then chat_by_chid_all[cid] = c end
        end
      end
      local missing = {}
      for _, team in ipairs(sorted_teams or {}) do
        local team_channels = channels_map[team.id] or {}
        for _, ch in ipairs(team_channels) do
          if ch ~= vim.NIL then
            local cid = nv(ch.id)
            if cid and not chat_by_chid_all[cid] then
              table.insert(missing, { cid = cid, team_id = team.id })
            end
          end
        end
      end
      local force = channel_probe_force_next
      local now = os.time()
      local auto_fetch = true
      local ok_cfg, cfg = pcall(require, "ms-teams.config")
      if ok_cfg and cfg.options and cfg.options.channels
          and cfg.options.channels.auto_fetch == false then
        auto_fetch = false
      end
      if not channel_probe_busy and now >= channel_probe_cooldown_until
          and (force or auto_fetch) then
        channel_probe_force_next = false
        local eligible = {}
        for _, item in ipairs(missing) do
          local st = channel_state[item.cid]
          local fresh = st and st.at and (now - st.at) < 900
          local recent = channel_probe_recent[item.cid]
          if force or (not fresh and (not recent or (now - recent) >= CHANNEL_PROBE_TTL)) then
            local has_ref = false
            if channel_last_read(item.cid) then
              has_ref = true
            elseif channel_seen_newest(item.cid) then
              has_ref = true
            end
            if force or has_ref then table.insert(eligible, item) end
          end
        end
        if #eligible > 0 then
          channel_probe_busy = true
          local idx, changed, failed, first_err = 0, false, 0, nil
          local function probe_finish()
            channel_probe_busy = false
            if failed > 0 and force then
              vim.schedule(function()
                vim.notify(string.format(
                  "ms-teams: channel unread check failed for %d/%d channels (%s)",
                  failed, #eligible, tostring(first_err or "?"):sub(1, 120)),
                  vim.log.levels.WARN)
              end)
            end
            if changed or channel_probe_force_next then
              vim.schedule(function()
                if vim.api.nvim_buf_is_valid(buf) then
                  request_render(all_for_search, all_for_search, false, current_filter or "", { background = true })
                end
              end)
            end
          end
          local function step()
            if not vim.api.nvim_buf_is_valid(buf) then
              channel_probe_busy = false
              return
            end
            if os.time() < channel_probe_cooldown_until then
              probe_finish()
              return
            end
            idx = idx + 1
            if idx > #eligible then probe_finish(); return end
            local item = eligible[idx]
            channel_probe_recent[item.cid] = os.time()
            require("ms-teams.graph").list_channel_messages(item.team_id, item.cid, function(msgs, err)
              if err or not msgs then
                failed = failed + 1
                if not first_err then first_err = err end
                local es = tostring(err or "")
                if es:find("TooManyRequests", 1, true) or es:find("429", 1, true) then
                  -- stop the whole round; retrying while throttled only
                  -- extends the penalty. Retry this channel after cooldown.
                  channel_probe_recent[item.cid] = nil
                  channel_probe_cooldown_until = os.time() + 300
                  probe_finish()
                  return
                end
              else
                local latest_dt, latest_self = "", false
                local other_dt = nil
                for _, m in ipairs(msgs) do
                  if m ~= vim.NIL and not is_system_message(m) then
                    local dt = nv(m.createdDateTime) or ""
                    if dt ~= "" then
                      local fr = nv(m.from) and nv(nv(m.from).user)
                      if latest_dt == "" or iso_gt(dt, latest_dt) then
                        latest_dt = dt
                        latest_self = fr ~= nil and is_from_me(fr) or false
                      end
                      if fr and not is_from_me(fr) then
                        if not other_dt or iso_gt(dt, other_dt) then other_dt = dt end
                      end
                    end
                  end
                end
                if latest_dt ~= "" then
                  local ref = channel_last_read(item.cid)
                  if not ref or ref == "" then ref = channel_seen_newest(item.cid) end
                  -- no local reference: only a recent message from someone
                  -- else is treated as unread (years-old history is not)
                  local known_other = false
                  if (not ref or ref == "") and other_dt then
                    local max_age = 30
                    if ok_cfg and cfg.options and cfg.options.channels
                        and cfg.options.channels.unread_max_age_days then
                      max_age = cfg.options.channels.unread_max_age_days
                    end
                    local cutoff = os.date("!%Y-%m-%dT%H:%M:%SZ", os.time() - max_age * 86400)
                    known_other = iso_gt(other_dt, cutoff)
                  end
                  local old = channel_state[item.cid]
                  local newst = {
                    dt = latest_dt,
                    newest_other_dt = other_dt,
                    ref = ref,
                    from_self = latest_self,
                    known_other = known_other,
                    at = os.time(),
                  }
                  if not old or old.dt ~= newst.dt
                      or old.newest_other_dt ~= newst.newest_other_dt
                      or old.ref ~= newst.ref or old.from_self ~= newst.from_self
                      or old.known_other ~= newst.known_other then
                    changed = true
                  end
                  channel_state[item.cid] = newst
                end
              end
              vim.defer_fn(step, CHANNEL_PROBE_INTERVAL_MS)
            end)
          end
          step()
        end
      end
    end
    -- dirty check to avoid flicker when content unchanged
    local do_render_list = true
    if vim.api.nvim_buf_is_valid(buf) then
      local ok_old, old = pcall(vim.api.nvim_buf_get_lines, buf, 0, -1, false)
      if ok_old and old and #old == #lines then
        local same = true
        for i = 1, #lines do if old[i] ~= lines[i] then same = false; break end end
        if same then do_render_list = false end
      end
    end
    if do_render_list then
      -- preserve view
      local win_list = vim.fn.bufwinid(buf)
      local saved = nil
      if win_list ~= -1 then saved = vim.api.nvim_win_call(win_list, function() return vim.fn.winsaveview() end) end
      set_list_lines(lines)
      if saved and win_list ~= -1 then pcall(vim.api.nvim_win_call, win_list, function() vim.fn.winrestview(saved) end) end
    end
    -- highlights re-applied only when the unread set actually changed;
    -- blind clear+re-add on every background render is itself flicker
    local sig_list = {}
    for lnum,_ in pairs(unread_lines) do table.insert(sig_list, lnum) end
    table.sort(sig_list)
    local hl_group_now = get_unread_hl_group()
    local sig = hl_group_now .. "|" .. table.concat(sig_list, ",")
    local ok_sig, prev_sig = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_unread_sig")
    if do_render_list or not (ok_sig and prev_sig == sig) then
      local ns = vim.api.nvim_create_namespace("ms_teams_unread")
      vim.api.nvim_buf_clear_namespace(buf, ns, 0, -1)
      for _, lnum in ipairs(sig_list) do vim.api.nvim_buf_add_highlight(buf, ns, hl_group_now, lnum-1,0,eol_col(buf,lnum)) end
      pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_ns", ns)
      pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_unread_sig", sig)
    end
    vim.api.nvim_buf_set_var(buf, "ms_teams_chats", display)
    vim.api.nvim_buf_set_var(buf, "ms_teams_line_to_chat", line_to_chat)
    vim.api.nvim_buf_set_var(buf, "ms_teams_line_to_entry", line_to_entry)
    vim.api.nvim_buf_set_var(buf, "ms_teams_all_chats", all_for_search)
    vim.api.nvim_buf_set_var(buf, "ms_teams_teams", teams_data)
    -- never yank cursor on background renders: only clamp if it ended out
    -- of range (e.g. list shrank); the user's position is otherwise kept
    local win_list2 = vim.fn.bufwinid(buf)
    if win_list2 ~= -1 then
      local ok_cur, cur = pcall(vim.api.nvim_win_get_cursor, win_list2)
      if ok_cur and cur then
        local lc = vim.api.nvim_buf_line_count(buf)
        if cur[1] > lc then pcall(vim.api.nvim_win_set_cursor, win_list2, {lc, 0}) end
      end
    end
    -- restart treesitter only if not active (:e detaches it); restarting on
    -- every background render re-highlights the whole buffer = flicker
    vim.defer_fn(function()
      if vim.api.nvim_buf_is_valid(buf) and vim.bo[buf].filetype == "ms-teams" then
        local ok_hl, active = pcall(function() return vim.treesitter.highlighter.active[buf] end)
        if not (ok_hl and active) then
          pcall(vim.treesitter.start, buf)
        end
      end
    end, 50)
    -- enrich oneOnOne chats that still show as oneOnOne due to $expand=lastMessagePreview only (no members)
    do
      local to_fetch, other_ids, other_seen = {}, {}, {}
      for _, c in ipairs(all_for_search) do
        if nv(c.chatType) == "oneOnOne" and nv(c.id) and not enriched[nv(c.id)] then
          local other = one_on_one_other_id(c)
          if other then
            if not resolve_identity_name(other) and not cached_other_sender_name(c)
                and not other_seen[other] then
              other_seen[other] = true
              table.insert(other_ids, other)
            end
          elseif format_chat(c):match("^oneOnOne") then
            table.insert(to_fetch, c)
          end
        end
      end
      if #other_ids > 0 then
        resolve_names_async(other_ids, function()
          vim.schedule(function()
            if not vim.api.nvim_buf_is_valid(buf) then return end
            local okAll, _ = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
            if okAll then
              request_render(all_for_search, all_for_search, false, current_filter or "", { background = true })
            end
          end)
        end)
      end
      if #to_fetch > 0 and not enriching then
        enriching = true
        local pending = #to_fetch
        for _, c in ipairs(to_fetch) do
          require("ms-teams.graph").get_chat(nv(c.id), function(full, err)
            -- mark enriched only on success: a failed fetch must retry on
            -- the next render instead of leaving "oneOnOne [19:xxxx]" stuck
            local members = full and (nv(full.members) or full.members) or nil
            if members and type(members) == "table" and #members > 0 then
              c.members = members
              enriched[nv(c.id)] = true
            end
            pending = pending - 1
            if pending == 0 then
              enriching = false
              vim.schedule(function()
                if vim.api.nvim_buf_is_valid(buf) then
                  local okAll, _ = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
                  if okAll then
                    pcall(require("ms-teams.cache").save, "chats", {chats=all_for_search})
                    request_render(all_for_search, all_for_search, false, current_filter or "", { background = true })
                  end
                end
              end)
            end
          end)
        end
      end
    end
    local function open_for(lnum, open)
      local entry = line_to_entry[lnum]
      if entry then
        if entry.type == "channel" then
          local ch = entry.channel
          local team = entry.team
          local topic = nv(ch.displayName) or ch.id
          local chat = {id=ch.id, chatType="channel", topic=topic, teamId=nv(team.id), members={}, displayName=topic}
          M.show_messages(chat, open)
          return
        elseif entry.type == "team" then
          if open == "split" then vim.cmd("split")
          elseif open == "vsplit" then vim.cmd("vsplit") end
          M.pick_teams()
          return
        elseif entry.type == "chat" then
          local chat = entry.chat
          if chat and nv(chat.id) then M.show_messages(chat, open); return end
        end
      end
      local chat = line_to_chat[lnum]
      if not chat or nv(chat.id)==nil then vim.notify("no chat on this line",vim.log.levels.WARN); return end
      M.show_messages(chat, open)
    end
    set_key(buf, "chat_list", "open", function() open_for(vim.api.nvim_win_get_cursor(0)[1],"current") end)
    set_key(buf, "chat_list", "open_split", function() open_for(vim.api.nvim_win_get_cursor(0)[1],"split") end)
    set_key(buf, "chat_list", "open_vsplit", function() open_for(vim.api.nvim_win_get_cursor(0)[1],"vsplit") end)
    set_key(buf, "chat_list", "search", function()
      vim.ui.input({prompt="Search chats (name): "}, function(q)
        if not q then return end
        local q_raw = q
        q=q:lower()
        if q=="" then
          render_and_bind(all_for_search, all_for_search, false, "")
          vim.notify("search cleared",vim.log.levels.INFO)
          return
        end
        local function do_filter(chats_to_filter)
          local filt={}
          for _,c in ipairs(chats_to_filter) do
            local name=format_chat(c):lower()
            local members=nv(c.members)
            local mstr=""
            local tstr=(nv(c.topic) or ""):lower()
            if members and type(members)=="table" then
              for _,m in ipairs(members) do
                if m~=vim.NIL then
                  if nv(m.displayName) then mstr=mstr.." "..nv(m.displayName):lower() end
                  if nv(m.email) then mstr=mstr.." "..nv(m.email):lower() end
                end
              end
            end
            if name:find(q,1,true) or mstr:find(q,1,true) or tstr:find(q,1,true) then table.insert(filt,c) end
          end
          render_and_bind(filt, chats_to_filter, false, q_raw)
          vim.notify(string.format("found %d/%d for \"%s\" (meetings included, oneOnOne first)",#filt,#chats_to_filter,q_raw),vim.log.levels.INFO)
        end
        if #all_for_search < 100 then
          vim.notify("searching over more chats (async, up to 500)...",vim.log.levels.INFO)
          require("ms-teams.graph").list_chats(function(more,err)
            if err then do_filter(all_for_search); return end
            vim.schedule(function() do_filter(more) end)
          end,{all=true,top=50,limit=500})
        else
          do_filter(all_for_search)
        end
      end)
    end)
    set_key(buf, "chat_list", "help", function()
      local items = collect_keymap_items("chat_list", {
        { "open", "open in place" },
        { "open_split", "open in horizontal split" },
        { "open_vsplit", "open in vertical split" },
        { "search", "search" },
        { "toggle_unread", "unread" },
        { "toggle_limit", "show more/less" },
        { "refresh", "refresh (incl. channels)" },
        { "hide", "hide" },
        { "mark_read", "mark read (v: selection)" },
        { "mark_unread", "mark unread (v: selection)" },
        { "user_detail", "user detail (1:1)" },
        { "help", "see keymaps" },
        { "close", "close" },
      })
      open_keymap_float("Chats keymaps", items)
    end, {desc="Teams help"})
    set_key(buf, "chat_list", "toggle_unread", function()
      show_unread_only = not show_unread_only
      render_and_bind(all_for_search, all_for_search, false, current_filter or "")
      vim.notify(show_unread_only and "Showing unread chats only" or "Showing all chats", vim.log.levels.INFO)
    end, {desc="Toggle unread only"})
    set_key(buf, "chat_list", "toggle_limit", function()
      show_all_limit = not show_all_limit
      render_and_bind(all_for_search, all_for_search, false, current_filter or "")
      vim.notify(show_all_limit and "Showing all chats" or "Showing top 30 chats", vim.log.levels.INFO)
    end, {desc="Toggle show more/less chats"})
    set_key(buf, "chat_list", "refresh", function()
      vim.notify("refreshing...",vim.log.levels.INFO)
      -- force one channel latest-message probe round on the render this
      -- refresh produces; plain opens only probe channels with local state
      channel_probe_force_next = true
      require("ms-teams.graph").list_chats(function(nc,err)
        if err then vim.notify("refresh failed: "..err,vim.log.levels.ERROR); return end
        -- Preserve members already enriched from the previous cache if the new chat does not include them
        local old_members_by_id = {}
        for _, oc in ipairs(all_for_search or {}) do
          if oc ~= vim.NIL and nv(oc.id) and oc.members and type(oc.members) == "table" and #oc.members > 0 then
            old_members_by_id[nv(oc.id)] = oc.members
          end
        end
        for _, c in ipairs(nc or {}) do
          if c ~= vim.NIL and nv(c.id) and (not c.members or type(c.members) ~= "table" or #c.members == 0) then
            if old_members_by_id[nv(c.id)] then
              c.members = old_members_by_id[nv(c.id)]
            end
          end
        end
        cache.save("chats",{chats=nc})
        require("ms-teams.graph").list_teams(function(nt, err2, meta)
          if nt and #nt>0 and not err2 then
            teams_data = nt
            teams_partial_reason = (meta and meta.partial)
              and ("teams list partial: associated teams unavailable (" .. tostring(meta.reason or "throttled") .. "); retry later")
              or nil
            if not (meta and (meta.partial or meta.cached)) then
              cache.save("teams_associated",{teams=nt, source="associated"})
            end
            if meta and meta.stale then
              -- teams were throttled and we are serving the cached list:
              -- don't fan out channel requests while throttled
              render_and_bind(nc,nc,false,"")
              vim.notify(string.format("refreshed %d chats (teams cached)", #nc), vim.log.levels.INFO)
            else
              load_all_channels(nt, function(fetched, had_error)
                if fetched then cache.save("teams_channels", channels_map) end
                channels_error = had_error or false
                render_and_bind(nc,nc,false,"")
                local suffix = (meta and meta.cached) and " (teams cached)" or ""
                vim.notify(string.format("refreshed %d chats + %d teams%s", #nc, #nt, suffix), vim.log.levels.INFO)
              end, { force = true })
            end
          else
            render_and_bind(nc,nc,false,"")
            vim.notify(string.format("refreshed %d chats", #nc), vim.log.levels.INFO)
          end
        end)
      end,{all=true,limit=100})
    end)
    set_key(buf, "chat_list", "hide", function()
      local lnum = vim.api.nvim_win_get_cursor(0)[1]
      local ok, line_to_chat = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_line_to_chat")
      if not ok or not line_to_chat[lnum] then vim.notify("no chat on this line", vim.log.levels.WARN); return end
      local chat = line_to_chat[lnum]
      local cid = nv(chat.id)
      if not cid then vim.notify("chat has no id", vim.log.levels.WARN); return end
      if cid == "48:notes" then vim.notify("Notes [48:notes] cannot be hidden", vim.log.levels.WARN); return end
      local name = format_chat(chat)
      vim.ui.input({ prompt = string.format('Are you sure you want to hide "%s"? (y/N): ', name) }, function(ans)
        if not ans or ans:lower() ~= "y" then vim.notify("cancelled", vim.log.levels.INFO); return end
        vim.notify("hiding " .. name .. "...", vim.log.levels.INFO)
        require("ms-teams.graph").hide_chat(cid, function(_, err)
          -- persists locally even if Graph fails (Chat.Read without ReadWrite)
          local hidden2 = load_hidden()
          local already=false; for _,id in ipairs(hidden2) do if id==cid then already=true; break end end
          if not already then table.insert(hidden2, cid); save_hidden(hidden2) end
          local new_all = {}
          for _,c in ipairs(all_for_search) do if nv(c.id) ~= cid then table.insert(new_all, c) end end
          all_for_search = new_all
          cache.save("chats", { chats = new_all })
          vim.schedule(function()
            if vim.api.nvim_buf_is_valid(buf) then
              render_and_bind(new_all, new_all, false, current_filter or "")
              if err then
                vim.notify('hidden locally "' .. name .. '" (Graph hide requires Chat.ReadWrite → hidden persistently outside the top 20, R respects it)', vim.log.levels.WARN)
              else
                vim.notify('hidden "' .. name .. '" (Graph hideForUser)', vim.log.levels.INFO)
              end
            end
          end)
        end)
      end)
    end, { desc="Hide chat (Graph POST /chats/{id}/hide)" })
    local function chat_at_line(lnum)
      -- returns chat, is_channel or nil (team headers / blanks -> nil)
      local ok_entry, line_to_entry = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_line_to_entry")
      local entry = (ok_entry and type(line_to_entry) == "table") and line_to_entry[lnum] or nil
      local chat, is_channel = nil, false
      if type(entry) == "table" and entry.type == "channel" and entry.channel then
        if not nv(entry.channel.id) then return nil end
        chat = { id = nv(entry.channel.id), chatType = "channel" }
        is_channel = true
      elseif type(entry) == "table" and entry.type == "chat" and entry.chat then
        chat = entry.chat
      else
        local ok, line_to_chat = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_line_to_chat")
        if not ok or type(line_to_chat) ~= "table" or not line_to_chat[lnum] then
          return nil
        end
        chat = line_to_chat[lnum]
      end
      if not nv(chat.id) then return nil end
      -- channel-type chats listed as regular lines also have no server read state
      if nv(chat.chatType) == "channel" then is_channel = true end
      return chat, is_channel
    end
    local function chat_line_name(chat, is_channel, lnum)
      if is_channel then
        local ok_entry, line_to_entry = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_line_to_entry")
        local entry = (ok_entry and type(line_to_entry) == "table") and line_to_entry[lnum] or nil
        if type(entry) == "table" and entry.channel and nv(entry.channel.displayName) then
          return nv(entry.channel.displayName)
        end
        return nv(chat.id)
      end
      return format_chat(chat)
    end
    local function mark_chat_read_local(chat, cid)
      local now_iso = os.date("!%Y-%m-%dT%H:%M:%SZ")
      require("ms-teams.cache").set_last_read(cid, now_iso)
      require("ms-teams.cache").clear_review_from(cid)
      chat.viewpoint = chat.viewpoint or {}
      if chat.viewpoint == vim.NIL then chat.viewpoint = {} end
      chat.viewpoint.lastMessageReadDateTime = now_iso
      -- clears highlight on this list + any other list buffer, no re-render
      M.update_chat_list_unread_state(cid, false)
      pcall(M.reload_notifications_buffers)
    end
    set_key(buf, "chat_list", "mark_read", function()
      local lnum = vim.api.nvim_win_get_cursor(0)[1]
      local chat, is_channel = chat_at_line(lnum)
      if not chat then vim.notify("no chat on this line", vim.log.levels.WARN); return end
      local cid = nv(chat.id)
      local name = chat_line_name(chat, is_channel, lnum)
      -- instant feedback: apply locally first, sync remote in background
      mark_chat_read_local(chat, cid)
      vim.notify("marked as read: " .. name, vim.log.levels.INFO)
      if not is_channel then
        require("ms-teams.graph").mark_chat_read(cid, function(_, err)
          if err then
            vim.schedule(function()
              vim.notify("mark_chat_read remote failed: " .. tostring(err), vim.log.levels.WARN)
            end)
          end
        end)
      end
    end, { desc = "Mark chat on line as read" })
    set_key(buf, "chat_list", "mark_read", function()
      -- x-mode Lua callbacks run while STILL in visual mode, when '< and '>
      -- are stale (unset on first use -> "no chats in selection", then the
      -- retry works). Exit first so marks reflect this selection.
      vim.api.nvim_feedkeys(vim.api.nvim_replace_termcodes("<Esc>", true, false, true), "nx", false)
      local s = vim.fn.getpos("'<")[2]
      local e = vim.fn.getpos("'>")[2]
      if s > e then s, e = e, s end
      local targets, seen, skipped = {}, {}, 0
      for lnum = s, e do
        local chat, is_channel = chat_at_line(lnum)
        local cid = chat and nv(chat.id) or nil
        if not cid then
          skipped = skipped + 1
        elseif not seen[cid] then
          seen[cid] = true
          table.insert(targets, { chat = chat, cid = cid, is_channel = is_channel })
        end
      end
      if #targets == 0 then vim.notify("no chats in selection", vim.log.levels.WARN); return end
      -- instant feedback for all, remotes sync in background afterwards
      for _, t in ipairs(targets) do
        mark_chat_read_local(t.chat, t.cid)
      end
      local msg = string.format("marked as read: %d chat%s", #targets, #targets == 1 and "" or "s")
      if skipped > 0 then msg = msg .. string.format(" (%d line%s skipped)", skipped, skipped == 1 and "" or "s") end
      vim.notify(msg, vim.log.levels.INFO)
      local remote_errors = {}
      local pending_remote = 0
      for _, t in ipairs(targets) do
        if not t.is_channel then
          pending_remote = pending_remote + 1
          require("ms-teams.graph").mark_chat_read(t.cid, function(_, err)
            if err then table.insert(remote_errors, t.cid) end
            pending_remote = pending_remote - 1
            if pending_remote == 0 and #remote_errors > 0 then
              vim.schedule(function()
                vim.notify("remote failed: " .. table.concat(remote_errors, ", "):sub(1, 300), vim.log.levels.WARN)
              end)
            end
          end)
        end
      end
    end, { desc = "Mark selected chats as read" }, "x")
    local function mark_chat_unread_local(chat, cid, is_channel)
      local cache = require("ms-teams.cache")
      if is_channel then
        -- channels carry no server read state; epoch override forces unread
        cache.set_last_read(cid, "1970-01-01T00:00:00Z")
      else
        cache.clear_last_read(cid)
      end
      -- review flag: detail highlights everything incl. own (mu contract)
      cache.set_review_from(cid, "1970-01-01T00:00:00Z")
      chat.viewpoint = chat.viewpoint or {}
      if chat.viewpoint == vim.NIL then chat.viewpoint = {} end
      chat.viewpoint.lastMessageReadDateTime = "1970-01-01T00:00:00Z"
      M.update_chat_list_unread_state(cid, true)
      pcall(M.reload_notifications_buffers)
    end
    set_key(buf, "chat_list", "mark_unread", function()
      local lnum = vim.api.nvim_win_get_cursor(0)[1]
      local chat, is_channel = chat_at_line(lnum)
      if not chat then vim.notify("no chat on this line", vim.log.levels.WARN); return end
      local cid = nv(chat.id)
      local name = chat_line_name(chat, is_channel, lnum)
      -- instant feedback: apply locally first, sync remote in background
      mark_chat_unread_local(chat, cid, is_channel)
      vim.notify("marked as unread: " .. name, vim.log.levels.INFO)
      if not is_channel then
        require("ms-teams.graph").mark_chat_unread(cid, function(_, err)
          if err then
            vim.schedule(function()
              vim.notify("mark_chat_unread remote failed: " .. tostring(err), vim.log.levels.WARN)
            end)
          end
        end)
      end
    end, { desc = "Mark chat on line as unread" })
    set_key(buf, "chat_list", "mark_unread", function()
      -- same as visual mr: exit visual first so '< / '> are current
      vim.api.nvim_feedkeys(vim.api.nvim_replace_termcodes("<Esc>", true, false, true), "nx", false)
      local s = vim.fn.getpos("'<")[2]
      local e = vim.fn.getpos("'>")[2]
      if s > e then s, e = e, s end
      local targets, seen, skipped = {}, {}, 0
      for lnum = s, e do
        local chat, is_channel = chat_at_line(lnum)
        local cid = chat and nv(chat.id) or nil
        if not cid then
          skipped = skipped + 1
        elseif not seen[cid] then
          seen[cid] = true
          table.insert(targets, { chat = chat, cid = cid, is_channel = is_channel })
        end
      end
      if #targets == 0 then vim.notify("no chats in selection", vim.log.levels.WARN); return end
      -- instant feedback for all, remotes sync in background afterwards
      for _, t in ipairs(targets) do
        mark_chat_unread_local(t.chat, t.cid, t.is_channel)
      end
      local msg = string.format("marked as unread: %d chat%s", #targets, #targets == 1 and "" or "s")
      if skipped > 0 then msg = msg .. string.format(" (%d line%s skipped)", skipped, skipped == 1 and "" or "s") end
      vim.notify(msg, vim.log.levels.INFO)
      local remote_errors = {}
      local pending_remote = 0
      for _, t in ipairs(targets) do
        if not t.is_channel then
          pending_remote = pending_remote + 1
          require("ms-teams.graph").mark_chat_unread(t.cid, function(_, err)
            if err then table.insert(remote_errors, t.cid) end
            pending_remote = pending_remote - 1
            if pending_remote == 0 and #remote_errors > 0 then
              vim.schedule(function()
                vim.notify("remote failed: " .. table.concat(remote_errors, ", "):sub(1, 300), vim.log.levels.WARN)
              end)
            end
          end)
        end
      end
    end, { desc = "Mark selected chats as unread" }, "x")
    set_key(buf, "chat_list", "user_detail", function()
      local lnum = vim.api.nvim_win_get_cursor(0)[1]
      local chat = chat_at_line(lnum)
      if not chat then
        vim.notify("no chat on this line", vim.log.levels.WARN)
        return
      end
      M.show_user_from_chat(chat)
    end, { desc = "User detail (1:1 chats)" })
    set_key(buf, "chat_list", "close", function() vim.api.nvim_buf_delete(buf,{force=true}) end)
    -- per-buffer group with clear: render_and_bind re-registers keymaps on every
    -- render; without clear, one :e would fire N accumulated handlers (Nx logs)
    local list_grp = vim.api.nvim_create_augroup("MsTeamsListRefresh" .. buf, { clear = true })
    vim.api.nvim_create_autocmd("BufReadCmd", { group = list_grp, buffer = buf, callback = function()
      local lines = vim.api.nvim_buf_get_lines(buf, 0, -1, false)
      if #lines == 1 and lines[1] == "" then
        local ok2, old_all2 = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
        if ok2 and old_all2 and #old_all2 > 0 then
          render_and_bind(old_all2, old_all2, true, current_filter or "")
        end
      end
      vim.schedule(function()
        if not vim.api.nvim_buf_is_valid(buf) then return end
        local ok, old_all = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
        vim.notify("refreshing...", vim.log.levels.INFO)
        require("ms-teams.graph").list_chats(function(nc, err)
          if err then vim.notify("refresh failed: " .. err, vim.log.levels.ERROR); return end
          -- Preserve members already enriched if the new fetch does not include them
          local old_mem = {}
          if ok and old_all then
            for _, oc in ipairs(old_all) do
              if oc ~= vim.NIL and nv(oc.id) and oc.members and type(oc.members) == "table" and #oc.members > 0 then
                old_mem[nv(oc.id)] = oc.members
              end
            end
          end
          for _, c in ipairs(nc or {}) do
            if c ~= vim.NIL and nv(c.id) and (not c.members or type(c.members) ~= "table" or #c.members == 0) then
              if old_mem[nv(c.id)] then c.members = old_mem[nv(c.id)] end
            end
          end
          cache.save("chats", { chats = nc })
          vim.schedule(function()
            if not vim.api.nvim_buf_is_valid(buf) then return end
            local changed = true
            if ok and old_all and #nc == #old_all then
              changed = false
              for i, c in ipairs(nc) do
                local oid = old_all[i] and old_all[i].id
                if c.id ~= oid then changed = true; break end
              end
            end
            if changed then
              render_and_bind(nc, nc, false, "")
              vim.notify(string.format("refreshed %d chats", #nc), vim.log.levels.INFO)
            else
              vim.notify("already up to date", vim.log.levels.INFO)
            end
          end)
        end, { all = true, limit = 100 })
      end)
    end })
  end
  -- expose render fn immediately (before any list_chats call) so background
  -- refreshes (e.g. after davmail re-auth, watch poll) can update even
  -- never-rendered buffers stuck on "Loading chats..."; coalesced as
  -- background so it merges with any in-flight enrichment paint
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_render_and_bind", function(a, b, c)
    request_render(a, b, c, nil, { background = true })
  end)
  -- markdown-style folds for the list buffer (za/zo/zc on # / ## headers).
  -- foldmethod is window-local: apply to the current window now and to any
  -- window showing this buffer later via BufWinEnter.
  local function apply_list_folds(win)
    if not win or win == -1 or not vim.api.nvim_win_is_valid(win) then return end
    pcall(vim.api.nvim_set_option_value, "foldmethod", "expr", { win = win })
    pcall(vim.api.nvim_set_option_value, "foldexpr", "v:lua.require'ms-teams.ui'.list_fold_expr(v:lnum)", { win = win })
    pcall(vim.api.nvim_set_option_value, "foldenable", true, { win = win })
    pcall(vim.api.nvim_set_option_value, "foldlevel", 99, { win = win })
  end
  -- separate group (not cleared by per-render group above): keep folds when
  -- this buffer is displayed in any window (splits, revisits)
  local fold_grp = vim.api.nvim_create_augroup("MsTeamsListFolds" .. buf, { clear = true })
  vim.api.nvim_create_autocmd("BufWinEnter", { group = fold_grp, buffer = buf, callback = function()
    for _, w in ipairs(vim.fn.win_findbuf(buf)) do apply_list_folds(w) end
  end })
  -- oneOnOne names: list_chats ships $expand=lastMessagePreview without
  -- members, so format_chat falls back to "oneOnOne [19:xxxx]". Resolve
  -- BEFORE the first paint to avoid the unresolved flicker / stuck names;
  -- 2.5s safety timeout paints anyway with whatever resolved.
  local function resolve_list_names(chats, cb)
    -- attach disk cache first (fetch-once across opens)
    do
      local cache_mod = require("ms-teams.cache")
      for _, c in ipairs(chats or {}) do
        if c ~= vim.NIL and nv(c.chatType) == "oneOnOne" and format_chat(c):match("^oneOnOne") then
          local mem = cache_mod.get_cached_members(nv(c.id))
          if mem then c.members = mem end
        end
      end
    end
    local to_fetch, other_ids, other_seen = {}, {}, {}
    for _, c in ipairs(chats or {}) do
      if c ~= vim.NIL and nv(c.chatType) == "oneOnOne" and nv(c.id) and not enriched[nv(c.id)] then
        local other = one_on_one_other_id(c)
        if other then
          if not resolve_identity_name(other) and not cached_other_sender_name(c)
              and not other_seen[other] then
            other_seen[other] = true
            table.insert(other_ids, other)
          end
        elseif format_chat(c):match("^oneOnOne") then
          table.insert(to_fetch, c)
        end
      end
    end
    if #other_ids > 0 then
      resolve_names_async(other_ids, function()
        vim.schedule(function()
          if not vim.api.nvim_buf_is_valid(buf) then return end
          local ok, all = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_all_chats")
          if ok and all then
            request_render(all, all, false, current_filter or "", { background = true })
          end
        end)
      end)
    end
    if #to_fetch == 0 then cb(); return end
    local done = false
    local pending = #to_fetch
    local function finish_once()
      if done then return end
      done = true
      cb()
    end
    vim.defer_fn(finish_once, 2500)
    for _, c in ipairs(to_fetch) do
      graph.get_chat(nv(c.id), function(full)
        local members = full and (nv(full.members) or full.members) or nil
        if members and type(members) == "table" and #members > 0 then
          c.members = members
          enriched[nv(c.id)] = true
          pcall(require("ms-teams.cache").save_cached_members, nv(c.id), members)
        end
        pending = pending - 1
        if pending <= 0 then finish_once() end
      end)
    end
  end
  -- early guards: buffer keymaps + line maps only exist after the first
  -- real render (resolve/fetch can take seconds on first open); without
  -- these, mr/mu during loading fall through to builtins (mark-set in
  -- normal mode, E21 lowercase attempt in visual). First real render
  -- replaces these with the working mappings (same lhs/mode/buffer).
  local function list_not_ready()
    vim.notify("chat list not ready yet, try again in a moment", vim.log.levels.INFO)
  end
  set_key(buf, "chat_list", "mark_read", list_not_ready)
  set_key(buf, "chat_list", "mark_read", list_not_ready, nil, "x")
  set_key(buf, "chat_list", "mark_unread", list_not_ready)
  set_key(buf, "chat_list", "mark_unread", list_not_ready, nil, "x")
  if cached and cached.chats and #cached.chats>0 then
    set_list_lines({"# Teams chats (cached)","", "Loading chats...",""})
    vim.api.nvim_win_set_buf(0, buf)
    apply_list_folds(vim.api.nvim_get_current_win())
    vim.schedule(function()
      if vim.api.nvim_buf_is_valid(buf) then
        resolve_list_names(cached.chats, function()
          gate_check("chats", { chats = cached.chats, is_cached = true })
        end)
      end
    end)
    -- NOTE: no +100ms full freshness fetch here anymore: watch already
    -- re-saves the chats cache every poll (60s) and R forces a refresh;
    -- that check cost ~5 graph calls (4 pages + 48:notes) per open.
    return
  end
  set_list_lines({"# Teams chats","","Loading chats...",""})
  vim.api.nvim_win_set_buf(0, buf)
  apply_list_folds(vim.api.nvim_get_current_win())
  graph.list_chats(function(chats, err)
    if err then vim.notify("ms-teams list_chats: "..err,vim.log.levels.ERROR); return end
    -- Preserve members if they came from the previous cache
    local old_cached = cache.load("chats", 3600)
    if old_cached and old_cached.chats then
      local mem_map = {}
      for _, oc in ipairs(old_cached.chats) do
        if oc ~= vim.NIL and nv(oc.id) and oc.members and type(oc.members) == "table" and #oc.members > 0 then
          mem_map[nv(oc.id)] = oc.members
        end
      end
      for _, c in ipairs(chats or {}) do
        if c ~= vim.NIL and nv(c.id) and (not c.members or type(c.members) ~= "table" or #c.members == 0) then
          if mem_map[nv(c.id)] then c.members = mem_map[nv(c.id)] end
        end
      end
    end
    -- ensure 48:notes (real self chat with 123/hola + 19/01/2024 link) even if /me/chats does not paginate it with limit 100
    local has_notes = false
    for _,c in ipairs(chats or {}) do if nv(c.id)=="48:notes" then has_notes=true; break end end
    local function finish(all)
      resolve_list_names(all, function()
        gate_check("chats", { chats = all, is_cached = false, save = true })
      end)
    end
    if has_notes then finish(chats); return end
    require("ms-teams.graph").get_chat("48:notes", function(note, err2)
      if note and not err2 then table.insert(chats, 1, note) end
      finish(chats)
    end)
  end, {all=true,limit=100})
end

function M.update_chat_list_unread_state(chat_id, is_unread)
  local ns = vim.api.nvim_create_namespace("ms_teams_unread")
  local hl_group = get_unread_hl_group()
  local now_iso = os.date("!%Y-%m-%dT%H:%M:%SZ")
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b):find("ms%-teams://.*chats") then
      local ok_map, line_to_chat = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_line_to_chat")
      if ok_map and line_to_chat then
        for lnum, c in pairs(line_to_chat) do
          if nv(c.id) == chat_id then
            -- Update local chat viewpoint object inside line_to_chat
            c.viewpoint = c.viewpoint or {}
            if c.viewpoint == vim.NIL then c.viewpoint = {} end
            if is_unread then
              c.viewpoint.lastMessageReadDateTime = "1970-01-01T00:00:00Z"
            else
              c.viewpoint.lastMessageReadDateTime = now_iso
            end
            vim.api.nvim_buf_clear_namespace(b, ns, lnum - 1, lnum)
            if is_unread then
              vim.api.nvim_buf_add_highlight(b, ns, hl_group, lnum - 1, 0, eol_col(b, lnum))
            end
          end
        end
        pcall(vim.api.nvim_buf_set_var, b, "ms_teams_line_to_chat", line_to_chat)
      end
      -- Also update Teams section channel/team lines (channels are not in
      -- line_to_chat; their unread state lives in ms_teams_channel_unread)
      local ok_entry, line_to_entry = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_line_to_entry")
      if ok_entry and type(line_to_entry) == "table" then
        local ok_chan, chan_map = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_channel_unread")
        if not (ok_chan and type(chan_map) == "table") then chan_map = {} end
        chan_map[chat_id] = is_unread
        pcall(vim.api.nvim_buf_set_var, b, "ms_teams_channel_unread", chan_map)
        for lnum, e in pairs(line_to_entry) do
          if type(e) == "table" and e.type == "channel" and e.channel and nv(e.channel.id) == chat_id then
            vim.api.nvim_buf_clear_namespace(b, ns, lnum - 1, lnum)
            if is_unread then
              vim.api.nvim_buf_add_highlight(b, ns, hl_group, lnum - 1, 0, eol_col(b, lnum))
            end
          end
        end
      end
      -- Also update ms_teams_all_chats list if present
      local ok_all, all_chats = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_all_chats")
      if ok_all and all_chats then
        for _, c in ipairs(all_chats) do
          if nv(c.id) == chat_id then
            c.viewpoint = c.viewpoint or {}
            if c.viewpoint == vim.NIL then c.viewpoint = {} end
            if is_unread then
              c.viewpoint.lastMessageReadDateTime = "1970-01-01T00:00:00Z"
            else
              c.viewpoint.lastMessageReadDateTime = now_iso
            end
          end
        end
        pcall(vim.api.nvim_buf_set_var, b, "ms_teams_all_chats", all_chats)
      end
    end
  end
  -- Persist to chats cache so reopening MSTeamsChats keeps the new state
  local ok_cache, cache = pcall(require, "ms-teams.cache")
  if ok_cache and cache then
    local ok_load, loaded = pcall(cache.load, "chats")
    if ok_load and loaded and loaded.chats then
      local changed = false
      for _, c in ipairs(loaded.chats) do
        if nv(c.id) == chat_id then
          c.viewpoint = c.viewpoint or {}
          if c.viewpoint == vim.NIL then c.viewpoint = {} end
          local new_val = is_unread and "1970-01-01T00:00:00Z" or now_iso
          if nv(c.viewpoint.lastMessageReadDateTime) ~= new_val then
            c.viewpoint.lastMessageReadDateTime = new_val
            changed = true
          end
        end
      end
      if changed then pcall(cache.save, "chats", loaded) end
    end
  end
  -- Unread-first ordering can move rows after mr/mu/watch updates. Repaint
  -- the list in the background; request_render coalesces bursts.
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b)
        and vim.api.nvim_buf_get_name(b):find("ms%-teams://.*chats") then
      local ok_all, all = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_all_chats")
      local ok_render, render = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_render_and_bind")
      if ok_all and type(all) == "table" and ok_render and type(render) == "function" then
        vim.schedule(function()
          if vim.api.nvim_buf_is_valid(b) then pcall(render, all, all, false) end
        end)
      end
    end
  end
end

-- Diagnose unread state for chats matching substr across buf vars, disk
-- cache and fresh fetch. Usage: :MSTeamsDebugUnread 9ac8b6e1
function M.debug_unread_state(substr)
  substr = substr or ""
  local lines = {}
  local function snap_into(t, tag, chat)
    if not chat or chat == vim.NIL then return end
    local id = nv(chat.id)
    if not id or (substr ~= "" and not id:find(substr, 1, true)) then return end
    if #t >= 12 then return end
    local cache = require("ms-teams.cache")
    local override = cache.get_last_read(id)
    local vp = nv(chat.viewpoint)
    local lr = vp and nv(vp.lastMessageReadDateTime)
    local pv = nv(chat.lastMessagePreview)
    local lu = pv and nv(pv.createdDateTime)
    local from = pv and nv(pv.from) and nv(nv(pv.from).user)
    table.insert(t, string.format("%s %s unread=%s override=%s vp=%s prev=%s from=%s",
      tag, id:sub(1, 20), tostring(has_unread(chat)), tostring(override),
      tostring(lr), tostring(lu), from and (nv(from.displayName) or "?") or "nil"))
  end
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b):find("ms%-teams://.*chats") then
      local ok, allc = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_all_chats")
      if ok and type(allc) == "table" then
        for _, c in ipairs(allc) do snap_into(lines, "bufvar", c) end
      end
    end
  end
  local okc, cc = pcall(require("ms-teams.cache").load, "chats")
  if okc and cc and cc.chats then
    for _, c in ipairs(cc.chats) do snap_into(lines, "disk", c) end
  end
  vim.notify(table.concat(lines, "\n") .. "\n(fetching fresh...)", vim.log.levels.INFO)
  require("ms-teams.graph").list_chats(function(chats, err)
    vim.schedule(function()
      if err then vim.notify("debug fetch err: " .. tostring(err):sub(1, 120), vim.log.levels.WARN); return end
      local out2 = {}
      for _, c in ipairs(chats or {}) do snap_into(out2, "fresh", c) end
      vim.notify(#out2 > 0 and table.concat(out2, "\n") or "(no match in fresh fetch)", vim.log.levels.INFO)
    end)
  end, { all = true, limit = 200 })
end

-- Reconcile open list buffers' highlights with fresh server data, in both
-- directions. The watch only ever lights lines up; without this, chats read
-- elsewhere keep stale highlights (and newly-read ones stay lit) until R.
function M.sync_list_highlights(fresh_chats)
  if not fresh_chats or #fresh_chats == 0 then return end
  local fresh_by_id = {}
  for _, c in ipairs(fresh_chats) do
    if c ~= vim.NIL and nv(c.id) then fresh_by_id[nv(c.id)] = c end
  end
  local ns = vim.api.nvim_create_namespace("ms_teams_unread")
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b):find("ms%-teams://.*chats") then
      local ok_map, line_to_chat = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_line_to_chat")
      if ok_map and type(line_to_chat) == "table" then
        local ok_marks, marks = pcall(vim.api.nvim_buf_get_extmarks, b, ns, { 0, 0 }, { -1, -1 }, {})
        local lit = {}
        if ok_marks and marks then
          for _, m in ipairs(marks) do lit[m[1] + 1] = true end
        end
        for lnum, c in pairs(line_to_chat) do
          local cid = nv(c.id)
          local fresh = cid and fresh_by_id[cid]
          if fresh then
            local want = has_unread(fresh)
            -- lit[lnum] is nil for unlit rows; compare against false
            -- explicitly (false ~= nil counted every read row as a diff,
            -- "fixing" 23 phantom rows on every watch poll)
            local is_lit = lit[lnum] == true
            if want ~= is_lit then
              if not want then
                -- only clear on solid evidence: a missing preview means
                -- incomplete data, not "read" (would poison viewpoint+cache)
                local pv = nv(fresh.lastMessagePreview)
                if not (pv and pv ~= vim.NIL and nv(pv.createdDateTime)) then
                  goto continue_sync
                end
              end
              M.update_chat_list_unread_state(cid, want)
            end
            ::continue_sync::
          end
        end
      end
    end
  end
end

function M.refresh_chats_background(cb)
  local cache = require("ms-teams.cache")
  local graph = require("ms-teams.graph")
  -- dedupe: auth exit-0 can fire this repeatedly (login retries), and a
  -- fresh cache means watch (60s poll) already covers it - skip instead
  -- of stacking full paged fetches + 48:notes rounds
  if refresh_inflight then
    if cb then cb(nil, "refresh already in flight") end
    return
  end
  if cache.is_fresh("chats", 60) then
    if cb then cb(nil, "cache fresh") end
    return
  end
  refresh_inflight = true
  vim.notify("MSTeams: updating chat list in the background...", vim.log.levels.INFO)
  graph.list_chats(function(new_chats, err)
    refresh_inflight = false
    if err or not new_chats then
      vim.schedule(function()
        vim.notify("MSTeams: failed to update chat list: " .. tostring(err), vim.log.levels.WARN)
        if cb then cb(nil, err) end
      end)
      return
    end

    -- Preserve / fetch 48:notes if needed
    local has_notes = false
    for _, c in ipairs(new_chats) do
      if nv(c.id) == "48:notes" then has_notes = true; break end
    end

    local function finish_update(all_chats)
      cache.save("chats", { chats = all_chats })
      vim.schedule(function()
        for _, b in ipairs(vim.api.nvim_list_bufs()) do
          if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b):find("ms%-teams://.*chats") then
            local ok_render, render_fn = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_render_and_bind")
            if ok_render and type(render_fn) == "function" then
              render_fn(all_chats, all_chats, false)
            end
          end
        end
        vim.notify("MSTeams: chat list updated", vim.log.levels.INFO)
        if cb then cb(all_chats, nil) end
      end)
    end

    if has_notes then
      finish_update(new_chats)
    else
      graph.get_chat("48:notes", function(note, _)
        if note then table.insert(new_chats, 1, note) end
        finish_update(new_chats)
      end)
    end
  end, { all = true, limit = 100 })
end

-- search helpers: jump to message after loading history if needed
-- Graph exposes the same chat id as @thread.v2 or @thread.tacv2 depending on
-- the endpoint; normalize before comparing buffer identities.
local function normalize_chat_id(id)
  if not id or id == "" then return id end
  return (id:gsub("@thread%.tacv2$", "@thread.v2"))
end

local function detail_chat_id(buf)
  local ok, id = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_chat_id")
  if ok and type(id) == "string" and id ~= "" then return id end
  return nil
end

-- Temporary red underline over the whole message; removed after 2s. The
-- highlight only sets the underline colour, so the text keeps the user's
-- colorscheme foreground. The normal Search highlight (hlsearch) stays until
-- :nohlsearch.
local search_flash_ns = vim.api.nvim_create_namespace("ms_teams_search_flash")
local search_flash_token = {}
local function flash_message(detail_buf, lnum)
  if not detail_buf or not vim.api.nvim_buf_is_valid(detail_buf) then return end
  local last = vim.api.nvim_buf_line_count(detail_buf)
  if lnum < 1 or lnum > last then return end

  -- the next message header (from the id map) bounds the block; the footer
  -- bounds the last message
  local stop = last + 1
  local ok_map, id_map = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_id_to_lnum")
  if ok_map and type(id_map) == "table" then
    for _, h in pairs(id_map) do
      if h > lnum and h < stop then stop = h end
    end
  end
  for i = lnum, last do
    local line = vim.api.nvim_buf_get_lines(detail_buf, i - 1, i, false)[1] or ""
    if i > lnum and (line:match("^%-%-%-") or line:match("^Chat:") or line:match("^Hints:")) then
      if i < stop then stop = i end
      break
    end
  end

  vim.api.nvim_set_hl(0, "MsTeamsSearchFlash", { underline = true, sp = "Red", default = true })
  vim.api.nvim_buf_clear_namespace(detail_buf, search_flash_ns, 0, -1)
  for i = lnum, stop - 1 do
    local line = vim.api.nvim_buf_get_lines(detail_buf, i - 1, i, false)[1] or ""
    if #line > 0 then
      pcall(vim.api.nvim_buf_add_highlight, detail_buf, search_flash_ns, "MsTeamsSearchFlash", i - 1, 0, #line)
    end
  end

  local token = {}
  search_flash_token[detail_buf] = token
  vim.defer_fn(function()
    if search_flash_token[detail_buf] ~= token then return end
    search_flash_token[detail_buf] = nil
    if vim.api.nvim_buf_is_valid(detail_buf) then
      pcall(vim.api.nvim_buf_clear_namespace, detail_buf, search_flash_ns, 0, -1)
    end
  end, 2000)
end

local function jump_to_message(detail_buf, lnum, query, keep_focus)
  if not vim.api.nvim_buf_is_valid(detail_buf) then return end
  local cur_win = vim.api.nvim_get_current_win()
  local win = vim.fn.bufwinid(detail_buf)
  if win == -1 then
    -- The chat exists but has no window: show it in a vertical split so the
    -- search results stay visible, then jump there.
    if not pcall(vim.cmd, "vsplit") then
      vim.notify("could not open a vertical split; showing the chat here", vim.log.levels.WARN)
    end
    vim.api.nvim_win_set_buf(0, detail_buf)
    win = vim.api.nvim_get_current_win()
  elseif not keep_focus then
    vim.api.nvim_set_current_win(win)
  end
  local line_count = vim.api.nvim_buf_line_count(detail_buf)
  if lnum < 1 or lnum > line_count then
    vim.notify("ms-teams: message position changed (buffer re-rendered), press <CR> again", vim.log.levels.WARN)
    return
  end
  pcall(vim.api.nvim_win_set_cursor, win, { lnum, 0 })
  pcall(vim.api.nvim_win_call, win, function() vim.cmd("normal! zz") end)
  if keep_focus and vim.api.nvim_win_is_valid(cur_win) and cur_win ~= win then
    vim.api.nvim_set_current_win(cur_win)
  end
  if query and query ~= "" then
    -- Use the real search register so Vim draws the match with the normal
    -- Search highlight. Unlike an extmark, it survives re-renders and is
    -- only cleared by a manual :nohlsearch.
    local sensitive = is_smart_case_sensitive(query)
    local pattern = (sensitive and "\\C" or "\\c") .. "\\V" .. vim.fn.escape(query, "\\")
    vim.fn.setreg("/", pattern)
    vim.o.hlsearch = true
    flash_message(detail_buf, lnum)
  end
end

-- re-render detail buffer silently (same buffer, no window/cursor changes);
-- returns false when unavailable so callers can fall back to show_messages
local function silent_rerender(detail_buf, msgs, nextLink)
  if not detail_buf or not vim.api.nvim_buf_is_valid(detail_buf) then return false end
  local n = vim.api.nvim_buf_get_name(detail_buf)
  if not n:find("ms-teams://chat", 1, true) then return false end
  local ok_r, render_fn = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_detail_render")
  if not (ok_r and type(render_fn) == "function") then return false end
  -- force: synchronous render so the caller can read a fresh map right away
  -- (coalesced/deferred renders would leave a stale map behind)
  render_fn(msgs, nextLink or "", { no_cursor = true, force = true })
  return true
end

-- Find the chat detail buffer for this chat. The buffer that launched the
-- search wins, so jumps stay in the buffer the user is looking at instead of
-- creating (or switching to) a duplicate.
local function resolve_detail_buf(chat, preferred, target_id)
  local wanted = normalize_chat_id(nv(chat.id))
  local function matches(b)
    if not wanted then return false end
    local bid = detail_chat_id(b)
    return bid ~= nil and normalize_chat_id(bid) == wanted
  end
  if preferred and vim.api.nvim_buf_is_valid(preferred) and matches(preferred) then
    return preferred
  end
  local best, best_score = nil, -1
  local function consider(b, by_name)
    if not vim.api.nvim_buf_is_valid(b) then return end
    if not by_name and not matches(b) then return end
    local score = 0
    if vim.fn.bufwinid(b) ~= -1 then score = score + 1000 end
    local okm, mm = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_id_to_lnum")
    if okm and type(mm) == "table" then
      if target_id and mm[target_id] then score = score + 100000 end
      for _ in pairs(mm) do score = score + 1 end
    end
    if score > best_score then best, best_score = b, score end
  end
  if preferred and vim.api.nvim_buf_is_valid(preferred) then consider(preferred) end
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if b ~= preferred then consider(b) end
  end
  if best then return best end
  -- Older buffers may predate ms_teams_chat_id: fall back to the name.
  local safe0 = wanted and wanted:gsub("[^%w%-_:.]", "_"):sub(1, 60) or nil
  if safe0 then
    for _, b in ipairs(vim.api.nvim_list_bufs()) do
      if vim.api.nvim_buf_is_valid(b) then
        local n = vim.api.nvim_buf_get_name(b)
        if n:find("ms-teams://chat", 1, true) and n:find(safe0, 1, true) then consider(b, true) end
      end
    end
  end
  if best then return best end
  if preferred and vim.api.nvim_buf_is_valid(preferred) then return preferred end
  return nil
end

local function ensure_message_and_jump(chat, detail_buf, target_id, query, keep_focus)
  detail_buf = resolve_detail_buf(chat, detail_buf, target_id)
  if not detail_buf then
    -- The chat is not open at all: open it in a vertical split and retry
    -- once the buffer has rendered (cache or network).
    local focus_win = keep_focus and vim.api.nvim_get_current_win() or nil
    M.show_messages(chat, "vsplit")
    local function wait_for_detail(attempt)
      vim.defer_fn(function()
        local b = resolve_detail_buf(chat, nil, target_id)
        if b then
          ensure_message_and_jump(chat, b, target_id, query, keep_focus)
          if focus_win and vim.api.nvim_win_is_valid(focus_win)
              and vim.api.nvim_win_get_buf(vim.api.nvim_get_current_win()) == b then
            pcall(vim.api.nvim_set_current_win, focus_win)
          end
        elseif attempt > 0 then
          wait_for_detail(attempt - 1)
        else
          vim.notify("chat buffer could not be opened", vim.log.levels.WARN)
        end
      end, 100)
    end
    wait_for_detail(50)
    return
  end
  local ok, id_map = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_id_to_lnum")
  if ok and id_map and id_map[target_id] then
    jump_to_message(detail_buf, id_map[target_id], query, keep_focus)
    return
  end
  -- need to load older history until found
  local chat_id = nv(chat.id)
  local cache = require("ms-teams.cache")
  local safe_id = chat_id:gsub("[^%w%-_:.]", "_"):sub(1, 60)
  local cache_key = "messages_" .. safe_id
  local is_channel = nv(chat.chatType) == "channel" and nv(chat.teamId) ~= nil
  local team_id = nv(chat.teamId)
  local function do_list(id, cb, nl)
    if is_channel then require("ms-teams.graph").list_channel_messages(team_id, id, cb, nl)
    else require("ms-teams.graph").list_messages(id, cb, nl) end
  end
  local ok2, msgs = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_raw_msgs")
  local ok3, nl = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_nextLink")
  msgs = (ok2 and msgs) or {}
  local nextLink = (ok3 and nl) or ""
  if not nextLink or nextLink == "" then
    vim.notify("message not in loaded history (no more pages)", vim.log.levels.WARN)
    return
  end
  vim.notify("loading history to find message...", vim.log.levels.INFO)
  local seen = {}
  for _, m in ipairs(msgs) do if m ~= vim.NIL and nv(m.id) then seen[nv(m.id)] = true end end
  local function fetch_next(nl_cur)
    do_list(chat_id, function(more, err, next2)
      if err then vim.notify("load failed: " .. tostring(err), vim.log.levels.ERROR); return end
      if not more or #more == 0 then vim.notify("message not found in full history", vim.log.levels.WARN); return end
      for _, m in ipairs(more) do
        if m ~= vim.NIL and nv(m.id) and not seen[nv(m.id)] then table.insert(msgs, m); seen[nv(m.id)] = true end
      end
      cache.save(cache_key, { messages = msgs, nextLink = next2 or "" })
      local found = false
      for _, m in ipairs(more) do if nv(m.id) == target_id then found = true; break end end
      -- keep paging silently; render only once at the end (no per-page flicker)
      if not found and next2 and next2 ~= "" then
        fetch_next(next2)
        return
      end
      vim.schedule(function()
        -- single silent re-render into the same buffer: no window changes,
        -- no cursor moves, no end-of-buffer scroll (map is fresh right after)
        if silent_rerender(detail_buf, msgs, next2) then
          local ok4, new_map = pcall(vim.api.nvim_buf_get_var, detail_buf, "ms_teams_id_to_lnum")
          if ok4 and new_map and new_map[target_id] then
            jump_to_message(detail_buf, new_map[target_id], query, keep_focus)
          else
            vim.notify("message not found after loading", vim.log.levels.WARN)
          end
          return
        end
        -- fallback for buffers rendered before silent re-render existed;
        -- force re-render via show_messages (reuses cache); when keeping
        -- focus in results, steer the hijack at the detail window if visible
        if keep_focus then
          local dw = vim.fn.bufwinid(detail_buf)
          if dw ~= -1 then pcall(vim.api.nvim_set_current_win, dw) end
        end
        M.show_messages(chat, "current")
        vim.defer_fn(function()
          -- locate the chat buffer whose map actually contains the target
          -- (there may be duplicate buffers from older renders)
          local target_buf = nil
          local fallback_buf = (detail_buf and vim.api.nvim_buf_is_valid(detail_buf)) and detail_buf or nil
          for _, b in ipairs(vim.api.nvim_list_bufs()) do
            if vim.api.nvim_buf_is_valid(b) then
              local n = vim.api.nvim_buf_get_name(b)
              local ok_id, bid = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat_id")
              local same_id = ok_id and bid and normalize_chat_id(bid) == normalize_chat_id(chat_id)
              if same_id or (n:find("ms-teams://chat", 1, true) and n:find(safe_id, 1, true)) then
                local okm, mm = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_id_to_lnum")
                if okm and type(mm) == "table" then
                  if mm[target_id] then target_buf = b; break end
                  if not fallback_buf then fallback_buf = b end
                end
              end
            end
          end
          target_buf = target_buf or fallback_buf or detail_buf
          local ok4, new_map = pcall(vim.api.nvim_buf_get_var, target_buf, "ms_teams_id_to_lnum")
          if ok4 and new_map and new_map[target_id] then
            jump_to_message(target_buf, new_map[target_id], query, keep_focus)
          elseif next2 and next2 ~= "" and not found then
            -- continue loading if still not found and more pages exist
            -- need to fetch next page with updated nextLink
            -- we already have msgs accumulated in closure, continue
            fetch_next(next2)
          elseif not found then
            vim.notify("message not found after loading page", vim.log.levels.WARN)
          end
        end, 400)
      end)
    end, nl_cur)
  end
  fetch_next(nextLink)
end

-- ensure a set of message ids is loaded in the detail buffer (pages history
-- as needed, single re-render at the end); cb(ok, buf)
local function ensure_messages_loaded(chat, detail_buf, target_ids, cb)
  local chat_id = nv(chat.id)
  if not chat_id then cb(false, detail_buf); return end
  local cache = require("ms-teams.cache")
  local safe_id = chat_id:gsub("[^%w%-_:.]", "_"):sub(1, 60)
  local cache_key = "messages_" .. safe_id
  local is_channel = nv(chat.chatType) == "channel" and nv(chat.teamId) ~= nil
  local team_id = nv(chat.teamId)
  local function do_list(id, dcb, nl)
    if is_channel then require("ms-teams.graph").list_channel_messages(team_id, id, dcb, nl)
    else require("ms-teams.graph").list_messages(id, dcb, nl) end
  end
  local function id_map_of(b)
    if not b or not vim.api.nvim_buf_is_valid(b) then return nil end
    local ok, m = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_id_to_lnum")
    if ok and type(m) == "table" then return m end
    return nil
  end
  -- prefer the chat buffer already holding most wanted ids (freshest render)
  local function best_buf()
    local best, best_score = nil, -1
    local function consider(b)
      local m = id_map_of(b)
      if not m then return end
      local s = 0
      for _, id in ipairs(target_ids) do if m[id] then s = s + 1 end end
      if s > best_score then best, best_score = b, s end
    end
    if detail_buf and vim.api.nvim_buf_is_valid(detail_buf) then consider(detail_buf) end
    for _, b in ipairs(vim.api.nvim_list_bufs()) do
      if vim.api.nvim_buf_is_valid(b) then
        local n = vim.api.nvim_buf_get_name(b)
        if n:find("ms-teams://chat", 1, true) and n:find(safe_id, 1, true) and b ~= detail_buf then
          consider(b)
        end
      end
    end
    return best
  end
  local function missing_in(id_map)
    local miss = {}
    for _, id in ipairs(target_ids) do
      if not (id_map and id_map[id]) then table.insert(miss, id) end
    end
    return miss
  end
  if #target_ids == 0 then cb(false, detail_buf); return end
  local buf0 = best_buf()
  if buf0 and #missing_in(id_map_of(buf0)) == 0 then cb(true, buf0); return end
  local msgs = {}
  local nextLink = ""
  if buf0 then
    local ok2, m2 = pcall(vim.api.nvim_buf_get_var, buf0, "ms_teams_raw_msgs")
    if ok2 and type(m2) == "table" then msgs = m2 end
    local ok3, nl0 = pcall(vim.api.nvim_buf_get_var, buf0, "ms_teams_nextLink")
    if ok3 and type(nl0) == "string" then nextLink = nl0 end
  end
  if (not nextLink or nextLink == "") and #msgs > 0 then
    vim.notify("some messages not in loaded history (no more pages)", vim.log.levels.WARN)
    cb(false, buf0 or detail_buf)
    return
  end
  vim.notify("loading history for quickfix...", vim.log.levels.INFO)
  local seen = {}
  for _, m in ipairs(msgs) do if m ~= vim.NIL and nv(m.id) then seen[nv(m.id)] = true end end
  local pages = 0
  local max_pages = 20
  local function fetch_next(nl_cur)
    pages = pages + 1
    do_list(chat_id, function(more, err, next2)
      if err then vim.notify("load failed: " .. tostring(err), vim.log.levels.ERROR); cb(false, best_buf() or detail_buf); return end
      if not more or #more == 0 then vim.notify("history exhausted, some messages missing", vim.log.levels.WARN); cb(false, best_buf() or detail_buf); return end
      for _, m in ipairs(more) do
        if m ~= vim.NIL and nv(m.id) and not seen[nv(m.id)] then table.insert(msgs, m); seen[nv(m.id)] = true end
      end
      local still_missing = false
      for _, id in ipairs(target_ids) do if not seen[id] then still_missing = true; break end end
      if (not still_missing) or not (next2 and next2 ~= "") or pages >= max_pages then
        cache.save(cache_key, { messages = msgs, nextLink = next2 or "" })
        vim.schedule(function()
          -- silent background re-render: no window changes, no cursor moves
          local rbuf = best_buf() or detail_buf
          if silent_rerender(rbuf, msgs, next2) then
            local fb = best_buf() or rbuf
            if #missing_in(id_map_of(fb)) == 0 then cb(true, fb)
            else vim.notify("some messages not found after loading", vim.log.levels.WARN); cb(false, fb) end
            return
          end
          M.show_messages(chat, "current")
          vim.defer_fn(function()
            local fb = best_buf()
            if #missing_in(id_map_of(fb)) == 0 then cb(true, fb)
            else vim.notify("some messages not found after loading", vim.log.levels.WARN); cb(false, fb or detail_buf) end
          end, 400)
        end)
        return
      end
      vim.notify(string.format("loading history... (%d msgs)", #msgs), vim.log.levels.INFO)
      fetch_next(next2)
    end, nl_cur)
  end
  fetch_next(nextLink ~= "" and nextLink or nil)
end

-- installed by the quickfix bridge below; forward-declared so message
-- search results can install the same type-aware opener
local ensure_qf_bridge
local setup_teams_qf

local function send_msgs_to_qflist(chat, detail_buf, msgs, query)
  local chat_id = nv(chat.id)
  local ids, seen_ids, ordered = {}, {}, {}
  for _, m in ipairs(msgs) do
    if m ~= vim.NIL and type(m) == "table" then
      local id = nv(m.id)
      if id and not seen_ids[id] then seen_ids[id] = true; table.insert(ids, id); table.insert(ordered, m) end
    end
  end
  if #ids == 0 then vim.notify("no messages to send to quickfix", vim.log.levels.WARN); return end
  ensure_messages_loaded(chat, detail_buf, ids, function(ok, buf)
    if not buf or not vim.api.nvim_buf_is_valid(buf) then vim.notify("chat buffer unavailable", vim.log.levels.WARN); return end
    local okm, id_map = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_id_to_lnum")
    if not okm or type(id_map) ~= "table" then id_map = {} end
    -- remember the chat so a qf entry can reopen/reuse it even if its
    -- original buffer was wiped after the list was built
    M._qf_msg_chats_by_id = M._qf_msg_chats_by_id or {}
    if chat_id then M._qf_msg_chats_by_id[chat_id] = chat end
    local user_data = chat_id and ("ms-teams-msg:" .. chat_id) or nil
    local sensitive = is_smart_case_sensitive(query or "")
    local needle = sensitive and (query or "") or (query or ""):lower()
    local qf = {}
    for _, m in ipairs(ordered) do
      local id = nv(m.id)
      local lnum = id and id_map[id] or nil
      if lnum then
        local f = sender_display_name(nv(m.from)) or "unknown"
        if f == vim.NIL then f = "unknown" end
        local dt = format_date(nv(m.createdDateTime) or "")
        local plain = extract_message_plain(m)
        local snippet = (make_snippet(plain, query or ""))
        local text = string.format("%s (%s): %s", tostring(f), tostring(dt), tostring(snippet)):gsub("\n", " ")
        local col = 1
        local line = vim.api.nvim_buf_get_lines(buf, lnum - 1, lnum, false)[1] or ""
        if needle ~= "" then
          local hay = sensitive and line or line:lower()
          local s = hay:find(needle, 1, true)
          if s then col = s end
        end
        table.insert(qf, { bufnr = buf, lnum = lnum, col = col, text = text, user_data = user_data })
      end
    end
    if #qf == 0 then vim.notify("no loaded matches for quickfix", vim.log.levels.WARN); return end
    vim.fn.setqflist(qf, "r")
    vim.fn.setqflist({}, "a", { title = string.format('ms-teams search "%s"', query or "") })
    vim.cmd("copen")
    -- Install the type-aware <CR> opener on this qf window. Without it the
    -- default :cc can create a second buffer if the entry's bufnr became
    -- invalid (e.g. a hidden duplicate was wiped) and the filename already
    -- exists.
    local qf_winid = 0
    pcall(function() qf_winid = vim.fn.getqflist({ winid = 0 }).winid or 0 end)
    local qf_b = nil
    if qf_winid ~= 0 then
      qf_b = vim.api.nvim_win_get_buf(qf_winid)
    else
      for _, w in ipairs(vim.api.nvim_list_wins()) do
        local b = vim.api.nvim_win_get_buf(w)
        if vim.bo[b].buftype == "quickfix" then qf_b = b; break end
      end
    end
    if qf_b then
      ensure_qf_bridge()
      setup_teams_qf(qf_b)
    end
  end)
end

-- open the results buffer immediately (vertical split) with a placeholder;
-- results are filled in later via fill_search_buffer
local fill_search_buffer
local set_search_buffer_state

local function open_search_buffer(chat, query, detail_buf)
  local title = format_chat(chat) or nv(chat.topic) or nv(chat.chatType) or nv(chat.id) or "chat"
  local chat_id = nv(chat.id)
  local team_id = nv(chat.teamId)
  local safe_name = to_ascii(title):gsub("[^%w%-_ %.]", "_"):gsub("%s+", "-"):sub(1, 30)
  local safe_q = query:gsub("[^%w%-_]", "_"):sub(1, 20)
  local buf = vim.api.nvim_create_buf(true, false)
  vim.bo[buf].filetype = "ms-teams"
  set_listed_scratch(buf, "ms-teams://search/" .. safe_name .. "/" .. safe_q)
  vim.api.nvim_buf_set_lines(buf, 0, -1, false, {
    "# Search \"" .. query .. "\" in " .. title,
    keymap_hint("chat_search") or "",
    "",
    "Searching...",
    "",
  })
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_chat", chat)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_chat_buf", detail_buf)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_query", query)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_loading", true)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_line_map", {})
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_results", {})
  vim.cmd("vsplit")
  vim.api.nvim_win_set_buf(0, buf)
  local function search_map()
    local ok, m = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_search_line_map")
    if ok and type(m) == "table" then return m end
    return {}
  end
  local function still_loading()
    local ok, v = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_search_loading")
    return ok and v == true
  end
  local function jump_under_cursor(focus_chat)
    if still_loading() then vim.notify("search still loading...", vim.log.levels.INFO); return end
    local lnum = vim.api.nvim_win_get_cursor(0)[1]
    local map = search_map()
    local r = map[lnum]
    if not r then
      -- try nearest above
      for i = lnum, 1, -1 do if map[i] then r = map[i]; break end end
    end
    if not r or not r.msg then vim.notify("no match on this line", vim.log.levels.WARN); return end
    local target_id = nv(r.msg.id)
    if not target_id then vim.notify("match has no id", vim.log.levels.WARN); return end
    ensure_message_and_jump(chat, detail_buf, target_id, query, not focus_chat)
  end
  local function send_to_quickfix()
    if still_loading() then vim.notify("search still loading...", vim.log.levels.INFO); return end
    local ok_r, stored = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_search_results")
    local msgs = {}
    if ok_r and type(stored) == "table" then
      for _, r in ipairs(stored) do if r and r.msg then table.insert(msgs, r.msg) end end
    end
    if #msgs == 0 then vim.notify("no results to send", vim.log.levels.WARN); return end
    send_msgs_to_qflist(chat, detail_buf, msgs, query)
  end
  local function close_search()
    if vim.api.nvim_buf_is_valid(buf) then
      pcall(vim.api.nvim_buf_delete, buf, { force = true })
    end
  end
  local search_seq = 0
  local function run_search(q)
    search_seq = search_seq + 1
    local seq = search_seq
    query = q
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_query", q)
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_loading", true)
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_line_map", {})
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_results", {})
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, {
      "# Search \"" .. q .. "\" in " .. title,
      keymap_hint("chat_search") or "",
      "",
      "Searching...",
      "",
    })
    require("ms-teams.graph").search_chat_messages(chat_id, q, function(res, err)
      vim.schedule(function()
        if seq ~= search_seq or not vim.api.nvim_buf_is_valid(buf) then return end
        if err then
          vim.notify("search failed: " .. tostring(err), vim.log.levels.ERROR)
          set_search_buffer_state(buf, chat, q, { "Search failed: " .. tostring(err), "" })
          return
        end
        if not res or #res == 0 then
          set_search_buffer_state(buf, chat, q, { "No matches for \"" .. q .. "\"", "" })
          return
        end
        local matches = {}
        for _, m in ipairs(res) do
          if m ~= vim.NIL then
            local plain = extract_message_plain(m)
            local snippet, _, _ = make_snippet(plain, q)
            table.insert(matches, { msg = m, snippet = snippet, plain = plain })
          end
        end
        fill_search_buffer(buf, chat, q, matches, detail_buf)
      end)
    end, team_id)
  end
  local function edit_query()
    vim.ui.input({ prompt = "Search in chat: ", default = query }, function(q)
      if q == nil then return end
      q = vim.trim(q)
      if q == "" then vim.notify("empty query", vim.log.levels.WARN); return end
      run_search(q)
    end)
  end
  set_key(buf, "chat_search", "search", edit_query, { desc = "Search again" })
  set_key(buf, "chat_search", "jump", function() jump_under_cursor(false) end, { desc = "Jump to message" })
  set_key(buf, "chat_search", "jump_focus", function() jump_under_cursor(true) end, { desc = "Jump and focus chat" })
  -- avoid netrw gx/gf E447 on the ● header lines: jump instead
  vim.keymap.set("n", "gx", function() jump_under_cursor(false) end, { buffer = buf, desc = "Jump to message" })
  vim.keymap.set("n", "gf", function() jump_under_cursor(false) end, { buffer = buf, desc = "Jump to message" })
  set_key(buf, "chat_search", "quickfix", send_to_quickfix, { desc = "Send results to quickfix" })
  set_key(buf, "chat_search", "help", function()
    open_keymap_float("Search keymaps", collect_keymap_items("chat_search", {
      { "search", "search again (edit query)" },
      { "jump", "jump to message" },
      { "jump_focus", "jump and focus chat" },
      { "quickfix", "send results to quickfix" },
      { "help", "see keymaps" },
      { "close", "close" },
    }))
  end, { desc = "Keymaps" })
  set_key(buf, "chat_search", "close", close_search, { desc = "Close search" })
  vim.keymap.set("n", "<Esc>", close_search, { buffer = buf })
  return buf, run_search
end

set_search_buffer_state = function(buf, chat, query, body_lines)
  if not buf or not vim.api.nvim_buf_is_valid(buf) then return false end
  local title = format_chat(chat) or nv(chat.topic) or nv(chat.chatType) or nv(chat.id) or "chat"
  local lines = { "# Search \"" .. query .. "\" in " .. title, keymap_hint("chat_search") or "", "" }
  for _, l in ipairs(body_lines) do table.insert(lines, l) end
  vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_loading", false)
  return true
end

fill_search_buffer = function(buf, chat, query, matches, detail_buf)
  if not buf or not vim.api.nvim_buf_is_valid(buf) then return false end
  local title = format_chat(chat) or nv(chat.topic) or nv(chat.chatType) or nv(chat.id) or "chat"
  local hint = keymap_hint("chat_search")
  local lines = {
    "# Search \"" .. query .. "\" in " .. title .. " — " .. #matches .. " matches",
    hint or "",
    "",
  }
  local line_to_match = {}
  for i, r in ipairs(matches) do
    local m = r.msg
    local from = sender_display_name(nv(m.from)) or "unknown"
    local dt = format_date(nv(m.createdDateTime) or "")
    local snippet = r.snippet or extract_message_plain(m):sub(1, 120)
    local header = string.format("● **%s** (%s):", from, dt)
    table.insert(lines, header)
    local lnum = #lines + 1
    table.insert(lines, "  " .. snippet)
    table.insert(lines, "")
    line_to_match[lnum] = r
    -- also map header line for convenience
    line_to_match[#lines - 2] = r
  end
  vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_results", matches)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_chat", chat)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_chat_buf", detail_buf)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_query", query)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_line_map", line_to_match)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_search_loading", false)
  return true
end

function M.search_in_chat(chat, detail_buf)
  local chat_id = nv(chat.id)
  if not chat_id then vim.notify("chat has no id", vim.log.levels.ERROR); return end
  vim.ui.input({ prompt = "Search in chat: " }, function(q)
    if q == nil then return end
    q = vim.trim(q)
    if q == "" then vim.notify("empty query", vim.log.levels.WARN); return end
    local _, run_search = open_search_buffer(chat, q, detail_buf)
    if run_search then run_search(q) end
  end)
end

-- other party's AAD id for a direct (1:1) chat. Groups/channels/self chats
-- return why="not_one_on_one"; a 1:1 whose members are missing (Graph often
-- returns one member only) is enriched once via GET /chats/{id}.
local function one_on_one_user_id(chat, cb)
  if not chat or chat == vim.NIL or nv(chat.id) == "48:notes"
      or nv(chat.chatType) ~= "oneOnOne" then
    cb(nil, "not_one_on_one")
    return
  end
  local me = get_me()
  local me_id = me and nv(me.id)
  local function pick(members)
    for _, m in ipairs(members or {}) do
      if m ~= vim.NIL then
        -- userId first: conversationMember.id may be an MCM blob, not AAD
        local uid = nv(m.userId)
        if not uid then
          local raw = nv(m.id)
          -- only accept id as AAD when it looks like a GUID (MCM ids don't)
          if raw and raw:match("^%x%x%x%x%x%x%x%x%-") then uid = raw end
        end
        local dn = nv(m.displayName)
        if uid and uid ~= me_id then return uid, dn, m end
      end
    end
    return nil
  end
  local members = nv(chat.members)
  local uid, dn, member = nil, nil, nil
  if type(members) == "table" then uid, dn, member = pick(members) end
  if uid then
    -- remember it (and persist): the detail buffer can reuse this name even
    -- when /users is throttled
    if dn and dn ~= "" then remember_identity({ userId = uid, displayName = dn }) end
    cb(uid, nil, dn, member)
    return
  end
  graph.get_chat(nv(chat.id), function(full)
    local fm = full and (nv(full.members) or nv(full.value))
    if type(fm) == "table" then uid, dn, member = pick(fm) end
    if uid and dn and dn ~= "" then remember_identity({ userId = uid, displayName = dn }) end
    cb(uid, uid and nil or "no_user", dn, member)
  end)
end

local USER_DETAIL_NOT_USER = "user detail is only available for users, not groups"

-- Circular avatar like Teams: mask the cached square jpg into a png with
-- transparent corners. Falls back to the original when ImageMagick is absent.
local AVATAR_ROWS = 8
local AVATAR_COLS = 16

local function circular_avatar(path)
  if not path or path == "" then return nil end
  local out = path:gsub("%.[%w]+$", "") .. ".circle.png"
  if vim.fn.filereadable(out) == 1 and vim.fn.getftime(out) >= vim.fn.getftime(path) then
    return out
  end
  local magick = vim.fn.executable("magick") == 1 and "magick"
    or (vim.fn.executable("convert") == 1 and "convert" or nil)
  if not magick then return path end
  pcall(vim.fn.system, {
    magick, path,
    "-resize", "256x256^",
    "-gravity", "center",
    "-extent", "256x256",
    "(", "-size", "256x256", "xc:black",
    "-fill", "white", "-draw", "circle 128,128 128,0", ")",
    "-alpha", "off", "-compose", "CopyOpacity", "-composite",
    out,
  })
  if vim.v.shell_error ~= 0 or vim.fn.filereadable(out) ~= 1 then
    return path
  end
  return out
end

local function image_available()
  local ok, api = pcall(require, "image")
  return ok and type(api) == "table" and type(api.from_file) == "function"
end

-- Inline render through image.nvim. y=0 anchors on the first buffer line and
-- with_virtual_padding reserves the rows below it, so the profile text flows
-- under the avatar (the first line is a blank anchor covered by the image).
local function render_avatar(buf, user_id, path)
  local ok, api = pcall(require, "image")
  if not ok or type(api) ~= "table" or type(api.from_file) ~= "function" then return false end
  local id = "ms-teams-avatar-" .. user_id
  pcall(api.clear, id)
  local win = vim.fn.bufwinid(buf)
  if win == -1 then win = vim.api.nvim_get_current_win() end
  local img = api.from_file(path, {
    id = id,
    buffer = buf,
    window = win,
    x = 0,
    y = 0,
    width = AVATAR_COLS,
    height = AVATAR_ROWS,
    with_virtual_padding = true,
  })
  if not img then return false end
  pcall(function() img:render() end)
  return true
end

-- scratch buffer with everything the token lets us read about a user
-- (profile via /users/{id}, avatar cached on disk; gx opens the image).
-- `fallback` covers throttled/failed profiles: a name string or a chat member
-- table ({displayName, email}) so known contact data still renders.
function M.show_user_detail(user_id, open_mode, fallback)
  if not user_id or user_id == "" then
    vim.notify("no user selected", vim.log.levels.WARN)
    return
  end
  local fb_name, fb_mail
  if type(fallback) == "table" then
    local f = nv(fallback)
    fb_name = f and (nv(f.displayName) or nv(f.name))
    fb_mail = f and (nv(f.email) or nv(f.mail) or nv(f.userPrincipalName))
  else
    fb_name = nv(fallback)
  end
  local buf = vim.api.nvim_create_buf(true, false)
  vim.bo[buf].filetype = "ms-teams"
  set_listed_scratch(buf, "ms-teams://user-detail/" .. user_id)
  vim.api.nvim_buf_set_var(buf, "ms_teams_user_id", user_id)
  vim.api.nvim_buf_set_lines(buf, 0, -1, false, { "# User", "", "_loading profile..._", "" })
  if open_mode == "split" then
    vim.cmd("split")
  elseif open_mode == "vsplit" then
    vim.cmd("vsplit")
  end
  vim.api.nvim_win_set_buf(0, buf)
  local avatar_group = vim.api.nvim_create_augroup("MsTeamsUserDetail" .. buf, { clear = true })
  vim.api.nvim_create_autocmd("BufWipeout", {
    group = avatar_group,
    buffer = buf,
    callback = function()
      pcall(function() require("image").clear("ms-teams-avatar-" .. user_id) end)
    end,
  })

  local profile = graph.get_cached_profile(user_id)
  local profile_err
  local photo_path, photo_err
  local pending = 2
  local function user_keymap_items()
    local items = {}
    if photo_path then
      local k = km("user_detail", "open_photo")
      if k then table.insert(items, { k, "open photo" }) end
    end
    for _, it in ipairs(collect_keymap_items("user_detail", {
      { "refresh", "refresh profile" },
      { "help", "see keymaps" },
      { "close", "close" },
    })) do
      table.insert(items, it)
    end
    return items
  end
  local function render()
    if not vim.api.nvim_buf_is_valid(buf) then return end
    local avatar = photo_path and circular_avatar(photo_path) or nil
    local show_avatar = avatar ~= nil and image_available()
    local lines = {}
    if show_avatar then
      table.insert(lines, "") -- anchor line, covered by the image
    end
    local fallback_name = fb_name
    local name = (profile and nv(profile.displayName))
      or (fallback_name ~= "" and fallback_name)
      or resolve_identity_name(user_id)
      or user_id
    table.insert(lines, "# " .. name)
    table.insert(lines, "")
    if profile then
      local function add(label, val)
        val = nv(val)
        if type(val) == "table" then
          local parts = {}
          for _, v in ipairs(val) do
            if v ~= vim.NIL and tostring(v) ~= "" then table.insert(parts, tostring(v)) end
          end
          val = #parts > 0 and table.concat(parts, ", ") or nil
        end
        if val ~= nil and tostring(val) ~= "" then
          table.insert(lines, "- **" .. label .. "**: " .. tostring(val))
        end
      end
      add("ID", profile.id)
      add("Email", profile.mail or profile.userPrincipalName)
      add("Job title", profile.jobTitle)
      add("Department", profile.department)
      add("Company", profile.companyName)
      add("Office", profile.officeLocation)
      add("Mobile", profile.mobilePhone)
      add("Phones", profile.businessPhones)
      add("Language", profile.preferredLanguage)
      add("City", profile.city)
      add("Country", profile.country)
      add("Account enabled", profile.accountEnabled)
      add("Created", profile.createdDateTime)
    else
      local reason = tostring(profile_err or "?")
      local note = "profile unavailable"
      if reason:find("TooManyRequests") or reason:find("429") then
        note = "profile unavailable (Graph throttled)"
      end
      table.insert(lines, "_" .. note .. ": " .. reason .. "_")
      table.insert(lines, "")
      if fb_mail and fb_mail ~= "" then
        table.insert(lines, "- **Email**: " .. fb_mail)
      end
      table.insert(lines, "- **ID**: " .. user_id)
    end
    table.insert(lines, "")
    if photo_path then
      if show_avatar then
        table.insert(lines, "- **Photo**: _shown above (gx opens the file)_")
      else
        table.insert(lines, "- **Photo**: " .. photo_path)
        table.insert(lines, "  _press gx to open the image_")
      end
    elseif photo_err then
      table.insert(lines, "- **Photo**: unavailable (" .. tostring(photo_err) .. ")")
    else
      table.insert(lines, "- **Photo**: none")
    end
    table.insert(lines, "")
    local hint_parts = {}
    for _, it in ipairs(user_keymap_items()) do
      table.insert(hint_parts, it[1] .. " " .. it[2])
    end
    table.insert(lines, "Hints: " .. table.concat(hint_parts, " | "))
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_user_photo", photo_path or "")
    if show_avatar then render_avatar(buf, user_id, avatar) end
  end
  local function done()
    pending = pending - 1
    if pending == 0 then render() end
  end

  graph.get_user_profile(user_id, function(p, err)
    if p then
      profile, profile_err = p, nil
    elseif not profile then
      -- keep a cached profile visible when the refresh/network fails
      profile_err = err
    end
    done()
  end)
  graph.get_user_photo(user_id, function(path, _meta, err)
    photo_path, photo_err = path, err
    done()
  end)

  set_key(buf, "user_detail", "refresh", function()
    vim.notify("refreshing profile...", vim.log.levels.INFO)
    graph.get_user_profile(user_id, function(p, err)
      if p then
        profile, profile_err = p, nil
      else
        profile_err = err
      end
      render()
    end, { force = true })
  end, { desc = "Refresh user profile" })
  set_key(buf, "user_detail", "close", function() vim.api.nvim_buf_delete(buf, { force = true }) end,
    { desc = "Close user detail" })
  set_key(buf, "user_detail", "open_photo", function()
    local ok, path = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_user_photo")
    if not ok or not path or path == "" then
      vim.notify("no photo to open", vim.log.levels.INFO)
      return
    end
    if vim.ui and vim.ui.open then vim.ui.open(path) else vim.fn.jobstart({ "open", path }, { detach = true }) end
  end, { desc = "Open profile photo" })
  set_key(buf, "user_detail", "help", function()
    open_keymap_float("User keymaps", user_keymap_items())
  end, { desc = "Keymaps" })
end

-- open the peer's detail from a chat buffer/object (1:1 only)
function M.show_user_from_chat(chat)
  one_on_one_user_id(chat, function(uid, why, name, member)
    if not uid then
      vim.notify(why == "not_one_on_one" and USER_DETAIL_NOT_USER
        or "could not identify the user in this 1:1 chat", vim.log.levels.WARN)
      return
    end
    M.show_user_detail(uid, "current", member or name)
  end)
end

-- ── schedule (today / this week) ────────────────────────────────────────
local function ev_dt(e, key)
  local v = nv(e and e[key])
  if type(v) == "table" then return nv(v.dateTime), nv(v.timeZone) end
  return nil
end

local function fmt_hm(dt)
  if not dt then return "" end
  return dt:match("T(%d%d:%d%d)") or ""
end

local function fmt_day(s)
  local y, m, d = tostring(s or ""):match("(%d%d%d%d)%-(%d%d)%-(%d%d)")
  if y then return d .. "/" .. m .. "/" .. y end
  return tostring(s or "")
end

local RESPONSE_LABELS = {
  accepted = "accepted",
  declined = "declined",
  tentativelyAccepted = "tentative",
  notResponded = "no response",
  none = "no response",
  organizer = "organizer",
}

local WEEKDAYS = { "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday" }

local function add_days(date, n)
  local y, m, d = tostring(date or ""):match("(%d%d%d%d)%-(%d%d)%-(%d%d)")
  if not y then return date end
  local t = os.time({ year = tonumber(y), month = tonumber(m), day = tonumber(d), hour = 12 })
  return os.date("%Y-%m-%d", t + n * 86400)
end

local function date_to_os(date)
  local y, m, d = tostring(date or ""):match("^(%d%d%d%d)%-(%d%d)%-(%d%d)")
  if not y then return nil end
  return os.time({ year = tonumber(y), month = tonumber(m), day = tonumber(d), hour = 12 })
end

local function week_start(date)
  local t = date_to_os(date)
  if not t then return date end
  local tt = os.date("*t", t)
  local back = (tt.wday + 5) % 7
  return os.date("%Y-%m-%d", t - back * 86400)
end

local function event_line(e, now)
  local sdt = ev_dt(e, "start")
  local edt = ev_dt(e, "end")
  local allday = nv(e.isAllDay) == true
  local start_s = allday and "all day" or fmt_hm(sdt)
  local end_s = (not allday and fmt_hm(edt) ~= "") and ("–" .. fmt_hm(edt)) or ""
  local marks = {}
  if nv(e.isCancelled) then table.insert(marks, "cancelled") end
  local s19 = sdt and sdt:sub(1, 19) or ""
  local e19 = edt and edt:sub(1, 19) or ""
  if not nv(e.isCancelled) and e19 ~= "" and e19 < now then
    table.insert(marks, "past")
  elseif s19 ~= "" and s19 <= now and (e19 == "" or e19 >= now) then
    table.insert(marks, "now")
  end
  if nv(e.isOnlineMeeting) then table.insert(marks, "online") end
  local mark_s = #marks > 0 and ("  [" .. table.concat(marks, ", ") .. "]") or ""
  local subject = nv(e.subject) or "(no subject)"
  local loc = nv(nv(e.location) and nv(nv(e.location).displayName)) or ""
  local line = string.format("%s%s  %s%s", start_s, end_s, subject, mark_s)
  if loc ~= "" then line = line .. "  @ " .. loc end
  return line
end

-- Shared list keymaps: open the meeting in current / vsplit / split.
local function bind_common_open(buf, get_event)
  set_key(buf, "common", "open", function()
    local e = get_event()
    if e then M.show_meeting(e, "current") end
  end, { desc = "Meeting details (current window)" })
  set_key(buf, "common", "open_vsplit", function()
    local e = get_event()
    if e then M.show_meeting(e, "vsplit") end
  end, { desc = "Meeting details (vertical split)" })
  set_key(buf, "common", "open_split", function()
    local e = get_event()
    if e then M.show_meeting(e, "split") end
  end, { desc = "Meeting details (horizontal split)" })
end

local function apply_confirmed_hl(buf, confirmed)
  local ns = vim.api.nvim_create_namespace("ms_teams_schedule_confirmed")
  pcall(vim.api.nvim_buf_clear_namespace, buf, ns, 0, -1)
  if not confirmed or #confirmed == 0 then return end
  local hl = get_confirmed_hl_group()
  for _, lnum in ipairs(confirmed) do
    pcall(vim.api.nvim_buf_add_highlight, buf, ns, hl, lnum - 1, 0, eol_col(buf, lnum))
  end
end

-- Float with a buffer's keymaps; a normal scratch buffer, so it can be
-- focused, selected and yanked. q/<Esc> closes it.
open_keymap_float = function(title, items)
  local lines = { "# " .. title, "" }
  for _, it in ipairs(items) do
    table.insert(lines, string.format("%-12s %s", it[1], it[2]))
  end
  local width = 20
  for _, l in ipairs(lines) do width = math.max(width, #l) end
  width = math.min(width + 2, math.max(20, vim.o.columns - 4))
  local height = math.min(#lines, math.max(3, vim.o.lines - 6))
  local buf = vim.api.nvim_create_buf(false, true)
  vim.bo[buf].filetype = "ms-teams"
  vim.bo[buf].bufhidden = "wipe"
  vim.bo[buf].swapfile = false
  vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
  local row = math.max(0, math.floor((vim.o.lines - height) / 2) - 1)
  local col = math.max(0, math.floor((vim.o.columns - width) / 2))
  local win = vim.api.nvim_open_win(buf, true, {
    relative = "editor",
    width = width,
    height = height,
    row = row,
    col = col,
    style = "minimal",
    border = "rounded",
    title = " " .. title .. " ",
  })
  vim.wo[win].wrap = false
  vim.wo[win].cursorline = true
  local function close()
    if vim.api.nvim_win_is_valid(win) then pcall(vim.api.nvim_win_close, win, true) end
    if vim.api.nvim_buf_is_valid(buf) then pcall(vim.api.nvim_buf_delete, buf, { force = true }) end
  end
  vim.keymap.set("n", "q", close, { buffer = buf })
  vim.keymap.set("n", "<Esc>", close, { buffer = buf })
end

-- New-meeting form helpers ------------------------------------------------
local function meeting_field(buf, label)
  local lines = vim.api.nvim_buf_get_lines(buf, 0, -1, false)
  local pat_paren = "^" .. label .. "%s*%b()%s*:%s*(.*)$"
  local pat_plain = "^" .. label .. "%s*:%s*(.*)$"
  for i, l in ipairs(lines) do
    local v = l:match(pat_paren)
    if v == nil then v = l:match(pat_plain) end
    if v ~= nil then return i, (v:gsub("^%s+", ""):gsub("%s+$", "")) end
  end
  return nil, nil
end

local function meeting_block(buf, name)
  local lines = vim.api.nvim_buf_get_lines(buf, 0, -1, false)
  local begin_pat = "^%-%-%- BEGIN " .. name .. " %-%-%-$"
  local end_pat = "^%-%-%- END " .. name .. " %-%-%-$"
  local inside, out = false, {}
  for _, l in ipairs(lines) do
    if l:match(begin_pat) then
      inside = true
    elseif l:match(end_pat) then
      inside = false
      break
    elseif inside then
      table.insert(out, l)
    end
  end
  return (table.concat(out, "\n"):gsub("^%s+", ""):gsub("%s+$", ""))
end

local function parse_meeting_date(v)
  local d, m, y = tostring(v or ""):match("^(%d%d?)/(%d%d?)/(%d%d%d%d)$")
  if not d then return nil end
  local t = os.time({ year = tonumber(y), month = tonumber(m), day = tonumber(d), hour = 12 })
  local tt = os.date("*t", t)
  if tt.year ~= tonumber(y) or tt.month ~= tonumber(m) or tt.day ~= tonumber(d) then
    return nil
  end
  return t
end

local function parse_meeting_time(v)
  local h, m = tostring(v or ""):match("^(%d%d?):(%d%d)$")
  if not h then return nil end
  h, m = tonumber(h), tonumber(m)
  if h > 23 or m > 59 then return nil end
  return h, m
end

local function parse_meeting_attendees(v)
  local out, bad = {}, {}
  for raw in tostring(v or ""):gmatch("[^,\n]+") do
    local entry = raw:gsub("^%s+", ""):gsub("%s+$", "")
    if entry ~= "" then
      -- one entry must contain at most one <email>; two angle groups mean
      -- the user forgot the comma/newline between attendees
      local lt = select(2, entry:gsub("<", ""))
      local gt = select(2, entry:gsub(">", ""))
      if lt ~= gt or lt > 1 then
        table.insert(bad, entry)
      else
        local name, email
        if lt == 1 then
          name, email = entry:match("^(.-)%s*<([^<>]+)>$")
          name = name and name:gsub("^%s+", ""):gsub("%s+$", "")
          if name and name:find("[<>]") then name, email = nil, nil end
        else
          email = entry
        end
        email = email and email:gsub("^%s+", ""):gsub("%s+$", "")
        if email and email:match("^[^@%s]+@[^@%s]+%.[^@%s]+$") then
          table.insert(out, {
            name = (name and name ~= "") and name or nil,
            address = email,
          })
        else
          table.insert(bad, entry)
        end
      end
    end
  end
  return out, bad
end

local function prompt_date(default, cb)
  vim.ui.input({ prompt = "Date (DD/MM/YYYY): ", default = fmt_day(default) }, function(v)
    if v == nil then return end
    local t = parse_meeting_date(v)
    if not t then
      vim.notify("invalid date, use DD/MM/YYYY", vim.log.levels.ERROR)
      return
    end
    cb(os.date("%Y-%m-%d", t))
  end)
end

-- Editable form buffer: :w (or <C-s>) creates the Teams meeting. Each field
-- shows its expected format until valid, then a green check.
function M.new_meeting(default_date, on_created)
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b)
        and vim.api.nvim_buf_get_name(b):find("ms-teams://meeting-new", 1, true) then
      local win = vim.fn.bufwinid(b)
      if win ~= -1 then
        vim.api.nvim_set_current_win(win)
      else
        vim.cmd("vsplit")
        vim.api.nvim_win_set_buf(0, b)
      end
      vim.notify("finish or close the existing new-meeting buffer", vim.log.levels.INFO)
      return
    end
  end

  local buf = vim.api.nvim_create_buf(true, false)
  vim.bo[buf].buftype = "acwrite"
  vim.bo[buf].swapfile = false
  vim.bo[buf].buflisted = true
  vim.bo[buf].filetype = "ms-teams"
  pcall(vim.api.nvim_buf_set_name, buf, "ms-teams://meeting-new")
  local function keymap_items()
    return collect_keymap_items("new_meeting", {
      { "save", "create" },
      { "help", "see keymaps" },
      { "close", "close" },
    })
  end
  local function hints_line()
    local parts = {}
    for _, it in ipairs(keymap_items()) do
      table.insert(parts, it[1] .. " " .. it[2])
    end
    return "Hints: " .. table.concat(parts, " | ")
  end

  local date = default_date or os.date("%Y-%m-%d")
  local lines = {
    "# New Teams meeting",
    "",
    "## Edit the values and save (:w) to create it.",
    "",
    "Subject: ",
    "Date (DD/MM/YYYY): " .. fmt_day(date),
    "Start (HH:MM): 09:00",
    "Duration (minutes): 30",
    "Attendees (comma separated, multiline):",
    "--- BEGIN ATTENDEES ---",
    "",
    "--- END ATTENDEES ---",
    "",
    "Description (multiline):",
    "--- BEGIN DESCRIPTION ---",
    "",
    "--- END DESCRIPTION ---",
    "",
    hints_line(),
  }
  vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
  vim.cmd("vsplit")
  vim.api.nvim_win_set_buf(0, buf)

  local ns = vim.api.nvim_create_namespace("ms_teams_new_meeting")
  local function validate()
    if not vim.api.nvim_buf_is_valid(buf) then return false end
    pcall(vim.api.nvim_buf_clear_namespace, buf, ns, 0, -1)
    local l_sub, subj = meeting_field(buf, "Subject")
    local l_date, dval = meeting_field(buf, "Date")
    local l_start, sval = meeting_field(buf, "Start")
    local l_dur, durval = meeting_field(buf, "Duration")
    local l_att = meeting_field(buf, "Attendees")
    local attval = meeting_block(buf, "ATTENDEES")
    local l_desc = meeting_field(buf, "Description")
    local desc = meeting_block(buf, "DESCRIPTION")

    local date_os = dval and parse_meeting_date(dval) or nil
    local hh, mi = sval and parse_meeting_time(sval) or nil
    local dur = tonumber(durval)
    local emails, bad_emails = parse_meeting_attendees(attval)

    local ok, first_bad = true, nil
    local green = { { "  ✓", "DiagnosticOk" } }
    local function red(reason) return { { "  ✗ " .. reason, "DiagnosticError" } } end
    local function hint(text) return { { "  " .. text, "Comment" } } end
    local function mark(lnum, chunks, bad)
      if not lnum then return end
      local line = vim.api.nvim_buf_get_lines(buf, lnum - 1, lnum, false)[1] or ""
      pcall(vim.api.nvim_buf_set_extmark, buf, ns, lnum - 1, #line, {
        virt_text = chunks, virt_text_pos = "eol", hl_mode = "combine",
      })
      if bad then ok = false; first_bad = first_bad or lnum end
    end

    if not l_sub then ok = false end
    if not subj or subj == "" then
      mark(l_sub, red("required"), true)
    else
      mark(l_sub, green)
    end

    if not l_date then ok = false end
    if not dval or dval == "" then
      mark(l_date, hint("DD/MM/YYYY"), true)
    elseif not date_os then
      mark(l_date, red("DD/MM/YYYY"), true)
    else
      mark(l_date, green)
    end

    if not l_start then ok = false end
    if not sval or sval == "" then
      mark(l_start, hint("HH:MM"), true)
    elseif not hh then
      mark(l_start, red("HH:MM"), true)
    else
      mark(l_start, green)
    end

    if not l_dur then ok = false end
    if not dur or dur <= 0 then
      mark(l_dur, red("positive minutes"), true)
    else
      mark(l_dur, green)
    end

    if not l_att then ok = false end
    if bad_emails and #bad_emails > 0 then
      mark(l_att, red("bad email: " .. table.concat(bad_emails, ", ")), true)
    elseif emails and #emails > 0 then
      mark(l_att, green)
    else
      mark(l_att, { { "  ✓", "DiagnosticOk" }, { " optional", "Comment" } })
    end

    if not l_desc then ok = false end
    if desc and desc ~= "" then
      mark(l_desc, green)
    else
      mark(l_desc, hint("optional"))
    end

    return ok, first_bad, {
      subject = subj,
      date = date_os,
      hh = hh,
      mi = mi,
      duration = dur,
      attendees = emails or {},
      description = desc or "",
    }
  end

  local creating = false
  local function save()
    if creating then return end
    local ok, first_bad, v = validate()
    if not ok then
      vim.schedule(function()
        vim.notify("fix the marked fields before saving", vim.log.levels.WARN)
        if first_bad then pcall(vim.api.nvim_win_set_cursor, 0, { first_bad, 0 }) end
      end)
      return
    end
    local t = os.date("*t", v.date)
    local start_os = os.time({
      year = t.year, month = t.month, day = t.day,
      hour = v.hh, min = v.mi, sec = 0,
    })
    local end_os = start_os + v.duration * 60
    local tz = require("ms-teams.config").options.timezone or "UTC"
    local payload = {
      subject = v.subject,
      start = { dateTime = os.date("%Y-%m-%dT%H:%M:%S", start_os), timeZone = tz },
      ["end"] = { dateTime = os.date("%Y-%m-%dT%H:%M:%S", end_os), timeZone = tz },
      isOnlineMeeting = true,
      onlineMeetingProvider = "teamsForBusiness",
    }
    if #v.attendees > 0 then
      payload.attendees = {}
      for _, a in ipairs(v.attendees) do
        local ea = { address = a.address }
        if a.name and a.name ~= "" then ea.name = a.name end
        table.insert(payload.attendees, { emailAddress = ea, type = "required" })
      end
    end
    if v.description ~= "" then
      payload.body = { contentType = "text", content = v.description }
    end
    creating = true
    vim.bo[buf].modifiable = false
    vim.notify("creating Teams meeting...", vim.log.levels.INFO)
    graph.create_event(payload, function(ev, err)
      vim.schedule(function()
        creating = false
        if not vim.api.nvim_buf_is_valid(buf) then return end
        vim.bo[buf].modifiable = true
        if err or not ev then
          vim.notify("create meeting failed: " .. tostring(err), vim.log.levels.ERROR)
          return
        end
        vim.notify("Teams meeting created", vim.log.levels.INFO)
        if on_created then on_created() end
        pcall(vim.api.nvim_buf_delete, buf, { force = true })
        M.show_meeting(ev, "vsplit")
      end)
    end)
  end

  local grp = vim.api.nvim_create_augroup("MsTeamsNewMeeting" .. buf, { clear = true })
  vim.api.nvim_create_autocmd({ "TextChanged", "TextChangedI" }, {
    group = grp,
    buffer = buf,
    callback = function() validate() end,
  })
  vim.api.nvim_create_autocmd("BufWriteCmd", {
    group = grp,
    buffer = buf,
    callback = save,
  })

  set_key(buf, "new_meeting", "save", save, { desc = "Create meeting" })
  set_key(buf, "new_meeting", "help", function()
    open_keymap_float("New meeting keymaps", keymap_items())
  end, { desc = "Keymaps" })
  set_key(buf, "new_meeting", "close", function()
    vim.api.nvim_buf_delete(buf, { force = true })
  end)
  vim.defer_fn(validate, 50)
end

local function open_schedule_buf(name, open_mode)
  local buf
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b) == name then
      buf = b
      break
    end
  end
  if not buf then
    buf = vim.api.nvim_create_buf(true, false)
    vim.bo[buf].filetype = "ms-teams"
    set_listed_scratch(buf, name)
  end
  local win = vim.fn.bufwinid(buf)
  local min_height = math.max(12, math.min(25, math.floor(vim.o.lines * 0.5)))
  if win ~= -1 then
    vim.api.nvim_set_current_win(win)
    if vim.api.nvim_win_get_height(win) < 12 then
      pcall(vim.api.nvim_win_set_height, win, min_height)
    end
  elseif open_mode == "current" then
    vim.api.nvim_win_set_buf(0, buf)
  else
    vim.cmd("split")
    vim.api.nvim_win_set_buf(0, buf)
    pcall(vim.cmd, "resize " .. min_height)
  end
  pcall(function() vim.bo[buf].buflisted = true end)
  vim.wo.wrap = false
  local wrap_grp = vim.api.nvim_create_augroup("MsTeamsScheduleWrap" .. buf, { clear = true })
  vim.api.nvim_create_autocmd("BufWinEnter", {
    group = wrap_grp,
    buffer = buf,
    callback = function() vim.wo.wrap = false end,
  })
  return buf
end

function M.show_schedule(open_mode, date)
  local opts = require("ms-teams.config").options.schedule or {}
  local buf = open_schedule_buf("ms-teams://schedule", open_mode)
  local line_event, current_date = {}, date
  local function keymap_items()
    local items = {}
    local function add(section, action, label)
      local k = km(section, action)
      if k then table.insert(items, { k, label }) end
    end
    add("common", "open", "details (current window)")
    add("common", "open_vsplit", "details (vertical split)")
    add("common", "open_split", "details (horizontal split)")
    add("schedule", "week", "week view")
    add("schedule", "new", "new meeting")
    add("schedule", "next", "next day")
    add("schedule", "prev", "previous day")
    add("schedule", "date", "go to date")
    add("schedule", "current", "current day")
    add("schedule", "refresh", "refresh")
    add("schedule", "help", "keymaps")
    add("schedule", "close", "close")
    return items
  end
  local function hint_line()
    return keymap_hint("schedule") or ""
  end
  local function render(events, meta)
    if not vim.api.nvim_buf_is_valid(buf) then return end
    line_event = {}
    current_date = (meta and meta.date) or current_date
    local list = {}
    for _, e in ipairs(events) do
      if not (opts.hide_cancelled and nv(e.isCancelled)) then table.insert(list, e) end
    end
    local title = (meta and meta.date == os.date("%Y-%m-%d")) and "Today's meetings" or "Meetings"
    local lines = { "# " .. title .. " — " .. fmt_day(meta and meta.date) .. " (" .. #list .. ")",
      hint_line(), "" }
    local now = (meta and meta.now) or ""
    local confirmed = {}
    for _, e in ipairs(list) do
      table.insert(lines, event_line(e, now))
      line_event[#lines] = e
      if nv(nv(e.responseStatus) and nv(nv(e.responseStatus).response)) == "accepted" then
        table.insert(confirmed, #lines)
      end
    end
    if #list == 0 then table.insert(lines, "_no meetings_") end
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
    apply_confirmed_hl(buf, confirmed)
  end
  local function load(d)
    d = d or current_date or os.date("%Y-%m-%d")
    current_date = d
    if vim.api.nvim_buf_is_valid(buf) then
      vim.api.nvim_buf_set_lines(buf, 0, -1, false, { "# Meetings — " .. fmt_day(d), "", "_loading..._" })
    end
    graph.get_calendar_day(function(events, err, meta)
      vim.schedule(function()
        if not vim.api.nvim_buf_is_valid(buf) then return end
        if err then
          vim.api.nvim_buf_set_lines(buf, 0, -1, false,
            { "# Meetings — " .. fmt_day(d), "", "_failed: " .. tostring(err):sub(1, 200) .. "_" })
          return
        end
        render(events or {}, meta)
      end)
    end, d)
  end

  bind_common_open(buf, function() return line_event[vim.api.nvim_win_get_cursor(0)[1]] end)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_schedule_reload", load)
  set_key(buf, "schedule", "week", function() M.show_schedule_week("current", current_date) end,
    { desc = "Week view" })
  set_key(buf, "schedule", "new", function()
    M.new_meeting(current_date or os.date("%Y-%m-%d"), load)
  end, { desc = "New Teams meeting" })
  set_key(buf, "schedule", "next", function()
    load(add_days(current_date or os.date("%Y-%m-%d"), 1))
  end, { desc = "Next day" })
  set_key(buf, "schedule", "prev", function()
    load(add_days(current_date or os.date("%Y-%m-%d"), -1))
  end, { desc = "Previous day" })
  set_key(buf, "schedule", "date", function()
    prompt_date(current_date or os.date("%Y-%m-%d"), load)
  end, { desc = "Go to date" })
  set_key(buf, "schedule", "current", function()
    load(os.date("%Y-%m-%d"))
  end, { desc = "Current day" })
  set_key(buf, "schedule", "help", function()
    open_keymap_float("Schedule keymaps", keymap_items())
  end, { desc = "Keymaps" })
  set_key(buf, "schedule", "refresh", load, { desc = "Refresh meetings" })
  set_key(buf, "schedule", "close", function() vim.api.nvim_buf_delete(buf, { force = true }) end)
  load(date)
end

function M.show_schedule_week(open_mode, date)
  local opts = require("ms-teams.config").options.schedule or {}
  local buf = open_schedule_buf("ms-teams://schedule-week", open_mode)
  local line_event, line_day = {}, {}
  local current_date = date and week_start(date) or nil
  local function keymap_items()
    local items = {}
    local function add(section, action, label)
      local k = km(section, action)
      if k then table.insert(items, { k, label }) end
    end
    add("common", "open", "details (current window)")
    add("common", "open_vsplit", "details (vertical split)")
    add("common", "open_split", "details (horizontal split)")
    add("schedule_week", "day", "day view")
    add("schedule_week", "new", "new meeting")
    add("schedule_week", "next", "next week")
    add("schedule_week", "prev", "previous week")
    add("schedule_week", "date", "go to date")
    add("schedule_week", "current", "current week")
    add("schedule_week", "refresh", "refresh")
    add("schedule_week", "help", "keymaps")
    add("schedule_week", "close", "close")
    return items
  end
  local function hint_line()
    return keymap_hint("schedule_week") or ""
  end
  local function cursor_day()
    return line_day[vim.api.nvim_win_get_cursor(0)[1]] or current_date or os.date("%Y-%m-%d")
  end
  local function render(events, meta)
    if not vim.api.nvim_buf_is_valid(buf) then return end
    line_event, line_day = {}, {}
    local list = {}
    for _, e in ipairs(events) do
      if not (opts.hide_cancelled and nv(e.isCancelled)) then table.insert(list, e) end
    end
    local start_date = (meta and meta.date) or ""
    current_date = start_date
    local last_date = add_days(start_date, 6)
    local days = {}
    for i = 0, 6 do table.insert(days, add_days(start_date, i)) end
    local by_day = {}
    for _, e in ipairs(list) do
      local sdt = ev_dt(e, "start")
      local d = sdt and sdt:sub(1, 10) or start_date
      if d < start_date then d = start_date end
      if d >= start_date and d <= last_date then
        by_day[d] = by_day[d] or {}
        table.insert(by_day[d], e)
      end
    end
    local lines = { "# Week — " .. fmt_day(start_date) .. " – " .. fmt_day(last_date) .. " (" .. #list .. ")",
      hint_line(), "" }
    local now = (meta and meta.now) or ""
    local confirmed = {}
    for i, d in ipairs(days) do
      local evs = by_day[d] or {}
      table.insert(lines, "## " .. WEEKDAYS[i] .. " " .. fmt_day(d) .. " (" .. #evs .. ")")
      line_day[#lines] = d
      if #evs == 0 then table.insert(lines, "_no meetings_") end
      for _, e in ipairs(evs) do
        table.insert(lines, event_line(e, now))
        line_event[#lines] = e
        line_day[#lines] = d
        if nv(nv(e.responseStatus) and nv(nv(e.responseStatus).response)) == "accepted" then
          table.insert(confirmed, #lines)
        end
      end
      table.insert(lines, "")
    end
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
    apply_confirmed_hl(buf, confirmed)
  end
  local function load(d)
    d = week_start(d or current_date or os.date("%Y-%m-%d"))
    current_date = d
    if vim.api.nvim_buf_is_valid(buf) then
      vim.api.nvim_buf_set_lines(buf, 0, -1, false, { "# Week — " .. fmt_day(d), "", "_loading..._" })
    end
    graph.get_calendar_week(function(events, err, meta)
      vim.schedule(function()
        if not vim.api.nvim_buf_is_valid(buf) then return end
        if err then
          vim.api.nvim_buf_set_lines(buf, 0, -1, false,
            { "# Week — " .. fmt_day(d), "", "_failed: " .. tostring(err):sub(1, 200) .. "_" })
          return
        end
        render(events or {}, meta)
      end)
    end, d)
  end

  bind_common_open(buf, function() return line_event[vim.api.nvim_win_get_cursor(0)[1]] end)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_schedule_reload", load)
  set_key(buf, "schedule_week", "day", function()
    local today = os.date("%Y-%m-%d")
    local target
    if current_date == week_start(today) then
      target = today
    else
      target = current_date or week_start(today)
    end
    M.show_schedule("current", target)
  end, { desc = "Day view" })
  set_key(buf, "schedule_week", "new", function()
    M.new_meeting(cursor_day(), load)
  end, { desc = "New Teams meeting" })
  set_key(buf, "schedule_week", "next", function()
    load(add_days(current_date or os.date("%Y-%m-%d"), 7))
  end, { desc = "Next week" })
  set_key(buf, "schedule_week", "prev", function()
    load(add_days(current_date or os.date("%Y-%m-%d"), -7))
  end, { desc = "Previous week" })
  set_key(buf, "schedule_week", "date", function()
    prompt_date(current_date or os.date("%Y-%m-%d"), load)
  end, { desc = "Go to date" })
  set_key(buf, "schedule_week", "current", function()
    load(os.date("%Y-%m-%d"))
  end, { desc = "Current week" })
  set_key(buf, "schedule_week", "help", function()
    open_keymap_float("Week keymaps", keymap_items())
  end, { desc = "Keymaps" })
  set_key(buf, "schedule_week", "refresh", load, { desc = "Refresh this week's meetings" })
  set_key(buf, "schedule_week", "close", function() vim.api.nvim_buf_delete(buf, { force = true }) end)
  load(date)
end

function M.show_meeting(event, open_mode)
  if not event or event == vim.NIL then return end
  local id = nv(event.id) or tostring(os.time())
  local safe = id:gsub("[^%w%-_]", "_"):sub(1, 80)
  local bufname = "ms-teams://meeting/" .. safe
  local buf
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b) == bufname then
      buf = b
      break
    end
  end
  if not buf then
    buf = vim.api.nvim_create_buf(true, false)
    vim.bo[buf].filetype = "ms-teams"
    set_listed_scratch(buf, bufname)
  end
  pcall(function() vim.bo[buf].buflisted = true end)
  local win = vim.fn.bufwinid(buf)
  if win ~= -1 then
    vim.api.nvim_set_current_win(win)
  else
    if open_mode == "vsplit" then
      vim.cmd("vsplit")
    elseif open_mode == "split" then
      vim.cmd("split")
    end
    vim.api.nvim_win_set_buf(0, buf)
  end

  local event_id = id
  local resp = nv(nv(event.responseStatus) and nv(nv(event.responseStatus).response))
  local sdt, stz = ev_dt(event, "start")
  local edt = ev_dt(event, "end")
  local allday = nv(event.isAllDay) == true
  local om = nv(event.onlineMeeting)
  local join = (om and nv(om.joinUrl)) or nv(event.onlineMeetingUrl) or ""
  local web = nv(event.webLink) or ""
  local body = extract_message_plain({ body = nv(event.body) })
  local body_url = body:match("https?://[^%s<>\"']+")
  local url = join ~= "" and join or (web ~= "" and web or (body_url or ""))

  local lines = { "# " .. (nv(event.subject) or "(no subject)"), "", "## Details", "" }
  local function add(label, val)
    val = nv(val)
    if val ~= nil and tostring(val) ~= "" then
      table.insert(lines, "- **" .. label .. "**: " .. tostring(val))
    end
  end
  local when = allday and ("all day, " .. fmt_day(sdt))
    or (fmt_hm(sdt) .. "–" .. fmt_hm(edt) .. " " .. fmt_day(sdt) .. (stz and (" (" .. stz .. ")") or ""))
  add("When", when)
  add("Status", nv(event.showAs))
  add("Type", nv(event.type))
  add("Importance", nv(event.importance))
  if nv(event.isCancelled) then add("Cancelled", "yes") end
  if nv(event.isOnlineMeeting) then add("Online", nv(event.onlineMeetingProvider) or "yes") end
  local org = nv(nv(event.organizer) and nv(nv(event.organizer).emailAddress))
  if org then
    local oname = nv(org.name) or ""
    local oaddr = nv(org.address) or ""
    add("Organizer", oname .. (oaddr ~= "" and (" <" .. oaddr .. ">") or ""))
  end
  add("Location", nv(nv(event.location) and nv(nv(event.location).displayName)))
  if join ~= "" then add("Join URL", join) end
  if web ~= "" then add("Web link", web) end
  local cats = nv(event.categories)
  if type(cats) == "table" and #cats > 0 then add("Categories", table.concat(cats, ", ")) end
  add("Sensitivity", nv(event.sensitivity))
  add("Response", nv(nv(event.responseStatus) and nv(nv(event.responseStatus).response)))
  add("Created", nv(event.createdDateTime))
  add("Updated", nv(event.lastModifiedDateTime))
  if nv(event.seriesMasterId) then add("Series", "recurring instance") end
  if nv(event.hasAttachments) then add("Attachments", "yes") end

  table.insert(lines, "")
  table.insert(lines, "## Description")
  table.insert(lines, "")
  if body ~= "" then
    for line in body:gmatch("[^\n]+") do table.insert(lines, line) end
  else
    table.insert(lines, "_no description_")
  end
  table.insert(lines, "")

  local atts = nv(event.attendees)
  if type(atts) == "table" and #atts > 0 then
    table.insert(lines, "## Attendees (" .. #atts .. ")")
    for _, a in ipairs(atts) do
      if a ~= vim.NIL then
        local em = nv(a.emailAddress)
        local name = (em and nv(em.name)) or "?"
        local addr = (em and nv(em.address)) or ""
        local st = nv(nv(a.status) and nv(nv(a.status).response)) or ""
        st = RESPONSE_LABELS[st] or st
        local ty = nv(a.type) or ""
        table.insert(lines, string.format("- %s%s%s%s", name,
          addr ~= "" and (" <" .. addr .. ">") or "",
          st ~= "" and (" — " .. st) or "",
          ty ~= "" and (" (" .. ty .. ")") or ""))
      end
    end
    table.insert(lines, "")
  end

  local function keymap_items()
    local items = collect_keymap_items("meeting_detail", {
      { "open_url", "open URL" },
      { "copy_url", "copy URL" },
      { "accept", "accept" },
      { "decline", "decline" },
      { "tentative", "tentative" },
      { "refresh", "refresh" },
    })
    if resp == "organizer" then
      for _, it in ipairs(collect_keymap_items("meeting_detail", { { "delete", "delete" } })) do
        table.insert(items, it)
      end
    end
    for _, it in ipairs(collect_keymap_items("meeting_detail", { { "help", "see keymaps" }, { "close", "close" } })) do
      table.insert(items, it)
    end
    return items
  end
  local hint = {}
  for _, it in ipairs(keymap_items()) do
    table.insert(hint, it[1] .. " " .. it[2])
  end
  table.insert(lines, "Hints: " .. table.concat(hint, " | "))

  vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
  vim.api.nvim_buf_set_var(buf, "ms_teams_meeting_url", url)
  vim.api.nvim_buf_set_var(buf, "ms_teams_meeting_event", event)

  set_key(buf, "meeting_detail", "open_url", function()
    local u = vim.b[buf].ms_teams_meeting_url
    if not u or u == "" then vim.notify("no URL for this meeting", vim.log.levels.INFO); return end
    if vim.ui and vim.ui.open then vim.ui.open(u) else vim.fn.jobstart({ "open", u }, { detach = true }) end
  end, { desc = "Open meeting URL" })
  set_key(buf, "meeting_detail", "copy_url", function()
    local u = vim.b[buf].ms_teams_meeting_url
    if not u or u == "" then vim.notify("no URL for this meeting", vim.log.levels.INFO); return end
    pcall(vim.fn.setreg, "+", u)
    vim.notify("meeting URL copied", vim.log.levels.INFO)
  end, { desc = "Copy meeting URL" })
  set_key(buf, "meeting_detail", "help", function()
    open_keymap_float("Meeting keymaps", keymap_items())
  end, { desc = "Keymaps" })
  set_key(buf, "meeting_detail", "close", function() vim.api.nvim_buf_delete(buf, { force = true }) end)

  local function respond(kind)
    if not event_id then
      vim.notify("meeting has no id", vim.log.levels.WARN)
      return
    end
    if resp == "organizer" then
      vim.notify("you are the organizer of this meeting", vim.log.levels.INFO)
      return
    end
    if nv(event.isCancelled) then
      vim.notify("this meeting is cancelled", vim.log.levels.WARN)
      return
    end
    local labels = { accept = "ACCEPT", decline = "DECLINE", tentative = "TENTATIVE" }
    local function send()
      graph.respond_event(event_id, kind, { send_response = true }, function(_, err)
        vim.schedule(function()
          if err then
            vim.notify("meeting response failed: " .. tostring(err), vim.log.levels.ERROR)
            return
          end
          local new = kind == "accept" and "accepted"
            or (kind == "decline" and "declined" or "tentativelyAccepted")
          if type(event.responseStatus) ~= "table" then event.responseStatus = {} end
          event.responseStatus.response = new
          vim.notify("meeting " .. new, vim.log.levels.INFO)
          M.show_meeting(event, "current")
        end)
      end)
    end
    local prompt = "Send " .. (labels[kind] or kind) .. " response to the organizer?"
    if vim.ui and vim.ui.select then
      vim.ui.select({ "Yes", "No" }, { prompt = prompt }, function(choice)
        if choice == "Yes" then send() end
      end)
    else
      if vim.fn.confirm(prompt, "&Yes\n&No", 2) == 1 then send() end
    end
  end
  set_key(buf, "meeting_detail", "accept", function() respond("accept") end,
    { desc = "Accept meeting" })
  set_key(buf, "meeting_detail", "decline", function() respond("decline") end,
    { desc = "Decline meeting" })
  set_key(buf, "meeting_detail", "tentative", function() respond("tentative") end,
    { desc = "Tentatively accept meeting" })
  set_key(buf, "meeting_detail", "refresh", function()
    if not event_id then
      vim.notify("meeting has no id", vim.log.levels.WARN)
      return
    end
    vim.notify("refreshing meeting...", vim.log.levels.INFO)
    graph.get_event(event_id, function(fresh, err)
      vim.schedule(function()
        if err or not fresh then
          vim.notify("refresh failed: " .. tostring(err), vim.log.levels.ERROR)
          return
        end
        M.show_meeting(fresh, "current")
      end)
    end)
  end, { desc = "Refresh meeting" })
  set_key(buf, "meeting_detail", "delete", function()
    if not event_id then
      vim.notify("meeting has no id", vim.log.levels.WARN)
      return
    end
    if resp ~= "organizer" then
      vim.notify("only meetings you created can be deleted", vim.log.levels.WARN)
      return
    end
    local function do_delete()
      graph.delete_event(event_id, function(_, err)
        vim.schedule(function()
          if err then
            vim.notify("delete failed: " .. tostring(err), vim.log.levels.ERROR)
            return
          end
          vim.notify("meeting deleted", vim.log.levels.INFO)
          -- refresh any open day/week schedule buffers
          for _, b in ipairs(vim.api.nvim_list_bufs()) do
            if vim.api.nvim_buf_is_valid(b) then
              local ok, reload = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_schedule_reload")
              if ok and type(reload) == "function" then pcall(reload) end
            end
          end
          if vim.api.nvim_buf_is_valid(buf) then
            pcall(vim.api.nvim_buf_delete, buf, { force = true })
          end
        end)
      end)
    end
    local prompt = "Delete this meeting? Attendees will be notified."
    if vim.ui and vim.ui.select then
      vim.ui.select({ "Yes", "No" }, { prompt = prompt }, function(choice)
        if choice == "Yes" then do_delete() end
      end)
    else
      if vim.fn.confirm(prompt, "&Yes\n&No", 2) == 1 then do_delete() end
    end
  end, { desc = "Delete meeting" })
end

-- Synthesized notifications/activity view. Teams' real activity feed has no
-- public Graph read API, so this aggregates what we do have: unread chats,
-- mentions seen by the watcher, pending meeting invites and recent watch
-- activity.
function M.show_notifications(open_mode)
  local buf = open_schedule_buf("ms-teams://notifications", open_mode)
  local cache = require("ms-teams.cache")
  local graph = require("ms-teams.graph")
  local state = { chats = nil, invites = nil, invite_loading = true, chat_loading = false }
  local line_item = {}
  local seen_mention = {}

  local function get_me_info()
    local me = cache.load("me", 86400 * 365)
    if me and me.id then return me end
    return { id = vim.g.ms_teams_me_id, displayName = vim.g.ms_teams_me_name }
  end

  local function preview_text(p)
    local raw = nv(p.body)
    if type(raw) == "table" then raw = nv(raw.content) end
    raw = raw or nv(p.summary) or ""
    raw = tostring(raw):gsub("<[^>]+>", "")
      :gsub("&nbsp;", " "):gsub("&amp;", "&"):gsub("&lt;", "<")
      :gsub("&gt;", ">"):gsub("&quot;", '"')
    raw = raw:gsub("%s+", " "):gsub("^%s+", ""):gsub("%s+$", "")
    if #raw > 160 then raw = raw:sub(1, 157) .. "..." end
    return raw
  end

  local function preview_sender(p)
    local f = nv(p.from)
    local s = f and sender_display_name(f) or nil
    return (s and s ~= "" and s) or nil
  end

  local function mentions_me(p, me)
    if not p then return false end
    local raw = nv(p.body)
    if type(raw) == "table" then raw = nv(raw.content) end
    local low = tostring(raw or nv(p.summary) or ""):lower()
    if low:find("everyone", 1, true) or low:find("todos", 1, true)
        or low:find("@channel", 1, true) or low:find("@general", 1, true) then
      return true
    end
    if me and me.displayName and me.displayName ~= ""
        and low:find(me.displayName:lower(), 1, true) then
      return true
    end
    local mentions = nv(p.mentions)
    if mentions and type(mentions) == "table" then
      for _, m in ipairs(mentions) do
        if m ~= vim.NIL then
          local mid = nv(m.id) or (nv(m.mentioned) and nv(nv(m.mentioned).id))
          if mid and me and me.id and mid == me.id then return true end
          local mname = nv(m.displayName)
          if mname and me and me.displayName and mname == me.displayName then return true end
        end
      end
    end
    return false
  end

  local function chat_of(it)
    if it.chat then return it.chat end
    return {
      id = it.chat_id,
      topic = it.chat_name,
      chatType = it.chat_type or "group",
      teamId = it.team_id,
    }
  end

  local function history_item(it)
    return {
      kind = it.kind,
      chat = chat_of(it),
      chat_id = it.chat_id,
      chat_name = it.chat_name,
      message_id = it.message_id,
      created_at = it.created_at,
      preview = it.preview or "",
      ts = it.ts,
    }
  end

  local function build()
    local me = get_me_info()
    local chats = state.chats or {}
    local by_id = {}
    for _, c in ipairs(chats) do
      local id = nv(c.id)
      if id then by_id[id] = c end
    end
    local function mention_read(it)
      local c = by_id[it.chat_id]
      local last_read = cache.get_last_read(it.chat_id)
      if not last_read and c then
        local vp = nv(c.viewpoint)
        last_read = vp and nv(vp.lastMessageReadDateTime)
      end
      if last_read and last_read ~= "" and it.created_at and it.created_at ~= ""
          and it.created_at <= last_read then
        return true
      end
      if c and not has_unread(c) then return true end
      return false
    end
    local hist = cache.get_notifications(80)
    local mentions, activity = {}, {}
    seen_mention = {}
    for _, it in ipairs(hist) do
      local item = history_item(it)
      local c = by_id[it.chat_id]
      if c then item.chat = c end
      if item.kind == "mention" then
        if not mention_read(item) then
          local key = tostring(item.chat_id or "") .. "|"
            .. tostring(item.message_id or item.created_at or "")
          if not seen_mention[key] then
            seen_mention[key] = true
            table.insert(mentions, item)
          end
        end
      else
        table.insert(activity, item)
      end
    end

    local unread = {}
    for _, c in ipairs(chats) do
      if c ~= vim.NIL and nv(c.id) and nv(c.id) ~= "48:notes" and has_unread(c) then
        local p = nv(c.lastMessagePreview)
        local item = {
          kind = "chat",
          chat = c,
          chat_id = nv(c.id),
          message_id = p and nv(p.id) or nil,
          created_at = p and nv(p.createdDateTime) or nv(c.lastUpdatedDateTime),
          preview = p and preview_text(p) or "",
          sender = p and preview_sender(p) or nil,
        }
        table.insert(unread, item)
        if p and mentions_me(p, me) then
          local key = tostring(item.chat_id or "") .. "|"
            .. tostring(item.message_id or item.created_at or "")
          if not seen_mention[key] then
            seen_mention[key] = true
            table.insert(mentions, {
              kind = "mention",
              chat = c,
              chat_id = item.chat_id,
              message_id = item.message_id,
              created_at = item.created_at,
              preview = (item.sender and (item.sender .. ": ") or "") .. item.preview,
            })
          end
        end
      end
    end

    local function tkey(it) return it.created_at or "" end
    table.sort(mentions, function(a, b) return tkey(a) > tkey(b) end)
    table.sort(unread, function(a, b) return tkey(a) > tkey(b) end)
    table.sort(activity, function(a, b) return tkey(a) > tkey(b) end)

    local invites = {}
    for _, e in ipairs(state.invites or {}) do
      if e ~= vim.NIL and not nv(e.isCancelled) then
        local rs = nv(e.responseStatus)
        local resp = rs and nv(rs.response) or ""
        if resp == "notResponded" or resp == "none" then
          table.insert(invites, { kind = "meeting", event = e })
        end
      end
    end
    table.sort(invites, function(a, b)
      local as = nv(nv(a.event.start) and nv(nv(a.event.start).dateTime)) or ""
      local bs = nv(nv(b.event.start) and nv(nv(b.event.start).dateTime)) or ""
      return as < bs
    end)

    local lines = { "# Teams notifications", "" }
    local map = {}
    local function add(title, items, fmt)
      table.insert(lines, "## " .. title .. " (" .. #items .. ")")
      if #items == 0 then
        table.insert(lines, "_none_")
      else
        for _, it in ipairs(items) do
          local text = fmt(it)
          if text and text ~= "" then
            table.insert(lines, text)
            map[#lines] = it
          end
        end
      end
      table.insert(lines, "")
    end
    local function fmt_chat(it)
      local name = it.chat and format_chat(it.chat) or it.chat_name or "chat"
      local time = it.created_at and format_date(it.created_at) or ""
      local body = it.preview or ""
      if body == "" then body = "new message" end
      if it.sender and it.sender ~= "" and not body:find(it.sender, 1, true) then
        body = it.sender .. ": " .. body
      end
      return string.format("● **%s** — %s%s", name, body,
        time ~= "" and ("  _" .. time .. "_") or "")
    end
    add("Mentions", mentions, fmt_chat)
    add("Unread chats", unread, fmt_chat)
    add("Meeting invites", invites, function(it)
      local e = it.event
      local subject = nv(e.subject) or "(no subject)"
      local start = nv(nv(e.start) and nv(nv(e.start).dateTime)) or ""
      local org = nv(nv(e.organizer) and nv(nv(e.organizer).emailAddress))
      local orgname = org and (nv(org.name) or nv(org.address)) or ""
      local when = start ~= "" and (fmt_day(start) .. " " .. fmt_hm(start)) or ""
      return string.format("● **%s** — %s%s", subject, when ~= "" and when or "pending",
        orgname ~= "" and ("  _" .. orgname .. "_") or "")
    end)
    add("Recent activity", activity, fmt_chat)

    if state.chat_loading then
      table.insert(lines, "_loading chats..._")
      table.insert(lines, "")
    end
    if state.invite_loading then
      table.insert(lines, "_loading meeting invites..._")
      table.insert(lines, "")
    end
    table.insert(lines, "---")
    local hint = keymap_hint("notifications")
    if hint then table.insert(lines, hint) end
    return lines, map
  end

  local function render()
    if not vim.api.nvim_buf_is_valid(buf) then return end
    local lines, map = build()
    local win = vim.fn.bufwinid(buf)
    local view = nil
    if win ~= -1 then
      view = vim.api.nvim_win_call(win, function() return vim.fn.winsaveview() end)
    end
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
    line_item = map
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_notifications_line_map", map)
    if view and win ~= -1 then
      pcall(vim.api.nvim_win_call, win, function() vim.fn.winrestview(view) end)
    end
  end

  local function load(refresh)
    local cc = cache.load("chats")
    if cc and cc.chats then state.chats = cc.chats end
    state.chat_loading = not state.chats
    state.invites = nil
    state.invite_loading = true
    render()
    if refresh or not state.chats then
      graph.list_chats(function(chats, err)
        vim.schedule(function()
          if err or type(chats) ~= "table" then
            if err then
              vim.notify("notifications: chats failed: " .. tostring(err), vim.log.levels.WARN)
            end
          else
            state.chats = chats
            cache.save("chats", { chats = chats })
          end
          state.chat_loading = false
          render()
        end)
      end, { all = true, limit = 100 })
    end
    graph.get_upcoming_invites(function(events, err)
      vim.schedule(function()
        if not events then
          if err then
            vim.notify("notifications: invites failed: " .. tostring(err), vim.log.levels.WARN)
          end
          events = {}
        end
        state.invites = events
        state.invite_loading = false
        render()
      end)
    end)
  end

  -- Fetch pages from the newest message backwards until target_id is found.
  -- The open chat may have loaded only the latest (until-read) page with no
  -- next link, so a mention can be older than what is already in the buffer.
  local function fetch_history(chat, target_id, cb)
    local chat_id = nv(chat.id)
    if not chat_id then cb(false, {}, nil); return end
    local is_channel = nv(chat.chatType) == "channel" and nv(chat.teamId) ~= nil
    local team_id = nv(chat.teamId)
    local function list(nl, page_cb)
      if is_channel then
        graph.list_channel_messages(team_id, chat_id, page_cb, nl)
      else
        graph.list_messages(chat_id, page_cb, nl)
      end
    end
    local all, seen, pages, done = {}, {}, 0, false
    local function step(nl)
      pages = pages + 1
      list(nl, function(msgs, err, next2)
        if done then return end
        if err or not msgs then
          done = true
          cb(false, all, next2)
          return
        end
        local found = false
        for _, m in ipairs(msgs) do
          if m ~= vim.NIL and nv(m.id) and not seen[nv(m.id)] then
            seen[nv(m.id)] = true
            table.insert(all, m)
            if nv(m.id) == target_id then found = true end
          end
        end
        if found or not (next2 and next2 ~= "") or pages >= 40 then
          done = true
          cb(found, all, next2)
          return
        end
        step(next2)
      end)
    end
    step(nil)
  end

  local function open_item(item, mode)
    if not item then vim.notify("no notification on this line", vim.log.levels.WARN); return end
    if item.kind == "meeting" then
      M.show_meeting(item.event, mode or "current")
      return
    end
    local chat = item.chat or chat_of(item)
    local target = item.message_id
    local chat_id = nv(chat.id)
    local function has_target(b)
      if not b or not vim.api.nvim_buf_is_valid(b) then return false end
      local okm, m = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_id_to_lnum")
      return okm and type(m) == "table" and m[target] ~= nil
    end
    local function jump_when_ready(attempts)
      local b = resolve_detail_buf(chat, nil, target)
      if has_target(b) then
        ensure_message_and_jump(chat, b, target, "", false)
        return
      end
      if attempts > 0 then
        vim.defer_fn(function() jump_when_ready(attempts - 1) end, 150)
      end
    end
    if not target then
      M.show_messages(chat, mode or "current")
      return
    end
    local existing = resolve_detail_buf(chat, nil, target)
    if has_target(existing) then
      ensure_message_and_jump(chat, existing, target, "", false)
      return
    end
    vim.notify("loading history for notification...", vim.log.levels.INFO)
    fetch_history(chat, target, function(found, all, next2)
      if chat_id and all and #all > 0 then
        local safe_id = chat_id:gsub("[^%w%-_:.]", "_"):sub(1, 60)
        cache.save("messages_" .. safe_id, { messages = all, nextLink = next2 or "" })
      end
      if not found then
        vim.notify("notification message was not found in the chat history", vim.log.levels.WARN)
        M.show_messages(chat, mode or "current")
        return
      end
      local b = resolve_detail_buf(chat, nil, target)
      if b and silent_rerender(b, all, next2) and has_target(b) then
        ensure_message_and_jump(chat, b, target, "", false)
        return
      end
      M.show_messages(chat, mode or "current")
      vim.defer_fn(function() jump_when_ready(20) end, 150)
    end)
  end

  local function current_item()
    local lnum = vim.api.nvim_win_get_cursor(0)[1]
    return line_item[lnum]
  end

  set_key(buf, "notifications", "open", function()
    open_item(current_item(), "current")
  end, { desc = "Open notification" })
  set_key(buf, "notifications", "open_vsplit", function()
    open_item(current_item(), "vsplit")
  end, { desc = "Open notification in vertical split" })
  set_key(buf, "notifications", "open_split", function()
    open_item(current_item(), "split")
  end, { desc = "Open notification in split" })
  set_key(buf, "notifications", "refresh", function() load(true) end,
    { desc = "Refresh notifications" })
  set_key(buf, "notifications", "help", function()
    open_keymap_float("Notification keymaps", collect_keymap_items("notifications", {
      { "open", "open notification" },
      { "open_vsplit", "open in vertical split" },
      { "open_split", "open in split" },
      { "refresh", "refresh" },
      { "help", "see keymaps" },
      { "close", "close" },
    }))
  end, { desc = "Keymaps" })
  set_key(buf, "notifications", "close", function()
    if vim.api.nvim_buf_is_valid(buf) then
      pcall(vim.api.nvim_buf_delete, buf, { force = true })
    end
  end)
  pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_notifications_reload", function()
    local cc = cache.load("chats")
    if cc and cc.chats then state.chats = cc.chats end
    render()
  end)
  load(false)
end

function M.reload_notifications_buffers()
  for _, b in ipairs(vim.api.nvim_list_bufs()) do
    if vim.api.nvim_buf_is_valid(b)
        and vim.api.nvim_buf_get_name(b):find("ms-teams://notifications", 1, true) then
      local ok, reload = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_notifications_reload")
      if ok and type(reload) == "function" then pcall(reload) end
    end
  end
end

function M.show_messages(chat, open)
  open = open or "split"
  local chat_id = nv(chat.id)
  if not chat_id then
    vim.notify("chat has no id (vim.NIL)", vim.log.levels.ERROR)
    return
  end
  local is_channel = nv(chat.chatType) == "channel" and nv(chat.teamId) ~= nil
  local team_id = nv(chat.teamId)
  local cache = require("ms-teams.cache")
  local safe_id_cache = chat_id:gsub("[^%w%-_:.]", "_"):sub(1, 60)
  local cache_key = "messages_" .. safe_id_cache
  -- channels carry no server viewpoint: infer read position from previously
  -- cached messages (transient, per open) so detail highlights match chats
  if is_channel and not channel_last_read(chat_id) then
    local seen_newest = channel_seen_newest(chat_id)
    if seen_newest then
      chat.viewpoint = { lastMessageReadDateTime = seen_newest }
    end
  end
  local CACHE_TTL = 45
  local function do_list_messages(id, cb, nextLink)
    if is_channel then
      require("ms-teams.graph").list_channel_messages(team_id, id, cb, nextLink)
    else
      require("ms-teams.graph").list_messages(id, cb, nextLink)
    end
  end
  local function do_list_until_read(id, last_iso, cb)
    if is_channel then
      require("ms-teams.graph").list_channel_messages_until_read(team_id, id, last_iso, cb)
    else
      require("ms-teams.graph").list_messages_until_read(id, last_iso, cb)
    end
  end

  local function render_buffer(msgs, nextLink, opts)
    opts = opts or {}
    -- coalesce background re-renders (tab resolve, search jump, watch) — they
    -- fire in bursts and each full set_lines flickers the cursor
    if opts.no_cursor and opts.buf and vim.api.nvim_buf_is_valid(opts.buf) and not opts.force then
      local b = opts.buf
      if pending_detail_renders[b] then
        pending_detail_renders[b] = { msgs = msgs, nextLink = nextLink, opts = vim.deepcopy(opts) }
        return b
      end
      pending_detail_renders[b] = { msgs = msgs, nextLink = nextLink, opts = vim.deepcopy(opts) }
      vim.defer_fn(function()
        local p = pending_detail_renders[b]
        pending_detail_renders[b] = nil
        if p and vim.api.nvim_buf_is_valid(b) then
          p.opts.force = true
          -- keep same buf identity; bypass coalesce on this final flush
          render_buffer(p.msgs, p.nextLink, p.opts)
        end
      end, 35)
      return opts.buf
    end
    local is_cached = opts.is_cached
    if not msgs then msgs = {} end
    local buf = opts.buf
    local reuse = buf and vim.api.nvim_buf_is_valid(buf)
    if not reuse then
      -- reuse an existing buffer for this chat when present: creating a new
      -- one every time leaves timestamp-suffixed duplicates whose
      -- id_to_lnum maps desync the <CR>-jump scans
      local want = "__" .. safe_id_cache
      local displayed, hidden_list = nil, {}
      for _, b in ipairs(vim.api.nvim_list_bufs()) do
        if vim.api.nvim_buf_is_valid(b) then
          local n = vim.api.nvim_buf_get_name(b)
          local ok_id, bid = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat_id")
          local same_id = ok_id and bid and normalize_chat_id(bid) == normalize_chat_id(chat_id)
          if same_id or (n:find("ms-teams://chat", 1, true) and n:find(want, 1, true)) then
            if vim.fn.bufwinid(b) ~= -1 and not displayed then displayed = b
            else table.insert(hidden_list, b) end
          end
        end
      end
      if displayed then
        buf = displayed
      elseif #hidden_list > 0 then
        table.sort(hidden_list, function(a, c) return a > c end)
        buf = hidden_list[1]
      end
      if buf then
        -- drop remaining duplicates so future scans converge on one buffer
        for _, b in ipairs(hidden_list) do
          if b ~= buf then pcall(vim.api.nvim_buf_delete, b, { force = true }) end
        end
      else
        buf = vim.api.nvim_create_buf(true, false)
        vim.bo[buf].filetype = "ms-teams"
      end
    end
    local title = format_chat(chat) or nv(chat.topic) or nv(chat.chatType) or chat_id
    local safe_id = safe_id_cache
    local chat_name = title
    local safe_name = to_ascii(chat_name):gsub("[^%w%-_ %.]", "_"):gsub("%s+", "-"):sub(1, 40)
    set_listed_scratch(buf, "ms-teams://chat/" .. safe_name .. "__" .. safe_id)
    local HEADER_LINES = 4
    local header_suffix = is_cached and " (cached)" or ""
    local lines = { "# " .. chat_name, "", string.format("Chat: %s | %d messages%s", chat_id, #msgs, header_suffix), "" }
    -- enrich header for oneOnOne with missing members (was oneOnOne)
    if nv(chat.chatType) == "oneOnOne" and chat_name:match("^oneOnOne") then
      require("ms-teams.graph").get_chat(chat_id, function(full)
        if full and full.members then
          chat.members = full.members
          local new_name = format_chat(chat)
          if new_name and not new_name:match("^oneOnOne") then
            vim.schedule(function()
              if vim.api.nvim_buf_is_valid(buf) then
                local cur = vim.api.nvim_buf_get_lines(buf, 0, 1, false)[1] or ""
                if cur:match("^# oneOnOne") then
                  vim.api.nvim_buf_set_lines(buf, 0, 1, false, {"# " .. new_name})
                  pcall(vim.api.nvim_buf_set_name, buf, "ms-teams://chat/"..to_ascii(new_name):gsub("[^%w%-_ %.]","_"):gsub("%s+","-"):sub(1,40).."__"..safe_id)
                end
              end
            end)
          end
        end
      end)
    end
    local unread_msg_lines = {}
    local mention_names_seen = {}
    local id_to_lnum = {}
    local reply_to_target = {}
    local image_map = {}
    local sorted_msgs = {}
    for _, m in ipairs(msgs) do
      if m ~= vim.NIL and m ~= nil then table.insert(sorted_msgs, m) end
    end
    table.sort(sorted_msgs, function(a,b)
      local at = nv(a.createdDateTime) or ""
      local bt = nv(b.createdDateTime) or ""
      return at < bt
    end)

    -- learn id -> displayName from every identity in this chat before
    -- rendering: callStarted only carries the initiator id (displayName
    -- null), so resolve it against callEnded participants/members/me
    do
      -- seeds chat/session/disk members into the identity map internally
      get_chat_members(chat)
      for _, sm in ipairs(sorted_msgs) do
        local f = nv(sm.from)
        if f then remember_identity(nv(f.user) or f) end
        local ed = nv(sm.eventDetail)
        if ed then
          local ini = nv(ed.initiator)
          if ini then remember_identity(nv(ini.user) or ini) end
          for _, p in ipairs(nv(ed.callParticipants) or {}) do
            local part = nv(p) and nv(p.participant)
            if part then remember_identity(nv(part.user) or part) end
          end
          for _, mm in ipairs(nv(ed.members) or {}) do
            if mm ~= vim.NIL then remember_identity(nv(mm.user) or mm) end
          end
        end
      end
    end

    -- fetch members once per session when they would resolve a name we can
    -- see (system-event ids, reaction ids); repaint only when a visible
    -- line changes. chat_members_cache + members_failed prevent storms.
    local launched_members = false
    if chat_id and not get_chat_members(chat) and not members_fetching[chat_id]
        and (not members_failed[chat_id] or members_failed[chat_id] < 2) then
      local need_repaint, need_fetch = messages_need_members(sorted_msgs)
      if need_fetch then
        members_fetching[chat_id] = true
        launched_members = true
        local g = require("ms-teams.graph")
        local function on_members(full)
          members_fetching[chat_id] = nil
          local ms = full and nv(full.members)
          if type(ms) == "table" and #ms > 0 then
            chat_members_cache[chat_id] = ms
            -- seed now: names must be available to gr without a rerender
            for _, mm in ipairs(ms) do
              if mm ~= vim.NIL then remember_identity(nv(mm.user) or mm) end
            end
            pcall(require("ms-teams.cache").save_cached_members, chat_id, ms)
            if need_repaint then
              vim.schedule(function()
                if vim.api.nvim_buf_is_valid(buf) then
                  -- no_open: background rerender must never hit the split block
                  render_buffer(msgs, nextLink, { buf = buf, no_cursor = true, keep_cursor = true, no_open = true, is_cached = is_cached })
                end
              end)
            end
          else
            -- failed: cap retries, repaint so the /users fallback below takes over
            members_failed[chat_id] = (members_failed[chat_id] or 0) + 1
            vim.schedule(function()
              if vim.api.nvim_buf_is_valid(buf) then
                render_buffer(msgs, nextLink, { buf = buf, no_cursor = true, keep_cursor = true, no_open = true, is_cached = is_cached })
              end
            end)
          end
        end
        if nv(chat.chatType) == "channel" and nv(chat.teamId) then
          g.get_channel_members(nv(chat.teamId), chat_id, on_members)
        else
          g.get_chat(chat_id, on_members)
        end
      end
    end

    -- leftover reactant/event ids members can't give (shared channels,
    -- departed users, meeting chats): one /users queue pass per progress
    -- step, repaint when they land
    if chat_id and not launched_members and not members_fetching[chat_id]
        and not names_fetching[chat_id] then
      local missing = missing_name_uids(sorted_msgs)
      local n = #missing
      if n > 0 and names_tried[chat_id] ~= n then
        names_fetching[chat_id] = true
        names_tried[chat_id] = n
        resolve_names_async(missing, function()
          names_fetching[chat_id] = nil
          vim.schedule(function()
            -- another round only while the queue is still making progress
            if #missing_name_uids(sorted_msgs) < n then names_tried[chat_id] = nil end
            if vim.api.nvim_buf_is_valid(buf) then
              render_buffer(msgs, nextLink, { buf = buf, no_cursor = true, keep_cursor = true, no_open = true, is_cached = is_cached })
            end
          end)
        end)
      end
    end

    -- find last read message in sorted_msgs (the newest message where createdDateTime <= last_read_iso)
    local last_read_msg_idx = nil
    local last_read_iso = get_last_read_iso(chat)
    if last_read_iso and last_read_iso ~= "" then
      for i = #sorted_msgs, 1, -1 do
        local ct = nv(sorted_msgs[i].createdDateTime)
        if ct and ct <= last_read_iso then
          last_read_msg_idx = i
          break
        end
      end
    end

    -- find first unread message (review mode: includes own past mu point)
    local first_unread_idx = nil
    for i = 1, #sorted_msgs do
      if is_message_unread_or_review(sorted_msgs[i], chat) then first_unread_idx = i; break end
    end

    local inserted_last_read = false
    for i = 1, #sorted_msgs do
      local cur = sorted_msgs[i]
      if cur ~= vim.NIL and cur ~= nil and not inserted_last_read and first_unread_idx and i == first_unread_idx then
        -- Prefer the date of the actual last read message if present, otherwise format last_read_iso
        local date_str = ""
        if last_read_msg_idx and sorted_msgs[last_read_msg_idx] then
          local lr_msg = sorted_msgs[last_read_msg_idx]
          local lr_dt = format_date(nv(lr_msg.createdDateTime) or "")
          date_str = lr_dt ~= "" and lr_dt or ""
        elseif last_read_iso and last_read_iso ~= "" then
          date_str = format_date(last_read_iso)
        end
        local divider = date_str ~= "" and ("---------- Last read " .. date_str .. " ---------------") or "---------- Last read ---------------"
        table.insert(lines, divider)
        inserted_last_read = true
      end
      local res = build_message_lines(cur, chat)
      if not res then goto continue end
      local header_lnum = #lines + 1
      if res.id then id_to_lnum[res.id] = header_lnum end
      if res.is_unread then unread_msg_lines[header_lnum] = true end
      if res.mention_names then
        for _, n in ipairs(res.mention_names) do
          if n ~= "" then mention_names_seen[n] = true end
        end
      end
      for idx, l in ipairs(res.lines) do
        table.insert(lines, l)
        if res.reply_target and #lines == header_lnum + 1 and res.reply_preview then
          reply_to_target[#lines] = res.reply_target
        end
        if (l:find("%[Image:") or l:find("%[File:")) and res.img_srcs and #res.img_srcs > 0 then
          -- map this image line to its src (by order, nth image line -> nth src)
          local img_idx = 0
          for _, ll in ipairs(res.lines) do
            if ll:find("%[Image:") or ll:find("%[File:") then
              img_idx = img_idx + 1
              if ll == l then
                image_map[#lines] = res.img_srcs[img_idx]
                break
              end
            end
          end
        end
      end
      ::continue::
    end
    table.insert(lines, "---")
    table.insert(lines, "Chat: " .. format_chat(chat) .. " | " .. #msgs .. " messages")
    local hint_line = keymap_hint("chat_detail")
    if hint_line then table.insert(lines, hint_line) end

    -- dirty check: skip full set_lines/highlights if content identical (major flicker source)
    local do_render = true
    if not opts.force and vim.api.nvim_buf_is_valid(buf) then
      local ok_old, old = pcall(vim.api.nvim_buf_get_lines, buf, 0, -1, false)
      if ok_old and old and #old == #lines then
        local same = true
        for i = 1, #lines do if old[i] ~= lines[i] then same = false; break end end
        if same then do_render = false end
      end
    end
    local ns = vim.api.nvim_create_namespace("ms_teams_msg_unread")
    -- did this buffer already render before? re-renders must preserve the
    -- cursor/scroll instead of jumping to first_unread/#lines (scroll-to-bottom)
    local had_map = false
    do
      local okm, mm = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_id_to_lnum")
      had_map = okm and type(mm) == "table"
    end
    local restored_view = false
    if do_render then
      -- preserve view for re-renders: background paints, live merges and
      -- send/reply reloads must not scroll to the end
      local win_for_view = vim.fn.bufwinid(buf)
      local saved_view = nil
      if win_for_view ~= -1 and (opts.no_cursor or opts.keep_cursor or had_map) then
        saved_view = vim.api.nvim_win_call(win_for_view, function() return vim.fn.winsaveview() end)
      end
      vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
      if saved_view and win_for_view ~= -1 then
        pcall(vim.api.nvim_win_call, win_for_view, function() vim.fn.winrestview(saved_view) end)
        restored_view = true
      end
    end
    -- highlights always re-applied: unread state can change without text
    -- changes, and extmark updates don't move the cursor
    do
      local hl_group = get_unread_hl_group()
      vim.api.nvim_buf_clear_namespace(buf, ns, 0, -1)
      for lnum, _ in pairs(unread_msg_lines) do
        vim.api.nvim_buf_add_highlight(buf, ns, hl_group, lnum - 1, 0, eol_col(buf, lnum))
      end
      -- style @mentions (real Teams <at> tags) like Teams does
      if next(mention_names_seen) then
        pcall(vim.api.nvim_set_hl, 0, "MsTeamsMention", { default = true, bold = true, fg = "#5b9bd5" })
        for lnum = 1, #lines do
          local l = lines[lnum]
          for name in pairs(mention_names_seen) do
            local pat = "@" .. name
            local init = 1
            while true do
              local s = l:find(pat, init, true)
              if not s then break end
              vim.api.nvim_buf_add_highlight(buf, ns, "MsTeamsMention", lnum - 1, s - 1, s - 1 + #pat)
              init = s + #pat
            end
          end
        end
      end
    end
    -- keep ns var even when skipping render
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_ns", ns)

    -- did this buffer already render before? re-renders must preserve the
    -- cursor instead of jumping to first_unread/#lines (scroll-to-bottom)
    vim.api.nvim_buf_set_var(buf, "ms_teams_chat_id", chat_id)
    vim.api.nvim_buf_set_var(buf, "ms_teams_chat", chat)
    vim.api.nvim_buf_set_var(buf, "ms_teams_raw_msgs", msgs)
    vim.api.nvim_buf_set_var(buf, "ms_teams_id_to_lnum", id_to_lnum)
    vim.api.nvim_buf_set_var(buf, "ms_teams_reply_map", reply_to_target)
    vim.api.nvim_buf_set_var(buf, "ms_teams_image_map", image_map)
    vim.api.nvim_buf_set_var(buf, "ms_teams_unread_lines", unread_msg_lines)
    vim.api.nvim_buf_set_var(buf, "ms_teams_nextLink", nextLink or "")
    vim.api.nvim_buf_set_var(buf, "ms_teams_total", #msgs)
    vim.api.nvim_buf_set_var(buf, "ms_teams_ns", ns)
    vim.api.nvim_buf_set_var(buf, "ms_teams_cache_key", cache_key)
    -- expose silent re-render for jump flows (same buffer, no window changes)
    pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_detail_render", function(m, nl, o)
      o = o or {}
      o.buf = buf
      o.no_open = true
      return render_buffer(m, nl, o)
    end)
    -- resolve tabReference attachments (e.g. Excel added as tab): fetch chat
    -- tabs once, patch contentUrl on the message objects, re-render silently
    do
      local pending = {}
      for _, m in ipairs(msgs) do
        if m ~= vim.NIL and m ~= nil then
          local matts = nv(m.attachments)
          if matts and type(matts) == "table" then
            for _, a in ipairs(matts) do
              if a ~= vim.NIL and nv(a.contentType) == "tabReference" and not a._tab_failed and not a._tab_direct then
                local existing = nv(a.contentUrl) or ""
                -- stable sharing links (/:x:/) are reused as-is; direct URLs
                -- may be stale (cached) so they are always re-resolved
                if not existing:find("/:[a-z]:/") then
                  local tid, tname = parse_tab_reference(nv(a.content) or "")
                  local mname = fully_decode(nv(a.name) or "")
                  if mname == "" and tname then mname = fully_decode(tname) end
                  if tid or mname ~= "" then
                    table.insert(pending, { att = a, tab_id = tid, match_name = mname ~= "" and mname or nil })
                  end
                end
              end
            end
          end
        end
      end
      if #pending > 0 and os.time() >= tab_throttle_until then
        require("ms-teams.graph").list_chat_tabs(chat_id, function(tabs, terr)
          if not tabs then
            for _, p in ipairs(pending) do p.att._tab_failed = true end
            if tostring(terr):find("TooManyRequests") then
              tab_throttle_until = os.time() + 300
              vim.notify("ms-teams: tab resolve throttled, paused 5m", vim.log.levels.WARN)
            else
              vim.notify("ms-teams: tab file resolve failed: " .. tostring(terr), vim.log.levels.ERROR)
            end
            return
          end
          local by_id = {}
          if type(tabs) == "table" then
            for _, t in ipairs(tabs) do
              if t ~= vim.NIL and nv(t.id) then by_id[nv(t.id)] = t end
            end
          end
          local changed = false
          local link_pending = {}
          for _, p in ipairs(pending) do
            local t = p.tab_id and by_id[p.tab_id] or nil
            if not t and p.match_name then
              local want = p.match_name:lower()
              for _, cand in pairs(by_id) do
                local dn = nv(cand.displayName) or ""
                if dn == p.match_name or dn:lower() == want then t = cand; break end
              end
            end
            p.tab = t
            if t then
              local cfg = nv(t.configuration) or {}
              local did, docid = parse_drive_ids(nv(cfg.websiteUrl) or "")
              if did and docid then
                p.drive_id, p.doc_id = did, docid
                table.insert(link_pending, p)
              else
                local url = unwrap_tab_url(nv(cfg.contentUrl) or nv(cfg.websiteUrl) or "")
                if url ~= "" then
                  if p.att.contentUrl ~= url then p.att.contentUrl = url; changed = true end
                  if (nv(p.att.name) or "") == "" then
                    local nn = nv(t.displayName) or p.match_name or "tab file"
                    if nn ~= "" then p.att.name = nn; changed = true end
                  end
                  p.att._tab_direct = true
                else
                  p.att._tab_failed = true
                end
              end
            else
              p.att._tab_failed = true
            end
          end
          local function finish_tabs()
            if changed then
              vim.schedule(function()
                if not vim.api.nvim_buf_is_valid(buf) then return end
                local win = vim.fn.bufwinid(buf)
                local cur = win ~= -1 and vim.api.nvim_win_get_cursor(win) or nil
                render_buffer(msgs, nextLink, { buf = buf, keep_cursor = true, no_open = true, is_cached = opts.is_cached, target_cursor = cur and cur[1] or nil })
              end)
            else
              vim.notify("ms-teams: could not resolve tab file (tab not found or no contentUrl)", vim.log.levels.WARN)
            end
          end
          if #link_pending == 0 then finish_tabs(); return end
          local remaining = #link_pending
          for _, p in ipairs(link_pending) do
            graph.create_sharing_link(p.drive_id, p.doc_id, function(link_url, lerr)
              if link_url and link_url ~= "" then
                if p.att.contentUrl ~= link_url then p.att.contentUrl = link_url; changed = true end
                if (nv(p.att.name) or "") == "" then
                  local nn = (p.tab and nv(p.tab.displayName)) or p.match_name or "tab file"
                  if nn ~= "" then p.att.name = nn; changed = true end
                end
              else
                -- fallback to direct file URL (may need interactive login)
                local cfg = (p.tab and nv(p.tab.configuration)) or {}
                local url = unwrap_tab_url(nv(cfg.contentUrl) or nv(cfg.websiteUrl) or "")
                if url ~= "" then
                  if p.att.contentUrl ~= url then p.att.contentUrl = url; changed = true end
                  if (nv(p.att.name) or "") == "" then
                    local nn = (p.tab and nv(p.tab.displayName)) or p.match_name or "tab file"
                    if nn ~= "" then p.att.name = nn; changed = true end
                  end
                  p.att._tab_direct = true
                else
                  p.att._tab_failed = true
                end
              end
              remaining = remaining - 1
              if remaining == 0 then finish_tabs() end
            end)
          end
        end)
      end
    end
    if not opts.no_open then
      -- the async fetch may resolve after focus moved back to quickfix
      -- (e.g. <CR> on a qf entry, then browse qf while loading): never
      -- paint the detail into a quickfix (or floating) window, it would
      -- convert/close it
      if vim.bo[vim.api.nvim_win_get_buf(0)].buftype == "quickfix" then
        for _, w in ipairs(vim.api.nvim_list_wins()) do
          local ok_cfg, cfg = pcall(vim.api.nvim_win_get_config, w)
          if ok_cfg and cfg and cfg.relative ~= "" then goto next_render_win end
          if vim.bo[vim.api.nvim_win_get_buf(w)].buftype ~= "quickfix" then
            vim.api.nvim_set_current_win(w)
            break
          end
          ::next_render_win::
        end
      end
      if open == "current" then
        vim.api.nvim_win_set_buf(0, buf)
      elseif open == "vsplit" then
        vim.cmd("vsplit")
        vim.api.nvim_win_set_buf(0, buf)
      else
        vim.cmd("split")
        vim.api.nvim_win_set_buf(0, buf)
      end

    end
    local first_unread = nil
    for lnum, _ in pairs(unread_msg_lines) do
      if not first_unread or lnum < first_unread then first_unread = lnum end
    end
    local target = opts.target_cursor
    if not target and not opts.no_cursor and not restored_view then
      if had_map then
        -- re-render of an already-painted buffer: keep the user's cursor
        -- (clamped below); never auto-jump to first_unread/#lines
        local win0 = vim.fn.bufwinid(buf)
        if win0 ~= -1 then
          local okc, cc = pcall(vim.api.nvim_win_get_cursor, win0)
          if okc and cc then target = cc[1] end
        end
      else
        target = first_unread or #lines
      end
    end
    -- no_cursor: background re-render for jump flows must not move any cursor
    if target and not opts.no_cursor then
      vim.defer_fn(function()
        if vim.api.nvim_buf_is_valid(buf) then
          local win = vim.fn.bufwinid(buf)
          if win ~= -1 then
            -- clamp: re-fetch may return fewer lines (first page) than the
            -- saved cursor; unclamped set_cursor fails and nvim drops to bottom
            local lc = vim.api.nvim_buf_line_count(buf)
            target = math.max(1, math.min(target, lc))
            pcall(vim.api.nvim_win_set_cursor, win, { target, 0 })
          end
        end
      end, 10)
    end

    local loading = false
    local function do_load_older()
      if loading then vim.notify("already loading...", vim.log.levels.INFO); return end
      local nl = ""
      local ok, v = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_nextLink")
      if ok then nl = v or "" end
      if not nl or nl == "" then
        vim.notify("no more messages (top reached)", vim.log.levels.INFO)
        return
      end
      local win_before = vim.fn.bufwinid(buf)
      local view_before = nil
      local lnum_before = nil
      local col_before = 0
      local target_id_before = nil
      local target_lnum_before = nil
      if win_before ~= -1 then
        view_before = vim.api.nvim_win_call(win_before, function() return vim.fn.winsaveview() end)
        local cur = vim.api.nvim_win_get_cursor(win_before)
        lnum_before = cur[1]
        col_before = cur[2]
        -- find message id under cursor (nearest header <= lnum)
        local ok_map, id_map = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_id_to_lnum")
        if ok_map and type(id_map) == "table" and lnum_before then
          local best_lnum = -1
          for id, lnum in pairs(id_map) do
            if lnum <= lnum_before and lnum > best_lnum then
              best_lnum = lnum
              target_id_before = id
              target_lnum_before = lnum
            end
          end
          if not target_id_before then
            local min_lnum = math.huge
            for id, lnum in pairs(id_map) do
              if lnum < min_lnum then min_lnum = lnum; target_id_before = id; target_lnum_before = lnum end
            end
          end
        end
      end
      loading = true
      vim.notify("loading 50 older messages...", vim.log.levels.INFO)
      -- virtual progress (no real line insertion → no flicker/layout shift)
      pcall(vim.api.nvim_buf_clear_namespace, buf, detail_loading_ns, 0, -1)
      pcall(vim.api.nvim_buf_set_extmark, buf, detail_loading_ns, HEADER_LINES - 1, 0, { virt_text = { { "⟳ Loading 50 more…", "Comment" } }, virt_text_pos = "eol", hl_mode = "combine" })
      do_list_messages(chat_id, function(more, err2, next2)
        vim.schedule(function()
          if not vim.api.nvim_buf_is_valid(buf) then loading=false; return end
          pcall(vim.api.nvim_buf_clear_namespace, buf, detail_loading_ns, 0, -1)
          if err2 then
            vim.notify("load more failed: "..err2, vim.log.levels.ERROR)
            loading=false; return
          end
          if not more or #more==0 then
            vim.notify("no more messages", vim.log.levels.INFO)
            pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_nextLink", next2 or "")
            loading=false; return
          end
           local tmp_lines = {}
           local new_id_to_lnum = {}
           local new_reply_map = {}
           local new_unread = {}
           local new_image_map = {}
           for i = #more, 1, -1 do
             local res = build_message_lines(more[i], chat)
             if not res then goto cont2 end
             local h_lnum_in_block = #tmp_lines + 1
             if res.id then new_id_to_lnum[res.id] = HEADER_LINES + h_lnum_in_block end
             if res.is_unread then new_unread[HEADER_LINES + h_lnum_in_block] = true end
             for idx, l in ipairs(res.lines) do
               table.insert(tmp_lines, l)
               local abs_lnum = HEADER_LINES + h_lnum_in_block + idx -1
               if res.reply_target and idx == 2 and res.reply_preview then
                 new_reply_map[abs_lnum] = res.reply_target
               end
                if (l:find("%[Image:") or l:find("%[File:")) and res.img_srcs and #res.img_srcs > 0 then
                  -- map this image line to its src (nth image)
                  local img_idx = 0
                  for _, ll in ipairs(res.lines) do
                    if ll:find("%[Image:") or ll:find("%[File:") then
                      img_idx = img_idx + 1
                      if ll == l then
                        new_image_map[abs_lnum] = res.img_srcs[img_idx]
                        break
                      end
                    end
                  end
                end
             end
             ::cont2::
           end
          local inserted = #tmp_lines
          if inserted == 0 then
            vim.notify("no renderable older messages", vim.log.levels.WARN)
            pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_nextLink", next2 or "")
            loading=false; return
          end
          local cur_msgs = {}
          pcall(function() cur_msgs = vim.api.nvim_buf_get_var(buf, "ms_teams_raw_msgs") or {} end)
          local combined = {}
          for _, m in ipairs(cur_msgs) do table.insert(combined, m) end
          for _, m in ipairs(more) do table.insert(combined, m) end
          pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_raw_msgs", combined)
          cache.save(cache_key, { messages = combined, nextLink = next2 or "" })

           -- Re-render entire buffer with all accumulated messages so sorting & Last read divider are 100% consistent
            render_buffer(combined, next2, { is_cached = false, buf = buf, no_open = true, no_cursor = true, force = true })

            local win = vim.fn.bufwinid(buf)
            if win ~= -1 and target_id_before then
              local ok_new, new_map = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_id_to_lnum")
              local new_lnum = ok_new and new_map and new_map[target_id_before] or nil
              if new_lnum then
                local offset = 0
                if lnum_before and target_lnum_before then offset = lnum_before - target_lnum_before end
                local cur_keep = new_lnum + offset
                if view_before then
                  local delta = new_lnum - (target_lnum_before or lnum_before or new_lnum)
                  view_before.topline = view_before.topline + delta
                  view_before.lnum = cur_keep
                  view_before.col = col_before
                  view_before.lnum_add = 0
                  pcall(vim.api.nvim_win_call, win, function() vim.fn.winrestview(view_before) end)
                end
                pcall(vim.api.nvim_win_set_cursor, win, { cur_keep, col_before })
              elseif view_before and lnum_before then
                -- fallback: line offset
                local cur_keep2 = lnum_before + inserted
                view_before.lnum = cur_keep2
                pcall(vim.api.nvim_win_call, win, function() vim.fn.winrestview(view_before) end)
                pcall(vim.api.nvim_win_set_cursor, win, { cur_keep2, col_before })
              end
            elseif win ~= -1 and lnum_before then
              local cur_keep2 = lnum_before + inserted
              if view_before then
                view_before.lnum = cur_keep2
                pcall(vim.api.nvim_win_call, win, function() vim.fn.winrestview(view_before) end)
              end
              pcall(vim.api.nvim_win_set_cursor, win, { cur_keep2, col_before })
            end
            vim.notify(string.format("50 more messages loaded (%d total)%s", #combined, (next2 and next2~="" and "" or " - all loaded")), vim.log.levels.INFO)
          loading = false
        end)
      end, nl)
    end

    -- dedicated compose split (option 1): S opens an editable buffer with all your shortcuts, <C-s> sends
    local compose_buf = nil
    local function send_compose()
      if not compose_buf or not vim.api.nvim_buf_is_valid(compose_buf) then
        vim.notify("no compose buffer", vim.log.levels.WARN); return
      end
      local lines = vim.api.nvim_buf_get_lines(compose_buf, 0, -1, false)
      local text = table.concat(lines, "\n"):gsub("^%s+", ""):gsub("%s+$", "")
      if text == "" then vim.notify("compose empty", vim.log.levels.WARN); return end
      -- remember where the user was before the compose split closes: sending
      -- must not scroll the chat to the end
      local chat_win = vim.fn.bufwinid(buf)
      local chat_view = chat_win ~= -1 and vim.api.nvim_win_call(chat_win, function() return vim.fn.winsaveview() end) or nil
      vim.bo[compose_buf].modifiable = false
      graph.send_message(chat_id, text, function(_, err)
        vim.schedule(function()
          if compose_buf and vim.api.nvim_buf_is_valid(compose_buf) then
            vim.bo[compose_buf].modifiable = true
          end
          if err then vim.notify("send failed: " .. err, vim.log.levels.ERROR); return end
          vim.notify("sent", vim.log.levels.INFO)
          -- close compose window and wipe buffer
          if compose_buf and vim.api.nvim_buf_is_valid(compose_buf) then
            local win = vim.fn.bufwinid(compose_buf)
            if win ~= -1 then
              pcall(vim.api.nvim_win_close, win, true)
            end
            pcall(vim.api.nvim_buf_delete, compose_buf, { force = true })
            compose_buf = nil
          end
          local safe = chat_id:gsub("[^%w%-_:.]", "_"):sub(1, 60)
          pcall(vim.fn.delete, vim.fn.stdpath("cache") .. "/ms-teams/messages_" .. safe .. ".json")
          do_list_messages(chat_id, function(fresh, err2, freshNext)
            if err2 or not fresh then return end
            vim.schedule(function()
              if not vim.api.nvim_buf_is_valid(buf) then return end
              cache.save(cache_key, { messages = fresh, nextLink = freshNext or "" })
              render_buffer(fresh, freshNext,
                { is_cached = false, buf = buf, no_open = true, keep_cursor = true, force = true })
              local w = vim.fn.bufwinid(buf)
              if chat_view and w ~= -1 then
                pcall(vim.api.nvim_win_call, w, function() vim.fn.winrestview(chat_view) end)
              end
            end)
          end)
        end)
      end)
    end
    local function paste_image_to_compose()
      if not compose_buf or not vim.api.nvim_buf_is_valid(compose_buf) then return end
      local attach_dir = vim.fn.stdpath("cache") .. "/ms-teams/attachments"
      vim.fn.mkdir(attach_dir, "p")
      local filename = "image_" .. os.date("%Y%m%d_%H%M%S") .. ".png"
      local filepath = attach_dir .. "/" .. filename

      -- 1. Try pngpaste (fastest on macOS)
      local out = vim.fn.system({ "pngpaste", filepath })
      local ok_save = (vim.v.shell_error == 0 and vim.fn.filereadable(filepath) == 1 and vim.fn.getfsize(filepath) > 100)

      -- 2. Fallback to osascript on macOS if pngpaste failed
      if not ok_save then
        local apple_script = string.format([[
          set targetPath to POSIX file "%s"
          try
            set theImage to the clipboard as «class PNGf»
            set theFile to open for access targetPath with write permission
            set eof theFile to 0
            write theImage to theFile
            close access theFile
            return "OK"
          on error
            try
              close access targetPath
            end try
            return "ERROR"
          end try
        ]], filepath)
        local osa_out = vim.fn.system({ "osascript", "-e", apple_script })
        ok_save = (vim.v.shell_error == 0 and osa_out:find("OK") and vim.fn.filereadable(filepath) == 1 and vim.fn.getfsize(filepath) > 100)
      end

      if not ok_save then
        vim.notify("No valid PNG image found in system clipboard (copy an image first)", vim.log.levels.WARN)
        return
      end

      local image_markdown = string.format("![image](%s)", filepath)
      local cur_win = vim.fn.bufwinid(compose_buf)
      local cur_pos = cur_win ~= -1 and vim.api.nvim_win_get_cursor(cur_win) or { 1, 0 }
      local row = cur_pos[1]
      local cur_line = vim.api.nvim_buf_get_lines(compose_buf, row - 1, row, false)[1] or ""

      if cur_line == "" then
        vim.api.nvim_buf_set_lines(compose_buf, row - 1, row, false, { image_markdown })
      else
        vim.api.nvim_buf_set_lines(compose_buf, row, row, false, { image_markdown })
        if cur_win ~= -1 then
          pcall(vim.api.nvim_win_set_cursor, cur_win, { row + 1, 0 })
        end
      end
      vim.notify("Pasted image from clipboard: " .. filename, vim.log.levels.INFO)
    end

    local function open_compose()
      local cname = "ms-teams://compose/" .. safe_id_cache
      for _, b in ipairs(vim.api.nvim_list_bufs()) do
        if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b) == cname then compose_buf = b; break end
      end
      if not compose_buf or not vim.api.nvim_buf_is_valid(compose_buf) then
        compose_buf = vim.api.nvim_create_buf(false, true)
        vim.api.nvim_buf_set_name(compose_buf, cname)
        vim.bo[compose_buf].buftype = "acwrite"
        vim.bo[compose_buf].bufhidden = "hide"
        vim.bo[compose_buf].swapfile = false
        vim.bo[compose_buf].filetype = "ms-teams"
        vim.api.nvim_buf_set_var(compose_buf, "ms_teams_compose_chat_id", chat_id)
        vim.keymap.set({ "n", "i" }, "<C-s>", send_compose, { buffer = compose_buf, desc = "Teams send compose" })
        vim.keymap.set({ "n", "i" }, "<C-p>", paste_image_to_compose, { buffer = compose_buf, desc = "Teams paste clipboard image" })
        vim.keymap.set("n", "q", function() vim.api.nvim_buf_delete(compose_buf, { force = true }) end, { buffer = compose_buf, desc = "Close compose" })
        vim.api.nvim_create_autocmd("BufWriteCmd", { buffer = compose_buf, callback = send_compose })
        vim.api.nvim_buf_set_lines(compose_buf, 0, -1, false, { "" })
      end
      local chat_win = vim.fn.bufwinid(buf)
      if chat_win ~= -1 then vim.api.nvim_set_current_win(chat_win) end
      vim.cmd("belowright 7split")
      vim.api.nvim_win_set_buf(0, compose_buf)
    end
    set_key(buf, "chat_detail", "reply", open_compose, { desc = "Teams compose reply" })
    set_key(buf, "chat_detail", "close", function() vim.api.nvim_buf_delete(buf, { force = true }) end)
    set_key(buf, "chat_detail", "participants", function() M.show_participants(chat) end, { desc = "Teams participants" })
    set_key(buf, "chat_detail", "help", function()
      open_keymap_float("Chat keymaps", collect_keymap_items("chat_detail", {
        { "jump", "jump to original / reactions" },
        { "reply", "reply" },
        { "participants", "participants" },
        { "user_detail", "user detail (1:1 chats)" },
        { "search", "search in chat" },
        { "open_link", "open link / file under cursor" },
        { "refresh", "refresh messages" },
        { "load_older", "load 50 older messages" },
        { "mark_read", "mark chat read" },
        { "mark_unread", "mark chat unread" },
        { "reactions_split", "reactions in horizontal split" },
        { "reactions_vsplit", "reactions in vertical split" },
        { "help", "see keymaps" },
        { "close", "close" },
      }))
    end, { desc = "Keymaps" })
    set_key(buf, "chat_detail", "user_detail", function() M.show_user_from_chat(chat) end,
      { desc = "User detail (1:1 chats)" })
    set_key(buf, "chat_detail", "search", function() M.search_in_chat(chat, buf) end, { desc = "Search in chat (buffer)" })
    set_key(buf, "chat_detail", "open_link", function()
      local lnum = vim.api.nvim_win_get_cursor(0)[1]
      local line = vim.api.nvim_get_current_line()
      if not (line:find("%[Image:") or line:find("%[File:")) then
        -- Default gx fallback: open URL / file under cursor
        local cfile = vim.fn.expand("<cfile>")
        if cfile and cfile ~= "" then
          if vim.ui and vim.ui.open then
            vim.ui.open(cfile)
          else
            vim.cmd("normal! gx")
          end
        else
          vim.cmd("normal! gx")
        end
        return
      end
      local ok, img_map = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_image_map")
      local src = nil
      if ok and img_map and img_map[lnum] then
        src = unwrap_tab_url(img_map[lnum])
      else
        vim.notify("image src not found, try reopening chat", vim.log.levels.WARN)
        return
      end
      -- SharePoint files (personal docs) need browser, not Bearer token (aud mismatch)
      -- ?web=1 opens in Office for the web (editable, collaborative) instead of downloading
      if src:find("sharepoint%.com") then
        -- match Teams' own link shape: fully single-encoded ASCII (spaces AND
        -- non-ASCII bytes encoded; existing %XX triplets untouched) so nothing
        -- downstream treats raw UTF-8 as unencoded text and re-encodes it
        local web_src = src:gsub(" ", "%%20")
        web_src = web_src:gsub("[\128-\255]", function(c) return string.format("%%%02X", string.byte(c)) end)
        if not web_src:find("[?&]web=") then
          web_src = web_src .. (web_src:find("?", 1, true) and "&web=1" or "?web=1")
        end
        pcall(vim.fn.setreg, "+", web_src)
        vim.notify("opening SharePoint file in browser (URL yanked to + register): " .. web_src, vim.log.levels.INFO)
        local open_cmd = require("ms-teams.config").options.open_cmd
        if open_cmd and type(open_cmd) == "table" and #open_cmd > 0 then
          local cmd = {}
          for _, v in ipairs(open_cmd) do table.insert(cmd, v) end
          table.insert(cmd, web_src)
          vim.fn.jobstart(cmd, { detach = true })
        elseif vim.ui and vim.ui.open then vim.ui.open(web_src) else vim.fn.jobstart({"open", web_src}, {detach=true}) end
        return
      end
      vim.notify("downloading image... src="..src:sub(1,120), vim.log.levels.DEBUG)
      local token = require("ms-teams.auth").get_token("read")
      if not token then vim.notify("no token", vim.log.levels.ERROR); return end
      local tmp = vim.fn.tempname() .. ".png"
      local tmp_hdrs = vim.fn.tempname()
      local out = vim.fn.system({"curl","-sL","--max-time","30","-D",tmp_hdrs,"-H","Authorization: Bearer "..token, src, "-o", tmp, "-w","\n%{http_code}"})
      local sz = vim.fn.getfsize(tmp)
      local hdrs = vim.fn.readfile(tmp_hdrs)
      local code = out:match("(%d%d%d)%s*$") or "000"
      pcall(vim.fn.delete, tmp_hdrs)
      if vim.v.shell_error ~= 0 or sz < 100 or code ~= "200" then
        local err = (out ~= "" and out or "") .. " http:"..code.." hdrs:"..table.concat(hdrs or {}, " "):sub(1,200).." src:"..src:sub(1,120)
        vim.notify("download failed: " .. err, vim.log.levels.ERROR)
        pcall(vim.fn.delete, tmp)
        -- fallback: open in browser
        if vim.ui and vim.ui.open then vim.ui.open(src) else vim.fn.jobstart({"open", src}, {detach=true}) end
        return
      end
      vim.notify("opening with Preview...", vim.log.levels.INFO)
      vim.fn.jobstart({"open", tmp}, {detach=true})
    end, { desc = "Open image or default gx" })
    -- anchor helpers: position survives Last-read divider insert/remove
    -- across re-renders (raw lnum goes stale when divider appears/vanishes)
    local function anchor_at(lnum)
      local okm, id_map = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_id_to_lnum")
      if not (okm and id_map) then return nil, 0 end
      local best_id, best_lnum = nil, -1
      for id, hlnum in pairs(id_map) do
        if type(hlnum) == "number" and hlnum <= lnum and hlnum > best_lnum then
          best_lnum, best_id = hlnum, id
        end
      end
      if not best_id then return nil, 0 end
      return best_id, lnum - best_lnum
    end
    local function rerender_at_anchor(msgs, nextLink, anchor_id, anchor_off, fallback_lnum, fallback_col)
      render_buffer(msgs, nextLink, { is_cached = false, buf = buf, no_open = true, no_cursor = true, force = true })
      if not vim.api.nvim_buf_is_valid(buf) then return end
      local win = vim.fn.bufwinid(buf)
      if win == -1 then return end
      local lc = vim.api.nvim_buf_line_count(buf)
      local nl = nil
      if anchor_id then
        local okm, new_map = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_id_to_lnum")
        if okm and new_map and new_map[anchor_id] then
          nl = math.max(1, math.min(new_map[anchor_id] + (anchor_off or 0), lc))
        end
      end
      nl = nl or (fallback_lnum and math.max(1, math.min(fallback_lnum, lc)) or nil)
      if nl then pcall(vim.api.nvim_win_set_cursor, win, { nl, fallback_col or 0 }) end
    end
    -- Explicit refresh (R / :e) of the open detail: keep the cursor anchored
    -- to the message it was on and merge the fresh page into the messages
    -- already loaded. A plain refetch returns only the first page (50 for
    -- chats, 5 for channels), so replacing the buffer would drop load_older
    -- history, shift the Last-read divider and clamp the cursor to the bottom.
    local function refresh_in_place()
      -- guard against reused buffers (mapping closure outliving the chat):
      -- merging fresh messages into another chat's buffer would mix them.
      local ok_cid, cur_cid = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_chat_id")
      if ok_cid and cur_cid and cur_cid ~= chat_id then
        vim.notify("ms-teams: buffer chat changed, reopen the chat and retry", vim.log.levels.WARN)
        return
      end
      local win = vim.fn.bufwinid(buf)
      local cur_pos = { 1, 0 }
      if win ~= -1 then
        local okc, c = pcall(vim.api.nvim_win_get_cursor, win)
        if okc and c then cur_pos = c end
      end
      local anchor_id, anchor_off = anchor_at(cur_pos[1])
      vim.notify("refreshing messages...", vim.log.levels.INFO)
      do_list_messages(chat_id, function(fresh, err, freshNext)
        if err then vim.notify("refresh failed: " .. err, vim.log.levels.ERROR); return end
        vim.schedule(function()
          if not vim.api.nvim_buf_is_valid(buf) then return end
          local ok_cid2, cid2 = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_chat_id")
          if ok_cid2 and cid2 and cid2 ~= chat_id then return end
          local old = {}
          pcall(function() old = vim.api.nvim_buf_get_var(buf, "ms_teams_raw_msgs") or {} end)
          local merged = select(1, merge_live_messages(old, fresh or {}))
          -- nextLink must continue from the oldest *retained* message: keep
          -- the buffer's own link when it still holds loaded history.
          local old_nl = nil
          pcall(function()
            local v = vim.api.nvim_buf_get_var(buf, "ms_teams_nextLink")
            if type(v) == "string" then old_nl = v end
          end)
          local nl = (old_nl ~= nil and #old > 0) and old_nl or (freshNext or "")
          cache.save(cache_key, { messages = merged, nextLink = nl })
          rerender_at_anchor(merged, nl, anchor_id, anchor_off, cur_pos[1], cur_pos[2])
          vim.notify(string.format("refreshed %d messages", #(fresh or {})), vim.log.levels.INFO)
        end)
      end)
    end
    set_key(buf, "chat_detail", "mark_read", function()
      local cur_pos = vim.api.nvim_win_get_cursor(0)
      -- guard against stale closures (reused buffers): act only if this
      -- buffer still shows the chat this mapping was created for
      do
        local ok_cur, cur_cid = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_chat_id")
        if ok_cur and cur_cid and cur_cid ~= chat_id then
          vim.notify("ms-teams: buffer chat changed, reopen the chat and retry", vim.log.levels.WARN)
          return
        end
      end
      local anchor_id, anchor_off = anchor_at(cur_pos[1])
      vim.ui.input({ prompt = string.format("Mark whole chat '%s' as read? (<CR>or<y>/n): ", format_chat(chat)) }, function(ans)
        if ans and (ans:lower() == "n" or ans:lower() == "no") then vim.notify("cancelled", vim.log.levels.INFO); return end
        if not ans then vim.notify("cancelled", vim.log.levels.INFO); return end
        require("ms-teams.graph").mark_chat_read(chat_id, function(_, err)
          if err then
            vim.notify("mark_chat_read remote failed: " .. tostring(err), vim.log.levels.WARN)
          end
          local function do_local()
            local now_iso = os.date("!%Y-%m-%dT%H:%M:%SZ")
            require("ms-teams.cache").set_last_read(chat_id, now_iso)
            require("ms-teams.cache").clear_review_from(chat_id)
            chat.viewpoint = chat.viewpoint or {}
            if chat.viewpoint == vim.NIL then chat.viewpoint = {} end
            chat.viewpoint.lastMessageReadDateTime = now_iso
            -- Immediately update highlight on existing chats list buffer
            M.update_chat_list_unread_state(chat_id, false)
            pcall(M.reload_notifications_buffers)
            vim.schedule(function()
              if vim.api.nvim_buf_is_valid(buf) then
                local ns = vim.b[buf].ms_teams_ns or vim.api.nvim_create_namespace("ms_teams_msg_unread")
                vim.api.nvim_buf_clear_namespace(buf, ns, 0, -1)
                -- auto re-render detail to remove Last read divider and highlights
                vim.defer_fn(function()
                  if vim.api.nvim_buf_is_valid(buf) then
                    -- re-render from current buffer msgs with new lastRead.
                    -- Do NOT refetch here: list_channel_messages fetches top-5
                    -- while the buffer may hold until_read depth (50+), so a
                    -- refetch drops the anchor and clamps cursor to bottom.
                    local ok_raw, cur_msgs = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_raw_msgs")
                    if not (ok_raw and type(cur_msgs) == "table" and #cur_msgs > 0) then
                      cur_msgs = msgs
                    end
                    local ok_nl, cur_nl = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_nextLink")
                    if not (ok_nl and type(cur_nl) == "string") then cur_nl = nextLink end
                    rerender_at_anchor(cur_msgs, cur_nl, anchor_id, anchor_off, cur_pos[1], cur_pos[2])
                  end
                end, 100)
              end
            end)
          end
          do_local()
        end)
      end)
    end, { desc = "Mark chat read (whole chat)" })
    set_key(buf, "chat_detail", "mark_unread", function()
      local cur_pos = vim.api.nvim_win_get_cursor(0)
      do
        local ok_cur, cur_cid = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_chat_id")
        if ok_cur and cur_cid and cur_cid ~= chat_id then
          vim.notify("ms-teams: buffer chat changed, reopen the chat and retry", vim.log.levels.WARN)
          return
        end
      end
      local lnum = cur_pos[1]
      local anchor_id, anchor_off = anchor_at(lnum)
      local ok_map, id_to_lnum = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_id_to_lnum")
      local target_msg_id = nil
      local is_on_message = false
      if ok_map and id_to_lnum then
        -- only consider lines that are actually part of a message (header, reply, body), not footer ---/Chat:/Hints
        local cur_line = vim.api.nvim_get_current_line()
        -- footer lines start with --- or Chat: or Hints:
        if cur_line:match("^%-%-%-") or cur_line:match("^Chat:") or cur_line:match("^Hints:") or cur_line:match("^# ") then
          is_on_message = false
        else
          local headers = {}
          for mid, hlnum in pairs(id_to_lnum) do table.insert(headers, {mid=mid, lnum=hlnum}) end
          table.sort(headers, function(a,b) return a.lnum < b.lnum end)
          for i, h in ipairs(headers) do
            local next_lnum = headers[i+1] and headers[i+1].lnum or math.huge
            -- for last message, limit to not include footer (which starts after last message's body)
            -- footer starts at "---" line, which we can detect via content, but for now limit to next header or header+20 lines max
            -- simpler: if lnum is beyond last header + 20, consider it footer
            local max_end = h.lnum + 20
            local end_lnum = math.min(next_lnum, max_end)
            if lnum >= h.lnum and lnum < end_lnum then
              is_on_message = true
              target_msg_id = h.mid
              break
            end
          end
        end
      end
      if is_on_message and target_msg_id then
        vim.ui.input({ prompt = string.format("Mark message %s as unread? (<CR>or<y>/n): ", target_msg_id:sub(1,8)) }, function(ans)
          if ans and (ans:lower() == "n" or ans:lower() == "no") then vim.notify("cancelled", vim.log.levels.INFO); return end
          if not ans then vim.notify("cancelled", vim.log.levels.INFO); return end
          local target_created = nil
          local ok_raw_lookup, raw_lookup = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_raw_msgs")
          local lookup_msgs = (ok_raw_lookup and type(raw_lookup) == "table" and #raw_lookup > 0) and raw_lookup or msgs
          for _, m in ipairs(lookup_msgs) do
            if m ~= vim.NIL and nv(m.id) == target_msg_id then
              target_created = nv(m.createdDateTime)
              break
            end
          end
          if not target_created then vim.notify("cannot find message date", vim.log.levels.ERROR); return end
          local sub = vim.fn.system({"python3","-c","import datetime,sys; iso=sys.argv[1]; dt=datetime.datetime.fromisoformat(iso.replace('Z','+00:00')); print((dt - datetime.timedelta(seconds=1)).isoformat().replace('+00:00','Z'))", target_created}):gsub("%s+","")
          local new_last_read = sub ~= "" and sub or target_created
          require("ms-teams.cache").set_last_read(chat_id, new_last_read)
          require("ms-teams.cache").set_review_from(chat_id, new_last_read)
          chat.viewpoint = chat.viewpoint or {}
          if chat.viewpoint == vim.NIL then chat.viewpoint = {} end
          chat.viewpoint.lastMessageReadDateTime = new_last_read
          -- Immediately update highlight on existing chats list buffer
          M.update_chat_list_unread_state(chat_id, true)
          pcall(M.reload_notifications_buffers)
          require("ms-teams.graph").mark_chat_unread(chat_id, new_last_read, function(_, err_graph)
            if err_graph then
              vim.notify("mark_chat_unread remote failed: " .. tostring(err_graph), vim.log.levels.WARN)
            end
            vim.defer_fn(function()
              if vim.api.nvim_buf_is_valid(buf) then
                -- same as mr: re-render local msgs, never a truncated refetch
                local ok_raw, cur_msgs = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_raw_msgs")
                if not (ok_raw and type(cur_msgs) == "table" and #cur_msgs > 0) then
                  cur_msgs = msgs
                end
                local ok_nl, cur_nl = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_nextLink")
                if not (ok_nl and type(cur_nl) == "string") then cur_nl = nextLink end
                rerender_at_anchor(cur_msgs, cur_nl, anchor_id, anchor_off, cur_pos[1], cur_pos[2])
              end
            end, 100)
          end)
        end)
      else
        vim.notify("marking as unread should be performed above a message (on **from** header, reply or body)", vim.log.levels.WARN)
      end
    end, { desc = "Mark unread (on message only)" })
    set_key(buf, "chat_detail", "load_older", do_load_older, { desc = "Teams load 50 older messages" })

    set_key(buf, "chat_detail", "refresh", function()
      refresh_in_place()
    end, { desc = "Teams refresh messages" })
    set_key(buf, "chat_detail", "jump", function()
      -- reactions line opens the reaction detail instead of jumping
      if vim.api.nvim_get_current_line():find("[reactions:", 1, true) then
        M.show_reactions(buf, chat, "replace")
        return
      end
      local lnum = vim.api.nvim_win_get_cursor(0)[1]
      local reply_map = vim.api.nvim_buf_get_var(buf, "ms_teams_reply_map")
      local id_map = vim.api.nvim_buf_get_var(buf, "ms_teams_id_to_lnum")
      local target_id = reply_map[lnum]
      if target_id and id_map[target_id] then
        vim.cmd("normal! m'")
        vim.cmd("normal! " .. id_map[target_id] .. "G")
        vim.notify("jumped to original: " .. target_id:sub(1,8) .. " (<C-o> to return)", vim.log.levels.INFO)
      elseif vim.api.nvim_get_current_line():match("^_↳ reply to:") then
        vim.notify("original message not in buffer (beyond 50 loaded - press R to load more)", vim.log.levels.WARN)
      end
    end, { desc = "Jump to replied message / reactions" })
    -- reactions split keys; elsewhere fall through to the configured key
    local function reactions_line()
      return vim.api.nvim_get_current_line():find("[reactions:", 1, true) ~= nil
    end
    local rs_key = km("chat_detail", "reactions_split")
    if rs_key then
      set_key(buf, "chat_detail", "reactions_split", function()
        if reactions_line() then
          M.show_reactions(buf, chat, "split")
        else
          vim.api.nvim_feedkeys(vim.api.nvim_replace_termcodes(rs_key, true, false, true), "n", false)
        end
      end, { desc = "Reactions in horizontal split" })
    end
    local rv_key = km("chat_detail", "reactions_vsplit")
    if rv_key then
      set_key(buf, "chat_detail", "reactions_vsplit", function()
        if reactions_line() then
          M.show_reactions(buf, chat, "vsplit")
        else
          vim.api.nvim_feedkeys(vim.api.nvim_replace_termcodes(rv_key, true, false, true), "n", false)
        end
      end, { desc = "Reactions in vertical split" })
    end
    -- Live refresh for open 1:1 chats. Graph has no push for chat messages
    -- (change notifications need a public HTTPS endpoint), so poll the visible
    -- buffer every >=10s and merge new/updated messages. Groups/channels are
    -- not polled, and 429 pauses for 60s without retrying. A per-chat lock
    -- follows the editor in use: opening/focusing a chat steals the lock from
    -- older instances, which are told who took over.
    local live = require("ms-teams.config").options.refresh_one_to_one_chats_opts or {}
    if live.enabled ~= false and nv(chat.chatType) == "oneOnOne" and chat_id ~= "48:notes" then
      local interval = math.max(10000, tonumber(live.interval_ms) or 10000)
      local top = math.max(1, math.min(tonumber(live.top) or 20, 50))
      local use_lock = live.lock ~= false
      local live_lock = use_lock and require("ms-teams.live_lock") or nil
      local token = chat_id .. "|" .. tostring(buf)
      local ok_tok, cur_tok = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_live_token")
      if not (ok_tok and cur_tok == token) then
        pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_live_token", token)
        pcall(vim.api.nvim_buf_set_var, buf, "ms_teams_live_interval", interval)
        -- opening the chat makes this instance the owner (steals from older ones)
        local function announce_steal(prev)
          if not live_lock or not prev then return end
          if tonumber(prev.pid) == vim.fn.getpid() then return end
          vim.notify(string.format(
            "ms-teams: live refresh for %s: took over lock from %s",
            format_chat(chat), live_lock.describe(prev)), vim.log.levels.INFO)
        end
        if live_lock then
          local ok, _, prev = live_lock.steal(chat_id)
          if ok then announce_steal(prev) end
        end
        local throttle_until = 0
        local lost_notified = false
        local function alive()
          if not vim.api.nvim_buf_is_valid(buf) then return false end
          local ok, t = pcall(vim.api.nvim_buf_get_var, buf, "ms_teams_live_token")
          return ok and t == token
        end
        local function tick()
          if not alive() then
            if live_lock then live_lock.release(chat_id) end
            return
          end
          vim.defer_fn(tick, interval)
          if live.only_visible ~= false and vim.fn.bufwinid(buf) == -1 then
            -- hidden: let another instance take over
            if live_lock then live_lock.release(chat_id) end
            lost_notified = false
            return
          end
          if os.time() < throttle_until then return end
          if live_lock then
            local ok, owner = live_lock.renew(chat_id, interval)
            if not ok then
              if not lost_notified then
                lost_notified = true
                vim.notify(string.format(
                  "ms-teams: live refresh lock for %s was taken over by %s; polling paused here",
                  format_chat(chat), live_lock.describe(owner)), vim.log.levels.WARN)
              end
              return
            end
            lost_notified = false
          end
          graph.list_messages_top(chat_id, top, function(fresh, err)
            if not alive() then return end
            vim.schedule(function()
              if not alive() then return end
              if err then
                local e = tostring(err)
                if e:find("TooManyRequests") or e:find("429") then
                  throttle_until = os.time() + 60
                end
                return
              end
              if type(fresh) ~= "table" or #fresh == 0 then return end
              local cur = {}
              pcall(function() cur = vim.api.nvim_buf_get_var(buf, "ms_teams_raw_msgs") or {} end)
              local merged, changed = merge_live_messages(cur, fresh)
              if not changed then return end
              local nl = ""
              pcall(function() nl = vim.api.nvim_buf_get_var(buf, "ms_teams_nextLink") or "" end)
              cache.save(cache_key, { messages = merged, nextLink = nl })
              local win = vim.fn.bufwinid(buf)
              local follow_bottom = false
              if win ~= -1 then
                local cur = vim.api.nvim_win_get_cursor(win)[1]
                follow_bottom = cur >= vim.api.nvim_buf_line_count(buf) - 1
              end
              render_buffer(merged, nl, {
                buf = buf, no_cursor = true, keep_cursor = true,
                no_open = true, is_cached = false, force = true,
              })
              if follow_bottom and win ~= -1 and vim.api.nvim_win_is_valid(win) then
                pcall(vim.api.nvim_win_set_cursor, win,
                  { vim.api.nvim_buf_line_count(buf), 0 })
              end
            end)
          end)
        end
        vim.defer_fn(tick, interval)
        if live_lock then
          -- focusing the chat is an explicit "I'm here": take the poll over
          vim.api.nvim_create_autocmd({ "BufEnter", "BufWinEnter" }, {
            buffer = buf,
            callback = function()
              if alive() and (live.only_visible == false or vim.fn.bufwinid(buf) ~= -1) then
                local ok, _, prev = live_lock.steal(chat_id)
                if ok then announce_steal(prev) end
                lost_notified = false
              end
            end,
          })
        end
        vim.api.nvim_create_autocmd("BufWipeout", {
          buffer = buf,
          once = true,
          callback = function()
            if live_lock then live_lock.release(chat_id) end
          end,
        })
      end
    end
    -- :e refreshes in place instead of wiping the nofile buffer
    local e_grp = vim.api.nvim_create_augroup("MsTeamsChatDetail" .. buf, { clear = true })
    vim.api.nvim_create_autocmd("BufReadCmd", { group = e_grp, buffer = buf, callback = function()
      if not vim.api.nvim_buf_is_valid(buf) then return end
      -- :e detaches treesitter synchronously before BufReadCmd fires; restore after re-render
      refresh_in_place()
      vim.defer_fn(function()
        if vim.api.nvim_buf_is_valid(buf) then pcall(vim.treesitter.start, buf) end
      end, 50)
    end })
  end

  -- try cache first (Teams-like instant open)
  local cached = cache.load(cache_key, CACHE_TTL)
  if cached and cached.messages and #cached.messages > 0 then
    render_buffer(cached.messages, cached.nextLink, {is_cached=true, open=open})
    -- stale-while-revalidate: background refresh without blocking UI
    vim.defer_fn(function()
      local last_read_iso = get_last_read_iso(chat)
      do_list_until_read(chat_id, last_read_iso, function(fresh, err, freshNext)
        if err or not fresh then return end
        local same = #fresh == #cached.messages and freshNext == cached.nextLink
        if same then
          for i=1, math.min(#fresh,3) do
            if fresh[i].id ~= cached.messages[i].id then same=false; break end
          end
        end
        if not same then
          cache.save(cache_key, {messages=fresh, nextLink=freshNext or ""})
          vim.schedule(function()
            local bufname = "ms-teams://chat/" .. safe_id_cache
            for _, b in ipairs(vim.api.nvim_list_bufs()) do
              if vim.api.nvim_buf_is_valid(b) and vim.api.nvim_buf_get_name(b):find(bufname,1,true) then
                vim.notify("Teams: chat updated ("..#fresh.." msgs) — press R to refresh", vim.log.levels.INFO)
                break
              end
            end
          end)
        end
      end)
    end, 150)
    return
  end

  -- cache miss: show loading then fetch
  local loading_buf = vim.api.nvim_create_buf(true, false)
  vim.bo[loading_buf].filetype = "ms-teams"
  local chat_name2 = format_chat(chat) or (nv(chat.topic) or nv(chat.chatType) or chat_id)
  local safe_name2 = to_ascii(chat_name2):gsub("[^%w%-_ %.]", "_"):gsub("%s+", "-"):sub(1, 40)
  set_listed_scratch(loading_buf, "ms-teams://chat/" .. safe_name2 .. "__" .. safe_id_cache)
  vim.api.nvim_buf_set_lines(loading_buf, 0, -1, false, {"# " .. (nv(chat.topic) or nv(chat.chatType) or chat_id), "", "Loading messages...", ""})
  if open == "current" then vim.api.nvim_win_set_buf(0, loading_buf)
  elseif open == "vsplit" then vim.cmd("vsplit"); vim.api.nvim_win_set_buf(0, loading_buf)
  else vim.cmd("split"); vim.api.nvim_win_set_buf(0, loading_buf) end
  local last_read_iso = get_last_read_iso(chat)
  do_list_until_read(chat_id, last_read_iso, function(msgs, err, nextLink)
    if err then
      vim.schedule(function()
        if vim.api.nvim_buf_is_valid(loading_buf) then
          vim.api.nvim_buf_set_lines(loading_buf, 0, -1, false, {"# Error", "", err, ""})
        end
      end)
      return
    end
    vim.schedule(function()
      -- render into the loading window WITHOUT reopening: the open block
      -- (split/vsplit) already ran for loading, and running it again
      -- opens a second window on the same chat. If loading is gone,
      -- fall back to a fresh open.
      local already_open = vim.api.nvim_buf_is_valid(loading_buf) and vim.fn.bufwinid(loading_buf) ~= -1
      render_buffer(msgs, nextLink, already_open
        and { is_cached = false, buf = loading_buf, no_open = true }
        or { is_cached = false, open = open })
      -- delete loading only if hidden: wiping a displayed buffer closes
      -- its window (proven). When reused above it IS the detail now.
      if vim.api.nvim_buf_is_valid(loading_buf) and vim.fn.bufwinid(loading_buf) == -1 then
        pcall(vim.api.nvim_buf_delete, loading_buf, {force=true})
      end
      cache.save(cache_key, {messages=msgs, nextLink=nextLink or ""})
    end)
  end)
end


-- <CR>/<C-s>/<C-v> on a [reactions:] line: original message + per-emoji who
-- reacted. open_mode: "replace" (default) | "split" | "vsplit"
function M.show_reactions(detail_buf, chat, open_mode)
  local m = message_at_cursor(detail_buf)
  if not m then
    vim.notify("no message under cursor", vim.log.levels.INFO)
    return
  end
  -- seed identity from members: reactants we never saw must resolve by name
  if chat then get_chat_members(chat) end
  local rbuf = vim.api.nvim_create_buf(true, false)
  vim.bo[rbuf].filetype = "ms-teams"
  set_listed_scratch(rbuf, "ms-teams://reactions/" .. ((nv(m.id) or "x"):sub(1, 12)))
  local from = sender_display_name(nv(m.from)) or "System"
  local dt = format_date(nv(m.createdDateTime) or "")
  local title = "# Reactions — **" .. from .. "** (" .. dt .. ")"
  local function build()
    local order, groups, labels = group_reactions(m)
    local out = { title, "" }
    -- full original message as rendered in the chat detail: skip its header
    -- line (title already has author+date) and the compact reactions block
    local body = {}
    local ok_b, res = pcall(build_message_lines, m, chat or {})
    if ok_b and type(res) == "table" and type(res.lines) == "table" then
      for i = 2, #res.lines do
        local l = res.lines[i]
        if not l:find("[reactions:", 1, true) then table.insert(body, l) end
      end
      while #body > 0 and body[1] == "" do table.remove(body, 1) end
      while #body > 0 and body[#body] == "" do table.remove(body) end
    end
    if #body > 0 then
      for _, l in ipairs(body) do table.insert(out, l) end
      table.insert(out, "")
    end
    local missing = {}
    if #order == 0 then
      table.insert(out, "_no reactions_")
      table.insert(out, "")
    end
    for _, rt in ipairs(order) do
      local g = groups[rt]
      -- keycap groups carry the Graph displayName ("Keycap one") so the
      -- vote stays readable even where the glyph itself cannot render
      local lbl = labels and labels[rt]
      table.insert(out, "## " .. rt .. " ×" .. #g .. (lbl and " — " .. lbl or ""))
      for _, u in ipairs(g) do
        if u.name then
          table.insert(out, "- " .. u.name)
        else
          table.insert(out, "- ? (" .. ((u.uid or "?"):sub(1, 8)) .. ")")
          if u.uid then table.insert(missing, u.uid) end
        end
      end
      table.insert(out, "")
    end
    return out, missing
  end
  local function fill_missing(missing)
    if #missing == 0 then return end
    resolve_names_async(missing, function()
      vim.schedule(function()
        if not vim.api.nvim_buf_is_valid(rbuf) then return end
        vim.api.nvim_buf_set_lines(rbuf, 0, -1, false, (build()))
      end)
    end)
  end
  local out, missing = build()
  local prev_buf = vim.api.nvim_get_current_buf()
  if open_mode == "split" then
    vim.cmd("split")
  elseif open_mode == "vsplit" then
    vim.cmd("vsplit")
  end
  -- default: replace the current buffer in the current window
  vim.api.nvim_win_set_buf(0, rbuf)
  vim.api.nvim_buf_set_lines(rbuf, 0, -1, false, out)
  local function close_reactions()
    if not vim.api.nvim_buf_is_valid(rbuf) then return end
    local win = vim.fn.bufwinid(rbuf)
    local cur = vim.api.nvim_get_current_win()
    vim.api.nvim_buf_delete(rbuf, { force = true })
    if win == -1 or not vim.api.nvim_win_is_valid(win) then return end
    if open_mode == "replace" or open_mode == nil then
      if vim.api.nvim_buf_is_valid(prev_buf) then
        pcall(vim.api.nvim_win_set_buf, win, prev_buf)
      end
    else
      pcall(vim.api.nvim_set_current_win, win)
      pcall(vim.cmd, "close")
      if vim.api.nvim_win_is_valid(cur) then pcall(vim.api.nvim_set_current_win, cur) end
    end
  end
  vim.keymap.set("n", "q", close_reactions, { buffer = rbuf })
  vim.keymap.set("n", "gr", close_reactions, { buffer = rbuf, desc = "Close reactions" })
  -- :e re-renders instead of wiping the nofile buffer
  local e_grp = vim.api.nvim_create_augroup("MsTeamsReactions" .. rbuf, { clear = true })
  vim.api.nvim_create_autocmd("BufReadCmd", { group = e_grp, buffer = rbuf, callback = function()
    if not vim.api.nvim_buf_is_valid(rbuf) then return end
    local refreshed, miss = build()
    vim.api.nvim_buf_set_lines(rbuf, 0, -1, false, refreshed)
    fill_missing(miss)
  end })
  fill_missing(missing)
end

function M.show_participants(chat)
  local buf = vim.api.nvim_create_buf(true, false)
  vim.bo[buf].filetype = "ms-teams"
  set_listed_scratch(buf, "ms-teams://chat/" .. (nv(chat.id) or "unknown"):gsub("[^%w%-_:.]", "_"):sub(1, 50) .. "/participants")
  local title = "# Participants: " .. (nv(chat.topic) or nv(chat.chatType) or nv(chat.id) or "chat")
  local line_user = {}
  local function render_members(members)
    local lines = { title, "" }
    line_user = {}
    if members and type(members) == "table" and #members > 0 then
      for _, m in ipairs(members) do
        if m == vim.NIL then goto cont end
        local name = nv(m.displayName) or "unknown"
        local email = nv(m.email) or ""
        local userId = nv(m.userId) or ""
        table.insert(lines, string.format("- %s%s%s", name, email ~= "" and " <" .. email .. ">" or "", userId ~= "" and " (" .. userId:sub(1, 8) .. ")" or ""))
        if userId ~= "" then line_user[#lines] = { id = userId, name = name, email = email } end
        ::cont::
      end
    else
      table.insert(lines, "_no participants_")
    end
    if vim.api.nvim_buf_is_valid(buf) then
      vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
    end
  end
  local members = nv(chat.members)
  if members and type(members) == "table" and #members > 0 then
    render_members(members)
  else
    -- fetch members on demand (group chats don't carry them in list_chats)
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, { title, "", "_Loading members..._" })
    local cid = nv(chat.id)
    local g = require("ms-teams.graph")
    local function on_members(full, err)
      vim.schedule(function()
        if not vim.api.nvim_buf_is_valid(buf) then return end
        if err or not full then
          vim.api.nvim_buf_set_lines(buf, 0, -1, false, { title, "", "_failed to load members: " .. tostring(err):sub(1, 120) .. "_" })
          return
        end
        local fm = nv(full.members)
        if fm and type(fm) == "table" and #fm > 0 then
          chat.members = fm -- enrich for next time
          render_members(fm)
        else
          -- fallback: /members endpoint shape {value=[...]} or bare list
          local alt = nv(full.value)
          if alt and type(alt) == "table" and #alt > 0 then
            chat.members = alt
            render_members(alt)
          else
            render_members(nil)
          end
        end
      end)
    end
    if nv(chat.chatType) == "channel" and nv(chat.teamId) then
      g.get_channel_members(nv(chat.teamId), cid, on_members)
    else
      g.get_chat(cid, on_members)
    end
  end
  vim.cmd("vsplit")
  vim.api.nvim_win_set_buf(0, buf)
  vim.keymap.set("n", "q", function() vim.api.nvim_buf_delete(buf, { force = true }) end, { buffer = buf })
  vim.keymap.set("n", "<CR>", function()
    local lnum = vim.api.nvim_win_get_cursor(0)[1]
    local user = line_user[lnum]
    if not user then
      vim.notify("user detail is only available for users, not groups", vim.log.levels.WARN)
      return
    end
    M.show_user_detail(user.id, "current", user)
  end, { buffer = buf, desc = "User detail" })
end

function M.reply(chat)
  local chat_id = chat and nv(chat.id) or nil
  if not chat_id then
    local ok, v = pcall(vim.api.nvim_buf_get_var, 0, "ms_teams_chat_id")
    if ok then chat_id = nv(v) or v end
  end
  if not chat_id then
    vim.notify("no chat selected", vim.log.levels.ERROR)
    return
  end
  vim.ui.input({ prompt = "Reply to " .. chat_id:sub(1, 8) .. ": " }, function(text)
    if not text or text == "" then return end
    graph.send_message(chat_id, text, function(res, err)
      if err then
        vim.notify("send failed: " .. err, vim.log.levels.ERROR)
        return
      end
      vim.notify("sent", vim.log.levels.INFO)
      local cache_mod = require("ms-teams.cache")
      local safe = chat_id:gsub("[^%w%-_:.]", "_"):sub(1, 60)
      -- invalidate messages cache so next open shows fresh (Teams optimistic update)
      pcall(vim.fn.delete, vim.fn.stdpath("cache") .. "/ms-teams/messages_" .. safe .. ".json")

      -- Refresh in place when the detail is open: show_messages would hit a
      -- cache miss, create a new buffer and jump to the end. Reusing the
      -- existing render keeps cursor/scroll where the user left them.
      local target_buf, target_chat
      for _, b in ipairs(vim.api.nvim_list_bufs()) do
        if vim.api.nvim_buf_is_valid(b) and vim.fn.bufwinid(b) ~= -1 then
          local okid, id = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat_id")
          if okid and id == chat_id then
            target_buf = b
            local okc, cc = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat")
            if okc then target_chat = cc end
            break
          end
        end
      end
      if target_buf then
        local win = vim.fn.bufwinid(target_buf)
        local view = win ~= -1 and vim.api.nvim_win_call(win, function() return vim.fn.winsaveview() end) or nil
        local tc = target_chat or chat or {}
        local function fetch(cb)
          if nv(tc.chatType) == "channel" and nv(tc.teamId) then
            graph.list_channel_messages(nv(tc.teamId), chat_id, cb)
          else
            graph.list_messages(chat_id, cb)
          end
        end
        fetch(function(fresh, ferr, fnext)
          if ferr or not fresh then return end
          vim.schedule(function()
            if not vim.api.nvim_buf_is_valid(target_buf) then return end
            cache_mod.save("messages_" .. safe, { messages = fresh, nextLink = fnext or "" })
            local okr, render = pcall(vim.api.nvim_buf_get_var, target_buf, "ms_teams_detail_render")
            if okr and type(render) == "function" then
              render(fresh, fnext, { no_cursor = true, keep_cursor = true, force = true })
            end
            local w = vim.fn.bufwinid(target_buf)
            if view and w ~= -1 then
              pcall(vim.api.nvim_win_call, w, function() vim.fn.winrestview(view) end)
            end
          end)
        end)
        return
      end

      -- no open detail buffer: fall back to the normal open path
      if chat then
        M.show_messages(chat, "current")
      else
        for _, b in ipairs(vim.api.nvim_list_bufs()) do
          if vim.api.nvim_buf_is_valid(b) then
            local ok2, bid = pcall(vim.api.nvim_buf_get_var, b, "ms_teams_chat_id")
            if ok2 and bid == chat_id then
              local c2
              pcall(function() c2 = vim.api.nvim_buf_get_var(b, "ms_teams_chat") end)
              if c2 then M.show_messages(c2, "current") end
              break
            end
          end
        end
      end
    end)
  end)
end

function M.new_chat()
  local ok_pickers, pickers = pcall(require, "telescope.pickers")
  local ok_finders, finders = pcall(require, "telescope.finders")
  local ok_conf, conf = pcall(require, "telescope.config")
  local ok_actions, actions = pcall(require, "telescope.actions")
  local ok_action_state, action_state = pcall(require, "telescope.actions.state")

  if not (ok_pickers and ok_finders and ok_conf and ok_actions and ok_action_state) then
    vim.notify("telescope.nvim is required for MSTeamsNewChat", vim.log.levels.ERROR)
    return
  end

  -- live server-side search (official Teams does typeahead via /users $filter/$search)
  local debounce = nil
  local cached_items = {}
  local function to_items(users)
    local items = {}
    for _, u in ipairs(users or {}) do
      if u ~= vim.NIL and nv(u.id) then
        local name = nv(u.displayName) or "Unknown"
        local mail = nv(u.mail) or nv(u.userPrincipalName) or ""
        table.insert(items, { id = nv(u.id), name = name, mail = mail, display = string.format("%-30s | %s", name, mail) })
      end
    end
    return items
  end
  local finder = finders.new_table({ results = {}, entry_maker = function(entry) return { value = entry, display = entry.display, ordinal = entry.name .. " " .. entry.mail } end })
  local picker = pickers.new({}, {
      prompt_title = "Teams New Chat (type to search the server)",
      finder = finder,
      sorter = conf.values.generic_sorter({}),
      attach_mappings = function(prompt_bufnr, map)
        actions.select_default:replace(function()
          actions.close(prompt_bufnr)
          local selection = action_state.get_selected_entry()
          if not selection or not selection.value then return end
          local target_user = selection.value
          vim.notify("Creating / opening chat with " .. target_user.name .. "...", vim.log.levels.INFO)
          graph.create_chat(target_user.id, function(chat, err2)
            if err2 or not chat then
              vim.notify("Failed to create chat: " .. tostring(err2), vim.log.levels.ERROR)
              return
            end
            vim.notify("Chat opened with " .. target_user.name, vim.log.levels.INFO)
            M.show_messages(chat, "split")
          end)
        end)
        -- live server-side search as you type (like Teams typeahead)
        local function refresh_picker(query)
          graph.list_users(query ~= "" and query or nil, function(users, err)
            if err then return end
            local items = to_items(users)
            cached_items = items
            local picker = action_state.get_current_picker(prompt_bufnr)
            if picker then
              picker:refresh(finders.new_table({
                results = items,
                entry_maker = function(entry) return { value = entry, display = entry.display, ordinal = entry.name .. " " .. entry.mail } end,
              }), { reset_prompt = false })
            end
          end)
        end
        vim.api.nvim_create_autocmd({ "TextChangedI", "TextChanged" }, {
          buffer = prompt_bufnr,
          callback = vim.schedule_wrap(function()
            local line = action_state.get_current_line()
            if debounce then debounce:stop(); debounce:close() end
            debounce = vim.uv.new_timer()
            debounce:start(300, 0, vim.schedule_wrap(function()
              refresh_picker(line)
              if debounce then debounce:stop(); debounce:close(); debounce=nil end
            end))
          end),
        })
        -- initial load top 50
        refresh_picker(nil)
        return true
      end,
    }):find()
end

-- quickfix <-> chats bridge (module level so it works from any qf window,
-- including reopened ones, not just the buffer set up at send time)
local function qf_chat_from_id(id)
  if not id or id == "" then return nil end
  if M._qf_chats_by_id then
    local c = M._qf_chats_by_id[id]
    if c and c ~= vim.NIL then return c end
  end
  if M._qf_chats then
    for _, c in ipairs(M._qf_chats) do
      if c ~= vim.NIL and nv(c.id) == id then return c end
    end
  end
  return nil
end

setup_teams_qf = function(qf_bufnr)
  -- Jump message/file entries in the buffer they already point to. In
  -- particular, chat search results carry bufnr/lnum/col, so this must reuse
  -- the open chat buffer instead of calling show_messages (which would create
  -- or switch to another chat buffer).
  local function open_entry_buffer(idx, entry)
    local b = entry.bufnr
    if not b or b <= 0 or not vim.api.nvim_buf_is_valid(b) then return false end
    if vim.bo[b].buftype == "quickfix" then return false end

    local target = nil
    for _, w in ipairs(vim.api.nvim_list_wins()) do
      local ok_cfg, cfg = pcall(vim.api.nvim_win_get_config, w)
      if ok_cfg and cfg and cfg.relative ~= "" then goto next_win end
      if vim.api.nvim_win_get_buf(w) == b then target = w; break end
      ::next_win::
    end
    if not target then
      for _, w in ipairs(vim.api.nvim_list_wins()) do
        local ok_cfg, cfg = pcall(vim.api.nvim_win_get_config, w)
        if ok_cfg and cfg and cfg.relative ~= "" then goto next_plain end
        if vim.bo[vim.api.nvim_win_get_buf(w)].buftype ~= "quickfix" then target = w; break end
        ::next_plain::
      end
    end
    if not target then
      vim.cmd("split")
      target = vim.api.nvim_get_current_win()
    elseif target ~= vim.api.nvim_get_current_win() then
      vim.api.nvim_set_current_win(target)
    end
    vim.api.nvim_win_set_buf(target, b)

    local line_count = vim.api.nvim_buf_line_count(b)
    local lnum = math.min(math.max(tonumber(entry.lnum) or 1, 1), line_count)
    local line = vim.api.nvim_buf_get_lines(b, lnum - 1, lnum, false)[1] or ""
    local col = math.max(0, math.min((tonumber(entry.col) or 1) - 1, #line))
    pcall(vim.api.nvim_win_set_cursor, target, { lnum, col })
    pcall(vim.api.nvim_win_call, target, function() vim.cmd("normal! zz") end)
    pcall(vim.fn.setqflist, {}, "a", { idx = idx })
    return true
  end

  local function show_chat(chat)
    local cur = vim.api.nvim_get_current_win()
    local target = nil
    for _, w in ipairs(vim.api.nvim_list_wins()) do
      -- skip floating windows (e.g. notification popups): opening
      -- the chat inside one "works" until the float dismisses and
      -- the chat vanishes with it
      local ok_cfg, cfg = pcall(vim.api.nvim_win_get_config, w)
      if ok_cfg and cfg and cfg.relative ~= "" then goto next_win end
      local b = vim.api.nvim_win_get_buf(w)
      if vim.bo[b].buftype ~= "quickfix" then target = w; break end
      ::next_win::
    end
    if target and target ~= cur then
      vim.api.nvim_set_current_win(target)
    elseif not target then
      -- only quickfix visible: split first so the qf window survives
      vim.cmd("split")
    end
    M.show_messages(chat, "current")
  end

  vim.keymap.set("n", "<CR>", function()
    -- resolve by entry id, never by line number: foreign entries,
    -- filters or re-sends shift lines and M._qf_chats[idx] opens
    -- the wrong chat (or nothing)
    local idx = vim.fn.line(".")
    local ok_list, list = pcall(vim.fn.getqflist)
    local entry = (ok_list and list) and list[idx] or nil
    if not entry then return end
    local ud = entry.user_data
    -- user_data travels as plain string: "ms-teams-chat:<id>" or
    -- "ms-teams-msg:<id>" (message search results)
    local eid = (type(ud) == "string" and ud:match("^ms%-teams%-chat:(.+)$")) or nil
    local msg_id = (type(ud) == "string" and ud:match("^ms%-teams%-msg:(.+)$")) or nil
    local b = entry.bufnr
    local bname = (b and b > 0 and vim.api.nvim_buf_is_valid(b)) and vim.api.nvim_buf_get_name(b) or ""
    local is_chat_entry = eid ~= nil or bname:match("^ms%-teams%-chat://") ~= nil

    -- 1) message search result with a live buffer: jump in that exact buffer
    if not is_chat_entry and not msg_id and b and b > 0 then
      if open_entry_buffer(idx, entry) then return end
    end
    if msg_id then
      if b and b > 0 and open_entry_buffer(idx, entry) then return end
      -- the qf bufnr may have been wiped; find the still-open chat buffer by
      -- id and jump there instead of opening a second one
      local chat = M._qf_msg_chats_by_id and M._qf_msg_chats_by_id[msg_id]
      if chat and chat ~= vim.NIL then
        local existing = resolve_detail_buf(chat, nil, nil)
        if existing then
          local e = vim.deepcopy(entry)
          e.bufnr = existing
          if open_entry_buffer(idx, e) then return end
        end
        show_chat(chat)
        return
      end
    end

    -- 2) chat-list entry (user_data or legacy placeholder)
    local chat = nil
    if eid then chat = qf_chat_from_id(eid) end
    if (not chat or chat == vim.NIL) and M._qf_chats then
      chat = M._qf_chats[idx] -- legacy fallback, pre-id-tag lists
    end
    if chat and chat ~= vim.NIL and nv(chat.id) then
      show_chat(chat)
      return
    end

    -- 3) ordinary entry with a buffer, or a native qf jump
    if b and b > 0 then
      if open_entry_buffer(idx, entry) then return end
    elseif entry.filename and entry.filename ~= ""
        and not tostring(entry.filename):find("^ms%-teams%-chat://") then
      pcall(vim.cmd, "cc " .. idx)
      return
    end
    vim.notify("no Teams chat on this line", vim.log.levels.WARN)
  end, { buffer = qf_bufnr, desc = "Open Teams chat" })
  -- no auto-open on CursorMoved: chats open explicitly with <CR>;
  -- the quickfix window stays open while triaging
end

-- route ms-teams-chat:// placeholders to the real detail EVERY time one
-- is displayed (BufReadCmd only fires on first load; revisits would show
-- the stale empty placeholder)
local function route_qf_placeholder(buf)
  if not vim.api.nvim_buf_is_valid(buf) then return false end
  local id = vim.api.nvim_buf_get_name(buf):match("^ms%-teams%-chat://(.+)$")
  if not id or id == "" then return false end
  local chat = qf_chat_from_id(id)
  if not chat then
    vim.schedule(function()
      vim.notify("ms-teams: unknown chat " .. id, vim.log.levels.ERROR)
    end)
    return true
  end
  vim.schedule(function()
    if not vim.api.nvim_buf_is_valid(buf) then return end
    local win = vim.fn.bufwinid(buf)
    if win ~= -1 then vim.api.nvim_set_current_win(win) end
    M.show_messages(chat, "current")
    if vim.api.nvim_buf_is_valid(buf) then
      vim.bo[buf].buflisted = false
      vim.bo[buf].bufhidden = "hide"
    end
  end)
  return true
end

local qf_bridge_done = false
ensure_qf_bridge = function()
  if qf_bridge_done then return end
  qf_bridge_done = true
  local grp = vim.api.nvim_create_augroup("MsTeamsQfBridge", { clear = true })
  vim.api.nvim_create_autocmd("BufEnter", {
    group = grp,
    pattern = "ms-teams-chat://*",
    callback = function(ev) route_qf_placeholder(ev.buf) end,
  })
  -- backstop: any quickfix window holding our entries gets the opener
  -- mapping, even if shown long after the send (reopen, :colder, ...)
  vim.api.nvim_create_autocmd("FileType", {
    group = grp,
    pattern = "qf",
    callback = function(ev)
      for _, e in ipairs(vim.fn.getqflist()) do
        local ud = e.user_data
        if type(ud) == "string" and (ud:match("^ms%-teams%-chat") or ud:match("^ms%-teams%-msg")) then
          setup_teams_qf(ev.buf)
          break
        end
      end
    end,
  })
end

function M.find_chats(opts)
  opts = opts or {}
  local ok_pickers, pickers = pcall(require, "telescope.pickers")
  local ok_finders, finders = pcall(require, "telescope.finders")
  local ok_conf, conf = pcall(require, "telescope.config")
  local ok_actions, actions = pcall(require, "telescope.actions")
  local ok_action_state, action_state = pcall(require, "telescope.actions.state")

  if not (ok_pickers and ok_finders and ok_conf and ok_actions and ok_action_state) then
    vim.notify("telescope.nvim is required for MSTeamsFind", vim.log.levels.ERROR)
    return
  end

  local cache = require("ms-teams.cache")
  local cached = cache.load("chats", 300)

  local function open_picker(chats)
    if not chats or #chats == 0 then
      vim.notify("No chats found", vim.log.levels.WARN)
      return
    end

    local hidden_path = require("ms-teams.config").options.data_dir .. "/hidden.json"
    local hidden_set = {}
    if vim.fn.filereadable(hidden_path) == 1 then
      local ok, j = pcall(vim.json.decode, table.concat(vim.fn.readfile(hidden_path), "\n"))
      if ok and j then
        for _, id in ipairs(j) do hidden_set[id] = true end
      end
    end

    local valid_chats = {}
    for _, c in ipairs(chats) do
      if c ~= vim.NIL and nv(c.id) and not hidden_set[nv(c.id)] then
        table.insert(valid_chats, c)
      end
    end

    -- oneOnOne display names: attach disk cache first (fetch-once), so
    -- repeat opens usually need zero network before paint
    do
      local cache_mod = require("ms-teams.cache")
      for _, c in ipairs(valid_chats) do
        if c ~= vim.NIL and nv(c.chatType) == "oneOnOne" and format_chat(c):match("^oneOnOne") then
          local mem = cache_mod.get_cached_members(nv(c.id))
          if mem then c.members = mem end
        end
      end
    end

    table.sort(valid_chats, function(a, b)
      local au, bu = has_unread(a), has_unread(b)
      if au ~= bu then return au and not bu end
      if nv(a.id) == "48:notes" then return true end
      if nv(b.id) == "48:notes" then return false end
      local ap = nv(a.lastMessagePreview) and nv(nv(a.lastMessagePreview).createdDateTime)
      local bp = nv(b.lastMessagePreview) and nv(nv(b.lastMessagePreview).createdDateTime)
      local al = ap or nv(a.lastUpdatedDateTime) or ""
      local bl = bp or nv(b.lastUpdatedDateTime) or ""
      return al > bl
    end)

    local top_n = require("ms-teams.config").options.chat_search_top or 500
    local top50 = {}
    for i = 1, math.min(top_n, #valid_chats) do
      table.insert(top50, valid_chats[i])
    end

    -- names still missing after disk cache: fetched once in background
    -- after paint; picker stays locked until rows show real names
    local need_names = {}
    for _, c in ipairs(top50) do
      if nv(c.chatType) == "oneOnOne" and format_chat(c):match("^oneOnOne") then table.insert(need_names, c) end
    end
    local names_ready = #need_names == 0

    local show_all = true -- default: show all chats, <C-g> toggles to unread only

    local picker_name_counts = unique_chat_names(top50)
    local function make_items(include_read)
      local items = {}
      for _, c in ipairs(top50) do
        local unread = has_unread(c)
         if include_read or unread then
           local base = chat_label(c, picker_name_counts)
           local type_icon = get_chat_type_icon(c)
           local icon_prefix = type_icon ~= "" and (type_icon .. "  ") or ""
           local display_name = icon_prefix .. base
          local prefix = unread and "● " or "  "
          table.insert(items, {
            chat = c,
            name = base,
            display_name = display_name,
            unread = unread,
            display = prefix .. display_name,
          })
        end
      end
      return items
    end

    local ok_edisplay, entry_display = pcall(require, "telescope.pickers.entry_display")
    local displayer = ok_edisplay and entry_display.create({
      separator = " ",
      items = { { width = 2 }, { remaining = true } },
    }) or nil
    local unread_hl = get_unread_hl_group()

    local function create_finder(include_read)
      local items = make_items(include_read)
      return finders.new_table({
        results = items,
        entry_maker = function(item)
          local ordinal = to_ascii(item.name) .. " " .. item.name
          if displayer then
            if item.unread then
              return {
                value = item.chat,
                ordinal = ordinal,
                display = function()
                  return displayer({
                    { item.unread and "●" or " ", unread_hl },
                    { item.display_name, unread_hl },
                  })
                end,
              }
            end
            return {
              value = item.chat,
              ordinal = ordinal,
              display = function()
                return displayer({ { " ", nil }, item.display_name })
              end,
            }
          end
          if item.unread then
            local text = item.display
            return {
              value = item.chat,
              ordinal = ordinal,
              display = function()
                return text, { { { 1, #text }, unread_hl } }
              end,
            }
          end
          return {
            value = item.chat,
            display = item.display,
            ordinal = ordinal,
          }
        end,
      })
    end

    local title_suffix = function()
      local hints = {}
      for _, it in ipairs({ { "quickfix", "qf" }, { "mark_read", "read" },
        { "mark_unread", "unread" }, { "user_detail", "user" } }) do
        local k = km("msteams_finder", it[1])
        if k then table.insert(hints, k .. " " .. it[2]) end
      end
      local hint_str = table.concat(hints, " - ")
      local toggle = km("msteams_finder", "toggle_unread")
      if show_all then
        return string.format(" (All %d%s - %s)", #top50,
          toggle and (" - " .. toggle .. " unread only") or "", hint_str)
      end
      return string.format(" (Unread %d%s - %s)", #top50,
        toggle and (" - " .. toggle .. " show all") or "", hint_str)
    end

    pickers.new({}, {
      prompt_title = names_ready and ("Teams Chats" .. title_suffix()) or "Teams Chats (resolving names…)",
      finder = create_finder(show_all),
      sorter = conf.values.generic_sorter({}),
      attach_mappings = function(prompt_bufnr, map)
        -- picker locked until rows show real names: no acting on
        -- misidentified rows and no filtering on placeholder ordinals
        if not names_ready then
          pcall(function() vim.bo[prompt_bufnr].modifiable = false end)
        end
        local function guard_names()
          if names_ready then return true end
          vim.notify("resolving chat names…", vim.log.levels.INFO)
          return false
        end
        local function open_selection(open_mode)
          if not guard_names() then return end
          actions.close(prompt_bufnr)
          local selection = action_state.get_selected_entry()
          if selection and selection.value then
            M.show_messages(selection.value, open_mode)
          end
        end

        actions.select_default:replace(function() open_selection("current") end)
        actions.select_horizontal:replace(function() open_selection("split") end)
        actions.select_vertical:replace(function() open_selection("vsplit") end)

        local function picker_map(action, fn)
          local key = km("msteams_finder", action)
          if key then map({ "i", "n" }, key, fn) end
        end

        local open_key = km("msteams_finder", "open")
        if open_key and open_key ~= "<CR>" then
          map({ "i", "n" }, open_key, function() open_selection("current") end)
        end
        picker_map("open_split", function() open_selection("split") end)
        picker_map("open_vsplit", function() open_selection("vsplit") end)

        picker_map("toggle_unread", function()
          if not guard_names() then return end
          show_all = not show_all
          local current_picker = action_state.get_current_picker(prompt_bufnr)
          current_picker:refresh(create_finder(show_all), { reset_prompt = false })
          current_picker.prompt_border:change_title("Teams Chats" .. title_suffix())
        end)
        local function refresh_picker_keep_selection(msg)
          vim.schedule(function()
            if not vim.api.nvim_buf_is_valid(prompt_bufnr) then return end
            local picker = action_state.get_current_picker(prompt_bufnr)
            if not picker then return end
            local row = nil
            pcall(function() row = picker:get_selection_row() end)
            picker:refresh(create_finder(show_all), { reset_prompt = false })
            if row then
              vim.schedule(function()
                local p2 = nil
                pcall(function() p2 = action_state.get_current_picker(prompt_bufnr) end)
                if p2 then pcall(function() p2:set_selection(row) end) end
              end)
            end
            if msg then vim.notify(msg, vim.log.levels.INFO) end
          end)
        end
        -- picker user detail for the selected chat: only 1:1 chats map to a
        -- single user; groups/channels get an explicit message
        picker_map("user_detail", function()
          if not guard_names() then return end
          local selection = action_state.get_selected_entry()
          local chat = selection and selection.value or nil
          if not chat or chat == vim.NIL then
            vim.notify("no chat under cursor", vim.log.levels.WARN)
            return
          end
          if nv(chat.chatType) ~= "oneOnOne" then
            vim.notify("user detail is only available for users, not groups", vim.log.levels.WARN)
            return
          end
          one_on_one_user_id(chat, function(uid, _, name, member)
            if not uid then
              vim.notify("could not identify the user in this 1:1 chat", vim.log.levels.WARN)
              return
            end
            actions.close(prompt_bufnr)
            M.show_user_detail(uid, "current", member or name)
          end)
        end)
        -- mark chat under cursor as read + refresh row (drop ●/highlight)
        picker_map("mark_read", function()
          if not guard_names() then return end
          local selection = action_state.get_selected_entry()
          local chat = selection and selection.value or nil
          if not chat or chat == vim.NIL or not nv(chat.id) then
            vim.notify("no chat under cursor", vim.log.levels.WARN)
            return
          end
          local chat_id = nv(chat.id)
          graph.mark_chat_read(chat_id, function(_, err)
            if err then
              vim.schedule(function()
                vim.notify("mark_chat_read remote failed: " .. tostring(err), vim.log.levels.WARN)
              end)
            end
            local now_iso = os.date("!%Y-%m-%dT%H:%M:%SZ")
            cache.set_last_read(chat_id, now_iso)
            cache.clear_review_from(chat_id)
            chat.viewpoint = chat.viewpoint or {}
            if chat.viewpoint == vim.NIL then chat.viewpoint = {} end
            chat.viewpoint.lastMessageReadDateTime = now_iso
            M.update_chat_list_unread_state(chat_id, false)
            pcall(M.reload_notifications_buffers)
            refresh_picker_keep_selection("marked as read: " .. format_chat(chat))
          end)
        end)
        -- <C-b> mark chat under cursor as unread + refresh row (●/highlight back)
        picker_map("mark_unread", function()
          if not guard_names() then return end
          local selection = action_state.get_selected_entry()
          local chat = selection and selection.value or nil
          if not chat or chat == vim.NIL or not nv(chat.id) then
            vim.notify("no chat under cursor", vim.log.levels.WARN)
            return
          end
          local chat_id = nv(chat.id)
          graph.mark_chat_unread(chat_id, function(_, err)
            if err then
              vim.schedule(function()
                vim.notify("mark_chat_unread remote failed: " .. tostring(err), vim.log.levels.WARN)
              end)
            end
            cache.clear_last_read(chat_id)
            cache.set_review_from(chat_id, "1970-01-01T00:00:00Z")
            chat.viewpoint = chat.viewpoint or {}
            if chat.viewpoint == vim.NIL then chat.viewpoint = {} end
            chat.viewpoint.lastMessageReadDateTime = "1970-01-01T00:00:00Z"
            M.update_chat_list_unread_state(chat_id, true)
            pcall(M.reload_notifications_buffers)
            refresh_picker_keep_selection("marked as unread: " .. format_chat(chat))
          end)
        end)
        -- <C-q>/<M-q> send chats to quickfix (module-level bridge handles
        -- opening from any qf window, including reopened ones)
        local function send_chats_to_qf()
          if not guard_names() then return end
          local picker = action_state.get_current_picker(prompt_bufnr)
          if not picker then return end
          local multi = picker:get_multi_selection()
          local chats = {}
          if multi and #multi > 0 then
            for _, e in ipairs(multi) do
              if e and e.value and e.value ~= vim.NIL then table.insert(chats, e.value) end
            end
          else
            local prompt = ""
            pcall(function() prompt = action_state.get_current_line() or "" end)
            prompt = vim.trim(prompt or ""):lower()
            for _, it in ipairs(make_items(show_all)) do
              if prompt == "" then
                table.insert(chats, it.chat)
              else
                local n = (it.name or ""):lower()
                local a = to_ascii(it.name or ""):lower()
                if n:find(prompt, 1, true) or a:find(prompt, 1, true) then
                  table.insert(chats, it.chat)
                end
              end
            end
          end
          if #chats == 0 then vim.notify("no chats to send", vim.log.levels.WARN); return end
          actions.close(prompt_bufnr)
          -- accumulate: repeated C-q appends (dedupe by id) instead of
          -- replacing, so earlier records are never lost; foreign qf
          -- entries (e.g. grep results) are preserved via user_data tag
          M._qf_chats = M._qf_chats or {}
          M._qf_chats_by_id = M._qf_chats_by_id or {}
          for _, c in ipairs(chats) do
            local id = nv(c.id)
            if id and not M._qf_chats_by_id[id] then
              M._qf_chats_by_id[id] = c
              table.insert(M._qf_chats, c)
            elseif id then
              M._qf_chats_by_id[id] = c
              for i, old in ipairs(M._qf_chats) do
                if nv(old.id) == id then M._qf_chats[i] = c; break end
              end
            else
              table.insert(M._qf_chats, c)
            end
          end
          local function is_ours(e)
            local ud = e.user_data
            return type(ud) == "string" and ud:sub(1, 14) == "ms-teams-chat"
          end
          local qf = {}
          for _, e in ipairs(vim.fn.getqflist()) do
            if not is_ours(e) then table.insert(qf, e) end
          end
          for _, c in ipairs(M._qf_chats) do
            local unread = has_unread(c)
            table.insert(qf, {
              filename = "ms-teams-chat://" .. (nv(c.id) or "noid"),
              lnum = 1,
              col = 1,
              text = (unread and "● " or "") .. format_chat(c),
              user_data = "ms-teams-chat:" .. (nv(c.id) or "noid"),
            })
          end
          -- module-level bridge (BufEnter router + FileType mapper) routes
          -- placeholders from any qf window, including reopened ones
          ensure_qf_bridge()
          vim.fn.setqflist(qf, "r")
          vim.cmd("copen")
          -- synchronous setup (no schedule race): resolve qf window directly
          local qf_winid = 0
          pcall(function() qf_winid = vim.fn.getqflist({ winid = 0 }).winid or 0 end)
          local qf_b = nil
          if qf_winid ~= 0 then
            qf_b = vim.api.nvim_win_get_buf(qf_winid)
          else
            for _, w in ipairs(vim.api.nvim_list_wins()) do
              local b = vim.api.nvim_win_get_buf(w)
              if vim.bo[b].buftype == "quickfix" then qf_b = b; break end
            end
          end
          if qf_b then
            setup_teams_qf(qf_b)
          else
            vim.notify("ms-teams: quickfix window not found", vim.log.levels.WARN)
          end
        end
        picker_map("quickfix", send_chats_to_qf)
        picker_map("quickfix_all", send_chats_to_qf)
        -- fetch missing oneOnOne names once (disk cache missed): unlock,
        -- refresh rows and persist for next opens when data arrives
        if not names_ready then
          vim.defer_fn(function()
            local pending = #need_names
            if pending == 0 then return end
            for _, c in ipairs(need_names) do
              require("ms-teams.graph").get_chat(nv(c.id), function(full)
                if full and full.members then
                  c.members = full.members
                  pcall(cache.save_cached_members, nv(c.id), full.members)
                end
                pending = pending - 1
                if pending == 0 then
                  vim.schedule(function()
                    names_ready = true
                    if vim.api.nvim_buf_is_valid(prompt_bufnr) then
                      pcall(function() vim.bo[prompt_bufnr].modifiable = true end)
                      local picker = action_state.get_current_picker(prompt_bufnr)
                      if picker then
                        picker:refresh(create_finder(show_all), {reset_prompt=false})
                        picker.prompt_border:change_title("Teams Chats" .. title_suffix())
                      end
                    end
                  end)
                end
              end)
            end
          end, 100)
        end

        return true
      end,
    }):find()
  end

  if cached and cached.chats and #cached.chats > 0 and #cached.chats >= 50 then
    open_picker(cached.chats)
    -- background refresh to get full 123 if cached is partial
    vim.defer_fn(function()
      graph.list_chats(function(chats, err)
        if chats and #chats > #cached.chats then
          cache.save("chats", { chats = chats })
        end
      end, { all = true, limit = 100 })
    end, 500)
    return
  elseif cached and cached.chats and #cached.chats > 0 then
    -- cached but small (e.g., 61), fetch fresh to get all 123
    vim.notify("Loading chats...", vim.log.levels.INFO)
    graph.list_chats(function(chats, err)
      if chats and #chats > 0 then
        cache.save("chats", { chats = chats })
        open_picker(chats)
      else
        open_picker(cached.chats)
      end
    end, { all = true, limit = 100 })
    return
  end

  vim.notify("Loading chats...", vim.log.levels.INFO)
  graph.list_chats(function(chats, err)
    if err or not chats then
      vim.notify("Failed to load chats: " .. tostring(err), vim.log.levels.ERROR)
      return
    end
    cache.save("chats", { chats = chats })
    open_picker(chats)
  end, { all = true, limit = 100 })
end

function M.pick_teams()
  local cache = require("ms-teams.cache")
  local cached = cache.load("teams_associated")
  if not (cached and cached.source == "associated" and cached.teams and #cached.teams > 0) then
    cached = nil
  end
  local buf = vim.api.nvim_create_buf(true, false)
  vim.bo[buf].filetype = "ms-teams"
  set_listed_scratch(buf, "ms-teams://teams")
  local current_filter = nil
  local show_all_limit = false
  local teams_data = nil
  local partial_reason = nil
  local channels_map = {}
  local function clean(s)
    local t = (nv(s) or ""):gsub("\n", " "):gsub("\r", " ")
    return t
  end
  -- one team at a time with a gap between requests: the old concurrent
  -- fan-out burst-tripped Graph throttling (429). cb(fetched_any).
  local function load_all_channels(teams, cb, opts)
    opts = opts or {}
    local fetched_any = false
    local i = 0
    local function next_team()
      i = i + 1
      if i > #teams then if cb then cb(fetched_any) end; return end
      local team = teams[i]
      require("ms-teams.graph").list_channels(team.id, function(channels, err, fetched)
        if err then
          vim.schedule(function() vim.notify("ms-teams list_channels for " .. tostring(team.id) .. ": " .. tostring(err), vim.log.levels.ERROR) end)
        end
        channels_map[team.id] = channels or {}
        if fetched then fetched_any = true end
        vim.defer_fn(next_team, 400)
      end, opts.force and { force = true } or nil)
    end
    if #teams == 0 then
      if cb then cb(false) end
      return
    end
    next_team()
  end
  local function teams_hint()
    return keymap_actions_hint("teams", {
      { "open", "open" },
      { "open_split", "split" },
      { "open_vsplit", "vsplit" },
      { "search", "search" },
      { "help", "see keymaps" },
      { "refresh", "refresh" },
      { "close", "close" },
    })
  end
  local line_map = {}
  local function render_and_bind(teams, is_cached)
    teams_data = teams
    line_map = {}
    if not teams or #teams == 0 then
      local header = "# Teams (" .. #teams .. ")"
        .. (partial_reason and (" - " .. partial_reason) or "")
        .. (current_filter and current_filter ~= "" and ' | filter: "' .. clean(current_filter) .. '"' or "")
        .. (is_cached and " - cached" or "")
      local empty_lines = { header }
      local hint = teams_hint()
      if hint then table.insert(empty_lines, hint) end
      table.insert(empty_lines, "")
      table.insert(empty_lines, partial_reason
        and ("_" .. partial_reason .. "_")
        or "_no teams found_ — / to search, R refresh, q close")
      table.insert(empty_lines, "")
      vim.api.nvim_buf_set_lines(buf, 0, -1, false, empty_lines)
      return
    end
    local lines = {
      "# Teams (" .. #teams .. ")"
        .. (partial_reason and (" - partial: " .. partial_reason) or "")
        .. (current_filter and current_filter ~= "" and ' | filter: "' .. clean(current_filter) .. '"' or "")
        .. (is_cached and " - cached" or "")
        .. (show_all_limit and " - all teams" or " - top 20")
        .. "",
      teams_hint() or "",
      "",
    }
    local sorted = vim.deepcopy(teams)
    table.sort(sorted, function(a, b)
      return (a.displayName or ""):lower() < (b.displayName or ""):lower()
    end)
    local unread_by_id = {}
    local cc = cache.load("chats", 300)
    if cc and cc.chats then for _, c in ipairs(cc.chats) do if has_unread(c) then unread_by_id[nv(c.id)] = true end end end
    -- channels carry no server read state; infer unread from the local
    -- last-read override plus cached/open messages so this view agrees with
    -- :MSTeamsChats and the channel detail pane
    local channel_unread_memo = {}
    local function channel_unread_teams(cid)
      if not cid then return false end
      local m = channel_unread_memo[cid]
      if m ~= nil then return m end
      local res = false
      if unread_by_id[cid] then
        res = true
      else
        local live = channel_last_read(cid)
        if live then
          res = channel_unread_local(cid, live)
        end
      end
      channel_unread_memo[cid] = res
      return res
    end
    local unread_lines = {}
    local count = 0
    local max_teams = show_all_limit and #sorted or math.min(#sorted, 20)
    local lnum = #lines
    for _, team in ipairs(sorted) do
      if count >= max_teams then break end
      local channels = channels_map[team.id] or {}
      table.insert(lines, "## " .. clean(team.displayName) .. " (" .. #channels .. ")")
      lnum = #lines
      line_map[lnum] = { type = "team", team = team }
      local channel_icon_teams = get_chat_type_icon({ chatType = "channel" })
      for _, ch in ipairs(channels) do
        if ch ~= vim.NIL and nv(ch.id) then
          local ch_name_teams = clean(ch.displayName)
          table.insert(lines, channel_icon_teams ~= "" and (channel_icon_teams .. "  " .. ch_name_teams) or ch_name_teams)
          lnum = #lines
          line_map[lnum] = { type = "channel", team = team, channel = ch }
          if channel_unread_teams(nv(ch.id)) then unread_lines[lnum] = true end
        end
      end
      if #channels == 0 then
        table.insert(lines, "  _no channels_")
        line_map[#lines] = { type = "team", team = team }
      end
      table.insert(lines, "")
      lnum = #lines
      count = count + 1
    end
    vim.api.nvim_buf_set_lines(buf, 0, -1, false, lines)
    local ns = vim.api.nvim_create_namespace("ms_teams_unread")
    vim.api.nvim_buf_clear_namespace(buf, ns, 0, -1)
    local hl_group = get_unread_hl_group()
    for l, _ in pairs(unread_lines) do vim.api.nvim_buf_add_highlight(buf, ns, hl_group, l-1, 0, eol_col(buf, l)) end
    vim.api.nvim_buf_set_var(buf, "ms_teams_teams", teams)
    vim.api.nvim_buf_set_var(buf, "ms_teams_render_and_bind", render_and_bind)
  end
  local function open_channel(entry, open_mode)
    if not entry or entry.type ~= "channel" then return end
    local ch = entry.channel
    local team = entry.team
    local channel_topic = nv(ch.displayName) or ch.id
    local channel_chat = {
      id = ch.id, chatType = "channel", topic = channel_topic,
      teamId = nv(team.id), members = {}, lastMessagePreview = nil, displayName = channel_topic,
    }
    M.show_messages(channel_chat, open_mode)
  end
  local function do_search(q)
    if not q or q == "" then
      render_and_bind(teams_data, false)
      return
    end
    q = q:lower()
    local filtered = {}
    for _, t in ipairs(teams_data or {}) do
      local name = (nv(t.displayName) or ""):lower()
      local desc = (nv(t.description) or ""):lower()
      if name:find(q, 1, true) or desc:find(q, 1, true) then
        table.insert(filtered, t)
      end
    end
    render_and_bind(filtered, false)
    vim.notify(string.format("found %d/%d teams", #filtered, #teams_data), vim.log.levels.INFO)
  end
  local function refresh_teams()
    require("ms-teams.graph").list_teams(function(new_teams, err, meta)
      if err or not new_teams then
        partial_reason = "teams refresh failed: " .. tostring(err or "empty list")
        render_and_bind(teams_data or {}, false)
        return
      end
      partial_reason = (meta and meta.partial)
        and ("associated teams unavailable (" .. tostring(meta.reason or "throttled") .. "); using cached list")
        or nil
      if not (meta and (meta.partial or meta.cached)) then
        cache.save("teams_associated", { teams = new_teams, source = "associated" })
      end
      if meta and meta.stale then
        -- refresh was throttled: keep cached teams and channels, no fan-out
        render_and_bind(new_teams, false)
      else
        load_all_channels(new_teams, function(fetched)
          if fetched then cache.save("teams_channels", channels_map) end
          render_and_bind(new_teams, false)
          vim.notify(string.format("refreshed %d teams", #new_teams), vim.log.levels.INFO)
        end, { force = true })
      end
    end, { force = true })
  end
  local function bind_keymaps()
    set_key(buf, "teams", "open", function()
      open_channel(line_map[vim.api.nvim_win_get_cursor(0)[1]], "current")
    end, { desc = "Open channel" })
    set_key(buf, "teams", "open_split", function()
      open_channel(line_map[vim.api.nvim_win_get_cursor(0)[1]], "split")
    end, { desc = "Open channel in horizontal split" })
    set_key(buf, "teams", "open_vsplit", function()
      open_channel(line_map[vim.api.nvim_win_get_cursor(0)[1]], "vsplit")
    end, { desc = "Open channel in vertical split" })
    set_key(buf, "teams", "search", function()
      vim.ui.input({ prompt = "Search teams: " }, function(q) do_search(q) end)
    end, { desc = "Search teams" })
    set_key(buf, "teams", "refresh", refresh_teams, { desc = "Refresh teams" })
    set_key(buf, "teams", "help", function()
      open_keymap_float("Teams keymaps", collect_keymap_items("teams", {
        { "open", "open channel (current window)" },
        { "open_split", "open in horizontal split" },
        { "open_vsplit", "open in vertical split" },
        { "search", "search teams" },
        { "refresh", "refresh teams" },
        { "help", "see keymaps" },
        { "close", "close" },
      }))
    end, { desc = "Keymaps" })
    set_key(buf, "teams", "close", function()
      if vim.api.nvim_buf_is_valid(buf) then
        pcall(vim.api.nvim_buf_delete, buf, { force = true })
      end
    end, { desc = "Close teams" })
  end
  bind_keymaps()
  if cached and cached.teams and #cached.teams > 0 then
    teams_data = cached.teams
    channels_map = cache.load("teams_channels") or {}
    render_and_bind(teams_data, true)
    local fresh = cached._ts and (os.time() - cached._ts) < TEAMS_TTL
    if not fresh then
      -- stale cache: show it immediately, refresh once in the background
      vim.defer_fn(function()
        require("ms-teams.graph").list_teams(function(new_teams, err, meta)
          if err or not new_teams or #new_teams == 0 then return end
          if meta and meta.stale then
            partial_reason = "teams list cached; refresh unavailable (throttled)"
            if vim.api.nvim_buf_is_valid(buf) then render_and_bind(teams_data or new_teams, true) end
            return
          end
          if meta and (meta.partial or meta.cached) then return end
          load_all_channels(new_teams, function(fetched)
            if fetched then cache.save("teams_channels", channels_map) end
            if vim.api.nvim_buf_is_valid(buf) and vim.api.nvim_buf_get_name(buf):find("ms%-teams://teams") then
              render_and_bind(new_teams, false)
            end
          end)
        end)
      end, 200)
    end
    return
  end
  vim.api.nvim_buf_set_lines(buf, 0, -1, false, { "# Teams", "", "Loading teams...", "" })
  vim.api.nvim_win_set_buf(0, buf)
  require("ms-teams.graph").list_teams(function(teams, err, meta)
    if err or not teams or #teams == 0 then
      partial_reason = "teams unavailable: " .. tostring(err or "empty list")
      render_and_bind({}, false)
      return
    end
    partial_reason = (meta and meta.partial)
      and ("associated teams unavailable (" .. tostring(meta.reason or "throttled") .. "); showing joined teams")
      or nil
    if not (meta and (meta.partial or meta.cached)) then
      cache.save("teams_associated", { teams = teams, source = "associated" })
    end
    load_all_channels(teams, function(fetched)
      if fetched then cache.save("teams_channels", channels_map) end
      render_and_bind(teams, false)
    end)
  end)
end

return M
