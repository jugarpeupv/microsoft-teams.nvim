local tmp = vim.fn.tempname() .. "-ms-filetype"
vim.env.XDG_CACHE_HOME = tmp .. "/cache"
vim.env.XDG_DATA_HOME = tmp .. "/data"
local src = debug.getinfo(1, "S").source:sub(2)
local root = src:match("^(.*)/tests/[^/]+$") or vim.fn.getcwd()
package.path = root .. "/lua/?.lua;" .. root .. "/lua/?/init.lua;" .. package.path
vim.opt.runtimepath:prepend(root)
vim.cmd("filetype plugin on")
require("ms-teams").setup({ watch = { enabled = false } })

local buf = vim.api.nvim_create_buf(true, false)
vim.api.nvim_win_set_buf(0, buf)
vim.bo[buf].filetype = "ms-teams"
assert(vim.bo[buf].filetype == "ms-teams", "filetype changed to " .. vim.bo[buf].filetype)
assert(vim.treesitter.language.get_lang("ms-teams") == "markdown", "ms-teams is not mapped to markdown treesitter parser")
assert(vim.b[buf].did_ftplugin == 1, "markdown ftplugin was not loaded")
assert(vim.bo[buf].commentstring == "<!-- %s -->", "markdown commentstring not applied")
print("FILETYPE_OK")
vim.fn.delete(tmp, "rf")
vim.cmd("qa!")
