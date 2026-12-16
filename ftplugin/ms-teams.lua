-- ms-teams buffers use their own filetype but behave like markdown.
pcall(vim.treesitter.language.register, "markdown", "ms-teams")

if vim.b.did_ftplugin then
  return
end

vim.bo.syntax = "markdown"

-- Reuse Neovim's bundled markdown ftplugin (options, mappings, treesitter).
pcall(vim.cmd, "runtime! ftplugin/markdown.vim")
pcall(vim.cmd, "runtime! ftplugin/markdown.lua")
