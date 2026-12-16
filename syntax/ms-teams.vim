" ms-teams buffers use their own filetype but are highlighted as markdown.
if exists("b:current_syntax")
  finish
endif

runtime! syntax/markdown.vim
