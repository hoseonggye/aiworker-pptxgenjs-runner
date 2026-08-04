.PHONY: local

# Dev only: skip TLS verify so self-signed presigned image URLs download
local:
	NODE_TLS_REJECT_UNAUTHORIZED=0 npm start
