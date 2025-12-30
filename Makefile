

gen_cert:
	openssl req -newkey rsa:4096 -x509 -nodes -sha256 \
		-days 9999 \
		-subj "/CN=group_membership_updater" \
		-keyout private.key -out cert.crt
	# output the fingerprint
	openssl x509 -in cert.crt -noout -fingerprint | sed -e 's/://g'
