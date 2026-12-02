FROM nginx:alpine

COPY nginx.conf /etc/nginx/conf.d/default.conf

COPY index.html login.html admin.html /usr/share/nginx/html/
COPY favicon.ico favicon.svg /usr/share/nginx/html/
COPY css /usr/share/nginx/html/css
COPY js /usr/share/nginx/html/js
COPY ruleset.json /usr/share/nginx/html/ruleset.json

EXPOSE 80
