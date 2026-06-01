FROM nginx:1.27-alpine

# Remove config padrão do nginx
RUN rm /etc/nginx/conf.d/default.conf

# Copia nossa config
COPY nginx.conf /etc/nginx/conf.d/bbmg.conf

# Copia o frontend
COPY index.html /usr/share/nginx/html/index.html

EXPOSE 80
