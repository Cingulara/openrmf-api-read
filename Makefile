VERSION ?= 1.15.00
NAME ?= "openrmf-api-read"
AUTHOR ?= "Dale Bingham"
PORT_EXT ?= 8084
PORT_INT ?= 8084
NO_CACHE ?= true
DOCKERHUB_ACCOUNT ?= cingulara
  
.PHONY: build docker latest clean version dockerhub

build:  
	dotnet build src

docker: 
	docker build -f Dockerfile -t $(NAME)\:$(VERSION) --no-cache=$(NO_CACHE) .

latest: 
	docker build -f Dockerfile -t $(NAME)\:latest --no-cache=$(NO_CACHE) .
	docker tag $(NAME)\:latest ${DOCKERHUB_ACCOUNT}\/$(NAME)\:latest
	docker push ${DOCKERHUB_ACCOUNT}\/$(NAME)\:latest
 
clean:
	@rm -f -r src/obj
	@rm -f -r src/bin
	@rm -f -r tests/obj
	@rm -f -r tests/bin

version:
	@echo ${VERSION}

dockerhub:
	docker buildx build --platform linux/amd64,linux/arm64 --no-cache=$(NO_CACHE) -t docker.io/${DOCKERHUB_ACCOUNT}\/$(NAME):$(VERSION) --push .

DEFAULT: build
