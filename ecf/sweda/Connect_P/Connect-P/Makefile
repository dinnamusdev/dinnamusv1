SUDIR=/root

all:    checksu 
ifneq ($(HOME),$(SUDIR))
	@echo $(LOGNAME)
	@echo "Execute o login do root para prosseguir a instalação" 
endif

checksu:
ifeq ($(HOME),$(SUDIR))
	@echo "Digite: make install ou make update" 
	
install: 
	@echo "[LD-INSTALL] libconnectp.so -> /usr/lib/libconnectp.so"
	@cp libswmfd.so.0.0.0 /usr/lib/
	@ln -s /usr/lib/libswmfd.so.0.0.0 /usr/lib/libswmfd.so.0
	@ln -s /usr/lib/libswmfd.so.0 /usr/lib/libswmfd.so
	@cp libconnectp.so.0.0.0 /usr/lib/
	@ln -s /usr/lib/libconnectp.so.0.0.0 /usr/lib/libconnectp.so.0
	@ln -s /usr/lib/libconnectp.so.0 /usr/lib/libconnectp.so
	@cp libconnectc.so.0.0.0 /usr/lib/
	@ln -s /usr/lib/libconnectc.so.0.0.0 /usr/lib/libconnectc.so.0
	@ln -s /usr/lib/libconnectc.so.0 /usr/lib/libconnectc.so
	@echo "[INSTALL] headers -> /usr/include"
	@cp swmfd.h connectp.h /usr/include
	@cp swmfd.h connectc.h /usr/include
	@echo "[LD-CONFIG] ..."
	@ldconfig
	@echo "[DONE] Install"


uninstall:
	@echo "[LD-REMOVE] delete libswmfd.so libconnectp.so swmfd.h connectp.h"
	@rm -f /usr/lib/libswmfd* /usr/lib/libconnectp* /usr/include/swmfd.h /usr/include/connectp.h /usr/include/connectc.h /usr/lib/libconnectc*

update: uninstall install

endif

