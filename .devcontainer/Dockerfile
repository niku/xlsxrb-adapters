FROM ruby:4.1

ARG USERNAME=vscode
ARG USER_UID=1000
ARG USER_GID=$USER_UID

# Create a non-root user (vscode) with passwordless sudo privileges
RUN apt-get update && apt-get install -y sudo ca-certificates curl git \
    && if [ "$(getent group ${USER_GID})" ]; then \
    echo "GID ${USER_GID} already exists."; \
    else \
    groupadd --gid ${USER_GID} ${USERNAME}; \
    fi \
    && if [ "$(getent passwd ${USER_UID})" ]; then \
    echo "UID ${USER_UID} already exists."; \
    else \
    useradd --uid ${USER_UID} --gid ${USER_GID} -m ${USERNAME} -s /bin/bash; \
    fi \
    && echo "${USERNAME} ALL=(root) NOPASSWD:ALL" > /etc/sudoers.d/${USERNAME} \
    && chmod 0440 /etc/sudoers.d/${USERNAME} \
    && apt-get clean && rm -rf /var/lib/apt/lists/*

# Pre-create workspace folders, user directories and the mount point of the history volume with
# correct ownership. A new volume takes the owner of the folder that it is mounted on.
RUN mkdir -p /workspaces/xlsxrb-adapters /workspaces/xlsxrb /home/${USERNAME}/.local /commandhistory \
    && chown -R ${USERNAME}:${USERNAME} /workspaces /home/${USERNAME} /commandhistory
ENV HISTFILE=/commandhistory/.bash_history PROMPT_COMMAND="history -a"

USER ${USERNAME}
WORKDIR /workspaces/xlsxrb-adapters
