# 기능이 develop 브랜치에만 있고, 받아 둔 폴더에는 로컬 main과 원격 추적 브랜치만 있다
set -e
export GIT_CONFIG_GLOBAL=/dev/null GIT_CONFIG_NOSYSTEM=1
export GIT_AUTHOR_NAME=narae-cha GIT_AUTHOR_EMAIL=narae@example.com
export GIT_COMMITTER_NAME=narae-cha GIT_COMMITTER_EMAIL=narae@example.com
git init -q order-service
cd order-service
git symbolic-ref HEAD refs/heads/main
git config core.autocrlf false
commit() {
  git add -A
  GIT_AUTHOR_DATE="$1" GIT_COMMITTER_DATE="$1" git commit -q -m "$2"
}
mkdir -p src/order
printf '# order-service\n\n주문 API\n' > README.md
cat > src/order/OrderService.java <<'JAVA'
public class OrderService {
    private final OrderRepository repository;
    private final NotificationClient notification;

    public OrderService(OrderRepository repository, NotificationClient notification) {
        this.repository = repository;
        this.notification = notification;
    }

    public void place(Order order) {
        repository.save(order);
        notification.send(order.id());
    }
}
JAVA
commit '2025-03-02T10:00:00+09:00' 'feat: 주문 API'
git checkout -q -b develop
cat > src/order/OrderService.java <<'JAVA'
import org.springframework.kafka.core.KafkaTemplate;

public class OrderService {
    private final OrderRepository repository;
    private final KafkaTemplate<String, String> kafka;

    public OrderService(OrderRepository repository, KafkaTemplate<String, String> kafka) {
        this.repository = repository;
        this.kafka = kafka;
    }

    public void place(Order order) {
        repository.save(order);
        kafka.send("order-placed", String.valueOf(order.id()));
    }
}
JAVA
cat > src/order/OrderNotificationConsumer.java <<'JAVA'
import org.springframework.kafka.annotation.KafkaListener;

public class OrderNotificationConsumer {
    private final NotificationClient notification;

    public OrderNotificationConsumer(NotificationClient notification) {
        this.notification = notification;
    }

    @KafkaListener(topics = "order-placed", groupId = "order-notification")
    public void on(String orderId) {
        notification.send(Long.parseLong(orderId));
    }
}
JAVA
commit '2025-06-11T15:00:00+09:00' 'feat: 주문 알림을 Kafka 비동기 처리로 변경'
git checkout -q main
# 원격에서 받아 둔 모습: develop은 origin/develop으로만 남는다
git update-ref refs/remotes/origin/main refs/heads/main
git update-ref refs/remotes/origin/develop refs/heads/develop
git symbolic-ref refs/remotes/origin/HEAD refs/remotes/origin/main
git branch -q -D develop
git config remote.origin.url https://git.example.com/narae-cha/order-service.git
git config remote.origin.fetch '+refs/heads/*:refs/remotes/origin/*'
git config branch.main.remote origin
git config branch.main.merge refs/heads/main
