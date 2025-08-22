package com.zhant.javaexcel.repositories;

import org.springframework.data.jpa.repository.JpaRepository;
import org.springframework.stereotype.Repository;

import com.zhant.javaexcel.models.User;

@Repository
public interface UserRepository extends JpaRepository<User, Integer>{

}
